"""Selection-scoped editing of existing packages without rebuilding their contents.

Only changed XML parts are serialized. Unchanged ZIP members (including media,
fonts, styles, relationships and custom XML) keep their original bytes.
"""

from __future__ import annotations

import hashlib
import os
import re
import tempfile
import unicodedata
from copy import deepcopy
from pathlib import Path
from zipfile import ZIP_STORED, ZipFile

from lxml import etree as ET

from docxfix.schemes import list_schemes

NS = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "office": "urn:oasis:names:tc:opendocument:xmlns:office:1.0",
    "text": "urn:oasis:names:tc:opendocument:xmlns:text:1.0",
    "style": "urn:oasis:names:tc:opendocument:xmlns:style:1.0",
    "fo": "urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0",
    "svg": "urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0",
    "table": "urn:oasis:names:tc:opendocument:xmlns:table:1.0",
    "manifest": "urn:oasis:names:tc:opendocument:xmlns:manifest:1.0",
    "draw": "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0",
    "xml": "http://www.w3.org/XML/1998/namespace",
}
TARGETS = {"word", "google", "libreoffice", "moda"}
FORMATS = {
    "decimal",
    "decimalFullWidth",
    "lowerLetter",
    "upperLetter",
    "lowerRoman",
    "upperRoman",
    "taiwaneseCounting",
    "ideographLegalTraditional",
    "ideographTraditional",
    "bullet",
}
ODF_FORMATS = {
    "decimal": "1",
    # LibreOffice's extended identifier is generated using an English locale;
    # the label's Chinese language properties below produce full-width glyphs.
    "decimalFullWidth": "1, 2, 3, ...",
    "lowerLetter": "a",
    "upperLetter": "A",
    "lowerRoman": "i",
    "upperRoman": "I",
    "taiwaneseCounting": "一, 二, 三, ...",
    "ideographLegalTraditional": "壹, 貳, 參, ...",
    "ideographTraditional": "甲, 乙, 丙, ...",
}
FORMAT_FROM_ODF = {value: key for key, value in ODF_FORMATS.items()}


def tag(name):
    prefix, local = name.split(":")
    return f"{{{NS[prefix]}}}{local}"


def element(name, **attrs):
    node = ET.Element(tag(name))
    for key, value in attrs.items():
        node.set(tag(key.replace("__", ":")), str(value))
    return node


def child(node, name):
    result = node.find(tag(name))
    if result is None:
        result = element(name)
        node.append(result)
    return result


def _order_word_properties(root):
    # OOXML uses ordered child sequences even where Word is forgiving on import.
    orders = {
        "w:rPr": (
            "rStyle rFonts b bCs i iCs caps smallCaps strike dstrike outline shadow "
            "emboss imprint noProof snapToGrid vanish webHidden color spacing w kern "
            "position sz szCs highlight u effect bdr shd fitText vertAlign rtl cs em "
            "lang eastAsianLayout specVanish oMath rPrChange"
        ),
        "w:lvl": (
            "start numFmt lvlRestart pStyle isLgl suff lvlText lvlPicBulletId legacy lvlJc pPr rPr"
        ),
        "w:pPr": (
            "pStyle keepNext keepLines pageBreakBefore framePr widowControl numPr "
            "suppressLineNumbers pBdr shd tabs suppressAutoHyphens kinsoku wordWrap "
            "overflowPunct topLinePunct autoSpaceDE autoSpaceDN bidi adjustRightInd "
            "snapToGrid spacing ind contextualSpacing mirrorIndents suppressOverlap "
            "jc textDirection textAlignment textboxTightWrap outlineLvl divId cnfStyle "
            "rPr sectPr pPrChange"
        ),
    }
    for name, sequence in orders.items():
        order = {tag("w:" + name): i for i, name in enumerate(sequence.split())}
        for node in root.iter(tag(name)):
            children = list(node)
            node[:] = sorted(children, key=lambda n: order.get(n.tag, len(order)))


def value(node, path, default=None):
    found = node.find(path, NS) if node is not None else None
    return found.get(tag("w:val"), default) if found is not None else default


def xml_bytes(root):
    return ET.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def number_text(number: int, fmt: str) -> str | None:
    if fmt in {"decimal", "decimalFullWidth"}:
        text = str(number)
        return (
            text.translate(str.maketrans("0123456789", "０１２３４５６７８９"))
            if (fmt == "decimalFullWidth")
            else text
        )
    if fmt in {"lowerLetter", "upperLetter"}:
        text = ""
        while number:
            number, remainder = divmod(number - 1, 26)
            text = chr(97 + remainder) + text
        return text.upper() if fmt == "upperLetter" else text
    if fmt in {"lowerRoman", "upperRoman"}:
        if not 0 < number < 4000:
            return None
        text = ""
        for amount, letter in (
            (1000, "M"),
            (900, "CM"),
            (500, "D"),
            (400, "CD"),
            (100, "C"),
            (90, "XC"),
            (50, "L"),
            (40, "XL"),
            (10, "X"),
            (9, "IX"),
            (5, "V"),
            (4, "IV"),
            (1, "I"),
        ):
            count, number = divmod(number, amount)
            text += letter * count
        return text.lower() if fmt == "lowerRoman" else text
    if fmt == "ideographTraditional":
        return "甲乙丙丁戊己庚辛壬癸"[number - 1] if 1 <= number <= 10 else None
    if fmt in {"taiwaneseCounting", "ideographLegalTraditional"}:
        if not 0 < number < 10000:
            return None
        digits = (
            "零壹貳參肆伍陸柒捌玖" if fmt == "ideographLegalTraditional" else "零一二三四五六七八九"
        )
        units = "仟佰拾" if fmt == "ideographLegalTraditional" else "千百十"
        result, zero = "", False
        for divisor, unit in zip((1000, 100, 10, 1), (*units, ""), strict=True):
            digit, number = divmod(number, divisor)
            if digit:
                result += (digits[0] if zero else "") + digits[digit] + unit
                zero = False
            elif result and number:
                zero = True
        if fmt == "taiwaneseCounting" and result.startswith("一十"):
            result = result[1:]
        return result
    return None


def marker_options():
    seen, result = set(), []
    for scheme in list_schemes():
        for definition in scheme.levels:
            # A marker is independent of the paragraph's chosen list level.
            template = re.sub(r"%[1-9]", "{n}", definition.level_text)
            if template.count("{n}") != 1:
                continue
            key = (definition.number_format, template)
            if key not in seen:
                seen.add(key)
                result.append({"format": key[0], "template": key[1], "sample": definition.sample})
    for fmt, template, sample in (
        ("lowerLetter", "{n}.", "a."),
        ("upperLetter", "{n}.", "A."),
        ("decimal", "{n}.", "1."),
        ("bullet", "•", "•"),
        ("bullet", "※", "※"),
    ):
        if (fmt, template) not in seen:
            result.append({"format": fmt, "template": template, "sample": sample})
    return result


def _label_width(marker, number, selected_count, font_points=16):
    samples = [
        marker["template"].replace("{n}", number_text(n, marker["format"]) or str(n))
        for n in (number, number + selected_count - 1)
    ]
    units = max(
        sum(1 if unicodedata.east_asian_width(c) in {"W", "F"} else 0.65 for c in text)
        for text in samples
    )
    return max(540, int((units + 0.8) * font_points * 20))


class PackageEditor:
    def __init__(self, path: Path):
        self.path = Path(path)
        self.kind = self.path.suffix.lower().removeprefix(".")
        if self.kind not in {"docx", "odt"}:
            raise ValueError("Choose a .docx or .odt file")
        with ZipFile(self.path) as archive:
            entries = archive.infolist()
            if len({entry.filename for entry in entries}) != len(entries):
                raise ValueError("Duplicate package members are not supported")
            if sum(entry.file_size for entry in entries) > 250 * 1024 * 1024:
                raise ValueError("Expanded document is larger than 250 MB")
            if any(entry.flag_bits & 1 for entry in entries):
                raise ValueError("Encrypted documents cannot be edited")
            self.entries = entries
            self.parts = {entry.filename: archive.read(entry) for entry in entries}
        self.roots = {}
        self.changed = set()
        self.main = "word/document.xml" if self.kind == "docx" else "content.xml"
        self.root = self.parse(self.main)
        self.warnings = []
        if any(
            name.lower().startswith("_xmlsignatures/")
            or name.lower()
            in {
                "meta-inf/documentsignatures.xml",
                "meta-inf/macrosignatures.xml",
            }
            for name in self.parts
        ):
            self.warnings.append("signed")
        if self.kind == "docx":
            if self.root.tag != tag("w:document"):
                raise ValueError(
                    "This Word XML variant is not supported; keep the original document"
                )
            self.numbering = self.parse("word/numbering.xml", optional=True)
            self.styles = self.parse("word/styles.xml", optional=True)
            self.nodes = self.root.xpath("./w:body//w:p", namespaces=NS)
        else:
            if self.parts.get("mimetype") != b"application/vnd.oasis.opendocument.text":
                raise ValueError("This is not an OpenDocument Text package")
            self.styles = self.parse("styles.xml", optional=True)
            self.numbering = None
            self.nodes = self.root.xpath(
                "./office:body/office:text//text:p | ./office:body/office:text//text:h",
                namespaces=NS,
            )
            # Text in frames, notes and revisions isn't a body list item.
        excluded = {
            tag(name)
            for name in (
                "w:txbxContent",
                "w:del",
                "w:ins",
                "w:moveFrom",
                "w:moveTo",
                "text:note-body",
                "text:tracked-changes",
                "draw:text-box",
                "text:table-of-content",
                "text:alphabetical-index",
                "office:annotation",
            )
        }
        self.nodes = [
            node
            for node in self.nodes
            if not any(ancestor.tag in excluded for ancestor in node.iterancestors())
        ]
        self.ids = {id(node): str(index) for index, node in enumerate(self.nodes)}

    def parse(self, name, optional=False):
        if name not in self.parts:
            if optional:
                return None
            raise ValueError(f"Missing document part: {name}")
        parser = ET.XMLParser(resolve_entities=False, no_network=True, remove_blank_text=False)
        root = ET.fromstring(self.parts[name], parser)
        if root.getroottree().docinfo.doctype:
            raise ValueError("Documents with DTDs cannot be edited")
        self.roots[name] = root
        return root

    def text(self, node):
        if self.kind == "docx":
            return "".join(
                (item.text or "")
                if item.tag == tag("w:t")
                else ("\t" if item.tag == tag("w:tab") else "\n")
                for item in node.xpath(
                    ".//w:r/w:t | .//w:r/w:tab | .//w:r/w:br | .//w:r/w:cr", namespaces=NS
                )
                if not any(a.tag == tag("w:txbxContent") for a in item.iterancestors())
            )

        def contents(item):
            result = item.text or ""
            for sub in item:
                if sub.tag == tag("text:s"):
                    result += " " * int(sub.get(tag("text:c"), "1"))
                elif sub.tag == tag("text:tab"):
                    result += "\t"
                elif sub.tag == tag("text:line-break"):
                    result += "\n"
                elif sub.tag not in {tag("text:note"), tag("draw:frame")}:
                    result += contents(sub)
                result += sub.tail or ""
            return result

        return contents(node)

    def _wproperties(self, node):
        properties = []
        own = node.find("w:pPr", NS)
        if own is not None:
            properties.append(own)
        name = value(own, "w:pStyle")
        if name is None and self.styles is not None:
            defaults = self.styles.xpath(
                "./w:style[@w:type='paragraph'][@w:default='1']", namespaces=NS
            )
            name = defaults[0].get(tag("w:styleId")) if defaults else None
        seen = set()
        while name and name not in seen and self.styles is not None:
            seen.add(name)
            found = self.styles.xpath("./w:style[@w:styleId=$name]", namespaces=NS, name=name)
            if not found:
                break
            style = found[0]
            props = style.find("w:pPr", NS)
            if props is not None:
                properties.append(props)
            name = value(style, "w:basedOn")
        return properties

    def _wlist(self, node):
        num_id = level = outline = None
        for props in self._wproperties(node):
            if num_id is None:
                num_id = value(props, "w:numPr/w:numId")
            if level is None:
                level = value(props, "w:numPr/w:ilvl")
            if outline is None:
                outline = value(props, "w:outlineLvl")
        direct = node.find("w:pPr", NS)
        style_name = value(direct, "w:pStyle")
        if num_id and style_name and value(direct, "w:numPr/w:ilvl") is None:
            for depth in range(9):
                definition, _ = self._wlevel(num_id, depth)
                if value(definition, "w:pStyle") == style_name:
                    level = str(depth)
                    break
        return (
            num_id if num_id != "0" else None,
            int(level or 0),
            int(outline) + 1 if outline is not None and int(outline) < 9 else None,
        )

    def _wlevel(self, num_id, depth):
        if self.numbering is None or not num_id:
            return None, 1
        concrete = self.numbering.xpath("./w:num[@w:numId=$n]", namespaces=NS, n=num_id)
        if not concrete:
            return None, 1
        concrete = concrete[0]
        override = concrete.find(f"w:lvlOverride[@w:ilvl='{depth}']", NS)
        definition = override.find("w:lvl", NS) if override is not None else None
        if definition is None:
            abstract_id = value(concrete, "w:abstractNumId")
            found = self.numbering.xpath(
                "./w:abstractNum[@w:abstractNumId=$n]/w:lvl[@w:ilvl=$d]",
                namespaces=NS,
                n=abstract_id,
                d=str(depth),
            )
            definition = found[0] if found else None
        start = value(override, "w:startOverride", value(definition, "w:start", "1"))
        return definition, int(start)

    def _odf_list(self, node):
        lists = [a for a in node.iterancestors() if a.tag == tag("text:list")]
        numbered = (
            node.getparent() if node.getparent().tag == tag("text:numbered-paragraph") else None
        )
        if numbered is not None:
            return (
                numbered.get(tag("text:list-id"), numbered.get(tag("text:style-name"), "")),
                int(numbered.get(tag("text:level"), "1")),
                numbered,
            )
        if not lists:
            return None, None, None
        container = lists[0]
        current, seen = container, set()
        group = ""
        while current is not None:
            group = current.get(tag("xml:id"), f"list-{self.root.getroottree().getpath(current)}")
            if group in seen:
                raise ValueError("This ODT list contains circular continuation references")
            seen.add(group)
            reference = current.get(tag("text:continue-list"))
            if reference:
                found = self.root.xpath(".//text:list[@xml:id=$id]", namespaces=NS, id=reference)
                if not found:
                    raise ValueError("This ODT list refers to a missing continuation target")
                current = found[0]
            elif current.get(tag("text:continue-numbering")) == "true":
                previous = current.xpath(
                    "preceding::text:list[@text:style-name=$name]",
                    namespaces=NS,
                    name=current.get(tag("text:style-name"), ""),
                )
                current = previous[-1] if previous else None
            else:
                break
        return group, len(lists), container

    def _odf_style(self, name, depth):
        for root in (self.root, self.styles):
            if root is not None:
                found = root.xpath(
                    ".//text:list-style[@style:name=$n]/*[@text:level=$d]",
                    namespaces=NS,
                    n=name,
                    d=str(depth),
                )
                if found:
                    return found[0]
        return None

    def paragraphs(self):
        result, counters = [], {}
        for index, node in enumerate(self.nodes):
            text = self.text(node)
            marker, fmt, template, count, heading = "", None, None, None, None
            known = True
            if self.kind == "docx":
                group, depth, heading = self._wlist(node)
                level = depth + 1 if group else None
                definition, start = self._wlevel(group, depth)
                if group:
                    state = counters.setdefault(group, {})
                    for lower in list(state):
                        lower_def, _ = self._wlevel(group, lower)
                        restart = value(lower_def, "w:lvlRestart")
                        trigger = int(restart) - 1 if restart is not None else lower - 1
                        if lower > depth and trigger >= depth and restart != "0":
                            del state[lower]
                    state[depth] = state.get(depth, start - 1) + 1
                    count = state[depth]
                    fmt = value(definition, "w:numFmt")
                    template = value(definition, "w:lvlText", "")
                    if definition is None:
                        known = False
                    elif fmt == "bullet":
                        marker = template
                    else:

                        def substitute(match, group=group, state=state):
                            nonlocal known
                            part = int(match[1]) - 1
                            part_def, part_start = self._wlevel(group, part)
                            part_fmt = value(part_def, "w:numFmt")
                            rendered = number_text(state.get(part, part_start), part_fmt)
                            if rendered is None:
                                known = False
                                return "?"
                            return rendered

                        marker = re.sub(r"%([1-9])", substitute, template)
                    if definition is not None and definition.find(tag("w:isLgl")) is not None:
                        known = False
                table = any(a.tag == tag("w:tc") for a in node.iterancestors())
                protected = bool(
                    node.xpath(
                        ".//w:fldChar | .//w:instrText | .//w:ins | .//w:del | "
                        ".//w:moveFrom | .//w:moveTo | .//w:pPrChange | "
                        ".//w:rPrChange | .//w:numberingChange",
                        namespaces=NS,
                    )
                )
            else:
                group, level, container = self._odf_list(node)
                heading = (
                    int(node.get(tag("text:outline-level"), "1"))
                    if (node.tag == tag("text:h"))
                    else None
                )
                table = any(a.tag == tag("table:table-cell") for a in node.iterancestors())
                protected = bool(
                    node.xpath(
                        ".//text:change-start | .//text:change-end | .//text:change | "
                        ".//text:bookmark-ref | .//text:reference-ref | .//text:sequence-ref",
                        namespaces=NS,
                    )
                )
                if group:
                    style_name = container.get(tag("text:style-name"))
                    if not style_name:
                        style_name = next(
                            (
                                a.get(tag("text:style-name"))
                                for a in container.iterancestors()
                                if a.tag == tag("text:list") and a.get(tag("text:style-name"))
                            ),
                            "",
                        )
                    definition = self._odf_style(style_name, level)
                    fmt = (
                        FORMAT_FROM_ODF.get(definition.get(tag("style:num-format")))
                        if (definition is not None)
                        else None
                    )
                    if definition is not None and definition.tag == tag(
                        "text:list-level-style-bullet"
                    ):
                        fmt, template = "bullet", definition.get(tag("text:bullet-char"), "•")
                    elif definition is not None:
                        template = (
                            definition.get(tag("style:num-prefix"), "")
                            + "{n}"
                            + definition.get(tag("style:num-suffix"), "")
                        )
                    parent = node.getparent()
                    state = counters.setdefault(group, {})
                    key = (level, "item")
                    start = parent.get(tag("text:start-value"))
                    if state.get(key) is not parent:
                        default = (
                            int(definition.get(tag("text:start-value"), "1"))
                            if (definition is not None)
                            else 1
                        )
                        state[level] = int(start) if start else state.get(level, default - 1) + 1
                        state[key] = parent
                    count = state[level]
                    rendered = number_text(count, fmt)
                    known = rendered is not None or fmt == "bullet"
                    if definition is not None and (
                        int(definition.get(tag("text:display-levels"), "1")) > 1
                        or definition.getparent().get(tag("text:consecutive-numbering")) == "true"
                    ):
                        known = False
                    marker = (
                        template
                        if fmt == "bullet"
                        else (template or "{n}").replace("{n}", rendered or "?")
                    )
            result.append(
                {
                    "id": str(index),
                    "index": index,
                    "text": text,
                    "level": level,
                    "marker": marker,
                    "format": fmt,
                    "template": template,
                    "counter": count,
                    "group": group,
                    "heading": heading,
                    "table": table,
                    "preview_known": known,
                    "protected": protected,
                    "fonts": self._paragraph_fonts(node),
                    "languages": self._paragraph_languages(node),
                }
            )
        return result

    def _paragraph_fonts(self, node):
        names = set()
        if self.kind == "docx":
            for font in node.findall(".//w:rFonts", NS):
                names.update(
                    font.get(tag("w:" + key)) for key in ("ascii", "hAnsi", "eastAsia", "cs")
                )
        else:
            style_names = {item.get(tag("text:style-name")) for item in node.iter()}
            seen = set()
            while style_names:
                name = style_names.pop()
                if not name or name in seen:
                    continue
                seen.add(name)
                for root in (self.root, self.styles):
                    if root is None:
                        continue
                    for style in root.xpath(
                        ".//style:style[@style:name=$name]", namespaces=NS, name=name
                    ):
                        style_names.add(style.get(tag("style:parent-style-name")))
                        for props in style.findall(tag("style:text-properties")):
                            for key in (
                                "style:font-name",
                                "style:font-name-asian",
                                "style:font-name-complex",
                            ):
                                alias = props.get(tag(key))
                                if alias:
                                    faces = self.root.xpath(
                                        ".//style:font-face[@style:name=$name]",
                                        namespaces=NS,
                                        name=alias,
                                    )
                                    names.add(
                                        faces[0].get(tag("svg:font-family"), alias).strip("'\"")
                                    ) if faces else names.add(alias)
        names.discard(None)
        return sorted(names)

    def _paragraph_languages(self, node):
        languages = set()
        if self.kind == "docx":
            for language in node.findall(".//w:rPr/w:lang", NS):
                languages.add(language.get(tag("w:val")))
        else:
            names = {item.get(tag("text:style-name")) for item in node.iter()}
            seen = set()
            while names:
                name = names.pop()
                if not name or name in seen:
                    continue
                seen.add(name)
                for root in (self.root, self.styles):
                    if root is None:
                        continue
                    for style in root.xpath(
                        ".//style:style[@style:name=$name]", namespaces=NS, name=name
                    ):
                        names.add(style.get(tag("style:parent-style-name")))
                        for props in style.findall(tag("style:text-properties")):
                            language = props.get(tag("fo:language"))
                            country = props.get(tag("fo:country"))
                            if language:
                                languages.add(language + ("-" + country if country else ""))
        languages.discard(None)
        return sorted(languages)

    def compatibility(self, target="word"):
        if target not in TARGETS:
            raise ValueError("Unknown destination")
        paragraphs = self.paragraphs()
        issues = [{"code": code, "paragraph_ids": []} for code in self.warnings]
        if any(not p["preview_known"] for p in paragraphs):
            issues.append(
                {
                    "code": "complex-numbering",
                    "paragraph_ids": [p["id"] for p in paragraphs if not p["preview_known"]],
                }
            )
        if any(p["protected"] for p in paragraphs):
            issues.append(
                {
                    "code": "fields-revisions",
                    "paragraph_ids": [p["id"] for p in paragraphs if p["protected"]],
                }
            )
        if self.kind == "docx" and len(self.root.findall(".//w:sectPr", NS)) > 1:
            issues.append({"code": "sections", "paragraph_ids": []})
        if any(
            p["format"]
            in {"taiwaneseCounting", "ideographTraditional", "ideographLegalTraditional"}
            for p in paragraphs
        ):
            issues.append({"code": "cjk-numbering", "paragraph_ids": []})
        if target in {"libreoffice", "moda"}:
            fullwidth = [
                p["id"]
                for p in paragraphs
                if p["format"] == "decimalFullWidth"
                and not any(language.startswith(("zh", "ja", "ko")) for language in p["languages"])
            ]
            if fullwidth:
                issues.append({"code": "fullwidth-numbering", "paragraph_ids": fullwidth})
        fonts = set()
        for name in self.parts:
            if not name.endswith(".xml") or not (
                name.startswith("word/") or name in {"content.xml", "styles.xml"}
            ):
                continue
            root = self.roots.get(name)
            if root is None:
                root = self.parse(name)
            for node in root.iter():
                if node.tag == tag("w:rFonts"):
                    fonts.update(
                        node.get(tag("w:" + key)) for key in ("ascii", "hAnsi", "eastAsia", "cs")
                    )
                if node.tag == tag("style:font-face"):
                    fonts.add(node.get(tag("svg:font-family"), "").strip("'\""))
        fonts.discard(None)
        fonts.discard("")
        if fonts:
            issues.append({"code": "fonts", "paragraph_ids": [], "fonts": sorted(fonts)})
        if self.kind == "odt" and target in {"google", "word"}:
            issues.append({"code": "odt-conversion", "paragraph_ids": []})
        if target == "google":
            issues.append({"code": "google-local-check", "paragraph_ids": []})
        return {
            "target": target,
            "issues": issues,
            "fonts": sorted(fonts),
            "render_verified": False,
        }

    def snapshot(self, target="word"):
        return {
            "kind": self.kind,
            "paragraphs": self.paragraphs(),
            "compatibility": self.compatibility(target),
            "markers": marker_options(),
        }

    def apply(self, operations):
        if not isinstance(operations, list):
            raise ValueError("operations must be a list")
        if "signed" in self.warnings and operations:
            raise ValueError("Editing would invalidate this document's digital signature")
        for operation in operations:
            self._apply_one(operation)

    def _apply_one(self, operation):
        if not isinstance(operation, dict):
            raise ValueError("Each edit must be an object")
        ids = operation.get("ids")
        if not isinstance(ids, list) or not ids or not all(isinstance(i, str) for i in ids):
            raise ValueError("Select at least one paragraph")
        current = self.paragraphs()
        by_id = {p["id"]: p for p in current}
        if any(i not in by_id for i in ids):
            raise ValueError("Unknown paragraph selection")
        selected = {int(i) for i in ids}
        if operation.get("subtree"):
            for index in list(selected):
                base = current[index]["level"] or current[index]["heading"]
                if base:
                    for following in current[index + 1 :]:
                        depth = following["level"] or following["heading"]
                        if depth is not None and depth <= base:
                            break
                        selected.add(following["index"])
        level = operation.get("level")
        delta = operation.get("delta")
        if level is not None and (type(level) is not int or not 1 <= level <= 9):
            raise ValueError("Choose a level from 1 to 9")
        if delta is not None and (type(delta) is not int or delta not in {-1, 1}):
            raise ValueError("Level movement must be -1 or 1")
        marker = operation.get("marker")
        if marker is not None:
            if not isinstance(marker, dict) or marker.get("format") not in FORMATS:
                raise ValueError("Unknown marker format")
            template = marker.get("template")
            if not isinstance(template, str) or not 1 <= len(template) <= 80:
                raise ValueError("Marker text must contain 1 to 80 characters")
            if any(ord(c) < 32 for c in template) or re.search(r"%[1-9]", template):
                raise ValueError("Marker text cannot contain controls or Word placeholders")
            if marker["format"] != "bullet" and template.count("{n}") != 1:
                raise ValueError("Use {n} once for the automatic number")
            if marker["format"] == "bullet" and ("{n}" in template or len(template) != 1):
                raise ValueError("Choose one fixed symbol")
        mode = operation.get("counter", "preserve")
        if mode not in {"preserve", "restart", "start", "continue", "link"}:
            raise ValueError("Unknown counter mode")
        start = operation.get("start", 1)
        if type(start) is not int or not 1 <= start <= 32767:
            raise ValueError("Starting value must be between 1 and 32767")
        heading = operation.get("heading", "preserve")
        if heading not in {"preserve", "include", "exclude"}:
            raise ValueError("Unknown table-of-contents setting")
        continuation = operation.get("continue_from")
        if mode in {"continue", "link"} and (
            continuation not in by_id
            or int(continuation) >= min(selected)
            or by_id[continuation]["counter"] is None
        ):
            raise ValueError("Choose an earlier numbered paragraph to continue from")
        prefix = operation.get("remove_prefix", False)
        if type(prefix) is not bool:
            raise ValueError("remove_prefix must be true or false")
        fonts = operation.get("fonts", {})
        if not isinstance(fonts, dict) or any(key not in {"latin", "eastAsia"} for key in fonts):
            raise ValueError("Choose Chinese and/or Latin fonts")
        for font in fonts.values():
            if (
                not isinstance(font, str)
                or not font.strip()
                or len(font) > 80
                or any(ord(c) < 32 for c in font)
            ):
                raise ValueError("Font names must contain 1 to 80 characters")
        language = operation.get("language")
        if language not in {None, "zh-TW", "en-US"}:
            raise ValueError("Choose Traditional Chinese or English as the paragraph language")
        group_cache = {}
        for index in sorted(selected):
            before, node = current[index], self.nodes[index]
            if before["protected"]:
                raise ValueError(
                    "This paragraph contains fields or tracked changes; resolve them first"
                )
            new_level = before["level"] or 1
            if mode == "link" and level is None and delta is None:
                new_level = by_id[continuation]["level"]
            if delta is not None:
                new_level += delta
            elif level is not None:
                if operation.get("subtree"):
                    anchor = min(int(i) for i in ids)
                    new_level += level - (current[anchor]["level"] or 1)
                else:
                    new_level = level
            if not 1 <= new_level <= 9:
                raise ValueError("The selected items would move outside levels 1 to 9")
            if prefix:
                self._trim_marker(node)
            number_edit = (
                marker is not None or level is not None or delta is not None or mode != "preserve"
            )
            if number_edit:
                actual_marker = marker or self._existing_marker(
                    by_id[continuation] if mode == "link" else before, new_level
                )
                if mode == "link":
                    reference = by_id[continuation]
                    source_marker = self._existing_marker(reference, reference["level"])
                    if new_level != reference["level"] or (
                        marker is not None
                        and any(marker[key] != source_marker[key] for key in ("format", "template"))
                    ):
                        raise ValueError(
                            "Linked continuation must use the source list level and marker"
                        )
                    actual_marker = source_marker
                if mode in {"continue", "link"}:
                    start_value = by_id[continuation]["counter"] + 1
                elif mode in {"restart", "start"}:
                    start_value = 1 if mode == "restart" else start
                else:
                    start_value = before["counter"] or 1
                key = (
                    before["group"] if mode == "preserve" else "explicit-sequence",
                    new_level,
                    actual_marker["format"],
                    actual_marker["template"],
                )
                # Non-adjacent selections remain independent. This prevents a local
                # change from silently continuing across an unselected list item.
                previous = group_cache.get(key)
                if previous and previous["last"] != index - 1:
                    previous = None
                if self.kind == "docx":
                    group = self._edit_docx(
                        node,
                        before,
                        new_level,
                        actual_marker,
                        start_value,
                        reference["group"]
                        if mode == "link"
                        else previous["group"]
                        if previous
                        else None,
                        len(selected),
                    )
                else:
                    group = self._edit_odt(
                        node,
                        before,
                        new_level,
                        actual_marker,
                        start_value,
                        previous["group"] if previous else None,
                        len(selected),
                        int(continuation) if mode == "link" else None,
                    )
                group_cache[key] = {"group": group, "last": index}
            if heading != "preserve":
                self._heading(node, new_level, heading == "include")
            if fonts or language:
                self._set_fonts(node, fonts, language)
            self.changed.add(self.main)

    def _set_fonts(self, node, fonts, language=None):
        if self.kind == "docx":
            for run in node.xpath(".//w:r[not(ancestor::w:txbxContent)]", namespaces=NS):
                properties = run.find(tag("w:rPr"))
                if properties is None:
                    properties = element("w:rPr")
                    run.insert(0, properties)
                rfonts = properties.find(tag("w:rFonts"))
                if rfonts is None:
                    rfonts = element("w:rFonts")
                    position = 1 if properties.find(tag("w:rStyle")) is not None else 0
                    properties.insert(position, rfonts)
                for script, name in fonts.items():
                    for attribute in ("ascii", "hAnsi") if script == "latin" else ("eastAsia",):
                        rfonts.set(tag("w:" + attribute), name.strip())
                        rfonts.attrib.pop(tag("w:" + attribute + "Theme"), None)
                if language:
                    language_node = child(properties, "w:lang")
                    language_node.set(tag("w:val"), language)
                    if language == "zh-TW":
                        language_node.set(tag("w:eastAsia"), language)
            return
        automatic = self.root.find(tag("office:automatic-styles"))
        if automatic is None:
            automatic = element("office:automatic-styles")
            self.root.insert(self.root.index(self.root.find(tag("office:body"))), automatic)
        faces = self.root.find(tag("office:font-face-decls"))
        if faces is None:
            faces = element("office:font-face-decls")
            self.root.insert(self.root.index(automatic), faces)
        aliases = {}
        used_names = set(self.root.xpath(".//@style:name", namespaces=NS))
        for script, name in fonts.items():
            alias = "DocxFixFont" + str(len(used_names))
            while alias in used_names:
                alias += "X"
            used_names.add(alias)
            face = element("style:font-face", style__name=alias)
            face.set(tag("svg:font-family"), name.strip())
            faces.append(face)
            aliases[script] = alias
        for item in (node, *node.iterdescendants(tag("text:span"))):
            if any(
                a.tag in {tag("text:note"), tag("draw:frame"), tag("office:annotation")}
                for a in item.iterancestors()
            ):
                continue
            name = "DocxFixText" + str(len(used_names))
            while name in used_names:
                name += "X"
            used_names.add(name)
            style = element("style:style", style__name=name)
            style.set(tag("style:family"), "paragraph" if item is node else "text")
            parent = item.get(tag("text:style-name"))
            if parent:
                style.set(tag("style:parent-style-name"), parent)
            props = element("style:text-properties")
            for script, alias in aliases.items():
                props.set(
                    tag("style:font-name" if script == "latin" else "style:font-name-asian"), alias
                )
            if language:
                code, country = language.split("-")
                props.set(tag("fo:language"), code)
                props.set(tag("fo:country"), country)
            style.append(props)
            automatic.append(style)
            item.set(tag("text:style-name"), name)

    def _existing_marker(self, before, level):
        if before["format"] and before["template"]:
            template = re.sub(r"%[1-9]", "{n}", before["template"])
            if template.count("{n}") == 1 or before["format"] == "bullet":
                return {"format": before["format"], "template": template}
            raise ValueError("Choose a marker explicitly for this compound numbering style")
        if before["group"]:
            raise ValueError(
                "Choose a marker explicitly; the existing list definition cannot be resolved"
            )
        return {"format": "decimal", "template": "{n}."}

    def _trim_marker(self, node):
        # Detection is exact and conservative; users explicitly opt into removal.
        from docxfix.detect import ParagraphSnapshot, detect_candidates

        text = self.text(node)
        candidates = detect_candidates((ParagraphSnapshot(text),), "auto").candidates
        prefix = candidates[0].consumed_prefix if candidates else ""
        if not prefix:
            return
        if self.kind == "docx":
            # Raw lxml nodes do not have python-docx generated accessors.
            # Trim the same safe node types directly, including hyperlink text.
            remaining = len(prefix)
            for item in node.xpath(
                ".//w:r/w:t | .//w:r/w:tab | .//w:r/w:br | .//w:r/w:cr", namespaces=NS
            ):
                if not remaining:
                    break
                if item.tag == tag("w:t"):
                    consumed = min(remaining, len(item.text or ""))
                    item.text = (item.text or "")[consumed:]
                    item.set(tag("xml:space"), "preserve")
                    remaining -= consumed
                elif item.tag in {tag("w:tab"), tag("w:cr")} or (
                    item.tag == tag("w:br")
                    and item.get(tag("w:type"), "textWrapping") == "textWrapping"
                ):
                    item.getparent().remove(item)
                    remaining -= 1
        else:
            self._trim_odf_text(node, len(prefix))

    def _trim_odf_text(self, node, remaining):
        if node.text and remaining:
            used = min(len(node.text), remaining)
            node.text = node.text[used:]
            remaining -= used
        for item in list(node):
            if not remaining:
                break
            if item.tag in {tag("text:s"), tag("text:tab"), tag("text:line-break")}:
                size = int(item.get(tag("text:c"), "1")) if item.tag == tag("text:s") else 1
                used = min(size, remaining)
                remaining -= used
                if used == size:
                    item.tag = tag("text:span")
                    item.attrib.clear()
                    item.text = ""
                else:
                    item.set(tag("text:c"), str(size - used))
            elif item.tag not in {tag("draw:frame"), tag("text:note")}:
                remaining = self._trim_odf_text(item, remaining)
            if item.tail and remaining:
                used = min(len(item.tail), remaining)
                item.tail = item.tail[used:]
                remaining -= used
        return remaining

    def _edit_docx(self, node, before, level, marker, start, group, selected_count=1):
        if self.numbering is None:
            self._create_numbering_part()
        if group is None:
            group = str(
                max(
                    (int(n.get(tag("w:numId"))) for n in self.numbering.findall(tag("w:num"))),
                    default=0,
                )
                + 1
            )
            abstract_id = str(
                max(
                    (
                        int(n.get(tag("w:abstractNumId")))
                        for n in self.numbering.findall(tag("w:abstractNum"))
                    ),
                    default=0,
                )
                + 1
            )
            abstract = element("w:abstractNum", w__abstractNumId=abstract_id)
            abstract.append(element("w:multiLevelType", w__val="multilevel"))
            # Each local instance owns its definition: shared source templates stay intact.
            for depth in range(9):
                original, _ = self._wlevel(before["group"], depth)
                definition = (
                    deepcopy(original) if original is not None else element("w:lvl", w__ilvl=depth)
                )
                if depth == level - 1:
                    picture = definition.find(tag("w:lvlPicBulletId"))
                    if picture is not None:
                        definition.remove(picture)
                    if before["format"] == "bullet" and marker["template"] != before["template"]:
                        rfonts = definition.find("w:rPr/w:rFonts", NS)
                        if rfonts is not None:
                            rfonts.getparent().remove(rfonts)
                    child(definition, "w:start").set(tag("w:val"), str(start))
                    child(definition, "w:numFmt").set(tag("w:val"), marker["format"])
                    child(definition, "w:lvlText").set(
                        tag("w:val"), marker["template"].replace("{n}", f"%{level}")
                    )
                    child(definition, "w:suff").set(tag("w:val"), "tab")
                    if marker["format"] == "decimalFullWidth":
                        language = child(child(definition, "w:rPr"), "w:lang")
                        language.set(tag("w:val"), "zh-TW")
                        language.set(tag("w:eastAsia"), "zh-TW")
                    props = child(definition, "w:pPr")
                    indent = child(props, "w:ind")
                    for attribute in (
                        "firstLine",
                        "firstLineChars",
                        "hangingChars",
                        "leftChars",
                        "startChars",
                    ):
                        indent.attrib.pop(tag("w:" + attribute), None)
                    sizes = [
                        float(item.get(tag("w:val"))) / 2
                        for item in node.findall(".//w:rPr/w:sz", NS)
                    ]
                    width = _label_width(marker, start, selected_count, max(sizes, default=16))
                    left = (level - 1) * 360 + width
                    indent.set(tag("w:left"), str(left))
                    indent.set(tag("w:hanging"), str(width))
                    tabs = child(props, "w:tabs")
                    for tab_node in list(tabs):
                        tabs.remove(tab_node)
                    tabs.append(element("w:tab", w__val="num", w__pos=left))
                elif original is None:
                    definition.extend(
                        (
                            element("w:start", w__val="1"),
                            element("w:numFmt", w__val="decimal"),
                            element("w:lvlText", w__val=f"%{depth + 1}."),
                        )
                    )
                abstract.append(definition)
            first_num = self.numbering.find(tag("w:num"))
            if first_num is None:
                self.numbering.append(abstract)
            else:
                first_num.addprevious(abstract)
            concrete = element("w:num", w__numId=group)
            concrete.append(element("w:abstractNumId", w__val=abstract_id))
            self.numbering.append(concrete)
        props = node.find(tag("w:pPr"))
        if props is None:
            props = element("w:pPr")
            node.insert(0, props)
        num_props = child(props, "w:numPr")
        num_props.clear()
        num_props.extend((element("w:ilvl", w__val=level - 1), element("w:numId", w__val=group)))
        # Direct indentation overrides a list level; update only for a numbering edit.
        definition, _ = self._wlevel(group, level - 1)
        for name in ("w:ind", "w:tabs"):
            existing = props.find(tag(name))
            if existing is not None:
                props.remove(existing)
            replacement = definition.find(f"w:pPr/{name}", NS)
            if replacement is not None:
                props.append(deepcopy(replacement))
        self.changed.add("word/numbering.xml")
        return group

    def _create_numbering_part(self):
        self.numbering = ET.Element(tag("w:numbering"), nsmap={"w": NS["w"]})
        self.roots["word/numbering.xml"] = self.numbering
        relations = self.parse("word/_rels/document.xml.rels")
        rel_ns = "http://schemas.openxmlformats.org/package/2006/relationships"
        rel_id = "rIdDocxFix"
        while any(n.get("Id") == rel_id for n in relations):
            rel_id += "X"
        ET.SubElement(
            relations,
            f"{{{rel_ns}}}Relationship",
            Id=rel_id,
            Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering",
            Target="numbering.xml",
        )
        types = self.parse("[Content_Types].xml")
        ET.SubElement(
            types,
            "{http://schemas.openxmlformats.org/package/2006/content-types}Override",
            PartName="/word/numbering.xml",
            ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml",
        )
        self.changed.update({"word/_rels/document.xml.rels", "[Content_Types].xml"})

    def _edit_odt(
        self, node, before, level, marker, start, previous, selected_count=1, linked_target=None
    ):
        if before["group"]:
            self._flatten_odt_list(node)
        if linked_target is not None and previous is None:
            target_lists = [
                a for a in self.nodes[linked_target].iterancestors() if a.tag == tag("text:list")
            ]
            if not target_lists:
                raise ValueError("Use an independent starting number for this legacy ODT list")
            target_list = target_lists[0]
            previous = target_list.get(tag("xml:id"))
            if not previous:
                previous = "DocxFixContinue" + str(linked_target)
                used = set(self.root.xpath(".//@xml:id", namespaces=NS))
                while previous in used:
                    previous += "X"
                target_list.set(tag("xml:id"), previous)
        parent = node.getparent()
        old_id = None
        old_previous = None
        lists = [a for a in node.iterancestors() if a.tag == tag("text:list")]
        if lists:
            old_id = lists[0].get(tag("xml:id"))
            old_previous = lists[0].get(tag("text:continue-list"))
            wrapper = lists[-1]
            parent = wrapper.getparent()
            position = parent.index(wrapper)
            node.getparent().remove(node)
            parent.remove(wrapper)
            parent.insert(position, node)
        if parent.tag == tag("text:numbered-paragraph"):
            wrapper = parent
            old_id = wrapper.get(tag("xml:id"))
            parent = wrapper.getparent()
            position = parent.index(wrapper)
            wrapper.remove(node)
            parent.remove(wrapper)
            parent.insert(position, node)
        automatic = self.root.find(tag("office:automatic-styles"))
        if automatic is None:
            automatic = element("office:automatic-styles")
            self.root.insert(self.root.index(self.root.find(tag("office:body"))), automatic)
        existing = set(self.root.xpath(".//@style:name | .//@xml:id", namespaces=NS))
        name = f"DocxFixList{len(existing)}"
        while name in existing:
            name += "X"
        style = element("text:list-style", style__name=name)
        if marker["format"] == "bullet":
            definition = element("text:list-level-style-bullet", text__level=level)
            definition.set(tag("text:bullet-char"), marker["template"])
        else:
            prefix, suffix = marker["template"].split("{n}")
            definition = element("text:list-level-style-number", text__level=level)
            definition.set(tag("style:num-format"), ODF_FORMATS[marker["format"]])
            definition.set(tag("style:num-prefix"), prefix)
            definition.set(tag("style:num-suffix"), suffix)
            definition.set(tag("text:start-value"), str(start))
        props = element("style:list-level-properties")
        props.set(tag("text:list-level-position-and-space-mode"), "label-alignment")
        align = element("style:list-level-label-alignment")
        align.set(tag("text:label-followed-by"), "listtab")
        width_cm = _label_width(marker, start, selected_count) / (1440 / 2.54)
        left = (level - 1) * 0.635 + width_cm
        align.set(tag("text:list-tab-stop-position"), f"{left:.3f}cm")
        align.set(tag("fo:margin-left"), f"{left:.3f}cm")
        align.set(tag("fo:text-indent"), f"-{width_cm:.3f}cm")
        props.append(align)
        definition.append(props)
        if marker["format"] == "decimalFullWidth":
            text_props = element("style:text-properties")
            for attribute, text in (
                ("fo:language", "zh"),
                ("fo:country", "TW"),
                ("style:language-asian", "zh"),
                ("style:country-asian", "TW"),
            ):
                text_props.set(tag(attribute), text)
            definition.append(text_props)
        style.append(definition)
        automatic.append(style)
        # Use modern ODF lists rather than deprecated numbered-paragraph elements.
        outer = element("text:list")
        outer.set(tag("text:style-name"), name)
        outer.set(tag("xml:id"), old_id or name + "Root")
        current_list = outer
        for _ in range(level - 1):
            empty_item = element("text:list-item")
            nested = element("text:list")
            nested.set(tag("text:style-name"), name)
            empty_item.append(nested)
            current_list.append(empty_item)
            current_list = nested
        list_id = old_id if old_id and level == 1 else name + "Sequence"
        current_list.set(tag("xml:id"), list_id)
        if previous:
            current_list.set(tag("text:continue-list"), previous)
        item = element("text:list-item")
        if not previous:
            item.set(tag("text:start-value"), str(start))
        position = parent.index(node)
        parent.remove(node)
        item.append(node)
        current_list.append(item)
        parent.insert(position, outer)
        if old_id:
            for follower in self.root.xpath(
                ".//text:list[@text:continue-list=$id]", namespaces=NS, id=old_id
            ):
                # A moved item leaves its former counter domain. The remaining
                # source list continues from its preceding source item instead.
                reference = old_previous if level != before["level"] else list_id
                if reference:
                    follower.set(tag("text:continue-list"), reference)
                else:
                    follower.attrib.pop(tag("text:continue-list"), None)
        return list_id

    def _flatten_odt_list(self, node):
        """Split an affected list into equivalent one-item lists, retaining inline nodes.

        This permits moving one item without moving its descendants. Multi-paragraph
        items retain their grouping and are rejected for a partial selection.
        """
        ancestors = [a for a in node.iterancestors() if a.tag == tag("text:list")]
        if not ancestors:
            return
        root_list = ancestors[-1]
        items = []

        def collect(container, depth, inherited_style):
            style = container.get(tag("text:style-name"), inherited_style)
            definition = self._odf_style(style, depth)
            if definition is not None and int(definition.get(tag("text:display-levels"), "1")) > 1:
                raise ValueError("This ODT list uses compound ancestor numbers; keep its structure")
            if (
                definition is not None
                and definition.getparent().get(tag("text:consecutive-numbering")) == "true"
            ):
                raise ValueError(
                    "This ODT list uses consecutive numbering across levels; keep its structure"
                )
            for item in container:
                if item.tag != tag("text:list-item"):
                    raise ValueError(
                        "This ODT list contains a list header; edit a simpler selection"
                    )
                blocks = [n for n in item if n.tag != tag("text:list")]
                if not blocks and item.find(tag("text:list")) is not None:
                    for sub in item.findall(tag("text:list")):
                        collect(sub, depth + 1, style)
                    continue
                if len(blocks) != 1 or blocks[0].tag not in {tag("text:p"), tag("text:h")}:
                    raise ValueError(
                        "This ODT item contains multiple paragraphs or a table; keep its structure"
                    )
                items.append((blocks[0], depth, style, item.get(tag("text:start-value"))))
                for sub in item.findall(tag("text:list")):
                    collect(sub, depth + 1, style)

        collect(root_list, 1, "")
        parent, position = root_list.getparent(), root_list.getparent().index(root_list)
        previous = {}
        old_id = root_list.get(tag("xml:id"))
        old_continuation = root_list.get(tag("text:continue-list"))
        existing_ids = set(self.root.xpath(".//@xml:id", namespaces=NS))
        if not old_continuation and root_list.get(tag("text:continue-numbering")) == "true":
            prior = root_list.xpath(
                "preceding::text:list[@text:style-name=$name]",
                namespaces=NS,
                name=root_list.get(tag("text:style-name"), ""),
            )
            if prior:
                target = prior[-1]
                old_continuation = target.get(tag("xml:id"))
                if not old_continuation:
                    old_continuation = "DocxFixPreviousList"
                    while old_continuation in existing_ids:
                        old_continuation += "X"
                    target.set(tag("xml:id"), old_continuation)
                    existing_ids.add(old_continuation)
        external_followers = (
            self.root.xpath(".//text:list[@text:continue-list=$id]", namespaces=NS, id=old_id)
            if old_id
            else []
        )
        for offset, (paragraph, depth, style, start) in enumerate(items):
            outer = element("text:list")
            outer.set(tag("text:style-name"), style)
            current = outer
            for _ in range(depth - 1):
                empty_item, nested = element("text:list-item"), element("text:list")
                empty_item.append(nested)
                current.append(empty_item)
                current = nested
            list_id = f"DocxFixSplit{len(self.nodes)}x{self.nodes.index(paragraph)}"
            while list_id in existing_ids:
                list_id += "X"
            existing_ids.add(list_id)
            if offset == 0 and old_id:
                outer.set(tag("xml:id"), old_id)
                if depth == 1:
                    list_id = old_id
            current.set(tag("xml:id"), list_id)
            if depth in previous and not start:
                current.set(tag("text:continue-list"), previous[depth])
            elif depth == 1 and old_continuation and not start:
                current.set(tag("text:continue-list"), old_continuation)
            previous[depth] = list_id
            for lower in list(previous):
                if lower > depth:
                    del previous[lower]
            item = element("text:list-item")
            if start:
                item.set(tag("text:start-value"), start)
            paragraph.getparent().remove(paragraph)
            item.append(paragraph)
            current.append(item)
            parent.insert(position + offset, outer)
        parent.remove(root_list)
        if old_id and 1 in previous:
            for follower in external_followers:
                follower.set(tag("text:continue-list"), previous[1])

    def _heading(self, node, level, include):
        if self.kind == "docx":
            props = node.find(tag("w:pPr"))
            if props is None:
                props = element("w:pPr")
                node.insert(0, props)
            child(props, "w:outlineLvl").set(tag("w:val"), str(level - 1 if include else 9))
        else:
            node.tag = tag("text:h" if include else "text:p")
            node.attrib.pop(tag("text:outline-level"), None)
            if include:
                node.set(tag("text:outline-level"), str(level))

    def save(self, target):
        target = Path(target).resolve()
        if target == self.path.resolve() or target.exists():
            raise ValueError("Save to a new file; the original is never overwritten")
        if target.suffix.lower() != self.path.suffix.lower():
            raise ValueError("Keep the original document format")
        if self.kind == "odt":
            ids = self.root.xpath(".//@xml:id", namespaces=NS)
            if len(ids) != len(set(ids)):
                raise ValueError("Duplicate ODT XML IDs would break document references")
        target.parent.mkdir(parents=True, exist_ok=True)
        handle, temporary_name = tempfile.mkstemp(dir=target.parent, suffix=".tmp")
        os.close(handle)
        temporary = Path(temporary_name)
        try:
            if self.kind == "docx":
                for name in self.changed:
                    _order_word_properties(self.roots[name])
            with ZipFile(temporary, "w") as output:
                for entry in self.entries:
                    data = (
                        xml_bytes(self.roots[entry.filename])
                        if entry.filename in self.changed
                        else self.parts[entry.filename]
                    )
                    output.writestr(
                        entry,
                        data,
                        compress_type=ZIP_STORED
                        if entry.filename == "mimetype"
                        else entry.compress_type,
                    )
                existing = set(self.parts)
                for name in sorted(self.changed - existing):
                    output.writestr(name, xml_bytes(self.roots[name]))
            with ZipFile(temporary) as check:
                if check.testzip():
                    raise ValueError("Output package failed its integrity check")
                for name, data in self.parts.items():
                    if name not in self.changed and check.read(name) != data:
                        raise ValueError(f"Unchanged document part was modified: {name}")
            # Atomic publication only after XML and ZIP validation.
            os.link(temporary, target)
        finally:
            temporary.unlink(missing_ok=True)
        return {
            "changed_parts": sorted(self.changed),
            "preserved_parts": len(self.parts.keys() - self.changed),
            "input_sha256": hashlib.sha256(self.path.read_bytes()).hexdigest(),
            "output_sha256": hashlib.sha256(target.read_bytes()).hexdigest(),
            "render_verified": False,
        }
