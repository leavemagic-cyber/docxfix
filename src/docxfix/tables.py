"""Conservative repairs for Word tables that refuse to flow across pages."""

from __future__ import annotations

from dataclasses import asdict, dataclass
from typing import Literal

from docx.document import Document as DocumentObject
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.table import Table, _Row

RowPolicy = Literal["allow_split", "keep_together", "preserve"]


@dataclass(frozen=True, slots=True)
class TableRepairOptions:
    """Explicit table-pagination choices shown by the UI."""

    repeat_header_rows: int = 1
    row_policy: RowPolicy = "allow_split"
    make_inline: bool = True
    relax_exact_row_heights: bool = True
    clear_paragraph_page_locks: bool = True

    def __post_init__(self) -> None:
        if self.repeat_header_rows < 0:
            raise ValueError("repeat_header_rows cannot be negative")
        if self.row_policy not in ("allow_split", "keep_together", "preserve"):
            raise ValueError(f"Unknown row policy: {self.row_policy}")


@dataclass(frozen=True, slots=True)
class TableRepairReport:
    table_index: int
    repeated_header_rows: int
    row_policies_changed: int
    exact_heights_relaxed: int
    paragraph_locks_removed: int
    floating_position_removed: bool

    def to_dict(self) -> dict[str, object]:
        return asdict(self)


@dataclass(frozen=True, slots=True)
class TableScan:
    table_index: int
    rows: int
    columns: int
    repeated_header_rows: int
    rows_preventing_split: int
    exact_row_heights: int
    paragraph_page_locks: int
    floating: bool

    @property
    def may_block_pagination(self) -> bool:
        return bool(
            self.floating
            or self.exact_row_heights
            or self.paragraph_page_locks
            or self.rows_preventing_split == self.rows > 0
        )

    def to_dict(self) -> dict[str, object]:
        return {**asdict(self), "may_block_pagination": self.may_block_pagination}


def _remove_children(parent, tag: str) -> int:
    children = list(parent.findall(qn(tag)))
    for child in children:
        parent.remove(child)
    return len(children)


def _set_repeat_header(row: _Row, enabled: bool) -> bool:
    tr_pr = row._tr.get_or_add_trPr()
    existing = list(tr_pr.findall(qn("w:tblHeader")))
    if enabled:
        if existing:
            return False
        element = OxmlElement("w:tblHeader")
        element.set(qn("w:val"), "1")
        tr_pr.append(element)
        return True
    for element in existing:
        tr_pr.remove(element)
    return bool(existing)


def _set_row_policy(row: _Row, policy: RowPolicy) -> bool:
    if policy == "preserve":
        return False
    tr_pr = row._tr.get_or_add_trPr()
    existing = list(tr_pr.findall(qn("w:cantSplit")))
    if policy == "allow_split":
        for element in existing:
            tr_pr.remove(element)
        return bool(existing)
    if existing:
        return False
    element = OxmlElement("w:cantSplit")
    element.set(qn("w:val"), "1")
    tr_pr.append(element)
    return True


def _relax_exact_height(row: _Row) -> int:
    changed = 0
    tr_pr = row._tr.get_or_add_trPr()
    for height in tr_pr.findall(qn("w:trHeight")):
        if height.get(qn("w:hRule")) == "exact":
            height.set(qn("w:hRule"), "atLeast")
            changed += 1
    return changed


def _clear_cell_paragraph_locks(row: _Row) -> int:
    changed = 0
    for cell in row.cells:
        for paragraph in cell.paragraphs:
            p_pr = paragraph._p.pPr
            if p_pr is None:
                continue
            for tag in ("w:keepNext", "w:keepLines", "w:pageBreakBefore"):
                changed += _remove_children(p_pr, tag)
    return changed


def repair_table(
    table: Table,
    options: TableRepairOptions,
    *,
    table_index: int = 0,
) -> TableRepairReport:
    """Repair one table without altering cell text or merging it with another table."""

    tbl_pr = table._tbl.tblPr
    floating_removed = bool(_remove_children(tbl_pr, "w:tblpPr")) if options.make_inline else False
    repeated = min(options.repeat_header_rows, len(table.rows))
    row_changes = 0
    height_changes = 0
    lock_changes = 0

    for index, row in enumerate(table.rows):
        _set_repeat_header(row, index < repeated)
        row_changes += int(_set_row_policy(row, options.row_policy))
        if options.relax_exact_row_heights:
            height_changes += _relax_exact_height(row)
        if options.clear_paragraph_page_locks:
            lock_changes += _clear_cell_paragraph_locks(row)

    return TableRepairReport(
        table_index=table_index,
        repeated_header_rows=repeated,
        row_policies_changed=row_changes,
        exact_heights_relaxed=height_changes,
        paragraph_locks_removed=lock_changes,
        floating_position_removed=floating_removed,
    )


def repair_tables(
    document: DocumentObject,
    options: TableRepairOptions | None = None,
) -> tuple[TableRepairReport, ...]:
    """Apply the selected pagination policy to every table in a document."""

    resolved = options or TableRepairOptions()
    return tuple(
        repair_table(table, resolved, table_index=index)
        for index, table in enumerate(document.tables)
    )


def scan_tables(document: DocumentObject) -> tuple[TableScan, ...]:
    """Report pagination-related table properties without changing the document."""

    scans: list[TableScan] = []
    for table_index, table in enumerate(document.tables):
        header_rows = 0
        cant_split = 0
        exact_heights = 0
        page_locks = 0
        for row in table.rows:
            tr_pr = row._tr.trPr
            if tr_pr is None:
                continue
            header_rows += int(bool(tr_pr.findall(qn("w:tblHeader"))))
            cant_split += int(bool(tr_pr.findall(qn("w:cantSplit"))))
            exact_heights += sum(
                height.get(qn("w:hRule")) == "exact" for height in tr_pr.findall(qn("w:trHeight"))
            )
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    p_pr = paragraph._p.pPr
                    if p_pr is None:
                        continue
                    page_locks += sum(
                        bool(p_pr.findall(qn(tag)))
                        for tag in ("w:keepNext", "w:keepLines", "w:pageBreakBefore")
                    )
        columns = max((len(row.cells) for row in table.rows), default=0)
        scans.append(
            TableScan(
                table_index=table_index,
                rows=len(table.rows),
                columns=columns,
                repeated_header_rows=header_rows,
                rows_preventing_split=cant_split,
                exact_row_heights=exact_heights,
                paragraph_page_locks=page_locks,
                floating=bool(table._tbl.tblPr.findall(qn("w:tblpPr"))),
            )
        )
    return tuple(scans)
