"use strict";

const translations = {
  zh: {
    localOnly: "只在你的電腦處理",
    closeApp: "關閉",
    closedTitle: "DocxFix 已關閉",
    closedCopy: "現在可以關閉這個分頁；原始 Word 檔沒有被移動。",
    eyebrow: "WORD 結構修復",
    heroTitle: "把土法排版，修回真正的 Word 結構。",
    heroCopy: "把手打題號、空白鍵對齊與亂分節，修成能自動更新的 Word 結構；不改內容、不上傳、永遠另存新檔。",
    step1Title: "放入 Word 檔",
    step1Copy: "只接受 .docx，檔案不會離開這台電腦。",
    dropTitle: "拖進來，或點這裡選檔",
    dropHint: "最大 50 MB · 原檔不會被覆寫",
    changeFile: "換一個",
    step2Title: "確認一下怎麼修",
    step2Copy: "已選好最符合的題號；通常直接按最下面的按鈕就可以。",
    ruleLabel: "題號規則",
    changeRule: "更換題號",
    hideRules: "收起",
    importRule: "匯入規則包",
    exportRule: "匯出目前規則",
    rulePackHelp: "JSON 規則包可以分享給同事，也能套用不同學校、公司或國家的題號。",
    customRule: "自訂規則",
    ruleImported: (name) => `已載入規則：${name}`,
    invalidRule: "這個規則包無法使用。",
    noNumbering: "不改題號",
    noNumberingCopy: "保留目前題號，只處理其他版面問題。",
    tocTitle: "自動建立目錄",
    tocCopy: "使用真正的標題層級，之後可在 Word 更新。",
    pageTitle: "頁碼怎麼處理？",
    pageCopy: "預設不改；也可全文連續，或自己分封面、前置頁與本文。",
    pagePreserve: "不要改",
    pageContinuous: "全文連續",
    pageSplit: "分段自選",
    pageFormat: "頁碼樣式",
    numberStarts: "從幾開始",
    decimalNumbers: "1, 2, 3",
    lowerRomanNumbers: "i, ii, iii",
    upperRomanNumbers: "I, II, III",
    tableTitle: "修好表格跨頁",
    tableCopy: "讓表格自然接到下一頁，並重複表頭。",
    frontStarts: "前置頁從這裡開始",
    bodyStarts: "本文從這裡開始",
    tocBefore: "目錄放在這段之前",
    frontFormat: "前置頁樣式",
    frontNumberStarts: "前置頁從幾開始",
    bodyFormat: "本文頁碼樣式",
    bodyNumberStarts: "本文從幾開始",
    boundaryHelp: "不用懂分節符號，只要看段落文字選位置。",
    reviewTitle: "檢查將修改的內容",
    rowPolicy: "一列遇到換頁時",
    allowSplit: "內容太長才拆開",
    keepTogether: "整列移到下一頁",
    repeatHeader: "每頁重複第一列表頭",
    step3Title: "下載修好的副本",
    step3Copy: "先保留原檔；不喜歡可直接丟掉新檔。",
    fixButton: "修好並下載副本",
    resultTitle: "副本已修好",
    resultCopy: "下載已開始；原檔完全沒有動，修復報告也已備妥。",
    downloadAgain: "再下載一次",
    downloadReport: "下載修復報告",
    repairSummary: ({ numbering, indents, tables }) =>
      `原生題號 ${numbering} · 真正縮排 ${indents} · 表格 ${tables}`,
    trustLocal: "本機離線處理",
    trustCopy: "永遠另存新檔",
    trustNoAi: "不需要 AI 模型",
    footerCopy: "讓 Word 排版不再靠空白鍵。",
    automatic: "自動判斷",
    automaticCopy: "依文件中的題號自動選擇最合適的規則。",
    recommended: "推薦",
    scanning: "正在檢查排版，沒有上傳到網路…",
    fixing: "正在建立修好的副本…",
    scanReady: ({ changes, tables }) => `找到 ${changes} 個排版項目、${tables} 個表格`,
    detected: (name) => `判斷為：${name}`,
    changes: ({ selected, total }) => `${selected} / ${total}`,
    noChanges: "沒有找到可安全自動修改的題號或空白。",
    noParagraphs: "找不到可用的段落位置。",
    invalidFile: "請選擇 .docx 檔案。",
    tooLarge: "檔案超過 50 MB。",
    chooseBoundaries: "請確認前置頁與本文開始的位置。",
    genericError: "處理失敗，請保留原檔並再試一次。",
  },
  en: {
    localOnly: "Processed only on this computer",
    closeApp: "Close",
    closedTitle: "DocxFix is closed",
    closedCopy: "You can close this tab now. Your original Word file was not moved.",
    eyebrow: "WORD STRUCTURE REPAIR",
    heroTitle: "Turn manual Word hacks into real structure.",
    heroCopy: "Convert typed numbering, spacebar alignment, and broken sections into Word structure that can update itself. No rewriting, no upload, always a new copy.",
    step1Title: "Drop in a Word file",
    step1Copy: "DOCX only. Your file never leaves this computer.",
    dropTitle: "Drop it here, or click to choose",
    dropHint: "Up to 50 MB · the original is never overwritten",
    changeFile: "Choose another",
    step2Title: "Quick check before fixing",
    step2Copy: "The closest numbering rule is already selected. Usually, you can go straight to the button below.",
    ruleLabel: "Numbering rule",
    changeRule: "Change",
    hideRules: "Hide",
    importRule: "Import rule pack",
    exportRule: "Export current rule",
    rulePackHelp: "Share a JSON rule pack with a team, school, company, or another locale.",
    customRule: "Custom rule",
    ruleImported: (name) => `Rule loaded: ${name}`,
    invalidRule: "This rule pack cannot be used.",
    noNumbering: "Keep current numbering",
    noNumberingCopy: "Leave numbering untouched and repair only the other layout issues.",
    tocTitle: "Create a table of contents",
    tocCopy: "Uses real outline levels that Word can update later.",
    pageTitle: "How should page numbers work?",
    pageCopy: "Keep them, use one continuous sequence, or split the cover, front matter, and body.",
    pagePreserve: "Keep as is",
    pageContinuous: "Continuous",
    pageSplit: "Custom sections",
    pageFormat: "Number style",
    numberStarts: "Start at",
    decimalNumbers: "1, 2, 3",
    lowerRomanNumbers: "i, ii, iii",
    upperRomanNumbers: "I, II, III",
    tableTitle: "Fix tables across pages",
    tableCopy: "Let tables flow naturally and repeat the header row.",
    frontStarts: "Front matter starts here",
    bodyStarts: "Main body starts here",
    tocBefore: "Insert the TOC before this paragraph",
    frontFormat: "Front-matter style",
    frontNumberStarts: "Front matter starts at",
    bodyFormat: "Body number style",
    bodyNumberStarts: "Body starts at",
    boundaryHelp: "No Word jargon: choose a position by its paragraph text.",
    reviewTitle: "Review what will change",
    rowPolicy: "When a row meets a page break",
    allowSplit: "Split only if it is too long",
    keepTogether: "Move the whole row",
    repeatHeader: "Repeat the first row on every page",
    step3Title: "Download the repaired copy",
    step3Copy: "Keep the original and discard the copy if you do not like it.",
    fixButton: "Fix and download a copy",
    resultTitle: "Your copy is ready",
    resultCopy: "The download started. The original was untouched, and the repair report is ready.",
    downloadAgain: "Download again",
    downloadReport: "Download repair report",
    repairSummary: ({ numbering, indents, tables }) =>
      `Native numbering ${numbering} · real indents ${indents} · tables ${tables}`,
    trustLocal: "Local processing",
    trustCopy: "Always a new copy",
    trustNoAi: "No AI model required",
    footerCopy: "Word layout without the spacebar hacks.",
    automatic: "Auto detect",
    automaticCopy: "Choose the safest preset from numbering already in the file.",
    recommended: "Recommended",
    scanning: "Checking the layout locally…",
    fixing: "Building a repaired copy…",
    scanReady: ({ changes, tables }) => `${changes} layout items · ${tables} tables`,
    detected: (name) => `Detected: ${name}`,
    changes: ({ selected, total }) => `${selected} / ${total}`,
    noChanges: "No numbering or space hacks were safe to change automatically.",
    noParagraphs: "No usable paragraph positions were found.",
    invalidFile: "Please choose a .docx file.",
    tooLarge: "The file is larger than 50 MB.",
    chooseBoundaries: "Please confirm where front matter and the main body begin.",
    genericError: "The repair failed. Keep the original and try again.",
  },
};

const state = {
  language: "zh",
  file: null,
  token: null,
  report: null,
  schemes: [],
  selectedPreset: "auto",
  selectedCandidates: new Set(),
  customScheme: null,
  finalReport: null,
};

const byId = (id) => document.getElementById(id);
const t = (key, argument) => {
  const value = translations[state.language][key];
  return typeof value === "function" ? value(argument) : value;
};

function setHidden(element, hidden) {
  element.classList.toggle("hidden", hidden);
}

function setStatus(message, isError = false) {
  const status = byId("status");
  status.textContent = message;
  status.classList.toggle("error", isError);
  setHidden(status, !message);
}

function applyLanguage() {
  document.documentElement.lang = state.language === "zh" ? "zh-Hant" : "en";
  document.querySelectorAll("[data-i18n]").forEach((element) => {
    const key = element.dataset.i18n;
    const value = translations[state.language][key];
    if (typeof value === "string") element.textContent = value;
  });
  byId("languageButton").textContent = state.language === "zh" ? "EN" : "繁中";
  renderSchemes();
  if (state.report) renderReport(false);
  if (state.finalReport) renderRepairSummary();
}

function schemeName(id) {
  if (id === "none") return t("noNumbering");
  if (id === "custom") {
    if (!state.customScheme) return t("customRule");
    return state.language === "zh" ? state.customScheme.nameZh : state.customScheme.nameEn;
  }
  const scheme = state.schemes.find((item) => item.id === id);
  if (scheme) return state.language === "zh" ? scheme.nameZh : scheme.nameEn;
  if (id === state.customScheme?.id) {
    return state.language === "zh" ? state.customScheme.nameZh : state.customScheme.nameEn;
  }
  return id;
}

function selectedSchemeCopy() {
  if (state.selectedPreset === "auto") return t("automaticCopy");
  if (state.selectedPreset === "none") return t("noNumberingCopy");
  if (state.selectedPreset === "custom" && state.customScheme) {
    return state.language === "zh"
      ? state.customScheme.descriptionZh
      : state.customScheme.descriptionEn;
  }
  const scheme = state.schemes.find((item) => item.id === state.selectedPreset);
  if (!scheme) return "";
  return state.language === "zh" ? scheme.descriptionZh : scheme.descriptionEn;
}

function renderSchemeSummary() {
  if (!state.report) return;
  const resolved =
    state.selectedPreset === "auto"
      ? state.report.scheme
      : state.selectedPreset === "custom"
        ? state.customScheme?.id
        : state.selectedPreset;
  const prefix = state.selectedPreset === "auto" ? `${t("automatic")}：` : "";
  const name = state.selectedPreset === "custom" ? schemeName("custom") : schemeName(resolved);
  byId("activeSchemeName").textContent = `${prefix}${name}`;
  byId("activeSchemeCopy").textContent = selectedSchemeCopy();
  const expanded = !byId("schemeChooser").classList.contains("hidden");
  byId("toggleSchemes").setAttribute("aria-expanded", String(expanded));
  byId("toggleSchemes").textContent = expanded ? t("hideRules") : t("changeRule");
}

function renderSchemes() {
  const container = byId("schemeCards");
  if (!container) return;
  const cards = [
    {
      id: "auto",
      name: t("automatic"),
      description: t("automaticCopy"),
      preview: state.report ? t("detected", schemeName(state.report.scheme)) : "",
    },
    {
      id: "none",
      name: t("noNumbering"),
      description: t("noNumberingCopy"),
      preview: "",
    },
    ...(state.customScheme
      ? [
          {
            id: "custom",
            name: `${t("customRule")} · ${schemeName("custom")}`,
            description:
              state.language === "zh"
                ? state.customScheme.descriptionZh
                : state.customScheme.descriptionEn,
            preview: state.customScheme.preview,
          },
        ]
      : []),
    ...state.schemes
      .filter(
        (item) =>
          item.id !== "tw-thesis-extended" && item.id !== state.customScheme?.id,
      )
      .map((item) => ({
        id: item.id,
        name: state.language === "zh" ? item.nameZh : item.nameEn,
        description: state.language === "zh" ? item.descriptionZh : item.descriptionEn,
        preview: item.preview,
      })),
  ];
  container.replaceChildren();
  cards.forEach((item, index) => {
    const button = document.createElement("button");
    button.type = "button";
    button.className = `scheme-card${state.selectedPreset === item.id ? " selected" : ""}`;
    button.setAttribute("role", "radio");
    button.setAttribute("aria-checked", String(state.selectedPreset === item.id));
    button.dataset.scheme = item.id;
    const title = document.createElement("strong");
    title.textContent = item.name;
    button.append(title);
    if (index === 0) {
      const recommended = document.createElement("span");
      recommended.className = "recommended";
      recommended.textContent = t("recommended");
      button.append(recommended);
    }
    const description = document.createElement("span");
    description.textContent = item.description;
    button.append(description);
    if (item.preview) {
      const preview = document.createElement("code");
      preview.textContent = item.preview;
      button.append(preview);
    }
    button.addEventListener("click", () => chooseScheme(item.id));
    container.append(button);
  });
  byId("exportRule").disabled = !currentSchemeDefinition();
  renderSchemeSummary();
}

function currentSchemeDefinition() {
  if (state.selectedPreset === "custom") return state.customScheme?.definition || null;
  if (state.selectedPreset === "none") return null;
  const id = state.selectedPreset === "auto" ? state.report?.scheme : state.selectedPreset;
  return state.schemes.find((item) => item.id === id)?.definition || null;
}

function schemeRequest(scheme) {
  if (scheme === "custom" && state.customScheme) {
    return {
      scheme: state.customScheme.id,
      schemeDefinition: state.customScheme.definition,
    };
  }
  return { scheme: scheme === "none" ? "auto" : scheme };
}

async function chooseScheme(scheme) {
  state.selectedPreset = scheme;
  renderSchemes();
  if (!state.token) return;
  setStatus(t("scanning"));
  try {
    const response = await fetch("/api/rescan", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ token: state.token, ...schemeRequest(scheme) }),
    });
    const payload = await response.json();
    if (!response.ok) throw new Error(payload.error);
    state.report = payload.report;
    renderReport();
    setHidden(byId("schemeChooser"), true);
    renderSchemeSummary();
    setStatus("");
  } catch (error) {
    setStatus(error.message || t("genericError"), true);
  }
}

async function importRulePack(file) {
  try {
    const definition = JSON.parse(await file.text());
    const response = await fetch("/api/schemes/validate", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ scheme: "custom", schemeDefinition: definition }),
    });
    const payload = await response.json();
    if (!response.ok) throw new Error(payload.error);
    state.customScheme = payload.scheme;
    state.selectedPreset = "custom";
    renderSchemes();
    if (state.token) await chooseScheme("custom");
    setStatus(t("ruleImported", schemeName("custom")));
  } catch (error) {
    setStatus(error.message || t("invalidRule"), true);
  } finally {
    byId("schemeFileInput").value = "";
  }
}

function exportRulePack() {
  const definition = currentSchemeDefinition();
  if (!definition) return;
  const content = `${JSON.stringify(definition, null, 2)}\n`;
  const url = URL.createObjectURL(new Blob([content], { type: "application/json" }));
  const link = document.createElement("a");
  link.href = url;
  link.download = `${definition.id}.docxfix.json`;
  link.click();
  setTimeout(() => URL.revokeObjectURL(url), 0);
}

function renderRepairSummary() {
  const summary = state.finalReport?.summary;
  if (!summary) return;
  byId("resultSummary").textContent = t("repairSummary", {
    numbering: summary.numbering_converted,
    indents: summary.indents_converted,
    tables: summary.tables_repaired,
  });
}

function paragraphLabel(item) {
  const clean = item.text.replace(/\s+/g, " ").trim();
  return clean.length > 72 ? `${clean.slice(0, 72)}…` : clean;
}

function fillParagraphSelect(select, paragraphs, selectedIndex) {
  select.replaceChildren();
  paragraphs.forEach((item) => {
    const option = document.createElement("option");
    option.value = String(item.index);
    option.textContent = paragraphLabel(item);
    option.selected = item.index === selectedIndex;
    select.append(option);
  });
}

function suggestBoundaries() {
  const paragraphs = state.report.paragraphs;
  if (!paragraphs.length) return { front: null, body: null };
  const frontPattern = /^(摘要|中文摘要|abstract|誌謝|謝辭|acknowledg)/i;
  const bodyPattern = /^(第\s*[一1壹]\s*章|chapter\s*1\b|壹、)/i;
  let front = paragraphs.find((item) => frontPattern.test(item.text.trim()));
  if (!front) front = paragraphs[Math.min(1, paragraphs.length - 1)];
  let body = paragraphs.find(
    (item) => item.index > front.index && bodyPattern.test(item.text.trim()),
  );
  if (!body) {
    const topCandidate = state.report.candidates.find(
      (item) => item.kind.startsWith("outline") && item.level === 0 && item.paragraph_index > front.index,
    );
    body = paragraphs.find((item) => item.index === topCandidate?.paragraph_index);
  }
  if (!body) body = paragraphs.find((item) => item.index > front.index) || paragraphs.at(-1);
  return { front: front.index, body: body.index };
}

function renderCandidates() {
  const container = byId("candidateList");
  container.replaceChildren();
  const candidates =
    state.selectedPreset === "none"
      ? state.report.candidates.filter((item) => item.kind === "first_line_indent")
      : state.report.candidates;
  if (!candidates.length) {
    const empty = document.createElement("p");
    empty.className = "field-help";
    empty.textContent = t("noChanges");
    container.append(empty);
  }
  candidates.forEach((candidate) => {
    const label = document.createElement("label");
    label.className = "candidate-item";
    const checkbox = document.createElement("input");
    checkbox.type = "checkbox";
    checkbox.checked = state.selectedCandidates.has(candidate.id);
    checkbox.addEventListener("change", () => {
      if (checkbox.checked) state.selectedCandidates.add(candidate.id);
      else state.selectedCandidates.delete(candidate.id);
      updateCandidateCount();
    });
    const text = document.createElement("span");
    text.textContent = candidate.source_text;
    label.append(checkbox, text);
    container.append(label);
  });
  updateCandidateCount();
}

function updateCandidateCount() {
  const visibleIds = new Set(
    (state.report?.candidates || [])
      .filter((item) => state.selectedPreset !== "none" || item.kind === "first_line_indent")
      .map((item) => item.id),
  );
  const selected = [...state.selectedCandidates].filter((id) => visibleIds.has(id)).length;
  byId("candidateCount").textContent = t("changes", {
    selected,
    total: visibleIds.size,
  });
}

function refreshBoundaries() {
  const pageMode = document.querySelector('input[name="pageMode"]:checked').value;
  const split = pageMode === "split";
  const toc = byId("tocToggle").checked;
  setHidden(byId("continuousPanel"), pageMode !== "continuous");
  setHidden(byId("boundaryPanel"), !split && !toc);
  setHidden(byId("frontField"), !split);
  setHidden(byId("splitSettings"), !split);
  byId("bodyStartsLabel").textContent = t(split ? "bodyStarts" : "tocBefore");
}

function renderReport(resetSelection = true) {
  const report = state.report;
  if (resetSelection) {
    state.selectedCandidates = new Set(
      report.candidates
        .filter(
          (item) =>
            item.selected_by_default &&
            (state.selectedPreset !== "none" || item.kind === "first_line_indent"),
        )
        .map((item) => item.id),
    );
  }
  const tables = report.tables || [];
  byId("scanSummary").textContent = t("scanReady", {
    changes: report.candidates.length,
    tables: tables.length,
  });
  const boundaries = suggestBoundaries();
  fillParagraphSelect(byId("frontSelect"), report.paragraphs, boundaries.front);
  fillParagraphSelect(byId("bodySelect"), report.paragraphs, boundaries.body);
  const tableOption = byId("tableOption");
  setHidden(tableOption, tables.length === 0);
  const tableHasBlocker = tables.some((item) => item.may_block_pagination);
  byId("tableToggle").checked = tableHasBlocker;
  setHidden(byId("tableAdvanced"), tables.length === 0);
  renderCandidates();
  renderSchemes();
  refreshBoundaries();
}

async function scanFile(file) {
  if (!file.name.toLowerCase().endsWith(".docx")) {
    setStatus(t("invalidFile"), true);
    return;
  }
  if (file.size > 50 * 1024 * 1024) {
    setStatus(t("tooLarge"), true);
    return;
  }
  state.file = file;
  state.token = null;
  state.report = null;
  state.finalReport = null;
  byId("fileName").textContent = file.name;
  setHidden(byId("dropZone"), true);
  setHidden(byId("fileSummary"), false);
  setHidden(byId("workspace"), true);
  setHidden(byId("result"), true);
  setStatus(t("scanning"));
  try {
    const initialScheme = ["custom", "none"].includes(state.selectedPreset)
      ? "auto"
      : state.selectedPreset;
    const query = new URLSearchParams({ filename: file.name, scheme: initialScheme });
    const response = await fetch(`/api/scan?${query}`, {
      method: "POST",
      headers: { "Content-Type": "application/octet-stream" },
      body: file,
    });
    const payload = await response.json();
    if (!response.ok) throw new Error(payload.error);
    state.token = payload.token;
    state.report = payload.report;
    if (state.selectedPreset === "custom" && state.customScheme) {
      const rescan = await fetch("/api/rescan", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ token: state.token, ...schemeRequest("custom") }),
      });
      const rescanned = await rescan.json();
      if (!rescan.ok) throw new Error(rescanned.error);
      state.report = rescanned.report;
    }
    renderReport();
    setHidden(byId("workspace"), false);
    setStatus("");
  } catch (error) {
    setStatus(error.message || t("genericError"), true);
  }
}

function resetFile() {
  state.file = null;
  state.token = null;
  state.report = null;
  state.selectedPreset = "auto";
  state.selectedCandidates.clear();
  byId("fileInput").value = "";
  byId("tocToggle").checked = false;
  document.querySelector('input[name="pageMode"][value="preserve"]').checked = true;
  byId("rowPolicySelect").value = "allow_split";
  byId("repeatHeaderToggle").checked = true;
  byId("continuousFormat").value = "decimal";
  byId("continuousStart").value = "1";
  byId("frontFormat").value = "lowerRoman";
  byId("frontNumberStart").value = "1";
  byId("bodyFormat").value = "decimal";
  byId("bodyNumberStart").value = "1";
  setHidden(byId("schemeChooser"), true);
  setHidden(byId("dropZone"), false);
  setHidden(byId("fileSummary"), true);
  setHidden(byId("workspace"), true);
  setHidden(byId("result"), true);
  setStatus("");
  renderSchemes();
}

async function fixDocument() {
  if (!state.report || !state.token) return;
  const pageMode = document.querySelector('input[name="pageMode"]:checked').value;
  const tocEnabled = byId("tocToggle").checked;
  const front = Number(byId("frontSelect").value);
  const body = Number(byId("bodySelect").value);
  const splitPages = pageMode === "split";
  const continuousStart = Number(byId("continuousStart").value);
  const frontNumberStart = Number(byId("frontNumberStart").value);
  const bodyNumberStart = Number(byId("bodyNumberStart").value);
  const invalidBoundary =
    (splitPages && !(front > 0 && body > front)) ||
    ((tocEnabled || splitPages) && !Number.isInteger(body));
  const invalidStart =
    (pageMode === "continuous" && !(Number.isInteger(continuousStart) && continuousStart > 0)) ||
    (splitPages &&
      !(
        Number.isInteger(frontNumberStart) &&
        frontNumberStart > 0 &&
        Number.isInteger(bodyNumberStart) &&
        bodyNumberStart > 0
      ));
  if (invalidBoundary || invalidStart) {
    setStatus(t("chooseBoundaries"), true);
    return;
  }
  const tableEnabled = !byId("tableOption").classList.contains("hidden") && byId("tableToggle").checked;
  const requestedScheme =
    state.selectedPreset === "custom"
      ? schemeRequest("custom")
      : {
          scheme:
            state.selectedPreset === "auto" || state.selectedPreset === "none"
              ? state.report.scheme
              : state.selectedPreset,
        };
  const payload = {
    token: state.token,
    ...requestedScheme,
    candidateIds: [...state.selectedCandidates],
    toc: { enabled: tocEnabled, beforeParagraph: body, title: state.language === "zh" ? "目錄" : "Contents", depth: 5 },
    pagination:
      pageMode === "continuous"
        ? {
            enabled: true,
            mode: "continuous",
            format: byId("continuousFormat").value,
            start: continuousStart,
          }
        : {
            enabled: splitPages,
            mode: "split",
            frontStart: front,
            bodyStart: body,
            frontFormat: byId("frontFormat").value,
            bodyFormat: byId("bodyFormat").value,
            frontStartAt: frontNumberStart,
            bodyStartAt: bodyNumberStart,
          },
    tables: {
      enabled: tableEnabled,
      repeatHeaderRows: byId("repeatHeaderToggle").checked ? 1 : 0,
      rowPolicy: byId("rowPolicySelect").value,
    },
  };
  const button = byId("fixButton");
  button.disabled = true;
  setStatus(t("fixing"));
  setHidden(byId("result"), true);
  try {
    const response = await fetch("/api/fix", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(payload),
    });
    const result = await response.json();
    if (!response.ok) throw new Error(result.error);
    state.finalReport = result.report;
    byId("downloadAgain").href = result.downloadUrl;
    byId("downloadReport").href = result.reportUrl;
    renderRepairSummary();
    setHidden(byId("result"), false);
    setStatus("");
    window.location.assign(result.downloadUrl);
  } catch (error) {
    setStatus(error.message || t("genericError"), true);
  } finally {
    button.disabled = false;
  }
}

function showClosedScreen() {
  const card = document.createElement("section");
  card.className = "closed-card";
  const mark = document.createElement("img");
  mark.className = "brand-mark";
  mark.src = "/assets/docxfix-icon.png";
  mark.alt = "";
  const title = document.createElement("h1");
  title.textContent = t("closedTitle");
  const copy = document.createElement("p");
  copy.textContent = t("closedCopy");
  card.append(mark, title, copy);
  const screen = document.createElement("main");
  screen.className = "closed-screen";
  screen.append(card);
  document.body.replaceChildren(screen);
}

async function closeApp() {
  byId("closeButton").disabled = true;
  try {
    await fetch("/api/shutdown", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: "{}",
    });
  } finally {
    showClosedScreen();
  }
}

async function initialize() {
  const response = await fetch("/api/schemes");
  const payload = await response.json();
  state.schemes = payload.schemes;
  renderSchemes();

  byId("languageButton").addEventListener("click", () => {
    state.language = state.language === "zh" ? "en" : "zh";
    applyLanguage();
  });
  byId("closeButton").addEventListener("click", closeApp);
  byId("dropZone").addEventListener("click", () => byId("fileInput").click());
  byId("fileInput").addEventListener("change", (event) => {
    if (event.target.files[0]) scanFile(event.target.files[0]);
  });
  byId("changeFile").addEventListener("click", resetFile);
  byId("toggleSchemes").addEventListener("click", () => {
    const chooser = byId("schemeChooser");
    setHidden(chooser, !chooser.classList.contains("hidden"));
    renderSchemeSummary();
  });
  byId("importRule").addEventListener("click", () => byId("schemeFileInput").click());
  byId("schemeFileInput").addEventListener("change", (event) => {
    if (event.target.files[0]) importRulePack(event.target.files[0]);
  });
  byId("exportRule").addEventListener("click", exportRulePack);
  byId("tocToggle").addEventListener("change", refreshBoundaries);
  document.querySelectorAll('input[name="pageMode"]').forEach((input) => {
    input.addEventListener("change", refreshBoundaries);
  });
  byId("fixButton").addEventListener("click", fixDocument);

  const dropZone = byId("dropZone");
  ["dragenter", "dragover"].forEach((eventName) => {
    dropZone.addEventListener(eventName, (event) => {
      event.preventDefault();
      dropZone.classList.add("dragging");
    });
  });
  ["dragleave", "drop"].forEach((eventName) => {
    dropZone.addEventListener(eventName, (event) => {
      event.preventDefault();
      dropZone.classList.remove("dragging");
    });
  });
  dropZone.addEventListener("drop", (event) => {
    if (event.dataTransfer.files[0]) scanFile(event.dataTransfer.files[0]);
  });
}

initialize().catch((error) => setStatus(error.message || t("genericError"), true));
