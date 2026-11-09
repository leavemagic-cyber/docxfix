"use strict";

const $ = (id) => document.getElementById(id);
const state = {
  language: localStorage.getItem("docxfix-language") || "zh",
  token: null,
  original: null,
  current: null,
  operations: [],
  redo: [],
  selection: new Set(),
  collapsed: new Set(),
  preview: null,
  draft: null,
  hash: null,
  savedHash: null,
  busy: false,
  last: null,
};
state.language = state.language === "en" ? "en" : "zh";
const strings = {
  zh: {
    brand: "文件題號整理",
    local: "離線 · 文件留在本機",
    autoRepair: "目錄、頁碼與表格",
    close: "關閉",
    eyebrow: "把排版的麻煩，留給工具。",
    title: "改這一段，\n不用重排整份。",
    intro:
      "階層、題號、接續編號，分開調整。支援 Word 與 ODT 文件，永遠另存一份。",
    openFile: "選擇或拖入文件",
    worksWith: "Word · Google 文件匯出檔 · LibreOffice · 政府 ODF 工具",
    noUpload: "不登入、不上傳、不需要 AI 模型",
    changeFile: "換一份",
    undo: "↶ 復原",
    redo: "↷ 重做",
    save: "↓ 另存整理好的文件",
    outline: "文件導覽",
    collapse: "收合全部",
    expand: "展開全部",
    search: "搜尋文件文字",
    outlineHelp: "點段落定位；箭頭可收合下層。",
    content: "選擇要調整的段落",
    selectVisible: "選取搜尋結果",
    clearSelection: "取消選取",
    rangeHelp: "Shift＋點選可連選一段",
    previewNote:
      "這是文字與題號預覽；字型、圖片和實際分頁請用原本的文書軟體確認。",
    editSelection: "只調整選取範圍",
    level: "階層",
    promote: "← 升一層",
    demote: "降一層 →",
    keepLevel: "保持目前階層",
    marker: "標號樣式",
    keepMarker: "保持目前標號",
    custom: "自訂標號",
    sequence: "自動編號種類",
    fixedSymbol: "固定符號",
    markerTemplate: "標號文字",
    templateHelp:
      "用 {n} 代表自動號碼，例如「附件{n}：」。固定符號請填一個字元。",
    useCustom: "使用這個樣式",
    counter: "編號接續",
    keepCounter: "保留目前起始號碼",
    restart: "從 1 重新開始",
    startAt: "指定起始號碼",
    continue: "從指定段落的下一號另起",
    linked: "加入同一清單，編號連動",
    startNumber: "起始號碼",
    continueFrom: "接在哪一段後面",
    subtree: "連同下層一起移動",
    trim: "清除原本手打的題號及前方空白",
    heading: "目錄中的角色",
    fontOptions: "字型（選用，預設保留）",
    chineseFont: "中文字型",
    latinFont: "英文與數字字型",
    fontHelp: "留空就保留原樣。只有選取段落會修改；接收端仍需有這些字型。",
    fonts: "字型",
    paragraphLanguage: "段落語言／校對語言",
    traditionalChinese: "繁體中文（台灣）",
    englishUS: "英文（美國）",
    languageHelp:
      "LibreOffice 的全形數字需要中文等語言設定。選繁中會一併修改這些段落的校對語言。",
    jumpToEdit: "調整選取段落 ↓",
    keepHeading: "保持原樣",
    includeHeading: "列為標題，納入目錄",
    excludeHeading: "一般段落，不納入目錄",
    preview: "預覽這次調整 →",
    destination: "接下來用什麼開啟？",
    check: "查看相容提醒",
    reviewEyebrow: "套用前，先看一下",
    reviewTitle: "這些段落會改變",
    cancel: "取消",
    downstream: "包含因編號接續而受影響的其他段落；尚未寫入文件。",
    apply: "✓ 套用這次調整",
    footer: "放心調整，原始文件一直都在。",
    report: "下載處理報告",
    loading: "正在本機讀取文件…",
    checking: "正在預覽調整與連帶影響…",
    saving: "正在建立新文件，並檢查未修改的檔案內容…",
    saved: "新文件已備妥，原檔未修改。處理報告也可以下載。",
    invalid: "請選擇 50 MB 以下的 .docx 或 .odt 文件。",
    empty: "找不到符合的段落。",
    blank: "（空白段落）",
    selected: "已選 {n} 段",
    pending: "{n} 次調整，尚未另存",
    savedState: "已另存這個版本",
    unchanged: "原始文件，尚未調整",
    levelN: "第 {n} 層",
    table: "表格內",
    toc: "標題／目錄",
    protected: "包含欄位或修訂，暫不改動",
    unknown: "此題號無法可靠預覽",
    noChanges: "這次設定沒有可套用的變更。",
    sequenceChanged: "清單接續關係或自動編號規則會更新。",
    noOutline: "還沒有題號或標題；可以從正文選取段落新增。",
    changed: "變更",
    before: "原本",
    after: "調整後",
    customOption: "自訂：{n}",
    plain: "一般段落",
    error: "處理失敗，原檔沒有被修改。",
    closed: "已關閉本機工具",
    closedCopy: "本次暫存文件會隨程式結束清除。",
    confirmReset: "目前調整尚未另存，仍要換文件嗎？",
    notRendered: "這是相容風險檢查，尚未經目標軟體實際開啟驗證。",
    issues: {
      "fullwidth-numbering":
        "尚未確認全形數字的段落語言。在 LibreOffice 顯示半形時，可到字型選項將段落語言設為繁中；這也會變更該段的校對語言。",
      signed: "文件有數位簽章，修改會使簽章失效，因此本工具不編輯。",
      "complex-numbering": "含有無法可靠預覽的特殊題號，請指定新樣式前先確認。",
      "fields-revisions":
        "部分段落含交互參照、欄位或修訂，會保留並停止修改該段。",
      sections: "有多個分節；封面、目錄與本文的頁碼需在目標軟體再確認。",
      "cjk-numbering": "含中文自動題號；不同軟體對中文數字的顯示可能不同。",
      fonts: "文件使用的字型如下。接收端也需要可用字型；本工具不會擅自替換。",
      "odt-conversion":
        "ODT 轉成 Word 或 Google 文件可能改變格式；此次會保留 ODT。",
      "google-local-check":
        "只在本機檢查匯出文件，沒有上傳 Google，也沒有模擬 Google 排版。",
    },
  },
  en: {
    brand: "Numbering, untangled",
    local: "Offline · Your files stay here",
    autoRepair: "TOC, pages & tables",
    close: "Close",
    eyebrow: "Less formatting. More getting things done.",
    title: "Fix this paragraph.\nKeep the rest yours.",
    intro:
      "Change levels, markers and numbering separately. Edit Word and ODT files, then save a new copy.",
    openFile: "Choose a document or drop it here",
    worksWith: "Word · Google Docs exports · LibreOffice · MODA ODF",
    noUpload: "No sign-in. No cloud upload. No AI model.",
    changeFile: "Change file",
    undo: "↶ Undo",
    redo: "↷ Redo",
    save: "↓ Save an edited copy",
    outline: "Document outline",
    collapse: "Collapse all",
    expand: "Expand all",
    search: "Find text in this document",
    outlineHelp: "Click to find a paragraph; use arrows to fold its children.",
    content: "Select paragraphs to adjust",
    selectVisible: "Select search results",
    clearSelection: "Clear selection",
    rangeHelp: "Shift + click to select a range",
    previewNote:
      "Text and numbering preview. Check fonts, images and actual page breaks in your document app.",
    editSelection: "Edit your selection",
    level: "List level",
    promote: "← Move up",
    demote: "Move down →",
    keepLevel: "Keep current levels",
    marker: "Number or symbol",
    keepMarker: "Keep current markers",
    custom: "Custom marker",
    sequence: "Automatic sequence",
    fixedSymbol: "Fixed symbol",
    markerTemplate: "Marker text",
    templateHelp:
      "Use {n} for the number, e.g. “Exhibit {n}:”. A fixed symbol must be one character.",
    useCustom: "Use this style",
    counter: "Numbering sequence",
    keepCounter: "Keep current starting numbers",
    restart: "Restart at 1",
    startAt: "Choose a starting number",
    continue: "Start an independent list at the next number",
    linked: "Join the same list, keep numbers linked",
    startNumber: "Starting number",
    continueFrom: "Continue after",
    subtree: "Move descendants too",
    trim: "Remove the old typed marker and leading spaces",
    heading: "Table of contents role",
    fontOptions: "Fonts (optional, preserved by default)",
    chineseFont: "Chinese font",
    latinFont: "Latin and digit font",
    fontHelp:
      "Leave blank to preserve. Only selected paragraphs change; recipients still need these fonts.",
    fonts: "Fonts",
    paragraphLanguage: "Paragraph / proofing language",
    traditionalChinese: "Traditional Chinese (Taiwan)",
    englishUS: "English (United States)",
    languageHelp:
      "LibreOffice full-width numbering needs a CJK paragraph language. Choosing Chinese also changes proofing for the selected text.",
    jumpToEdit: "Adjust selection ↓",
    keepHeading: "Keep as is",
    includeHeading: "Heading: include in TOC",
    excludeHeading: "Body paragraph: exclude from TOC",
    preview: "Preview this adjustment →",
    destination: "Where will you open it next?",
    check: "Show compatibility notes",
    reviewEyebrow: "A quick look before applying",
    reviewTitle: "These paragraphs will change",
    cancel: "Cancel",
    downstream:
      "Includes other paragraphs affected by numbering changes. Nothing has been written to your file.",
    apply: "✓ Apply this adjustment",
    footer: "Your original document always stays yours.",
    report: "Download change report",
    loading: "Reading the document locally…",
    checking: "Previewing changes and their effect on other paragraphs…",
    saving: "Creating a copy and checking unchanged package contents…",
    saved:
      "Your new copy is ready. The original is untouched; a change report is available.",
    invalid: "Choose a .docx or .odt file smaller than 50 MB.",
    empty: "No matching paragraphs.",
    blank: "(Empty paragraph)",
    selected: "{n} selected",
    pending: "{n} adjustments, not yet saved",
    savedState: "This version has been saved",
    unchanged: "Original document, no adjustments yet",
    levelN: "Level {n}",
    table: "In a table",
    toc: "Heading / TOC",
    protected: "Contains fields or revisions; kept unchanged",
    unknown: "Numbering preview unavailable",
    noChanges: "These settings produce no changes.",
    sequenceChanged: "The list connection or automatic numbering rule will change.",
    noOutline: "No headings or lists yet. Select paragraphs to add numbering.",
    changed: "Changed",
    before: "Before",
    after: "After",
    customOption: "Custom: {n}",
    plain: "Body paragraph",
    error: "Could not complete the change. Your original is untouched.",
    closed: "Local tool closed",
    closedCopy: "Temporary files are removed when the application exits.",
    confirmReset:
      "Your adjustments have not been saved. Change documents anyway?",
    notRendered:
      "These are compatibility checks. The destination app has not rendered this file.",
    issues: {
      "fullwidth-numbering":
        "The paragraph language for full-width digits is unconfirmed. If LibreOffice shows half-width digits, choose Traditional Chinese in font options; this also changes proofing for that text.",
      signed:
        "This document is digitally signed. Editing would invalidate the signature, so editing is disabled.",
      "complex-numbering":
        "Some numbering cannot be previewed reliably. Review it before choosing a replacement style.",
      "fields-revisions":
        "Some paragraphs contain fields, references or revisions. They are kept and cannot be edited here.",
      sections:
        "Multiple sections found. Check cover, front matter and body page numbers in the destination app.",
      "cjk-numbering":
        "Contains Chinese numbering; its appearance can differ between document apps.",
      fonts:
        "Fonts used in this file are listed below. The recipient also needs suitable fonts. Nothing is replaced automatically.",
      "odt-conversion":
        "Converting ODT to Word or Google Docs can change formatting. This edit keeps ODT.",
      "google-local-check":
        "Checks the exported file locally. No Google upload or Google layout simulation.",
    },
  },
};
function t(key, n) {
  let text = strings[state.language][key] || key;
  return n === undefined ? text : text.replace("{n}", n);
}
function errorText(error) {
  const message = error.message || t("error");
  const zh = {
    "This paragraph contains fields or tracked changes; resolve them first":
      "這一段含自動欄位或修訂，請先在文書軟體確認；此次不會修改。",
    "This ODT item contains multiple paragraphs or a table; keep its structure":
      "這個 ODT 題號底下有多段文字或表格，目前會保留原結構，請改選其他段落。",
    "This ODT list uses compound ancestor numbers; keep its structure":
      "這份 ODT 的題號含上層編號，目前會保留原結構，請改選其他列表。",
    "This ODT list contains a list header; edit a simpler selection":
      "這份 ODT 列表有特殊清單標頭，目前會保留原結構。",
    "The selected items would move outside levels 1 to 9":
      "移動後會超出第 1～9 層，請調整選取範圍或目標階層。",
    "Choose an earlier numbered paragraph to continue from":
      "請選擇前面已有題號的段落，作為接續起點。",
    "Use {n} once for the automatic number":
      "請在自訂標號中放入一次 {n}，代表自動號碼。",
    "Choose one fixed symbol": "固定符號請只填入一個字元，例如 ※。",
    "Starting value must be between 1 and 32767": "起始號碼請填 1～32767。",
    "Editing would invalidate this document's digital signature":
      "文件帶有數位簽章，修改會使簽章失效，因此會保留原檔。",
    "Choose a marker explicitly for this compound numbering style":
      "這個複合題號無法直接沿用，請明確選擇新的標號樣式。",
    "Choose a marker explicitly; the existing list definition cannot be resolved":
      "無法讀取原本的題號設定，請明確選擇新的標號樣式。",
  };
  return state.language === "zh" ? zh[message] || message : message;
}
function node(tag, text, className) {
  const el = document.createElement(tag);
  if (text !== undefined) el.textContent = text;
  if (className) el.className = className;
  return el;
}
function status(text, error = false) {
  $("status").textContent = text;
  $("status").classList.toggle("error", error);
  state.statusKey = Object.keys(strings[state.language]).find(
    (key) => strings[state.language][key] === text,
  );
}
function language() {
  document.documentElement.lang = state.language === "zh" ? "zh-Hant" : "en";
  document.querySelectorAll("[data-t]").forEach((el) => {
    el.textContent = t(el.dataset.t);
  });
  document
    .querySelectorAll("[data-ph]")
    .forEach((el) => (el.placeholder = t(el.dataset.ph)));
  $("language").textContent = state.language === "zh" ? "EN" : "繁中";
  if (state.statusKey) $("status").textContent = t(state.statusKey);
  $("marker").options[0].textContent = t("keepMarker");
  const custom = $("marker").querySelector('option[value="custom"]');
  if (custom) custom.textContent = t("customOption", $("customTemplate").value);
  document.querySelector(".welcome h1").style.whiteSpace = "pre-line";
  render();
}
async function api(route, payload) {
  const response = await fetch(route, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(payload),
  });
  let result;
  try {
    result = await response.json();
  } catch {
    throw new Error(t("error"));
  }
  if (!response.ok) throw new Error(result.error || t("error"));
  return result;
}
function busy(value) {
  state.busy = value;
  $("save").disabled = value || !state.hash || !state.operations.length;
  $("preview").disabled = value || !state.selection.size;
  $("undo").disabled = value || !state.operations.length;
  $("redo").disabled = value || !state.redo.length;
  $("file").disabled = value;
  $("check").disabled = value;
  $("changeFile").disabled = value;
  $("apply").disabled = value || !state.preview?.hasChanges;
  $("target").disabled = value;
  $("editControls").disabled = value || !state.selection.size;
}
async function openFile(file) {
  if (state.busy) return;
  if (
    !/\.(docx|odt)$/i.test(file.name) ||
    file.size > 50 * 1024 * 1024 ||
    !file.size
  ) {
    status(t("invalid"), true);
    return;
  }
  if (
    state.operations.length &&
    state.hash !== state.savedHash &&
    !window.confirm(t("confirmReset"))
  )
    return;
  busy(true);
  status(t("loading"));
  try {
    const response = await fetch(
      `/api/editor/open?filename=${encodeURIComponent(file.name)}&target=${encodeURIComponent($("target").value)}`,
      {
        method: "POST",
        headers: { "Content-Type": "application/octet-stream" },
        body: file,
      },
    );
    const result = await response.json();
    if (!response.ok) throw new Error(result.error);
    Object.assign(state, {
      token: result.token,
      original: result.report,
      current: result.report,
      operations: [],
      redo: [],
      hash: null,
      savedHash: null,
      last: null,
    });
    state.selection.clear();
    state.collapsed.clear();
    $("filename").textContent = file.name;
    $("kind").textContent = result.report.kind.toUpperCase();
    $("welcome").hidden = true;
    $("workspace").hidden = false;
    $("reportLink").hidden = true;
    $("search").value = "";
    resetControls();
    fillMarkers();
    render();
    status("");
  } catch (error) {
    status(errorText(error), true);
  } finally {
    busy(false);
    $("file").value = "";
  }
}
function fillMarkers() {
  const select = $("marker");
  select.replaceChildren(node("option", t("keepMarker")));
  select.options[0].value = "";
  state.current.markers.forEach((m, index) => {
    const option = node("option", m.sample);
    option.value = String(index);
    select.append(option);
  });
}
function levelOf(p) {
  return p.level || p.heading || 0;
}
function filtered() {
  const query = $("search").value.toLocaleLowerCase().trim();
  return state.current.paragraphs.filter(
    (p) =>
      !query ||
      p.text.toLocaleLowerCase().includes(query) ||
      p.marker.toLocaleLowerCase().includes(query),
  );
}
function render() {
  if (!state.current) return;
  renderParagraphs();
  renderOutline();
  renderSelection();
  renderCompatibility();
  $("pending").textContent = !state.operations.length
    ? t("unchanged")
    : state.hash === state.savedHash
      ? t("savedState")
      : t("pending", state.operations.length);
  $("undo").disabled = state.busy || !state.operations.length;
  $("redo").disabled = state.busy || !state.redo.length;
  $("save").disabled = state.busy || !state.hash || !state.operations.length;
}
function renderParagraphs() {
  const container = $("paragraphs");
  const scroll = container.scrollTop;
  container.replaceChildren();
  const changed = new Set(
    state.current.paragraphs
      .filter((p, i) => {
        const old = state.original.paragraphs[i];
        return differs(p, old);
      })
      .map((p) => p.id),
  );
  for (const p of filtered()) {
    const row = node("label", undefined, "paragraph-row");
    row.id = `paragraph-${p.id}`;
    row.dataset.id = p.id;
    row.classList.toggle("selected", state.selection.has(p.id));
    row.classList.toggle("changed", changed.has(p.id));
    row.classList.toggle("protected", p.protected);
    const checkbox = node("input");
    checkbox.type = "checkbox";
    checkbox.checked = state.selection.has(p.id);
    checkbox.disabled = p.protected;
    checkbox.setAttribute(
      "aria-label",
      `${t("content")}: ${p.text.slice(0, 60)}`,
    );
    row.addEventListener("click", (event) => {
      event.preventDefault();
      if (p.protected || state.busy) return;
      toggle(p.id, event.shiftKey);
    });
    const content = node("div", undefined, "paragraph-text");
    content.style.paddingInlineStart = `${Math.min(levelOf(p), 5) * 10}px`;
    if (p.marker) content.append(node("span", p.marker, "paragraph-marker"));
    const copy = node("span", undefined, "paragraph-copy");
    copy.append(node("span", p.text || t("blank")));
    const meta = [];
    if (p.level) meta.push(t("levelN", p.level));
    if (p.table) meta.push(t("table"));
    if (p.heading) meta.push(t("toc"));
    if (!p.preview_known) meta.push(t("unknown"));
    if (p.protected) meta.push(t("protected"));
    if (meta.length) copy.append(node("small", meta.join(" · ")));
    content.append(copy);
    row.append(checkbox, content);
    container.append(row);
  }
  if (!container.childElementCount)
    container.append(node("p", t("empty"), "empty"));
  container.scrollTop = scroll;
}
function renderOutline() {
  const container = $("outline");
  container.replaceChildren();
  let hiddenDepth = null;
  const items = filtered().filter((p) => p.level || p.heading);
  for (const p of items) {
    const depth = levelOf(p);
    if (hiddenDepth !== null && depth > hiddenDepth) continue;
    hiddenDepth = null;
    const row = node("div", undefined, "outline-row");
    row.style.paddingInlineStart = `${Math.min(depth - 1, 5) * 10}px`;
    row.classList.toggle("active", state.selection.has(p.id));
    const fold = node("button", state.collapsed.has(p.id) ? "▸" : "▾", "fold");
    fold.type = "button";
    fold.setAttribute(
      "aria-label",
      t(state.collapsed.has(p.id) ? "expand" : "collapse"),
    );
    fold.setAttribute("aria-expanded", String(!state.collapsed.has(p.id)));
    fold.onclick = () => {
      state.collapsed.has(p.id)
        ? state.collapsed.delete(p.id)
        : state.collapsed.add(p.id);
      renderOutline();
    };
    const label = node("button", `${p.marker} ${p.text}`.trim());
    label.type = "button";
    label.title = p.text;
    label.onclick = () => {
      toggle(p.id, false, true);
      $(`paragraph-${p.id}`)?.scrollIntoView({
        block: "center",
        behavior: "smooth",
      });
    };
    row.append(fold, label);
    container.append(row);
    if (state.collapsed.has(p.id)) hiddenDepth = depth;
  }
  if (!items.length) container.append(node("p", t("noOutline"), "empty"));
}
function toggle(id, range, only = false) {
  const items = state.current.paragraphs;
  if (only) state.selection.clear();
  if (range && state.last !== null) {
    const a = Math.min(Number(state.last), Number(id));
    const b = Math.max(Number(state.last), Number(id));
    for (let index = a; index <= b; index++)
      if (!items[index].protected) state.selection.add(String(index));
  } else {
    state.selection.has(id)
      ? state.selection.delete(id)
      : state.selection.add(id);
  }
  state.last = id;
  renderParagraphs();
  renderOutline();
  renderSelection();
}
function renderSelection() {
  $("selectionCount").textContent = t("selected", state.selection.size);
  $("editControls").disabled = state.busy || !state.selection.size;
  $("preview").disabled = state.busy || !state.selection.size;
  const select = $("continueFrom"),
    old = select.value;
  select.replaceChildren();
  const first = Math.min(...Array.from(state.selection, Number));
  for (const p of state.current.paragraphs) {
    if (p.index >= first || p.counter === null) continue;
    const option = node("option", `${p.marker} ${p.text.slice(0, 55)}`);
    option.value = p.id;
    select.append(option);
  }
  if (Array.from(select.options).some((o) => o.value === old))
    select.value = old;
  else if (select.options.length)
    select.selectedIndex = select.options.length - 1;
}
function resetControls() {
  $("level").value = "";
  $("marker").value = "";
  $("counter").value = "preserve";
  $("heading").value = "preserve";
  $("eastAsiaFont").value = "";
  $("latinFont").value = "";
  $("paragraphLanguage").value = "";
  $("trim").checked = false;
  $("subtree").checked = false;
  $("startField").hidden = true;
  $("continueField").hidden = true;
  ["level", "marker", "promote", "demote", "useCustom"].forEach(id => $(id).disabled = false);
  document
    .querySelectorAll("#editControls details")
    .forEach((details) => (details.open = false));
}
function operation(delta) {
  const result = {
    ids: [...state.selection].sort((a, b) => Number(a) - Number(b)),
    subtree: $("subtree").checked,
    remove_prefix: $("trim").checked,
    heading: $("heading").value,
    counter: $("counter").value,
  };
  if (delta !== undefined) result.delta = delta;
  else if ($("level").value) result.level = Number($("level").value);
  if ($("marker").value === "custom")
    result.marker = {
      format: $("customFormat").value,
      template: $("customTemplate").value,
    };
  else if ($("marker").value !== "")
    result.marker = state.current.markers[Number($("marker").value)];
  if (result.counter === "start") result.start = Number($("start").value);
  if (["continue", "link"].includes(result.counter))
    result.continue_from = $("continueFrom").value;
  const fonts = {};
  if ($("eastAsiaFont").value.trim())
    fonts.eastAsia = $("eastAsiaFont").value.trim();
  if ($("latinFont").value.trim()) fonts.latin = $("latinFont").value.trim();
  if (Object.keys(fonts).length) result.fonts = fonts;
  if ($("paragraphLanguage").value)
    result.language = $("paragraphLanguage").value;
  return result;
}
function differs(a, b) {
  return ["text", "level", "marker", "heading", "fonts", "languages", "group", "format", "template"].some(
    (key) => JSON.stringify(a[key]) !== JSON.stringify(b[key]),
  );
}
async function preview(delta) {
  if (state.busy || !state.selection.size) return;
  const draft = [...state.operations, operation(delta)];
  await refresh(draft, true);
}
async function refresh(operations, showDialog = false) {
  busy(true);
  status(t("checking"));
  try {
    const result = await api("/api/editor/preview", {
      token: state.token,
      operations,
      target: $("target").value,
    });
    if (showDialog) {
      state.preview = result;
      state.draft = operations;
      renderChanges(result);
      $("previewDialog").showModal();
    } else {
      state.current = result.report;
      state.hash = result.previewHash;
      render();
    }
    status("");
    return result;
  } catch (error) {
    status(errorText(error), true);
    return null;
  } finally {
    busy(false);
  }
}
function renderChanges(result) {
  const container = $("changes");
  container.replaceChildren();
  let count = 0;
  for (const next of result.report.paragraphs) {
    const old = state.current.paragraphs[Number(next.id)];
    if (!differs(next, old)) continue;
    count++;
    const card = node("div", undefined, "change-card");
    card.append(
      node("p", `#${Number(next.id) + 1} · ${old.text.slice(0, 100)}`),
    );
    const describe = (p) =>
      `${p.level ? t("levelN", p.level) : t("plain")} · ${p.marker || "—"} · ${p.heading ? t("toc") : t("plain")}`;
    card.append(
      node("div", `${t("before")}: ${describe(old)}`, "change-before"),
      node("div", `${t("after")}: ${describe(next)}`, "change-after"),
    );
    if (old.text !== next.text)
      card.append(node("div", `${t("after")}: ${next.text}`));
    if (["group", "format", "template"].some(key => old[key] !== next[key]))
      card.append(node("div", t("sequenceChanged")));
    if (JSON.stringify(old.fonts) !== JSON.stringify(next.fonts)) {
      card.append(
        node(
          "div",
          `${t("fonts")}: ${old.fonts.join(" · ") || "—"} → ${next.fonts.join(" · ")}`,
        ),
      );
    }
    if (JSON.stringify(old.languages) !== JSON.stringify(next.languages)) {
      card.append(
        node(
          "div",
          `${t("paragraphLanguage")}: ${old.languages.join(" · ") || "—"} → ${next.languages.join(" · ")}`,
        ),
      );
    }
    container.append(card);
  }
  if (!count) container.append(node("p", t("noChanges"), "empty"));
  $("apply").disabled = !count;
  result.hasChanges = count > 0;
}
function renderCompatibility() {
  const target = $("compatibility");
  target.replaceChildren();
  const report = state.current.compatibility;
  const list = node("ul");
  for (const issue of report.issues) {
    const item = node(
      "li",
      strings[state.language].issues[issue.code] || issue.code,
    );
    if (issue.fonts) item.append(node("div", issue.fonts.join(" · ")));
    if (issue.paragraph_ids.length) {
      const link = node(
        "button",
        `${t("content")} (${issue.paragraph_ids.length})`,
        "quiet issue-link",
      );
      link.type = "button";
      link.onclick = () => {
        state.selection = new Set(
          issue.paragraph_ids.filter(
            (id) => !state.current.paragraphs[Number(id)].protected,
          ),
        );
        render();
        $(`paragraph-${issue.paragraph_ids[0]}`)?.scrollIntoView({
          block: "center",
        });
      };
      item.append(link);
    }
    list.append(item);
  }
  target.append(list, node("p", t("notRendered"), "hint"));
}
async function save() {
  if (state.busy || !state.hash) return;
  busy(true);
  status(t("saving"));
  try {
    const result = await api("/api/editor/save", {
      token: state.token,
      operations: state.operations,
      target: $("target").value,
      previewHash: state.hash,
    });
    const link = node("a");
    link.href = result.downloadUrl;
    link.download = "";
    document.body.append(link);
    link.click();
    link.remove();
    $("reportLink").href = result.reportUrl;
    $("reportLink").hidden = false;
    state.savedHash = state.hash;
    render();
    status(t("saved"));
  } catch (error) {
    status(errorText(error), true);
  } finally {
    busy(false);
  }
}
function bind() {
  $("jumpToEdit").onclick = () =>
    document
      .querySelector(".controls")
      .scrollIntoView({ block: "start", behavior: "smooth" });
  for (let i = 1; i <= 9; i++) {
    const option = node("option", t("levelN", i));
    option.value = String(i);
    $("level").append(option);
  }
  $("language").onclick = () => {
    state.language = state.language === "zh" ? "en" : "zh";
    localStorage.setItem("docxfix-language", state.language);
    for (let i = 1; i <= 9; i++)
      $("level").options[i].textContent = t("levelN", i);
    language();
  };
  $("drop").onclick = () => $("file").click();
  $("changeFile").onclick = () => $("file").click();
  $("file").onchange = (e) => {
    if (e.target.files[0]) openFile(e.target.files[0]);
  };
  ["dragenter", "dragover"].forEach((name) =>
    $("drop").addEventListener(name, (e) => {
      e.preventDefault();
      $("drop").classList.add("dragging");
    }),
  );
  ["dragleave", "drop"].forEach((name) =>
    $("drop").addEventListener(name, (e) => {
      e.preventDefault();
      $("drop").classList.remove("dragging");
    }),
  );
  $("drop").ondrop = (e) => {
    if (e.dataTransfer.files[0]) openFile(e.dataTransfer.files[0]);
  };
  $("search").oninput = () => {
    renderParagraphs();
    renderOutline();
  };
  $("clearSelection").onclick = () => {
    state.selection.clear();
    render();
  };
  $("selectVisible").onclick = () => {
    filtered()
      .filter((p) => !p.protected)
      .forEach((p) => state.selection.add(p.id));
    render();
  };
  $("collapse").onclick = () => {
    if (state.collapsed.size) {
      state.collapsed.clear();
      $("collapse").textContent = t("collapse");
    } else {
      state.current.paragraphs
        .filter((p) => p.level || p.heading)
        .forEach((p) => state.collapsed.add(p.id));
      $("collapse").textContent = t("expand");
    }
    renderOutline();
  };
  $("counter").onchange = () => {
    $("startField").hidden = $("counter").value !== "start";
    $("continueField").hidden = !["continue", "link"].includes($("counter").value);
    const linked = $("counter").value === "link";
    if (linked) { $("level").value = ""; $("marker").value = ""; }
    ["level", "marker", "promote", "demote", "useCustom"].forEach(id => $(id).disabled = linked);
  };
  $("useCustom").onclick = () => {
    let option = $("marker").querySelector('option[value="custom"]');
    if (!option) {
      option = node("option");
      option.value = "custom";
      $("marker").append(option);
    }
    option.textContent = t("customOption", $("customTemplate").value);
    $("marker").value = "custom";
  };
  $("preview").onclick = () => preview();
  $("promote").onclick = () => preview(-1);
  $("demote").onclick = () => preview(1);
  $("cancelPreview").onclick = () => $("previewDialog").close();
  $("apply").onclick = () => {
    state.operations = state.draft;
    state.redo = [];
    state.current = state.preview.report;
    state.hash = state.preview.previewHash;
    $("previewDialog").close();
    resetControls();
    render();
  };
  $("undo").onclick = async () => {
    if (state.busy || !state.operations.length) return;
    const result = await refresh(state.operations.slice(0, -1));
    if (result) {
      state.redo.push(state.operations.pop());
      render();
    }
  };
  $("redo").onclick = async () => {
    if (state.busy || !state.redo.length) return;
    const operations = [...state.operations, state.redo[state.redo.length - 1]];
    const result = await refresh(operations);
    if (result) {
      state.operations = operations;
      state.redo.pop();
      render();
    }
  };
  $("target").onchange = () => {
    if (state.token) refresh(state.operations);
  };
  $("check").onclick = () => {
    if (state.token) refresh(state.operations);
  };
  $("save").onclick = save;
  $("close").onclick = async () => {
    if (state.busy) return;
    if (
      state.operations.length &&
      state.hash !== state.savedHash &&
      !window.confirm(t("confirmReset"))
    )
      return;
    try {
      await api("/api/shutdown", {});
    } catch {}
    document.body.replaceChildren(node("main", t("closed"), "closed"));
  };
}
bind();
language();
