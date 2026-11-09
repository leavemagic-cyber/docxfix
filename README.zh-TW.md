# DocxFix

[![CI](https://github.com/leavemagic-cyber/docxfix/actions/workflows/ci.yml/badge.svg)](https://github.com/leavemagic-cyber/docxfix/actions/workflows/ci.yml)
[![License: MIT](https://img.shields.io/badge/license-MIT-087f70.svg)](LICENSE)

**只改這一段的題號，不用重排整份。離線處理，原檔一直都在。**

[English](README.md)

![DocxFix 本機段落題號編輯介面](docs/assets/docxfix-editor-zh.png)

如果你曾用空白鍵對齊題號、逐項手打編號，或弄不懂怎麼把封面、目錄、
本文頁碼分開，DocxFix 會修復頁面底下真正壞掉的結構。

它會把「看起來有對齊」的土法排版，換成 Word 真正看得懂的編號、縮排、
分節、欄位與表格設定，而且原檔完全不動。自動判斷只是預設，不是強制；
題號與頁碼永遠保留清楚可見的自選入口，每次也能下載實際修改紀錄。

> **目前是 alpha：** 修好的副本請先看過，再拿去正式繳交。

## 選段落、調整、另存

1. 放入 `.docx` 或 `.odt`。
2. 從正文或可搜尋的大綱，選取想調整的段落。
3. 分別選階層、標號、編號方式，先預覽再套用。
4. 隨時復原、重做，最後按 **另存整理好的文件**。

原本是「一、」，只想把其中一段改成第四層、用「a.」？可以分開選。
自訂「附件{n}：」仍是真正的自動編號，也能選擇要不要連同下層一起移動。
「加入同一清單」會沿用該清單的階層與標號，讓之後的增刪持續連動；
想用不同格式，也能從指定段落的下一號另起一份清單。
是否納入目錄另外設定；字型與段落語言預設保留，只有主動選擇才改。

上方 **目錄、頁碼與表格** 可開啟既有的 DOCX 自動整理流程，處理封面／目錄／
本文分段頁碼、跨頁表格和題號規則包，功能詳見下方。

## 離線相容檢查

選擇接下來用 Word、Google 文件、LibreOffice 或政府 MODA ODF 工具開啟，
就能查看字型、中文題號、分節和自動欄位／修訂等提醒。
Google 文件是檢查下載後的檔案，不會上傳 Google；ODT 也直接處理，不強迫來回轉 Word。

編輯器直接修改原文件的 XML，並核對未修改的檔案組件是否逐位元相同，
包括圖片、字型、樣式和頁首頁尾。網頁上的文字預覽不會拿來重做整份文件，
也不是精確的分頁預覽。工具不會安裝或攜帶字型，接收端缺字型仍可能跑版。

LibreOffice 的全形數字會受段落語言影響；在字型選項選繁中，也會修改該段
校對語言，因此需要明確選擇。已用 LibreOffice 26.2.5.2 實際開啟合成文件，
檢查中文大小寫數字、甲乙、英文字母、羅馬數字、繁中語言下的全形數字與 9 → 10。
尚未逐一在 Word、Google 文件、MODA 實測，不能保證各套軟體顯示完全一致。

文件只會在你電腦上的 `127.0.0.1` 處理，不會送到外部伺服器、不用下載 AI
模型，也絕不覆寫原檔。

## Windows：雙擊就能用

到[新版測試版](https://github.com/leavemagic-cyber/docxfix/releases/tag/v0.3.0a1)下載
`DocxFix-windows-x64.exe`，雙擊後瀏覽器會自動打開。用完按右上角 **關閉**，
程式就會乾淨停止，不會躲在背景。

alpha 單檔程式目前尚未購買程式碼簽章，因此 Windows 可能顯示「未知的發行者」。
每個版本都會附 SHA-256 檔供核對。

## 目前能修什麼

- **手打題號與空白鍵對齊**：移除題號前後用來排版的空白，改成真正的多層次
  編號、凸排與定位點。
- **段首假縮排**：改成真正的首行縮排。明確的中文空白鍵排版會自動處理；
  有疑義的情況留給使用者勾選。
- **題號可以自選**：自動判斷、不改題號、學位論文、台灣公文、繁中一般文件、
  台灣法條、英文法律文件、數字章節，或自己匯入規則包。
- **題號規則可以分享**：把內建階層匯出成 JSON，修改、驗證後，就能在介面或
  命令列重複使用，不必每份文件重新設定。
- **頁碼可以自選**：不要改、全文連續、分段自選；頁碼樣式與起始值都能自己定。
- **目錄**：選擇要不要建立 Word 可更新的真正目錄結構。
- **跨頁表格**：讓表格自然接到下一頁、每頁重複表頭，並清掉固定列高等卡頁設定。
- **修復紀錄**：下載 JSON，逐項查看哪一段被選中、修改前後文字、可信度、原因，
  以及哪些項目刻意沒有改。

台灣題號選項的官方／校方依據整理在
[題號規則來源](docs/NUMBERING_REFERENCES.md)；可攜式 JSON 格式整理在
[自訂題號規則包](docs/CUSTOM_RULE_PACKS.md)。

## 已經有 Word 排版工具，為什麼還做？

這個類別並不是沒人做。[Word-Formatter-Pro](https://github.com/cwyalpha/Word-Formatter-Pro)
與 [docformat-gui](https://github.com/KaguraNanaga/docformat-gui) 處理廣泛的文件整理，
[thesis-typeset](https://github.com/153lsr/thesis-typeset) 則著重可設定的論文格式。
DocxFix 刻意只把四件事做深：

- 把手工假裝的版面，修成 Word 原生結構；
- 套用前先讓人看、讓人選，不黑箱全改；
- 題號階層能跨語言、跨單位分享；
- 修完留下修改證據，不只叫使用者相信結果。

它不是萬用學校範本引擎、不幫你改文章，也不是 AI 美化文件工具。

## 不亂改，是基本要求

- 永遠另存 `*-fixed.docx` 或 `*-fixed.odt`，不覆寫原檔。
- 不改寫文字內容。
- 自動整理流程預設只勾高可信度項目，套用前可查看確切段落。
- `第1-1條`、跳號法條保留原文字，不擅自重編。
- 不會因為兩張表看起來相似，就擅自把它們合併。
- 拒絕外部網站呼叫本機介面；關閉程式時刪除暫存工作階段。

## 目前限制

- 段落編輯器支援 `.docx` 和 `.odt`；自動頁碼、目錄、表格，以及原本命令列
  `scan`／`fix` 仍只處理 DOCX。
- ODT 同一題號若包含多段文字、表格、特殊清單標頭或引用上層的複合題號，
  會保留原結構並拒絕重排；只改字型不需要拆清單。
- 數位簽章文件，以及含自動欄位或修訂的選取段落，會受到保護。
  無法解析的題號需要明確選擇新樣式；任意自訂序列不會偷偷改成手打文字，
  卻宣稱能自動編號。目前支援標準自動序列加自訂文字，或單一固定符號。
- 已在轉檔時遺失的格式，不能只靠轉檔後的文件可靠還原；副本仍需在目標軟體確認。
- 自動頁碼設定目前要求原檔只有一個分節；奇偶頁不同頁尾也會直接拒絕，
  不會只改一半卻假裝成功。分段頁碼若遇到含圖片或超連結的頁尾也會先拒絕，
  避免複製後悄悄弄壞關聯。
- 處理一般正文段落與表格，不處理文字方塊，也不保證符合每間學校的獨有範本。
- 目錄是 Word 欄位；若開啟後尚未更新，請在 Word 執行更新欄位。
- PPTX 不硬塞進第一版：投影片的文字超框與物件對齊需要另一套引擎。

## Python 與命令列

```powershell
python -m pip install "git+https://github.com/leavemagic-cyber/docxfix.git"
docxfix
```

執行 `docxfix` 會打開相同的本機介面。也能直接使用命令列：

```powershell
docxfix scan 報告.docx
docxfix schemes --export en-legal --output 我的題號.json
docxfix fix 報告.docx --scheme-file 我的題號.json --repair-tables --report 修復紀錄.json
docxfix fix 論文.docx --front-start 4 --body-start 12 --front-format lowerRoman
docxfix fix 報告.docx --continuous-page-numbers --page-format decimal --page-start 1
```

## 開發

```powershell
python -m pip install -e ".[dev]"
pytest -q
ruff check .
ruff format --check .
```

所有測試文件都是程式產生的假資料；repo 內沒有任何使用者文件。

MIT 授權。
