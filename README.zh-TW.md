# DocxFix

[![CI](https://github.com/leavemagic-cyber/docxfix/actions/workflows/ci.yml/badge.svg)](https://github.com/leavemagic-cyber/docxfix/actions/workflows/ci.yml)
[![License: MIT](https://img.shields.io/badge/license-MIT-087f70.svg)](LICENSE)

**把亂掉的 Word 丟進去，拿回修好的副本。不用研究 Word，也不用上傳文件。**

[English](README.md)

![DocxFix 三步驟介面](docs/assets/docxfix-ui.png)

如果你曾用空白鍵對齊題號、逐項手打編號，或弄不懂怎麼把封面、目錄、
本文頁碼分開，DocxFix 就是處理這些問題。

它會把「看起來有對齊」的土法排版，換成 Word 真正看得懂的編號、縮排、
頁碼與跨頁表格，而且原檔完全不動。自動判斷只是預設，不是強制；題號與
頁碼永遠保留清楚可見的自選入口。

> **目前是 alpha：** 修好的副本請先看過，再拿去正式繳交。

## 三步完成

1. 放入 `.docx`。
2. 沿用自動判斷，或自己更換設定。
3. 按 **修好並下載副本**。

文件只會在你電腦上的 `127.0.0.1` 處理，不會送到外部伺服器、不用下載 AI
模型，也絕不覆寫原檔。

## Windows：雙擊就能用

到[最新版本](https://github.com/leavemagic-cyber/docxfix/releases/latest)下載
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
  台灣法條、數字章節。
- **頁碼可以自選**：不要改、全文連續、分段自選；頁碼樣式與起始值都能自己定。
- **目錄**：選擇要不要建立 Word 可更新的真正目錄結構。
- **跨頁表格**：讓表格自然接到下一頁、每頁重複表頭，並清掉固定列高等卡頁設定。

台灣題號選項的官方／校方依據整理在
[題號規則來源](docs/NUMBERING_REFERENCES.md)。

## 不亂改，是基本要求

- 永遠另存 `*-fixed.docx`，不覆寫原檔。
- 不改寫文字內容。
- 預設只勾高可信度項目，套用前可查看確切段落。
- `第1-1條`、跳號法條保留原文字，不擅自重編。
- 不會因為兩張表看起來相似，就擅自把它們合併。
- 拒絕外部網站呼叫本機介面；關閉程式時刪除暫存工作階段。

## 目前限制

- 第一版只支援 `.docx`；Word 流程穩定後再做 ODT。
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
docxfix fix 報告.docx --scheme tw-common --repair-tables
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
