# Custom numbering rule packs

[繁體中文](#繁體中文) · [English](#english)

Format: `docxfix-numbering-scheme/v1`

## 繁體中文

規則包是一個可分享的 JSON 檔，用來告訴 DocxFix：「文件裡手打的題號長什麼
樣子，以及要把它轉成哪一種 Word 原生多層次編號。」它不含文件內容，也不會
執行程式碼。

最簡單的起點，是先匯出一個接近需求的內建規則：

```powershell
docxfix schemes
docxfix schemes --export en-legal --output 我的題號.json
docxfix scan 報告.docx --scheme-file 我的題號.json
docxfix fix 報告.docx --scheme-file 我的題號.json --report 修復紀錄.json
```

本機介面的「題號規則」區也能直接匯出、匯入及驗證。匯入後仍會先顯示掃描
結果，不會略過預覽就直接修改。

以下是一個兩層規則包：

```json
{
  "schema": "docxfix-numbering-scheme/v1",
  "id": "team-policy",
  "name": {
    "zh-TW": "團隊政策",
    "en": "Team policy"
  },
  "description": {
    "zh-TW": "政策文件使用的兩層題號。",
    "en": "Two levels for policy documents."
  },
  "levels": [
    {
      "number_format": "upperRoman",
      "level_text": "%1.",
      "sample": "I.",
      "marker_pattern": "[IVXLCDM]+[.．]"
    },
    {
      "number_format": "upperLetter",
      "level_text": "%2.",
      "sample": "A.",
      "marker_pattern": "[A-Z][.．]"
    }
  ]
}
```

驗證規則：

- `id` 只能使用小寫英文字母、數字、點、底線與連字號。
- `levels` 必須有 1 至 9 層。
- 每層的 `level_text` 必須包含自己的 `%層級`，而且不能引用更深層。
- `marker_pattern` 是用來辨識手打題號的正規表示式；請只描述題號本身，
  不要包含後面的標題文字。
- 支援的 `number_format`：`decimal`、`decimalFullWidth`、
  `ideographLegalTraditional`、`ideographTraditional`、`taiwaneseCounting`、
  `upperLetter`、`lowerLetter`、`upperRoman`、`lowerRoman`。
- DocxFix 會拒絕無效 JSON、未知格式、無效正規表示式與超過長度限制的欄位。

## English

A rule pack is a portable JSON file that tells DocxFix what manually typed
markers look like and which native Word multilevel numbering they should become.
It contains no document text and executes no code.

Start by exporting the closest built-in pack, edit it, then import it in the
local interface or CLI:

```powershell
docxfix schemes
docxfix schemes --export en-legal --output my-outline.json
docxfix scan contract.docx --scheme-file my-outline.json
docxfix fix contract.docx --scheme-file my-outline.json --report repair.json
```

The interface validates imported packs and still shows the normal candidate
preview before anything is changed. See the bilingual example and validation
rules above for the complete v1 shape.
