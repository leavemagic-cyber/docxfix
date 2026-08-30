# Numbering and page-number references

[繁體中文](#繁體中文) · [English](#english)

Checked: 2026-08-31

## 繁體中文

DocxFix 的選項是「常用且有來源的起點」，不是全台唯一格式。學校、期刊、
機關與個別範本可能另有規定，所以自動判斷永遠可以改成其他題號，頁碼也能選擇
不修改、全文連續或分段自訂。

### 學位論文

內建五層為：

`壹、 → 一、 → （一） → 1. → （1）`

- 國立中央大學歷史研究所的《論文體例》列出
  `壹、一、（一）、1.、(1)`，並規定括號採全形；不同來源在最末層括號字形上
  仍可見差異。
- 國立臺中教育大學一份《論文撰寫及印製須知》列出
  `壹、一、(一)、1、(1)`，也規定摘要及目次用羅馬頁碼、本文及附錄用阿拉伯
  頁碼。

因此這是常見論文選項，不是所有學校的強制標準。送件前仍應以自己的學校、系所
或期刊範本為準。

來源：

- [國立中央大學歷史研究所：論文體例](https://his.ncu.edu.tw/p/405-1018-11089,c2133.php?Lang=zh-tw)
- [國立臺中教育大學：論文撰寫及印製須知（PDF）](https://strm.ntcu.edu.tw/download.php?dir=archive&filename=5dc966bae1842f16be0eb75cb608d950.pdf&title=%E8%AB%96%E6%96%87%E6%92%B0%E5%AF%AB%E8%88%87%E5%8D%B0%E8%A3%BD%E9%A0%88%E7%9F%A5)

### 台灣公文

內建四層為：

`一、 → (一) → １、 → (１)`

行政院 2023 年第 7 版《文書處理手冊》第 16 點及附件 3 規定分項標號另列縮格，
使用中文數字、半形括號與全形阿拉伯題號。DocxFix 的「台灣公文」只實作這四層；
`甲、`保留在「繁中一般文件」作為額外自選層級，不宣稱是官方公文第五層。

來源：

- [行政院：2023 年修正文書處理手冊](https://www.ey.gov.tw/Page/F0CD366C64B5A15C/ecb75289-a85d-45be-9fb0-0fa64c302b54)

### 台灣法條

內建結構為：

`第1條 → 項（不編號、空二字） → 一、 → （一） → １、`

《中央法規標準法》第 8 條規定法規分為條、項、款、目：項不冠數字並空二字，
款用中文數字，目用括號中文數字；目再細分時用全形阿拉伯數字。DocxFix 不把
「項」偽造成一個看得見的題號，而是處理成真正縮排。遇到 `第1-1條` 或跳號時，
保留原條號文字，只加入文件結構，避免錯誤重編。

來源：

- [全國法規資料庫：中央法規標準法第 8 條](https://law.moj.gov.tw/LawClass/LawSingle.aspx?pcode=A0030133&flno=8)

### 英文法律文件、繁中一般文件與數字章節

- 「繁中一般文件」使用
  `一、 → （一） → 1、 → （1） → 甲、`，是常見且方便的實用組合，
  不標示為公文或論文官方標準。
- 「英文法律文件」使用 `I. → A. → 1. → a. → (1) → (a)`，是合約、政策與
  法律工作中常見的實用起點，不宣稱為任何法院、政府或出版社的唯一標準。
- 「數字章節」使用 `1 → 1.1 → 1.1.1 …`，供英文、技術報告與採十進位章節的
  文件選用。

這三種實用組合若不符合單位規定，可以先匯出再修改成
[自訂題號規則包](CUSTOM_RULE_PACKS.md)。

## English

DocxFix presets are evidence-based starting points, not universal rules. A school,
journal, agency, or template can require a different hierarchy, which is why both
numbering and pagination always remain user-selectable.

- **Taiwan thesis:** `壹、 → 一、 → （一） → 1. → （1）`, based on common
  university guidance. Institutions differ, especially in punctuation and brackets.
- **Taiwan official document:** `一、 → (一) → １、 → (１)`, following the
  Executive Yuan's 2023 seventh-edition handbook. The extra `甲、` level belongs to
  the general Traditional Chinese preset, not the official preset.
- **Taiwan statute:** `第1條 → unnumbered paragraph → 一、 → （一） → １、`,
  following Article 8 of the Central Regulation Standard Act. Inserted article labels
  are preserved instead of blindly renumbered.
- **English legal outline:** `I. → A. → 1. → a. → (1) → (a)`, a practical
  starting point for contracts, policies, and legal work rather than a claim of one
  universal legal standard.
- **Custom rule packs:** any built-in hierarchy can be exported, edited, validated,
  and shared using the [portable JSON format](CUSTOM_RULE_PACKS.md).
- **Pagination:** a common thesis split uses Roman numerals for front matter and
  Arabic numerals for the body. DocxFix also lets the user preserve existing page
  numbers, use one continuous sequence, or choose both formats and starting values.

The source links in the Traditional Chinese section above are the references used by
the built-in presets.
