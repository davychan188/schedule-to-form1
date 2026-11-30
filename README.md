# Schedule to Form 1

專為有 Zone / TRMZ 的 Tree Assessment Schedule 設計（例如 Queen Mary Hospital、Kowloon Hospital）。

## 網頁版（可共用）

開啟：[https://davychan188.github.io/schedule-to-form1/](https://davychan188.github.io/schedule-to-form1/)

把 Tree Assessment Schedule（`.xlsx` / `.xls`）拖進頁面，即可產生 Section 4 / 5 / 6 及 Form 1 Table (A)。亦可只在「相片路徑」欄貼上檔案總管「複製為路徑」的清單（不需先上傳 Excel），按英文 A–Z 列出相片 Remarks 用字分析。同一棵樹若出現類似 defect 用字（例如 leaning 與 severely leaning），會作出提示，但不會自動改用字或統計。檔案只在瀏覽器處理，不會上載到伺服器。可用「列印 / 存 PDF」輸出。Private 模式匯出的 Excel 另有全部 Zone 合共的「Form 1 A 貼上」「Form 1 B 貼上」，以及各 Zone 的「Form 1 A 貼上 Z1」等，欄位對齊 2025 年 9 月官方 Form 1（由 A1／C1 複製到 Form!A42／C42 及 A51／C51）；每個 Zone 貼到各自一份官方 Form 1 工作簿。舊版仍有 Sheet1／Sheet2 的合共官方表格，可繼續複製同名工作表。

單元測試：

```bash
node test-photo-remarks.js
node test-similar-defects.js
node test-photo-spelling.js
node test-dead-species.js
node test-form1-private.js
```

## 桌面版（Python）

由 Schedule 產生 Cover／Form 1 Excel（及可選 Word Cover）。排除 Removed、Duplicate／not in use、Out of LOT、Construction area、Outside boundary。

需要 Python 3，以及：

```bash
pip install pandas openpyxl python-docx
```

```bash
python Schedule_to_Form1.py
```

（Word Cover 需要 `python-docx`；沒有仍可出 Excel。）
