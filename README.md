# PII Scan Tool

高效能資料夾級個人資料（PII）掃描工具，輸出 Excel 報告。

支援台灣身分證號（含檢核碼驗證）、手機/市話、Email、信用卡卡號（Luhn 檢核）、居留證/統一證號、IPv4 位址等格式偵測，涵蓋純文字、PDF（文字層 + OCR）、Office 開放格式（docx/xlsx/pptx）、圖片檔。

## 下載免安裝版本

到 [Releases](../../releases) 頁面下載對應平台的壓縮檔：
- `PiiScan-macOS.zip`
- `PiiScan-Windows.zip`

兩者都已內含 Tesseract OCR 執行檔與中英文語言包，**不需要另外安裝 Python、Homebrew 或任何套件**，解壓縮後直接執行即可。

### macOS 用法
```bash
unzip PiiScan-macOS.zip
cd PiiScan-macOS
xattr -cr .   # 必做：移除下載隔離標記，否則程式會被系統直接強制關閉、無任何提示
./pii_scan --input <資料夾或檔案路徑> --output report.xlsx --workers 8
```
`xattr -cr .` 這步**不能省略**：macOS 會替下載並解壓縮的檔案自動加上「隔離」標記，
沒有這個標記移除步驟，系統會在你來得及按任何「打開」按鈕之前，就以「簽章驗證失敗」
直接強制關閉本程式（沒有任何錯誤視窗）。這道指令只是移除標記，不會更動任何檔案內容。

若做完 `xattr -cr .` 後仍跳出「無法確認開發者」的提示視窗，請在 Finder 對 `pii_scan`
按右鍵選「打開」，或到「系統設定 > 隱私權與安全性」允許執行。

### Windows 用法
```powershell
PiiScan-Windows\pii_scan.exe --input <資料夾或檔案路徑> --output report.xlsx --workers 8
```

## 從原始碼執行（開發模式）

```bash
pip install -r requirements.txt
brew install tesseract tesseract-lang   # macOS，或 Windows 安裝 Tesseract-OCR 官方版並確保在 PATH 上
python3 pii_scan.py --input <資料夾或檔案> --output report.xlsx
```

## 效能設計

1. **分層掃描**：PDF 每頁文字層字數足夠時直接用文字層，不需 OCR
2. **智慧補強**：頁面內嵌圖片數 ≥2（疑似夾帶截圖）時，額外排一次整頁高解析度 OCR，兼顧速度與召回率
3. **內嵌圖片去重**：相同內容的圖片以 hash 比對，只 OCR 一次
4. **全域任務池平行化**：所有 OCR 任務彙整成一個佇列，用執行緒池統一平行執行
5. **增量快取**：以檔案路徑/大小/mtime 為 key，未變更的檔案直接套用上次結果（`--incremental`）
6. **語言包精簡**：預設只載入 `chi_tra+eng`（不含 `chi_sim`），純繁體中文文件下比三語言包快約 35-50%、辨識也更準。
   文件含簡體中文時可用 `--lang chi_tra+chi_sim+eng` 加回來（會變慢）

## Excel 報告結構

- **詳細命中清單**：每筆命中的檔案、頁碼/來源、類型、遮罩後內容、信心等級、檢核碼，依風險等級套色
- **摘要**：每檔案一列的統計，標示是否建議人工複核
- **高風險清單**：只列高信心且屬敏感類型（身分證/居留證/信用卡）的命中

## 已知限制

- 規則式（regex + checksum）偵測，無法辨識姓名、地址等非結構化個資
- 手寫內容（如掃描簽到單）OCR 準確率偏低，仍需人工抽查
- 舊版 Office 格式（.doc/.ppt/.xls）目前不支援，需先轉檔
- 報告僅供初步篩檢參考，重要用途請搭配人工複核
