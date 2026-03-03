# 螢幕 OCR 溫度記錄器

此專案會透過 OCR 從螢幕擷取兩個溫度欄位（`temp_1`、`temp_2`），並持續寫入 Excel。

## 功能說明

- 擷取螢幕指定區域文字並轉成溫度數值
- 支援一次性擷取或固定間隔連續擷取
- 每次執行自動建立帶時間戳記的新 Excel，避免覆蓋舊檔
- 可輸出原始 OCR 字串，方便除錯

## 環境需求

- Python 3.9 以上（建議）
- Tesseract OCR 引擎
- `requirements.txt` 中列出的 Python 套件

## 快速開始（含虛擬環境）

### 1) 建立虛擬環境（只需一次）

```powershell
# Windows
py -m venv .venv
```

```bash
# macOS / Linux
python3 -m venv .venv
```

### 2) 啟動虛擬環境

```powershell
# Windows PowerShell
.\.venv\Scripts\Activate.ps1
```

```bat
:: Windows CMD
.\.venv\Scripts\activate.bat
```

```bash
# macOS / Linux
source .venv/bin/activate
```

啟動後終端機前方通常會出現 `(.venv)`。

### 3) 安裝 Python 套件

```powershell
python -m pip install --upgrade pip
python -m pip install -r requirements.txt
```

### 4) 安裝 Tesseract OCR（Windows 範例）

```powershell
winget install --id UB-Mannheim.TesseractOCR -e --accept-package-agreements --accept-source-agreements
```

檢查是否可用：

```powershell
& "C:\Program Files\Tesseract-OCR\tesseract.exe" --version
```

若系統 PATH 找不到 `tesseract`，請在 `ocr_config.json` 設定：

```json
"tesseract_cmd": "C:\\Program Files\\Tesseract-OCR\\tesseract.exe"
```

## 首次設定 ROI（框選溫度區域）

請依序框兩個區域：

1. `temp_1`（上方溫度）
2. `temp_2`（下方溫度）

```powershell
python screen_ocr_logger.py --setup --setup-delay 3
```

ROI 視窗操作：

- 滑鼠拖曳框選
- 每個框按 `Enter` 或 `Space` 確認
- 完成 2 個框後按 `Esc` 結束

設定會寫回 `ocr_config.json`。

## 開始記錄

預設行為：

- 每 `60` 秒擷取一次
- 每次執行建立新的時間戳記 Excel
- 直到手動按 `Ctrl+C` 停止

```powershell
python screen_ocr_logger.py
```

常用參數：

```powershell
# 只擷取一次，並顯示 OCR 原始字串
python screen_ocr_logger.py --run-once --show-raw

# 每 10 秒擷取，10 分鐘後自動停止
python screen_ocr_logger.py --interval 10 --duration-seconds 600

# 延遲 5 秒再開始（方便切到目標畫面）
python screen_ocr_logger.py --start-delay 5

# 覆寫輸出檔名基底（實際仍會自動加上時間戳記）
python screen_ocr_logger.py --excel my_log.xlsx
```

## 輸出資料格式（Excel 欄位）

- `timestamp`
- `temp_1_c`
- `temp_2_c`
- `raw_temp_1`
- `raw_temp_2`

## `ocr_config.json` 範例

```json
{
  "monitor_index": 1,
  "interval_seconds": 60.0,
  "excel_path": "temperature_log.xlsx",
  "sheet_name": "log",
  "tesseract_cmd": "C:\\Program Files\\Tesseract-OCR\\tesseract.exe",
  "rois": {
    "temp_1": [1322, 149, 49, 21],
    "temp_2": [1324, 251, 47, 21]
  }
}
```

## 常見問題

- OCR 一直是 `N/A`
  - 確認目標視窗可見且未被遮住
  - 重新框選 ROI，盡量只框數字本體
  - 加上 `--show-raw` 觀察辨識結果
- 出現 `Tesseract OCR engine was not found`
  - 確認 Tesseract 已安裝，或在 `ocr_config.json` 指定 `tesseract_cmd`
- ROI 快捷鍵沒反應
  - 先點一下 ROI 視窗
  - 切到英文輸入法後再按 `Enter` / `Space` / `Esc`

## 關閉虛擬環境

```bash
deactivate
```
