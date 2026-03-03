# Omron E5CC 七段顯示擷取工具（專用版）

此專案為 **Omron PID 溫控器（E5CC 類型七段顯示）** 設計。  
用途是從螢幕擷取兩個 ROI（`temp_1`、`temp_2`），解析溫度並寫入 Excel。

## 1. 環境安裝（Windows）

```powershell
# 建立虛擬環境
py -m venv .venv

# 啟動虛擬環境
.\.venv\Scripts\Activate.ps1

# 安裝 Python 套件
py -m pip install --upgrade pip
py -m pip install -r requirements.txt
```

## 2. Tesseract（可選）

本專案主力可用 `sevenseg_cv`，不一定需要 Tesseract。  
若要使用 `hybrid` 或 `tesseract` 解碼模式，請先安裝：

```powershell
winget install --id UB-Mannheim.TesseractOCR -e
& "C:\Program Files\Tesseract-OCR\tesseract.exe" --version
```

## 3. 先做 ROI 擷取（最重要）

請先把目標畫面放到要擷取的螢幕，再執行：

```powershell
py screen_ocr_logger.py --config ocr_config_omron.json --monitor 2 --setup --setup-delay 3
```

操作方式：
1. 先框 `temp_1`（白色 PV 數字區）
2. 再框 `temp_2`（第二個數字區）
3. 每次框完按 `Enter`

完成後座標會寫入 `ocr_config_omron.json`。

## 4. 執行與測試

### 單次測試（建議先跑）

```powershell
py screen_ocr_logger.py --config ocr_config_omron.json --decoder sevenseg_cv --run-once --show-raw
```

### 連續擷取（每秒）

```powershell
py screen_ocr_logger.py --config ocr_config_omron.json --decoder sevenseg_cv --interval 1 --show-raw
```

### 一般執行（依 config 內預設間隔）

```powershell
py screen_ocr_logger.py --config ocr_config_omron.json --decoder sevenseg_cv
```

### 自訂擷取頻率 + 自動停止（每 30 秒，2000 秒後停止）

```powershell
py screen_ocr_logger.py --config ocr_config_omron.json --decoder sevenseg_cv --interval 30 --duration-seconds 2000
```

### 延遲開始擷取（先切換到目標畫面）

```powershell
py screen_ocr_logger.py --config ocr_config_omron.json --decoder sevenseg_cv --start-delay 5
```

## 5. 輸出檔案

每次執行會建立一份新的 Excel 檔案，例如：

- `temperature_log_20260304_013000.xlsx`

欄位如下：

- `timestamp`
- `temp_1_c`
- `temp_2_c`
- `raw_temp_1`
- `raw_temp_2`

## 6. 常用參數

- `--config`：指定設定檔（建議用 `ocr_config_omron.json`）
- `--monitor`：指定擷取螢幕編號
- `--setup`：進入 ROI 框選模式
- `--setup-delay`：框選前延遲秒數
- `--decoder`：`sevenseg_cv` / `hybrid` / `tesseract`
- `--interval`：擷取間隔秒數
- `--duration-seconds`：自動停止秒數
- `--run-once`：只擷取一次
- `--show-raw`：顯示原始解碼字串

## 7. 建議設定（Omron）

- 優先使用：`--decoder sevenseg_cv`
- `temp_1` 盡量只框白色數字本體，不要包含太多邊框與反光
- 若辨識飄移，先重新 `--setup` 重框 ROI
