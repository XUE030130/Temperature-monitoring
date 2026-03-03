# Screen OCR Temperature Logger

This project reads two temperature values (`temp_1`, `temp_2`) from live screen by OCR and writes them to Excel.

## 1) Install

### Python packages

```powershell
py -m pip install -r requirements.txt
```

### Tesseract OCR engine (Windows)

```powershell
winget install --id UB-Mannheim.TesseractOCR -e --accept-package-agreements --accept-source-agreements
```

Check installation:

```powershell
& "C:\Program Files\Tesseract-OCR\tesseract.exe" --version
```

If `tesseract` is not in PATH, set `tesseract_cmd` in `ocr_config.json`:

```json
"tesseract_cmd": "C:\\Program Files\\Tesseract-OCR\\tesseract.exe"
```

## 2) One-time ROI setup (screen)

Select two boxes in this order:
1. `temp_1` (upper temperature)
2. `temp_2` (lower temperature)

```powershell
py screen_ocr_logger.py --setup --setup-delay 3
```

Key usage in ROI window:
- Draw rectangle with mouse.
- Press `Space` or `Enter` to confirm each ROI.
- After 2 ROIs are selected, press `Esc` to finish.

This updates `ocr_config.json`.

## 3) Screen logging

Default behavior:
- Capture interval: `60` seconds.
- Each run creates a new Excel file with timestamp.
- Output never overwrites previous files.

Run:

```powershell
py screen_ocr_logger.py
```

Useful options:

```powershell
# capture once
py screen_ocr_logger.py --run-once --show-raw

# custom interval + auto stop after 10 minutes
py screen_ocr_logger.py --interval 10 --duration-seconds 600

# start after delay (switch to target window)
py screen_ocr_logger.py --start-delay 5
```

## 4) Output Excel format

### `screen_ocr_logger.py`
- `timestamp`
- `temp_1_c`
- `temp_2_c`
- `raw_temp_1`
- `raw_temp_2`

## 5) Config file (`ocr_config.json`) example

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

## 6) Troubleshooting

- OCR returns `N/A`:
  - Keep target app visible and not covered.
  - Redo ROI setup with tighter boxes around digits only.
  - Run with `--show-raw` to inspect OCR output.
- `Tesseract OCR engine was not found`:
  - Set `tesseract_cmd` in `ocr_config.json`.
- ROI selection hotkeys not working:
  - Click ROI window first, switch IME to English, use `Space` then `Esc`.
