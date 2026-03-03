#!/usr/bin/env python3
"""Capture temperature values from screen regions and append to an Excel file."""

from __future__ import annotations

import argparse
import json
import re
import sys
import time
from datetime import datetime
from pathlib import Path
from typing import Dict, List, Optional, Set, Tuple
from zipfile import BadZipFile

REQUIRED_PACKAGES = {
    "cv2": "opencv-python",
    "mss": "mss",
    "numpy": "numpy",
    "pytesseract": "pytesseract",
    "openpyxl": "openpyxl",
}

missing_packages: List[str] = []
for module_name, package_name in REQUIRED_PACKAGES.items():
    try:
        globals()[module_name] = __import__(module_name)
    except ImportError:
        missing_packages.append(package_name)

if missing_packages:
    unique = sorted(set(missing_packages))
    print("Missing Python packages:", ", ".join(unique))
    print("Install with:")
    print(f"  python3 -m pip install {' '.join(unique)}")
    sys.exit(1)

from openpyxl import Workbook, load_workbook

CONFIG_TEMPLATE = {
    "monitor_index": 1,
    "interval_seconds": 60.0,
    "excel_path": "temperature_log.xlsx",
    "sheet_name": "log",
    "tesseract_cmd": "",
    "rois": {},
}

ROI_NAMES = ("temp_1", "temp_2")
OCR_CONFIG = r"--psm 7 -c tessedit_char_whitelist=0123456789.-,C°"
NUMBER_PATTERN = re.compile(r"-?\d+(?:[.,]\d)?")
NUMBER_TOKEN_PATTERN = re.compile(r"-?\d+(?:[.,]\d+)?")
TEMP_MIN_C = 0.0
TEMP_MAX_C = 80.0


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description=(
            "OCR temperature values from two selected screen regions and write to Excel."
        )
    )
    parser.add_argument(
        "--config",
        default="ocr_config.json",
        help="Path to config file (default: ocr_config.json).",
    )
    parser.add_argument(
        "--setup",
        action="store_true",
        help="Capture one screenshot and interactively select 2 ROIs.",
    )
    parser.add_argument(
        "--setup-delay",
        type=float,
        default=0.0,
        help="Delay seconds before setup screenshot (so you can switch to target app).",
    )
    parser.add_argument(
        "--monitor",
        type=int,
        help="Monitor index for screen capture (default from config, usually 1).",
    )
    parser.add_argument(
        "--interval",
        type=float,
        help="Capture interval in seconds (overrides config).",
    )
    parser.add_argument(
        "--excel",
        help="Excel output path (overrides config).",
    )
    parser.add_argument(
        "--run-once",
        action="store_true",
        help="Capture once, write one row, then exit.",
    )
    parser.add_argument(
        "--start-delay",
        type=float,
        default=0.0,
        help="Delay seconds before first capture (switch to target app).",
    )
    parser.add_argument(
        "--duration-seconds",
        type=float,
        default=0.0,
        help="Stop automatically after this many seconds (0 means run until Ctrl+C).",
    )
    parser.add_argument(
        "--show-raw",
        action="store_true",
        help="Print raw OCR text for each ROI.",
    )
    return parser.parse_args()


def load_config(path: Path) -> Dict:
    config = json.loads(json.dumps(CONFIG_TEMPLATE))
    if not path.exists():
        return config

    with path.open("r", encoding="utf-8") as f:
        loaded = json.load(f)

    if not isinstance(loaded, dict):
        raise ValueError("Config file must be a JSON object.")

    for key in ("monitor_index", "interval_seconds", "excel_path", "sheet_name", "tesseract_cmd"):
        if key in loaded:
            config[key] = loaded[key]

    if isinstance(loaded.get("rois"), dict):
        normalized_rois: Dict[str, List[int]] = {}
        for name, roi in loaded["rois"].items():
            parsed = normalize_roi(roi)
            if parsed is not None:
                normalized_rois[name] = parsed
        config["rois"] = normalized_rois

    return config


def save_config(path: Path, config: Dict) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8") as f:
        json.dump(config, f, indent=2)
        f.write("\n")


def normalize_roi(roi: object) -> Optional[List[int]]:
    if not isinstance(roi, (list, tuple)) or len(roi) != 4:
        return None

    try:
        x, y, w, h = [int(v) for v in roi]
    except (TypeError, ValueError):
        return None

    if w <= 0 or h <= 0:
        return None

    return [x, y, w, h]


def get_monitor(sct: mss.mss, monitor_index: int) -> Dict:
    monitors = sct.monitors
    if monitor_index < 1 or monitor_index >= len(monitors):
        raise ValueError(
            f"Monitor index {monitor_index} is invalid. Available range: 1..{len(monitors)-1}."
        )
    return monitors[monitor_index]


def capture_monitor_bgr(sct: mss.mss, monitor_index: int) -> Tuple["numpy.ndarray", Dict]:
    monitor = get_monitor(sct, monitor_index)
    grabbed = sct.grab(monitor)
    frame = cv2.cvtColor(numpy.array(grabbed), cv2.COLOR_BGRA2BGR)
    return frame, monitor


def setup_rois(config: Dict, config_path: Path, delay_seconds: float = 0.0) -> int:
    monitor_index = int(config.get("monitor_index", 1))

    if delay_seconds > 0:
        print(f"Setup screenshot in {delay_seconds:.1f} seconds. Switch to target window now...")
        time.sleep(delay_seconds)

    with mss.mss() as sct:
        frame, monitor = capture_monitor_bgr(sct, monitor_index)

    print("Select 2 regions in order: temp_1 then temp_2.")
    print("Press ENTER after each selection. Press SPACE/ESC when done.")
    rois = cv2.selectROIs(
        "Select temp_1 then temp_2",
        frame,
        showCrosshair=True,
        fromCenter=False,
    )
    cv2.destroyAllWindows()

    if len(rois) < 2:
        print("Setup cancelled: you must select at least 2 regions.")
        return 1

    if len(rois) > 2:
        print("More than 2 regions selected. Using the first 2 regions only.")

    absolute_rois: Dict[str, List[int]] = {}
    for name, roi in zip(ROI_NAMES, rois[:2]):
        x, y, w, h = [int(v) for v in roi]
        absolute_rois[name] = [
            x + int(monitor["left"]),
            y + int(monitor["top"]),
            w,
            h,
        ]

    config["rois"] = absolute_rois
    save_config(config_path, config)
    print(f"ROI setup complete. Saved config: {config_path}")
    for name in ROI_NAMES:
        print(f"  {name}: {absolute_rois[name]}")
    return 0


def crop_absolute_roi(frame: "numpy.ndarray", monitor: Dict, roi: List[int]) -> Optional["numpy.ndarray"]:
    x, y, w, h = roi
    local_x = x - int(monitor["left"])
    local_y = y - int(monitor["top"])

    x1 = max(local_x, 0)
    y1 = max(local_y, 0)
    x2 = min(local_x + w, int(monitor["width"]))
    y2 = min(local_y + h, int(monitor["height"]))

    if x1 >= x2 or y1 >= y2:
        return None
    return frame[y1:y2, x1:x2]


def parse_number(text: str) -> Optional[float]:
    cleaned = text.replace("O", "0").replace("o", "0")
    match = NUMBER_PATTERN.search(cleaned)
    if not match:
        return None
    try:
        return float(match.group(0).replace(",", "."))
    except ValueError:
        return None


def ocr_temperature(crop: "numpy.ndarray") -> Tuple[Optional[float], str]:
    gray = cv2.cvtColor(crop, cv2.COLOR_BGR2GRAY)
    enlarged = cv2.resize(gray, None, fx=3.0, fy=3.0, interpolation=cv2.INTER_CUBIC)
    denoised = cv2.GaussianBlur(enlarged, (3, 3), 0)
    _, binary = cv2.threshold(denoised, 0, 255, cv2.THRESH_BINARY + cv2.THRESH_OTSU)

    candidates = [binary, cv2.bitwise_not(binary)]
    best_raw = ""
    for image in candidates:
        raw = pytesseract.image_to_string(image, config=OCR_CONFIG).strip()
        value = parse_number(raw)
        if value is not None:
            return value, raw
        if len(raw) > len(best_raw):
            best_raw = raw

    return None, best_raw


def collect_candidate_values(raw: str, parsed_value: Optional[float]) -> List[float]:
    candidates: Set[float] = set()
    if parsed_value is not None:
        candidates.add(parsed_value)
        if abs(parsed_value) >= 100:
            candidates.add(parsed_value / 10.0)
            candidates.add(parsed_value / 100.0)

    token_match = NUMBER_TOKEN_PATTERN.search(raw.replace(" ", ""))
    if token_match:
        token = token_match.group(0).replace(",", ".")
        try:
            candidates.add(float(token))
        except ValueError:
            pass

        if "." in token:
            int_part, dec_part = token.split(".", 1)
            sign = ""
            if int_part.startswith("-"):
                sign = "-"
                int_part = int_part[1:]
            if len(int_part) >= 3 and dec_part:
                for i in range(len(int_part)):
                    trimmed = int_part[:i] + int_part[i + 1 :]
                    if not trimmed:
                        continue
                    fixed = f"{sign}{trimmed}.{dec_part}"
                    try:
                        candidates.add(float(fixed))
                    except ValueError:
                        continue

    return sorted(candidates)


def sanitize_temperature_value(
    value: Optional[float],
    raw: str,
    previous_value: Optional[float],
) -> Optional[float]:
    if value is None and not raw:
        return None

    candidates = [
        candidate
        for candidate in collect_candidate_values(raw, value)
        if TEMP_MIN_C <= candidate <= TEMP_MAX_C
    ]
    if not candidates:
        return None

    if previous_value is not None:
        return min(candidates, key=lambda c: abs(c - previous_value))
    return candidates[0]


def ensure_workbook(excel_path: Path, sheet_name: str) -> None:
    excel_path.parent.mkdir(parents=True, exist_ok=True)

    if excel_path.exists():
        wb = load_workbook(excel_path)
        if sheet_name not in wb.sheetnames:
            ws = wb.create_sheet(title=sheet_name)
            ws.append(["timestamp", "temp_1_c", "temp_2_c", "raw_temp_1", "raw_temp_2"])
        wb.save(excel_path)
        wb.close()
        return

    wb = Workbook()
    ws = wb.active
    ws.title = sheet_name
    ws.append(["timestamp", "temp_1_c", "temp_2_c", "raw_temp_1", "raw_temp_2"])
    wb.save(excel_path)
    wb.close()


def build_run_excel_path(base_excel_path: Path) -> Path:
    """Create a unique Excel path for this run, based on timestamp."""
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    suffix = base_excel_path.suffix or ".xlsx"
    directory = base_excel_path.parent
    stem = base_excel_path.stem or "temperature_log"

    candidate = directory / f"{stem}_{timestamp}{suffix}"
    index = 1
    while candidate.exists():
        candidate = directory / f"{stem}_{timestamp}_{index}{suffix}"
        index += 1
    return candidate


def append_row(excel_path: Path, sheet_name: str, row: List[object]) -> None:
    last_error: Optional[Exception] = None

    for attempt in range(3):
        wb = None
        try:
            ensure_workbook(excel_path, sheet_name)
            wb = load_workbook(excel_path)
            ws = wb[sheet_name]
            ws.append(row)
            wb.save(excel_path)
            return
        except (FileNotFoundError, PermissionError, OSError) as exc:
            last_error = exc
            time.sleep(0.4 * (attempt + 1))
        except BadZipFile as exc:
            last_error = exc
            broken_copy = excel_path.with_name(
                f"{excel_path.stem}.broken_{datetime.now().strftime('%Y%m%d_%H%M%S')}{excel_path.suffix}"
            )
            try:
                excel_path.rename(broken_copy)
                print(f"Workbook was corrupted. Moved to: {broken_copy}")
            except OSError:
                pass
            ensure_workbook(excel_path, sheet_name)
            time.sleep(0.4 * (attempt + 1))
        finally:
            if wb is not None:
                wb.close()

    raise RuntimeError(f"Failed to write Excel file: {excel_path}") from last_error


def format_value(value: Optional[float]) -> str:
    if value is None:
        return "N/A"
    return f"{value:.1f}"


def capture_values(config: Dict) -> Tuple[Dict[str, Optional[float]], Dict[str, str]]:
    monitor_index = int(config["monitor_index"])
    rois = config["rois"]
    values: Dict[str, Optional[float]] = {}
    raws: Dict[str, str] = {}

    with mss.mss() as sct:
        frame, monitor = capture_monitor_bgr(sct, monitor_index)

    for name in ROI_NAMES:
        roi = rois.get(name)
        if not roi:
            values[name] = None
            raws[name] = ""
            continue

        crop = crop_absolute_roi(frame, monitor, roi)
        if crop is None or crop.size == 0:
            values[name] = None
            raws[name] = "ROI out of monitor bounds"
            continue

        value, raw = ocr_temperature(crop)
        values[name] = value
        raws[name] = raw

    return values, raws


def ensure_tesseract_available() -> bool:
    try:
        pytesseract.get_tesseract_version()
        return True
    except Exception:
        print("Tesseract OCR engine was not found.")
        print("Install it and retry:")
        print("  macOS: brew install tesseract")
        print("  Ubuntu/Debian: sudo apt-get install -y tesseract-ocr")
        print("If installed in a non-default path, set config.tesseract_cmd.")
        return False


def run_logger(
    config: Dict,
    run_once: bool,
    start_delay: float,
    duration_seconds: float,
    show_raw: bool,
) -> int:
    if not config["rois"]:
        print("No ROI found in config. Run setup first:")
        print("  python3 screen_ocr_logger.py --setup")
        return 1

    base_excel_path = Path(str(config["excel_path"])).expanduser().resolve()
    excel_path = build_run_excel_path(base_excel_path)
    sheet_name = str(config["sheet_name"])
    interval = float(config["interval_seconds"])
    ensure_workbook(excel_path, sheet_name)

    print(f"Writing data to: {excel_path}")
    print(f"Capture interval: {interval} seconds")
    if duration_seconds > 0:
        print(f"Auto-stop after: {duration_seconds:.1f} seconds")
    print("Press Ctrl+C to stop.")

    if start_delay > 0:
        print(f"First capture starts in {start_delay:.1f} seconds...")
        time.sleep(start_delay)

    warned_all_na = False
    started_at = time.monotonic()
    capture_count = 0
    previous_values: Dict[str, Optional[float]] = {name: None for name in ROI_NAMES}
    try:
        while True:
            if duration_seconds > 0 and capture_count > 0:
                elapsed = time.monotonic() - started_at
                if elapsed >= duration_seconds:
                    print("Reached duration limit. Stopping.")
                    break

            now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            values, raws = capture_values(config)
            for name in ROI_NAMES:
                values[name] = sanitize_temperature_value(
                    values.get(name),
                    raws.get(name, ""),
                    previous_values.get(name),
                )
                if values[name] is not None:
                    previous_values[name] = values[name]

            row = [
                now,
                values.get("temp_1"),
                values.get("temp_2"),
                raws.get("temp_1", ""),
                raws.get("temp_2", ""),
            ]
            append_row(excel_path, sheet_name, row)
            print(
                f"[{now}] temp_1={format_value(values.get('temp_1'))} C, "
                f"temp_2={format_value(values.get('temp_2'))} C"
            )
            if show_raw:
                print(
                    "  raw:"
                    f" temp_1='{raws.get('temp_1', '')}',"
                    f" temp_2='{raws.get('temp_2', '')}'"
                )

            if values.get("temp_1") is None and values.get("temp_2") is None and not warned_all_na:
                print("  Warning: both values are N/A. Keep target app visible and verify ROI boxes.")
                warned_all_na = True

            capture_count += 1
            if run_once:
                break

            if duration_seconds > 0:
                elapsed = time.monotonic() - started_at
                remaining = duration_seconds - elapsed
                if remaining <= 0:
                    print("Reached duration limit. Stopping.")
                    break
                time.sleep(min(interval, remaining))
                continue

            time.sleep(interval)
    except KeyboardInterrupt:
        print("\nStopped by user.")
    return 0


def main() -> int:
    args = parse_args()
    config_path = Path(args.config).expanduser().resolve()
    config = load_config(config_path)

    if args.monitor is not None:
        config["monitor_index"] = args.monitor
    if args.interval is not None:
        if args.interval <= 0:
            print("Interval must be greater than 0.")
            return 1
        config["interval_seconds"] = float(args.interval)
    if args.excel:
        config["excel_path"] = args.excel

    tesseract_cmd = str(config.get("tesseract_cmd", "")).strip()
    if tesseract_cmd:
        pytesseract.pytesseract.tesseract_cmd = tesseract_cmd

    if args.setup:
        if args.setup_delay < 0:
            print("setup-delay must be >= 0.")
            return 1
        return setup_rois(config, config_path, args.setup_delay)

    if not config_path.exists():
        save_config(config_path, config)
        print(f"Created default config at: {config_path}")
        print("Run setup first:")
        print("  python3 screen_ocr_logger.py --setup")
        return 1

    if not ensure_tesseract_available():
        return 1

    if args.start_delay < 0:
        print("start-delay must be >= 0.")
        return 1

    if args.duration_seconds < 0:
        print("duration-seconds must be >= 0.")
        return 1

    return run_logger(
        config,
        args.run_once,
        args.start_delay,
        args.duration_seconds,
        args.show_raw,
    )


if __name__ == "__main__":
    sys.exit(main())
