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
OCR_CONFIG = r"--psm 7 -c tessedit_char_whitelist=0123456789.,-"
NUMBER_PATTERN = re.compile(r"-?\d+(?:[.,]\d)?")
NUMBER_TOKEN_PATTERN = re.compile(r"-?\d+(?:[.,]\d+)?")
TEMP_MIN_C = 0.0
TEMP_MAX_C = 80.0
SEVEN_SEGMENT_PATTERNS: Dict[str, Tuple[int, int, int, int, int, int, int]] = {
    "0": (1, 1, 1, 1, 1, 1, 0),
    "1": (0, 1, 1, 0, 0, 0, 0),
    "2": (1, 1, 0, 1, 1, 0, 1),
    "3": (1, 1, 1, 1, 0, 0, 1),
    "4": (0, 1, 1, 0, 0, 1, 1),
    "5": (1, 0, 1, 1, 0, 1, 1),
    "6": (1, 0, 1, 1, 1, 1, 1),
    "7": (1, 1, 1, 0, 0, 0, 0),
    "8": (1, 1, 1, 1, 1, 1, 1),
    "9": (1, 1, 1, 1, 0, 1, 1),
}
SEVEN_SEGMENT_PATTERN_TO_DIGIT: Dict[Tuple[int, int, int, int, int, int, int], str] = {
    pattern: digit for digit, pattern in SEVEN_SEGMENT_PATTERNS.items()
}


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
    parser.add_argument(
        "--decoder",
        choices=("hybrid", "tesseract", "sevenseg_cv"),
        default="hybrid",
        help="Decode mode: hybrid (default), tesseract only, or sevenseg_cv only.",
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


def crop_absolute_roi_with_padding(
    frame: "numpy.ndarray",
    monitor: Dict,
    roi: List[int],
    pad: int,
) -> Optional["numpy.ndarray"]:
    x, y, w, h = roi
    expanded_roi = [x - pad, y - pad, w + (2 * pad), h + (2 * pad)]
    return crop_absolute_roi(frame, monitor, expanded_roi)


def parse_number(text: str) -> Optional[float]:
    cleaned = text.replace("O", "0").replace("o", "0")
    match = NUMBER_PATTERN.search(cleaned)
    if not match:
        return None
    try:
        return float(match.group(0).replace(",", "."))
    except ValueError:
        return None


def digit_count(text: str) -> int:
    return sum(1 for ch in text if ch.isdigit())


def only_digits(text: str) -> str:
    return "".join(ch for ch in text if ch.isdigit())


def segment_pattern_score(
    ratios: List[float],
    pattern: Tuple[int, int, int, int, int, int, int],
) -> float:
    return sum((ratio if bit else (1.0 - ratio)) for ratio, bit in zip(ratios, pattern))


def remove_small_digit_artifacts(binary: "numpy.ndarray") -> "numpy.ndarray":
    component_count, labels, stats, _ = cv2.connectedComponentsWithStats(binary, 8)
    if component_count <= 2:
        return binary

    max_area = max(int(stats[index, cv2.CC_STAT_AREA]) for index in range(1, component_count))
    if max_area <= 0:
        return binary

    min_keep_area = max(10, int(max_area * 0.12))
    min_keep_height = max(4, int(binary.shape[0] * 0.34))

    cleaned = numpy.zeros_like(binary)
    for index in range(1, component_count):
        area = int(stats[index, cv2.CC_STAT_AREA])
        height = int(stats[index, cv2.CC_STAT_HEIGHT])
        if area >= min_keep_area or height >= min_keep_height:
            cleaned[labels == index] = 255
    return cleaned


def decode_seven_segment_digit(roi: "numpy.ndarray") -> Tuple[Optional[str], float]:
    ys, xs = numpy.where(roi > 0)
    if len(xs) == 0:
        return None, 0.0

    trimmed = roi[ys.min() : ys.max() + 1, xs.min() : xs.max() + 1]
    trimmed = remove_small_digit_artifacts(trimmed)
    ys2, xs2 = numpy.where(trimmed > 0)
    if len(xs2) == 0:
        return None, 0.0
    trimmed = trimmed[ys2.min() : ys2.max() + 1, xs2.min() : xs2.max() + 1]

    height, width = trimmed.shape
    if height < 12 or width < 8:
        return None, 0.0
    aspect_ratio = width / float(height)

    segments = [
        trimmed[int(0.03 * height) : int(0.16 * height), int(0.18 * width) : int(0.82 * width)],
        trimmed[int(0.14 * height) : int(0.47 * height), int(0.62 * width) : int(0.88 * width)],
        trimmed[int(0.53 * height) : int(0.88 * height), int(0.62 * width) : int(0.88 * width)],
        trimmed[int(0.84 * height) : int(0.97 * height), int(0.18 * width) : int(0.82 * width)],
        trimmed[int(0.53 * height) : int(0.88 * height), int(0.12 * width) : int(0.38 * width)],
        trimmed[int(0.14 * height) : int(0.47 * height), int(0.12 * width) : int(0.38 * width)],
        trimmed[int(0.44 * height) : int(0.58 * height), int(0.18 * width) : int(0.82 * width)],
    ]
    ratios = [float((segment > 0).mean()) if segment.size else 0.0 for segment in segments]
    left_density = float((trimmed[:, : max(1, int(0.45 * width))] > 0).mean())
    right_density = float((trimmed[:, int(0.55 * width) :] > 0).mean())
    column_density = float((trimmed > 0).sum(axis=0).max()) / float(max(1, height))
    right_balance = abs(ratios[1] - ratios[2])
    left_vertical_max = max(ratios[4], ratios[5])
    right_vertical_min = min(ratios[1], ratios[2])

    # Omron-specific hard rule for digit "1":
    # narrow glyph + left side mostly empty + right side verticals on.
    if (
        aspect_ratio <= 0.40
        and column_density >= 0.68
        and ratios[4] <= 0.14
        and ratios[5] <= 0.14
        and ratios[1] >= 0.34
        and ratios[2] >= 0.34
    ):
        return "1", 2.0
    one_like_vs_two = (
        aspect_ratio <= 0.74
        and ratios[1] >= 0.16
        and ratios[2] >= 0.16
        and (ratios[2] - ratios[4]) >= 0.07
        and right_density >= (left_density * 1.08)
        and ratios[5] <= 0.42
    )

    # Strong "1" signature: both right vertical segments are bright while
    # left/middle/top/bottom are relatively dark (helps avoid 1->2 flips on glare).
    if (
        aspect_ratio <= 0.58
        and ratios[1] >= 0.30
        and ratios[2] >= 0.30
        and right_balance <= 0.20
        and ratios[5] <= 0.23
        and ratios[4] <= 0.23
        and ratios[6] <= 0.34
        and ratios[0] <= 0.30
        and ratios[3] <= 0.30
    ):
        return "1", 1.35

    # Relaxed "1" signature for cases where center bar is noisy but left bars stay weak.
    # This is specifically to avoid 318->328 / 481->482 style errors.
    if (
        aspect_ratio <= 0.66
        and right_vertical_min >= 0.20
        and left_vertical_max <= 0.24
        and right_density >= (left_density * 1.22)
        and ratios[0] <= 0.45
        and ratios[3] <= 0.45
    ):
        return "1", 1.20

    # Narrow and right-heavy blobs are usually digit "1" on this Omron display.
    if aspect_ratio <= 0.42 and right_density >= (left_density * 1.35):
        if ratios[1] >= 0.28 and ratios[2] >= 0.28 and ratios[6] < 0.45:
            return "1", 1.25

    # Prefer direct 7-segment on/off mapping when possible.
    state = tuple(1 if ratio >= 0.35 else 0 for ratio in ratios)
    direct_digit = SEVEN_SEGMENT_PATTERN_TO_DIGIT.get(state)
    if direct_digit is not None:
        # Guard against 1->2 / 1->8 when a narrow "1" is contaminated by glare/dot noise.
        if direct_digit in {"2", "8"} and (
            aspect_ratio <= 0.64
            and ratios[4] <= 0.16
            and ratios[5] <= 0.16
            and ratios[1] >= 0.22
            and ratios[2] >= 0.22
            and right_density >= (left_density * 1.15)
        ):
            return "1", 1.55
        if direct_digit == "2" and one_like_vs_two:
            return "1", 1.28
        if not (aspect_ratio <= 0.42 and direct_digit in {"8", "0", "6", "9"}):
            return direct_digit, 1.5

    ranked_scores: List[Tuple[str, float]] = []
    for digit, pattern in SEVEN_SEGMENT_PATTERNS.items():
        score = segment_pattern_score(ratios, pattern)

        # If both right bars are clearly on and left bars are weak, prefer "1" over "2".
        if right_vertical_min >= 0.20 and left_vertical_max <= 0.24:
            if digit == "1":
                score += 0.36
            elif digit == "2":
                score -= 0.50
        if one_like_vs_two:
            if digit == "1":
                score += 0.28
            elif digit == "2":
                score -= 0.45

        if aspect_ratio <= 0.42:
            if digit == "1":
                score += 0.35
            elif digit in {"0", "6", "9"}:
                score -= 0.25
            elif digit == "8":
                score -= 0.45
            elif digit in {"2", "3", "5"}:
                score -= 0.10
        elif aspect_ratio >= 0.62 and digit == "1":
            score -= 0.15
        ranked_scores.append((digit, score))

    ranked = sorted(
        ranked_scores,
        key=lambda item: item[1],
        reverse=True,
    )
    if len(ranked) < 2:
        return None, 0.0

    best_digit, best_score = ranked[0]
    second_score = ranked[1][1]

    # Final disambiguation for Omron-style "1 vs 2".
    # If model chose "2" but geometry/segments are strongly right-heavy, treat as "1".
    if (
        best_digit == "2"
        and aspect_ratio <= 0.62
        and min(ratios[1], ratios[2]) >= 0.20
        and max(ratios[4], ratios[5]) <= 0.22
        and right_density >= (left_density * 1.28)
    ):
        return "1", max(1.05, best_score - second_score)
    if best_digit == "2" and one_like_vs_two:
        return "1", max(1.00, best_score - second_score)

    return best_digit, best_score - second_score


def normalize_binary_foreground(binary: "numpy.ndarray") -> "numpy.ndarray":
    normalized = binary.copy()
    white_ratio = float((normalized > 0).mean())
    if white_ratio > 0.60:
        normalized = cv2.bitwise_not(normalized)
    return normalized


def projection_digit_boxes(binary: "numpy.ndarray") -> List[Tuple[int, int, int, int]]:
    height, width = binary.shape
    column_nonzero = (binary > 0).sum(axis=0)
    threshold = max(2, int(0.06 * height))
    min_width = max(4, int(0.03 * width))

    runs: List[Tuple[int, int]] = []
    run_start: Optional[int] = None
    for x, count in enumerate(column_nonzero):
        if count >= threshold:
            if run_start is None:
                run_start = x
        elif run_start is not None:
            if x - run_start >= min_width:
                runs.append((run_start, x))
            run_start = None
    if run_start is not None and width - run_start >= min_width:
        runs.append((run_start, width))

    boxes: List[Tuple[int, int, int, int]] = []
    for start_x, end_x in runs:
        region = binary[:, start_x:end_x]
        row_nonzero = (region > 0).sum(axis=1)
        rows = numpy.where(row_nonzero > 0)[0]
        if len(rows) == 0:
            continue
        y1, y2 = int(rows.min()), int(rows.max()) + 1
        boxes.append((start_x, y1, end_x - start_x, y2 - y1))
    return boxes


def split_wide_box(
    binary: "numpy.ndarray",
    box: Tuple[int, int, int, int],
) -> List[Tuple[int, int, int, int]]:
    x, y, width, height = box
    region = binary[y : y + height, x : x + width]
    if region.size == 0 or width < 20:
        return [box]

    column_nonzero = (region > 0).sum(axis=0).astype("float32")
    kernel = numpy.array([1.0, 2.0, 3.0, 2.0, 1.0], dtype="float32")
    kernel = kernel / kernel.sum()
    smooth = numpy.convolve(column_nonzero, kernel, mode="same")

    left = int(0.35 * width)
    right = int(0.65 * width)
    if right <= left + 2:
        return [box]

    split_at_local = int(numpy.argmin(smooth[left:right])) + left
    if split_at_local <= 4 or split_at_local >= width - 4:
        return [box]

    left_region = region[:, :split_at_local]
    right_region = region[:, split_at_local:]
    if left_region.shape[1] < 6 or right_region.shape[1] < 6:
        return [box]

    def box_from_region(sub: "numpy.ndarray", offset_x: int) -> Optional[Tuple[int, int, int, int]]:
        rows = numpy.where((sub > 0).sum(axis=1) > 0)[0]
        cols = numpy.where((sub > 0).sum(axis=0) > 0)[0]
        if len(rows) == 0 or len(cols) == 0:
            return None
        y1, y2 = int(rows.min()), int(rows.max()) + 1
        x1, x2 = int(cols.min()), int(cols.max()) + 1
        return (x + offset_x + x1, y + y1, x2 - x1, y2 - y1)

    left_box = box_from_region(left_region, 0)
    right_box = box_from_region(right_region, split_at_local)
    if left_box is None or right_box is None:
        return [box]
    return [left_box, right_box]


def find_digit_boxes(binary: "numpy.ndarray") -> List[Tuple[int, int, int, int]]:
    height, width = binary.shape
    min_height = max(10, int(0.22 * height))
    min_width = max(6, int(0.05 * width))
    min_area = max(80, int(0.0008 * height * width))

    component_count, _, stats, _ = cv2.connectedComponentsWithStats(binary, 8)
    boxes: List[Tuple[int, int, int, int]] = []
    for index in range(1, component_count):
        x, y, box_width, box_height, area = [int(v) for v in stats[index]]
        if area < min_area or box_height < min_height or box_width < min_width:
            continue
        boxes.append((x, y, box_width, box_height))

    if boxes:
        max_box_height = max(box[3] for box in boxes)
        boxes = [box for box in boxes if box[3] >= int(0.55 * max_box_height)]
        boxes.sort(key=lambda item: item[0])
        if len(boxes) == 2:
            widest_index = 0 if boxes[0][2] >= boxes[1][2] else 1
            widest_box = boxes[widest_index]
            if widest_box[2] >= int(0.38 * width):
                split_boxes = split_wide_box(binary, widest_box)
                if len(split_boxes) == 2:
                    boxes = [boxes[1 - widest_index], split_boxes[0], split_boxes[1]]
                    boxes.sort(key=lambda item: item[0])

    if len(boxes) < 2:
        boxes = projection_digit_boxes(binary)
        boxes.sort(key=lambda item: item[0])

    if len(boxes) < 2 or len(boxes) > 5:
        return []
    return boxes


def decode_seven_segment_binary(binary: "numpy.ndarray") -> Tuple[str, float]:
    boxes = find_digit_boxes(binary)
    if not boxes:
        return "", -1.0

    decoded_digits: List[str] = []
    margins: List[float] = []
    for x, y, width, height in boxes:
        digit, margin = decode_seven_segment_digit(binary[y : y + height, x : x + width])
        if digit is None:
            return "", -1.0
        box_aspect = width / float(max(1, height))
        if digit == "2" and box_aspect <= 0.50:
            digit = "1"
            margin = max(margin, 1.00)
        decoded_digits.append(digit)
        margins.append(margin)

    raw = "".join(decoded_digits)
    if digit_count(raw) < 2:
        return "", -1.0

    confidence = float(sum(margins) / len(margins)) if margins else 0.0
    if digit_count(raw) >= 3:
        confidence += 0.45
    confidence += 0.05 * len(raw)
    return raw, confidence


def build_seven_segment_candidates(crop: "numpy.ndarray", roi_name: Optional[str]) -> List["numpy.ndarray"]:
    candidates: List["numpy.ndarray"] = []

    gray = cv2.cvtColor(crop, cv2.COLOR_BGR2GRAY)
    for scale in (6.0, 8.0):
        enlarged = cv2.resize(gray, None, fx=scale, fy=scale, interpolation=cv2.INTER_CUBIC)
        blurred = cv2.GaussianBlur(enlarged, (3, 3), 0)

        _, otsu = cv2.threshold(blurred, 0, 255, cv2.THRESH_BINARY + cv2.THRESH_OTSU)
        for binary in (
            otsu,
            cv2.bitwise_not(otsu),
            cv2.threshold(blurred, 185, 255, cv2.THRESH_BINARY)[1],
            cv2.threshold(blurred, 205, 255, cv2.THRESH_BINARY)[1],
            cv2.threshold(blurred, 215, 255, cv2.THRESH_BINARY)[1],
        ):
            processed = cv2.morphologyEx(
                binary,
                cv2.MORPH_OPEN,
                cv2.getStructuringElement(cv2.MORPH_RECT, (3, 3)),
            )
            processed = cv2.morphologyEx(
                processed,
                cv2.MORPH_CLOSE,
                cv2.getStructuringElement(cv2.MORPH_RECT, (3, 3)),
            )
            candidates.append(normalize_binary_foreground(processed))

    hsv = cv2.cvtColor(crop, cv2.COLOR_BGR2HSV)
    white_mask = cv2.inRange(hsv, (0, 0, 120), (180, 100, 255))
    green_mask = cv2.inRange(hsv, (35, 45, 40), (95, 255, 255))
    if roi_name == "temp_1":
        color_masks = [white_mask]
    elif roi_name == "temp_2":
        color_masks = [green_mask]
    else:
        color_masks = [white_mask, green_mask, cv2.bitwise_or(white_mask, green_mask)]

    for mask in color_masks:
        for scale in (6.0, 8.0):
            enlarged = cv2.resize(mask, None, fx=scale, fy=scale, interpolation=cv2.INTER_NEAREST)
            processed = cv2.morphologyEx(
                enlarged,
                cv2.MORPH_OPEN,
                cv2.getStructuringElement(cv2.MORPH_RECT, (3, 3)),
            )
            processed = cv2.morphologyEx(
                processed,
                cv2.MORPH_CLOSE,
                cv2.getStructuringElement(cv2.MORPH_RECT, (2, 2)),
            )
            candidates.append(normalize_binary_foreground(processed))

            # Extra candidate that emphasizes vertical strokes (useful for "1" vs "2").
            vertical = cv2.morphologyEx(
                enlarged,
                cv2.MORPH_OPEN,
                cv2.getStructuringElement(cv2.MORPH_RECT, (2, 5)),
            )
            vertical = cv2.morphologyEx(
                vertical,
                cv2.MORPH_CLOSE,
                cv2.getStructuringElement(cv2.MORPH_RECT, (2, 3)),
            )
            candidates.append(normalize_binary_foreground(vertical))

    return candidates


def ocr_temperature_seven_segment(
    crop: "numpy.ndarray",
    roi_name: Optional[str] = None,
) -> Tuple[Optional[float], str, float]:
    best_confidence = -1.0
    score_by_raw: Dict[str, float] = {}
    count_by_raw: Dict[str, int] = {}
    max_confidence_by_raw: Dict[str, float] = {}

    for binary in build_seven_segment_candidates(crop, roi_name):
        raw, confidence = decode_seven_segment_binary(binary)
        if not raw:
            continue
        score_by_raw[raw] = score_by_raw.get(raw, 0.0) + max(0.0, confidence)
        count_by_raw[raw] = count_by_raw.get(raw, 0) + 1
        previous = max_confidence_by_raw.get(raw, -1.0)
        if confidence > previous:
            max_confidence_by_raw[raw] = confidence
        if confidence > best_confidence:
            best_confidence = confidence

    if not score_by_raw:
        return None, "", best_confidence

    best_raw = max(
        score_by_raw,
        key=lambda raw: (
            score_by_raw.get(raw, 0.0),
            count_by_raw.get(raw, 0),
            max_confidence_by_raw.get(raw, -1.0),
            digit_count(raw),
        ),
    )
    best_confidence = max_confidence_by_raw.get(best_raw, best_confidence)
    consensus_score = score_by_raw.get(best_raw, 0.0)

    if (best_confidence < 0.80 and consensus_score < 1.60) or digit_count(best_raw) < 3:
        return None, "", best_confidence

    return parse_number(best_raw), best_raw, best_confidence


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
            scaled_tenth = parsed_value / 10.0
            candidates.add(scaled_tenth)

            # Only consider /100 when /10 is still implausible or the raw value is very large.
            # This avoids low-biased picks like 233 -> 2.33 when 23.3 is the likely intent.
            if abs(parsed_value) >= 1000 or abs(scaled_tenth) > TEMP_MAX_C:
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
    return candidates[-1]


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


def capture_values(
    config: Dict,
    decoder: str = "hybrid",
) -> Tuple[Dict[str, Optional[float]], Dict[str, str]]:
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

        sevenseg_crop = crop_absolute_roi_with_padding(frame, monitor, roi, pad=6)
        if sevenseg_crop is None or sevenseg_crop.size == 0:
            sevenseg_crop = crop

        if decoder == "tesseract":
            value, raw = ocr_temperature(crop)
        elif decoder == "sevenseg_cv":
            value, raw, _ = ocr_temperature_seven_segment(sevenseg_crop, name)
            if value is None:
                raw = ""
        else:
            value, raw = ocr_temperature(crop)
            fallback_value, fallback_raw, fallback_confidence = ocr_temperature_seven_segment(sevenseg_crop, name)
            if fallback_value is not None and digit_count(fallback_raw) >= 3:
                raw_digits = only_digits(raw)
                fallback_digits = only_digits(fallback_raw)
                tesseract_sanitized = sanitize_temperature_value(value, raw, None)
                fallback_sanitized = sanitize_temperature_value(fallback_value, fallback_raw, None)

                should_use_fallback = False

                if tesseract_sanitized is None and fallback_sanitized is not None:
                    should_use_fallback = True
                elif digit_count(raw) <= 2:
                    should_use_fallback = True
                elif (
                    value is not None
                    and abs(value) >= 100
                    and "." not in raw
                    and "," not in raw
                    and fallback_confidence >= 0.85
                ):
                    # Tesseract often drops the decimal point on 7-seg displays (e.g. "111" for 11.1).
                    should_use_fallback = True
                elif (
                    len(raw_digits) == 3
                    and len(fallback_digits) == 3
                    and raw_digits[0] == fallback_digits[0]
                    and raw_digits[2] == fallback_digits[2]
                    and raw_digits[1] != fallback_digits[1]
                    and fallback_confidence >= 0.90
                ):
                    # Common 7-segment error: middle digit misread (e.g. 315 vs 375).
                    should_use_fallback = True

                if should_use_fallback:
                    value, raw = fallback_value, fallback_raw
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
    decoder: str,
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
            values, raws = capture_values(config, decoder)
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

    if args.decoder in ("hybrid", "tesseract"):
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
        args.decoder,
    )


if __name__ == "__main__":
    sys.exit(main())
