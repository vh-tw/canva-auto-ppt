"""
Canva / PPT automation for one food at a time.

Version: 1.2 WEBP conversion update.

Input:
  - Sheet1: image file names
  - Sheet2: text to place above images
  - input/images/: image files

Output:
  - output/generated.pptx
  - output/report.txt

Main rules implemented:
  - One type = one layout item.
  - Sheet1 controls images; Sheet2 controls text.
  - Blank Sheet2 text is not skipped; it becomes "type n".
  - "Country 6+" means continuation of the same country, becoming type 7, 8, 9...
  - If Sheet1 says base file name, and images folder contains base-1 + base-2,
    the two images are placed side-by-side under the same type.
  - Page layout is 2 columns x 3 rows, max 6 type items per page.
  - Images on the same page use one fixed target height. Width is calculated
    from original aspect ratio. Very wide images are scaled down to fit.

This script intentionally does not create fixed page header/footer/page-number elements.
Those can be handled manually in Canva/PPT, as requested.
"""

from __future__ import annotations

import argparse
import math
import os
import re
import subprocess
import sys
import unicodedata
import urllib.parse
import urllib.request
from difflib import get_close_matches
from functools import lru_cache
from dataclasses import dataclass, field
from pathlib import Path
from typing import Dict, Iterable, List, Optional, Sequence, Tuple

from openpyxl import load_workbook
from PIL import Image, ImageFont
try:
    from PIL import UnidentifiedImageError
except ImportError:  # pragma: no cover - compatibility with older Pillow.
    UnidentifiedImageError = OSError
from pptx import Presentation
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches, Pt

# =========================
# Layout settings
# =========================
# A4 portrait. Use exact centimeter-derived dimensions for Canva import.
PAGE_WIDTH_IN = 21.0 / 2.54
PAGE_HEIGHT_IN = 29.7 / 2.54

# Content-only area. Fixed title/header/footer can be added separately.
CONTENT_TOP_IN = 0.80
CONTENT_BOTTOM_IN = 10.85
CONTENT_LEFT_IN = 0.48
CONTENT_RIGHT_IN = 0.48

COLUMN_GAP_IN = (20.0 - (21.0 - (CONTENT_LEFT_IN + CONTENT_RIGHT_IN) * 2.54)) / 2.54
COLUMN_CONTENT_SHIFT_IN = 0.1 / 2.54
FIRST_ROW_TEXT_TOP_CM = 3.85
FIRST_PAGE_TEXT_TOP_CM = 4.33
TITLE_TEXT_TOP_CM = 3.5
LAST_ROW_IMAGE_BOTTOM_CM = 29.2
SEPARATOR_SIDE_GAP_CM = 0.15
ROW_GAP_IN = 0.1181  # 0.3 cm total between upper image bottom and next row text

# Image rules.
MIN_IMAGE_HEIGHT_CM = 0.0
PAIR_IMAGE_GAP_IN = -0.01 / 2.54
TEXT_IMAGE_GAP_IN = 0.5118  # 1.3 cm between type/grown-in text and image

# Text rules.
FONT_NAME = "Times New Roman"
GROUP_FONT_SIZE_PT = 20
TYPE_FONT_SIZE_PT = 20
MISSING_FONT_SIZE_PT = 20
CC_FONT_SIZE_PT = 2
TITLE_FONT_SIZE_PT = 24
TITLE_BOX_HEIGHT_IN = 0.50 / 2.54  # 0.5 cm from title text Y to country text Y
GROUP_BOX_HEIGHT_IN = 0.15  # 0.38 cm from country text Y to type/grown-in text Y
LINE_HEIGHT_IN = 22 / 72  # 20 pt text + 2 pt leading.
MIN_TYPE_BOX_HEIGHT_IN = 0.34
TEXT_BOX_EXTRA_HEIGHT_IN = 0.08
CC_BOX_HEIGHT_IN = 0.05
SHORT_TEXT_VERTICAL_OFFSET_RATIO = 0.2

# Visual helpers.
DRAW_ROW_SEPARATORS = False
DRAW_MISSING_PLACEHOLDER = True
SEPARATOR_COLOR = "000000"
SEPARATOR_WIDTH_PT = 3
SEPARATOR_DASH_CM = 0.60
SEPARATOR_DASH_GAP_CM = 0.14
SEPARATOR_IMAGE_GAP_CM = 0.12
FIRST_DASH_Y_CM = 3.76
SOLID_EDGE_MARGIN_CM = 0.45
SOLID_TITLE_PADDING_CM = 0.60
TEXT_COLOR = "000000"
MISSING_COLOR = "999999"

VALID_IMAGE_EXTENSIONS = [".jpg", ".jpeg", ".png", ".webp", ".jfif", ".bmp", ".tif", ".tiff"]
# python-pptx can read common Office-native formats, but not WEBP.
# Unsupported but Pillow-readable formats are converted to PNG before insertion.
PPTX_NATIVE_EXTENSIONS = {".jpg", ".jpeg", ".png", ".bmp", ".gif", ".tif", ".tiff", ".wmf"}


# =========================
# Data structures
# =========================
@dataclass
class Sheet2Group:
    group_title: str
    cnt: Optional[int] = None
    type_texts: Dict[int, str] = field(default_factory=dict)
    cc_texts: Dict[int, str] = field(default_factory=dict)
    source_row: int = 0


@dataclass
class TypeBlock:
    local_type_number: int
    start_col: int
    end_col: int
    flag_col: int
    image_col: Optional[int]
    grown_in_col: Optional[int] = None


@dataclass
class Item:
    item_title: str
    group_title: str
    group_key: str
    actual_type_number: int
    text: str
    cc_text: str
    base_image_name: Optional[str]
    image_paths: List[Path] = field(default_factory=list)
    image_mode: str = "missing"  # single | pair | missing
    source_country: str = ""
    sheet1_row: int = 0
    notes: List[str] = field(default_factory=list)


@dataclass
class Report:
    created_items: int = 0
    slides: int = 0
    auto_text_items: List[str] = field(default_factory=list)
    paired_images: List[str] = field(default_factory=list)
    missing_images: List[str] = field(default_factory=list)
    too_wide_scaled: List[str] = field(default_factory=list)
    fuzzy_matches: List[str] = field(default_factory=list)
    image_folder_summary: List[str] = field(default_factory=list)
    warnings: List[str] = field(default_factory=list)
    converted_images: List[str] = field(default_factory=list)

    def write(self, path: Path) -> None:
        path.parent.mkdir(parents=True, exist_ok=True)
        lines: List[str] = []
        lines.append("Canva/PPT automation report")
        lines.append("=" * 32)
        lines.append(f"Slides created: {self.slides}")
        lines.append(f"Type items created: {self.created_items}")
        lines.append("")

        def section(title: str, values: Sequence[str]) -> None:
            lines.append(title)
            lines.append("-" * len(title))
            if values:
                lines.extend(f"- {v}" for v in values)
            else:
                lines.append("None")
            lines.append("")

        section("Auto-filled type text", self.auto_text_items)
        section("Image folder summary", self.image_folder_summary)
        section("Paired images detected", self.paired_images)
        section("Fuzzy filename matches", self.fuzzy_matches)
        section("Missing images", self.missing_images)
        section("Images scaled down because they were too wide", self.too_wide_scaled)
        section("Images converted for PowerPoint compatibility", self.converted_images)
        section("Warnings", self.warnings)
        path.write_text("\n".join(lines), encoding="utf-8")


# =========================
# Utility functions
# =========================
def clean_text(value) -> str:
    if value is None:
        return ""
    text = str(value).strip()
    # Normalize line endings and remove accidental repeated spaces around line breaks.
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    return "\n".join(line.strip() for line in text.split("\n"))


def parse_int(value) -> Optional[int]:
    if value is None:
        return None
    if isinstance(value, int):
        return value
    if isinstance(value, float):
        if math.isnan(value):
            return None
        return int(value)
    text = str(value).strip()
    if not text:
        return None
    try:
        return int(float(text))
    except ValueError:
        m = re.search(r"\d+", text)
        return int(m.group(0)) if m else None


def is_truthy_flag(value) -> bool:
    if value is None:
        return False
    if isinstance(value, bool):
        return value
    if isinstance(value, (int, float)):
        return value != 0
    text = str(value).strip().lower()
    if text in {"", "0", "false", "no", "n", "none"}:
        return False
    return True


def split_continuation_country(country: str) -> Tuple[str, int]:
    """
    Return (base_country, offset).

    "Peru"      -> ("Peru", 0)
    "Peru 6+"   -> ("Peru", 6)
    "Peru 12+"  -> ("Peru", 12)
    """
    text = clean_text(country)
    m = re.match(r"^(.*?)\s+(\d+)\+\s*$", text)
    if not m:
        return text, 0
    return m.group(1).strip(), int(m.group(2))


def extract_google_sheet_id(value: str) -> Optional[str]:
    text = value.strip()
    if not text:
        return None

    m = re.search(r"/spreadsheets/d/([a-zA-Z0-9_-]+)", text)
    if m:
        return m.group(1)

    parsed = urllib.parse.urlparse(text)
    if "docs.google.com" not in parsed.netloc:
        return None

    query = urllib.parse.parse_qs(parsed.query)
    for key in ("id", "spreadsheetId"):
        if query.get(key):
            return query[key][0]

    return None


def download_google_sheet_as_xlsx(sheet_url: str, cache_path: Path) -> Path:
    spreadsheet_id = extract_google_sheet_id(sheet_url)
    if not spreadsheet_id:
        raise ValueError("Could not read a Google spreadsheet ID from the provided URL.")

    cache_path.parent.mkdir(parents=True, exist_ok=True)
    export_url = f"https://docs.google.com/spreadsheets/d/{spreadsheet_id}/export?format=xlsx"
    request = urllib.request.Request(export_url, headers={"User-Agent": "Mozilla/5.0"})

    with urllib.request.urlopen(request, timeout=60) as response:
        content_type = response.headers.get("Content-Type", "")
        data = response.read()

    if b"<!DOCTYPE html" in data[:500] or "text/html" in content_type.lower():
        raise RuntimeError(
            "Google Sheet export returned an HTML page instead of an Excel file. "
            "Please make sure the spreadsheet is shared with anyone who has the link."
        )

    cache_path.write_bytes(data)
    return cache_path


def strip_known_extension(name: str) -> Tuple[str, Optional[str]]:
    """Return (stem, extension). Extension includes the dot and is lowercase."""
    text = clean_text(name)
    suffix = Path(text).suffix.lower()
    if suffix in VALID_IMAGE_EXTENSIONS:
        return text[: -len(suffix)], suffix
    return text, None


def normalize_filename_key(text: str) -> str:
    """Loose key for filename matching.

    This intentionally ignores spaces, punctuation differences, Unicode width,
    and case. It is used only after exact matching fails.
    """
    text = unicodedata.normalize("NFKC", clean_text(text)).casefold()
    return re.sub(r"[^0-9a-zA-Z\u4e00-\u9fff\u3040-\u30ff\uac00-\ud7af]+", "", text)


def build_case_insensitive_file_index(images_dir: Path) -> Dict[str, Path]:
    """Index image files recursively. Keys are lower-case relative paths and names.

    Direct filename keys keep the original v1 behavior. Recursive relative-path
    keys allow putting images inside country subfolders.
    """
    index: Dict[str, Path] = {}
    if not images_dir.exists():
        return index
    for p in images_dir.rglob("*"):
        if p.is_file() and p.suffix.lower() in VALID_IMAGE_EXTENSIONS:
            index[p.name.lower()] = p
            try:
                rel = p.relative_to(images_dir).as_posix().lower()
                index[rel] = p
            except ValueError:
                pass
    return index


def build_loose_stem_index(file_index: Dict[str, Path]) -> Dict[str, List[Path]]:
    loose: Dict[str, List[Path]] = {}
    seen_paths = set()
    for p in file_index.values():
        if p in seen_paths:
            continue
        seen_paths.add(p)
        key = normalize_filename_key(p.stem)
        loose.setdefault(key, []).append(p)
    return loose


def lookup_file(file_index: Dict[str, Path], filename: str) -> Optional[Path]:
    return file_index.get(filename.lower().replace("\\", "/")) or file_index.get(Path(filename).name.lower())


def possible_extensions(preferred_ext: Optional[str]) -> List[str]:
    if preferred_ext:
        return [preferred_ext] + [ext for ext in VALID_IMAGE_EXTENSIONS if ext != preferred_ext]
    return VALID_IMAGE_EXTENSIONS[:]


def find_images_for_base(
    base_image_name: Optional[str],
    file_index: Dict[str, Path],
    loose_stem_index: Dict[str, List[Path]],
    report: Report,
    item_label: str,
) -> Tuple[str, List[Path]]:
    """
    Detect image mode for a Sheet1 base file name.

    Priority:
      1. base-1 + base-2 => pair
      2. base => single
      3. missing
    """
    if not base_image_name:
        report.missing_images.append(f"{item_label}: empty image file name in Sheet1")
        return "missing", []

    stem, ext = strip_known_extension(base_image_name)
    exts = possible_extensions(ext)

    # Pair first: exact filename.
    for e in exts:
        p1 = lookup_file(file_index, f"{stem}-1{e}")
        p2 = lookup_file(file_index, f"{stem}-2{e}")
        if p1 and p2:
            report.paired_images.append(f"{item_label}: {p1.name} + {p2.name}")
            return "pair", [p1, p2]

    # Single image next: exact filename.
    for e in exts:
        p = lookup_file(file_index, f"{stem}{e}")
        if p:
            return "single", [p]

    # Pair fallback: loose stem matching, useful for extra spaces, punctuation,
    # full-width characters, and country subfolders.
    loose_pair_1 = loose_stem_index.get(normalize_filename_key(f"{stem}-1"), [])
    loose_pair_2 = loose_stem_index.get(normalize_filename_key(f"{stem}-2"), [])
    if loose_pair_1 and loose_pair_2:
        p1, p2 = loose_pair_1[0], loose_pair_2[0]
        report.paired_images.append(f"{item_label}: {p1.name} + {p2.name}")
        report.fuzzy_matches.append(f"{item_label}: '{base_image_name}' -> '{p1.name}' + '{p2.name}'")
        return "pair", [p1, p2]

    # Single fallback: loose stem matching.
    loose_single = loose_stem_index.get(normalize_filename_key(stem), [])
    if loose_single:
        p = loose_single[0]
        report.fuzzy_matches.append(f"{item_label}: '{base_image_name}' -> '{p.name}'")
        return "single", [p]

    # Helpful near-match diagnostics.
    requested_key = normalize_filename_key(stem)
    candidates = get_close_matches(requested_key, list(loose_stem_index.keys()), n=3, cutoff=0.72)
    near = []
    for c in candidates:
        if loose_stem_index.get(c):
            near.append(loose_stem_index[c][0].name)
    near_text = f"; near matches: {', '.join(near)}" if near else ""
    report.missing_images.append(
        f"{item_label}: missing image for base '{base_image_name}' "
        f"(looked for base image or -1/-2 pair){near_text}"
    )
    return "missing", []


def safe_slide_name(index: int) -> str:
    return f"Page {index}"


# =========================
# Excel parsing
# =========================
def get_sheet(workbook, preferred_name: str, fallback_index: int):
    if preferred_name in workbook.sheetnames:
        return workbook[preferred_name]
    if len(workbook.worksheets) > fallback_index:
        return workbook.worksheets[fallback_index]
    raise ValueError(f"Cannot find required worksheet: {preferred_name}")


def detect_type_blocks_from_sheet1(ws) -> List[TypeBlock]:
    type_starts: List[Tuple[int, int]] = []
    max_col = ws.max_column

    for col in range(1, max_col + 1):
        text = clean_text(ws.cell(row=1, column=col).value).lower()
        m = re.match(r"type\s*(\d+)$", text)
        if m:
            type_starts.append((col, int(m.group(1))))

    if not type_starts:
        raise ValueError("Sheet1 row 1 does not contain type headers such as 'type 1'.")

    blocks: List[TypeBlock] = []
    for i, (start_col, local_num) in enumerate(type_starts):
        end_col = type_starts[i + 1][0] - 1 if i + 1 < len(type_starts) else max_col
        image_col: Optional[int] = None
        grown_in_col: Optional[int] = None

        for col in range(start_col, end_col + 1):
            header = clean_text(ws.cell(row=2, column=col).value).lower()
            if header == "image file name":
                image_col = col
            elif header == "grown in":
                grown_in_col = col

        # Fallback for the uploaded format: image file name is usually start + 4.
        if image_col is None and start_col + 4 <= end_col:
            image_col = start_col + 4

        blocks.append(
            TypeBlock(
                local_type_number=local_num,
                start_col=start_col,
                end_col=end_col,
                flag_col=start_col,
                image_col=image_col,
                grown_in_col=grown_in_col,
            )
        )

    return blocks


def find_sheet1_layout(ws) -> Tuple[int, Optional[int], Optional[int], int, Optional[int]]:
    """Return (header_row, title_col, species_col, country_col, cnt_col)."""
    for row in range(1, min(ws.max_row, 10) + 1):
        headers: Dict[str, int] = {}
        for col in range(1, ws.max_column + 1):
            text = clean_text(ws.cell(row=row, column=col).value).lower()
            if text:
                headers[text] = col
        country_col = headers.get("country")
        if country_col:
            return (
                row,
                headers.get("title"),
                headers.get("species") or headers.get("cultivar"),
                country_col,
                headers.get("cnt"),
            )
    return (2, None, 1, 2, 3)


def find_sheet2_layout(ws) -> Tuple[int, int, Optional[int], Dict[int, int], Dict[int, int]]:
    best: Optional[Tuple[int, int, Optional[int], Dict[int, int], Dict[int, int]]] = None

    for row in range(1, min(ws.max_row, 10) + 1):
        type_cols: Dict[int, int] = {}
        cc_cols: Dict[int, int] = {}
        for col in range(1, ws.max_column + 1):
            text = clean_text(ws.cell(row=row, column=col).value).lower()
            m = re.match(r"type\s*(\d+)$", text)
            if m:
                n = int(m.group(1))
                type_cols[n] = col
                next_header = clean_text(ws.cell(row=row, column=col + 1).value).lower()
                if next_header == "cc":
                    cc_cols[n] = col + 1

        if not type_cols:
            continue

        first_type_col = min(type_cols.values())
        group_col: Optional[int] = None
        cnt_col: Optional[int] = None

        for col in range(1, first_type_col):
            text = clean_text(ws.cell(row=row, column=col).value).lower()
            if text in {"country", "counrty"}:
                group_col = col
            elif text == "cnt":
                cnt_col = col

        if group_col is None:
            group_col = 1

        best = (row, group_col, cnt_col, type_cols, cc_cols)
        break

    if best is None:
        raise ValueError("Sheet2 does not contain a header row with type columns such as 'type 1'.")

    return best


def parse_sheet2_groups(ws) -> List[Sheet2Group]:
    header_row, group_col, cnt_col, type_cols, cc_cols = find_sheet2_layout(ws)

    groups: List[Sheet2Group] = []
    for row in range(header_row + 1, ws.max_row + 1):
        group_title = clean_text(ws.cell(row=row, column=group_col).value)
        if group_title.lower() in {"country", "counrty", "cnt"}:
            continue

        cnt = parse_int(ws.cell(row=row, column=cnt_col).value) if cnt_col else None
        type_texts: Dict[int, str] = {}
        cc_texts: Dict[int, str] = {}
        for n, col in type_cols.items():
            text = clean_text(ws.cell(row=row, column=col).value)
            if text:
                type_texts[n] = text
            cc_col = cc_cols.get(n)
            cc_text = clean_text(ws.cell(row=row, column=cc_col).value) if cc_col else ""
            if cc_text:
                cc_texts[n] = cc_text

        if not group_title and cnt is None and not type_texts and not cc_texts:
            continue

        groups.append(Sheet2Group(group_title=group_title, cnt=cnt, type_texts=type_texts, cc_texts=cc_texts, source_row=row))

    return groups


def strip_pair_suffix(stem: str) -> str:
    return re.sub(r"\s*-\s*[12]\s*$", "", clean_text(stem))


def infer_items_from_species_images(
    species_prefix: str,
    sheet2_groups: Sequence[Sheet2Group],
    file_index: Dict[str, Path],
    loose_stem_index: Dict[str, List[Path]],
    report: Report,
) -> List[Item]:
    group_candidates: List[Tuple[str, str]] = []
    for group in sheet2_groups:
        title = clean_text(group.group_title)
        country = re.sub(r"[-\s]*grown\s*$", "", title, flags=re.IGNORECASE).strip()
        aliases = [country]
        if title == "UK-grown":
            aliases.append("United Kingdom")
        elif title == "US-grown":
            aliases.append("United States")
            aliases.append("USA")
        elif title == "UAE-grown":
            aliases.append("United Arab Emirates")
        elif title == "Dutch-grown":
            aliases.append("Netherlands")
        elif title == "Kazakh-grown":
            aliases.append("Kazakhstan")
        elif title == "Kyrgyz-grown":
            aliases.append("Kyrgyzstan")
        elif title == "Tajik-grown":
            aliases.append("Tajikistan")
        elif title == "Uzbek-grown":
            aliases.append("Uzbekistan")
        for alias in aliases:
            if alias:
                group_candidates.append((title, alias))

    country_titles = {country.casefold(): group_title for group_title, country in group_candidates}
    sorted_countries = sorted((country for _group_title, country in group_candidates), key=len, reverse=True)
    entries: Dict[str, Dict[int, Tuple[str, str]]] = {}
    country_names: Dict[str, str] = {}
    country_order: Dict[str, int] = {}
    country_to_group: Dict[str, Sheet2Group] = {}
    for idx, group in enumerate(sheet2_groups):
        title = clean_text(group.group_title)
        for group_title, country in group_candidates:
            if group_title == title:
                country_order.setdefault(country.casefold(), idx)
                country_to_group.setdefault(country.casefold(), group)

    for path in sorted(set(file_index.values()), key=lambda p: p.name.casefold()):
        stem = strip_pair_suffix(path.stem)
        text = re.sub(r"\s+", " ", unicodedata.normalize("NFKC", stem)).strip()
        if species_prefix:
            prefix = f"{species_prefix}."
            if not text.casefold().startswith(prefix.casefold()):
                continue
            rest = text[len(prefix) :].strip()
        else:
            if re.match(r"^\d+\.\s+", text):
                continue
            rest = text

        parsed_country = ""
        type_number: Optional[int] = None
        grown_in = ""
        for country in sorted_countries:
            country_text = re.sub(r"\s+", " ", unicodedata.normalize("NFKC", country)).strip()
            if not rest.casefold().startswith(country_text.casefold() + " "):
                continue
            tail = rest[len(country_text) :].strip()
            m = re.match(r"^(\d+)(?:\+)?(?:\s+(.*))?$", tail)
            if not m:
                break
            parsed_country = country
            type_number = int(m.group(1))
            grown_in = clean_text(m.group(2) or "")
            break
        if type_number is None:
            m = re.match(r"^(.*?)\s+(\d+)(?:\+)?(?:\s+(.*))?$", rest)
            if not m:
                continue
            parsed_country = clean_text(m.group(1))
            type_number = int(m.group(2))
            grown_in = clean_text(m.group(3) or "")
        base_image_name = f"{species_prefix}. {parsed_country} {type_number}" if species_prefix else f"{parsed_country} {type_number}"
        if grown_in:
            base_image_name += f" {grown_in}"
        country_key = parsed_country.casefold()
        country_names.setdefault(country_key, parsed_country)
        country_order.setdefault(country_key, len(country_order))
        entries.setdefault(country_key, {})
        entries[country_key].setdefault(type_number, (base_image_name, grown_in))

    items: List[Item] = []
    for country_key, type_entries in sorted(entries.items(), key=lambda kv: country_order.get(kv[0], 10**9)):
        country_name = country_names.get(country_key, country_key)
        group_title = country_titles.get(country_key, f"{country_name}-grown")
        group = country_to_group.get(country_key)
        for type_number, (base_image_name, grown_in) in sorted(type_entries.items()):
            text = group.type_texts.get(type_number, "") if group else ""
            cc_text = group.cc_texts.get(type_number, "") if group else ""
            auto_filled = False
            if not text:
                text = f"type {type_number}"
                auto_filled = True
                report.auto_text_items.append(f"{group_title} / type {type_number}")
            text = append_grown_in_text(text, grown_in)
            label_suffix = f"inferred species {species_prefix}" if species_prefix else "inferred single species"
            label = f"{group_title} / type {type_number} / {label_suffix}"
            image_mode, image_paths = find_images_for_base(base_image_name, file_index, loose_stem_index, report, label)
            items.append(
                Item(
                    item_title="",
                    group_title=group_title,
                    group_key=f"{species_prefix or 'single'}\n{group_title}",
                    actual_type_number=type_number,
                    text=text,
                    cc_text=cc_text,
                    base_image_name=base_image_name,
                    image_paths=image_paths,
                    image_mode=image_mode,
                    source_country=group_title,
                    sheet1_row=0,
                    notes=["inferred_species"] + (["auto_text"] if auto_filled else []),
                )
            )
    return items


def renumber_leading_type_text(text: str, actual_type_number: int) -> str:
    return re.sub(
        r"^(\s*)type\s+\d+\b",
        rf"\g<1>type {actual_type_number}",
        text,
        count=1,
        flags=re.IGNORECASE,
    )


def append_grown_in_text(text: str, grown_in: str) -> str:
    grown_in = clean_text(grown_in)
    if not grown_in:
        return text
    if "grown in" in clean_text(text).casefold():
        return text
    suffix = f"(grown in {grown_in})"
    return f"{text}\n{suffix}" if clean_text(text) else suffix


def parse_items_from_workbook(
    excel_path: Path,
    images_dir: Path,
    report: Report,
    sheet1_name: str = "Sheet1",
    sheet2_name: str = "Sheet2",
    separate_species: bool = False,
    show_title_column: bool = False,
) -> List[Item]:
    wb = load_workbook(excel_path, data_only=True)
    ws1 = get_sheet(wb, sheet1_name, 0)
    ws2 = get_sheet(wb, sheet2_name, 1)

    type_blocks = detect_type_blocks_from_sheet1(ws1)
    _sheet1_header_row, title_col, species_col, country_col, cnt_col = find_sheet1_layout(ws1)
    sheet2_groups = parse_sheet2_groups(ws2)

    file_index = build_case_insensitive_file_index(images_dir)
    loose_stem_index = build_loose_stem_index(file_index)
    unique_files = sorted(set(file_index.values()), key=lambda p: str(p).lower())
    if unique_files:
        ext_counts: Dict[str, int] = {}
        for p in unique_files:
            ext_counts[p.suffix.lower()] = ext_counts.get(p.suffix.lower(), 0) + 1
        report.image_folder_summary.append(f"Images folder: {images_dir}")
        report.image_folder_summary.append(f"Image files indexed: {len(unique_files)}")
        report.image_folder_summary.append(
            "Extensions: " + ", ".join(f"{ext}={count}" for ext, count in sorted(ext_counts.items()))
        )
    if not images_dir.exists():
        report.warnings.append(f"Images folder does not exist: {images_dir}")
    elif not file_index:
        report.warnings.append(f"Images folder has no supported image files: {images_dir}")

    first_sheet1_data_row = 3
    for row in range(3, ws1.max_row + 1):
        if clean_text(ws1.cell(row=row, column=country_col).value):
            first_sheet1_data_row = row
            break
    has_sheet1_species1_rows = False
    for row in range(3, ws1.max_row + 1):
        for block in type_blocks:
            base_image_name = clean_text(ws1.cell(row=row, column=block.image_col).value) if block.image_col else ""
            if re.match(r"^1\.\s*", base_image_name):
                has_sheet1_species1_rows = True
                break
        if has_sheet1_species1_rows:
            break

    items: List[Item] = []
    if separate_species and not show_title_column and not has_sheet1_species1_rows:
        inferred_sheet2_groups = [g for g in sheet2_groups if g.source_row and g.source_row < first_sheet1_data_row]
        sheet2_groups = [g for g in sheet2_groups if not g.source_row or g.source_row >= first_sheet1_data_row]
        inferred_items = infer_items_from_species_images(
            "1",
            inferred_sheet2_groups,
            file_index,
            loose_stem_index,
            report,
        )
        if not inferred_items:
            inferred_items = infer_items_from_species_images(
                "",
                inferred_sheet2_groups,
                file_index,
                loose_stem_index,
                report,
            )
        if inferred_items:
            items.extend(inferred_items)
            report.warnings.append(f"Inferred leading species items from image filenames: {len(inferred_items)}")

    sheet2_index = 0
    country_to_group: Dict[Tuple[str, str], Sheet2Group] = {}
    last_group: Optional[Sheet2Group] = None
    last_species_key = ""
    current_title = ""

    # Sheet1 rows 1 and 2 are headers.
    for row in range(3, ws1.max_row + 1):
        title_text = clean_text(ws1.cell(row=row, column=title_col).value) if title_col else ""
        if title_text:
            current_title = title_text
        item_title = current_title if show_title_column else ""
        species_text = clean_text(ws1.cell(row=row, column=species_col).value) if species_col else ""
        species_key = (item_title or species_text) if separate_species else ""
        raw_country = clean_text(ws1.cell(row=row, column=country_col).value)
        if not raw_country:
            continue

        base_country, continuation_offset = split_continuation_country(raw_country)
        is_continuation = continuation_offset > 0

        use_local_text_numbers = False
        if is_continuation:
            previous_group = country_to_group.get((species_key, base_country))
            if previous_group is None and species_key == last_species_key:
                previous_group = last_group
            if (
                previous_group is not None
                and sheet2_index < len(sheet2_groups)
                and sheet2_groups[sheet2_index].group_title == previous_group.group_title
            ):
                group = sheet2_groups[sheet2_index]
                sheet2_index += 1
                use_local_text_numbers = True
            else:
                group = previous_group
            if group is None:
                # Fallback to a generated group title; should rarely happen.
                group = Sheet2Group(group_title=f"{base_country}-grown")
                report.warnings.append(
                    f"Sheet1 row {row}: continuation '{raw_country}' has no previous group. "
                    f"Using generated group title '{group.group_title}'."
                )
            last_group = group
            last_species_key = species_key
        else:
            if sheet2_index < len(sheet2_groups):
                group = sheet2_groups[sheet2_index]
                sheet2_index += 1
                if not group.group_title:
                    group = Sheet2Group(
                        group_title=f"{raw_country}-grown",
                        cnt=group.cnt,
                        type_texts=group.type_texts,
                        cc_texts=group.cc_texts,
                        source_row=group.source_row,
                    )
                    report.warnings.append(
                        f"Sheet2 row {group.source_row}: blank country for Sheet1 row {row} ({raw_country}). "
                        f"Using generated group title '{group.group_title}'."
                    )
            else:
                group = Sheet2Group(group_title=f"{raw_country}-grown")
                report.warnings.append(
                    f"Sheet1 row {row}: no matching Sheet2 row by order. "
                    f"Using generated group title '{group.group_title}'."
                )
            country_to_group[(species_key, base_country)] = group
            last_group = group
            last_species_key = species_key

        row_cnt = parse_int(ws1.cell(row=row, column=cnt_col).value) if cnt_col else None
        included_count = 0
        group_key = f"{species_key}\n{group.group_title}" if separate_species and species_key else group.group_title

        for block in type_blocks:
            local_n = block.local_type_number
            actual_n = continuation_offset + local_n
            flag_value = ws1.cell(row=row, column=block.flag_col).value
            has_flag = is_truthy_flag(flag_value)
            base_image_name = clean_text(ws1.cell(row=row, column=block.image_col).value) if block.image_col else ""
            grown_in = clean_text(ws1.cell(row=row, column=block.grown_in_col).value) if block.grown_in_col else ""

            # When cnt exists, it is the authoritative number of local types.
            # Some sheets keep stale checkmarks or filenames past cnt.
            if row_cnt is not None:
                should_include = local_n <= row_cnt
            else:
                should_include = has_flag or bool(base_image_name)
            if not should_include:
                continue

            # If cnt says a type exists, keep it and report a missing image when needed.
            included_count += 1

            text_key = local_n if use_local_text_numbers else actual_n
            text = group.type_texts.get(text_key, "")
            cc_text = group.cc_texts.get(text_key, "")
            if text and use_local_text_numbers:
                text = renumber_leading_type_text(text, actual_n)
            auto_filled = False
            if not text:
                text = f"type {actual_n}"
                auto_filled = True
                report.auto_text_items.append(f"{group.group_title} / type {actual_n}")
            if 7 <= actual_n <= 12:
                text = append_grown_in_text(text, grown_in)

            label = f"{group.group_title} / type {actual_n} / Sheet1 row {row}"
            image_mode, image_paths = find_images_for_base(base_image_name, file_index, loose_stem_index, report, label)

            item = Item(
                item_title=item_title,
                group_title=group.group_title,
                group_key=group_key,
                actual_type_number=actual_n,
                text=text,
                cc_text=cc_text,
                base_image_name=base_image_name or None,
                image_paths=image_paths,
                image_mode=image_mode,
                source_country=raw_country,
                sheet1_row=row,
            )
            if auto_filled:
                item.notes.append("auto_text")
            items.append(item)

        if row_cnt is not None and included_count < row_cnt:
            report.warnings.append(
                f"Sheet1 row {row} ({raw_country}): cnt={row_cnt}, but only {included_count} type blocks were detected."
            )

    if sheet2_index < len(sheet2_groups):
        unused = ", ".join(g.group_title for g in sheet2_groups[sheet2_index:])
        report.warnings.append(f"Unused Sheet2 rows by order: {unused}")

    report.created_items = len(items)
    return items


# =========================
# PowerPoint helpers
# =========================
def add_centered_text(
    slide,
    text: str,
    x_in: float,
    y_in: float,
    w_in: float,
    h_in: float,
    font_size_pt: int,
    bold: bool = False,
    color: str = TEXT_COLOR,
    line_spacing_pt: Optional[float] = None,
) -> None:
    box = slide.shapes.add_textbox(Inches(x_in), Inches(y_in), Inches(w_in), Inches(h_in))
    tf = box.text_frame
    tf.clear()
    tf.margin_left = Inches(0.01)
    tf.margin_right = Inches(0.01)
    tf.margin_top = Inches(0.00)
    tf.margin_bottom = Inches(0.00)
    tf.vertical_anchor = MSO_ANCHOR.TOP
    lines = text.split("\n") if text else [""]

    for idx, line in enumerate(lines):
        if idx == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()
        p.alignment = PP_ALIGN.CENTER
        p.space_before = Pt(0)
        p.space_after = Pt(0)
        p.line_spacing = Pt(line_spacing_pt if line_spacing_pt is not None else font_size_pt + 2)
        run = p.add_run()
        run.text = line
        run.font.name = FONT_NAME
        run.font.size = Pt(font_size_pt)
        run.font.bold = True
        run.font.color.rgb = _rgb(color)


def add_image_cc_text(slide, text: str, x_in: float, y_in: float, w_in: float, h_in: float) -> None:
    text = clean_text(text)
    if not text:
        return
    box_h = max(CC_BOX_HEIGHT_IN, text_line_count(text) * (CC_FONT_SIZE_PT + 1) / 72)
    box = slide.shapes.add_textbox(Inches(x_in), Inches(y_in + h_in - box_h), Inches(w_in), Inches(box_h))
    tf = box.text_frame
    tf.clear()
    tf.margin_left = Inches(0)
    tf.margin_right = Inches(0.01)
    tf.margin_top = Inches(0)
    tf.margin_bottom = Inches(0)
    tf.vertical_anchor = MSO_ANCHOR.BOTTOM
    lines = text.split("\n")
    for idx, line in enumerate(lines):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = PP_ALIGN.RIGHT
        p.space_before = Pt(0)
        p.space_after = Pt(0)
        p.line_spacing = Pt(CC_FONT_SIZE_PT + 1)
        run = p.add_run()
        run.text = line
        run.font.name = FONT_NAME
        run.font.size = Pt(CC_FONT_SIZE_PT)
        run.font.bold = True
        run.font.color.rgb = _rgb(TEXT_COLOR)


def _rgb(hex_color: str):
    from pptx.dml.color import RGBColor

    hex_color = hex_color.lstrip("#")
    return RGBColor(int(hex_color[0:2], 16), int(hex_color[2:4], 16), int(hex_color[4:6], 16))


def add_separator(slide, x1: float, y: float, x2: float, dashed: bool = True) -> None:
    if x2 <= x1:
        return
    line = slide.shapes.add_connector(1, Inches(x1), Inches(y), Inches(x2), Inches(y))
    line.name = "Content separator - " + ("dashed" if dashed else "solid")
    line.line.color.rgb = _rgb(SEPARATOR_COLOR)
    line.line.width = Pt(SEPARATOR_WIDTH_PT)
    for effect_ref in line._element.xpath("./p:style/a:effectRef"):
        effect_ref.set("idx", "0")
    ln = line.line._get_or_add_ln()
    ln.set("cap", "flat")
    if dashed:
        # DrawingML expresses custom dash lengths as percentages of line width.
        dash = OxmlElement("a:custDash")
        segment = OxmlElement("a:ds")
        width_cm = SEPARATOR_WIDTH_PT * 2.54 / 72
        segment.set("d", str(round(SEPARATOR_DASH_CM / width_cm * 100000)))
        segment.set("sp", str(round(SEPARATOR_DASH_GAP_CM / width_cm * 100000)))
        dash.append(segment)
    else:
        dash = OxmlElement("a:prstDash")
        dash.set("val", "solid")
    ln.append(dash)


@lru_cache(maxsize=8)
def separator_title_font(font_size_pt: int):
    font_paths = [
        str(Path(os.environ.get("WINDIR", "C:/Windows")) / "Fonts" / "timesbd.ttf"),
        "/usr/share/fonts/truetype/msttcorefonts/Times_New_Roman_Bold.ttf",
        "/System/Library/Fonts/Supplemental/Times New Roman Bold.ttf",
        "/usr/share/fonts/truetype/liberation2/LiberationSerif-Bold.ttf",
        "DejaVuSerif-Bold.ttf",
    ]
    for font_path in font_paths:
        try:
            return ImageFont.truetype(font_path, size=font_size_pt * 10)
        except OSError:
            continue
    return ImageFont.load_default(size=font_size_pt * 10)


def title_separator_exclusion(text: str, x_in: float, w_in: float) -> Tuple[float, float]:
    font = separator_title_font(TITLE_FONT_SIZE_PT)
    # The solid line runs through the first title line, not its scientific subtitle.
    text_width = font.getlength(first_text_line(text)) / 720
    half_width = text_width / 2 + cm_to_in(SOLID_TITLE_PADDING_CM)
    center = x_in + w_in / 2
    return center - half_width, center + half_width


def title_separator_offset_in() -> float:
    font = separator_title_font(TITLE_FONT_SIZE_PT)
    _left, top, _right, bottom = font.getbbox("Hgj", anchor="ls")
    cap_top = font.getbbox("H", anchor="ls")[1]
    # Keep one optical center for this font, independent of accents or descenders.
    return ((top + bottom) / 2 - cap_top) / 720


def add_row_separator(
    slide,
    row_y: float,
    first_row: bool,
    title_exclusions: Sequence[Tuple[float, float]],
    title_offsets: Sequence[float] = (),
) -> None:
    if not title_exclusions:
        y = cm_to_in(FIRST_DASH_Y_CM) if first_row else row_y - cm_to_in(SEPARATOR_SIDE_GAP_CM * 2 - SEPARATOR_IMAGE_GAP_CM)
        add_separator(slide, 0, y, PAGE_WIDTH_IN)
        return
    offset = sum(title_offsets) / len(title_offsets) if title_offsets else LINE_HEIGHT_IN / 2
    y = row_y + offset
    cursor = cm_to_in(SOLID_EDGE_MARGIN_CM)
    right = PAGE_WIDTH_IN - cursor
    for start, end in sorted(title_exclusions):
        add_separator(slide, cursor, y, min(start, right), dashed=False)
        cursor = max(cursor, end)
    add_separator(slide, cursor, y, right, dashed=False)


def add_missing_placeholder(slide, center_x: float, y: float, w: float, h: float, label: str) -> None:
    if not DRAW_MISSING_PLACEHOLDER:
        return
    # A very light placeholder to make missing images visible in PPT review.
    shape = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE,
        Inches(center_x - w / 2),
        Inches(y),
        Inches(w),
        Inches(h),
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = _rgb("F7F7F7")
    shape.line.color.rgb = _rgb("DDDDDD")
    add_centered_text(
        slide,
        "Missing image\n" + label,
        center_x - w / 2,
        y + h * 0.25,
        w,
        h * 0.5,
        MISSING_FONT_SIZE_PT,
        bold=False,
        color=MISSING_COLOR,
    )


def image_size_ratio(path: Path) -> float:
    with Image.open(path) as img:
        w, h = img.size
    if h == 0:
        return 1.0
    return w / h


def safe_temp_image_name(path: Path) -> str:
    """Create a collision-resistant converted image filename."""
    import hashlib

    digest = hashlib.md5(str(path.resolve()).encode("utf-8", errors="ignore")).hexdigest()[:10]
    clean_stem = re.sub(r"[^0-9A-Za-z._-]+", "_", path.stem).strip("_") or "image"
    return f"{clean_stem}_{digest}.png"


def convert_image_for_pptx(image_path: Path, temp_dir: Path, report: Report, item_label: str) -> Path:
    """Return an image path that python-pptx can insert.

    python-pptx does not support WEBP directly. Pillow can read WEBP, so we
    convert it to PNG and insert the converted file. This also helps with JFIF
    or other Pillow-readable images that PowerPoint insertion may reject.
    """
    if image_path.suffix.lower() in PPTX_NATIVE_EXTENSIONS:
        return image_path

    temp_dir.mkdir(parents=True, exist_ok=True)
    converted_path = temp_dir / safe_temp_image_name(image_path)
    if converted_path.exists():
        return converted_path

    with Image.open(image_path) as img:
        # Preserve transparency when present; otherwise use RGB for smaller PNGs.
        has_alpha = img.mode in {"RGBA", "LA"} or (img.mode == "P" and "transparency" in img.info)
        img = img.convert("RGBA" if has_alpha else "RGB")
        img.save(converted_path, "PNG")

    report.converted_images.append(f"{item_label}: {image_path.name} -> {converted_path.name}")
    return converted_path


def add_picture_compatible(
    slide,
    image_path: Path,
    x_in: float,
    y_in: float,
    w_in: float,
    h_in: float,
    temp_dir: Path,
    report: Report,
    item_label: str,
) -> None:
    pptx_path = convert_image_for_pptx(image_path, temp_dir, report, item_label)
    try:
        slide.shapes.add_picture(str(pptx_path), Inches(x_in), Inches(y_in), width=Inches(w_in), height=Inches(h_in))
    except Exception:
        # Last-chance fallback: even native-looking files can be rejected if their
        # internal encoding is unusual. Convert to PNG and try once more.
        if pptx_path == image_path:
            temp_dir.mkdir(parents=True, exist_ok=True)
            converted_path = temp_dir / safe_temp_image_name(image_path)
            with Image.open(image_path) as img:
                has_alpha = img.mode in {"RGBA", "LA"} or (img.mode == "P" and "transparency" in img.info)
                img = img.convert("RGBA" if has_alpha else "RGB")
                img.save(converted_path, "PNG")
            report.converted_images.append(f"{item_label}: {image_path.name} -> {converted_path.name} (fallback)")
            slide.shapes.add_picture(str(converted_path), Inches(x_in), Inches(y_in), width=Inches(w_in), height=Inches(h_in))
        else:
            raise


def add_single_image(
    slide,
    image_path: Path,
    center_x: float,
    image_y: float,
    target_h: float,
    max_w: float,
    report: Report,
    item_label: str,
    temp_dir: Path,
    cc_text: str = "",
) -> None:
    try:
        ratio = image_size_ratio(image_path)
    except (UnidentifiedImageError, OSError) as e:
        report.missing_images.append(f"{item_label}: cannot read image '{image_path.name}' ({e})")
        add_missing_placeholder(slide, center_x, image_y, max_w, target_h, image_path.name)
        return

    h = target_h
    w = h * ratio

    x = center_x - w / 2
    y = image_y + (target_h - h) / 2
    try:
        add_picture_compatible(slide, image_path, x, y, w, h, temp_dir, report, item_label)
        add_image_cc_text(slide, cc_text, x, y, w, h)
    except Exception as e:
        report.missing_images.append(f"{item_label}: cannot insert image '{image_path.name}' ({e})")
        add_missing_placeholder(slide, center_x, image_y, max_w, target_h, image_path.name)


def add_pair_images(
    slide,
    image_paths: Sequence[Path],
    center_x: float,
    image_y: float,
    target_h: float,
    max_w: float,
    report: Report,
    item_label: str,
    temp_dir: Path,
    cc_text: str = "",
) -> None:
    if len(image_paths) < 2:
        add_missing_placeholder(slide, center_x, image_y, max_w, target_h, item_label)
        return

    try:
        ratios = [image_size_ratio(p) for p in image_paths[:2]]
    except (UnidentifiedImageError, OSError) as e:
        report.missing_images.append(f"{item_label}: cannot read one paired image ({e})")
        add_missing_placeholder(slide, center_x, image_y, max_w, target_h, item_label)
        return

    h = target_h
    gap = PAIR_IMAGE_GAP_IN
    widths = [h * r for r in ratios]
    total_w = widths[0] + gap + widths[1]

    x = center_x - total_w / 2
    y = image_y + (target_h - h) / 2
    try:
        add_picture_compatible(slide, image_paths[0], x, y, widths[0], h, temp_dir, report, item_label)
        add_picture_compatible(
            slide,
            image_paths[1],
            x + widths[0] + gap,
            y,
            widths[1],
            h,
            temp_dir,
            report,
            item_label,
        )
        add_image_cc_text(slide, cc_text, x, y, total_w, h)
    except Exception as e:
        report.missing_images.append(f"{item_label}: cannot insert paired images ({e})")
        add_missing_placeholder(slide, center_x, image_y, max_w, target_h, item_label)


def make_slide_positions(num_items: int, is_last_page: bool) -> List[Tuple[int, str]]:
    """
    Return list of (row_index, column_mode).
    column_mode is 'left', 'right', or 'center'.
    """
    default = [(0, "left"), (0, "right"), (1, "left"), (1, "right"), (2, "left"), (2, "right")]
    if not is_last_page or num_items == 6:
        return default[:num_items]
    if num_items == 1:
        return [(0, "center")]
    if num_items == 2:
        return [(0, "left"), (0, "right")]
    if num_items == 3:
        return [(0, "left"), (0, "right"), (1, "center")]
    if num_items == 4:
        return [(0, "left"), (0, "right"), (1, "left"), (1, "right")]
    if num_items == 5:
        return [(0, "left"), (0, "right"), (1, "left"), (1, "right"), (2, "center")]
    return default[:num_items]


def text_line_count(text: str) -> int:
    return max(1, len(text.split("\n")))


def first_text_line(text: str) -> str:
    for line in text.split("\n"):
        line = clean_text(line)
        if line:
            return line
    return ""


def item_text_without_repeated_group(item: Item) -> str:
    """Avoid showing the group title twice when Sheet2 already includes it."""
    lines = item.text.split("\n")
    if lines and clean_text(lines[0]).casefold() == item.group_title.casefold():
        remaining = "\n".join(lines[1:]).strip()
        return remaining or item.text
    return item.text


def item_text_starts_with_group(item: Item) -> bool:
    return first_text_line(item.text).casefold() == item.group_title.casefold()


def is_auto_type_text(item: Item) -> bool:
    return "auto_text" in item.notes and clean_text(item.text).casefold() == f"type {item.actual_type_number}"


def item_text_without_leading_type(item: Item) -> str:
    lines = item.text.split("\n")
    if lines and re.match(rf"^\s*type\s+{item.actual_type_number}\s*$", clean_text(lines[0]), flags=re.IGNORECASE):
        return "\n".join(lines[1:]).strip()
    return item.text


def item_text_for_display(item: Item, group_item_counts: Dict[str, int]) -> str:
    if group_item_counts.get(item.group_key, 0) != 1:
        return item_text_without_repeated_group(item)
    if is_auto_type_text(item):
        return item.group_title
    text = clean_text(item_text_without_leading_type(item))
    if not text:
        return item.group_title
    if first_text_line(text).casefold() == item.group_title.casefold():
        return text
    return f"{item.group_title}\n{text}"


def cm_to_in(value_cm: float) -> float:
    return value_cm / 2.54


def page_image_height_from_row_geometry(
    row_text_part_heights: Sequence[float],
    report: Report,
    page_idx: int,
    first_text_top_cm: float,
) -> float:
    row_count = len(row_text_part_heights)
    if row_count == 0:
        return cm_to_in(MIN_IMAGE_HEIGHT_CM)
    first_text_y = cm_to_in(first_text_top_cm)
    bottom_y = cm_to_in(LAST_ROW_IMAGE_BOTTOM_CM)
    row_gap = cm_to_in(SEPARATOR_SIDE_GAP_CM * 2)
    available_h = bottom_y - first_text_y - (row_count - 1) * row_gap - sum(row_text_part_heights)
    image_h = available_h / row_count
    min_h = cm_to_in(MIN_IMAGE_HEIGHT_CM)
    if image_h < min_h:
        report.warnings.append(
            f"Page {page_idx}: calculated image height {image_h * 2.54:.2f} cm is below minimum; using {MIN_IMAGE_HEIGHT_CM:.2f} cm."
        )
        return min_h
    return image_h


def rows_for_title_groups(
    items: Sequence[Item],
    pair_single_title_groups: bool = False,
) -> List[List[Item]]:
    title_groups: List[List[Item]] = []
    current_title_key: Optional[str] = None
    current_group_items: List[Item] = []

    def flush_group() -> None:
        nonlocal current_group_items
        if current_group_items:
            title_groups.append(current_group_items)
        current_group_items = []

    for item in items:
        title_key = clean_text(item.item_title).casefold()
        if current_title_key is None:
            current_title_key = title_key
        elif title_key != current_title_key:
            flush_group()
            current_title_key = title_key
        current_group_items.append(item)

    flush_group()

    rows: List[List[Item]] = []
    group_idx = 0
    while group_idx < len(title_groups):
        group_items = title_groups[group_idx]
        if (
            pair_single_title_groups
            and len(group_items) == 1
            and group_idx + 1 < len(title_groups)
            and len(title_groups[group_idx + 1]) == 1
        ):
            rows.append([group_items[0], title_groups[group_idx + 1][0]])
            group_idx += 2
            continue
        for item_idx in range(0, len(group_items), 2):
            rows.append(group_items[item_idx : item_idx + 2])
        group_idx += 1
    return rows


def pages_and_positions(
    items: List[Item],
    keep_title_rows_together: bool,
    pair_single_title_groups: bool = False,
) -> List[Tuple[List[Item], List[Tuple[int, str]]]]:
    if keep_title_rows_together:
        rows = rows_for_title_groups(items, pair_single_title_groups)
        page_defs: List[Tuple[List[Item], List[Tuple[int, str]]]] = []
        for page_row_start in range(0, len(rows), 3):
            page_rows = rows[page_row_start : page_row_start + 3]
            page_items: List[Item] = []
            positions: List[Tuple[int, str]] = []
            for row_idx, row_items in enumerate(page_rows):
                if len(row_items) == 1:
                    page_items.extend(row_items)
                    positions.append((row_idx, "center"))
                else:
                    page_items.extend(row_items[:2])
                    positions.extend([(row_idx, "left"), (row_idx, "right")])
            page_defs.append((page_items, positions))
        return page_defs

    pages = [items[i : i + 6] for i in range(0, len(items), 6)]
    return [
        (page_items, make_slide_positions(len(page_items), page_idx == len(pages)))
        for page_idx, page_items in enumerate(pages, start=1)
    ]


def create_presentation(
    items: List[Item],
    output_path: Path,
    report: Report,
    keep_title_rows_together: bool = False,
    pair_single_title_groups: bool = False,
    raise_following_title_text: bool = False,
) -> Path:
    prs = Presentation()
    prs.slide_width = Inches(PAGE_WIDTH_IN)
    prs.slide_height = Inches(PAGE_HEIGHT_IN)
    blank = prs.slide_layouts[6]
    temp_image_dir = output_path.parent / "_converted_images"

    content_w = PAGE_WIDTH_IN - CONTENT_LEFT_IN - CONTENT_RIGHT_IN
    col_w = (content_w - COLUMN_GAP_IN) / 2
    left_center = CONTENT_LEFT_IN + col_w / 2
    right_center = CONTENT_LEFT_IN + col_w + COLUMN_GAP_IN + col_w / 2
    page_center = PAGE_WIDTH_IN / 2
    separator_side_gap = cm_to_in(SEPARATOR_SIDE_GAP_CM)
    row_gap = separator_side_gap * 2

    page_defs = pages_and_positions(items, keep_title_rows_together, pair_single_title_groups)
    group_item_counts: Dict[str, int] = {}
    for item in items:
        group_item_counts[item.group_key] = group_item_counts.get(item.group_key, 0) + 1
    shown_group_titles = set()
    shown_item_titles = set()

    for page_idx, (page_items, positions) in enumerate(page_defs, start=1):
        slide = prs.slides.add_slide(blank)
        display_texts = {id(item): item_text_for_display(item, group_item_counts) for item in page_items}

        # Organize by row before calculating text and image layout.
        row_to_indices: Dict[int, List[int]] = {}
        for idx, (row_idx, _col_mode) in enumerate(positions):
            row_to_indices.setdefault(row_idx, []).append(idx)

        row_group_titles: Dict[int, List[str]] = {}
        row_item_titles: Dict[int, List[str]] = {}
        row_item_title_heights: Dict[int, float] = {}
        item_draws_group: Dict[int, bool] = {}
        item_draws_title: Dict[int, bool] = {}

        for row_idx, indices in row_to_indices.items():
            row_items = [page_items[i] for i in indices]
            row_positions = [positions[i] for i in indices]
            row_group_titles[row_idx] = []
            row_item_titles[row_idx] = []
            row_item_title_heights[row_idx] = 0.0
            draw_group_per_item = True
            for idx in indices:
                item = page_items[idx]
                if group_item_counts.get(item.group_key, 0) == 1:
                    item_draws_group[id(item)] = False
                item_draws_title[id(item)] = False

            if len(row_items) == 2:
                modes = {mode for _r, mode in row_positions}
                shared_key = row_items[0].group_key
                shared_title = row_items[0].item_title
                shared_title_key = clean_text(shared_title).casefold()
                if modes == {"left", "right"} and shared_title and shared_title == row_items[1].item_title and shared_title_key not in shown_item_titles:
                    row_item_titles[row_idx].append(shared_title)
                    row_item_title_heights[row_idx] = max(row_item_title_heights[row_idx], text_line_count(shared_title) * LINE_HEIGHT_IN)
                    shown_item_titles.add(shared_title_key)
                if modes == {"left", "right"} and shared_key == row_items[1].group_key:
                    if shared_key not in shown_group_titles and group_item_counts.get(shared_key, 0) != 1:
                        row_group_titles[row_idx].append(row_items[0].group_title)
                        shown_group_titles.add(shared_key)
                    draw_group_per_item = False
            for idx in indices:
                item = page_items[idx]
                title_key = clean_text(item.item_title).casefold()
                if item.item_title and title_key not in shown_item_titles:
                    item_draws_title[id(item)] = True
                    row_item_title_heights[row_idx] = max(row_item_title_heights[row_idx], text_line_count(item.item_title) * LINE_HEIGHT_IN)
                    shown_item_titles.add(title_key)
                draws_group = (
                    draw_group_per_item
                    and item.group_key not in shown_group_titles
                    and group_item_counts.get(item.group_key, 0) != 1
                )
                item_draws_group[id(item)] = draws_group
                if draws_group:
                    row_group_titles[row_idx].append(item.group_title)
                    shown_group_titles.add(item.group_key)

        row_type_box_h = {
            row_idx: max(MIN_TYPE_BOX_HEIGHT_IN, max((text_line_count(display_texts[id(page_items[i])]) for i in indices), default=1) * LINE_HEIGHT_IN)
            for row_idx, indices in row_to_indices.items()
        }
        row_group_box_h = {
            row_idx: (GROUP_BOX_HEIGHT_IN if row_group_titles.get(row_idx) else 0.0)
            for row_idx in row_to_indices
        }
        row_title_box_h = {
            row_idx: max(TITLE_BOX_HEIGHT_IN, row_item_title_heights.get(row_idx, 0.0)) if row_item_titles.get(row_idx) or any(item_draws_title.get(id(page_items[i]), False) for i in indices) else 0.0
            for row_idx, indices in row_to_indices.items()
        }
        first_row_has_title = bool(row_title_box_h[min(row_to_indices)])
        first_text_top_cm = TITLE_TEXT_TOP_CM if first_row_has_title else (FIRST_PAGE_TEXT_TOP_CM if page_idx == 1 else FIRST_ROW_TEXT_TOP_CM)
        first_row_text_y = cm_to_in(first_text_top_cm)
        occupied_rows = sorted(row_to_indices)
        row_text_part_h = {
            row_idx: row_title_box_h[row_idx] + row_group_box_h[row_idx] + row_type_box_h[row_idx] + TEXT_IMAGE_GAP_IN
            for row_idx in occupied_rows
        }
        page_image_h = page_image_height_from_row_geometry(
            [row_text_part_h[row_idx] for row_idx in occupied_rows], report, page_idx, first_text_top_cm
        )
        row_content_h = {
            row_idx: row_text_part_h[row_idx] + page_image_h
            for row_idx in occupied_rows
        }
        row_start_y: Dict[int, float] = {}
        current_row_y = first_row_text_y
        for row_idx in occupied_rows:
            row_start_y[row_idx] = current_row_y
            current_row_y += row_content_h[row_idx] + row_gap

        # Draw content.
        for row_idx, indices in row_to_indices.items():
            row_y = row_start_y[row_idx]
            row_items = [page_items[i] for i in indices]
            row_positions = [positions[i] for i in indices]
            row_title_y = row_y
            row_group_y = row_y + row_title_box_h[row_idx]
            type_y = row_group_y + row_group_box_h[row_idx]
            following_title_shift = (
                cm_to_in(0.1)
                if raise_following_title_text
                and row_idx != occupied_rows[0]
                and row_title_box_h[row_idx] > 0
                else 0.0
            )
            title_draw_y = row_title_y - following_title_shift
            group_draw_y = row_group_y + following_title_shift
            type_box_h = row_type_box_h[row_idx]
            title_exclusions: List[Tuple[float, float]] = []
            title_offsets: List[float] = []

            title_texts = row_item_titles.get(row_idx, [])
            if len(title_texts) == 1 and len(row_items) == 2:
                if DRAW_ROW_SEPARATORS:
                    title_exclusions.append(title_separator_exclusion(title_texts[0], CONTENT_LEFT_IN, content_w))
                    title_offsets.append(title_separator_offset_in())
                add_centered_text(
                    slide,
                    title_texts[0],
                    CONTENT_LEFT_IN,
                    title_draw_y,
                    content_w,
                    row_title_box_h[row_idx] + TEXT_BOX_EXTRA_HEIGHT_IN,
                    TITLE_FONT_SIZE_PT,
                    bold=False,
                    line_spacing_pt=LINE_HEIGHT_IN * 72,
                )

            titles = row_group_titles.get(row_idx, [])
            if len(titles) == 1 and len(row_items) == 2 and row_items[0].group_key == row_items[1].group_key:
                add_centered_text(
                    slide,
                    titles[0],
                    CONTENT_LEFT_IN,
                    group_draw_y,
                    content_w,
                    GROUP_BOX_HEIGHT_IN + TEXT_BOX_EXTRA_HEIGHT_IN,
                    GROUP_FONT_SIZE_PT,
                    bold=False,
                )

            for idx in indices:
                item = page_items[idx]
                _row_idx, col_mode = positions[idx]
                if col_mode == "left":
                    center_x = left_center + COLUMN_CONTENT_SHIFT_IN
                    max_w = col_w
                    group_x = CONTENT_LEFT_IN + COLUMN_CONTENT_SHIFT_IN
                elif col_mode == "right":
                    center_x = right_center + COLUMN_CONTENT_SHIFT_IN
                    max_w = col_w
                    group_x = CONTENT_LEFT_IN + col_w + COLUMN_GAP_IN + COLUMN_CONTENT_SHIFT_IN
                else:
                    center_x = page_center
                    max_w = col_w
                    group_x = page_center - col_w / 2

                if item_draws_title.get(id(item), False):
                    if DRAW_ROW_SEPARATORS:
                        title_exclusions.append(title_separator_exclusion(item.item_title, group_x, col_w))
                        title_offsets.append(title_separator_offset_in())
                    add_centered_text(
                        slide,
                        item.item_title,
                        group_x,
                        title_draw_y,
                        col_w,
                        row_title_box_h[row_idx] + TEXT_BOX_EXTRA_HEIGHT_IN,
                        TITLE_FONT_SIZE_PT,
                        line_spacing_pt=LINE_HEIGHT_IN * 72,
                    )

                if item_draws_group.get(id(item), False):
                    add_centered_text(
                        slide,
                        item.group_title,
                        group_x,
                        group_draw_y,
                        col_w,
                        GROUP_BOX_HEIGHT_IN + TEXT_BOX_EXTRA_HEIGHT_IN,
                        GROUP_FONT_SIZE_PT,
                    )

                add_centered_text(
                    slide,
                    display_texts[id(item)],
                    center_x - col_w / 2,
                    type_y
                    + max(
                        0,
                        type_box_h - text_line_count(display_texts[id(item)]) * LINE_HEIGHT_IN,
                    )
                    * SHORT_TEXT_VERTICAL_OFFSET_RATIO,
                    col_w,
                    type_box_h + TEXT_BOX_EXTRA_HEIGHT_IN,
                    TYPE_FONT_SIZE_PT,
                )

                image_y = type_y + type_box_h + TEXT_IMAGE_GAP_IN
                item_label = f"Page {page_idx} / {item.group_title} / type {item.actual_type_number}"

                if item.image_mode == "single" and item.image_paths:
                    add_single_image(slide, item.image_paths[0], center_x, image_y, page_image_h, max_w, report, item_label, temp_image_dir, item.cc_text)
                elif item.image_mode == "pair" and len(item.image_paths) >= 2:
                    add_pair_images(slide, item.image_paths[:2], center_x, image_y, page_image_h, max_w, report, item_label, temp_image_dir, item.cc_text)
                else:
                    label = item.base_image_name or f"type {item.actual_type_number}"
                    add_missing_placeholder(slide, center_x, image_y, max_w, page_image_h, label)

            if DRAW_ROW_SEPARATORS:
                add_row_separator(slide, row_y, row_idx == occupied_rows[0], title_exclusions, title_offsets)

    report.slides = len(page_defs)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    try:
        prs.save(output_path)
        return output_path
    except PermissionError:
        fallback_path = output_path.with_name(f"{output_path.stem}_new{output_path.suffix}")
        prs.save(fallback_path)
        report.warnings.append(f"Output file was locked: {output_path}. Saved as: {fallback_path}")
        return fallback_path


def open_output_file(path: Path, report: Report) -> None:
    try:
        resolved = path.resolve()
        if sys.platform.startswith("win"):
            os.startfile(str(resolved))  # type: ignore[attr-defined]
        elif sys.platform == "darwin":
            subprocess.Popen(["open", str(resolved)])
        else:
            subprocess.Popen(["xdg-open", str(resolved)])
    except Exception as e:
        report.warnings.append(f"Could not open output file automatically: {e}")


# =========================
# CLI
# =========================
def parse_args(argv: Optional[Sequence[str]] = None):
    parser = argparse.ArgumentParser(description="Generate a content-only PPTX for Canva import.")
    parser.add_argument("--excel", default="input/data.xlsx", help="Path to input Excel file.")
    parser.add_argument("--sheet-url", default="", help="Google Sheets URL to export as XLSX before generating PPTX.")
    parser.add_argument("--sheet-cache", default="output/google_sheet_cache.xlsx", help="Path for the downloaded Google Sheets XLSX cache.")
    parser.add_argument("--sheet1-name", default="Sheet1", help="Workbook tab name for image links.")
    parser.add_argument("--sheet2-name", default="Sheet2", help="Workbook tab name for Canva texts.")
    parser.add_argument("--images", default="input/images", help="Path to images folder.")
    parser.add_argument("--output", default="output/generated.pptx", help="Path to output PPTX.")
    parser.add_argument("--report", default="output/report.txt", help="Path to report TXT.")
    parser.add_argument("--no-open", action="store_true", help="Do not automatically open the generated PPTX.")
    parser.add_argument(
        "--separate-species",
        action="store_true",
        help="Treat repeated countries in different species sections as independent groups.",
    )
    parser.add_argument(
        "--show-title-column",
        action="store_true",
        help="Show the Sheet1/Image links Title column as a 24 pt title above the country text.",
    )
    parser.add_argument(
        "--keep-title-rows-together",
        action="store_true",
        help="When a Title changes, start a new row; final odd item in a title group is centered.",
    )
    parser.add_argument(
        "--pair-single-title-groups",
        action="store_true",
        help="Place two consecutive one-item Title groups side by side in one row.",
    )
    parser.add_argument(
        "--raise-following-title-text",
        action="store_true",
        help="Raise Title by 0.1 cm and lower its country text by 0.1 cm below a previous image row.",
    )
    return parser.parse_args(argv)


def main(argv: Optional[Sequence[str]] = None) -> int:
    args = parse_args(argv)
    excel_path = Path(args.excel)
    images_dir = Path(args.images)
    output_path = Path(args.output)
    report_path = Path(args.report)

    report = Report()

    try:
        if args.sheet_url:
            excel_path = download_google_sheet_as_xlsx(args.sheet_url, Path(args.sheet_cache))
            report.warnings.append(f"Downloaded Google Sheet to: {excel_path}")
        elif extract_google_sheet_id(args.excel):
            excel_path = download_google_sheet_as_xlsx(args.excel, Path(args.sheet_cache))
            report.warnings.append(f"Downloaded Google Sheet to: {excel_path}")

        if not excel_path.exists():
            raise FileNotFoundError(f"Excel file not found: {excel_path}")
        items = parse_items_from_workbook(
            excel_path,
            images_dir,
            report,
            sheet1_name=args.sheet1_name,
            sheet2_name=args.sheet2_name,
            separate_species=args.separate_species,
            show_title_column=args.show_title_column,
        )
        if not items:
            report.warnings.append("No type items were created. Check Sheet1 flags/cnt/image file name cells.")
        actual_output_path = create_presentation(
            items,
            output_path,
            report,
            keep_title_rows_together=args.keep_title_rows_together,
            pair_single_title_groups=args.pair_single_title_groups,
            raise_following_title_text=args.raise_following_title_text,
        )
        if not args.no_open:
            open_output_file(actual_output_path, report)
        report.write(report_path)
    except Exception as e:
        report.warnings.append(f"Fatal error: {e}")
        try:
            report.write(report_path)
        except Exception:
            pass
        print(f"ERROR: {e}", file=sys.stderr)
        print(f"Report written to: {report_path}", file=sys.stderr)
        return 1

    print(f"PPTX created: {actual_output_path}")
    print(f"Report created: {report_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
