#!/usr/bin/env python3
"""Sinh PDF tem dong goi 4x6 inch tu du lieu Excel.

Chay:
    python generate_labels.py input.xlsx output.pdf

Moi dong du lieu Excel tao mot trang PDF. Moi trang lap lai cung mot block
SKU/Quantity theo bien LABELS_PER_SHEET (mac dinh 4).
"""

from __future__ import annotations

import argparse
import io
import logging
import math
import re
import sys
import unicodedata
from dataclasses import dataclass
from datetime import date, datetime
from functools import lru_cache
from pathlib import Path
from typing import Iterable, Sequence

try:
    import barcode
    from barcode.writer import ImageWriter
    from openpyxl import load_workbook
    from reportlab.lib.units import inch
    from reportlab.lib.utils import ImageReader
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    from reportlab.pdfgen import canvas
except ImportError as exc:  # Thong bao ro rang neu chua cai dependency.
    raise SystemExit(
        "Thieu thu vien Python. Hay chay: python -m pip install -r requirements.txt\n"
        f"Chi tiet: {exc}"
    ) from exc


# ---------------------------------------------------------------------------
# Cau hinh de chinh nhanh
# ---------------------------------------------------------------------------

LABELS_PER_SHEET = 4
SHOW_SIZE_FOOTER = False

PAGE_WIDTH = 4 * inch
PAGE_HEIGHT = 6 * inch

# Co the bo sung alias tai day neu file thuc te dung ten cot khac.
COLUMN_ALIASES: dict[str, tuple[str, ...]] = {
    "from_company": (
        "From_Company",
        "From Company",
        "Sender Company",
        "Company",
        "Cong ty gui",
    ),
    "from_address": (
        "From_Address",
        "From Address",
        "Sender Address",
        "Address",
        "Dia chi gui",
    ),
    "po_no": ("PO_No", "PO No", "PO Number", "Purchase Order", "So PO"),
    "pkg_id": (
        "PKG_ID",
        "PKG ID",
        "Package ID",
        "Packing ID",
        "Packaging code",
        "Packaging barcode",
        "Ma kien",
        "包装条形码",
    ),
    "sku_no": ("SKU_No", "SKU No", "SKU", "Item SKU", "Ma SKU"),
    "sku_barcode": (
        "SKU_Barcode",
        "SKU Barcode",
        "EAN13",
        "EAN-13",
        "Barcode/UPC",
        "UPC",
        "Item Barcode",
        "Barcode SKU",
        "条形码",
    ),
    "quantity": ("Quantity", "Qty", "QTY", "So luong"),
}

REQUIRED_FIELDS = (
    "from_company",
    "from_address",
    "po_no",
    "pkg_id",
    "sku_no",
    "sku_barcode",
    "quantity",
)

ROW_DATA_FIELDS = ("po_no", "pkg_id", "sku_no", "sku_barcode", "quantity")


class LabelError(ValueError):
    """Loi du lieu/cau hinh co the hien thi gon cho nguoi dung."""


@dataclass(frozen=True)
class LabelRow:
    excel_row: int
    from_company: str
    from_address: str
    po_no: str
    pkg_id: str
    sku_no: str
    sku_barcode: str
    quantity: str


@dataclass
class PackageGroup:
    pkg_id: str
    from_company: str
    from_address: str
    po_no: str
    items: list[LabelRow]


@dataclass(frozen=True)
class BarcodeAsset:
    png: bytes
    display_text: str
    symbology: str


REGULAR_FONT = "Helvetica"
BOLD_FONT = "Helvetica-Bold"


def register_readable_fonts() -> None:
    """Dang ky font Unicode pho bien; fallback ve Helvetica neu khong co."""

    global REGULAR_FONT, BOLD_FONT

    candidates = (
        (
            Path(r"C:\Windows\Fonts\arial.ttf"),
            Path(r"C:\Windows\Fonts\arialbd.ttf"),
        ),
        (
            Path("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"),
            Path("/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"),
        ),
        (
            Path("/Library/Fonts/Arial.ttf"),
            Path("/Library/Fonts/Arial Bold.ttf"),
        ),
    )

    for regular_path, bold_path in candidates:
        if regular_path.is_file() and bold_path.is_file():
            try:
                pdfmetrics.registerFont(TTFont("PackingLabelSans", str(regular_path)))
                pdfmetrics.registerFont(TTFont("PackingLabelSansBold", str(bold_path)))
                REGULAR_FONT = "PackingLabelSans"
                BOLD_FONT = "PackingLabelSansBold"
                return
            except Exception as exc:  # pragma: no cover - tuy font he thong
                logging.debug("Khong the dang ky font %s: %s", regular_path, exc)

    logging.warning(
        "Khong tim thay Arial/DejaVu Sans. Dang dung Helvetica; ky tu Unicode "
        "co the bi han che."
    )


# ---------------------------------------------------------------------------
# Doc va map cot Excel
# ---------------------------------------------------------------------------


def normalize_header(value: object) -> str:
    text = unicodedata.normalize("NFKD", str(value or ""))
    text = "".join(char for char in text if not unicodedata.combining(char))
    return re.sub(r"[^a-z0-9]+", "", text.lower())


def cell_to_text(value: object) -> str:
    """Chuyen gia tri Excel sang text ma khong tao hau to .0 cho so nguyen."""

    if value is None:
        return ""
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, int):
        return str(value)
    if isinstance(value, float):
        if math.isfinite(value) and value.is_integer():
            return str(int(value))
        return format(value, ".15g")
    if isinstance(value, (datetime, date)):
        return value.isoformat()
    return str(value).strip().replace("\\n", "\n")


def find_column_mapping(
    headers: Sequence[object],
    required_fields: Sequence[str] = REQUIRED_FIELDS,
) -> tuple[dict[str, int], list[int]]:
    normalized_headers = [normalize_header(header) for header in headers]
    normalized_aliases = {
        field: {normalize_header(alias) for alias in aliases}
        for field, aliases in COLUMN_ALIASES.items()
    }

    mapping: dict[str, int] = {}
    for field, aliases in normalized_aliases.items():
        if field == "from_address":
            continue
        for index, header in enumerate(normalized_headers):
            if header in aliases:
                mapping[field] = index
                break

    # Chap nhan From_Address, From_Address_1, From_Address_2... va cac alias tuong tu.
    address_roots = normalized_aliases["from_address"] | {
        "fromaddress",
        "senderaddress",
        "diachigui",
        "addressline",
    }
    address_columns: list[int] = []
    for index, header in enumerate(normalized_headers):
        if any(header == root or header.startswith(root) for root in address_roots):
            address_columns.append(index)

    if address_columns:
        mapping["from_address"] = address_columns[0]

    missing = [field for field in required_fields if field not in mapping]
    if missing:
        expected = ", ".join(REQUIRED_FIELDS)
        found = ", ".join(cell_to_text(header) or "<blank>" for header in headers)
        raise LabelError(
            "Khong map duoc cac cot bat buoc: "
            + ", ".join(missing)
            + f".\nCot ho tro: {expected}.\nCot tim thay: {found}"
        )

    return mapping, address_columns


def detect_header_row(worksheet, scan_rows: int = 60):
    """Tu dong tim dong header thay vi mac dinh header luon nam o dong 1."""

    for row_number, headers in enumerate(
        worksheet.iter_rows(min_row=1, max_row=min(worksheet.max_row, scan_rows), values_only=True),
        start=1,
    ):
        try:
            mapping, address_columns = find_column_mapping(headers, ROW_DATA_FIELDS)
            return row_number, headers, mapping, address_columns
        except LabelError:
            continue
    raise LabelError(
        f"Khong tim thay dong header trong {scan_rows} dong dau. "
        "Can co cac cot PO No., Packaging code/PKG ID, SKU#, Barcode/UPC va Quantity."
    )


def extract_sender_metadata(worksheet, scan_rows: int = 20) -> tuple[str, str] | None:
    """Doc block SHIPPER o dau packing list khi From_* khong phai cot du lieu."""

    for row in worksheet.iter_rows(
        min_row=1,
        max_row=min(worksheet.max_row, scan_rows),
        values_only=True,
    ):
        for value in row:
            text = cell_to_text(value)
            match = re.search(r"\bSHIPPER\s*:\s*", text, flags=re.IGNORECASE)
            if not match:
                continue
            payload = text[match.end() :]
            lines = [re.sub(r"\s+", " ", line).strip() for line in payload.splitlines()]
            lines = [line for line in lines if line]
            kept: list[str] = []
            for line in lines:
                normalized = normalize_header(line)
                if normalized.startswith(("email", "tel", "phone", "fax")):
                    break
                kept.append(line)
            if len(kept) >= 2:
                return kept[0], "\n".join(kept[1:])
    return None


def is_numeric_quantity(value: str) -> bool:
    try:
        number = float(value.replace(",", ""))
        return math.isfinite(number)
    except ValueError:
        return False


def read_label_rows(input_path: Path, sheet_name: str | None = None) -> list[LabelRow]:
    if not input_path.is_file():
        raise LabelError(f"Khong tim thay file Excel: {input_path}")
    if input_path.suffix.lower() != ".xlsx":
        raise LabelError("Input phai la file .xlsx")

    # Khong dung read_only: tren Windows, generator streaming cua openpyxl co the
    # giu khoa file neu viec map header phat sinh loi.
    workbook = load_workbook(input_path, read_only=False, data_only=True)
    try:
        if sheet_name:
            if sheet_name not in workbook.sheetnames:
                raise LabelError(
                    f"Khong co sheet '{sheet_name}'. Cac sheet hien co: "
                    + ", ".join(workbook.sheetnames)
                )
            worksheet = workbook[sheet_name]
        else:
            worksheet = workbook.worksheets[0]

        header_row, headers, mapping, address_columns = detect_header_row(worksheet)
        sender_metadata = extract_sender_metadata(worksheet)
        if "from_company" not in mapping or "from_address" not in mapping:
            if sender_metadata is None:
                raise LabelError(
                    "Khong tim thay From_Company/From_Address va cung khong co block SHIPPER."
                )
        logging.info(
            "Doc sheet '%s', header dong %d va map %d cot.",
            worksheet.title,
            header_row,
            len(mapping),
        )

        result: list[LabelRow] = []
        last_pkg_id = ""
        blank_run = 0
        iterator = worksheet.iter_rows(min_row=header_row + 1, values_only=True)
        for excel_row, values in enumerate(iterator, start=header_row + 1):
            if not any(cell_to_text(value) for value in values):
                blank_run += 1
                if result and blank_run >= 100:
                    break
                continue
            blank_run = 0

            def value_for(field: str) -> str:
                index = mapping.get(field)
                if index is None:
                    return ""
                return cell_to_text(values[index] if index < len(values) else None)

            address_parts: list[str] = []
            for index in address_columns:
                part = cell_to_text(values[index] if index < len(values) else None)
                if part:
                    address_parts.append(part)

            current_pkg_id = value_for("pkg_id")
            if current_pkg_id:
                last_pkg_id = current_pkg_id

            from_company = value_for("from_company")
            from_address = "\n".join(address_parts)
            if sender_metadata:
                from_company = from_company or sender_metadata[0]
                from_address = from_address or sender_metadata[1]

            data = {
                "from_company": from_company,
                "from_address": from_address,
                "po_no": value_for("po_no"),
                # Ho tro cac o Packaging code duoc merge theo chieu doc.
                "pkg_id": current_pkg_id or last_pkg_id,
                "sku_no": value_for("sku_no"),
                "sku_barcode": value_for("sku_barcode"),
                "quantity": value_for("quantity"),
            }
            if not any(data[field] for field in ROW_DATA_FIELDS):
                continue
            if not is_numeric_quantity(data["quantity"]):
                logging.debug("Bo qua dong %d vi Quantity khong phai so.", excel_row)
                continue
            blank_fields = [field for field, value in data.items() if not value]
            if blank_fields:
                logging.warning(
                    "Bo qua dong Excel %d vi thieu: %s",
                    excel_row,
                    ", ".join(blank_fields),
                )
                continue

            result.append(LabelRow(excel_row=excel_row, **data))

        if not result:
            raise LabelError("Khong co dong du lieu hop le de tao tem.")
        return result
    finally:
        workbook.close()


# ---------------------------------------------------------------------------
# Barcode that, dung EAN-13 va fallback Code128
# ---------------------------------------------------------------------------


def ean13_check_digit(first_twelve_digits: str) -> str:
    if len(first_twelve_digits) != 12 or not first_twelve_digits.isdigit():
        raise ValueError("EAN-13 can dung 12 chu so de tinh checksum.")
    weighted_sum = sum(
        int(digit) * (1 if index % 2 == 0 else 3)
        for index, digit in enumerate(first_twelve_digits)
    )
    return str((10 - weighted_sum % 10) % 10)


def normalize_ean13(value: str) -> tuple[str | None, str | None]:
    """Tra ve full EAN-13 va ly do loi (neu co)."""

    if not value.isdigit():
        return None, "khong phai chuoi so"
    if len(value) == 12:
        return value + ean13_check_digit(value), None
    if len(value) == 13:
        expected = ean13_check_digit(value[:12])
        if value[-1] != expected:
            return None, f"checksum sai (dung phai la {expected})"
        return value, None
    return None, "do dai khong phai 12 hoac 13 chu so"


@lru_cache(maxsize=1024)
def render_barcode_png(symbology: str, encoded_value: str) -> bytes:
    """Sinh PNG 300 DPI trong bo nho; text duoc ReportLab ve rieng."""

    if symbology == "EAN13":
        # python-barcode nhan 12 chu so data va tu tinh check digit.
        barcode_object = barcode.get(
            "ean13", encoded_value[:12], writer=ImageWriter()
        )
        module_width = 0.33
    elif symbology == "Code128":
        barcode_object = barcode.get(
            "code128", encoded_value, writer=ImageWriter()
        )
        module_width = 0.25
    else:  # Bao ve noi bo, khong nhan input truc tiep tu CLI.
        raise ValueError(f"Symbology khong ho tro: {symbology}")

    output = io.BytesIO()
    barcode_object.write(
        output,
        options={
            "module_width": module_width,  # millimet
            "module_height": 10.5,
            "quiet_zone": 2.2,
            "write_text": False,
            "background": "white",
            "foreground": "black",
            "dpi": 300,
        },
    )
    return output.getvalue()


def sku_barcode_asset(value: str, excel_row: int) -> BarcodeAsset:
    full_ean13, reason = normalize_ean13(value)
    if full_ean13 is not None:
        return BarcodeAsset(
            png=render_barcode_png("EAN13", full_ean13),
            display_text=full_ean13,
            symbology="EAN13",
        )

    logging.warning(
        "Dong Excel %d: SKU_Barcode '%s' khong hop le cho EAN-13 (%s); "
        "da fallback sang Code128.",
        excel_row,
        value,
        reason,
    )
    return BarcodeAsset(
        png=render_barcode_png("Code128", value),
        display_text=value,
        symbology="Code128",
    )


def code128_asset(value: str) -> BarcodeAsset:
    return BarcodeAsset(
        png=render_barcode_png("Code128", value),
        display_text=value,
        symbology="Code128",
    )


# ---------------------------------------------------------------------------
# Tien ich ve text va layout ReportLab
# ---------------------------------------------------------------------------


def fit_font_size(
    text: str,
    font_name: str,
    max_size: float,
    min_size: float,
    max_width: float,
) -> float:
    size = max_size
    while size > min_size and pdfmetrics.stringWidth(text, font_name, size) > max_width:
        size -= 0.25
    return max(min_size, size)


def draw_fit_text(
    pdf: canvas.Canvas,
    text: str,
    x: float,
    y: float,
    max_width: float,
    *,
    font_name: str = REGULAR_FONT,
    max_size: float = 8.0,
    min_size: float = 4.5,
    align: str = "left",
) -> None:
    size = fit_font_size(text, font_name, max_size, min_size, max_width)
    pdf.setFont(font_name, size)
    if align == "center":
        pdf.drawCentredString(x + max_width / 2, y, text)
    elif align == "right":
        pdf.drawRightString(x + max_width, y, text)
    else:
        pdf.drawString(x, y, text)


def split_long_token(token: str, max_width: float, font_name: str, size: float) -> list[str]:
    chunks: list[str] = []
    current = ""
    for char in token:
        candidate = current + char
        if current and pdfmetrics.stringWidth(candidate, font_name, size) > max_width:
            chunks.append(current)
            current = char
        else:
            current = candidate
    if current:
        chunks.append(current)
    return chunks or [""]


def wrap_text(text: str, max_width: float, font_name: str, size: float) -> list[str]:
    lines: list[str] = []
    for paragraph in text.splitlines() or [""]:
        words = paragraph.split()
        if not words:
            lines.append("")
            continue

        current = ""
        for word in words:
            word_parts = (
                split_long_token(word, max_width, font_name, size)
                if pdfmetrics.stringWidth(word, font_name, size) > max_width
                else [word]
            )
            for part in word_parts:
                candidate = part if not current else f"{current} {part}"
                if current and pdfmetrics.stringWidth(candidate, font_name, size) > max_width:
                    lines.append(current)
                    current = part
                else:
                    current = candidate
        if current:
            lines.append(current)
    return lines


def fit_wrapped_text(
    text: str,
    max_width: float,
    max_height: float,
    font_name: str,
    max_size: float = 7.4,
    min_size: float = 5.2,
) -> tuple[list[str], float, float]:
    size = max_size
    while size >= min_size:
        leading = size * 1.28
        lines = wrap_text(text, max_width, font_name, size)
        if len(lines) * leading <= max_height:
            return lines, size, leading
        size -= 0.25

    size = min_size
    leading = size * 1.2
    lines = wrap_text(text, max_width, font_name, size)
    max_lines = max(1, int(max_height // leading))
    if len(lines) > max_lines:
        logging.warning("Dia chi qua dai; phan cuoi co the bi rut gon tren tem.")
        lines = lines[:max_lines]
        last = lines[-1]
        while last and pdfmetrics.stringWidth(last + "...", font_name, size) > max_width:
            last = last[:-1]
        lines[-1] = last.rstrip() + "..."
    return lines, size, leading


def draw_barcode_image(
    pdf: canvas.Canvas,
    asset: BarcodeAsset,
    x: float,
    y: float,
    width: float,
    height: float,
) -> None:
    # Khong crop PNG: quiet zone trang o hai dau la mot phan cua anh.
    pdf.drawImage(
        ImageReader(io.BytesIO(asset.png)),
        x,
        y,
        width=width,
        height=height,
        preserveAspectRatio=False,
        mask="auto",
    )


def draw_header(
    pdf: canvas.Canvas,
    row: LabelRow | PackageGroup,
    header_top: float,
    header_bottom: float,
    content_left: float,
    content_right: float,
    pkg_asset: BarcodeAsset,
) -> None:
    left_width = 116.0
    right_x = content_left + 126.0
    right_width = content_right - right_x

    pdf.setFont(BOLD_FONT, 8.6)
    pdf.drawString(content_left, header_top - 10, "From:")

    address_text = row.from_company + "\n" + row.from_address
    address_start_y = header_top - 24
    address_available_height = address_start_y - (header_bottom + 6)
    address_lines, address_size, leading = fit_wrapped_text(
        address_text,
        left_width,
        address_available_height,
        REGULAR_FONT,
    )
    pdf.setFont(REGULAR_FONT, address_size)
    y = address_start_y
    for line in address_lines:
        pdf.drawString(content_left, y, line)
        y -= leading

    label_width = 38.0
    value_x = right_x + label_width
    value_width = right_width - label_width

    po_y = header_top - 18
    pdf.setFont(BOLD_FONT, 8.3)
    pdf.drawString(right_x, po_y, "PO No.:")
    draw_fit_text(
        pdf,
        row.po_no,
        value_x,
        po_y,
        value_width,
        font_name=REGULAR_FONT,
        max_size=7.8,
        min_size=5.0,
    )

    # PKG ID dai can toan bo be rong cot phai de giu X-dimension du lon.
    # Label nam ngay tren barcode, van trong cung hang thong tin PKG ID.
    barcode_y = header_bottom + 24
    barcode_height = 27.0
    pdf.setFont(BOLD_FONT, 8.3)
    pdf.drawString(right_x, barcode_y + barcode_height + 5, "PKG ID:")
    draw_barcode_image(
        pdf,
        pkg_asset,
        right_x,
        barcode_y,
        right_width,
        barcode_height,
    )
    draw_fit_text(
        pdf,
        pkg_asset.display_text,
        right_x,
        header_bottom + 14,
        right_width,
        font_name=REGULAR_FONT,
        max_size=6.2,
        min_size=4.2,
        align="center",
    )


def draw_repeated_block(
    pdf: canvas.Canvas,
    row: LabelRow,
    block_top: float,
    block_bottom: float,
    content_left: float,
    content_right: float,
    sku_asset: BarcodeAsset,
    quantity_asset: BarcodeAsset,
) -> None:
    block_height = block_top - block_bottom
    label_y = block_top - 12.5

    pdf.setFont(BOLD_FONT, 7.8)
    pdf.drawString(content_left + 1, label_y, "SKU No:")
    draw_fit_text(
        pdf,
        row.sku_no,
        content_left + 44,
        label_y,
        142,
        font_name=REGULAR_FONT,
        max_size=7.5,
        min_size=4.6,
    )

    quantity_x = content_right - 57
    pdf.setFont(BOLD_FONT, 7.8)
    pdf.drawString(quantity_x, label_y, "Quantity:")

    human_y = block_bottom + 6.5
    barcode_y = block_bottom + 15.0
    barcode_height = min(31.0, max(16.0, block_height - 38.0))

    sku_x = content_left + 34
    sku_width = quantity_x - sku_x - 8
    draw_barcode_image(pdf, sku_asset, sku_x, barcode_y, sku_width, barcode_height)
    draw_fit_text(
        pdf,
        sku_asset.display_text,
        sku_x,
        human_y,
        sku_width,
        font_name=REGULAR_FONT,
        max_size=6.5,
        min_size=4.2,
        align="center",
    )

    qty_barcode_x = quantity_x + 2
    qty_barcode_width = content_right - qty_barcode_x
    draw_barcode_image(
        pdf,
        quantity_asset,
        qty_barcode_x,
        barcode_y,
        qty_barcode_width,
        barcode_height,
    )
    draw_fit_text(
        pdf,
        quantity_asset.display_text,
        qty_barcode_x,
        human_y,
        qty_barcode_width,
        font_name=REGULAR_FONT,
        max_size=7.0,
        min_size=5.0,
        align="center",
    )


def draw_label_page(
    pdf: canvas.Canvas,
    group: PackageGroup,
    labels_per_sheet: int,
    show_size_footer: bool,
) -> None:
    border_margin = 6.0
    content_left = 13.5
    content_right = PAGE_WIDTH - 13.5
    content_top = PAGE_HEIGHT - 13.5
    content_bottom = 24.0 if show_size_footer else 12.5
    header_height = 92.0
    header_bottom = content_top - header_height

    pkg_asset = code128_asset(group.pkg_id)

    pdf.setStrokeColorRGB(0, 0, 0)
    pdf.setFillColorRGB(0, 0, 0)
    pdf.setLineWidth(3.2)
    pdf.rect(
        border_margin,
        border_margin,
        PAGE_WIDTH - 2 * border_margin,
        PAGE_HEIGHT - 2 * border_margin,
        stroke=1,
        fill=0,
    )

    draw_header(
        pdf,
        group,
        content_top,
        header_bottom,
        content_left,
        content_right,
        pkg_asset,
    )

    pdf.setLineWidth(1.15)
    pdf.line(content_left, header_bottom, content_right, header_bottom)

    body_height = header_bottom - content_bottom
    num_items = len(group.items)
    max_slots = max(labels_per_sheet, num_items)
    block_height = body_height / max_slots

    for index, row in enumerate(group.items):
        block_top = header_bottom - index * block_height
        block_bottom = block_top - block_height
        if index > 0:
            pdf.setLineWidth(0.7)
            pdf.line(content_left, block_top, content_right, block_top)
        
        sku_asset = sku_barcode_asset(row.sku_barcode, row.excel_row)
        quantity_asset = code128_asset(row.quantity)
        
        draw_repeated_block(
            pdf,
            row,
            block_top,
            block_bottom,
            content_left,
            content_right,
            sku_asset,
            quantity_asset,
        )

    if show_size_footer:
        pdf.setFont(REGULAR_FONT, 6.2)
        pdf.drawCentredString(PAGE_WIDTH / 2, 12.0, "Size: 4x6 in")


def generate_pdf(
    rows: Iterable[LabelRow],
    output_path: Path,
    labels_per_sheet: int = LABELS_PER_SHEET,
    show_size_footer: bool = SHOW_SIZE_FOOTER,
) -> int:
    if not 1 <= labels_per_sheet <= 8:
        raise LabelError("--labels-per-sheet phai nam trong khoang 1..8")
    if labels_per_sheet > 4:
        logging.warning(
            "Dang in %d block/trang; barcode se thap hon va can test scan truoc khi in hang loat.",
            labels_per_sheet,
        )

    output_path.parent.mkdir(parents=True, exist_ok=True)
    pdf = canvas.Canvas(
        str(output_path),
        pagesize=(PAGE_WIDTH, PAGE_HEIGHT),
        pageCompression=1,
    )
    pdf.setTitle("Packing Labels 4x6")
    pdf.setAuthor("generate_labels.py")
    pdf.setSubject("4x6 inch packing labels generated from Excel")

    # Group rows by pkg_id while preserving order
    groups: list[PackageGroup] = []
    group_map: dict[str, PackageGroup] = {}
    for row in rows:
        if row.pkg_id in group_map:
            group_map[row.pkg_id].items.append(row)
        else:
            group = PackageGroup(
                pkg_id=row.pkg_id,
                from_company=row.from_company,
                from_address=row.from_address,
                po_no=row.po_no,
                items=[row],
            )
            groups.append(group)
            group_map[row.pkg_id] = group

    page_count = 0
    for group in groups:
        # Split group.items into chunks of size labels_per_sheet
        chunks = [group.items[i:i + labels_per_sheet] for i in range(0, len(group.items), labels_per_sheet)]
        for chunk in chunks:
            chunk_group = PackageGroup(
                pkg_id=group.pkg_id,
                from_company=group.from_company,
                from_address=group.from_address,
                po_no=group.po_no,
                items=chunk,
            )
            draw_label_page(pdf, chunk_group, labels_per_sheet, show_size_footer)
            pdf.showPage()
            page_count += 1
    pdf.save()
    return page_count


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Tao PDF tem dong goi 4x6 inch tu file Excel .xlsx."
    )
    parser.add_argument("input", type=Path, help="Duong dan file Excel input.xlsx")
    parser.add_argument("output", type=Path, help="Duong dan file PDF output.pdf")
    parser.add_argument(
        "--sheet",
        help="Ten worksheet can doc; mac dinh dung worksheet dau tien.",
    )
    parser.add_argument(
        "--labels-per-sheet",
        type=int,
        default=LABELS_PER_SHEET,
        help=f"So block lap lai moi trang (mac dinh {LABELS_PER_SHEET}).",
    )
    parser.add_argument(
        "--show-size-footer",
        action="store_true",
        default=SHOW_SIZE_FOOTER,
        help="Hien dong 'Size: 4x6 in' o cuoi trang.",
    )
    parser.add_argument(
        "--log-level",
        choices=("DEBUG", "INFO", "WARNING", "ERROR"),
        default="INFO",
    )
    return parser


def main(argv: Sequence[str] | None = None) -> int:
    args = build_parser().parse_args(argv)
    logging.basicConfig(
        level=getattr(logging, args.log_level),
        format="%(levelname)s: %(message)s",
    )

    try:
        register_readable_fonts()
        rows = read_label_rows(args.input, args.sheet)
        page_count = generate_pdf(
            rows,
            args.output,
            labels_per_sheet=args.labels_per_sheet,
            show_size_footer=args.show_size_footer,
        )
    except LabelError as exc:
        logging.error("%s", exc)
        return 2
    except Exception:
        logging.exception("Khong the tao PDF do loi khong mong doi.")
        return 1

    logging.info("Da tao %d trang tem: %s", page_count, args.output.resolve())
    return 0


if __name__ == "__main__":
    sys.exit(main())
