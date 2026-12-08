"""Extract quotation items from mixed Excel files and combine into one XLSX.

Requirements:
    pip install python-calamine xlsxwriter

Rules:
    - Inspect Excel rows 17..50, inclusive (or start at row 18 when row 17
      contains '자재비').
    - A non-child row becomes a product only when B (name) and F (price)
      are populated; otherwise skip it and keep scanning.
    - A B value starting with '-' is a detail line attached to the immediately
      preceding accepted product, allowing consecutive detail lines.
    - Merge all details into one '상세' cell separated by newlines.
    - Sort products by column B and generate MASTER_IDs in output order.
"""

from pathlib import Path
from datetime import datetime, date, timedelta
import math
import re
import unicodedata

from python_calamine import CalamineWorkbook
import xlsxwriter


# ==========================================
# CONFIGURATION
# ==========================================

INPUT_DIR = Path(
    r"C:\Users\KB-01\Desktop\Automation\견적서_(주)더존이엔티"
)
OUTPUT_FILE = INPUT_DIR / "combined_extracted.xlsx"

SUPPORTED_EXTENSIONS = {".xls", ".xlsx", ".xlsm", ".xlsb"}
MAX_EXCEL_ROW = 50
MAX_MASTER_ID = 99999

HEADERS = [
    "MASTER_ID", "품명", "규격", "단위", "수량", "단가",
    "SOURCE_FILE", "QUOTE_NO", "QUOTE_CLIENT", "QUOTE_DATE", "상세"
]


# ==========================================
# HELPER FUNCTIONS
# ==========================================

def cell_text(value):
    return "" if value is None else str(value).strip()


def normalize_text(value):
    text = unicodedata.normalize("NFKC", cell_text(value))
    text = re.sub(r"[\s\u200b-\u200d\u2060\ufeff]+", "", text)
    return text.casefold()


def get_six_columns(row):
    return (list(row[:6]) + [None] * 6)[:6]


def get_cell(data, row_idx, col_idx):
    if row_idx >= len(data) or col_idx >= len(data[row_idx]):
        return None
    return data[row_idx][col_idx]


def is_child_row(row):
    text = unicodedata.normalize("NFKC", cell_text(row[1]))
    return text.lstrip().startswith("-")


def has_price(value):
    """Treat zero as a valid price; None, whitespace, and NaN as missing."""
    if value is None:
        return False
    if isinstance(value, float) and not math.isfinite(value):
        return False
    return cell_text(value) != ""


def format_date(value):
    text = str(value).strip()

    match = re.search(r"(\d{4})년\s*(\d{1,2})월\s*(\d{1,2})?\s*일", text)

    if match:
        year, month, day = match.groups()

        if day:
            return f"{year}-{int(month):02d}-{int(day):02d}"
        else:
            return f"{year}-{int(month):02d}"

    return text


def excel_value(value):
    if value is None:
        return ""
    if isinstance(value, (datetime, date)):
        return value.isoformat()
    if isinstance(value, float) and not math.isfinite(value):
        return str(value)
    return value if isinstance(value, (str, int, float, bool)) else str(value)


# ==========================================
# EXTRACT PRODUCTS & ATTACH CHILD DETAILS
# ==========================================

def extract_rows(file_path):
    workbook = CalamineWorkbook.from_path(str(file_path))
    sheet = workbook.get_sheet_by_index(0)
    data = sheet.to_python(skip_empty_area=False)

    metadata = {
        "QUOTE_NO": cell_text(get_cell(data, 1, 0)),       # A2
        "QUOTE_CLIENT": re.sub(r"\s*귀하\s*$", "",cell_text(get_cell(data, 4, 1))).strip(),   # B5
        "QUOTE_DATE": format_date(get_cell(data, 4, 5)),   # F5
    }

    if len(data) < 17:
        print("  SKIPPED: fewer than 17 rows")
        return [], metadata

    start_index = 16  # Excel row 17
    if any("자재비" in normalize_text(cell) for cell in get_six_columns(data[16])):
        start_index = 17

    products = []
    current_parent = None
    skipped_no_price = 0
    orphan_details = 0

    # Python indices 16..49 correspond to Excel rows 17..50.
    for row_idx in range(start_index, min(len(data), MAX_EXCEL_ROW)):
        row = get_six_columns(data[row_idx])
        product_name = cell_text(row[1])

        if is_child_row(row):
            if current_parent is None:
                orphan_details += 1
                print(f"  WARNING: detail without parent at row {row_idx + 1}: {product_name}")
                continue
            current_parent["details"].append(product_name)
            continue

        # A non-child row with no unit price is skipped, not a stopping condition.
        # Reset the parent so later detail lines are not attached to the wrong item.
        if not has_price(row[5]) or not product_name:
            current_parent = None
            skipped_no_price += 1
            continue

        current_parent = {
            "row": row,
            "details": [],
            "source_file": file_path.name,
            "quote_no": metadata["QUOTE_NO"],
            "quote_client": metadata["QUOTE_CLIENT"],
            "quote_date": metadata["QUOTE_DATE"],
        }
        products.append(current_parent)

    print(
        f"  Products: {len(products)}, skipped non-product rows: {skipped_no_price}, "
        f"unattached details: {orphan_details}"
    )
    return products, metadata


# ==========================================
# WRITE COMBINED XLSX
# ==========================================

def write_excel(sorted_records):
    if len(sorted_records) > MAX_MASTER_ID:
        raise ValueError(
            f"Too many products: {len(sorted_records):,}. "
            f"MASTER_ID supports up to {MAX_MASTER_ID:,} records."
        )

    with xlsxwriter.Workbook(str(OUTPUT_FILE), {"constant_memory": True}) as workbook:
        ws = workbook.add_worksheet("Combined Data")

        header_fmt = workbook.add_format({
            "bold": True, "bg_color": "#D9EAF7", "border": 1,
            "align": "center", "valign": "vcenter"
        })
        details_fmt = workbook.add_format({"text_wrap": True, "valign": "top"})

        for col, header in enumerate(HEADERS):
            ws.write_string(0, col, header, header_fmt)
        ws.set_row(0, 24)
        ws.freeze_panes(1, 0)

        widths = [19, 38, 25, 12, 14, 18, 42, 18, 38, 17, 55]
        for col, width in enumerate(widths):
            ws.set_column(col, col, width)

        for index, record in enumerate(sorted_records, start=1):
            row = record["row"]
            details_text = "\n".join(record["details"])
            values = [
                f"DZ_Q_{index:05d}",   # Generate after sorting
                *[excel_value(v) for v in row[1:6]],
                record["source_file"],
                record["quote_no"],
                record["quote_client"],
                record["quote_date"],
                details_text,
            ]
            for col, value in enumerate(values):
                if col == 10:
                    ws.write_string(index, col, value, details_fmt)
                elif isinstance(value, bool):
                    ws.write_boolean(index, col, value)
                elif isinstance(value, (int, float)) and math.isfinite(value):
                    ws.write_number(index, col, value)
                elif value is not None:
                    # Avoid interpreting text beginning with '=' as a formula.
                    ws.write_string(index, col, str(value))

            if record["details"]:
                # Make multiple details readable in one wrapped cell.
                ws.set_row(index, min(18 * len(record["details"]) + 8, 150))

        if sorted_records:
            ws.autofilter(0, 0, len(sorted_records), len(HEADERS) - 1)

    print(f"\nSaved Excel file: {OUTPUT_FILE}")


# ==========================================
# MAIN
# ==========================================

def main():
    files = sorted(
        (
            path for path in INPUT_DIR.iterdir()
            if path.is_file()
            and path.suffix.lower() in SUPPORTED_EXTENSIONS
            and not path.name.startswith("~$")
            and path.name.lower() != OUTPUT_FILE.name.lower()
        ),
        key=lambda path: path.name.casefold(),
    )
    print(f"Found {len(files)} Excel files.\n")

    all_records = []
    successful_files = 0

    for file_path in files:
        print(f"Processing: {file_path.name}")
        try:
            products, metadata = extract_rows(file_path)
        except Exception as exc:
            print(f"  ERROR: {exc}\n")
            continue

        if not products:
            print("  No priced products found.\n")
            continue

        # 견적서별로 추출한 품목을 원본 행 순서대로 붙입니다.
        all_records.extend(products)
        successful_files += 1
        print(f"  QUOTE_NO: {metadata['QUOTE_NO']}")
        print(f"  QUOTE_CLIENT: {metadata['QUOTE_CLIENT']}")
        print(f"  QUOTE_DATE: {metadata['QUOTE_DATE']}\n")

    write_excel(all_records)

    print("=" * 45)
    print("EXTRACTION COMPLETED")
    print(f"Files scanned: {len(files)}")
    print(f"Files with priced products: {successful_files}")
    print(f"Total product rows: {len(all_records)}")
    print("Range: Excel rows 17-50")
    print("Order: grouped by quotation file, original item row order")
    print("Details: merged into column K")
    print(f"Output: {OUTPUT_FILE}")
    print("=" * 45)


if __name__ == "__main__":
    main()
