from calendar import monthrange
from dataclasses import dataclass
from datetime import date, datetime, timedelta, timezone
from decimal import Decimal
from difflib import SequenceMatcher
from io import BytesIO
import json
import os
from pathlib import Path
import re
from tempfile import NamedTemporaryFile
from unicodedata import east_asian_width, normalize
from xml.etree import ElementTree as ET
from zipfile import BadZipFile, ZipFile

from filelock import FileLock, Timeout
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
import streamlit as st

from master_excel import MASTER_FILE, MasterError, read_master


TEMPLATE_NAME = "견적서 템플릿_(주)더존이엔티.xlsx"
SEQUENCE_NAME = "quote_sequence.json"
KST = timezone(timedelta(hours=9))
NUMBER_PATTERN = re.compile(r"(?:NO\s*\.\s*)?(\d{4})-(\d+)(?:-\d+)?", re.IGNORECASE)
DECIMAL_PATTERN = re.compile(r"(?:\d+|\d{1,3}(?:,\d{3})+)(?:\.\d+)?|\.\d+")
DETAIL_COLUMNS = "ABCDEFG"
FRONT_START = 17
TOTAL_ROW = 29
FIRST_NOTE_ROW = 31
FRONT_CAPACITY = TOTAL_ROW - FRONT_START - 2
CONTINUATION_SHEET = "더존-을"
VAT_RATE = Decimal("0.10")
CLIENT_FIELD = "QUOTE_CLIENT"
ITEM_FIELDS = ("품명", "규격", "단위", "수량", "단가")
XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
SHEET_NS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
HEADER_FIELDS = {"A9": "품명", "A11": "견적유효기간", "A12": "결재조건", "A13": "참조"}


@dataclass(frozen=True)
class QuoteHeader:
    client: str
    quote_date: date
    include_day: bool
    subject: str = ""
    validity: str = ""
    payment: str = ""
    reference: str = ""
    email: str = ""

    @property
    def date_text(self):
        if not self.include_day:
            return f"{self.quote_date:%Y-%m}"
        return f"{self.quote_date:%Y}년  {self.quote_date:%m}월  {self.quote_date:%d}일"


@dataclass(frozen=True)
class Item:
    name: str
    spec: str
    unit: str
    quantity: Decimal
    price: Decimal
    details: tuple[str, ...] = ()


@dataclass(frozen=True)
class Formula:
    expression: str
    value: Decimal


def checked_text(value):
    if len(value) > 32767 or ILLEGAL_CHARACTERS_RE.search(value):
        raise ValueError("엑셀에 저장할 수 없는 문자나 너무 긴 텍스트가 있습니다.")
    return value


def as_decimal(value, label, *, positive=False):
    text = (value or "").strip()
    if len(text) > 40 or not DECIMAL_PATTERN.fullmatch(text):
        raise ValueError(f"{label}에 숫자를 입력해 주세요.")
    number = Decimal(text.replace(",", ""))
    if number and (number.adjusted() < -15 or number.adjusted() > 14
                   or len(number.normalize().as_tuple().digits) > 15):
        raise ValueError(f"{label}에 입력한 숫자의 자릿수가 너무 큽니다.")
    if positive and number == 0:
        raise ValueError(f"{label}는 0보다 커야 합니다.")
    return number


def _sheet_data(archive, name):
    source = archive.read(name)
    start = source.index(b"<sheetData>")
    end = source.index(b"</sheetData>", start) + len(b"</sheetData>")
    data = ET.fromstring(source[start:end])
    rows = {int(row.attrib["r"]): row for row in data}
    cells = {cell.attrib["r"]: cell for row in data for cell in row}
    return source, start, end, data, rows, cells


def _set_cell(cell, value, style=None):
    cell.attrib.pop("t", None)
    for child in list(cell):
        cell.remove(child)
    if style is not None:
        cell.set("s", style)
    if isinstance(value, Formula):
        ET.SubElement(cell, "f").text = value.expression
        ET.SubElement(cell, "v").text = format(value.value, "f")
    elif isinstance(value, str) and value:
        cell.set("t", "inlineStr")
        inline = ET.SubElement(cell, "is")
        ET.SubElement(inline, "t", {"xml:space": "preserve"}).text = checked_text(value)
    elif value is not None and value != "":
        ET.SubElement(cell, "v").text = format(value, "f") if isinstance(value, Decimal) else str(value)


def _write_row(cells, row_number, values, styles):
    for letter, value, style in zip(DETAIL_COLUMNS, values, styles, strict=True):
        _set_cell(cells[f"{letter}{row_number}"], value, style)


def _build_sheet(sheet):
    source, start, end, data, _, _ = sheet
    return source[:start] + ET.tostring(data, encoding="utf-8") + source[end:]


def _korean_amount(amount):
    digits = "영일이삼사오육칠팔구"
    small_units = ("", "십", "백", "천")
    group_units = ("", "만", "억", "조", "경", "해", "자", "양", "구", "간")
    number = int(amount)
    groups = []
    while number:
        number, block = divmod(number, 10000)
        words = []
        for position, numeral in enumerate(reversed(str(block))):
            digit = int(numeral)
            if digit:
                word = "" if digit == 1 and position else digits[digit]
                words.append(word + small_units[position])
        groups.append("".join(reversed(words)) + group_units[len(groups)] if words else "")
    return "".join(reversed(groups)) or digits[0]


def _fill_header(archive, cells, quote_no, header):
    prefix = "" if re.match(r"(?i)^no\s*\.", quote_no) else "NO."
    _set_cell(cells["A2"], f"     {prefix}{quote_no}")
    recipient = header.client if header.client.endswith("귀하") else f"{header.client} 귀하"
    _set_cell(cells["B5"], recipient)
    _set_cell(cells["F5"], header.date_text)

    strings = ET.fromstring(archive.read("xl/sharedStrings.xml"))
    prefixes = {}
    for address, value in zip(HEADER_FIELDS, (header.subject, header.validity, header.payment, header.reference), strict=True):
        cell = cells[address]
        template_string = strings[int(cell.findtext("v"))]
        prefix = "".join(node.text or "" for node in template_string.iter(f"{SHEET_NS}t"))
        prefixes[address] = prefix
        _set_cell(cell, prefix + value)
    indent = sum(2 if east_asian_width(char) in {"W", "F"} else 1 for char in prefixes["A13"])
    _set_cell(cells["A14"], " " * indent + header.email if header.email else None)
    _set_cell(cells["B14"], None)


def build_workbook(template, quote_no, header, items, notes=()):
    if not items:
        raise ValueError("품목을 한 개 이상 입력해 주세요.")
    output = BytesIO()
    with ZipFile(template) as original:
        main_name = "xl/worksheets/sheet1.xml"
        extra_name = "xl/worksheets/sheet2.xml"
        main = _sheet_data(original, main_name)
        _, _, _, _, _, front_cells = main
        item_styles = [front_cells[f"{col}17"].get("s") for col in DETAIL_COLUMNS]
        subtotal_styles = [front_cells[f"{col}21"].get("s") for col in DETAIL_COLUMNS]
        vat_styles = [front_cells[f"{col}22"].get("s") for col in DETAIL_COLUMNS]
        blank_styles = [front_cells[f"{col}23"].get("s") for col in DETAIL_COLUMNS]

        _fill_header(original, front_cells, quote_no, header)
        for index, text in enumerate(notes, 1):
            cell = front_cells.get(f"B{FIRST_NOTE_ROW + index - 1}")
            if cell is None:
                raise ValueError("비고가 템플릿에 들어갈 수 있는 행 수를 넘었습니다.")
            _set_cell(cell, f"{index}. {text}", front_cells[f"B{FIRST_NOTE_ROW}"].get("s"))
        for row in range(FRONT_START, TOTAL_ROW):
            _write_row(front_cells, row, (None,) * 7, blank_styles)

        front_count = 0
        split = 0
        for item in items:
            proposed_count = front_count + 1 + len(item.details)
            if proposed_count > FRONT_CAPACITY:
                break
            front_count = proposed_count
            split += 1

        extra = _sheet_data(original, extra_name) if split < len(items) else None
        if extra and 3 + sum(1 + len(item.details) for item in items[split:]) > max(extra[4]):
            raise ValueError("품목과 상세 행이 템플릿의 연속 시트에 들어갈 수 있는 범위를 넘었습니다.")

        amount = Decimal("0")
        sections = [(front_cells, FRONT_START, items[:split])]
        if extra:
            sections.append((extra[5], 2, items[split:]))
        item_number = 0
        for cells, start, section in sections:
            row = start
            for item in section:
                item_number += 1
                line_amount = item.quantity * item.price
                amount += line_amount
                _write_row(cells, row, (
                    item_number, item.name, item.spec, item.unit, item.quantity, item.price,
                    Formula(f"E{row}*F{row}", line_amount),
                ), item_styles)
                row += 1
                for detail in item.details:
                    line = detail if detail.startswith("-") else f"- {detail}"
                    _write_row(cells, row, (None, line, None, None, None, None, None), item_styles)
                    row += 1
            if extra and cells is extra[5]:
                for line_number in range(start, row + 2):
                    extra[4][line_number].set("ht", main[4][FRONT_START].attrib["ht"])

        subtotal_row = row
        vat_row = subtotal_row + 1
        vat = amount * VAT_RATE
        subtotal_ranges = [f"G{start}:G{subtotal_row - 1}"]
        if extra and front_count:
            subtotal_ranges.insert(0, f"'더존-갑'!G{FRONT_START}:G{FRONT_START + front_count - 1}")
        range_arg = ",".join(subtotal_ranges)
        _write_row(cells, subtotal_row, (
            None, "소          계", None, None, None, None, Formula(f"SUM({range_arg})", amount),
        ), subtotal_styles)
        _write_row(cells, vat_row, (
            None, "부 가 가 치 세", None, "%", 10, None, Formula(f"G{subtotal_row}*E{vat_row}/100", vat),
        ), vat_styles)
        total_reference = f"'{CONTINUATION_SHEET}'!" if extra else ""
        _set_cell(front_cells[f"G{TOTAL_ROW}"], Formula(
            f"SUM({total_reference}G{subtotal_row}:G{vat_row})", amount + vat,
        ))
        amount_cell = front_cells["A10"]
        amount_cell.set("t", "str")

        formula = amount_cell.find("f")
        if formula is not None and formula.text:
            formula.text = formula.text.replace(
                '"  금  액 : "',
                '"\u00a0\u00a0금  액 : "',
                1,
            )
        
        cache = amount_cell.find("v")
        if cache is None:
            cache = ET.SubElement(amount_cell, "v")
        cache.text = f"\u00a0\u00a0금  액 : {_korean_amount(amount + vat)}원 整"

        # Preserve the template drawings, images and print settings verbatim.
        updated = {main_name: _build_sheet(main)}
        if extra:
            updated[extra_name] = _build_sheet(extra)
        with ZipFile(output, "w") as exported:
            for member in original.infolist():
                data = updated[member.filename] if member.filename in updated else original.read(member)
                exported.writestr(member, data)
    return output.getvalue()


def read_history(data_dir):
    snapshot = read_master(data_dir / MASTER_FILE)
    return [dict(zip(snapshot.columns, row, strict=True)) for row in snapshot.rows.values()]


def _highest_number(history, year):
    numbers = []
    for row in history:
        match = NUMBER_PATTERN.fullmatch(str(row["QUOTE_NO"] or "").strip())
        if match and int(match[1]) == year:
            numbers.append(int(match[2]))
    return max(numbers, default=0)


def _read_sequence(path):
    try:
        state = json.loads(path.read_text(encoding="utf-8"))
    except FileNotFoundError:
        return {}
    except (UnicodeError, ValueError) as error:
        raise ValueError("견적번호 기록이 손상되었습니다. data/quote_sequence.json 파일을 확인해 주세요.") from error
    if not isinstance(state, dict) or any(
        not re.fullmatch(r"\d{4}", year) or type(number) is not int or number < 0
        for year, number in state.items()
    ):
        raise ValueError("견적번호 기록의 형식이 잘못되었습니다. data/quote_sequence.json 파일을 확인해 주세요.")
    return state


def generate_quote(data_dir, header, items, notes=()):
    sequence_path = data_dir / SEQUENCE_NAME
    template = data_dir / TEMPLATE_NAME
    with FileLock(str(sequence_path.with_suffix(".json.lock")), timeout=10):
        state = _read_sequence(sequence_path)
        year = str(header.quote_date.year)
        number = max(state.get(year, 0), _highest_number(read_history(data_dir), header.quote_date.year)) + 1
        quote_no = f"{year}-{number:03d}"
        contents = build_workbook(template, quote_no, header, items, notes)

        state[year] = number
        temporary = None
        try:
            with NamedTemporaryFile(mode="w", encoding="utf-8", dir=data_dir, delete=False) as file:
                temporary = Path(file.name)
                json.dump(state, file, indent=2)
            os.replace(temporary, sequence_path)
        finally:
            if temporary is not None:
                temporary.unlink(missing_ok=True)
    return quote_no, contents


def _search_key(value):
    return "".join(normalize("NFKC", str(value or "")).split()).casefold()


def _option_text(value):
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return "" if value is None else str(value).strip()


def _suggestions(history, field):
    return list(dict.fromkeys(text for row in history if (text := _option_text(row[field]))))


def _similar_items(history, item):
    key = _search_key(item)
    if not key:
        return []
    exact = [row for row in history if _search_key(row["품명"]) == key]
    if exact:
        return exact
    scored = []
    for row in history:
        name = _search_key(row["품명"])
        if name:
            score = SequenceMatcher(None, key, name).ratio()
            if key in name or name in key or score >= 0.7:
                scored.append((score, row))
    return [row for _, row in sorted(scored, key=lambda match: match[0], reverse=True)]


def _select(container, label, history, field, key):
    return container.selectbox(
        label, _suggestions(history, field), index=None, accept_new_options=True,
        placeholder="직접 입력 또는 과거 값 선택", key=key,
    )


def _read_item_inputs(history, index):
    prefix = f"quote_create_{index}"
    with st.container(border=True):
        st.markdown(f"**품목 {index}**")
        name_col, spec_col, unit_col, quantity_col, price_col = st.columns([3, 2, 1, 1, 1])
        name = _select(name_col, "품명", history, "품명", f"{prefix}_name")
        matches = _similar_items(history, name)
        spec = _select(spec_col, "규격", matches, "규격", f"{prefix}_spec")
        if spec:
            matches = [row for row in matches if _search_key(row["규격"]) == _search_key(spec)]
        unit = _select(unit_col, "단위", matches, "단위", f"{prefix}_unit")
        if unit:
            matches = [row for row in matches if _search_key(row["단위"]) == _search_key(unit)]
        quantity = _select(quantity_col, "수량", matches, "수량", f"{prefix}_quantity")
        price = _select(price_col, "단가", matches, "단가", f"{prefix}_price")
        detail = ""
        if st.checkbox("상세 추가", key=f"{prefix}_add_detail"):
            detail = st.text_area("상세 (한 줄에 한 항목)", key=f"{prefix}_detail")
    return name, spec, unit, quantity, price, detail


def _validate_items(inputs):
    items = []
    for index, (name, spec, unit, quantity, price, detail) in enumerate(inputs, start=1):
        if not any((name, spec, unit, quantity, price, detail)):
            continue
        if not name or not name.strip():
            raise ValueError(f"품목 {index}의 품명을 입력해 주세요.")
        items.append(Item(
            checked_text(name.strip()),
            checked_text((spec or "").strip()),
            checked_text((unit or "").strip()),
            as_decimal(quantity, f"품목 {index} 수량", positive=True),
            as_decimal(price, f"품목 {index} 단가"),
            tuple(checked_text(line.strip()) for line in detail.splitlines() if line.strip()),
        ))
    if not items:
        raise ValueError("품목을 한 개 이상 입력해 주세요.")
    return items


def _read_header(history):
    client = _select(st, "거래처", history, CLIENT_FIELD, "quote_create_client")
    today = datetime.now(KST).date()
    year_col, month_col, day_col = st.columns(3)
    year = year_col.number_input("견적 연도", min_value=1900, max_value=9999, value=today.year, step=1)
    month = month_col.selectbox("견적 월", range(1, 13), index=today.month - 1)
    day = day_col.selectbox(
        "견적 일 (선택)", range(1, monthrange(year, month)[1] + 1),
        index=None, placeholder="생략", key=f"quote_create_day_{year}_{month}",
    )
    subject = st.text_input("견적서 품명", key="quote_create_subject")
    validity_col, payment_col = st.columns(2)
    validity = validity_col.text_input("견적유효기간", key="quote_create_validity")
    payment = payment_col.text_input("결재조건", key="quote_create_payment")
    reference_col, email_col = st.columns(2)
    reference = reference_col.text_input("참조", key="quote_create_reference")
    email = email_col.text_input("이메일", key="quote_create_email")
    return QuoteHeader(
        (client or "").strip(), date(year, month, day or 1), day is not None, subject.strip(),
        validity.strip(), payment.strip(), reference.strip(), email.strip(),
    )


def _read_notes():
    st.subheader("비고")
    count = st.session_state.get("quote_create_note_count", 1)
    notes = [st.text_input(f"비고 {index}", key=f"quote_create_note_{index}")
             for index in range(1, count + 1)]
    add, remove, _ = st.columns([1, 1, 6])
    if add.button("비고 추가"):
        st.session_state["quote_create_note_count"] = count + 1
        st.rerun()
    if remove.button("마지막 비고 삭제", disabled=count == 1):
        st.session_state["quote_create_note_count"] = count - 1
        st.rerun()
    return tuple(note.strip() for note in notes if note.strip())


def render(data_dir):
    st.title("견적 작성")
    if not (data_dir / TEMPLATE_NAME).is_file():
        st.error(f"data 폴더에 {TEMPLATE_NAME} 파일을 넣어 주세요.")
        return
    try:
        history = read_history(data_dir)
    except MasterError as error:
        st.error(str(error))
        return
    history.sort(key=lambda row: str(row["QUOTE_DATE"] or ""), reverse=True)

    header = _read_header(history)
    amount_field = st.empty()
    count = st.session_state.get("quote_create_item_count", 1)
    inputs = [_read_item_inputs(history, index) for index in range(1, count + 1)]

    add, remove, _ = st.columns([1, 1, 6])
    if add.button("품목 추가"):
        st.session_state["quote_create_item_count"] = count + 1
        st.rerun()
    if remove.button("마지막 품목 삭제", disabled=count == 1):
        st.session_state["quote_create_item_count"] = count - 1
        st.rerun()
    
    error_message = None

    quote_no = st.text_input("견적번호", key="quote_create_number").strip()
    
    try:
        items = _validate_items(inputs)
        subtotal = sum(item.quantity * item.price for item in items)
        amount = f"{(subtotal + subtotal * VAT_RATE).normalize():,f}"
    except ValueError as error:
        items = []
        amount = ""
        error_message = str(error)
    amount_field.text_input("금액 (자동 계산)", value=amount, disabled=True)
    notes = _read_notes()

    draft = (quote_no, header, tuple(inputs), notes)
    generated = st.session_state.get("quote_create_generated")
    matches_draft = generated is not None and generated[0] == draft
    if st.button("견적서 생성", type="primary", disabled=matches_draft):
        try:
            if not quote_no:
                raise ValueError("견적번호를 입력해 주세요.")
            checked_text(quote_no)

            if not header.client:
                raise ValueError("거래처를 입력해 주세요.")
            if error_message:
                raise ValueError(error_message)

            contents = build_workbook(
                data_dir / TEMPLATE_NAME,
                quote_no,
                header,
                items,
                notes,
            )
        except (BadZipFile, ET.ParseError, KeyError):
            st.error("템플릿의 시트나 셀 구성이 맞지 않습니다. 첨부된 원본 템플릿인지 확인해 주세요.")
            return
        except (MasterError, OSError, ValueError) as error:
            st.error(str(error))
            return

        generated = (draft, quote_no, contents)
        st.session_state["quote_create_generated"] = generated
        st.rerun()

    if matches_draft:
        _, quote_no, contents = generated
        st.success(f"견적번호 {quote_no} · {header.date_text}")

        filename_number = re.sub(
            r'[<>:"/\\|?*\x00-\x1f]',
            "_",
            quote_no,
        ).rstrip(" .") or "견적번호"

        st.download_button(
            "견적서 XLSX 다운로드",
            contents,
            file_name=f"견적서_{filename_number}.xlsx",
            mime=XLSX_MIME,
            on_click="ignore",
        )
