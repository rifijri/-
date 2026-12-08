from bisect import bisect_left
from contextlib import closing, contextmanager
from copy import copy
from dataclasses import dataclass
from datetime import datetime, timezone
from hashlib import sha256
from io import BytesIO
from itertools import groupby
from pathlib import Path
import os
import re
from tempfile import NamedTemporaryFile
from uuid import uuid4

from filelock import FileLock, Timeout
from openpyxl import load_workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.utils import get_column_letter
from openpyxl.utils.exceptions import InvalidFileException
from zipfile import BadZipFile

from xls_data_extraction_upgraded import HEADERS, MAX_MASTER_ID

MASTER_FILE = "추출 데이터.xlsx"
MASTER_SHEET = "Combined Data"
ID_COLUMN = "MASTER_ID"
ID_PATTERN = re.compile(r"DZ_Q_(\d{5})")
BACKUP_LIMIT = 5
BACKUP_TIME_FORMAT = "%Y%m%dT%H%M%S%fZ"
BACKUP_PATTERN = re.compile(
    r"master_(\d{8}T\d{12}Z)_([0-9a-f]{32})_(register|edit|delete|restore)_(\d+)_(\d+)\.xlsx"
)


class MasterError(Exception):
    pass


@dataclass(frozen=True)
class Snapshot:
    revision: str
    columns: tuple
    rows: dict


@dataclass(frozen=True)
class Backup:
    name: str
    timestamp: datetime
    action: str
    edited: int
    added: int


def _read_bytes(path):
    try:
        return path.read_bytes()
    except FileNotFoundError as error:
        raise MasterError(f"data 폴더에 {MASTER_FILE}을 넣어 주세요.") from error
    except PermissionError as error:
        raise MasterError("마스터 파일을 읽을 수 없습니다. 엑셀에서 닫은 뒤 다시 시도해 주세요.") from error


def _workbook(payload, *, read_only=False):
    try:
        return load_workbook(BytesIO(payload), read_only=read_only)
    except (BadZipFile, InvalidFileException, ValueError) as error:
        raise MasterError("마스터 파일을 열 수 없습니다. 올바른 .xlsx 파일인지 확인해 주세요.") from error


def _snapshot(workbook, payload):
    if MASTER_SHEET not in workbook.sheetnames:
        raise MasterError(f"마스터에 {MASTER_SHEET} 시트가 없습니다.")
    sheet = workbook[MASTER_SHEET]
    columns = list(next(sheet.iter_rows(min_row=1, max_row=1, values_only=True), ()))
    while columns and columns[-1] is None:
        columns.pop()
    missing = set(HEADERS).difference(columns)
    if missing:
        raise MasterError(f"마스터에 필요한 열이 없습니다. {', '.join(sorted(missing))}")
    if any(not isinstance(column, str) or not column.strip() for column in columns) or len(set(columns)) != len(columns):
        raise MasterError("마스터의 열 이름에 빈 값이나 중복이 있습니다.")
    rows = {
        number: tuple(None if value == "" else value for value in row)
        for number, row in enumerate(sheet.iter_rows(min_row=2, max_col=len(columns), values_only=True), start=2)
        if any(value is not None and value != "" for value in row)
    }
    return Snapshot(sha256(payload).hexdigest(), tuple(columns), rows)


def read_master(path):
    payload = _read_bytes(path)
    with closing(_workbook(payload, read_only=True)) as workbook:
        return _snapshot(workbook, payload)


def _write_atomic(path, contents, expected=None):
    temporary_path = None
    try:
        with NamedTemporaryFile(dir=path.parent, suffix=".xlsx", delete=False) as file:
            temporary_path = Path(file.name)
            file.write(contents)
        if expected is not None and _read_bytes(path) != expected:
            raise MasterError("저장 중 마스터 파일이 바뀌었습니다. 다시 불러온 뒤 시도해 주세요.")
        os.replace(temporary_path, path)
    finally:
        if temporary_path is not None:
            temporary_path.unlink(missing_ok=True)


def list_backups(path):
    folder = path.parent / "backups"
    backups = []
    try:
        for entry in sorted(folder.iterdir(), reverse=True):
            match = BACKUP_PATTERN.fullmatch(entry.name)
            if not match or entry.is_symlink() or not entry.is_file():
                continue
            stamp, _, action, edited, added = match.groups()
            try:
                timestamp = datetime.strptime(stamp, BACKUP_TIME_FORMAT).replace(tzinfo=timezone.utc)
            except ValueError:
                continue
            backups.append(Backup(entry.name, timestamp, action, int(edited), int(added)))
    except FileNotFoundError:
        return []
    except OSError as error:
        raise MasterError("백업 폴더를 읽을 수 없습니다. 백업 폴더의 읽기 권한을 확인해 주세요.") from error
    return backups


def _save_with_backup(path, original, replacement, action, edited=0, added=0):
    folder = path.parent / "backups"
    folder.mkdir(exist_ok=True)
    stamp = datetime.now(timezone.utc).strftime(BACKUP_TIME_FORMAT)
    backup = folder / f"master_{stamp}_{uuid4().hex}_{action}_{edited}_{added}.xlsx"
    _write_atomic(backup, original)
    try:
        _write_atomic(path, replacement, expected=original)
    except (OSError, MasterError):
        backup.unlink(missing_ok=True)
        raise

    # Rotation must never turn a committed master write into a failed save.
    try:
        old_backups = list_backups(path)[BACKUP_LIMIT:]
    except MasterError:
        return
    for old_backup in old_backups:
        try:
            (folder / old_backup.name).unlink(missing_ok=True)
        except OSError:
            continue  # A file in use can be removed on the next successful write.


@contextmanager
def _master_lock(path):
    if not path.parent.is_dir():
        raise MasterError(f"data 폴더에 {MASTER_FILE}을 넣어 주세요.")
    lock = FileLock(str(path.with_suffix(".xlsx.lock")), timeout=5)
    try:
        with lock:
            yield
    except Timeout as error:
        raise MasterError("다른 저장 작업이 진행 중입니다. 잠시 후 다시 시도해 주세요.") from error
    except PermissionError as error:
        raise MasterError("마스터에 쓸 수 없습니다. 엑셀에서 파일을 닫고 저장 권한을 확인해 주세요.") from error
    except OSError as error:
        raise MasterError(f"마스터 저장에 실패했습니다. {error}") from error


def _edit_master(path, operation, action, expected_revision=None):
    with _master_lock(path):
        payload = _read_bytes(path)
        with closing(_workbook(payload)) as workbook:
            current = _snapshot(workbook, payload)
            if expected_revision is not None and current.revision != expected_revision:
                raise MasterError("편집 중 마스터 파일이 바뀌었습니다. 마스터를 다시 불러온 뒤 수정해 주세요.")
            edited, added, result = operation(workbook[MASTER_SHEET], current)
            if edited or added:
                output = BytesIO()
                workbook.save(output)
                _save_with_backup(path, payload, output.getvalue(), action, edited, added)
            return result


def restore_backup(path, name):
    with _master_lock(path):
        available = {backup.name for backup in list_backups(path)}
        if name not in available:
            raise MasterError("선택한 백업을 찾을 수 없습니다. 백업 목록을 다시 확인해 주세요.")
        original = _read_bytes(path)
        replacement = (path.parent / "backups" / name).read_bytes()
        if original == replacement:
            raise MasterError("선택한 백업은 현재 마스터와 같은 버전입니다.")
        with closing(_workbook(replacement, read_only=True)) as workbook:
            _snapshot(workbook, replacement)
        _save_with_backup(path, original, replacement, "restore")


def _set_cell(cell, value):
    if isinstance(value, str):
        if len(value) > 32767 or ILLEGAL_CHARACTERS_RE.search(value):
            raise MasterError(f"{cell.coordinate} 셀에 엑셀에 저장할 수 없는 문자 또는 너무 긴 내용이 있습니다.")
        cell.value = value or None
        if value:
            cell.data_type = "s"
    else:
        cell.value = value


def _append_rows(sheet, snapshot, new_rows):
    if not new_rows:
        return
    id_index = snapshot.columns.index(ID_COLUMN)
    used_ids = {str(row[id_index]).strip() for row in snapshot.rows.values()}
    existing_numbers = [
        int(match.group(1))
        for identifier in used_ids
        if (match := ID_PATTERN.fullmatch(identifier))
    ]
    last_id = max(existing_numbers, default=0)
    if last_id + len(new_rows) > MAX_MASTER_ID:
        raise MasterError("MASTER_ID의 최대 번호에 도달했습니다.")

    template_row = next(iter(snapshot.rows), None)
    last_data_row = max(snapshot.rows, default=1)
    for offset, record in enumerate(new_rows, start=1):
        row_number = last_data_row + offset
        for col_number, column in enumerate(snapshot.columns, start=1):
            cell = sheet.cell(row_number, col_number)
            if template_row is not None:
                cell._style = copy(sheet.cell(template_row, col_number)._style)
            value = f"DZ_Q_{last_id + offset:05d}" if column == ID_COLUMN else record.get(column)
            _set_cell(cell, value)
    if sheet.auto_filter.ref:
        sheet.auto_filter.ref = f"A1:{get_column_letter(len(snapshot.columns))}{last_data_row + len(new_rows)}"


def _quote_keys(source_file, quote_no, client):
    source_file, quote_no, client = (str(value or "").strip().casefold() for value in (source_file, quote_no, client))
    if source_file:
        yield (source_file,)
    if quote_no and client:
        yield (quote_no, client)


def _stored_quote_keys(snapshot):
    source, number, client = (snapshot.columns.index(column) for column in ("SOURCE_FILE", "QUOTE_NO", "QUOTE_CLIENT"))
    for row_number, row in snapshot.rows.items():
        yield row_number, tuple(_quote_keys(row[source], row[number], row[client]))


def partition_quotes(snapshot, batches):
    known_keys = {key for _, keys in _stored_quote_keys(snapshot) for key in keys}

    accepted, duplicates = [], []
    for filename, records in batches:
        first = records[0]
        keys = set(_quote_keys(filename, first["QUOTE_NO"], first["QUOTE_CLIENT"]))
        if keys & known_keys:
            duplicates.append(filename)
            continue
        accepted.append((filename, records))
        known_keys.update(keys)
    return accepted, duplicates


def append_quotes(path, batches):
    def update(sheet, snapshot):
        accepted, duplicates = partition_quotes(snapshot, batches)
        rows = [row for _, records in accepted for row in records]
        _append_rows(sheet, snapshot, rows)
        return 0, len(rows), (len(accepted), len(rows), duplicates)

    return _edit_master(path, update, "register")


def save_changes(path, revision, changes, additions):
    def update(sheet, snapshot):
        columns = {column: index for index, column in enumerate(snapshot.columns, start=1)}
        for row_number, values in changes.items():
            if row_number not in snapshot.rows or ID_COLUMN in values:
                raise MasterError("편집한 행을 확인할 수 없습니다. 마스터를 다시 불러와 주세요.")
            for column, value in values.items():
                _set_cell(sheet.cell(row_number, columns[column]), value)
        _append_rows(sheet, snapshot, additions)
        return len(changes), len(additions), None

    _edit_master(path, update, "edit", expected_revision=revision)


def quote_groups(snapshot):
    first_rows = {}
    parents = {}

    def root(row):
        while parents[row] != row:
            parents[row] = parents[parents[row]]
            row = parents[row]
        return row

    # Matching either identifier joins the rows, including links through other rows.
    for number, keys in _stored_quote_keys(snapshot):
        if not keys:
            continue
        parents[number] = number
        for key in keys:
            first = first_rows.setdefault(key, number)
            parents[root(number)] = root(first)

    groups = {}
    for number in parents:
        groups.setdefault(root(number), []).append(number)
    return list(groups.values())


def delete_quote(path, revision, first_row):
    def update(sheet, snapshot):
        rows = next((group for group in quote_groups(snapshot) if group[0] == first_row), None)
        if rows is None:
            raise MasterError("삭제할 견적서를 확인할 수 없습니다. 마스터를 다시 불러와 주세요.")

        removed = sorted(rows)
        dimensions = list(sheet.row_dimensions.items())
        sheet.row_dimensions.clear()
        for number, dimension in dimensions:
            count = bisect_left(removed, number)
            if count < len(removed) and removed[count] == number:
                continue
            dimension.index = number - count
            sheet.row_dimensions[dimension.index] = dimension

        runs = [list(run) for _, run in groupby(enumerate(removed), key=lambda pair: pair[1] - pair[0])]
        for run in reversed(runs):
            sheet.delete_rows(run[0][1], len(run))
        if sheet.auto_filter.ref:
            last = max(snapshot.rows.keys() - set(removed), default=1)
            last -= bisect_left(removed, last)
            sheet.auto_filter.ref = f"A1:{get_column_letter(len(snapshot.columns))}{last}"
        return len(rows), 0, len(rows)

    return _edit_master(path, update, "delete", expected_revision=revision)
