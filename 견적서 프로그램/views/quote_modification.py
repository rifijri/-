from datetime import date, datetime, timedelta, timezone
from decimal import Decimal, InvalidOperation
from hashlib import sha256
import re

import pandas as pd
import streamlit as st

from master_excel import (
    BACKUP_LIMIT, ID_COLUMN, MASTER_FILE, MasterError, delete_quote, list_backups,
    quote_groups, read_master, restore_backup, save_changes,
)
from views.price_history import filter_quote_rows

NUMERIC_FIELDS = {"수량", "단가"}
GROUPED_NUMBER = re.compile(r"[+-]?\d{1,3}(?:,\d{3})+(?:\.\d+)?")
KST = timezone(timedelta(hours=9))
EDITOR_SNAPSHOT = "quote_edit_snapshot"
EDITOR_VERSION = "quote_editor_version"


def display_value(value):
    if value is None:
        return ""
    if isinstance(value, (date, datetime)):
        return value.isoformat()
    return str(value)


def edited_value(column, value):
    if not value.strip():
        return None
    if column not in NUMERIC_FIELDS:
        return value

    text = value.strip()
    if GROUPED_NUMBER.fullmatch(text):
        text = text.replace(",", "")
    try:
        number = Decimal(text)
    except InvalidOperation:
        return value
    # Excel stores at most 15 significant digits for numeric cells.
    if not number.is_finite() or len(number.as_tuple().digits) > 15 or not -307 <= number.adjusted() <= 14:
        return value
    return int(number) if number == number.to_integral_value() else float(number)


def collect_changes(snapshot, edited, row_numbers=None):
    columns = snapshot.columns
    id_index = columns.index(ID_COLUMN)
    changes, additions = {}, []
    next_rows = edited.fillna("").itertuples(index=False, name=None)
    if row_numbers is None:
        row_numbers = snapshot.rows
    for row_number in row_numbers:
        original = snapshot.rows[row_number]
        row = next(next_rows, None)
        if row is None or row[id_index] != display_value(original[id_index]):
            raise MasterError("기존 행을 확인할 수 없습니다. 마스터를 다시 불러와 주세요.")
        changed = {
            column: edited_value(column, value)
            for column, value, before in zip(columns, row, original, strict=True)
            if column != ID_COLUMN and value != display_value(before)
        }
        if changed:
            changes[row_number] = changed
    for row in next_rows:
        record = {
            column: edited_value(column, value)
            for column, value in zip(columns, row, strict=True)
            if column != ID_COLUMN
        }
        if all(value is None for value in record.values()):
            continue
        if not record.get("품명") or record.get("단가") is None:
            raise MasterError("추가하는 행에는 품명과 단가를 입력해 주세요.")
        additions.append(record)
    return changes, additions


def _reset_editor():
    st.session_state.pop(EDITOR_SNAPSHOT, None)
    st.session_state[EDITOR_VERSION] = st.session_state.get(EDITOR_VERSION, 0) + 1


def _finish_edit(notice):
    st.session_state["quote_edit_notice"] = notice
    _reset_editor()
    st.rerun()


def _backup_label(backup):
    when = backup.timestamp.astimezone(KST).strftime("%Y-%m-%d %H:%M:%S")
    action = {"edit": "수정 전", "register": "등록 전", "delete": "삭제 전", "restore": "복원 전"}[backup.action]
    counts = []
    if backup.edited:
        change = "삭제" if backup.action == "delete" else "수정"
        counts.append(f"{backup.edited:,}행 {change}")
    if backup.added:
        counts.append(f"{backup.added:,}행 추가")
    return " · ".join([when, action, *counts])


def _render_backups(master, editor_version):
    with st.expander("최근 백업 및 복원"):
        try:
            backups = list_backups(master)
        except MasterError as error:
            st.error(str(error))
            return
        if not backups:
            st.info("저장하면 저장 직전의 마스터가 여기에 표시됩니다.")
            return
        if len(backups) > BACKUP_LIMIT:
            st.warning("일부 오래된 백업을 삭제하지 못했습니다. 열려 있는 백업 파일을 닫으면 다음 저장 때 정리됩니다.")
        labels = {backup.name: _backup_label(backup) for backup in backups[:BACKUP_LIMIT]}
        selected = st.selectbox(
            "복원할 버전 (한국 시간)", list(labels), index=None,
            format_func=labels.__getitem__, key=f"quote_backup_{editor_version}",
        )
        if selected is None:
            return
        confirmed = st.checkbox(
            "선택한 백업 이후의 변경이 되돌아갑니다. 복원하시겠습니까?",
            key=f"quote_restore_confirm_{editor_version}_{selected}",
        )
        if not st.button("선택한 버전으로 복원", disabled=not confirmed):
            return
        try:
            restore_backup(master, selected)
        except MasterError as error:
            st.error(str(error))
            return
        _finish_edit("선택한 백업으로 복원했습니다. 복원 직전 버전도 백업했습니다.")


def _render_editor(master, snapshot, data, editor_version):
    st.subheader("마스터 검색 및 필터")
    visible = filter_quote_rows(
        data, key="quote_edit_filter", client_column="QUOTE_CLIENT", date_column="QUOTE_DATE",
    )
    st.caption(f"표시 {len(visible):,}행 / 전체 {len(data):,}행")
    if visible.empty and not data.empty:
        st.info("검색 조건에 맞는 행이 없습니다.")
        return

    row_numbers = list(visible.index)
    editor_key = f"quote_editor_{editor_version}"
    if len(row_numbers) != len(data):
        row_key = sha256(repr(row_numbers).encode()).hexdigest()[:16]
        editor_key = f"{editor_key}_{row_key}"
    with st.form("quote_edit_form"):
        edited = st.data_editor(
            visible.reset_index(drop=True), hide_index=True, width="stretch",
            num_rows="add", disabled=[ID_COLUMN], key=editor_key,
        )
        submitted = st.form_submit_button("마스터에 저장", type="primary")

    if not submitted:
        return
    try:
        changes, additions = collect_changes(snapshot, edited, row_numbers)
        if not changes and not additions:
            st.info("저장할 변경 사항이 없습니다.")
            return
        save_changes(master, snapshot.revision, changes, additions)
    except MasterError as error:
        st.error(str(error))
        return
    _finish_edit(f"기존 {len(changes)}행 수정, 새 {len(additions)}행 추가했습니다.")


@st.dialog("견적서 단위 삭제", width="large", on_dismiss="rerun")
def _render_delete_quote(master, snapshot, data):
    query = st.text_input("견적번호 또는 원본 파일명 검색").strip().casefold()
    if not query:
        return

    # Use the full master table even when the editor is filtered.
    matches = (
        data["QUOTE_NO"].str.casefold().str.contains(query, regex=False)
        | data["SOURCE_FILE"].str.casefold().str.contains(query, regex=False)
    )
    matching_rows = set(data.index[matches])
    groups = {}
    labels = {}
    for rows in quote_groups(snapshot):
        if matching_rows.isdisjoint(rows):
            continue
        first = rows[0]
        groups[first] = rows
        fields = [
            ", ".join(dict.fromkeys(value for value in data.loc[rows, column].str.strip() if value))
            for column in ("QUOTE_NO", "QUOTE_CLIENT", "SOURCE_FILE")
        ]
        labels[first] = " · ".join([*(field for field in fields if field), f"{len(rows):,}행"])

    if not groups:
        st.info("검색 조건에 맞는 견적서가 없습니다.")
        return
    st.caption(f"검색 결과 {len(groups):,}건")
    selected = st.selectbox("삭제할 견적서", list(groups), index=None, format_func=labels.__getitem__)
    if selected is None:
        return
    rows = groups[selected]
    st.dataframe(data.loc[rows], hide_index=True, width="stretch")
    confirmed = st.checkbox(
        f"위 견적서의 {len(rows):,}행을 모두 삭제합니다.",
        key=f"quote_delete_confirm_{snapshot.revision}_{selected}",
    )
    if not st.button("선택한 견적서 삭제", disabled=not confirmed, type="primary"):
        return
    try:
        count = delete_quote(master, snapshot.revision, selected)
    except MasterError as error:
        st.error(str(error))
        return
    _finish_edit(f"견적서 1건({count:,}행)을 삭제했습니다. 삭제 전 버전을 백업했습니다.")


@st.dialog("품명 직접 입력하기", width="large", on_dismiss="rerun")
def _render_add_item(master, snapshot):
    with st.form("quote_manual_item_form"):
        name = st.text_input("품명 (필수)")
        left, right = st.columns(2)
        inputs = {
            "품명": name,
            "규격": left.text_input("규격"),
            "단위": right.text_input("단위"),
            "수량": left.text_input("수량"),
            "단가": right.text_input("단가"),
            "QUOTE_NO": left.text_input("견적번호"),
            "QUOTE_CLIENT": right.text_input("거래처"),
            "QUOTE_DATE": left.text_input("견적일", placeholder="YYYY-MM 또는 YYYY-MM-DD"),
            "SOURCE_FILE": right.text_input("원본 파일명"),
            "상세": st.text_area("상세"),
        }
        submitted = st.form_submit_button("품명 저장", type="primary")

    if not submitted:
        return
    if not name.strip():
        st.error("품명을 입력해 주세요.")
        return
    record = {column: edited_value(column, value.strip()) for column, value in inputs.items()}
    try:
        save_changes(master, snapshot.revision, {}, [record])
    except MasterError as error:
        st.error(str(error))
        return
    _finish_edit("품목 1행을 마스터에 추가했습니다.")


def render(data_dir):
    st.title("견적 수정")
    master = data_dir / MASTER_FILE
    if notice := st.session_state.pop("quote_edit_notice", None):
        st.success(notice)

    if st.button("마스터 다시 불러오기"):
        _reset_editor()
    editor_version = st.session_state.get(EDITOR_VERSION, 0)
    _render_backups(master, editor_version)
    if EDITOR_SNAPSHOT not in st.session_state:
        try:
            st.session_state[EDITOR_SNAPSHOT] = read_master(master)
        except MasterError as error:
            st.error(str(error))
            return
    snapshot = st.session_state[EDITOR_SNAPSHOT]
    data = pd.DataFrame(
        [[display_value(value) for value in row] for row in snapshot.rows.values()],
        index=list(snapshot.rows), columns=snapshot.columns, dtype="string",
    )
    _render_editor(master, snapshot, data, editor_version)

    st.divider()
    delete, add = st.columns(2)
    if delete.button("견적서 단위 삭제", disabled=data.empty):
        _render_delete_quote(master, snapshot, data)
    if add.button("품명 직접 입력하기"):
        _render_add_item(master, snapshot)
