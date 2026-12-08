from pathlib import Path, PureWindowsPath
from tempfile import TemporaryDirectory

import pandas as pd
import streamlit as st

from master_excel import ID_COLUMN, MASTER_FILE, MasterError, append_quotes, partition_quotes, read_master
from xls_data_extraction_upgraded import HEADERS, SUPPORTED_EXTENSIONS, excel_value, extract_rows


def extract_upload(filename, content):
    name = PureWindowsPath(filename).name
    if not name or Path(name).suffix.lower() not in SUPPORTED_EXTENSIONS:
        raise ValueError("지원하는 견적 엑셀 형식이 아닙니다.")
    with TemporaryDirectory() as folder:
        source = Path(folder) / name
        source.write_bytes(content)
        products, _ = extract_rows(source)

    records = []
    for product in products:
        values = [
            *[excel_value(value) for value in product["row"][1:6]],
            name,
            product["quote_no"],
            product["quote_client"],
            product["quote_date"],
            "\n".join(product["details"]),
        ]
        records.append(dict(zip(HEADERS[1:], values, strict=True)))
    return name, records


def render(data_dir):
    st.title("견적 등록")
    notice = st.session_state.pop("quote_register_notice", None)
    if notice:
        st.success(notice)

    master = data_dir / MASTER_FILE
    try:
        snapshot = read_master(master)
    except MasterError as error:
        st.error(str(error))
        return

    revision = st.session_state.get("quote_upload_version", 0)
    uploads = st.file_uploader(
        "견적 엑셀 업로드",
        type=sorted(extension.lstrip(".") for extension in SUPPORTED_EXTENSIONS),
        accept_multiple_files=True,
        key=f"quote_upload_{revision}",
    )
    if not uploads:
        return

    batches = []
    for upload in uploads:
        try:
            name, records = extract_upload(upload.name, upload.getvalue())
        except Exception as error:
            st.warning(f"{upload.name} 파일을 읽지 못했습니다. {error}")
            continue
        if not records:
            st.warning(f"{name}에서 품명과 단가가 있는 견적 품목을 찾지 못했습니다.")
            continue
        batches.append((name, records))

    accepted, duplicates = partition_quotes(snapshot, batches)
    for filename in duplicates:
        st.warning(f"이미 등록된 견적이거나 업로드 목록에 중복된 파일입니다. {filename}")
    if not accepted:
        return

    columns = [column for column in snapshot.columns if column != ID_COLUMN]
    preview = pd.DataFrame(
        [record for _, records in accepted for record in records], columns=columns
    )

    for column in ("수량", "단가"):
        preview[column] = preview[column].map(
            lambda value: str(int(value))
            if isinstance(value, float) and value.is_integer()
            else value
        )

    preview = preview.fillna("").astype(str)
    st.subheader("등록 미리보기")
    st.dataframe(preview, hide_index=True, width="stretch")
    if not st.button("마스터에 추가", type="primary"):
        return
    try:
        file_count, row_count, newly_skipped = append_quotes(master, accepted)
    except MasterError as error:
        st.error(str(error))
        return
    if not row_count:
        st.warning("선택한 견적이 이미 등록되어 추가할 행이 없습니다.")
        return

    message = f"견적 파일 {file_count}개에서 품목 {row_count}행을 추가했습니다."
    if newly_skipped:
        message += f" 저장 전에 등록된 중복 파일 {len(newly_skipped)}개는 건너뛰었습니다."
    st.session_state["quote_register_notice"] = message
    st.session_state["quote_upload_version"] = revision + 1
    st.rerun()
