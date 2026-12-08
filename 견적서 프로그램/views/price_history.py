from html import escape
from zipfile import BadZipFile

import pandas as pd
import streamlit as st

SOURCE_FILE = "추출 데이터.xlsx"
SOURCE_SHEET = "Combined Data"
SOURCE_COLUMNS = {
    "QUOTE_DATE": "견적일",
    "품명": "품명",
    "규격": "규격",
    "단위": "단위",
    "단가": "단가",
    "QUOTE_CLIENT": "거래처",
}
RESULT_COLUMNS = ["견적일", "품명", "규격", "단가/단위", "거래처"]


def render_results(result):
    headers = []
    for column in RESULT_COLUMNS:
        direction = ' aria-sort="descending"' if column == "견적일" else ""
        headers.append(f'<th scope="col"{direction}><button type="button">{column}</button></th>')

    body = []
    for day, item, spec, price_unit, customer, detail, price in result[
        [*RESULT_COLUMNS, "상세", "단가"]
    ].itertuples(index=False, name=None):
        item = escape(str(item))
        if detail:
            item = (
                f'<details><summary>{item}<span class="detail-button">상세</span></summary>'
                f'<div class="item-detail">{escape(detail)}</div></details>'
            )
        body.append(
            f"<tr><td>{escape(str(day))}</td><td>{item}</td><td>{escape(str(spec))}</td>"
            f'<td data-price="{escape(str(price))}">{escape(str(price_unit))}</td>'
            f"<td>{escape(str(customer))}</td></tr>"
        )

    st.html(
        """
        <style>
        #quote-results { max-height: 28rem; overflow: auto; border: 1px solid #8884; border-radius: .5rem; }
        #quote-results table { width: 100%; border-collapse: separate; border-spacing: 0; font-size: .875rem; }
        #quote-results th, #quote-results td { padding: .45rem .65rem; text-align: left;
            vertical-align: top; border-bottom: 1px solid #8884; }
        #quote-results th { position: sticky; top: 0;
            background: var(--st-secondary-background-color, Canvas); }
        #quote-results th button { border: 0; padding: 0; background: transparent; color: inherit;
            font: inherit; font-weight: 600; cursor: pointer; }
        #quote-results th[aria-sort="ascending"] button::after { content: ' ▲'; }
        #quote-results th[aria-sort="descending"] button::after { content: ' ▼'; }
        #quote-results summary { display: block; cursor: pointer; }
        #quote-results .detail-button { display: inline-block; margin-left: .45rem;
            padding: .05rem .45rem; border: 1px solid #87a7d3; border-radius: .3rem;
            background: #e6efff; color: #173b6c; font-size: .75rem; font-weight: 600; }
        #quote-results summary:hover .detail-button, #quote-results details[open] .detail-button {
            background: #d0e2ff; }
        #quote-results .item-detail { margin-top: .4rem; white-space: pre-wrap; overflow-wrap: anywhere; }
        </style>
        """
        + f'<div id="quote-results"><table><thead><tr>{"".join(headers)}</tr></thead>'
        + f'<tbody>{"".join(body)}</tbody></table></div>'
        + """
        <script>
        (() => {
            const table = document.querySelector('#quote-results table');
            const headings = Array.from(table.querySelectorAll('th'));
            const body = table.tBodies[0];
            const collator = new Intl.Collator('ko', { numeric: true });
            headings.forEach((heading, column) => {
                heading.querySelector('button').onclick = () => {
                    const direction = heading.getAttribute('aria-sort') === 'ascending' ? -1 : 1;
                    const rows = Array.from(body.rows).sort((a, b) => {
                        const left = a.cells[column];
                        const right = b.cells[column];
                        const leftValue = left.querySelector('summary')?.firstChild.textContent ?? left.textContent;
                        const rightValue = right.querySelector('summary')?.firstChild.textContent ?? right.textContent;
                        const priceDifference = Number(left.dataset.price) - Number(right.dataset.price);
                        return direction * (column === 3 && Number.isFinite(priceDifference)
                            ? priceDifference : collator.compare(leftValue, rightValue));
                    });
                    body.append(...rows);
                    headings.forEach(cell => cell.removeAttribute('aria-sort'));
                    heading.setAttribute('aria-sort', direction === 1 ? 'ascending' : 'descending');
                };
            });
        })();
        </script>
        """,
        unsafe_allow_javascript=True,
    )


def filter_quote_rows(rows, *, key, client_column="거래처", date_column="견적일"):
    details = rows["상세"].str.strip() if "상세" in rows.columns else pd.Series("", index=rows.index)
    has_details = details.ne("").any()
    keyword = st.text_input("키워드", placeholder="품명, 규격 또는 상세 검색", key=f"{key}_keyword")
    item_col, spec_col, client_col, month_col = st.columns(4)
    item = item_col.selectbox(
        "품명", sorted(rows["품명"].unique()), index=None, placeholder="전체", key=f"{key}_item",
    )
    if item is not None:
        rows = rows[rows["품명"] == item]
    specs = sorted(value for value in rows["규격"].unique() if value)
    spec = spec_col.selectbox("규격", specs, index=None, placeholder="전체", key=f"{key}_spec")
    if spec is not None:
        rows = rows[rows["규격"] == spec]

    clients = sorted(value for value in rows[client_column].unique() if value)
    customer = client_col.selectbox(
        "거래처", clients, index=None, placeholder="전체", key=f"{key}_client",
    )
    if customer is not None:
        rows = rows[rows[client_column] == customer]

    months = rows[date_column].str.extract(r"^(\d{4}-\d{2})(?:-\d{2})?$", expand=False)
    month = month_col.selectbox(
        "견적월", sorted(months.dropna().unique(), reverse=True),
        index=None, placeholder="전체", key=f"{key}_month",
    )
    if month is not None:
        rows = rows[months == month]

    details = details.loc[rows.index]
    search_text = (rows["품명"] + " " + rows["규격"] + " " + details).str.casefold()
    matches = pd.Series(True, index=rows.index)
    for word in keyword.casefold().split():
        matches &= search_text.str.contains(word, regex=False)
    if has_details and st.checkbox("상세 있는 품목만 보기", key=f"{key}_details_only"):
        matches &= details.ne("")
    return rows.loc[matches]


def render(data_dir):
    st.title("과거 단가 이력 조회")
    try:
        rows = pd.read_excel(
            data_dir / SOURCE_FILE,
            sheet_name=SOURCE_SHEET,
            engine="openpyxl",
            dtype={column: str for column in (*SOURCE_COLUMNS, "상세") if column != "단가"},
            keep_default_na=False,
        )
    except FileNotFoundError:
        st.error(f"app.py 옆 data 폴더에 {SOURCE_FILE}을 넣어 주세요.")
        return
    except ValueError:
        st.error(f"{SOURCE_FILE}에서 '{SOURCE_SHEET}' 시트를 확인해 주세요.")
        return
    except (OSError, BadZipFile):
        st.error(f"{SOURCE_FILE}을 열 수 없습니다. 읽기 권한과 파일 상태를 확인해 주세요.")
        return

    missing = set(SOURCE_COLUMNS).difference(rows.columns)
    if missing:
        st.error(f"엑셀에 필요한 열이 없습니다. {', '.join(sorted(missing))}")
        return
    if rows.empty:
        st.info("엑셀에 견적 이력이 없습니다.")
        return

    rows = rows.rename(columns=SOURCE_COLUMNS)
    if "상세" not in rows.columns:
        rows["상세"] = ""
    rows["상세"] = rows["상세"].str.strip()
    result = filter_quote_rows(rows, key="quote_history").sort_values("견적일", ascending=False, kind="stable")

    if result.empty:
        st.info("검색 조건에 맞는 견적이 없습니다.")
        return

    prices = result["단가"].map(
        lambda price: f"{price:,}".removesuffix(".0")
        if isinstance(price, (int, float)) else str(price).strip()
    )
    units = result["단위"].str.strip()
    result["단가/단위"] = (prices + "/" + units).str.strip("/")
    st.caption(f"검색 결과 {len(result):,}행")
    render_results(result)
