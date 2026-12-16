from datetime import date
import gspread
import pandas as pd
import streamlit as st
from google.oauth2.service_account import Credentials

st.set_page_config(page_title="ES300h 정비·관리 로그", layout="wide")

SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive",
]

CATEGORIES = ["동력·엔진", "하이브리드·전장", "제동·주행·하부", "공조·시야·소모품"]

DEFAULT_ITEMS = [
    ["ENG_OIL", "동력·엔진", "엔진오일 & 오일필터", 5000, 6, 0, "2026-03-01", "실사용 기준 설정"],
    ["AIR_CLEANER", "동력·엔진", "에어클리너(흡기 필터)", 20000, 24, 0, "2026-03-01", ""],
    ["COOLANT_CHK", "동력·엔진", "냉각수(엔진/인버터) 점검", 10000, 12, 0, "2026-03-01", ""],
    ["HV_INTAKE", "하이브리드·전장", "하이브리드 배터리 냉각 흡입구/필터 청소", 10000, 12, 0, "2026-03-01", "실내 통풍구 먼지 확인"],
    ["AUX_BAT", "하이브리드·전장", "12V 보조배터리 상태 점검", 10000, 12, 0, "2026-03-01", ""],
    ["ELEC_WARN", "하이브리드·전장", "경고등·전장·램프 점검", 10000, 12, 0, "2026-03-01", ""],
    ["TIRE_ROT", "제동·주행·하부", "타이어 위치 교환 및 공기압·마모 점검", 10000, 12, 0, "2026-03-01", "TPWS 초기화 병행"],
    ["BRAKE_CHK", "제동·주행·하부", "브레이크 패드 및 브레이크액 점검", 10000, 12, 0, "2026-03-01", "회생제동 병행 차량"],
    ["UNDERBODY", "제동·주행·하부", "하부·서스펜션·차체 점검", 10000, 12, 0, "2026-03-01", ""],
    ["CABIN_FLT", "공조·시야·소모품", "캐빈 에어컨 필터", 15000, 12, 0, "2026-03-01", ""],
    ["WIPER_BLD", "공조·시야·소모품", "와이퍼 블레이드", 10000, 12, 0, "2026-03-01", ""],
    ["WASHER_FLD", "공조·시야·소모품", "워셔액 보충", 5000, 6, 0, "2026-03-01", ""],
]

ITEM_HEADERS = [
    "item_id",
    "category",
    "item_name",
    "interval_km",
    "interval_months",
    "last_km",
    "last_date",
    "note",
]

HISTORY_HEADERS = [
    "log_id",
    "date",
    "odometer_km",
    "category",
    "item_name",
    "action_type",
    "cost",
    "memo",
]


def fmt_km(val) -> str:
    try:
        return f"{int(val):,} km"
    except (ValueError, TypeError):
        return "0 km"


def fmt_won(val) -> str:
    try:
        return f"{int(val):,}원"
    except (ValueError, TypeError):
        return "0원"


@st.cache_resource
def get_spreadsheet():
    creds = Credentials.from_service_account_info(
        st.secrets["gcp_service_account"], scopes=SCOPES
    )
    client = gspread.authorize(creds)

    sheets_cfg = st.secrets.get("sheets", {})
    target = sheets_cfg.get("spreadsheet_id") or sheets_cfg.get("spreadsheet")
    if not target:
        raise KeyError("st.secrets['sheets'] 안에 'spreadsheet' 또는 'spreadsheet_id'가 없습니다.")

    if str(target).startswith("http"):
        return client.open_by_url(target)
    return client.open_by_key(target)


def ensure_sheet(sh, title: str, headers: list[str], seed_rows: list[list] | None = None):
    try:
        ws = sh.worksheet(title)
    except gspread.WorksheetNotFound:
        ws = sh.add_worksheet(title=title, rows=200, cols=max(10, len(headers)))
        ws.append_row(headers)
        if seed_rows:
            ws.append_rows(seed_rows)
    values = ws.get_all_values()
    if not values:
        ws.append_row(headers)
        if seed_rows:
            ws.append_rows(seed_rows)
    return ws


def load_data():
    sh = get_spreadsheet()
    ws_items = ensure_sheet(sh, "items", ITEM_HEADERS, DEFAULT_ITEMS)
    ws_hist = ensure_sheet(sh, "history", HISTORY_HEADERS, None)

    items_df = pd.DataFrame(ws_items.get_all_records())
    hist_df = pd.DataFrame(ws_hist.get_all_records())

    if items_df.empty:
        items_df = pd.DataFrame(DEFAULT_ITEMS, columns=ITEM_HEADERS)

    for col in ["interval_km", "interval_months", "last_km"]:
        items_df[col] = pd.to_numeric(items_df[col], errors="coerce").fillna(0).astype(int)

    if not hist_df.empty:
        hist_df["odometer_km"] = pd.to_numeric(hist_df["odometer_km"], errors="coerce").fillna(0).astype(int)
        hist_df["cost"] = pd.to_numeric(hist_df["cost"], errors="coerce").fillna(0).astype(int)

    return ws_items, ws_hist, items_df, hist_df


def build_status_df(items_df: pd.DataFrame, current_km: int) -> pd.DataFrame:
    rows = []
    for _, r in items_df.iterrows():
        interval = int(r["interval_km"])
        last_km = int(r["last_km"])
        elapsed = max(0, current_km - last_km)
        remaining = interval - elapsed if interval > 0 else 999999

        if interval <= 0:
            status = "기준 미설정"
        elif remaining < 0:
            status = "초과"
        elif remaining <= 500:
            status = "임박"
        else:
            status = "양호"

        rows.append(
            {
                "카테고리": r["category"],
                "항목": r["item_name"],
                "상태": status,
                "기준_km_num": interval,
                "마지막_km_num": last_km,
                "경과_km_num": elapsed,
                "남은_km_num": remaining,
                "기준(km)": fmt_km(interval),
                "마지막(km)": fmt_km(last_km),
                "경과(km)": fmt_km(elapsed),
                "남은/초과(km)": f"+{abs(remaining):,} km 초과" if remaining < 0 else fmt_km(remaining),
                "마지막 일자": r["last_date"],
                "메모": r["note"],
            }
        )
    df = pd.DataFrame(rows)
    priority = {"초과": 0, "임박": 1, "양호": 2, "기준 미설정": 3}
    df["_ord"] = df["상태"].map(priority)
    df = df.sort_values(["_ord", "남은_km_num"]).drop(columns=["_ord"])
    return df


st.title("2026 렉서스 ES300h 정비·관리 대시보드")

try:
    ws_items, ws_hist, items_df, hist_df = load_data()
except Exception as e:
    st.error(f"Google Sheets 연결을 확인해 주세요: {e}")
    st.stop()

max_hist_km = int(hist_df["odometer_km"].max()) if not hist_df.empty else 0
max_last_km = int(items_df["last_km"].max()) if not items_df.empty else 0
default_current_km = max(max_hist_km, max_last_km, 0)

c_top1, c_top2 = st.columns([1, 2])
with c_top1:
    current_km = st.number_input(
        "현재 누적 주행거리(km)",
        min_value=0,
        max_value=999999,
        value=default_current_km,
        step=50,
    )
with c_top2:
    cat_filter = st.multiselect(
        "카테고리 필터",
        options=CATEGORIES,
        default=CATEGORIES,
    )

status_df = build_status_df(items_df, int(current_km))
if cat_filter:
    status_df = status_df[status_df["카테고리"].isin(cat_filter)]

over_cnt = int((status_df["상태"] == "초과").sum())
soon_cnt = int((status_df["상태"] == "임박").sum())
ok_cnt = int((status_df["상태"] == "양호").sum())

m1, m2, m3, m4 = st.columns(4)
m1.metric("현재 누적거리", fmt_km(current_km))
m2.metric("점검·교체 초과", f"{over_cnt}개")
m3.metric("교체·점검 임박(≤500km)", f"{soon_cnt}개")
m4.metric("양호", f"{ok_cnt}개")

tab1, tab2, tab3 = st.tabs(["상태 대시보드", "정비·점검 이력 기록", "항목별 기준 관리"])

with tab1:
    view_mode = st.radio(
        "보기 방식",
        ["카드형(추천)", "표형"],
        horizontal=True,
    )

    if view_mode == "표형":
        show_cols = [
            "카테고리",
            "항목",
            "상태",
            "기준(km)",
            "마지막(km)",
            "경과(km)",
            "남은/초과(km)",
            "마지막 일자",
            "메모",
        ]
        st.dataframe(status_df[show_cols], use_container_width=True, hide_index=True)
    else:
        for cat in CATEGORIES:
            sub = status_df[status_df["카테고리"] == cat]
            if sub.empty:
                continue
            st.markdown(f"### {cat}")
            for _, row in sub.iterrows():
                interval = int(row["기준_km_num"])
                elapsed = int(row["경과_km_num"])
                remaining = int(row["남은_km_num"])
                status = row["상태"]

                if status == "초과":
                    badge = "🔴 초과"
                    ratio = 1.0
                elif status == "임박":
                    badge = "🟠 임박"
                    ratio = min(1.0, elapsed / interval) if interval > 0 else 0.0
                elif status == "양호":
                    badge = "🟢 양호"
                    ratio = max(0.0, min(1.0, elapsed / interval)) if interval > 0 else 0.0
                else:
                    badge = "⚪ 기준 미설정"
                    ratio = 0.0

                with st.container(border=True):
                    c1, c2, c3 = st.columns([3, 2, 2])
                    with c1:
                        st.markdown(f"**{row['항목']}**")
                        st.caption(
                            f"마지막: {row['마지막(km)']} ({row['마지막 일자']}) | 기준: {row['기준(km)']}"
                        )
                    with c2:
                        st.markdown(f"**{badge}**")
                        st.caption(f"잔여/초과: {row['남은/초과(km)']}")
                    with c3:
                        st.progress(ratio, text=f"경과 {elapsed:,} / {interval:,} km")

with tab2:
    st.subheader("새 정비·점검 기록 추가 (다중 선택 가능)")
    item_map = {f"[{r['category']}] {r['item_name']}": r for _, r in items_df.iterrows()}

    with st.form("add_history_form", clear_on_submit=True):
        selected_labels = st.multiselect(
            "항목 선택 (여러 개 동시 선택 가능)",
            options=list(item_map.keys()),
            placeholder="예: [동력·엔진] 엔진오일 & 오일필터, [공조·시야·소모품] 워셔액 보충",
        )

        f1, f2, f3 = st.columns(3)
        with f1:
            log_date = st.date_input("작업 일자", value=date.today())
            action_type = st.selectbox("구분", ["교체", "점검", "보충", "청소"])
        with f2:
            log_km = st.number_input("작업 시점 누적 km", min_value=0, value=int(current_km), step=10)
            cost = st.number_input("총 비용(원, 첫 항목에 대표 기록)", min_value=0, value=0, step=1000)
        with f3:
            update_baseline = st.checkbox("선택한 항목들의 마지막 정비 km·일자도 함께 갱신", value=True)
            memo = st.text_input("공통 메모 (예: 정기점검 겸 오일 교체·워셔액 보충)")

        submitted = st.form_submit_button("선택 항목 일괄 저장")

        if submitted:
            if not selected_labels:
                st.warning("최소 1개 이상의 항목을 선택해 주세요.")
            else:
                base_ts = pd.Timestamp.now().strftime("%Y%m%d%H%M%S")
                new_rows = []
                for idx, label in enumerate(selected_labels):
                    target = item_map[label]
                    log_id = f"LOG_{base_ts}_{idx + 1}"
                    row_cost = int(cost) if idx == 0 else 0
                    new_rows.append(
                        [
                            log_id,
                            log_date.isoformat(),
                            int(log_km),
                            target["category"],
                            target["item_name"],
                            action_type,
                            row_cost,
                            memo.strip(),
                        ]
                    )
                    if update_baseline:
                        mask = items_df["item_id"] == target["item_id"]
                        items_df.loc[mask, "last_km"] = int(log_km)
                        items_df.loc[mask, "last_date"] = log_date.isoformat()

                ws_hist.append_rows(new_rows)

                if update_baseline:
                    ws_items.clear()
                    ws_items.append_row(ITEM_HEADERS)
                    ws_items.append_rows(items_df[ITEM_HEADERS].values.tolist())

                st.cache_resource.clear()
                st.success(f"{len(selected_labels)}개 항목의 정비 이력이 한 번에 저장되었습니다.")
                st.rerun()

    st.divider()
    st.subheader("카테고리별 누적 이력 보기 (킬로수 콤마 표기)")

    if hist_df.empty:
        st.info("아직 누적된 정비 이력이 없습니다.")
    else:
        cat_tabs = st.tabs(["전체"] + CATEGORIES)
        for c_tab, c_name in zip(cat_tabs, ["전체"] + CATEGORIES):
            with c_tab:
                sub_hist = (
                    hist_df.copy()
                    if c_name == "전체"
                    else hist_df[hist_df["category"] == c_name].copy()
                )
                if sub_hist.empty:
                    st.caption("해당 카테고리의 기록이 없습니다.")
                else:
                    sub_hist = sub_hist.sort_values(by=["date", "odometer_km", "log_id"], ascending=[False, False, False])
                    pretty_df = pd.DataFrame(
                        {
                            "일자": sub_hist["date"],
                            "누적거리": sub_hist["odometer_km"].map(fmt_km),
                            "카테고리": sub_hist["category"],
                            "항목": sub_hist["item_name"],
                            "구분": sub_hist["action_type"],
                            "비용": sub_hist["cost"].map(fmt_won),
                            "메모": sub_hist["memo"],
                        }
                    )
                    st.dataframe(pretty_df, use_container_width=True, hide_index=True)

    st.divider()
    st.subheader("이력 수정 및 행 삭제")
    if not hist_df.empty:
        editable_hist = (
            hist_df[HISTORY_HEADERS]
            .sort_values(by=["date", "log_id"], ascending=False)
            .reset_index(drop=True)
        )

        edited_hist = st.data_editor(
            editable_hist,
            use_container_width=True,
            hide_index=True,
            num_rows="dynamic",
            key="history_editor",
            column_config={
                "log_id": st.column_config.TextColumn("기록 ID", disabled=True),
                "date": st.column_config.TextColumn("작업 일자 (YYYY-MM-DD)"),
                "odometer_km": st.column_config.NumberColumn("누적 km", min_value=0, step=10),
                "category": st.column_config.SelectboxColumn("카테고리", options=CATEGORIES),
                "item_name": st.column_config.TextColumn("항목명"),
                "action_type": st.column_config.SelectboxColumn(
                    "구분",
                    options=["교체", "점검", "보충", "청소"],
                ),
                "cost": st.column_config.NumberColumn("비용(원)", min_value=0, step=1000),
                "memo": st.column_config.TextColumn("메모"),
            },
        )

        sync_baseline = st.checkbox(
            "저장 후 각 항목의 '마지막 정비 km·일자'를 남은 이력 기준으로 자동 동기화",
            value=False,
        )

        if st.button("이력 변경사항 저장"):
            cleaned_hist = edited_hist.dropna(subset=["item_name"]).copy()
            cleaned_hist["item_name"] = cleaned_hist["item_name"].astype(str).str.strip()
            cleaned_hist = cleaned_hist[cleaned_hist["item_name"] != ""]
            cleaned_hist["odometer_km"] = (
                pd.to_numeric(cleaned_hist["odometer_km"], errors="coerce").fillna(0).astype(int)
            )
            cleaned_hist["cost"] = (
                pd.to_numeric(cleaned_hist["cost"], errors="coerce").fillna(0).astype(int)
            )
            cleaned_hist["log_id"] = cleaned_hist["log_id"].fillna("").astype(str)
            missing_id = cleaned_hist["log_id"] == ""
            if missing_id.any():
                cleaned_hist.loc[missing_id, "log_id"] = [
                    f"LOG_{pd.Timestamp.now().strftime('%Y%m%d%H%M%S')}_{i}"
                    for i in range(missing_id.sum())
                ]

            ws_hist.clear()
            ws_hist.append_row(HISTORY_HEADERS)
            if not cleaned_hist.empty:
                ws_hist.append_rows(cleaned_hist[HISTORY_HEADERS].values.tolist())

            if sync_baseline and not cleaned_hist.empty:
                updated_items = items_df.copy()
                for idx, item_row in updated_items.iterrows():
                    matched = cleaned_hist[cleaned_hist["item_name"] == item_row["item_name"]]
                    if not matched.empty:
                        latest_row = matched.sort_values(
                            by=["odometer_km", "date"], ascending=[False, False]
                        ).iloc[0]
                        updated_items.at[idx, "last_km"] = int(latest_row["odometer_km"])
                        updated_items.at[idx, "last_date"] = str(latest_row["date"])
                ws_items.clear()
                ws_items.append_row(ITEM_HEADERS)
                ws_items.append_rows(updated_items[ITEM_HEADERS].values.tolist())

            st.cache_resource.clear()
            st.success("정비 이력 변경사항이 Google Sheets에 저장되었습니다.")
            st.rerun()

with tab3:
    st.subheader("항목별 주기(km) 및 마지막 기록 편집")
    edited_df = st.data_editor(
        items_df[ITEM_HEADERS],
        use_container_width=True,
        hide_index=True,
        num_rows="dynamic",
        column_config={
            "item_id": st.column_config.TextColumn("ID"),
            "category": st.column_config.SelectboxColumn("카테고리", options=CATEGORIES),
            "item_name": st.column_config.TextColumn("항목명"),
            "interval_km": st.column_config.NumberColumn("기준 주기(km)", min_value=0, step=500),
            "interval_months": st.column_config.NumberColumn("기준(개월)", min_value=0, step=1),
            "last_km": st.column_config.NumberColumn("마지막(km)", min_value=0, step=100),
            "last_date": st.column_config.TextColumn("마지막 일자"),
            "note": st.column_config.TextColumn("메모"),
        },
    )
    if st.button("기준 설정 저장"):
        clean_df = edited_df.dropna(subset=["item_name"]).copy()
        for col in ["interval_km", "interval_months", "last_km"]:
            clean_df[col] = pd.to_numeric(clean_df[col], errors="coerce").fillna(0).astype(int)
        ws_items.clear()
        ws_items.append_row(ITEM_HEADERS)
        ws_items.append_rows(clean_df[ITEM_HEADERS].values.tolist())
        st.cache_resource.clear()
        st.success("항목 기준이 Google Sheets에 반영되었습니다.")
        st.rerun()
