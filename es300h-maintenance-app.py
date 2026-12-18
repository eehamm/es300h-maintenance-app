from datetime import date, datetime
from io import BytesIO

import gspread
import pandas as pd
import streamlit as st
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.shared import Pt
from google.oauth2.service_account import Credentials

st.set_page_config(page_title="차량 관리앱", page_icon="🚗", layout="wide")

SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive",
]
DEFAULT_CATEGORIES = ["엔진·구동 계통", "하이브리드 계통", "제동·주행 계통", "공조·시야·전장 계통"]
NEW_CAT = "➕ 새 카테고리 만들기"
ACTIONS = ["교체", "점검", "보충", "청소"]

DEFAULT_ITEMS = [
    ["ENG_01", "엔진·구동 계통", "엔진오일 및 오일필터", 10000, 12, 0, "2026-03-01", ""],
    ["ENG_02", "엔진·구동 계통", "엔진 에어클리너", 40000, 48, 0, "2026-03-01", ""],
    ["ENG_03", "엔진·구동 계통", "점화플러그", 100000, 0, 0, "2026-03-01", ""],
    ["ENG_04", "엔진·구동 계통", "엔진 냉각수", 160000, 0, 0, "2026-03-01", "최초 교환 기준"],
    ["ENG_05", "엔진·구동 계통", "엔진 냉각수 이후 교환", 80000, 0, 0, "2026-03-01", ""],
    ["ENG_06", "엔진·구동 계통", "인버터 냉각수", 0, 0, 0, "2026-03-01", "제조사 확인"],
    ["ENG_07", "엔진·구동 계통", "하이브리드 트랜스액슬 오일", 0, 0, 0, "2026-03-01", "상태 점검"],
    ["ENG_08", "엔진·구동 계통", "연료 필터", 80000, 96, 0, "2026-03-01", "* 표시 항목 (조건 확인)"],
    ["ENG_09", "엔진·구동 계통", "연료 계통 및 호스", 10000, 12, 0, "2026-03-01", ""],
    ["ENG_10", "엔진·구동 계통", "배기 파이프 및 머플러", 10000, 12, 0, "2026-03-01", ""],
    ["HEV_01", "하이브리드 계통", "고전압 배터리 냉각 흡입구", 0, 0, 0, "2026-03-01", "주기: 정기 점검 / 관리: 막힘 확인"],
    ["HEV_02", "하이브리드 계통", "배터리 냉각 필터", 0, 0, 0, "2026-03-01", "주기: 오염 상태 / 관리: 청소"],
    ["HEV_03", "하이브리드 계통", "배터리 냉각 팬", 0, 0, 0, "2026-03-01", "주기: 정기 점검 / 관리: 오염 및 작동 확인"],
    ["HEV_04", "하이브리드 계통", "하이브리드 시스템 진단", 0, 12, 0, "2026-03-01", "12개월 권장 / 관리: 진단기 검사"],
    ["HEV_05", "하이브리드 계통", "인버터 냉각 계통", 10000, 12, 0, "2026-03-01", "관리: 누수·수위 확인"],
    ["HEV_06", "하이브리드 계통", "고전압 배선", 0, 0, 0, "2026-03-01", "주기: 정기 점검 / 관리: 공식 센터 점검"],
    ["HEV_07", "하이브리드 계통", "12V 보조배터리", 0, 12, 0, "2026-03-01", "관리: 성능 검사"],
    ["BRK_01", "제동·주행 계통", "타이어 공기압", 0, 1, 0, "2026-03-01", "월 1회 / 관리: 점검"],
    ["BRK_02", "제동·주행 계통", "타이어 위치 교환", 10000, 0, 0, "2026-03-01", "관리: 교환"],
    ["BRK_03", "제동·주행 계통", "타이어 마모 및 손상", 10000, 12, 0, "2026-03-01", "관리: 점검"],
    ["BRK_04", "제동·주행 계통", "브레이크 패드", 10000, 12, 0, "2026-03-01", "관리: 점검"],
    ["BRK_05", "제동·주행 계통", "브레이크 디스크", 10000, 12, 0, "2026-03-01", "관리: 점검"],
    ["BRK_06", "제동·주행 계통", "브레이크액", 40000, 24, 0, "2026-03-01", "관리: 교환"],
    ["BRK_07", "제동·주행 계통", "브레이크 호스·배관", 10000, 12, 0, "2026-03-01", "관리: 점검"],
    ["BRK_08", "제동·주행 계통", "주차 브레이크", 10000, 12, 0, "2026-03-01", "관리: 점검"],
    ["BRK_09", "제동·주행 계통", "드라이브샤프트 부트", 10000, 12, 0, "2026-03-01", "관리: 점검"],
    ["BRK_10", "제동·주행 계통", "볼 조인트", 10000, 12, 0, "2026-03-01", "관리: 점검"],
    ["BRK_11", "제동·주행 계통", "스티어링 계통", 10000, 12, 0, "2026-03-01", "관리: 점검"],
    ["BRK_12", "제동·주행 계통", "서스펜션", 10000, 12, 0, "2026-03-01", "관리: 점검"],
    ["BRK_13", "제동·주행 계통", "하부·차체 체결부", 10000, 12, 0, "2026-03-01", "관리: 점검"],
    ["CAB_01", "공조·시야·전장 계통", "캐빈 에어컨 필터", 10000, 12, 0, "2026-03-01", "권장 / 관리: 점검·교환"],
    ["CAB_02", "공조·시야·전장 계통", "와이퍼 블레이드", 0, 12, 0, "2026-03-01", "12개월 권장 / 관리: 상태 확인"],
    ["CAB_03", "공조·시야·전장 계통", "워셔액", 0, 0, 0, "2026-03-01", "주기: 수시 / 관리: 보충"],
    ["CAB_04", "공조·시야·전장 계통", "에어컨 냉방 성능", 0, 12, 0, "2026-03-01", "관리: 점검"],
    ["CAB_05", "공조·시야·전장 계통", "에어컨 배수구", 0, 12, 0, "2026-03-01", "관리: 점검"],
    ["CAB_06", "공조·시야·전장 계통", "라디에이터·콘덴서", 0, 12, 0, "2026-03-01", "관리: 청소·점검"],
    ["CAB_07", "공조·시야·전장 계통", "각종 램프", 0, 12, 0, "2026-03-01", "관리: 점검"],
    ["CAB_08", "공조·시야·전장 계통", "계기판 경고등", 0, 0, 0, "2026-03-01", "주기: 상시 / 관리: 확인"],
    ["CAB_09", "공조·시야·전장 계통", "스마트키 배터리", 0, 0, 0, "2026-03-01", "주기: 작동 상태 / 관리: 교환"],
]
ITEM_HEADERS = ["item_id", "category", "item_name", "interval_km", "interval_months", "last_km", "last_date", "note", "active"]
DEFAULT_ITEMS = [r + ["Y"] for r in DEFAULT_ITEMS]
HISTORY_HEADERS = ["log_id", "date", "odometer_km", "category", "item_name", "action_type", "cost", "memo"]
ODO_HEADERS = ["date", "odometer_km"]
FUEL_HEADERS = ["fuel_id", "date", "odometer_km", "total_cost", "liters", "unit_price", "full_tank", "station", "memo"]

BADGE = {"초과": "🔴 초과", "임박": "🟠 임박", "양호": "🟢 양호", "기준 미설정": "⚪ 미설정"}
EMOJI = {"초과": "🔴", "임박": "🟠", "양호": "🟢", "기준 미설정": "⚪"}


def fmt_km(v) -> str:
    try:
        return f"{int(v):,} km"
    except (ValueError, TypeError):
        return "0 km"


def fmt_won(v) -> str:
    try:
        return f"{int(v):,}원"
    except (ValueError, TypeError):
        return "0원"


def guess_action(name: str) -> str:
    for k in ["점검", "보충", "청소"]:
        if k in name:
            return k
    return "교체"


def months_between(d_str, today: date):
    try:
        d = datetime.strptime(str(d_str)[:10], "%Y-%m-%d").date()
    except ValueError:
        return None
    return (today.year - d.year) * 12 + today.month - d.month - (1 if today.day < d.day else 0)


# ---------- Google Sheets ----------
@st.cache_resource
def get_spreadsheet():
    creds = Credentials.from_service_account_info(st.secrets["gcp_service_account"], scopes=SCOPES)
    client = gspread.authorize(creds)
    cfg = st.secrets.get("sheets", {})
    target = cfg.get("spreadsheet_id") or cfg.get("spreadsheet")
    if not target:
        raise KeyError("st.secrets['sheets'] 안에 'spreadsheet' 또는 'spreadsheet_id'가 없습니다.")
    return client.open_by_url(target) if str(target).startswith("http") else client.open_by_key(target)


def ensure_sheet(sh, title, headers, seed_rows=None):
    try:
        ws = sh.worksheet(title)
    except gspread.WorksheetNotFound:
        ws = sh.add_worksheet(title=title, rows=200, cols=max(10, len(headers)))
        ws.append_row(headers)
        if seed_rows:
            ws.append_rows(seed_rows)
    if not ws.get_all_values():
        ws.append_row(headers)
        if seed_rows:
            ws.append_rows(seed_rows)
    return ws


@st.cache_data(ttl=30)
def fetch_sheet_records():
    sh = get_spreadsheet()
    return (
        ensure_sheet(sh, "items", ITEM_HEADERS, DEFAULT_ITEMS).get_all_records(),
        ensure_sheet(sh, "history", HISTORY_HEADERS).get_all_records(),
        ensure_sheet(sh, "odometer", ODO_HEADERS).get_all_records(),
        ensure_sheet(sh, "fuel", FUEL_HEADERS).get_all_records(),
    )


@st.cache_resource
def get_ws(title):
    return get_spreadsheet().worksheet(title)


def rewrite(ws, headers, df):
    ws.clear()
    ws.append_row(headers)
    if not df.empty:
        ws.append_rows(df[headers].values.tolist())


def load_data():
    items_rec, hist_rec, odo_rec, fuel_rec = fetch_sheet_records()
    items_df, hist_df, odo_df = pd.DataFrame(items_rec), pd.DataFrame(hist_rec), pd.DataFrame(odo_rec)
    fuel_df = pd.DataFrame(fuel_rec, columns=FUEL_HEADERS) if not fuel_rec else pd.DataFrame(fuel_rec)
    if items_df.empty:
        items_df = pd.DataFrame(DEFAULT_ITEMS, columns=ITEM_HEADERS)
    if "active" not in items_df.columns:
        items_df["active"] = "Y"
    items_df["active"] = items_df["active"].astype(str).str.upper().map(lambda v: "N" if v in ("N", "FALSE", "0") else "Y")
    for c in ["interval_km", "interval_months", "last_km"]:
        items_df[c] = pd.to_numeric(items_df[c], errors="coerce").fillna(0).astype(int)
    if not hist_df.empty:
        for c in ["odometer_km", "cost"]:
            hist_df[c] = pd.to_numeric(hist_df[c], errors="coerce").fillna(0).astype(int)
    if not odo_df.empty:
        odo_df["odometer_km"] = pd.to_numeric(odo_df["odometer_km"], errors="coerce").fillna(0).astype(int)
    for c in FUEL_HEADERS:
        if c not in fuel_df.columns:
            fuel_df[c] = ""
    fuel_df["date"] = fuel_df["date"].astype(str)
    for c in ["odometer_km", "total_cost"]:
        fuel_df[c] = pd.to_numeric(fuel_df[c], errors="coerce").fillna(0).astype(int)
    for c in ["liters", "unit_price"]:
        fuel_df[c] = pd.to_numeric(fuel_df[c], errors="coerce").fillna(0.0).astype(float)
    fuel_df["full_tank"] = fuel_df["full_tank"].astype(str).str.upper().eq("Y")
    return items_df, hist_df, odo_df, fuel_df


# ---------- 상태 계산 ----------
def build_status_df(items_df, current_km, use_months=True):
    today = date.today()
    rows = []
    for _, r in items_df.iterrows():
        interval, months, last_km = int(r["interval_km"]), int(r["interval_months"]), int(r["last_km"])
        elapsed = max(0, current_km - last_km)
        km_rem = interval - elapsed if interval > 0 else None
        m_el = months_between(r["last_date"], today) if (use_months and months > 0) else None
        m_rem = months - m_el if m_el is not None else None

        ratio = max(elapsed / interval if interval > 0 else 0, m_el / months if m_el is not None else 0)

        if km_rem is None and m_rem is None:
            status = "기준 미설정"
        elif (km_rem is not None and km_rem < 0) or (m_rem is not None and m_rem < 0):
            status = "초과"
        elif (km_rem is not None and km_rem <= 500) or (m_rem is not None and m_rem <= 1):
            status = "임박"
        else:
            status = "양호"

        km_txt = "-" if km_rem is None else (f"{-km_rem:,}km 초과" if km_rem < 0 else f"{km_rem:,}km 남음")
        m_txt = "-" if m_rem is None else (f"{-m_rem}개월 초과" if m_rem < 0 else f"{m_rem}개월 남음")

        rows.append(
            {
                "item_id": r["item_id"],
                "카테고리": r["category"],
                "항목": r["item_name"],
                "상태": status,
                "상태표시": BADGE[status],
                "사용률": int(min(100, ratio * 100)),
                "남은거리": km_txt,
                "남은기간": m_txt,
                "기준": f"{interval:,}km / {months}개월",
                "마지막(km)": fmt_km(last_km),
                "마지막 일자": r["last_date"],
                "메모": r["note"],
                "_ratio": ratio,
            }
        )
    if not rows:
        return pd.DataFrame(columns=["item_id", "카테고리", "항목", "상태", "상태표시", "사용률", "남은거리",
                                     "남은기간", "기준", "마지막(km)", "마지막 일자", "메모", "_ratio"])
    df = pd.DataFrame(rows)
    order = {"초과": 0, "임박": 1, "양호": 2, "기준 미설정": 3}
    df["_o"] = df["상태"].map(order)
    return df.sort_values(["_o", "_ratio"], ascending=[True, False]).drop(columns=["_o"]).reset_index(drop=True)


# ---------- 워드 내역서 ----------
def _table(doc, headers, rows, size=8.5):
    t = doc.add_table(rows=1, cols=len(headers))
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, h in enumerate(headers):
        t.rows[0].cells[i].text = h
        for r in t.rows[0].cells[i].paragraphs[0].runs:
            r.bold = True
            r.font.size = Pt(9)
    for row in rows:
        cells = t.add_row().cells
        for i, v in enumerate(row):
            cells[i].text = str(v)
            for r in cells[i].paragraphs[0].runs:
                r.font.size = Pt(size)


def build_docx(current_km, status_df, hist_df) -> bytes:
    doc = Document()
    doc.styles["Normal"].font.name = "Malgun Gothic"
    doc.styles["Normal"].font.size = Pt(10)
    doc.add_heading("2026 렉서스 ES300h 차량 정비·관리 내역서", level=0)
    p = doc.add_paragraph()
    p.add_run(f"출력 일자: {date.today().isoformat()}   |   현재 누적 주행거리: {fmt_km(current_km)}").bold = True
    cost = int(hist_df["cost"].sum()) if not hist_df.empty else 0
    cnt = len(hist_df) if not hist_df.empty else 0
    doc.add_paragraph(f"총 정비 건수: {cnt:,}건   |   총 정비 비용: {fmt_won(cost)}")

    doc.add_heading("1. 현재 항목 상태 요약", level=1)
    cols = ["카테고리", "항목", "상태", "기준", "마지막(km)", "남은거리", "남은기간", "마지막 일자"]
    _table(doc, cols, status_df[cols].values.tolist())

    doc.add_heading("2. 카테고리별 정비·점검 이력", level=1)
    if hist_df.empty:
        doc.add_paragraph("아직 기록된 이력이 없습니다.")
    else:
        for cat in ALL_CATS:
            sub = hist_df[hist_df["category"] == cat].sort_values(["date", "odometer_km"], ascending=False)
            if sub.empty:
                continue
            doc.add_heading(f"■ {cat} (총 {len(sub):,}건 / 소계 {fmt_won(sub['cost'].sum())})", level=2)
            rows = [
                [r["date"], fmt_km(r["odometer_km"]), r["item_name"], r["action_type"], fmt_won(r["cost"]), r["memo"]]
                for _, r in sub.iterrows()
            ]
            _table(doc, ["작업 일자", "누적 주행거리", "항목명", "구분", "비용", "메모"], rows)
    buf = BytesIO()
    doc.save(buf)
    return buf.getvalue()


# ---------- 데이터 로드 ----------
st.markdown(
    """
<style>
.block-container{padding-top:4.5rem !important;padding-bottom:2rem !important;}
.st-key-hero{padding:0.5rem 0.6rem !important;}
.st-key-hero [data-testid="stVerticalBlock"]{gap:0.45rem !important;}
.st-key-hero [data-testid="stHorizontalBlock"]{flex-wrap:nowrap !important;gap:0.5rem !important;}
.st-key-hero [data-testid="stColumn"],.st-key-hero [data-testid="column"]{min-width:0 !important;width:auto !important;}
.st-key-hero [data-testid="stColumn"]:nth-child(1),.st-key-hero [data-testid="column"]:nth-child(1){flex:3 1 0 !important;}
.st-key-hero [data-testid="stColumn"]:nth-child(2),.st-key-hero [data-testid="column"]:nth-child(2){flex:1 1 0 !important;}
</style>
<div style="font-size:1.5rem;font-weight:700;margin:0 0 0.5rem 0;">🚗 차량 관리앱</div>
""",
    unsafe_allow_html=True,
)

try:
    fetch_sheet_records()
    items_df, hist_df, odo_df, fuel_df = load_data()
    ws_items, ws_hist, ws_odo, ws_fuel = get_ws("items"), get_ws("history"), get_ws("odometer"), get_ws("fuel")
except Exception as e:
    st.error(f"Google Sheets 연결을 확인해 주세요: {e}")
    st.stop()

all_items_df = items_df
items_df = all_items_df[all_items_df["active"] == "Y"].reset_index(drop=True)
_cats = DEFAULT_CATEGORIES + list(all_items_df["category"]) + (list(hist_df["category"]) if not hist_df.empty else [])
ALL_CATS = [c for i, c in enumerate(_cats) if c and c not in _cats[:i]]
CATEGORIES = [c for c in ALL_CATS if c in set(items_df["category"])]

saved_km = max(
    int(odo_df["odometer_km"].max()) if not odo_df.empty else 0,
    int(fuel_df["odometer_km"].max()) if not fuel_df.empty else 0,
    int(hist_df["odometer_km"].max()) if not hist_df.empty else 0,
    int(items_df["last_km"].max()) if not items_df.empty else 0,
)
if "km" not in st.session_state:
    st.session_state.km = saved_km


def save_logs(targets, log_date, km, cost, memo, action="자동", update_baseline=True):
    ts = pd.Timestamp.now().strftime("%Y%m%d%H%M%S")
    rows = []
    for i, t in enumerate(targets):
        act = guess_action(t["item_name"]) if action == "자동" else action
        rows.append(
            [f"LOG_{ts}_{i + 1}", log_date.isoformat(), int(km), t["category"], t["item_name"], act,
             int(cost) if i == 0 else 0, memo.strip()]
        )
    ws_hist.append_rows(rows)
    if update_baseline:
        upd = all_items_df.copy()
        for t in targets:
            m = (upd["item_id"] == t["item_id"]) & (upd["last_km"] <= int(km))
            upd.loc[m, "last_km"] = int(km)
            upd.loc[m, "last_date"] = log_date.isoformat()
        rewrite(ws_items, ITEM_HEADERS, upd)
    if int(km) > saved_km:
        ws_odo.append_row([date.today().isoformat(), int(km)])
    fetch_sheet_records.clear()


# ---------- 상단: 주행거리 + 요약 ----------
with st.container(border=True, key="hero"):
    c_in, c_btn = st.columns([3, 1], vertical_alignment="center")
    c_in.number_input(
        "현재 누적 주행거리 (km)", min_value=0, max_value=999999, step=100, key="km", label_visibility="collapsed"
    )
    current_km = int(st.session_state.km)
    dirty = current_km != saved_km
    if c_btn.button("저장", type="primary", disabled=not dirty, use_container_width=True, key="odo_save_btn"):
        ws_odo.append_row([date.today().isoformat(), current_km])
        fetch_sheet_records.clear()
        st.toast("주행거리를 저장했어요 ✅")
        st.rerun()

    status_all = build_status_df(items_df, current_km, st.session_state.get("use_months", True))
    over = int((status_all["상태"] == "초과").sum())
    soon = int((status_all["상태"] == "임박").sum())
    ok = int((status_all["상태"] == "양호").sum())

    def _chip(html, bg, flex=1):
        return (
            f'<div style="flex:{flex};min-width:0;text-align:center;padding:5px 2px;border-radius:8px;'
            f'background:{bg};font-size:0.8rem;white-space:nowrap;overflow:hidden;">{html}</div>'
        )

    st.html(
        '<div style="display:flex;flex-direction:row;flex-wrap:nowrap;gap:6px;">'
        + _chip(f"<b>{current_km:,} km</b> {'⚠️' if dirty else '✅'}", "rgba(128,128,128,0.18)", 1.5)
        + _chip(f"🔴 초과 <b>{over}</b>", "rgba(255,75,75,0.16)")
        + _chip(f"🟠 임박 <b>{soon}</b>", "rgba(255,165,0,0.16)")
        + _chip(f"🟢 양호 <b>{ok}</b>", "rgba(33,195,84,0.16)")
        + "</div>",
    )

tab1, tab2, tab_fuel, tab3, tab4 = st.tabs(["🏠 한눈에 보기", "✍️ 기록 입력", "⛽ 주유", "📚 이력", "⚙️ 항목·카테고리 관리"])

# ---------- 탭1: 한눈에 보기 ----------
with tab1:
    urgent = status_all[status_all["상태"].isin(["초과", "임박"])]
    st.subheader("🔔 지금 할 일")
    if urgent.empty:
        st.info("지금 당장 할 일은 없어요.")
    for _, row in urgent.iterrows():
        iid = row["item_id"]
        with st.container(border=True):
            c1, c2, c3 = st.columns([4, 3, 2])
            c1.markdown(f"**{row['상태표시']}  {row['항목']}**")
            c1.caption(f"{row['카테고리']} · 마지막 {row['마지막(km)']} ({row['마지막 일자']})")
            c2.progress(min(1.0, row["사용률"] / 100), text=f"{row['남은거리']} · {row['남은기간']}")
            with c3.popover("✅ 완료 기록", use_container_width=True):
                st.caption(f"{fmt_km(current_km)} · 오늘({date.today().isoformat()}) 기준으로 저장")
                qc_cost = st.number_input("비용(원)", min_value=0, step=1000, key=f"qc_cost_{iid}")
                st.caption(f"= {fmt_won(qc_cost)}")
                if st.button("저장", key=f"qc_btn_{iid}", type="primary"):
                    target = items_df[items_df["item_id"] == iid].iloc[0]
                    save_logs([target], date.today(), current_km, qc_cost, "")
                    st.toast(f"{row['항목']} 기록 완료 ✅")
                    st.rerun()

    st.subheader("📋 전체 현황")
    pick = st.radio("카테고리", ["전체"] + CATEGORIES, horizontal=True, label_visibility="collapsed")
    show_cats = CATEGORIES if pick == "전체" else [pick]
    for cat in show_cats:
        sub = status_all[status_all["카테고리"] == cat]
        if sub.empty:
            continue
        bad = int(sub["상태"].isin(["초과", "임박"]).sum())
        title = f"{cat}  ({len(sub)}개" + (f", 확인 필요 {bad}개)" if bad else ")")
        with st.expander(title, expanded=True):
            st.dataframe(
                sub[["상태표시", "항목", "사용률", "남은거리", "남은기간", "마지막(km)", "마지막 일자", "메모"]],
                use_container_width=True,
                hide_index=True,
                column_config={
                    "상태표시": st.column_config.TextColumn("상태", width="small"),
                    "사용률": st.column_config.ProgressColumn("사용률", min_value=0, max_value=100, format="%d%%"),
                },
            )

# ---------- 탭2: 기록 입력 ----------
with tab2:
    st.subheader("정비·점검 기록 추가")
    st.caption("① 한 항목 체크 → ② 날짜·km 확인 → ③ 저장  (🔴🟠 표시는 시기가 된 항목)")
    badge_of = dict(zip(status_all["item_id"], status_all["상태"]))

    with st.form("add_form", clear_on_submit=True):
        selected = []
        for cat in CATEGORIES:
            sub = items_df[items_df["category"] == cat]
            if sub.empty:
                continue
            st.markdown(f"**{cat}**")
            cols = st.columns(2)
            for i, (_, r) in enumerate(sub.iterrows()):
                label = f"{EMOJI.get(badge_of.get(r['item_id']), '⚪')} {r['item_name']}"
                if cols[i % 2].checkbox(label, key=f"chk_{r['item_id']}"):
                    selected.append(r)

        st.divider()
        f1, f2 = st.columns(2)
        log_date = f1.date_input("작업 일자", value=date.today())
        log_km = f2.number_input("작업 시점 누적 km", min_value=0, value=current_km, step=100)
        f3, f4 = st.columns(2)
        cost = f3.number_input("총 비용(원) · 첫 항목에 대표 기록", min_value=0, value=0, step=1000)
        action = f4.selectbox("구분", ["자동"] + ACTIONS, help="자동: 항목 이름을 보고 교체/점검/보충/청소를 자동 지정")
        memo = st.text_input("메모 (선택)", placeholder="예: 정기점검 겸 오일 교체")
        update_baseline = st.checkbox("선택 항목의 '마지막 정비 km·일자'도 함께 갱신", value=True)

        if st.form_submit_button("💾 선택 항목 저장", type="primary", use_container_width=True):
            if not selected:
                st.warning("항목을 1개 이상 체크해 주세요.")
            else:
                save_logs(selected, log_date, log_km, cost, memo, action, update_baseline)
                st.toast(f"{len(selected)}개 항목 저장 완료 ✅")
                st.rerun()

# ---------- 탭: 주유 ----------
def fuel_efficiency(df):
    """가득 주유 → 다음 가득 주유 구간별 연비. 중간에 리터 미입력 기록이 있으면 그 구간은 제외."""
    d = df.sort_values(["date", "odometer_km"]).reset_index(drop=True)
    segs, base, lit, ok = [], None, 0.0, True
    for _, r in d.iterrows():
        liters = float(r["liters"])
        if base is not None:
            if liters > 0:
                lit += liters
            else:
                ok = False
        if r["full_tank"]:
            odo = int(r["odometer_km"])
            if base is not None and ok and lit > 0 and odo > base:
                segs.append({"date": r["date"], "km": odo - base, "liters": lit, "kmpl": (odo - base) / lit})
            base, lit, ok = odo, 0.0, True
    return pd.DataFrame(segs, columns=["date", "km", "liters", "kmpl"])


FUEL_KEYS = ["f_date", "f_km", "f_cost", "f_lit", "f_unit", "f_full", "f_station", "f_memo"]


def calc_fuel(cost, lit, unit):
    """금액·리터·단가 중 2개가 있으면 나머지를 계산."""
    if cost > 0 and lit > 0:
        unit = cost / lit
    elif unit > 0 and lit > 0 and cost == 0:
        cost = int(round(unit * lit))
    elif cost > 0 and unit > 0 and lit == 0:
        lit = cost / unit
    return cost, lit, unit


def submit_fuel():
    ss = st.session_state
    cost, lit, unit = calc_fuel(int(ss.f_cost or 0), float(ss.f_lit or 0), float(ss.f_unit or 0))
    if cost <= 0:
        ss["fuel_msg"] = ("warn", "금액을 입력하거나, 리터와 단가를 함께 입력해 주세요.")
        return
    fid = f"FUEL_{pd.Timestamp.now().strftime('%Y%m%d%H%M%S')}"
    ws_fuel.append_row(
        [fid, ss.f_date.isoformat(), int(ss.f_km), cost, round(lit, 2), round(unit, 1),
         "Y" if ss.f_full else "N", ss.f_station.strip(), ss.f_memo.strip()]
    )
    if int(ss.f_km) > saved_km:
        ws_odo.append_row([date.today().isoformat(), int(ss.f_km)])
    if int(ss.f_km) > int(ss.km):
        ss.km = int(ss.f_km)
    fetch_sheet_records.clear()
    for k in FUEL_KEYS:
        ss.pop(k, None)
    ss["fuel_msg"] = ("ok", "주유 기록 저장 완료 ⛽")


with tab_fuel:
    st.subheader("⛽ 주유 기록")
    with st.container(border=True):
        r1 = st.columns(2)
        r1[0].date_input("일자", value=date.today(), key="f_date")
        r1[1].number_input("누적 km", min_value=0, value=current_km, step=100, key="f_km")
        r2 = st.columns(3)
        r2[0].number_input("금액(원)", min_value=0, value=None, step=1000, placeholder="예: 65000", key="f_cost")
        r2[1].number_input("주유량(L)", min_value=0.0, value=None, step=0.1, format="%.2f", placeholder="예: 38.5", key="f_lit")
        r2[2].number_input("단가(원/L)", min_value=0, value=None, step=10, placeholder="자동 계산", key="f_unit")
        r3 = st.columns(2)
        r3[0].text_input("주유소", placeholder="선택 입력", key="f_station")
        r3[1].text_input("메모", placeholder="선택 입력", key="f_memo")
        r4 = st.columns([1, 2], vertical_alignment="center")
        r4[0].checkbox("가득 주유", value=True, key="f_full")
        r4[1].button("💾 저장", type="primary", use_container_width=True, on_click=submit_fuel, key="fuel_add_btn")
    _msg = st.session_state.pop("fuel_msg", None)
    if _msg:
        (st.success if _msg[0] == "ok" else st.warning)(_msg[1])

    st.divider()
    if fuel_df.empty:
        st.info("아직 주유 기록이 없어요. 위에서 첫 기록을 추가해 보세요.")
    else:
        segs = fuel_efficiency(fuel_df)
        valid = fuel_df[fuel_df["date"].str.match(r"^\d{4}-\d{2}")].copy()
        valid["월"] = valid["date"].str[:7]
        valid["연도"] = valid["date"].str[:4]
        cur_p = pd.Period(date.today().strftime("%Y-%m"), "M")
        ym, last_ym = str(cur_p), str(cur_p - 1)
        by_month = valid.groupby("월")["total_cost"].sum()
        this_cost, last_cost = int(by_month.get(ym, 0)), int(by_month.get(last_ym, 0))
        sum12 = int(by_month[(by_month.index >= str(cur_p - 11)) & (by_month.index <= ym)].sum())
        first_p = pd.Period(valid["월"].min(), "M") if not valid.empty else cur_p
        n12 = max(1, cur_p.ordinal - max(first_p, cur_p - 11).ordinal + 1)
        year_sum = int(valid.loc[valid["연도"] == ym[:4], "total_cost"].sum())

        asc = fuel_df.sort_values(["date", "odometer_km"])
        span = int(asc["odometer_km"].max() - asc["odometer_km"].min())
        per_km = asc.iloc[1:]["total_cost"].sum() / span if (span > 0 and len(asc) > 1) else None
        avg = segs["km"].sum() / segs["liters"].sum() if not segs.empty else None
        since = max(0, current_km - int(asc["odometer_km"].iloc[-1]))

        m1, m2, m3, m4 = st.columns(4)
        m1.metric("평균 연비", f"{avg:.1f} km/L" if avg else "-")
        m2.metric("최근 연비", f"{segs['kmpl'].iloc[-1]:.1f} km/L" if not segs.empty else "-")
        m3.metric("km당 주유비", f"{per_km:,.0f}원/km" if per_km else "-")
        m4.metric("마지막 주유 후 주행", fmt_km(since))
        k1, k2, k3, k4 = st.columns(4)
        k1.metric("이번 달 주유비", fmt_won(this_cost),
                  delta=f"{this_cost - last_cost:+,}원 (지난달 대비)" if last_cost else None, delta_color="inverse")
        k2.metric("최근 12개월 주유비", fmt_won(sum12))
        k3.metric(f"{ym[:4]}년 누계", fmt_won(year_sum))
        k4.metric("월 평균 (최근 12개월)", fmt_won(int(sum12 / n12)))

        maint_month = 0
        if not hist_df.empty:
            maint_month = int(hist_df.loc[hist_df["date"].astype(str).str[:7] == ym, "cost"].sum())
        st.caption(f"이번 달 정비비 {fmt_won(maint_month)} + 주유비 {fmt_won(this_cost)} = 총 {fmt_won(maint_month + this_cost)}")
        missing = int((fuel_df["liters"] <= 0).sum())
        if missing:
            st.caption(f"리터 미입력 {missing}건은 연비 계산에서 제외돼요 (주유비 합계에는 포함).")
        if segs.empty:
            st.caption("연비는 '가득 주유'를 리터 수와 함께 2번 이상 기록하면 계산돼요.")
        elif len(segs) > 1:
            st.markdown("**연비 추이 (km/L)**")
            st.line_chart(segs.assign(회차=range(1, len(segs) + 1)).set_index("회차")["kmpl"])

        st.markdown("**📊 기간별 주유비**")
        t_m, t_y = st.tabs(["월별", "연도별"])
        agg = valid.groupby("월").agg(횟수=("fuel_id", "count"), 금액=("total_cost", "sum"), 주유량=("liters", "sum"))
        if agg.empty:
            with t_m:
                st.caption("날짜 형식(YYYY-MM-DD)이 올바른 기록이 없어요.")
        else:
            agg = agg.reindex(
                pd.period_range(agg.index.min(), max(agg.index.max(), ym), freq="M").astype(str), fill_value=0
            )
            agg["전월 대비"] = agg["금액"].diff()
            with t_m:
                st.bar_chart(agg["금액"])
                mt = agg.sort_index(ascending=False)
                st.dataframe(
                    pd.DataFrame(
                        {
                            "월": list(mt.index),
                            "횟수": mt["횟수"].map(lambda v: f"{int(v)}회").values,
                            "주유비": mt["금액"].map(fmt_won).values,
                            "전월 대비": mt["전월 대비"].map(lambda v: "-" if pd.isna(v) else f"{int(v):+,}원").values,
                            "주유량(입력분)": mt["주유량"].map(lambda v: f"{v:,.1f} L" if v > 0 else "-").values,
                        }
                    ),
                    use_container_width=True,
                    hide_index=True,
                )
            yr = valid.groupby("연도").agg(횟수=("fuel_id", "count"), 금액=("total_cost", "sum"), 주유량=("liters", "sum")).sort_index()
            avgs = []
            for y in yr.index:
                s_p = max(first_p, pd.Period(f"{y}-01", "M"))
                e_p = min(pd.Period(f"{y}-12", "M"), cur_p)
                avgs.append(int(yr.loc[y, "금액"] / max(1, e_p.ordinal - s_p.ordinal + 1)))
            yr["월평균"] = avgs
            yr["전년 대비"] = yr["금액"].diff()
            with t_y:
                st.bar_chart(yr["금액"])
                yt = yr.sort_index(ascending=False)
                st.dataframe(
                    pd.DataFrame(
                        {
                            "연도": [f"{y}년" for y in yt.index],
                            "횟수": yt["횟수"].map(lambda v: f"{int(v)}회").values,
                            "연 주유비": yt["금액"].map(fmt_won).values,
                            "월평균": yt["월평균"].map(fmt_won).values,
                            "전년 대비": yt["전년 대비"].map(lambda v: "-" if pd.isna(v) else f"{int(v):+,}원").values,
                        }
                    ),
                    use_container_width=True,
                    hide_index=True,
                )
                st.caption("월평균은 첫 기록 월부터(올해는 이번 달까지) 개월 수로 나눈 값이에요.")

        st.markdown("**주유 내역**")
        fd = fuel_df.sort_values(["date", "odometer_km"], ascending=False)
        st.dataframe(
            pd.DataFrame(
                {
                    "일자": fd["date"],
                    "누적거리": fd["odometer_km"].map(fmt_km),
                    "금액": fd["total_cost"].map(fmt_won),
                    "주유량": fd["liters"].map(lambda v: f"{v:.2f} L" if v > 0 else "미입력"),
                    "단가": fd["unit_price"].map(lambda v: f"{v:,.0f}원/L" if v > 0 else "-"),
                    "가득": fd["full_tank"].map(lambda v: "✔" if v else ""),
                    "주유소": fd["station"],
                    "메모": fd["memo"],
                }
            ),
            use_container_width=True,
            hide_index=True,
        )

        with st.expander("✏️ 주유 기록 수정·삭제"):
            ed = fuel_df[FUEL_HEADERS].sort_values(["date", "fuel_id"], ascending=False).reset_index(drop=True)
            edited_f = st.data_editor(
                ed,
                use_container_width=True,
                hide_index=True,
                num_rows="dynamic",
                key="fuel_editor",
                column_config={
                    "fuel_id": st.column_config.TextColumn("ID", disabled=True),
                    "date": st.column_config.TextColumn("일자 (YYYY-MM-DD)"),
                    "odometer_km": st.column_config.NumberColumn("누적 km", min_value=0, step=10, format="localized"),
                    "total_cost": st.column_config.NumberColumn("금액(원)", min_value=0, step=1000, format="localized"),
                    "liters": st.column_config.NumberColumn("주유량(L)", min_value=0.0, step=0.1, format="%.2f"),
                    "unit_price": st.column_config.NumberColumn("단가(원/L)", min_value=0.0, step=10.0, format="localized"),
                    "full_tank": st.column_config.CheckboxColumn("가득"),
                    "station": st.column_config.TextColumn("주유소"),
                    "memo": st.column_config.TextColumn("메모"),
                },
            )
            if st.button("주유 기록 변경사항 저장", key="fuel_save"):
                cl = edited_f.dropna(subset=["date"]).copy()
                cl["date"] = cl["date"].astype(str).str.strip()
                cl = cl[cl["date"] != ""]
                for c in ["odometer_km", "total_cost"]:
                    cl[c] = pd.to_numeric(cl[c], errors="coerce").fillna(0).astype(int)
                for c in ["liters", "unit_price"]:
                    cl[c] = pd.to_numeric(cl[c], errors="coerce").fillna(0.0).astype(float)
                cl["fuel_id"] = cl["fuel_id"].fillna("").astype(str)
                miss = cl["fuel_id"] == ""
                if miss.any():
                    stamp = pd.Timestamp.now().strftime("%Y%m%d%H%M%S")
                    cl.loc[miss, "fuel_id"] = [f"FUEL_{stamp}_{i}" for i in range(int(miss.sum()))]
                cl["full_tank"] = cl["full_tank"].map(lambda v: "Y" if (not pd.isna(v) and bool(v)) else "N")
                for c in ["station", "memo"]:
                    cl[c] = cl[c].fillna("").astype(str)
                rewrite(ws_fuel, FUEL_HEADERS, cl)
                fetch_sheet_records.clear()
                st.success("주유 기록이 저장되었습니다.")
                st.rerun()

# ---------- 탭3: 이력 ----------
with tab3:
    h1, h2 = st.columns([3, 2])
    h1.subheader("누적 이력")
    with h2:
        if st.button("📄 정비내역서(.docx) 만들기", use_container_width=True):
            st.session_state.docx = build_docx(current_km, status_all, hist_df)
        if st.session_state.get("docx"):
            st.download_button(
                "⬇️ 워드 파일 받기",
                data=st.session_state.docx,
                file_name=f"ES300h_정비내역서_{date.today().isoformat()}.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                use_container_width=True,
            )

    if hist_df.empty:
        st.info("아직 누적된 정비 이력이 없습니다.")
    else:
        total = int(hist_df["cost"].sum())
        s1, s2 = st.columns(2)
        s1.metric("총 정비 건수", f"{len(hist_df):,}건")
        s2.metric("총 정비 비용", fmt_won(total))

        hist_cats = [c for c in ALL_CATS if c in set(hist_df["category"])]
        cat_tabs = st.tabs(["전체"] + hist_cats)
        for ct, name in zip(cat_tabs, ["전체"] + hist_cats):
            with ct:
                sub = hist_df if name == "전체" else hist_df[hist_df["category"] == name]
                if sub.empty:
                    st.caption("기록이 없습니다.")
                    continue
                sub = sub.sort_values(["date", "odometer_km", "log_id"], ascending=False)
                st.dataframe(
                    pd.DataFrame(
                        {
                            "일자": sub["date"],
                            "누적거리": sub["odometer_km"].map(fmt_km),
                            "항목": sub["item_name"],
                            "구분": sub["action_type"],
                            "비용": sub["cost"].map(fmt_won),
                            "메모": sub["memo"],
                        }
                    ),
                    use_container_width=True,
                    hide_index=True,
                )

        with st.expander("✏️ 이력 수정·삭제"):
            editable = hist_df[HISTORY_HEADERS].sort_values(["date", "log_id"], ascending=False).reset_index(drop=True)
            edited = st.data_editor(
                editable,
                use_container_width=True,
                hide_index=True,
                num_rows="dynamic",
                key="history_editor",
                column_config={
                    "log_id": st.column_config.TextColumn("기록 ID", disabled=True),
                    "date": st.column_config.TextColumn("일자 (YYYY-MM-DD)"),
                    "odometer_km": st.column_config.NumberColumn("누적 km", min_value=0, step=10, format="localized"),
                    "category": st.column_config.SelectboxColumn("카테고리", options=ALL_CATS),
                    "item_name": st.column_config.TextColumn("항목명"),
                    "action_type": st.column_config.SelectboxColumn("구분", options=ACTIONS),
                    "cost": st.column_config.NumberColumn("비용(원)", min_value=0, step=1000, format="localized"),
                    "memo": st.column_config.TextColumn("메모"),
                },
            )
            sync = st.checkbox("저장 후 각 항목의 '마지막 정비 km·일자'를 남은 이력 기준으로 동기화", value=False)
            if st.button("이력 변경사항 저장"):
                cl = edited.dropna(subset=["item_name"]).copy()
                cl["item_name"] = cl["item_name"].astype(str).str.strip()
                cl = cl[cl["item_name"] != ""]
                for c in ["odometer_km", "cost"]:
                    cl[c] = pd.to_numeric(cl[c], errors="coerce").fillna(0).astype(int)
                cl["log_id"] = cl["log_id"].fillna("").astype(str)
                miss = cl["log_id"] == ""
                if miss.any():
                    stamp = pd.Timestamp.now().strftime("%Y%m%d%H%M%S")
                    cl.loc[miss, "log_id"] = [f"LOG_{stamp}_{i}" for i in range(int(miss.sum()))]
                rewrite(ws_hist, HISTORY_HEADERS, cl)
                if sync and not cl.empty:
                    upd = all_items_df.copy()
                    for idx, ir in upd.iterrows():
                        m = cl[cl["item_name"] == ir["item_name"]]
                        if not m.empty:
                            latest = m.sort_values(["odometer_km", "date"], ascending=False).iloc[0]
                            upd.at[idx, "last_km"] = int(latest["odometer_km"])
                            upd.at[idx, "last_date"] = str(latest["date"])
                    rewrite(ws_items, ITEM_HEADERS, upd)
                fetch_sheet_records.clear()
                st.success("저장되었습니다.")
                st.rerun()

# ---------- 탭4: 항목·카테고리 관리 ----------
with tab4:
    st.subheader("➕ 새 항목 추가")
    with st.form("new_item_form", clear_on_submit=True):
        n1, n2 = st.columns(2)
        new_name = n1.text_input("항목 이름", placeholder="예: 에어컨 가스 점검")
        cat_choice = n2.selectbox("카테고리", ALL_CATS + [NEW_CAT])
        new_cat = st.text_input("새 카테고리 이름", placeholder=f"위에서 '{NEW_CAT}'를 골랐을 때만 입력")
        n3, n4 = st.columns(2)
        new_km = n3.number_input("교체·점검 주기 (km)", min_value=0, value=10000, step=500, help="0이면 km 기준 없음")
        new_mo = n4.number_input("교체·점검 주기 (개월)", min_value=0, value=12, step=1, help="0이면 기간 기준 없음")
        start = st.radio(
            "마지막으로 한 시점",
            ["지금부터 시작 (현재 km · 오늘 기준)", "직접 입력 (아래 값 사용)"],
            horizontal=True,
        )
        n5, n6 = st.columns(2)
        man_km = n5.number_input("직접 입력: 마지막 km", min_value=0, value=0, step=100)
        man_date = n6.date_input("직접 입력: 마지막 일자", value=date.today())
        new_note = st.text_input("메모 (선택)")

        if st.form_submit_button("항목 추가", type="primary", use_container_width=True):
            name = new_name.strip()
            cat = new_cat.strip() if cat_choice == NEW_CAT else cat_choice
            if not name:
                st.warning("항목 이름을 입력해 주세요.")
            elif not cat:
                st.warning("새 카테고리 이름을 입력해 주세요.")
            elif name in set(all_items_df["item_name"]):
                st.warning("같은 이름의 항목이 이미 있어요. (숨김 처리된 항목일 수 있어요 — 아래 표의 '사용' 체크를 확인하세요)")
            elif new_km == 0 and new_mo == 0:
                st.warning("주기(km 또는 개월) 중 하나는 0보다 커야 알림이 가요.")
            else:
                if start.startswith("지금부터"):
                    lk, ld = current_km, date.today().isoformat()
                else:
                    lk, ld = int(man_km), man_date.isoformat()
                row = {
                    "item_id": f"ITEM_{pd.Timestamp.now().strftime('%Y%m%d%H%M%S')}",
                    "category": cat, "item_name": name, "interval_km": int(new_km),
                    "interval_months": int(new_mo), "last_km": lk, "last_date": ld,
                    "note": new_note.strip(), "active": "Y",
                }
                rewrite(ws_items, ITEM_HEADERS, pd.concat([all_items_df, pd.DataFrame([row])], ignore_index=True))
                fetch_sheet_records.clear()
                st.toast(f"'{name}' 항목을 추가했어요 ✅")
                st.rerun()

    st.divider()
    st.subheader("항목 목록 편집")
    st.caption("'사용'을 끄면 현황에서만 숨겨지고 지난 이력은 그대로 남아요. 새 카테고리는 위 폼에서 만들 수 있어요.")
    ed = all_items_df[ITEM_HEADERS].copy()
    ed["active"] = ed["active"] == "Y"
    edited_items = st.data_editor(
        ed,
        use_container_width=True,
        hide_index=True,
        num_rows="dynamic",
        column_config={
            "item_id": st.column_config.TextColumn("ID", disabled=True),
            "category": st.column_config.SelectboxColumn("카테고리", options=ALL_CATS),
            "item_name": st.column_config.TextColumn("항목명"),
            "interval_km": st.column_config.NumberColumn("기준 주기(km)", min_value=0, step=500, format="localized"),
            "interval_months": st.column_config.NumberColumn("기준(개월)", min_value=0, step=1, format="localized"),
            "last_km": st.column_config.NumberColumn("마지막(km)", min_value=0, step=100, format="localized"),
            "last_date": st.column_config.TextColumn("마지막 일자"),
            "note": st.column_config.TextColumn("메모"),
            "active": st.column_config.CheckboxColumn("사용", default=True),
        },
    )
    if st.button("항목 변경사항 저장", type="primary"):
        clean = edited_items.dropna(subset=["item_name"]).copy()
        for c in ["interval_km", "interval_months", "last_km"]:
            clean[c] = pd.to_numeric(clean[c], errors="coerce").fillna(0).astype(int)
        clean["item_id"] = clean["item_id"].fillna("").astype(str)
        miss = clean["item_id"] == ""
        if miss.any():
            stamp = pd.Timestamp.now().strftime("%Y%m%d%H%M%S")
            clean.loc[miss, "item_id"] = [f"ITEM_{stamp}_{i}" for i in range(int(miss.sum()))]
        clean["category"] = clean["category"].fillna("").replace("", "기타")
        clean["last_date"] = clean["last_date"].fillna("").astype(str)
        clean["note"] = clean["note"].fillna("").astype(str)
        clean["active"] = clean["active"].map(lambda v: "Y" if (pd.isna(v) or bool(v)) else "N")
        rewrite(ws_items, ITEM_HEADERS, clean)
        fetch_sheet_records.clear()
        st.success("항목 설정이 반영되었습니다.")
        st.rerun()

    st.divider()
    with st.expander("📥 기본 항목 목록 불러오기"):
        st.caption(f"정비 기준표 기본 항목 {len(DEFAULT_ITEMS)}개 (4개 계통). 불러온 뒤에는 위 표에서 자유롭게 수정할 수 있어요.")
        seed_mode = st.radio(
            "불러오는 방식",
            ["없는 항목만 추가", "기준표로 교체 (기존 항목은 숨김, 같은 이름은 마지막 정비 기록 유지)"],
            key="seed_mode",
        )
        if st.button("불러오기", key="seed_btn"):
            base = pd.DataFrame(DEFAULT_ITEMS, columns=ITEM_HEADERS)
            base["active"] = "Y"
            if seed_mode.startswith("없는"):
                base = base[~base["item_name"].isin(set(all_items_df["item_name"]))]
                base = base[~base["item_id"].isin(set(all_items_df["item_id"]))]
                new_df = pd.concat([all_items_df[ITEM_HEADERS], base], ignore_index=True)
            else:
                old = all_items_df.drop_duplicates("item_name").set_index("item_name")
                for i, r in base.iterrows():
                    if r["item_name"] in old.index:
                        base.at[i, "last_km"] = int(old.at[r["item_name"], "last_km"])
                        base.at[i, "last_date"] = old.at[r["item_name"], "last_date"]
                rest = all_items_df[~all_items_df["item_name"].isin(set(base["item_name"]))].copy()
                rest["active"] = "N"
                new_df = pd.concat([base, rest[ITEM_HEADERS]], ignore_index=True)
            rewrite(ws_items, ITEM_HEADERS, new_df)
            fetch_sheet_records.clear()
            st.success("기본 항목을 불러왔어요.")
            st.rerun()

    st.divider()
    st.toggle("상태 판단에 기간(개월)도 반영", value=True, key="use_months",
              help="끄면 주행거리 기준으로만 초과·임박을 판단합니다.")
