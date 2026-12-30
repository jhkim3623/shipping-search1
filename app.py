import html
import os
import hashlib
import importlib.util
from zipfile import ZipFile
import sys
from io import BytesIO

import numpy as np
import pandas as pd
import plotly
import plotly.graph_objects as go
import streamlit as st

try:
    pd.options.mode.copy_on_write = True
except Exception:
    pass

st.set_page_config(page_title="출고 이력 검색", layout="wide")

st.markdown("""
<style>
.block-container {
    padding-top: 0.65rem;
    padding-bottom: 1rem;
    padding-left: 0.7rem;
    padding-right: 0.7rem;
    max-width: 100%;
}

/* 가로 row 정렬 */
div[data-testid="stHorizontalBlock"] {
    gap: 0.6rem;
    align-items: flex-start !important;
}

/* column 내부 wrapper 높이 안정화 */
div[data-testid="column"] > div {
    width: 100% !important;
}

/* 라벨 공통 */
label[data-testid="stWidgetLabel"] {
    margin-bottom: 0.18rem !important;
    padding-bottom: 0 !important;
}
label[data-testid="stWidgetLabel"] p {
    margin: 0 !important;
    font-size: 0.78rem !important;
    line-height: 1.1 !important;
    color: #4b5563 !important;
    font-weight: 600 !important;
}

/* metric box */
div[data-testid="stMetric"] {
    background: #fafafa;
    border: 1px solid #eeeeee;
    border-radius: 10px;
    padding: 0.28rem 0.62rem !important;
    min-height: 56px !important;
    height: 56px !important;
    display: flex;
    flex-direction: column;
    justify-content: center;
    box-sizing: border-box;
}

/* metric 내부 */
div[data-testid="stMetric"] > div {
    justify-content: center !important;
}
div[data-testid="stMetricLabel"] {
    font-size: 0.70rem !important;
    line-height: 1.0 !important;
    margin-bottom: 0.08rem !important;
    color: #6b7280 !important;
}
div[data-testid="stMetricValue"] {
    font-size: 0.98rem !important;
    line-height: 1.05 !important;
    color: #111827 !important;
}

/* select 공통 wrapper */
div[data-baseweb="select"] {
    min-height: 56px !important;
}
div[data-baseweb="select"] > div {
    min-height: 56px !important;
    height: 56px !important;
    display: flex !important;
    align-items: center !important;
    box-sizing: border-box !important;
    border-radius: 10px !important;
    padding-top: 0 !important;
    padding-bottom: 0 !important;
}

/* select 내부 값 세로 중앙 */
div[data-baseweb="select"] div[class*="valueContainer"] {
    min-height: 56px !important;
    height: 56px !important;
    display: flex !important;
    align-items: center !important;
    padding-top: 0 !important;
    padding-bottom: 0 !important;
}
div[data-baseweb="select"] div[class*="singleValue"] {
    display: flex !important;
    align-items: center !important;
    color: #111827 !important;
    font-size: 0.95rem !important;
    line-height: 1.25 !important;
    margin: 0 !important;
}
div[data-baseweb="select"] input {
    color: #111827 !important;
    line-height: 1.25 !important;
    font-size: 0.95rem !important;
    margin: 0 !important;
    padding: 0 !important;
}
div[data-baseweb="select"] input::placeholder {
    color: #6b7280 !important;
    opacity: 1 !important;
}

/* choose options 복구 */
div[data-baseweb="select"] div[class*="placeholder"] {
    color: #6b7280 !important;
    opacity: 1 !important;
    font-size: 0.95rem !important;
    line-height: 1.25 !important;
    margin: 0 !important;
    display: flex !important;
    align-items: center !important;
}

/* multiselect tag 정렬 */
div[data-baseweb="tag"] {
    display: flex !important;
    align-items: center !important;
    margin-top: 0 !important;
    margin-bottom: 0 !important;
}

/* 사이드바 상단 여백 초미세 축소 */
section[data-testid="stSidebar"] .block-container {
    padding-top: 0.01rem !important;
    padding-bottom: 0.55rem !important;
}
section[data-testid="stSidebar"] [data-testid="stSidebarCollapseButton"] {
    margin-top: -0.18rem !important;
}

/* 사이드바 필터 글씨 선명하게 */
section[data-testid="stSidebar"] label[data-testid="stWidgetLabel"] p {
    color: #374151 !important;
    font-weight: 700 !important;
}
section[data-testid="stSidebar"] div[data-baseweb="select"] > div {
    background: #ffffff !important;
    border: 1px solid #e5e7eb !important;
}
section[data-testid="stSidebar"] div[data-baseweb="select"] div[class*="valueContainer"] {
    min-height: 56px !important;
    height: 56px !important;
    display: flex !important;
    align-items: center !important;
    padding-top: 0 !important;
    padding-bottom: 0 !important;
}
section[data-testid="stSidebar"] div[data-baseweb="select"] div[class*="singleValue"] {
    color: #111827 !important;
    font-size: 0.96rem !important;
    line-height: 1.25 !important;
    display: flex !important;
    align-items: center !important;
}
section[data-testid="stSidebar"] div[data-baseweb="select"] div[class*="placeholder"] {
    color: #6b7280 !important;
    opacity: 1 !important;
    font-size: 0.96rem !important;
    line-height: 1.25 !important;
    display: flex !important;
    align-items: center !important;
}
section[data-testid="stSidebar"] div[data-baseweb="select"] input {
    color: #111827 !important;
    font-size: 0.96rem !important;
    line-height: 1.25 !important;
    padding: 0 !important;
    margin: 0 !important;
}
section[data-testid="stSidebar"] div[data-baseweb="select"] input::placeholder {
    color: #6b7280 !important;
    opacity: 1 !important;
}
section[data-testid="stSidebar"] div[data-baseweb="select"] div[class*="valueContainer"] {
    max-height: 118px !important;
    overflow-y: auto !important;
    flex-wrap: wrap !important;
    align-content: flex-start !important;
}
section[data-testid="stSidebar"] div[data-baseweb="tag"] {
    max-width: 100% !important;
}

/* 멀티셀렉트 내부 텍스트 잘림 방지 */
section[data-testid="stSidebar"] div[data-baseweb="select"] * {
    overflow: visible !important;
}

/* dataframe */
div[data-testid="stDataFrame"] {
    width: 100%;
}
[data-testid="column"] {
    width: 100% !important;
}

div[data-testid="stDataFrame"] [role="columnheader"],
div[data-testid="stDataEditor"] [role="columnheader"] {
    justify-content: center !important;
    text-align: center !important;
    white-space: normal !important;
    line-height: 1.18 !important;
}
div[data-testid="stDataEditor"] [role="columnheader"] > div,
div[data-testid="stDataEditor"] [role="columnheader"] [data-testid="stMarkdownContainer"] {
    width: 100% !important;
    text-align: center !important;
    justify-content: center !important;
}
div[data-testid="stDataEditor"] [role="gridcell"][aria-colindex="2"],
div[data-testid="stDataEditor"] [role="gridcell"][aria-colindex="2"] * {
    text-align: center !important;
    justify-content: center !important;
}

.app-main-title {
    display: block;
    font-size: 1.8rem;
    font-weight: 800;
    line-height: 1.2;
    margin: 0.1rem 0 0.45rem 0;
    padding: 0;
    color: #1f2937;
}
.section-title {
    font-size: 1.45rem;
    font-weight: 700;
    margin-bottom: 0.2rem;
}
.sidebar-filter-title {
    font-size: 1.52rem;
    font-weight: 800;
    line-height: 1.02;
    margin: -0.56rem 0 0.34rem 0;
    padding: 0;
    color: #111827;
}

@media (max-width: 1024px) {
    .block-container {
        padding-left: 0.45rem;
        padding-right: 0.45rem;
        padding-top: 0.4rem;
    }
    section[data-testid="stSidebar"] .block-container {
        padding-top: 0.0rem !important;
        padding-bottom: 0.4rem !important;
    }
    html, body, [class*="css"] {
        font-size: 14px;
    }
    .app-main-title {
        font-size: 1.35rem;
        line-height: 1.15;
        margin-top: 0.1rem;
    }
    .section-title {
        font-size: 1.2rem;
    }
    .sidebar-filter-title {
        font-size: 1.38rem;
        margin: -0.48rem 0 0.28rem 0;
    }
    div[data-testid="stMetric"] {
        min-height: 52px !important;
        height: 52px !important;
        padding: 0.22rem 0.5rem !important;
    }
    div[data-testid="stMetricLabel"] {
        font-size: 0.66rem !important;
    }
    div[data-testid="stMetricValue"] {
        font-size: 0.88rem !important;
    }
    div[data-baseweb="select"] {
        min-height: 52px !important;
    }
    div[data-baseweb="select"] > div {
        min-height: 52px !important;
        height: 52px !important;
    }
    div[data-baseweb="select"] div[class*="valueContainer"] {
        min-height: 52px !important;
        height: 52px !important;
    }

    section[data-testid="stSidebar"] div[data-baseweb="select"] div[class*="singleValue"],
    section[data-testid="stSidebar"] div[data-baseweb="select"] div[class*="placeholder"],
    section[data-testid="stSidebar"] div[data-baseweb="select"] input {
        font-size: 0.90rem !important;
    }
}
</style>
""", unsafe_allow_html=True)


# ══════════════════════════════════════════════════════════
# 공통 유틸
# ══════════════════════════════════════════════════════════
def calc_table_height(df, min_rows=3, max_rows=18, row_px=35, header_px=38):
    if df is None or len(df) == 0:
        rows = min_rows
    else:
        rows = max(min_rows, min(len(df), max_rows))
    return header_px + rows * row_px


def safe_make_product_label(df):
    temp = df.copy()
    if "품목코드" not in temp.columns:
        temp["품목코드"] = ""
    if "품목명(공식)" not in temp.columns:
        temp["품목명(공식)"] = ""

    temp["품목코드"] = temp["품목코드"].astype(str)
    temp["품목명(공식)"] = to_text_series(temp["품목명(공식)"])

    temp["품목표시"] = np.where(
        temp["품목명(공식)"].str.strip() != "",
        temp["품목코드"] + " | " + temp["품목명(공식)"],
        temp["품목코드"]
    )
    return temp


def join_unique_width_text(series):
    vals = []
    for x in pd.unique(series.dropna()):
        try:
            xf = float(x)
            vals.append(str(int(xf)) if xf.is_integer() else str(xf))
        except Exception:
            sx = str(x).strip()
            if sx:
                vals.append(sx)
    return ", ".join(vals)


def parse_numeric_text_input(value, default=0.0):
    if value is None:
        return float(default)
    try:
        cleaned = str(value).strip().replace(',', '')
        if cleaned == '':
            return float(default)
        return float(cleaned)
    except Exception:
        return float(default)


def format_number_text(value, decimals=0):
    try:
        num = float(value)
    except Exception:
        num = 0.0
    if decimals <= 0:
        return f"{int(round(num, 0)):,}"
    return f"{num:,.{int(decimals)}f}"


def to_text_series(series, strip=False):
    if series is None:
        return pd.Series(dtype="string")
    try:
        out = series.astype("string")
    except Exception:
        out = pd.Series(series).astype("string")
    out = out.fillna("")
    if strip:
        out = out.str.strip()
    return out


def init_formatted_input_state(key, default_value, decimals=0):
    if key not in st.session_state:
        st.session_state[key] = format_number_text(default_value, decimals)


def normalize_numeric_session_state(key, decimals=0, default=0.0):
    current = st.session_state.get(key, "")
    parsed = parse_numeric_text_input(current, default)
    st.session_state[key] = format_number_text(parsed, decimals)


def formatted_numeric_text_input(label, default_value, key, decimals=0, help_text=None):
    init_formatted_input_state(key, default_value, decimals)
    return st.text_input(
        label,
        key=key,
        help=help_text,
        on_change=normalize_numeric_session_state,
        args=(key, decimals, default_value),
    )


def build_filtered_recent_snapshot(df, group_cols, include_width_history=False, width_group_cols=None):
    base_cols = list(group_cols or [])
    extra_cols = ["최근날짜", "최근단가"]
    if include_width_history:
        extra_cols.append("가로폭이력")

    if df is None or df.empty or not base_cols:
        return pd.DataFrame(columns=base_cols + extra_cols)

    work = df.copy()
    if "날짜" in work.columns:
        work["날짜"] = pd.to_datetime(work["날짜"], errors="coerce")
    else:
        work["날짜"] = pd.NaT

    if "단가(원/M2)" in work.columns:
        work["단가(원/M2)"] = pd.to_numeric(work["단가(원/M2)"], errors="coerce")

    sort_cols = [c for c in base_cols if c in work.columns] + ["날짜"]
    work = work.sort_values(sort_cols, kind="mergesort")

    latest_keys = work.groupby(base_cols, as_index=False, dropna=False).tail(1)[base_cols].copy()
    latest_keys = latest_keys.drop_duplicates(subset=base_cols, keep="last")
    positive_work = _positive_price_frame(work)
    if not positive_work.empty:
        latest_price = (
            positive_work.groupby(base_cols, as_index=False, dropna=False)
            .tail(1)[base_cols + [c for c in ["날짜", "단가(원/M2)"] if c in positive_work.columns]]
            .rename(columns={"날짜": "최근날짜", "단가(원/M2)": "최근단가"})
        )
        latest = latest_keys.merge(latest_price, on=base_cols, how="left")
    else:
        latest = latest_keys.copy()
        latest["최근날짜"] = pd.NaT
        latest["최근단가"] = np.nan

    if "최근날짜" in latest.columns:
        latest["최근날짜"] = pd.to_datetime(latest["최근날짜"], errors="coerce").dt.strftime("%Y-%m-%d")
        latest["최근날짜"] = latest["최근날짜"].fillna("")

    if include_width_history:
        hist_group_cols = [c for c in (width_group_cols or base_cols) if c in work.columns]
        if hist_group_cols and "가로폭(mm)" in work.columns:
            width_hist = (
                work.groupby(hist_group_cols, dropna=False)["가로폭(mm)"]
                .apply(join_unique_width_text)
                .reset_index()
                .rename(columns={"가로폭(mm)": "가로폭이력"})
            )
            latest = latest.merge(width_hist, on=hist_group_cols, how="left")
        else:
            latest["가로폭이력"] = ""

    return latest


def build_customer_history_table(q_input):
    """선택한 품목 1개에 대한 거래처별 출고 이력 요약 (신규 섹션 전용).

    👥 거래처별 검색 탭과 동일한 계산식(그룹집계 + 최근 스냅샷 + 재단구분/기준폭 이력 병합)을
    사용하되, 탭 코드와 분리된 전용 함수로 제공해 기존 탭 로직에는 영향을 주지 않는다.
    품목 1개분의 작은 데이터만 넣어 계산하도록 설계되어 고속 모드에서도 추가 부하가 거의 없다.
    """
    if q_input is None or q_input.empty:
        return pd.DataFrame()

    q1 = q_input.copy()
    if "날짜" in q1.columns:
        q1["월"] = pd.to_datetime(q1["날짜"], errors="coerce").dt.strftime("%Y-%m")
    else:
        q1["월"] = ""

    for c in ["거래처", "품목코드", "점착제코드", "점착제명", "재단구분"]:
        if c in q1.columns:
            q1[c] = to_text_series(q1[c])

    key_cols = [c for c in ["거래처", "품목코드", "점착제코드", "점착제명"] if c in q1.columns]
    if not key_cols:
        return pd.DataFrame()

    history_group_cols = [c for c in ["거래처", "품목코드"] if c in q1.columns]

    latest_info = build_filtered_recent_snapshot(
        q1,
        key_cols,
        include_width_history=True,
        width_group_cols=history_group_cols,
    )
    cut_history = build_group_history_frame(q1, history_group_cols, "재단구분", "재단구분")
    base_width_history = build_group_history_frame(q1, history_group_cols, "기준폭", "기준폭이력")

    g = (
        q1.groupby(key_cols, dropna=False)
        .agg(
            출고횟수=("수량(M2)", "count"),
            총량_M2=("수량(M2)", "sum"),
            매출액=("금액(원)", "sum"),
            개월수=("월", "nunique"),
        )
        .reset_index()
    )
    g = g.merge(latest_info, on=key_cols, how="left")
    g["월평균_출고량"] = np.where(g["개월수"] > 0, g["총량_M2"] / g["개월수"], np.nan)
    g["월평균_매출"] = np.where(g["개월수"] > 0, g["매출액"] / g["개월수"], np.nan)
    if not cut_history.empty:
        g = g.merge(cut_history, on=history_group_cols, how="left")
    if not base_width_history.empty:
        g = g.merge(base_width_history, on=history_group_cols, how="left")

    g["가중평균단가"] = np.where(g["총량_M2"] > 0, (g["매출액"] / g["총량_M2"]).round(0), 0)

    # 마지막 컬럼: 가중평균단가 대신 담당자 (그룹별 가장 최근 출고 담당자)
    _mgr_map = build_latest_manager_map(q1, on_cols=tuple(key_cols))
    if not _mgr_map.empty:
        g = g.drop(columns=["담당자"], errors="ignore").merge(_mgr_map, on=key_cols, how="left")
    else:
        g["담당자"] = ""
    g["담당자"] = g["담당자"].fillna("")

    ordered_cols = [
        "거래처", "품목코드", "점착제코드", "점착제명", "재단구분", "기준폭이력", "가로폭이력",
        "최근날짜", "최근단가", "출고횟수", "월평균_출고량", "월평균_매출",
        "총량_M2", "매출액", "담당자"
    ]
    ordered_cols = [c for c in ordered_cols if c in g.columns]
    sc = [c for c in ["거래처", "품목코드"] if c in g.columns]
    out = g[ordered_cols].sort_values(sc) if sc else g[ordered_cols]
    return out.reset_index(drop=True)


def build_similar_product_history_frame(q_scope, base_product_code, cost_lookup_df, rate_map=None, default_rule_date=None):
    """[견적 레퍼런스(업체별)] 탭 전용: 기준 견적 품목과 원지(원지군)가 같은 유사품목(이형지/점착제 대체 포함)의
    거래처×품목코드×재단구분 단위 출고이력 요약을 생성합니다.

    - 기존 탭 로직에는 영향을 주지 않는 독립 함수 (탭 코드에서만 호출)
    - 1행 = 거래처 × 품목코드 × 재단구분 (롤:사이즈/롤:평판 등 단가가 다른 재단구분만 행 분리)
    - 레퍼런스단가는 apply_quote_price_adjustments와 동일 기준: 최근 출고일의 단가 1건,
      최근 출고일이 단가인상기준일 이전이면 적용인상률을 반영 → 행당 단가 1개만 산출
    - 원지/이형지 판별: BOM_제조원가(cost_lookup) 우선, 없으면 원지명 접두사 매칭으로 품목코드 분해
    """
    cols_out = [
        "품목명(품목코드)", "거래처", "품목코드", "품목명(공식)", "이형지", "점착제코드", "매칭구분",
        "재단구분", "기준폭", "길이(m)", "기준폭이력", "가로폭이력", "최근날짜", "최근단가",
        "단가인상기준일", "적용인상률(%)", "레퍼런스단가", "출고횟수", "월평균_출고량", "월평균_매출", "담당자",
    ]

    def _empty():
        return pd.DataFrame(columns=cols_out)

    if q_scope is None or q_scope.empty:
        return _empty()

    df = q_scope.copy()
    required_cols = {"날짜", "품목코드", "거래처", "수량(M2)", "금액(원)"}
    if not required_cols.issubset(set(df.columns)):
        return _empty()

    df["날짜"] = pd.to_datetime(df["날짜"], errors="coerce")
    df = df[df["날짜"].notna()].copy()
    if df.empty:
        return _empty()
    df["월"] = df["날짜"].dt.strftime("%Y-%m")

    for c in ["품목코드", "거래처", "점착제코드", "점착제명", "재단구분", "품목명(공식)"]:
        if c not in df.columns:
            df[c] = ""
        df[c] = to_text_series(df[c], strip=True).astype(str).str.strip()
    for c in ["기준폭", "가로폭(mm)", "길이(m)"]:
        if c not in df.columns:
            df[c] = np.nan
        df[c] = pd.to_numeric(df[c], errors="coerce")
    if "단가(원/M2)" in df.columns:
        df["단가(원/M2)"] = pd.to_numeric(df["단가(원/M2)"], errors="coerce")
        df = df[df["단가(원/M2)"].notna() & (df["단가(원/M2)"] > 0)].copy()
    if df.empty:
        return _empty()

    base_code = str(base_product_code or "").strip()

    # ── 품목코드 → (원지, 이형지) 판별: BOM 우선, 없으면 원지명 접두사 매칭 ──
    cost_idx = {}
    if cost_lookup_df is not None and not cost_lookup_df.empty and "품목코드" in cost_lookup_df.columns:
        _cl = cost_lookup_df.copy()
        _cl["품목코드"] = to_text_series(_cl["품목코드"], strip=True).astype(str).str.strip()
        for _, r in _cl.iterrows():
            cost_idx.setdefault(r["품목코드"], r)
    paper_names = []
    if cost_lookup_df is not None and not cost_lookup_df.empty and "원지" in cost_lookup_df.columns:
        paper_names = sorted(
            {str(v).strip() for v in cost_lookup_df["원지"].dropna().tolist()
             if str(v).strip() and str(v).strip().lower() not in ("nan", "none")},
            key=len, reverse=True,
        )
    base_cost = cost_idx.get(base_code)

    def _split_code(code):
        code = str(code or "").strip()
        if code in cost_idx:
            r = cost_idx[code]
            return str(r.get("원지", "") or "").strip(), str(r.get("이형지", "") or "").strip()
        family = code.split("/")[0].strip()
        for pn in paper_names:
            if pn and family.startswith(pn):
                return pn, family[len(pn):].strip()
        if base_cost is not None:
            bp = str(base_cost.get("원지", "") or "").strip()
            if bp and family.startswith(bp):
                return bp, family[len(bp):].strip()
        return (family[:4], family[4:].strip()) if len(family) > 4 else (family, "")

    code_split = {c: _split_code(c) for c in df["품목코드"].unique()}
    # 견적 기준품목이 선택 업체에 출고된 적이 없어도 사양은 판별할 수 있어야 합니다.
    base_paper, base_liner = _split_code(base_code)
    base_adh_part = base_code.split("/")[-1].strip() if "/" in base_code else ""
    if not base_paper:
        return _empty()

    sim = df[df["품목코드"].map(lambda c: code_split.get(c, ("", ""))[0]) == base_paper].copy()
    if sim.empty:
        return _empty()

    def _match_label(code):
        code = str(code or "").strip()
        if code == base_code:
            return "동일 사양(기준품목)"
        liner = code_split.get(code, ("", ""))[1]
        adh_part = code.split("/")[-1].strip() if "/" in code else ""
        liner_diff = bool(base_liner) and liner != base_liner
        adh_diff = bool(base_adh_part) and adh_part != base_adh_part
        if liner_diff and adh_diff:
            return "이형지+점착제 대체"
        if liner_diff:
            return "이형지 대체"
        if adh_diff:
            return "점착제 대체"
        return "동일 사양"

    # ── 그룹 집계: 거래처 × 품목코드 × 재단구분 ──
    grp_cols = ["거래처", "품목코드", "재단구분"]
    sim = sim.sort_values("날짜", kind="mergesort")
    g = (
        sim.groupby(grp_cols, dropna=False)
        .agg(
            출고횟수=("수량(M2)", "count"),
            총량_M2=("수량(M2)", "sum"),
            매출액=("금액(원)", "sum"),
            개월수=("월", "nunique"),
        )
        .reset_index()
    )
    recent = (
        sim.groupby(grp_cols, dropna=False, as_index=False)
        .tail(1)[grp_cols + ["날짜", "단가(원/M2)", "기준폭", "길이(m)"]]
        .rename(columns={"날짜": "최근날짜", "단가(원/M2)": "최근단가"})
    )
    g = g.merge(recent, on=grp_cols, how="left")
    g["월평균_출고량"] = np.where(g["개월수"] > 0, g["총량_M2"] / g["개월수"], np.nan)
    g["월평균_매출"] = np.where(g["개월수"] > 0, g["매출액"] / g["개월수"], np.nan)

    # 기준폭이력 / 가로폭이력 (품목검색 탭과 동일 방식: 실제 출고값을 콤마로 나열)
    _bw = build_group_history_frame(sim[sim["기준폭"].notna()], grp_cols, "기준폭", "기준폭이력")
    _gw = build_group_history_frame(sim[sim["가로폭(mm)"].notna()], grp_cols, "가로폭(mm)", "가로폭이력")
    if not _bw.empty:
        g = g.merge(_bw, on=grp_cols, how="left")
    else:
        g["기준폭이력"] = ""
    if not _gw.empty:
        g = g.merge(_gw, on=grp_cols, how="left")
    else:
        g["가로폭이력"] = ""

    # 메타 (품목명/점착제코드) + 매칭구분 + 담당자
    meta = sim.sort_values("날짜", kind="mergesort").groupby(grp_cols, dropna=False, as_index=False).tail(1)[
        grp_cols + ["품목명(공식)", "점착제코드", "점착제명"]
    ]
    g = g.merge(meta, on=grp_cols, how="left")
    g["원지"] = g["품목코드"].map(lambda c: code_split.get(c, ("", ""))[0])
    g["이형지"] = g["품목코드"].map(lambda c: code_split.get(c, ("", ""))[1])
    g["매칭구분"] = g["품목코드"].map(_match_label)
    _mgr_map = build_latest_manager_map(sim, on_cols=("품목코드", "거래처"))
    if not _mgr_map.empty:
        g = g.drop(columns=["담당자"], errors="ignore").merge(_mgr_map, on=["품목코드", "거래처"], how="left")
    else:
        g["담당자"] = ""
    g["담당자"] = g["담당자"].fillna("")

    # ── 레퍼런스단가 (행당 1개): 견적 레퍼런스 탭과 동일한 인상 반영 기준 ──
    rule_codes = set(sim["품목코드"].unique().tolist()) | ({base_code} if base_code else set())
    rules_df = build_sheet_rate_rules(rule_codes, rate_map or {}, default_rule_date)
    g = apply_quote_price_adjustments(g, rules_df, default_date=default_rule_date, target_product_code=base_code)

    g["최근날짜"] = pd.to_datetime(g["최근날짜"], errors="coerce").dt.strftime("%Y-%m-%d").fillna("")
    g["품목명(품목코드)"] = np.where(
        g["품목명(공식)"].str.strip() != "",
        g["품목명(공식)"] + "(" + g["품목코드"] + ")",
        g["품목코드"],
    )

    ordered_cols = [c for c in cols_out if c in g.columns]
    g = g[ordered_cols].sort_values(["거래처", "품목코드", "재단구분"], kind="mergesort")
    return g.reset_index(drop=True)


def clean_and_safe_display(
    df,
    height=None,
    key=None,
    editable=False,
    pinned_cols=None,
    text_cols=None,
    disabled_cols=None,
    column_width_overrides=None,
    center_cols=None,
    selection_key=None,
    selection_mode="single-row",
):
    if df is None:
        df = pd.DataFrame()

    display_df = df.copy().reset_index(drop=True)
    display_df.columns = [str(c) for c in display_df.columns]

    pinned_cols = [str(c) for c in (pinned_cols or [])]
    text_cols = set(str(c) for c in (text_cols or []))
    disabled_cols = disabled_cols if disabled_cols is not None else False
    column_width_overrides = column_width_overrides or {}
    center_cols = set(str(c) for c in (center_cols or []))

    def _normalize_width(val):
        if val is None:
            return None
        if isinstance(val, str):
            low = val.strip().lower()
            if low in ["small", "medium", "large"]:
                return low
            try:
                return int(float(low))
            except Exception:
                return None
        if isinstance(val, (int, float, np.integer, np.floating)):
            return int(val)
        return None

    normalized_widths = {
        str(k): _normalize_width(v)
        for k, v in column_width_overrides.items()
        if _normalize_width(v) is not None
    }

    if display_df.empty:
        empty_height = calc_table_height(display_df)
        if editable and key:
            return st.data_editor(
                display_df,
                use_container_width=True,
                hide_index=True,
                key=key,
                disabled=disabled_cols,
                height=empty_height,
            )
        st.dataframe(display_df, use_container_width=True, hide_index=True, height=empty_height)
        return None

    for col in display_df.columns:
        s = display_df[col]

        if pd.api.types.is_datetime64_any_dtype(s):
            display_df[col] = pd.to_datetime(s, errors="coerce").dt.strftime("%Y-%m-%d")
            display_df[col] = display_df[col].fillna("")
            continue

        if pd.api.types.is_numeric_dtype(s) and col not in text_cols:
            display_df[col] = pd.to_numeric(s, errors="coerce")
            display_df[col] = display_df[col].replace([np.inf, -np.inf], np.nan).fillna(0)
            continue

        display_df[col] = s.astype(str)
        display_df[col] = display_df[col].replace(
            ["nan", "NaN", "None", "<NA>", "NaT"], ""
        )
        display_df[col] = display_df[col].fillna("")

    column_config = {}
    fixed_text_like_cols = {
        "거래처", "품목코드", "품목명(공식)", "품목표시", "점착제코드", "점착제명",
        "최근날짜", "가로폭이력", "분석_내역", "AI분석", "업체성향", "최근추세",
        "월", "구분", "월표기", "연도", "대표구분", "반품원인", "주요반품원인",
        "원인추정", "감소원인", "증가원인", "비고", "AI반품분석", "담당부서", "영업담당부서", "담당자",
        "진행현황", "최근진행현황", "분석대상"
    }

    compact_small_cols = {
        "순위", "AI_평가점수", "AI_우선순위점수", "감소규모점수", "추세하락점수",
        "품목감소점수", "품목하락점수", "품목증가점수", "품목수", "전반부_품목수", "후반부_품목수",
        "출고횟수", "거래처수", "총출고횟수", "개월수", "선택거래처수", "최근월출고횟수", "최근월활성고객수",
        "증가고객사수", "감소고객사수", "지속출고개월수"
    }
    compact_medium_cols = {
        "가로폭(mm)", "수량(M2)", "단가(원/M2)", "금액(원)", "총판매량", "총매출액",
        "전체_매출액", "전반부_평균매출", "후반부_평균매출", "평균증감액", "실제감소액", "실제증가액",
        "최근단가", "최근월매출", "최근월환산매출", "최근월증가금액", "하락률(%)", "증가율(%)",
        "최근월증가율(%)", "변화율(%)", "반품율(%)", "반품금액",
        "총매출", "총판매량", "월평균_매출", "월평균_출고량", "총량_M2", "증가금액", "직전월매출"
    }

    for col in display_df.columns:
        pinned = col in pinned_cols
        manual_width = normalized_widths.get(col)

        if col in text_cols or col in fixed_text_like_cols:
            width_value = "medium"
            if col in ["거래처", "품목코드", "점착제코드", "점착제명", "최근날짜", "최근일자", "진행현황", "분석대상"]:
                width_value = "small"
            if col in [
                "품목명(공식)", "품목표시", "가로폭이력", "분석_내역",
                "AI분석", "원인추정", "감소원인", "증가원인", "비고", "주요반품원인", "AI반품분석"
            ]:
                width_value = "large"

            if manual_width is not None:
                width_value = manual_width

            if col in center_cols:
                # 가운데 정렬 (구버전 Streamlit 미지원 시 TypeError → 기본 정렬 폴백)
                try:
                    column_config[col] = st.column_config.TextColumn(
                        col,
                        width=width_value,
                        pinned=pinned,
                        alignment="center",
                    )
                except TypeError:
                    column_config[col] = st.column_config.TextColumn(
                        col,
                        width=width_value,
                        pinned=pinned,
                    )
            else:
                column_config[col] = st.column_config.TextColumn(
                    col,
                    width=width_value,
                    pinned=pinned,
                )
            continue

        if pd.api.types.is_numeric_dtype(display_df[col]):
            num_width = "medium"
            if col in compact_small_cols:
                num_width = "small"
            elif col in compact_medium_cols:
                num_width = "medium"

            if manual_width is not None:
                num_width = manual_width

            if any(k in col for k in ["하락률", "증감률", "증가율", "이익률", "비율", "변화율", "할인률", "인하률", "인하율", "CV", "반품율"]):
                column_config[col] = st.column_config.NumberColumn(col, format="%,.1f", pinned=pinned, width=num_width)
            elif any(k in col for k in ["M2", "수량", "판매량", "총량", "출고량"]):
                column_config[col] = st.column_config.NumberColumn(col, format="%,.1f", pinned=pinned, width=num_width)
            elif any(k in col for k in ["점수", "AI", "우선순위", "통계", "종합"]):
                column_config[col] = st.column_config.NumberColumn(col, format="%,.1f", pinned=pinned, width=num_width)
            elif any(k in col for k in ["단가", "금액", "매출", "총매출", "평균", "원"]):
                column_config[col] = st.column_config.NumberColumn(col, format="%,.0f", pinned=pinned, width=num_width)
            else:
                column_config[col] = st.column_config.NumberColumn(col, format="%,.0f", pinned=pinned, width=num_width)
        else:
            width_value = manual_width if manual_width is not None else "medium"
            column_config[col] = st.column_config.TextColumn(col, width=width_value, pinned=pinned)

    final_height = height if height is not None else calc_table_height(display_df)

    if editable and key:
        safe_editor_df = display_df.copy()

        for col in safe_editor_df.columns:
            if col in text_cols or col in fixed_text_like_cols:
                safe_editor_df[col] = safe_editor_df[col].astype(str).fillna("")
            else:
                tmp = pd.to_numeric(safe_editor_df[col], errors="coerce")
                if tmp.notna().sum() > 0:
                    safe_editor_df[col] = tmp.fillna(0)
                else:
                    safe_editor_df[col] = safe_editor_df[col].astype(str).fillna("")

        return st.data_editor(
            safe_editor_df,
            column_config=column_config,
            use_container_width=True,
            height=final_height,
            num_rows="fixed",
            key=key,
            hide_index=True,
            disabled=disabled_cols,
        )

    if selection_key:
        selection_event = st.dataframe(
            display_df,
            column_config=column_config,
            use_container_width=True,
            height=final_height,
            hide_index=True,
            key=selection_key,
            on_select="rerun",
            selection_mode=selection_mode,
        )
        return selection_event

    st.dataframe(
        display_df,
        column_config=column_config,
        use_container_width=True,
        height=final_height,
        hide_index=True,
    )
    return None


def render_banded_table(
    df,
    title=None,
    height=None,
    pinned_cols=None,
    text_cols=None,
    column_width_overrides=None,
):
    if title:
        st.markdown(title)

    if df is None or df.empty:
        clean_and_safe_display(
            pd.DataFrame(),
            height=height,
            pinned_cols=pinned_cols,
            text_cols=text_cols,
            column_width_overrides=column_width_overrides,
        )
        return

    temp = df.copy().reset_index(drop=True)
    temp.columns = [str(c) for c in temp.columns]

    if "품목코드" not in temp.columns:
        clean_and_safe_display(
            temp,
            height=height,
            pinned_cols=pinned_cols,
            text_cols=text_cols,
            column_width_overrides=column_width_overrides,
        )
        return

    item_order = temp["품목코드"].astype(str).fillna("").drop_duplicates().tolist()
    shade_map = {
        item: ("background-color: rgba(0,0,0,0.04);" if i % 2 == 1 else "")
        for i, item in enumerate(item_order)
    }

    def _row_style(row):
        key = str(row.get("품목코드", ""))
        return [shade_map.get(key, "")] * len(row)

    styled = temp.style.apply(_row_style, axis=1)

    num_format = {}
    for c in temp.columns:
        if any(k in c for k in ["M2", "수량", "판매량", "총량", "출고량"]):
            num_format[c] = "{:,.1f}"
        elif any(k in c for k in ["단가", "금액", "매출", "총매출", "평균", "원"]):
            num_format[c] = "{:,.0f}"
        elif any(k in c for k in ["하락률", "증감률", "증가율", "이익률", "비율", "변화율", "CV", "점수", "반품율"]):
            num_format[c] = "{:,.1f}"
        else:
            if pd.api.types.is_numeric_dtype(temp[c]):
                num_format[c] = "{:,.0f}"

    if num_format:
        styled = styled.format(num_format)

    final_height = height if height is not None else calc_table_height(temp, max_rows=20)
    st.dataframe(styled, use_container_width=True, height=final_height, hide_index=True)


def render_compact_html_table(
    df,
    height=260,
    column_width_overrides=None,
    center_cols=None,
    format_overrides=None,
    font_size="0.84rem",
    empty_message="표시할 데이터가 없습니다.",
):
    if df is None or df.empty:
        st.info(empty_message)
        return

    display_df = df.copy().reset_index(drop=True)
    display_df.columns = [str(c) for c in display_df.columns]
    center_cols = set(str(c) for c in (center_cols or []))
    column_width_overrides = column_width_overrides or {}
    format_overrides = format_overrides or {}

    def _format_value(col, val):
        if col in format_overrides and callable(format_overrides[col]):
            return format_overrides[col](val)
        if val is None or (isinstance(val, float) and np.isnan(val)):
            return ""
        if pd.isna(val):
            return ""
        if isinstance(val, pd.Timestamp):
            return val.strftime("%Y-%m-%d")
        if isinstance(val, (np.integer, int)):
            return f"{int(val):,}"
        if isinstance(val, (np.floating, float)):
            if any(k in str(col) for k in ["율", "%", "속도", "원가", "단가", "M2", "수량", "길이", "제조"]):
                return f"{float(val):,.1f}"
            return f"{float(val):,.0f}"
        return str(val)

    col_defs = []
    for col in display_df.columns:
        width = column_width_overrides.get(col)
        style_width = f"width:{int(width)}px; min-width:{int(width)}px;" if width is not None else ""
        # [최적화] 셀마다 반복 계산하던 수치형 판정/정렬 결정을 컬럼 단위로 1회만 수행
        if col in center_cols:
            _align = 'center'
        else:
            _align = 'right' if pd.api.types.is_numeric_dtype(display_df[col]) else 'left'
        col_defs.append((col, style_width, _align))

    thead_cells = []
    for col, style_width, _ in col_defs:
        thead_cells.append(
            f'<th style="position:sticky; top:0; z-index:2; background:#f8fafc; color:#111827; border-bottom:1px solid #e5e7eb; padding:8px 10px; text-align:center; white-space:normal; {style_width}">{html.escape(str(col))}</th>'
        )

    tbody_rows = []
    # [최적화] display_df.iloc[행] 방식은 행마다 Series 를 새로 만들어 매우 느립니다.
    # itertuples 로 튜플을 순회하도록 바꾸어 렌더링 속도를 크게 개선했습니다(출력 동일).
    _display_view = display_df
    if DISPLAY_MAX_ROWS_FOR_HTML and len(_display_view) > int(DISPLAY_MAX_ROWS_FOR_HTML):
        _display_view = _display_view.head(int(DISPLAY_MAX_ROWS_FOR_HTML))
    for row_idx, row in enumerate(_display_view.itertuples(index=False, name=None)):
        bg = '#ffffff' if row_idx % 2 == 0 else '#fbfdff'
        tds = []
        for (col, style_width, align), raw_val in zip(col_defs, row):
            formatted = html.escape(_format_value(col, raw_val))
            tds.append(
                f'<td style="border-bottom:1px solid #eef2f7; padding:7px 10px; text-align:{align}; vertical-align:middle; white-space:nowrap; overflow:hidden; text-overflow:ellipsis; {style_width}">{formatted}</td>'
            )
        tbody_rows.append(f'<tr style="background:{bg};">{"".join(tds)}</tr>')
    if len(tbody_rows) < len(display_df):
        tbody_rows.append(
            f'<tr><td colspan="{len(col_defs)}" style="padding:8px 10px; text-align:center; color:#64748b; background:#f8fafc;">'
            f'표시 성능을 위해 전체 {len(display_df):,}행 중 상위 {len(tbody_rows):,}행만 표시했습니다.</td></tr>'
        )

    html_table = (
        f'<div style="border:1px solid #e5e7eb; border-radius:12px; overflow:auto; max-height:{int(height)}px; box-shadow:0 1px 2px rgba(15, 23, 42, 0.04);">'
        f'<table style="width:100%; border-collapse:separate; border-spacing:0; table-layout:fixed; font-size:{font_size};">'
        f'<thead><tr>{"".join(thead_cells)}</tr></thead>'
        f'<tbody>{"".join(tbody_rows)}</tbody>'
        '</table></div>'
    )
    st.markdown(html_table, unsafe_allow_html=True)


def sorted_unique(series):
    if series is None:
        return []
    try:
        s = pd.Series(series).dropna().astype(str).str.strip()
        s = s[~s.isin(["", "0", "0.0", "nan", "NaN", "None", "<NA>", "NaT"])]
        vals = list(dict.fromkeys(s.tolist()))
        return sorted(vals, key=lambda x: str(x))
    except Exception:
        return []


# [최적화] HTML 표로 렌더링할 최대 행 수. 0 = 무제한(기존과 동일).
# 대용량 원자료 표에서 메모리/렌더링 속도를 개선하려면 500~2000 사이 값 권장.
DISPLAY_MAX_ROWS_FOR_HTML = 0

CACHE_DATA_LARGE_MAX_ENTRIES = 1
CACHE_DATA_MEDIUM_MAX_ENTRIES = 3


def optimize_dataframe_memory(df, text_threshold=0.6, category_sample_size=4000):
    if df is None or df.empty:
        return df

    out = df.copy()

    for col in out.columns:
        s = out[col]
        if pd.api.types.is_integer_dtype(s):
            out[col] = pd.to_numeric(s, downcast="integer")
        elif pd.api.types.is_float_dtype(s):
            out[col] = pd.to_numeric(s, downcast="float")
        elif pd.api.types.is_object_dtype(s):
            non_null = s.dropna()
            nn_len = len(non_null)
            if nn_len == 0:
                continue

            sample = non_null if nn_len <= category_sample_size else non_null.iloc[:category_sample_size]
            try:
                sample_unique = int(sample.nunique(dropna=True))
            except Exception:
                sample_unique = len(pd.unique(sample))

            filled_ratio = min(1.0, nn_len / max(len(s), 1))
            est_unique_ratio = sample_unique / max(len(sample), 1)

            if nn_len <= 50000 and sample_unique <= min(1000, max(20, int(len(sample) * 0.25))) and est_unique_ratio <= 0.5:
                try:
                    out[col] = s.astype("category")
                    continue
                except Exception:
                    pass

            if filled_ratio >= text_threshold and nn_len <= 120000:
                try:
                    out[col] = s.astype("string")
                except Exception:
                    pass
    return out


def initialize_filter_state(key, default_value):
    if key not in st.session_state:
        if isinstance(default_value, list):
            st.session_state[key] = list(default_value)
        else:
            st.session_state[key] = default_value


def sanitize_multiselect_state(values, options):
    if values is None:
        return []
    option_set = set(options or [])
    return [v for v in values if v in option_set]


def sanitize_date_state(value, min_date=None, max_date=None):
    if value is None:
        return None
    out = value
    if min_date is not None and out < min_date:
        out = min_date
    if max_date is not None and out > max_date:
        out = max_date
    return out


def set_filter_state_pair(applied_key, widget_key, value):
    if isinstance(value, list):
        st.session_state[applied_key] = list(value)
    else:
        st.session_state[applied_key] = value


def get_default_filter_start_date(date_min=None, date_max=None):
    if date_max is None or pd.isna(date_max):
        return date_min.date() if date_min is not None and pd.notna(date_min) else None
    month_anchor = pd.Timestamp(date_max).replace(day=1)
    default_start = (month_anchor - pd.DateOffset(months=13)).date()
    if date_min is not None and pd.notna(date_min):
        return max(date_min.date(), default_start)
    return default_start


def reset_filter_state_defaults(date_min=None, date_max=None, reset_applied=True):
    if reset_applied:
        st.session_state["flt_sel_dept"] = []
        st.session_state["flt_sel_manager"] = []
        st.session_state["flt_sel_cust"] = []
        st.session_state["flt_sel_prod"] = []
        st.session_state["flt_sel_adh"] = []
        st.session_state["flt_has_applied"] = False
    st.session_state["flt_widget_sel_dept"] = []
    st.session_state["flt_widget_sel_manager"] = []
    st.session_state["flt_widget_sel_cust"] = []
    st.session_state["flt_widget_sel_prod"] = []
    st.session_state["flt_widget_sel_adh"] = []
    st.session_state["flt_prod_option_query"] = ""
    st.session_state["flt_adh_option_query"] = ""
    # 상단 스펙 검색 입력값(원지·이형지·점착제)도 함께 초기화
    for _spec_key in (
        "product_search_facestock",
        "product_search_facestock_spec",
        "product_search_liner",
        "product_search_liner_spec",
        "product_search_adhesive",
        "qc2_facestock",
        "qc2_facestock_spec",
        "qc2_liner",
        "qc2_liner_spec",
        "qc2_adhesive",
    ):
        st.session_state[_spec_key] = ""
    default_start_date = get_default_filter_start_date(date_min, date_max)
    if default_start_date is not None:
        if reset_applied:
            st.session_state["flt_start_date"] = default_start_date
        st.session_state["flt_widget_start_date"] = default_start_date
    if date_max is not None and pd.notna(date_max):
        if reset_applied:
            st.session_state["flt_end_date"] = date_max.date()
        st.session_state["flt_widget_end_date"] = date_max.date()


def build_filter_pair_frame(df):
    base = pd.DataFrame(columns=["거래처", "품목코드", "점착제코드"])
    if df is None or df.empty:
        return base

    pair_cols = [c for c in ["거래처", "품목코드", "점착제코드"] if c in df.columns]
    if not pair_cols:
        return base

    pair_df = df[pair_cols].copy()
    for col in ["거래처", "품목코드", "점착제코드"]:
        if col not in pair_df.columns:
            pair_df[col] = ""
        pair_df[col] = to_text_series(pair_df[col], strip=True)

    pair_df = pair_df.drop_duplicates(ignore_index=True)
    return pair_df


@st.cache_data(show_spinner=False, max_entries=64)
def build_option_view(options, query="", selected_values=(), limit=200):
    items = [str(v) for v in (options or []) if pd.notna(v)]
    item_set = set(items)
    selected = [str(v) for v in (selected_values or []) if str(v) in item_set]
    q = str(query or "").strip().lower()

    if q:
        matched_all = [opt for opt in items if q in opt.lower()]
        matched = matched_all[:limit] if limit and len(matched_all) > limit else matched_all
        total_matched = len(matched_all)
    else:
        matched = items
        total_matched = len(items)

    ordered = []
    seen = set()
    for value in selected + matched:
        if value not in seen:
            ordered.append(value)
            seen.add(value)
    return ordered, total_matched


def summarize_filter_selection(values, options=None):
    selected = [str(v) for v in (values or []) if str(v).strip()]
    option_count = len([str(v) for v in (options or []) if str(v).strip()])
    if not selected:
        return "선택 없음"
    first_value = selected[0]
    if len(selected) == 1:
        return first_value
    if option_count > 1 and len(selected) >= option_count:
        return f"전체 {option_count}건 선택"
    return f"{first_value} 외 {len(selected) - 1}건"


def render_filter_multiselect_expander(label, options, key, placeholder="Choose options"):
    current_values = sanitize_multiselect_state(st.session_state.get(key, []), options)
    st.session_state[key] = list(current_values)

    all_key = f"{key}_select_all"
    prev_all_key = f"{key}_select_all_prev"
    option_count = len(options)
    current_all = option_count > 0 and len(current_values) >= option_count

    initialize_filter_state(all_key, current_all)
    initialize_filter_state(prev_all_key, st.session_state.get(all_key, current_all))

    if st.session_state.get(all_key, False) and option_count > 0 and len(current_values) != option_count:
        st.session_state[key] = list(options)
        current_values = list(options)
    elif (not st.session_state.get(all_key, False)) and st.session_state.get(prev_all_key, False) and current_all:
        st.session_state[key] = []
        current_values = []

    st.session_state[prev_all_key] = st.session_state.get(all_key, False)
    summary = summarize_filter_selection(current_values, options)

    with st.expander(f"{label} · {summary}", expanded=False):
        st.caption(f"선택 {len(current_values):,}건 / 표시 옵션 {len(options):,}건")
        st.checkbox(
            "전체 선택",
            key=all_key,
            help="체크하면 모든 옵션을 선택하고 세부 목록은 숨깁니다.",
        )

        if st.session_state.get(all_key, False):
            if option_count > 0 and len(st.session_state.get(key, [])) != option_count:
                st.session_state[key] = list(options)
            st.caption("전체 선택 적용 중입니다. 부분 선택이 필요하면 체크를 해제하세요.")
        else:
            st.multiselect(
                label,
                options,
                key=key,
                placeholder=placeholder,
                label_visibility="collapsed",
            )


PLOTLY_RENDER_CONFIG = {
    "displaylogo": False,
    "responsive": True,
    "scrollZoom": False,
    "modeBarButtonsToRemove": [
        "lasso2d",
        "select2d",
        "autoScale2d",
        "hoverClosestCartesian",
        "hoverCompareCartesian",
        "toggleSpikelines",
    ],
}


def render_plotly_chart(fig, **kwargs):
    if fig is None:
        return
    try:
        uirevision_key = kwargs.get("key", "plotly-global")
        fig.update_layout(uirevision=uirevision_key)
    except Exception:
        pass
    kwargs.setdefault("use_container_width", True)
    kwargs.setdefault("config", PLOTLY_RENDER_CONFIG)
    st.plotly_chart(fig, **kwargs)


def render_balanced_select_metric_row(select_label, options, select_key, metrics, index=0, select_ratio=2.8, metric_ratio=1.0):
    layout = [select_ratio] + [metric_ratio] * max(1, len(metrics))
    cols = st.columns(layout)
    with cols[0]:
        selected_value = st.selectbox(
            select_label,
            options=options,
            index=index,
            key=select_key,
        )

    for col, (label, value) in zip(cols[1:], metrics):
        with col:
            st.markdown("<div style='height: 1.55rem;'></div>", unsafe_allow_html=True)
            st.metric(label, value)
    return selected_value


@st.cache_data(show_spinner=False, max_entries=CACHE_DATA_MEDIUM_MAX_ENTRIES)
def build_sidebar_filter_metadata(df, dept_col=None, manager_col=None):
    dept_options = sorted_unique(df[dept_col]) if dept_col else []
    manager_options = sorted_unique(df[manager_col]) if manager_col else []
    cust_options = sorted_unique(df["거래처"]) if "거래처" in df.columns else []
    prod_options = sorted_unique(df["품목코드"]) if "품목코드" in df.columns else []
    adh_options = sorted_unique(df["점착제코드"]) if "점착제코드" in df.columns else []
    date_min = pd.to_datetime(df["날짜"].min()) if "날짜" in df.columns else None
    date_max = pd.to_datetime(df["날짜"].max()) if "날짜" in df.columns else None
    return dept_options, manager_options, cust_options, prod_options, adh_options, date_min, date_max


@st.cache_data(show_spinner=False, max_entries=64)
def build_cross_filtered_option_sets(df, prod_query="", adh_query="", selected_customers=(), all_customer_options=()):
    if df is None or df.empty:
        return [], []

    work = df.copy()
    for col in ["거래처", "품목코드", "점착제코드"]:
        if col not in work.columns:
            work[col] = ""
        work[col] = to_text_series(work[col], strip=True)

    prod_q = str(prod_query or "").strip().lower()
    adh_q = str(adh_query or "").strip().lower()
    selected_customers = [str(v).strip() for v in (selected_customers or ()) if str(v).strip()]
    all_customer_options = [str(v).strip() for v in (all_customer_options or ()) if str(v).strip()]

    customer_mask = pd.Series(True, index=work.index)
    if selected_customers and (not all_customer_options or len(selected_customers) < len(all_customer_options)):
        customer_mask &= work["거래처"].isin(selected_customers)

    prod_mask = customer_mask.copy()
    if prod_q:
        prod_mask &= work["품목코드"].str.lower().str.contains(prod_q, na=False)
    if adh_q:
        prod_mask &= work["점착제코드"].str.lower().str.contains(adh_q, na=False)

    adh_mask = pd.Series(True, index=work.index)
    if prod_q:
        adh_mask &= work["품목코드"].str.lower().str.contains(prod_q, na=False)
    if adh_q:
        adh_mask &= work["점착제코드"].str.lower().str.contains(adh_q, na=False)

    prod_filtered = work.loc[prod_mask]
    adh_filtered = work.loc[adh_mask]
    prod_candidates = sorted_unique(prod_filtered["품목코드"]) if "품목코드" in prod_filtered.columns else []
    adh_candidates = sorted_unique(adh_filtered["점착제코드"]) if "점착제코드" in adh_filtered.columns else []
    return prod_candidates, adh_candidates


def apply_filters(df, dept_col=None, manager_col=None, sel_dept=None, sel_manager=None, sel_cust=None, sel_prod=None, sel_adh=None, start_ts=None, end_ts=None):
    if df is None or df.empty:
        return pd.DataFrame(columns=df.columns if isinstance(df, pd.DataFrame) else None)

    mask = pd.Series(True, index=df.index)

    if dept_col and sel_dept and dept_col in df.columns:
        mask &= df[dept_col].isin(sel_dept)
    if manager_col and sel_manager and manager_col in df.columns:
        mask &= df[manager_col].isin(sel_manager)
    if sel_cust and "거래처" in df.columns:
        mask &= df["거래처"].isin(sel_cust)
    if sel_prod and "품목코드" in df.columns:
        mask &= df["품목코드"].isin(sel_prod)
    if sel_adh and "점착제코드" in df.columns:
        mask &= df["점착제코드"].isin(sel_adh)
    if start_ts is not None and end_ts is not None and "날짜" in df.columns:
        dates = df["날짜"] if pd.api.types.is_datetime64_any_dtype(df["날짜"]) else pd.to_datetime(df["날짜"], errors="coerce")
        mask &= dates.between(start_ts, end_ts)

    return df.loc[mask].copy()


def exact_or_contains_map(series, alias_df, typ):
    if alias_df is None or alias_df.empty or series is None:
        return pd.Series([None] * len(series), index=series.index)

    df = alias_df.copy()
    if not {"유형", "별칭", "공식코드"} <= set(df.columns):
        return pd.Series([None] * len(series), index=series.index)

    df = df[df["유형"].astype(str) == typ].dropna(subset=["별칭", "공식코드"]).copy()
    if df.empty:
        return pd.Series([None] * len(series), index=series.index)

    df["별칭"] = df["별칭"].astype(str).str.strip()
    df["공식코드"] = df["공식코드"].astype(str).str.strip()
    exact_map = dict(zip(df["별칭"], df["공식코드"]))

    normalized = to_text_series(series, strip=True)
    out = normalized.map(exact_map)

    unresolved = out.isna() & normalized.ne("")
    if unresolved.any():
        alias_pairs = [(a, c) for a, c in zip(df["별칭"].tolist(), df["공식코드"].tolist()) if a]

        def _find_match(value):
            for alias_text, code in alias_pairs:
                if alias_text in value:
                    return code
            return None

        out.loc[unresolved] = normalized.loc[unresolved].map(_find_match)

    return out


def add_year_month_axis(fig, x_dates):
    dt = pd.to_datetime(pd.Series(x_dates), errors="coerce").dropna().sort_values().unique()
    if len(dt) == 0:
        return fig

    dt = pd.to_datetime(dt)
    tickvals = list(dt)
    ticktext = [pd.Timestamp(d).strftime("%m") for d in dt]

    fig.update_xaxes(
        tickmode="array",
        tickvals=tickvals,
        ticktext=ticktext,
        tickangle=0,
        title="",
        showgrid=True,
        zeroline=False,
        automargin=True
    )

    years = sorted(pd.Series(dt).dt.year.unique())
    for y in years:
        year_dates = [d for d in dt if pd.Timestamp(d).year == y]
        if not year_dates:
            continue
        mid = year_dates[len(year_dates) // 2]
        fig.add_annotation(
            x=mid,
            y=-0.20,
            xref="x",
            yref="paper",
            text=str(y),
            showarrow=False,
            font=dict(size=12, color="black"),
        )
        fig.add_vline(
            x=year_dates[0],
            line_width=1,
            line_dash="dot",
            line_color="rgba(120,120,120,0.5)"
        )

    fig.update_layout(margin=dict(l=20, r=40, t=35, b=90))
    return fig


def apply_mobile_friendly_line_layout(fig, x_dates, y_title="판매금액(원)", height=380, y_values=None):
    x_dates = pd.to_datetime(pd.Series(x_dates), errors="coerce").dropna().sort_values()
    fig.update_traces(cliponaxis=False)

    if len(x_dates) > 0:
        x_min = x_dates.min() - pd.Timedelta(days=10)
        x_max = x_dates.max() + pd.Timedelta(days=12)
    else:
        x_min = None
        x_max = None

    # y축 범위를 데이터 기반으로 명시 계산 — 단일점/빈 데이터에서 0·음수로 뭉개지는 것 방지
    _y_vals = []
    if y_values is not None:
        _y_vals = [float(v) for v in pd.to_numeric(pd.Series(list(y_values)), errors="coerce").dropna().tolist()]
    if not _y_vals:
        for _tr in fig.data:
            try:
                _y_vals += [float(v) for v in (getattr(_tr, "y", None) or []) if v is not None and pd.notna(v)]
            except Exception:
                continue
    if _y_vals:
        _y_min, _y_max = float(min(_y_vals)), float(max(_y_vals))
        if _y_min == _y_max:
            _pad = max(1.0, abs(_y_min) * 0.3)
            _y_min, _y_max = _y_min - _pad, _y_max + _pad
        else:
            _pad = (_y_max - _y_min) * 0.12
            _y_min, _y_max = _y_min - _pad, _y_max + _pad
        if _y_min > 0:
            _y_min = 0.0  # 매출은 음수가 없으므로 0부터 시작 (3번째 사진처럼 0 기준 눈금)
        _y_range = [_y_min, _y_max]
    else:
        _y_range = None

    fig.update_layout(
        height=height,
        yaxis_title=y_title,
        yaxis_tickformat=",",
        margin=dict(l=20, r=45, t=35, b=90),
        xaxis=dict(
            automargin=True,
            range=[x_min, x_max] if x_min is not None and x_max is not None else None,
            fixedrange=False
        ),
        yaxis=dict(automargin=True, range=_y_range, tickformat=","),
    )
    return add_year_month_axis(fig, x_dates)


def build_month_axis_frame(months):
    month_list = sorted([str(m) for m in months if pd.notna(m) and str(m).strip() != ""])
    axis_df = pd.DataFrame({"월": month_list})
    if axis_df.empty:
        axis_df["날짜축"] = pd.NaT
        return axis_df
    axis_df["날짜축"] = pd.to_datetime(axis_df["월"] + "-01", errors="coerce")
    axis_df = axis_df.dropna(subset=["날짜축"]).sort_values("날짜축").reset_index(drop=True)
    return axis_df


def align_monthly_series(base_month_df, data_df, value_col):
    if base_month_df is None or base_month_df.empty:
        return pd.DataFrame(columns=["월", "날짜축", value_col])

    out = base_month_df.copy()

    if data_df is None or data_df.empty or value_col not in data_df.columns or "월" not in data_df.columns:
        out[value_col] = 0
        return out

    temp = data_df.copy()
    temp["월"] = temp["월"].astype(str)
    temp = temp.groupby("월", as_index=False)[value_col].sum()
    out = out.merge(temp, on="월", how="left")
    out[value_col] = pd.to_numeric(out[value_col], errors="coerce").fillna(0)
    return out


def sales_to_manwon_label(value):
    if pd.isna(value):
        return ""
    return f"{int(round(float(value) / 10000.0, 0)):,}"


def make_text_position_map(items):
    positions = ["top center", "bottom center", "middle right", "middle left"]
    return {str(item): positions[i % len(positions)] for i, item in enumerate(items)}


def make_indexed_series(df, group_col, value_col, time_col):
    empty_cols = [group_col, time_col, value_col, "지수값"]

    if df is None or len(df) == 0:
        return pd.DataFrame(columns=empty_cols)

    required = {group_col, value_col, time_col}
    if not required.issubset(set(df.columns)):
        return pd.DataFrame(columns=empty_cols)

    temp = df.copy()

    temp[group_col] = temp[group_col].astype(str)
    temp[time_col] = pd.to_datetime(temp[time_col], errors="coerce")
    temp[value_col] = pd.to_numeric(temp[value_col], errors="coerce").fillna(0)

    temp = temp.dropna(subset=[time_col]).copy()
    if temp.empty:
        return pd.DataFrame(columns=empty_cols)

    temp = temp.sort_values([group_col, time_col]).reset_index(drop=True)

    out_frames = []
    for _, sub in temp.groupby(group_col, dropna=False):
        sub = sub[[group_col, time_col, value_col]].copy()

        base_candidates = sub[value_col].replace(0, np.nan).dropna()
        if len(base_candidates) == 0:
            sub["지수값"] = np.nan
        else:
            base = base_candidates.iloc[0]
            if pd.isna(base) or base == 0:
                sub["지수값"] = np.nan
            else:
                sub["지수값"] = (sub[value_col] / base) * 100.0

        out_frames.append(sub)

    if not out_frames:
        return pd.DataFrame(columns=empty_cols)

    result = pd.concat(out_frames, ignore_index=True)

    for col in empty_cols:
        if col not in result.columns:
            result[col] = np.nan

    result = result[empty_cols].copy()
    return result


def should_show_helper_chart(top_product_monthly):
    if top_product_monthly is None or top_product_monthly.empty:
        return False, 0.0

    if "품목표시" not in top_product_monthly.columns or "금액(원)" not in top_product_monthly.columns:
        return False, 0.0

    temp = (
        top_product_monthly.groupby("품목표시", as_index=False)["금액(원)"]
        .sum()
        .rename(columns={"금액(원)": "총매출"})
    )
    temp = temp[temp["총매출"] > 0].copy()

    if len(temp) < 2:
        return False, 0.0

    max_v = temp["총매출"].max()
    min_v = temp["총매출"].min()

    if min_v <= 0:
        return True, np.inf

    ratio = max_v / min_v
    return bool(ratio >= 5), ratio


def calc_cv(series):
    s = pd.to_numeric(pd.Series(series), errors="coerce").dropna()
    if len(s) == 0:
        return 0.0
    m = s.mean()
    if m == 0 or pd.isna(m):
        return 0.0
    return float(s.std(ddof=0) / m)


def calc_slope(values):
    y = pd.to_numeric(pd.Series(values), errors="coerce").fillna(0).values.astype(float)
    if len(y) < 2:
        return 0.0
    if np.all(np.isclose(y, y[0])):
        return 0.0
    x = np.arange(len(y))
    return float(np.polyfit(x, y, 1)[0])


def scale_to_100(series, reverse=False):
    s = pd.to_numeric(pd.Series(series), errors="coerce").fillna(0)
    if len(s) == 0:
        return s
    if s.nunique() <= 1:
        return pd.Series([50.0] * len(s), index=s.index)
    mn, mx = s.min(), s.max()
    if mx == mn:
        out = pd.Series([50.0] * len(s), index=s.index)
    else:
        out = ((s - mn) / (mx - mn)) * 100.0
    if reverse:
        out = 100.0 - out
    return out.clip(0, 100)


def build_color_map(items):
    palette = [
        "#1f77b4", "#d62728", "#2ca02c", "#9467bd", "#ff7f0e",
        "#17becf", "#8c564b", "#e377c2", "#7f7f7f", "#bcbd22"
    ]
    items = [str(x) for x in items]
    return {item: palette[i % len(palette)] for i, item in enumerate(items)}


def build_return_base(df):
    temp = df.copy()
    if "비고" not in temp.columns:
        temp["비고"] = ""

    temp["금액(원)"] = pd.to_numeric(temp["금액(원)"], errors="coerce").fillna(0)
    if "수량(M2)" in temp.columns:
        temp["수량(M2)"] = pd.to_numeric(temp["수량(M2)"], errors="coerce").fillna(0)
    else:
        temp["수량(M2)"] = 0

    if "거래처" in temp.columns:
        temp["거래처"] = temp["거래처"].astype(str).str.strip()

    temp["반품여부_표준"] = temp["금액(원)"] < 0
    temp["반품금액_표준"] = np.where(temp["반품여부_표준"], temp["금액(원)"].abs(), 0)
    temp["반품수량_표준"] = np.where(temp["반품여부_표준"], temp["수량(M2)"].abs(), 0)
    temp["반품원인_표준"] = np.where(
        temp["반품여부_표준"],
        to_text_series(temp["비고"]),
        ""
    )
    return temp


def summarize_return_reason_text(texts):
    vals = [str(x).strip() for x in texts if str(x).strip() not in ["", "nan", "None"]]
    if len(vals) == 0:
        return "반품 사유 기재 없음"

    s = pd.Series(vals)
    top = s.value_counts().head(3)
    return " / ".join([f"{idx}({cnt})" for idx, cnt in top.items()])


def infer_customer_item_decline_reason(row):
    reasons = []

    if row.get("감소금액", 0) > 0:
        reasons.append(f"감소금액 {int(row.get('감소금액', 0)):,}원")
    if row.get("하락률(%)", 0) >= 30:
        reasons.append("하락률 큼")
    if row.get("반품금액", 0) > 0:
        reasons.append("반품 발생")
    if row.get("반품율(%)", 0) >= 5:
        reasons.append("반품 비중 높음")
    if str(row.get("주요반품원인", "")).strip() not in ["", "반품 없음", "반품 사유 기재 없음"]:
        reasons.append("반품 사유 확인 필요")
    if row.get("최근기울기", 0) < 0:
        reasons.append("최근 추세 하락")

    if len(reasons) == 0:
        reasons.append("일반 매출 감소 가능성")

    return " | ".join(reasons)


def infer_ai_return_analysis(row):
    reasons = []
    return_amt = row.get("반품금액", 0)
    return_rate = row.get("반품율(%)", 0)
    reason_text = str(row.get("주요반품원인", "")).strip()

    if return_amt > 0:
        reasons.append(f"반품금액 {int(return_amt):,}원 발생")
    if return_rate >= 5:
        reasons.append(f"반품율 {return_rate:.1f}%로 높음")
    elif return_amt > 0:
        reasons.append(f"반품율 {return_rate:.1f}% 수준")

    lower_reason = reason_text.lower()
    if reason_text not in ["", "반품 없음", "반품 사유 기재 없음"]:
        if any(k in lower_reason for k in ["불량", "기포", "들뜸", "점착", "미부착", "번짐", "오염", "스크래치"]):
            reasons.append("품질/점착 이슈 가능성")
        elif any(k in lower_reason for k in ["취소", "오주문", "변경", "납기", "지연"]):
            reasons.append("주문/납기 이슈 가능성")
        else:
            reasons.append("비고 사유 검토 필요")

    if len(reasons) == 0:
        return "반품 이슈 없음"
    return " | ".join(reasons)


def infer_customer_sales_status(row):
    first_avg = float(row.get("전반부_평균매출", 0) or 0)
    last_avg = float(row.get("후반부_평균매출", 0) or 0)
    slope = float(row.get("기울기", 0) or 0)
    recent_avg_change = float(row.get("최근평균증감", 0) or 0)

    if first_avg <= 0 and last_avg > 0:
        return "신규상승"
    if first_avg > 0 and last_avg <= 0:
        return "거래중단위험"

    if last_avg > first_avg * 1.08 and slope > 0:
        return "상승추세"
    if last_avg < first_avg * 0.92 and slope < 0:
        return "감소추세"
    if recent_avg_change > 0.05:
        return "최근회복"
    if recent_avg_change < -0.05:
        return "최근둔화"
    return "안정"


def infer_customer_sales_analysis(row):
    comments = []

    status = str(row.get("진행현황", "")).strip()
    total_sales = float(row.get("전체_매출액", 0) or 0)
    decline_amt = float(row.get("실제감소액", 0) or 0)
    decline_rate = float(row.get("하락률(%)", 0) or 0)
    slope = float(row.get("기울기", 0) or 0)
    recent_neg_ratio = float(row.get("최근음수비중", 0) or 0)
    product_decline_ratio = float(row.get("품목감소확산도", 0) or 0)
    recent_avg_change = float(row.get("최근평균증감", 0) or 0)
    first_products = int(row.get("전반부_품목수", 0) or 0)
    last_products = int(row.get("후반부_품목수", 0) or 0)

    if status:
        comments.append(f"현재 흐름은 {status}")

    if total_sales >= 100000000:
        comments.append("누적 매출 규모가 큰 핵심 거래처")
    elif total_sales < 5000000:
        comments.append("누적 매출 규모가 작은 편")

    if decline_amt > 0:
        comments.append(f"전반 대비 평균 매출 {int(decline_amt):,}원 감소")
    elif decline_amt < 0:
        comments.append(f"전반 대비 평균 매출 {int(abs(decline_amt)):,}원 증가")

    if decline_rate >= 20:
        comments.append(f"하락률 {decline_rate:.1f}%로 감소폭 큼")
    elif decline_rate <= -20:
        comments.append(f"증가율 {abs(decline_rate):.1f}%로 성장폭 큼")

    if slope < 0:
        comments.append("월별 추세선 기준 하락 방향")
    elif slope > 0:
        comments.append("월별 추세선 기준 상승 방향")

    if recent_neg_ratio >= 0.67:
        comments.append("최근 구간에서 감소가 반복됨")
    elif recent_avg_change > 0.03:
        comments.append("최근 월간 증감은 회복 흐름")

    if product_decline_ratio >= 0.3:
        comments.append("매출 변화가 일부 품목이 아닌 품목 전반으로 확산")
    elif first_products > 0 and last_products > first_products:
        comments.append("거래 품목 수가 확대됨")

    if len(comments) == 0:
        comments.append("전반적으로 거래 흐름 안정")

    return " | ".join(comments[:5])


def get_month_progress_ratio_from_df(df, date_col="날짜"):
    if df is None or df.empty or date_col not in df.columns:
        return 1.0, None, None

    temp = df.copy()
    temp[date_col] = pd.to_datetime(temp[date_col], errors="coerce")
    temp = temp.dropna(subset=[date_col])
    if temp.empty:
        return 1.0, None, None

    latest_dt = temp[date_col].max()
    if pd.isna(latest_dt):
        return 1.0, None, None

    month_start = pd.Timestamp(latest_dt.year, latest_dt.month, 1)
    month_end = month_start + pd.offsets.MonthEnd(1)
    days_in_month = int(month_end.day)
    passed_days = int(latest_dt.day)

    ratio = passed_days / days_in_month if days_in_month > 0 else 1.0
    ratio = max(min(ratio, 1.0), 0.01)

    return ratio, latest_dt, month_end


def resolve_effective_end_timestamp(selected_end_date=None, cutoff_day=20):
    if selected_end_date is None:
        return None, None, True

    end_ts = pd.to_datetime(selected_end_date, errors="coerce")
    if pd.isna(end_ts):
        return None, None, True

    include_current_month = int(end_ts.day) >= int(cutoff_day)
    if include_current_month:
        effective_end_ts = pd.Timestamp(end_ts)
    else:
        current_month_start = pd.Timestamp(end_ts.year, end_ts.month, 1)
        effective_end_ts = current_month_start - pd.Timedelta(microseconds=1)

    effective_month = pd.Timestamp(effective_end_ts).strftime("%Y-%m")
    return effective_end_ts, effective_month, include_current_month


def calc_tsb_expected_demand(values, alpha=0.3, beta=0.3):
    arr = np.array([float(v) if pd.notna(v) else 0.0 for v in values], dtype=float)
    if arr.size == 0:
        return 0.0

    demand = np.maximum(arr, 0.0)
    occurrences = (demand > 0).astype(float)
    p = float(occurrences[0])
    z = float(demand[0]) if occurrences[0] > 0 else 0.0

    for x, occ in zip(demand[1:], occurrences[1:]):
        p = p + beta * (occ - p)
        if occ > 0:
            if z <= 0:
                z = float(x)
            else:
                z = z + alpha * (float(x) - z)

    return float(max(p * z, 0.0))


def calc_decline_trend_features(monthly_values):
    arr = np.array([float(v) if pd.notna(v) else 0.0 for v in monthly_values], dtype=float)
    if arr.size == 0:
        return {
            "보정기울기": 0.0,
            "최근음수비중": 0.0,
            "최근평균증감": 0.0,
            "변곡하락비율": 0.0,
            "TSB예상대비하락": 0.0,
            "간헐수요여부": False,
            "평균출고간격": 1.0,
            "보정방식": "raw",
        }

    s = pd.Series(arr)
    positive_idx = np.where(arr > 0)[0]
    avg_gap = float(np.diff(positive_idx).mean()) if len(positive_idx) >= 2 else 1.0
    zero_ratio = float((arr <= 0).mean())
    intermittent_flag = bool(zero_ratio >= 0.34 or avg_gap >= 2.0)

    rolling2 = s.rolling(2, min_periods=1).sum().to_numpy(dtype=float)
    rolling3 = s.rolling(3, min_periods=1).sum().to_numpy(dtype=float)

    if intermittent_flag and arr.size >= 4:
        base_arr = rolling3
        smoothing_mode = "rolling3"
    elif intermittent_flag and arr.size >= 2:
        base_arr = rolling2
        smoothing_mode = "rolling2"
    else:
        base_arr = arr
        smoothing_mode = "raw"

    corrected_slope = calc_slope(base_arr.tolist())
    recent_window = base_arr[-3:] if base_arr.size >= 3 else base_arr
    recent_trend = pd.Series(recent_window).pct_change().replace([np.inf, -np.inf], np.nan).dropna()
    recent_neg_ratio = float((recent_trend < 0).mean()) if len(recent_trend) > 0 else 0.0
    recent_avg_change = float(recent_trend.mean()) if len(recent_trend) > 0 else 0.0

    if base_arr.size >= 4:
        prev_window = base_arr[-6:-3] if base_arr.size >= 6 else base_arr[:-3]
        prev_mean = float(np.mean(prev_window)) if len(prev_window) > 0 else 0.0
        recent_mean = float(np.mean(base_arr[-3:])) if base_arr.size >= 3 else float(np.mean(base_arr))
        change_point_gap = max(0.0, (prev_mean - recent_mean) / prev_mean) if prev_mean > 0 else 0.0
    else:
        change_point_gap = 0.0

    tsb_expected = calc_tsb_expected_demand(arr)
    recent_mean_raw = float(np.mean(arr[-2:])) if arr.size >= 2 else float(arr[-1])
    expected_gap = max(0.0, (tsb_expected - recent_mean_raw) / tsb_expected) if tsb_expected > 0 else 0.0

    return {
        "보정기울기": float(corrected_slope),
        "최근음수비중": float(recent_neg_ratio),
        "최근평균증감": float(recent_avg_change),
        "변곡하락비율": float(change_point_gap),
        "TSB예상대비하락": float(expected_gap),
        "간헐수요여부": intermittent_flag,
        "평균출고간격": float(avg_gap),
        "보정방식": smoothing_mode,
    }


def infer_decline_suspicion_tags(row):
    tags = []

    return_rate = float(row.get("반품율(%)", 0) or 0)
    product_spread = float(row.get("품목감소확산도", 0) or 0)
    price_change = float(row.get("평균단가변화율(%)", 0) or 0)
    recent_neg_ratio = float(row.get("최근음수비중", 0) or 0)
    recent_avg_change = float(row.get("최근평균증감", 0) or 0)
    change_alert = float(row.get("변곡경보점수", 0) or 0)
    intermittent_flag = bool(row.get("간헐수요여부", False))
    return_reason = str(row.get("주요반품원인", "") or "")
    return_ai = str(row.get("반품분석", "") or "")

    if intermittent_flag:
        tags.append("발주주기형")
    if change_alert >= 3.5 or float(row.get("변곡하락비율", 0) or 0) >= 0.25:
        tags.append("최근 급락 진행형")
    if recent_neg_ratio >= 0.67 and recent_avg_change < -0.08:
        tags.append("하락 지속")
    if return_rate >= 5 or "품질/점착 이슈 가능성" in return_ai or any(k in return_reason for k in ["불량", "기포", "들뜸", "점착", "오염", "스크래치"]):
        tags.append("품질 이슈 의심")
    if product_spread >= 0.35 and return_rate < 3:
        if price_change <= -3:
            tags.append("단가 경쟁 의심")
        else:
            tags.append("경쟁사 전환 의심")

    if not tags:
        tags.append("일반 감소")

    return " | ".join(list(dict.fromkeys(tags)))


def calc_recent_month_increase_score(
    recent_sales,
    prev_sales,
    progress_ratio,
    recent_ship_cnt,
    recent_active_customers,
    recent_slope
):
    recent_sales = float(recent_sales or 0)
    prev_sales = float(prev_sales or 0)
    progress_ratio = float(progress_ratio or 1.0)
    recent_ship_cnt = float(recent_ship_cnt or 0)
    recent_active_customers = float(recent_active_customers or 0)
    recent_slope = float(recent_slope or 0)

    est_recent_full = recent_sales / progress_ratio if progress_ratio > 0 else recent_sales
    increase_amt = max(0.0, est_recent_full - prev_sales)
    increase_rate = ((est_recent_full - prev_sales) / prev_sales * 100.0) if prev_sales > 0 else (100.0 if est_recent_full > 0 else 0.0)

    low_ship_high_growth_bonus = 0.0
    if recent_ship_cnt <= 3 and increase_rate >= 30:
        low_ship_high_growth_bonus = min(25.0, increase_rate * 0.25)

    focused_bulk_bonus = 0.0
    if recent_active_customers <= 2 and increase_rate >= 25:
        focused_bulk_bonus = min(20.0, increase_rate * 0.18)

    return {
        "최근월환산매출": est_recent_full,
        "최근월증가금액": increase_amt,
        "최근월증가율(%)": increase_rate,
        "저출고고증가보너스": low_ship_high_growth_bonus,
        "집중출고보너스": focused_bulk_bonus,
        "최근상승기울기": recent_slope,
    }


def infer_customer_item_growth_reason(row):
    reasons = []

    inc_amt = float(row.get("증가금액", 0) or 0)
    inc_rate = float(row.get("증가율(%)", 0) or 0)
    recent_inc_amt = float(row.get("최근월증가금액", 0) or 0)
    recent_inc_rate = float(row.get("최근월증가율(%)", 0) or 0)
    ship_cnt = float(row.get("최근월출고횟수", 0) or 0)
    active_cust = float(row.get("최근월활성고객수", 0) or 0)
    slope = float(row.get("최근기울기", 0) or 0)
    cont_ship = float(row.get("지속출고개월수", 0) or 0)

    if recent_inc_amt > 0:
        reasons.append(f"최근월 환산 증가 {int(recent_inc_amt):,}원")
    if recent_inc_rate >= 30:
        reasons.append("최근월 증가율 높음")
    if inc_amt > 0:
        reasons.append(f"전반 대비 증가 {int(inc_amt):,}원")
    if inc_rate >= 20:
        reasons.append("전반/후반 증가율 높음")
    if ship_cnt <= 3 and recent_inc_rate >= 30:
        reasons.append("출고횟수 적지만 고증가")
    if active_cust <= 2 and recent_inc_rate >= 25:
        reasons.append("집중형 대량출고 가능성")
    if cont_ship >= 4:
        reasons.append("지속 출고 기반 증가")
    if slope > 0:
        reasons.append("최근 추세 상승")

    if len(reasons) == 0:
        reasons.append("일반 매출 증가")

    return " | ".join(reasons)


def infer_ai_growth_analysis(row):
    comments = []

    recent_inc_amt = float(row.get("최근월증가금액", 0) or 0)
    recent_inc_rate = float(row.get("최근월증가율(%)", 0) or 0)
    total_sales = float(row.get("전체매출액", 0) or 0)
    slope = float(row.get("최근기울기", 0) or 0)
    ship_cnt = float(row.get("최근월출고횟수", 0) or 0)
    active_cust = float(row.get("최근월활성고객수", 0) or 0)
    cont_ship = float(row.get("지속출고개월수", 0) or 0)

    if recent_inc_amt > 0:
        comments.append(f"최근월 환산기준 {int(recent_inc_amt):,}원 증가")
    if recent_inc_rate >= 30:
        comments.append(f"증가율 {recent_inc_rate:.1f}%로 높음")
    elif recent_inc_rate >= 10:
        comments.append(f"증가율 {recent_inc_rate:.1f}%로 양호")

    if ship_cnt <= 3 and recent_inc_rate >= 30:
        comments.append("적은 출고횟수 대비 매출 증가 커서 bulk-like 가능성")
    if active_cust <= 2 and recent_inc_rate >= 25:
        comments.append("소수 고객 중심 집중 출고 가능성")
    if cont_ship >= 4:
        comments.append("지속 출고형 증가 패턴")
    if slope > 0:
        comments.append("월별 추세선 상승")

    if total_sales >= 50000000:
        comments.append("매출 규모도 큰 편")

    if len(comments) == 0:
        comments.append("증가 요인 추가 확인 필요")

    return " | ".join(comments[:5])


def infer_customer_growth_reason(row):
    comments = []

    if float(row.get("실제증가액", 0) or 0) > 0:
        comments.append(f"증가금액 {int(row.get('실제증가액', 0)):,}원")
    if float(row.get("증가율(%)", 0) or 0) >= 20:
        comments.append(f"증가율 {float(row.get('증가율(%)', 0)):.1f}%")
    if float(row.get("최근월증가금액", 0) or 0) > 0:
        comments.append(f"최근월 증가 {int(row.get('최근월증가금액', 0)):,}원")
    if float(row.get("최근월증가율(%)", 0) or 0) >= 20:
        comments.append("최근월 증가율 높음")
    if float(row.get("기울기", 0) or 0) > 0:
        comments.append("상승 추세")
    if float(row.get("품목증가확산도", 0) or 0) >= 0.2:
        comments.append("품목 증가 확산")
    if float(row.get("최근양수비중", 0) or 0) >= 0.5:
        comments.append("최근 상승 지속")

    if not comments:
        comments.append("일반 매출 증가")
    return " | ".join(comments[:5])


def build_latest_manager_map(df, on_cols=("품목코드", "거래처"), manager_col="담당자"):
    """on_cols 키 조합별로 가장 최근 날짜 레코드의 담당자를 담은 DataFrame을 반환합니다."""
    _cols = list(on_cols)
    if df is None or df.empty or manager_col not in df.columns or not set(_cols) <= set(df.columns):
        return pd.DataFrame(columns=_cols + ["담당자"])
    t = df[_cols + [manager_col, "날짜"]].copy()
    t["날짜"] = pd.to_datetime(t["날짜"], errors="coerce")
    for c in _cols:
        t[c] = t[c].astype(str).str.strip()
    t[manager_col] = t[manager_col].fillna("").astype(str).str.strip()
    t[manager_col] = t[manager_col].replace({"": pd.NA, "nan": pd.NA, "None": pd.NA, "NaN": pd.NA})
    t = t.dropna(subset=[manager_col])
    if t.empty:
        return pd.DataFrame(columns=_cols + ["담당자"])
    t = t.sort_values("날짜", kind="mergesort").groupby(_cols, dropna=False).tail(1)
    return t[_cols + [manager_col]].rename(columns={manager_col: "담당자"})


def build_item_increase_rate_map(item_status):
    """품목현황 시트의 품목명별 인상률(%) 맵을 반환합니다. 10% 표기(0.1)와 '10%' 문자열 모두 지원."""
    if item_status is None or item_status.empty:
        return {}
    item_status = item_status.copy()
    item_status.columns = [str(c).strip() for c in item_status.columns]
    if "품목명" not in item_status.columns or "인상률" not in item_status.columns:
        # 제목/빈 행 아래에 헤더가 있는 경우(예: 3행 헤더) 헤더 행을 자동 탐색
        _hdr = None
        for _i in range(min(30, len(item_status))):
            _vals = [str(v).strip() for v in item_status.iloc[_i].tolist()]
            if "품목명" in _vals and "인상률" in _vals:
                _hdr = _i
                break
        if _hdr is None:
            return {}
        _new_cols, _seen = [], {}
        for v in item_status.iloc[_hdr].tolist():
            _n = str(v).strip() if pd.notna(v) else ""
            _seen[_n] = _seen.get(_n, 0) + 1
            _new_cols.append(_n if _seen[_n] == 1 else f"{_n}.{_seen[_n] - 1}")
        item_status = item_status.iloc[_hdr + 1:].copy()
        item_status.columns = _new_cols
    rows = item_status[["품목명", "인상률"]].copy()
    if "품목코드" in item_status.columns:
        rows = rows.assign(_code=item_status["품목코드"])
    else:
        rows = rows.assign(_code=None)
    out = {}
    for _, r in rows.iterrows():
        key = str(r["품목명"]).strip()
        if not key or key.lower() in ("nan", "none"):
            continue
        v = r["인상률"]
        if isinstance(v, str):
            t = v.strip().replace("%", "")
            try:
                val = float(t)
            except ValueError:
                continue
        else:
            try:
                val = float(v)
            except (TypeError, ValueError):
                continue
        if pd.isna(val):
            continue
        if 0.0 < abs(val) <= 1.5:  # 백분율 서식(0.1 = 10%) 자동 판별
            val = val * 100.0
        if key not in out:
            out[key] = {"rate": round(float(val), 2), "code": ("" if pd.isna(r["_code"]) else str(r["_code"]).strip())}
    return out


def lookup_item_increase_rate(product_code, rate_map):
    """품목코드(=품목현황 품목명) 기준 인상률 조회. 정확 일치 → 공백 무시 일치. 없으면 None."""
    if not rate_map:
        return None
    key = str(product_code or "").strip()
    if not key:
        return None
    hit = rate_map.get(key)
    if hit is None:
        norm = "".join(key.split())
        for k, v in rate_map.items():
            if "".join(k.split()) == norm:
                hit = v
                break
    return hit


def build_sheet_rate_rules(product_codes, rate_map, default_date, exclude_codes=()):
    """품목현황 인상률을 품목코드별 인상 규칙 행으로 변환 (대표/특수 레퍼런스 등 다품목 표 연동용)."""
    base_date = pd.to_datetime(default_date, errors="coerce")
    if pd.isna(base_date):
        base_date = pd.Timestamp("2026-04-15")
    excl = {str(c).strip() for c in exclude_codes if str(c).strip()}
    rows = []
    for code in sorted({str(c).strip() for c in product_codes if pd.notna(c) and str(c).strip()}):
        if code in excl:
            continue
        hit = lookup_item_increase_rate(code, rate_map)
        if hit is None:
            continue
        rows.append({"적용구분": "품목코드", "적용값": code, "인상기준일": base_date.date(), "인상률(%)": float(hit["rate"])})
    return pd.DataFrame(rows, columns=["적용구분", "적용값", "인상기준일", "인상률(%)"])


@st.cache_data(show_spinner=False, max_entries=CACHE_DATA_LARGE_MAX_ENTRIES)
def load_excel(file_bytes):
    # calamine is optional: existing deployments still work with openpyxl.
    engine = "calamine" if (
        importlib.util.find_spec("python_calamine") is not None
        and tuple(int(v) for v in pd.__version__.split(".")[:2]) >= (2, 2)
    ) else "openpyxl"
    try:
        xls = pd.ExcelFile(BytesIO(file_bytes), engine=engine)
    except Exception:
        if engine == "openpyxl":
            raise
        xls = pd.ExcelFile(BytesIO(file_bytes), engine="openpyxl")

    cr_text_map = {}
    if xls.engine == "calamine":
        # Resolve escapes against original shared strings instead of rewriting
        # legitimate carriage returns. Ambiguous representations use openpyxl.
        from openpyxl.reader.strings import read_string_table
        with ZipFile(BytesIO(file_bytes)) as archive:
            if "xl/sharedStrings.xml" in archive.namelist():
                with archive.open("xl/sharedStrings.xml") as strings:
                    originals = read_string_table(strings)
                ambiguous = False
                for text in originals:
                    if "\r" in text or "_x000D_" in text:
                        decoded = text.replace("_x000D_", "\r")
                        if decoded in cr_text_map and cr_text_map[decoded] != text:
                            ambiguous = True
                            break
                        cr_text_map[decoded] = text
                if ambiguous:
                    xls.close()
                    xls = pd.ExcelFile(BytesIO(file_bytes), engine="openpyxl")
            else:
                # Inline-string workbooks can contain escaped and literal CRs
                # with the same decoded value. Preserve legacy parsing there.
                xls.close()
                xls = pd.ExcelFile(BytesIO(file_bytes), engine="openpyxl")

    def read_sheet(name, required=True):
        try:
            frame = pd.read_excel(xls, name)
            if xls.engine == "calamine":
                # Preserve the original workbook's representation, including real CRs.
                for col in frame.select_dtypes(include=["object", "string"]).columns:
                    has_cr = frame[col].map(lambda value: isinstance(value, str) and "\r" in value)
                    if has_cr.any():
                        frame.loc[has_cr, col] = frame.loc[has_cr, col].map(
                            lambda value: cr_text_map.get(value, value))
            return frame
        except Exception:
            if required:
                st.error(f"필수 시트가 없습니다: {name}")
                st.stop()
            return pd.DataFrame()

    rec = read_sheet("출고기록")
    alias = read_sheet("별칭맵핑")
    prod = read_sheet("품목마스터", required=False)
    adh = read_sheet("점착제마스터", required=False)
    cust = read_sheet("거래처마스터", required=False)
    bom = read_sheet("BOM_제조원가", required=False)
    raw_cost = read_sheet("원자재_원가", required=False)
    item_status = read_sheet("품목현황", required=False)
    xls.close()

    if rec.empty:
        st.error("출고기록 시트가 비어있습니다.")
        st.stop()

    rec.columns = [str(c).strip() for c in rec.columns]

    if "날짜" in rec.columns:
        rec["날짜"] = pd.to_datetime(rec["날짜"], errors="coerce")

    for c in ["기준폭", "가로폭(mm)", "길이(m)", "수량(M2)", "단가(원/M2)", "금액(원)"]:
        if c in rec.columns:
            rec[c] = pd.to_numeric(rec[c], errors="coerce")

    if "금액(원)" not in rec.columns and {"수량(M2)", "단가(원/M2)"} <= set(rec.columns):
        rec["금액(원)"] = (rec["수량(M2)"] * rec["단가(원/M2)"]).round(0)

    if "비고" not in rec.columns:
        rec["비고"] = ""
    if "재단구분" not in rec.columns:
        rec["재단구분"] = ""

    def normalize(df, col):
        if col in df.columns:
            s = df[col].astype(str).str.strip()
            df[col] = s.replace({
                "": pd.NA, "0": pd.NA, "0.0": pd.NA,
                "nan": pd.NA, "NaN": pd.NA, "None": pd.NA, "<NA>": pd.NA,
            })

    for c in ["거래처", "품목코드", "점착제코드", "품목명_고객표현", "점착제_고객표현", "담당부서", "영업담당부서", "담당자"]:
        if c in rec.columns:
            rec[c] = rec[c].astype(str).str.strip()

    for c in ["품목코드", "점착제코드"]:
        normalize(rec, c)
    normalize(rec, "거래처")

    def map_alias(series, alias_df, typ):
        if alias_df is None or alias_df.empty or series is None:
            return pd.Series([None] * len(series), index=series.index)

        df = alias_df.copy()
        if not {"유형", "별칭", "공식코드"} <= set(df.columns):
            return pd.Series([None] * len(series), index=series.index)

        df = df[df["유형"].astype(str) == typ].dropna(subset=["별칭", "공식코드"])
        al = df["별칭"].astype(str).str.strip().tolist()
        cl = df["공식코드"].astype(str).str.strip().tolist()

        # [최적화] 기존 이중 루프(O(행수 x 별칭수))를 정확일치 dict 매핑으로 전환.
        # 1) 완전일치를 dict 로 O(1) 조회 → 2) 실패한 행만 부분일치 스캔.
        # 별칭 목록 순서를 그대로 유지하므로 반환값은 기존 로직과 동일합니다.
        s = series.astype(str).fillna("").str.strip()
        exact_map = {}
        for a, c in zip(al, cl):
            if a and a not in exact_map:
                exact_map[a] = c

        mapped = s.map(exact_map).astype(object)
        mask = (mapped.isna() & s.ne("")).to_numpy()
        if mask.any():
            pos = np.flatnonzero(mask)
            out = []
            for v in s.to_numpy()[mask]:
                m = None
                for a, c in zip(al, cl):
                    if a and a in v:
                        m = c
                        break
                out.append(m)
            mapped.iloc[pos] = out
        return mapped

    for col, typ in [("품목코드", "품목"), ("점착제코드", "점착제")]:
        src = "품목명_고객표현" if typ == "품목" else "점착제_고객표현"
        if col not in rec.columns or rec[col].isna().any():
            if col not in rec.columns:
                rec[col] = pd.NA
            if src in rec.columns:
                missing = rec[col].isna()
                rec.loc[missing, col] = exact_or_contains_map(rec.loc[missing, src], alias, typ)

    for c in ["품목코드", "점착제코드"]:
        normalize(rec, c)

    if not prod.empty and {"품목코드", "품목명(공식)"} <= set(prod.columns):
        prod_cols = ["품목코드", "품목명(공식)"]
        if "품목비고" in prod.columns:
            prod_cols.append("품목비고")
        rec = rec.merge(prod[prod_cols].drop_duplicates(), on="품목코드", how="left")

    if not adh.empty and {"점착제코드", "점착제명"} <= set(adh.columns):
        rec = rec.merge(
            adh[["점착제코드", "점착제명"]].drop_duplicates(),
            on="점착제코드",
            how="left",
        )

    tmp_cols = [c for c in ["거래처", "품목코드", "날짜", "단가(원/M2)"] if c in rec.columns]
    tmp = rec[tmp_cols].copy() if tmp_cols else pd.DataFrame()
    if not tmp.empty:
        if "거래처" in tmp.columns:
            tmp["거래처"] = tmp["거래처"].fillna("")
        if "품목코드" in tmp.columns:
            tmp["품목코드"] = tmp["품목코드"].fillna("")
        sc = [c for c in ["거래처", "품목코드", "날짜"] if c in tmp.columns]
        tmp = tmp.sort_values(sc, kind="mergesort")

    if not tmp.empty and "단가(원/M2)" in tmp.columns and {"거래처", "품목코드"} <= set(tmp.columns):
        positive_tmp = _positive_price_frame(tmp)
        _t = positive_tmp.groupby(
            ["거래처", "품목코드"], as_index=False, dropna=False
        ).tail(1)
        _ec = ["거래처", "품목코드", "단가(원/M2)"] + (["날짜"] if "날짜" in _t.columns else [])
        _rm = {"단가(원/M2)": "최근단가"}
        if "날짜" in _t.columns:
            _rm["날짜"] = "최근날짜"
        lp = _t[_ec].rename(columns=_rm)
        if "최근날짜" in lp.columns:
            lp["최근날짜"] = pd.to_datetime(lp["최근날짜"], errors="coerce").dt.strftime("%Y-%m-%d")
        rec = rec.merge(lp, on=["거래처", "품목코드"], how="left")

    def join_unique(s):
        vals = []
        for x in pd.unique(s.dropna()):
            try:
                xf = float(x)
                vals.append(str(int(xf)) if xf.is_integer() else str(xf))
            except Exception:
                vals.append(str(x))
        return ", ".join(vals)

    if "가로폭(mm)" in rec.columns and {"거래처", "품목코드"} <= set(rec.columns):
        width_src = rec[["거래처", "품목코드", "가로폭(mm)"]].copy()
        width_src = width_src.dropna(subset=["가로폭(mm)"])
        if not width_src.empty:
            width_src["가로폭_text"] = width_src["가로폭(mm)"].map(lambda x: str(int(float(x))) if pd.notna(x) and float(x).is_integer() else str(x))
            width_src = width_src[["거래처", "품목코드", "가로폭_text"]].drop_duplicates()
            wh = (
                width_src.groupby(["거래처", "품목코드"], dropna=False, observed=True)["가로폭_text"]
                .agg(", ".join)
                .reset_index()
                .rename(columns={"가로폭_text": "가로폭이력"})
            )
            rec = rec.merge(wh, on=["거래처", "품목코드"], how="left")
        else:
            rec["가로폭이력"] = pd.NA
    else:
        rec["가로폭이력"] = pd.NA

    for df in [bom, raw_cost]:
        if df is not None and not df.empty:
            df.columns = [str(c).strip() for c in df.columns]

    rec = optimize_dataframe_memory(rec)
    alias = optimize_dataframe_memory(alias)
    prod = optimize_dataframe_memory(prod)
    adh = optimize_dataframe_memory(adh)
    cust = optimize_dataframe_memory(cust)
    bom = optimize_dataframe_memory(bom)
    raw_cost = optimize_dataframe_memory(raw_cost)

    return rec, alias, prod, adh, cust, bom, raw_cost, item_status




def _weighted_recent_average(values):
    arr = [float(v) for v in values if pd.notna(v)]
    if len(arr) == 0:
        return 0.0
    w = np.arange(1, len(arr) + 1, dtype=float)
    return float(np.dot(arr, w) / w.sum())


def _safe_trend_next(values):
    arr = np.array([float(v) if pd.notna(v) else 0.0 for v in values], dtype=float)
    if arr.size == 0:
        return 0.0
    if arr.size == 1:
        return float(max(arr[-1], 0.0))
    x = np.arange(arr.size, dtype=float)
    slope, intercept = np.polyfit(x, arr, 1)
    return float(max(slope * arr.size + intercept, 0.0))


def _margin_ratio(price, cost):
    try:
        price = float(price)
        cost = float(cost)
    except Exception:
        return np.nan
    if pd.isna(price) or pd.isna(cost) or cost <= 0:
        return np.nan
    return round(((price - cost) / cost) * 100.0, 1)


def _profit_amount(price, cost, qty):
    try:
        price = float(price)
        cost = float(cost)
        qty = float(qty)
    except Exception:
        return np.nan
    if pd.isna(price) or pd.isna(cost) or pd.isna(qty):
        return np.nan
    return (price - cost) * qty


def _fmt_value(v, decimals=0):
    if v is None or pd.isna(v):
        return ""
    return f"{float(v):,.{decimals}f}"


def _fmt_pct(v):
    if v is None or pd.isna(v):
        return ""
    return f"{float(v):,.1f}%"


def _positive_price_frame(df, price_col="단가(원/M2)"):
    if df is None:
        return pd.DataFrame()
    if df.empty or price_col not in df.columns:
        return df.iloc[0:0].copy()
    price = pd.to_numeric(df[price_col], errors="coerce")
    return df[price.notna() & (price > 0)].copy()


@st.cache_data(show_spinner=False, max_entries=4)
def build_cost_lookup(bom_df, raw_df):
    cols = ["품목코드", "제조원가Ⅰ(㎡)", "제조원가Ⅱ(㎡)", "원지", "원지원가", "이형지", "이형지원가", "점착제", "점착제원가", "원자재합계", "합지공정", "합지원가", "합지속도(mpm)", "재단공정", "재단원가", "로스율", "로스원가", "운송판관비"]
    if bom_df is None or bom_df.empty:
        return pd.DataFrame(columns=cols)
    bom = bom_df.copy()
    bom.columns = [str(c).strip() for c in bom.columns]
    for c in ["품목코드", "원지", "이형지", "점착제", "합지공정", "재단공정"]:
        if c not in bom.columns:
            bom[c] = ""
        bom[c] = to_text_series(bom[c], strip=True)
    for c in ["제조원가Ⅰ(㎡)", "제조원가Ⅱ(㎡)", "합지속도(mpm)", "로스율", "운송판관비"]:
        if c not in bom.columns:
            bom[c] = np.nan
        bom[c] = pd.to_numeric(bom[c], errors="coerce")
    if raw_df is None or raw_df.empty:
        out = bom[[c for c in ["품목코드", "제조원가Ⅰ(㎡)", "제조원가Ⅱ(㎡)", "원지", "이형지", "점착제", "합지공정", "합지속도(mpm)", "재단공정", "로스율", "운송판관비"] if c in bom.columns]].copy()
        for c in ["원지원가", "이형지원가", "점착제원가", "원자재합계", "합지원가", "재단원가", "로스원가"]:
            out[c] = np.nan
        return out[cols].drop_duplicates(subset=["품목코드"])
    raw = raw_df.copy()
    raw.columns = [str(c).strip() for c in raw.columns]

    def _make_map(name_col, value_col):
        if name_col not in raw.columns or value_col not in raw.columns:
            return {}
        tmp = raw[[name_col, value_col]].copy().dropna(subset=[name_col])
        tmp[name_col] = to_text_series(tmp[name_col], strip=True)
        tmp[value_col] = pd.to_numeric(tmp[value_col], errors="coerce")
        tmp = tmp[tmp[name_col] != ""]
        tmp = tmp.drop_duplicates(subset=[name_col], keep="first")
        return dict(zip(tmp[name_col], tmp[value_col]))

    paper_map = _make_map("원지", "원지원가(㎡)")
    liner_map = _make_map("이형지", "이형지 원가(㎡)")
    adh_map = _make_map("점착제", "점착제 원가(㎡)")
    lam_map = _make_map("합지", "합지 원가(㎡)")
    cut_map = _make_map("재단", "재단 원가(㎡)")

    bom["원지원가"] = bom["원지"].map(paper_map)
    bom["이형지원가"] = bom["이형지"].map(liner_map)
    bom["점착제원가"] = bom["점착제"].map(adh_map)
    bom["합지원가"] = bom["합지공정"].map(lam_map)
    bom["재단원가"] = bom["재단공정"].map(cut_map)
    bom["원자재합계"] = bom[["원지원가", "이형지원가", "점착제원가"]].sum(axis=1, min_count=1)
    known_sum = bom[["원지원가", "이형지원가", "점착제원가", "합지원가", "재단원가"]].sum(axis=1, min_count=1)
    bom["로스원가"] = np.where(
        bom["제조원가Ⅰ(㎡)"].notna() & known_sum.notna(),
        bom["제조원가Ⅰ(㎡)"] - known_sum,
        np.nan,
    )
    bom["로스원가"] = np.where(bom["로스원가"].abs() < 1e-9, 0.0, bom["로스원가"])
    return bom[cols].drop_duplicates(subset=["품목코드"], keep="first")


@st.cache_data(show_spinner=False, max_entries=4)
def build_raw_material_reference_table(raw_df):
    cols = ["구분", "자재명", "원가(㎡)", "합지속도(mpm)", "검색키"]
    if raw_df is None or raw_df.empty:
        return pd.DataFrame(columns=cols)
    raw = raw_df.copy()
    raw.columns = [str(c).strip() for c in raw.columns]
    mappings = [
        ("원지", "원지", "원지원가(㎡)", None),
        ("이형지", "이형지", "이형지 원가(㎡)", None),
        ("점착제", "점착제", "점착제 원가(㎡)", None),
        ("합지", "합지", "합지 원가(㎡)", "합지 속도(mpm)"),
        ("재단", "재단", "재단 원가(㎡)", None),
    ]
    frames = []
    for kind, name_col, cost_col, speed_col in mappings:
        if name_col not in raw.columns or cost_col not in raw.columns:
            continue
        use_cols = [name_col, cost_col] + ([speed_col] if speed_col and speed_col in raw.columns else [])
        tmp = raw[use_cols].copy()
        rename_map = {name_col: "자재명", cost_col: "원가(㎡)"}
        if speed_col and speed_col in tmp.columns:
            rename_map[speed_col] = "합지속도(mpm)"
        tmp = tmp.rename(columns=rename_map)
        tmp["구분"] = kind
        tmp["자재명"] = to_text_series(tmp["자재명"], strip=True)
        tmp["원가(㎡)"] = pd.to_numeric(tmp["원가(㎡)"], errors="coerce")
        if "합지속도(mpm)" not in tmp.columns:
            tmp["합지속도(mpm)"] = np.nan
        else:
            tmp["합지속도(mpm)"] = pd.to_numeric(tmp["합지속도(mpm)"], errors="coerce")
        tmp = tmp[tmp["자재명"] != ""].copy()
        frames.append(tmp[["구분", "자재명", "원가(㎡)", "합지속도(mpm)"]])
    if not frames:
        return pd.DataFrame(columns=cols)
    out = pd.concat(frames, ignore_index=True)
    out["검색키"] = out["자재명"].map(normalize_product_search_text)
    return out.drop_duplicates(subset=["구분", "자재명"], keep="first").sort_values(["구분", "자재명"]).reset_index(drop=True)


def build_raw_material_option_maps(raw_ref_df):
    option_maps = {}
    if raw_ref_df is None or raw_ref_df.empty:
        for kind in ["원지", "이형지", "점착제", "합지", "재단"]:
            option_maps[kind] = pd.DataFrame(columns=["자재명", "원가(㎡)", "합지속도(mpm)"])
        return option_maps
    for kind in ["원지", "이형지", "점착제", "합지", "재단"]:
        pool = raw_ref_df[raw_ref_df["구분"].astype(str) == str(kind)].copy()
        if pool.empty:
            option_maps[kind] = pd.DataFrame(columns=["자재명", "원가(㎡)", "합지속도(mpm)"])
        else:
            option_maps[kind] = pool[["자재명", "원가(㎡)", "합지속도(mpm)"]].drop_duplicates(subset=["자재명"], keep="first").reset_index(drop=True)
    return option_maps


def summarize_existing_bom_case(case_name, cost_row):
    if cost_row is None or len(cost_row) == 0:
        return {}
    row = cost_row.iloc[0] if isinstance(cost_row, pd.DataFrame) else cost_row
    loss_rate_value = pd.to_numeric(pd.Series([row.get("로스율", np.nan)]), errors="coerce").iloc[0]
    return {
        "구성명": str(case_name or row.get("품목코드", "")),
        "품목코드": str(row.get("품목코드", "") or ""),
        "원지": str(row.get("원지", "") or ""),
        "이형지": str(row.get("이형지", "") or ""),
        "점착제": str(row.get("점착제", "") or ""),
        "합지공정": str(row.get("합지공정", "") or ""),
        "재단공정": str(row.get("재단공정", "") or ""),
        "합지속도(mpm)": pd.to_numeric(pd.Series([row.get("합지속도(mpm)", np.nan)]), errors="coerce").iloc[0],
        "원지원가": pd.to_numeric(pd.Series([row.get("원지원가", np.nan)]), errors="coerce").iloc[0],
        "이형지원가": pd.to_numeric(pd.Series([row.get("이형지원가", np.nan)]), errors="coerce").iloc[0],
        "점착제원가": pd.to_numeric(pd.Series([row.get("점착제원가", np.nan)]), errors="coerce").iloc[0],
        "합지원가": pd.to_numeric(pd.Series([row.get("합지원가", np.nan)]), errors="coerce").iloc[0],
        "재단원가": pd.to_numeric(pd.Series([row.get("재단원가", np.nan)]), errors="coerce").iloc[0],
        "원자재합계": pd.to_numeric(pd.Series([row.get("원자재합계", np.nan)]), errors="coerce").iloc[0],
        "로스율(%)": loss_rate_value * 100.0 if pd.notna(loss_rate_value) else np.nan,
        "로스원가": pd.to_numeric(pd.Series([row.get("로스원가", np.nan)]), errors="coerce").iloc[0],
        "운송판관비": pd.to_numeric(pd.Series([row.get("운송판관비", np.nan)]), errors="coerce").iloc[0],
        "제조원가Ⅰ": pd.to_numeric(pd.Series([row.get("제조원가Ⅰ(㎡)", np.nan)]), errors="coerce").iloc[0],
        "제조원가Ⅱ": pd.to_numeric(pd.Series([row.get("제조원가Ⅱ(㎡)", np.nan)]), errors="coerce").iloc[0],
    }


COST_CARD_COLUMNS = ["구분", "품목코드", "원지", "이형지", "점착제", "합지공정", "재단공정", "로스율", "운송판관비", "제조원가Ⅰ", "제조원가Ⅱ"]


def build_product_cost_card_frame(product_code, cost_info):
    """[견적 레퍼런스] 탭의 '원가 카드(BOM_제조원가 연동)' 표를 단일 품목용으로 생성합니다.
    (BOM구성 / 원가(㎡) 2행 · 컬럼 구성은 견적 레퍼런스 탭과 동일)"""
    blank_row = {c: "" for c in COST_CARD_COLUMNS}
    blank_row["구분"] = "BOM구성"
    blank_row["품목코드"] = str(product_code or "")
    cost_blank_row = {c: "" for c in COST_CARD_COLUMNS}
    cost_blank_row["구분"] = "원가(㎡)"

    if cost_info is None or len(cost_info) == 0:
        return pd.DataFrame([blank_row, cost_blank_row], columns=COST_CARD_COLUMNS)

    def _get(key):
        try:
            return cost_info.get(key, np.nan)
        except Exception:
            return np.nan

    _loss_rate = _get("로스율")
    return pd.DataFrame([
        {
            **blank_row,
            "원지": _get("원지"),
            "이형지": _get("이형지"),
            "점착제": _get("점착제"),
            "합지공정": _get("합지공정"),
            "재단공정": _get("재단공정"),
            "로스율": _fmt_pct((float(_loss_rate) * 100.0) if pd.notna(_loss_rate) else np.nan),
        },
        {
            **cost_blank_row,
            "원지": _fmt_value(_get("원지원가"), 1),
            "이형지": _fmt_value(_get("이형지원가"), 1),
            "점착제": _fmt_value(_get("점착제원가"), 1),
            "합지공정": _fmt_value(_get("합지원가"), 1),
            "재단공정": _fmt_value(_get("재단원가"), 1),
            "로스율": _fmt_value(_get("로스원가"), 1),
            "운송판관비": _fmt_value(_get("운송판관비"), 1),
            "제조원가Ⅰ": _fmt_value(_get("제조원가Ⅰ(㎡)"), 1),
            "제조원가Ⅱ": _fmt_value(_get("제조원가Ⅱ(㎡)"), 1),
        },
    ], columns=COST_CARD_COLUMNS)


def render_product_cost_card(product_code, cost_info, heading=None, caption=None):
    """원가 카드(BOM_제조원가 연동) 표를 견적 레퍼런스 탭과 동일한 서식으로 렌더링합니다."""
    if heading:
        st.markdown(heading)
    if caption:
        st.caption(caption)
    cost_display = build_product_cost_card_frame(product_code, cost_info)
    render_compact_html_table(
        cost_display,
        height=calc_table_height(cost_display, min_rows=2, max_rows=2) + 18,
        column_width_overrides={
            "구분": 80,
            "품목코드": 145,
            "원지": 88,
            "이형지": 88,
            "점착제": 88,
            "합지공정": 88,
            "재단공정": 88,
            "로스율": 84,
            "운송판관비": 88,
            "제조원가Ⅰ": 84,
            "제조원가Ⅱ": 84,
        },
        center_cols=list(cost_display.columns),
    )


def summarize_custom_bom_case(case_name, selections, loss_rate_pct, transport_cost, raw_option_maps, lam_speed_override=None):
    def _lookup(kind, name, field):
        pool = raw_option_maps.get(kind, pd.DataFrame())
        if pool is None or pool.empty:
            return np.nan
        row = pool[pool["자재명"].astype(str) == str(name)].head(1)
        if row.empty or field not in row.columns:
            return np.nan
        return pd.to_numeric(row[field], errors="coerce").iloc[0]

    paper = str(selections.get("원지", "") or "")
    liner = str(selections.get("이형지", "") or "")
    adh = str(selections.get("점착제", "") or "")
    lam = str(selections.get("합지", "") or "")
    cut = str(selections.get("재단", "") or "")

    paper_cost = _lookup("원지", paper, "원가(㎡)")
    liner_cost = _lookup("이형지", liner, "원가(㎡)")
    adh_cost = _lookup("점착제", adh, "원가(㎡)")
    lam_cost_base = _lookup("합지", lam, "원가(㎡)")
    cut_cost = _lookup("재단", cut, "원가(㎡)")
    lam_speed_default = _lookup("합지", lam, "합지속도(mpm)")
    lam_speed = pd.to_numeric(pd.Series([lam_speed_override if lam_speed_override is not None else lam_speed_default]), errors="coerce").iloc[0]
    lam_cost = lam_cost_base
    if pd.notna(lam_cost_base) and pd.notna(lam_speed_default) and float(lam_speed_default) > 0 and pd.notna(lam_speed) and float(lam_speed) > 0:
        lam_cost = float(lam_cost_base) * (float(lam_speed_default) / float(lam_speed))

    component_costs = [paper_cost, liner_cost, adh_cost, lam_cost, cut_cost]
    valid_costs = [float(v) for v in component_costs if pd.notna(v)]
    total_component_sum = float(sum(valid_costs)) if valid_costs else np.nan

    raw_material_costs = [paper_cost, liner_cost, adh_cost]
    valid_raw_material_costs = [float(v) for v in raw_material_costs if pd.notna(v)]
    material_sum = float(sum(valid_raw_material_costs)) if valid_raw_material_costs else np.nan
    try:
        loss_rate_pct = float(loss_rate_pct)
    except Exception:
        loss_rate_pct = 0.0
    try:
        transport_cost = float(transport_cost)
    except Exception:
        transport_cost = 0.0
    loss_cost = total_component_sum * (loss_rate_pct / 100.0) if pd.notna(total_component_sum) else np.nan
    mfg1 = total_component_sum + loss_cost if pd.notna(total_component_sum) else np.nan
    mfg2 = mfg1 + transport_cost if pd.notna(mfg1) else np.nan

    return {
        "구성명": str(case_name or "신규 구성"),
        "품목코드": "신규 구성",
        "원지": paper,
        "이형지": liner,
        "점착제": adh,
        "합지공정": lam,
        "재단공정": cut,
        "합지속도(mpm)": lam_speed,
        "기준합지속도(mpm)": lam_speed_default,
        "원지원가": paper_cost,
        "이형지원가": liner_cost,
        "점착제원가": adh_cost,
        "합지원가": lam_cost,
        "재단원가": cut_cost,
        "원자재합계": material_sum,
        "로스율(%)": loss_rate_pct,
        "로스원가": loss_cost,
        "운송판관비": transport_cost,
        "제조원가Ⅰ": mfg1,
        "제조원가Ⅱ": mfg2,
    }


@st.cache_data(show_spinner=False, max_entries=6)
def build_item_profitability_pack(q, cost_lookup):
    if q is None or q.empty:
        return pd.DataFrame()
    df = q.copy()
    df["날짜"] = pd.to_datetime(df["날짜"], errors="coerce")
    df = df[df["날짜"].notna()].copy()
    if df.empty:
        return pd.DataFrame()
    df["월"] = df["날짜"].dt.strftime("%Y-%m")
    df = safe_make_product_label(df)
    for c in ["수량(M2)", "금액(원)", "단가(원/M2)"]:
        if c not in df.columns:
            df[c] = 0
        df[c] = pd.to_numeric(df[c], errors="coerce")
    agg = df.groupby(["품목코드", "품목표시", "거래처"], as_index=False, observed=True).agg(
        출고횟수=("수량(M2)", "count"),
        총량_M2=("수량(M2)", "sum"),
        매출액=("금액(원)", "sum"),
        개월수=("월", "nunique"),
        최근날짜=("날짜", "max"),
    )
    latest = (
        _positive_price_frame(df)
        .sort_values("날짜")
        .groupby(["품목코드", "품목표시", "거래처"], as_index=False, observed=True)
        .tail(1)[["품목코드", "품목표시", "거래처", "단가(원/M2)"]]
        .rename(columns={"단가(원/M2)": "최근단가"})
    )
    agg = agg.merge(latest, on=["품목코드", "품목표시", "거래처"], how="left")
    agg["월평균_출고량"] = np.where(agg["개월수"] > 0, agg["총량_M2"] / agg["개월수"], np.nan)
    agg["월평균_매출"] = np.where(agg["개월수"] > 0, agg["매출액"] / agg["개월수"], np.nan)
    agg["최근날짜"] = pd.to_datetime(agg["최근날짜"], errors="coerce").dt.strftime("%Y-%m-%d")
    agg = agg.merge(cost_lookup, on="품목코드", how="left")
    agg["공헌이익률(%)"] = agg.apply(lambda r: _margin_ratio(r.get("최근단가"), r.get("제조원가Ⅰ(㎡)")), axis=1)
    agg["영업이익률(%)"] = agg.apply(lambda r: _margin_ratio(r.get("최근단가"), r.get("제조원가Ⅱ(㎡)")), axis=1)
    agg["예상영업이익(원)"] = agg.apply(lambda r: _profit_amount(r.get("최근단가"), r.get("제조원가Ⅱ(㎡)"), r.get("총량_M2")), axis=1)
    return agg.sort_values(["품목코드", "매출액", "거래처"], ascending=[True, False, True]).reset_index(drop=True)


@st.cache_data(show_spinner=False, max_entries=6)
def build_customer_profitability_pack(q, cost_lookup):
    empty = {"summary": pd.DataFrame(), "detail": pd.DataFrame(), "monthly": pd.DataFrame(), "all_months": []}
    if q is None or q.empty:
        return empty
    df = q.copy()
    df["날짜"] = pd.to_datetime(df["날짜"], errors="coerce")
    df = df[df["날짜"].notna()].copy()
    if df.empty:
        return empty
    end_dt = pd.to_datetime(df["날짜"], errors="coerce").max()
    start_dt = (pd.Timestamp(end_dt).replace(day=1) - pd.DateOffset(months=5)) if pd.notna(end_dt) else None
    if start_dt is not None:
        df = df[df["날짜"] >= start_dt].copy()
    df["월"] = df["날짜"].dt.strftime("%Y-%m")
    df = safe_make_product_label(df)
    for c in ["수량(M2)", "금액(원)", "단가(원/M2)"]:
        if c not in df.columns:
            df[c] = 0
        df[c] = pd.to_numeric(df[c], errors="coerce")
    if start_dt is not None and pd.notna(end_dt):
        all_months = [p.strftime("%Y-%m") for p in pd.period_range(start=start_dt, end=end_dt, freq="M")]
    else:
        all_months = sorted(df["월"].dropna().astype(str).unique().tolist())
    monthly = df.groupby(["거래처", "월"], as_index=False, observed=True).agg(매출액=("금액(원)", "sum"))
    monthly["날짜축"] = pd.to_datetime(monthly["월"] + "-01", errors="coerce")
    item_month = df.groupby(["거래처", "품목코드", "품목표시", "월"], as_index=False, observed=True).agg(
        출고량=("수량(M2)", "sum"),
        매출액=("금액(원)", "sum"),
        출고횟수=("금액(원)", "count"),
    )
    detail = item_month.groupby(["거래처", "품목코드", "품목표시"], as_index=False, observed=True).agg(
        출고횟수=("출고횟수", "sum"),
        총량_M2=("출고량", "sum"),
        총매출액=("매출액", "sum"),
        개월수=("월", "nunique"),
    )
    recent = (
        _positive_price_frame(df)
        .sort_values("날짜")
        .groupby(["거래처", "품목코드", "품목표시"], as_index=False, observed=True)
        .tail(1)[["거래처", "품목코드", "품목표시", "날짜", "단가(원/M2)"]]
        .rename(columns={"날짜": "최근날짜", "단가(원/M2)": "최근단가"})
    )
    detail = detail.merge(recent, on=["거래처", "품목코드", "품목표시"], how="left")
    detail["월평균_출고량"] = np.where(detail["개월수"] > 0, detail["총량_M2"] / detail["개월수"], np.nan)
    detail["월평균_매출"] = np.where(detail["개월수"] > 0, detail["총매출액"] / detail["개월수"], np.nan)
    detail["최근날짜"] = pd.to_datetime(detail["최근날짜"], errors="coerce").dt.strftime("%Y-%m-%d")
    proj_rows = []
    for (cust_name, prod_code, prod_label), g in item_month.groupby(["거래처", "품목코드", "품목표시"], observed=True):
        qty_map = {str(r["월"]): float(r["출고량"] or 0) for _, r in g.iterrows()}
        sales_map = {str(r["월"]): float(r["매출액"] or 0) for _, r in g.iterrows()}
        qty_vals = [qty_map.get(m, 0.0) for m in all_months]
        sales_vals = [sales_map.get(m, 0.0) for m in all_months]
        weighted3_qty = _weighted_recent_average(qty_vals[-3:])
        trend_qty = _safe_trend_next(qty_vals)
        projected_monthly_qty = max(0.0, 0.7 * weighted3_qty + 0.3 * trend_qty)
        weighted3_sales = _weighted_recent_average(sales_vals[-3:])
        trend_sales = _safe_trend_next(sales_vals)
        projected_monthly_sales = max(0.0, 0.7 * weighted3_sales + 0.3 * trend_sales)
        proj_rows.append({
            "거래처": str(cust_name),
            "품목코드": str(prod_code),
            "품목표시": str(prod_label),
            "예상월수량(M2)": projected_monthly_qty,
            "예상6개월수량(M2)": projected_monthly_qty * 6.0,
            "최근3개월가중_월매출": weighted3_sales,
            "최근6개월추세_월매출": trend_sales,
            "가중+추세_예상월매출": projected_monthly_sales,
        })
    proj = pd.DataFrame(proj_rows)
    detail = detail.merge(proj, on=["거래처", "품목코드", "품목표시"], how="left")
    detail = detail.merge(cost_lookup, on="품목코드", how="left")
    detail["공헌이익률(%)"] = detail.apply(lambda r: _margin_ratio(r.get("최근단가"), r.get("제조원가Ⅰ(㎡)")), axis=1)
    detail["영업이익률(%)"] = detail.apply(lambda r: _margin_ratio(r.get("최근단가"), r.get("제조원가Ⅱ(㎡)")), axis=1)
    detail["현재예상영업이익(6M)"] = detail.apply(lambda r: _profit_amount(r.get("최근단가"), r.get("제조원가Ⅱ(㎡)"), r.get("예상6개월수량(M2)")), axis=1)
    detail["현재예상공헌이익(6M)"] = detail.apply(lambda r: _profit_amount(r.get("최근단가"), r.get("제조원가Ⅰ(㎡)"), r.get("예상6개월수량(M2)")), axis=1)
    summary = detail.groupby("거래처", as_index=False, observed=True).agg(
        최근6개월매출=("총매출액", "sum"),
        출고횟수=("출고횟수", "sum"),
        총량_M2=("총량_M2", "sum"),
        품목수=("품목코드", "nunique"),
        현재예상영업이익=("현재예상영업이익(6M)", "sum"),
        현재예상공헌이익=("현재예상공헌이익(6M)", "sum"),
        최근3개월가중_월매출=("최근3개월가중_월매출", "sum"),
        최근6개월추세_월매출=("최근6개월추세_월매출", "sum"),
        가중추세_예상월매출=("가중+추세_예상월매출", "sum"),
    )
    summary["최근6개월_월평균매출"] = summary["최근6개월매출"] / max(len(all_months), 1)
    summary["최근6개월_월평균출고량"] = summary["총량_M2"] / max(len(all_months), 1)
    return {"summary": summary.sort_values(["최근6개월매출", "거래처"], ascending=[False, True]).reset_index(drop=True), "detail": detail.sort_values(["거래처", "총매출액", "품목코드"], ascending=[True, False, True]).reset_index(drop=True), "monthly": monthly, "all_months": all_months}


@st.cache_data(show_spinner=False, max_entries=CACHE_DATA_MEDIUM_MAX_ENTRIES)
def build_analysis_cache(q, selected_end_date=None, cutoff_day=20):
    df = q.copy()
    df["날짜"] = pd.to_datetime(df["날짜"], errors="coerce")
    df = df.dropna(subset=["날짜"]).copy()

    effective_end_ts, _, _ = resolve_effective_end_timestamp(selected_end_date, cutoff_day=cutoff_day)
    if effective_end_ts is not None:
        df = df[df["날짜"] <= effective_end_ts].copy()

    df["월"] = df["날짜"].dt.strftime("%Y-%m")
    df = df[df["월"].notna() & (df["월"] != "")].copy()
    df = safe_make_product_label(df)

    monthly_sales = (
        df.groupby(["거래처", "월"], dropna=False, observed=True)["금액(원)"]
        .sum()
        .reset_index()
    )

    customer_total_monthly = monthly_sales.copy()
    customer_total_monthly["날짜축"] = pd.to_datetime(customer_total_monthly["월"] + "-01")

    product_monthly = (
        df.groupby(["거래처", "품목코드", "품목명(공식)", "품목표시", "월"], dropna=False, observed=True)["금액(원)"]
        .sum()
        .reset_index()
    )
    product_monthly["날짜축"] = pd.to_datetime(product_monthly["월"] + "-01")
    product_monthly["만원라벨"] = product_monthly["금액(원)"].apply(sales_to_manwon_label)

    df = optimize_dataframe_memory(df)
    monthly_sales = optimize_dataframe_memory(monthly_sales)
    customer_total_monthly = optimize_dataframe_memory(customer_total_monthly)
    product_monthly = optimize_dataframe_memory(product_monthly)

    all_months = sorted(df["월"].unique().tolist())
    return df, monthly_sales, customer_total_monthly, product_monthly, all_months


@st.cache_data(show_spinner=False, max_entries=CACHE_DATA_MEDIUM_MAX_ENTRIES)
def build_priority_results(monthly_sales, detail_df, all_months, source_signature=""):
    if len(all_months) < 2:
        return pd.DataFrame(), [], []

    mid_idx = len(all_months) // 2
    first_half = all_months[:mid_idx] if mid_idx > 0 else [all_months[0]]
    last_half = all_months[mid_idx:] if mid_idx < len(all_months) else [all_months[-1]]

    detail = detail_df.copy()
    detail["날짜"] = pd.to_datetime(detail["날짜"], errors="coerce")
    detail = detail.dropna(subset=["날짜"]).copy()
    detail["월"] = detail["날짜"].dt.strftime("%Y-%m")

    return_base = build_return_base(detail)
    return_summary = (
        return_base.groupby("거래처", as_index=False)
        .agg(
            총반품금액=("반품금액_표준", "sum"),
            주요반품원인=("반품원인_표준", summarize_return_reason_text),
            총순매출=("금액(원)", lambda s: float(pd.to_numeric(s, errors="coerce").fillna(0).clip(lower=0).sum())),
        )
    ) if not return_base.empty else pd.DataFrame(columns=["거래처", "총반품금액", "주요반품원인", "총순매출"])
    if not return_summary.empty:
        return_summary["반품율(%)"] = np.where(
            return_summary["총순매출"] > 0,
            (return_summary["총반품금액"] / return_summary["총순매출"]) * 100,
            0.0,
        )
        return_summary["반품분석"] = return_summary.apply(
            lambda r: infer_ai_return_analysis({
                "반품금액": r.get("총반품금액", 0),
                "반품율(%)": r.get("반품율(%)", 0),
                "주요반품원인": r.get("주요반품원인", ""),
            }),
            axis=1,
        )
        return_lookup = return_summary.set_index("거래처").to_dict("index")
    else:
        return_lookup = {}

    price_lookup = {}
    if "단가(원/M2)" in detail.columns:
        tmp_price = detail.copy()
        tmp_price["단가(원/M2)"] = pd.to_numeric(tmp_price["단가(원/M2)"], errors="coerce")
        tmp_price = tmp_price[tmp_price["단가(원/M2)"].notna() & (tmp_price["단가(원/M2)"] > 0)].copy()
        for cust_name, g in tmp_price.groupby("거래처", dropna=False, observed=True):
            first_price = float(g[g["월"].isin(first_half)]["단가(원/M2)"].mean()) if not g[g["월"].isin(first_half)].empty else np.nan
            last_price = float(g[g["월"].isin(last_half)]["단가(원/M2)"].mean()) if not g[g["월"].isin(last_half)].empty else np.nan
            if pd.notna(first_price) and first_price > 0 and pd.notna(last_price):
                change_pct = ((last_price - first_price) / first_price) * 100.0
            else:
                change_pct = 0.0
            price_lookup[str(cust_name)] = {
                "전반부_평균단가": 0.0 if pd.isna(first_price) else float(first_price),
                "후반부_평균단가": 0.0 if pd.isna(last_price) else float(last_price),
                "평균단가변화율(%)": float(change_pct),
            }

    detail_groups = detail.groupby("거래처", observed=True, sort=False).indices
    rows = []
    for cust_name, monthly_group in monthly_sales.groupby("거래처", observed=True, sort=False):
        cust_monthly = monthly_group.sort_values("월").copy()
        cust_detail = detail.iloc[detail_groups.get(cust_name, [])].copy()

        first_data = cust_monthly[cust_monthly["월"].isin(first_half)]["금액(원)"]
        last_data = cust_monthly[cust_monthly["월"].isin(last_half)]["금액(원)"]

        avg_first = float(first_data.mean()) if len(first_data) > 0 else 0.0
        avg_last = float(last_data.mean()) if len(last_data) > 0 else 0.0
        total_sales = float(cust_monthly["금액(원)"].sum())

        decline_amount = max(0.0, avg_first - avg_last)
        decline_rate = (decline_amount / avg_first) if avg_first > 0 else 0.0

        monthly_vals = cust_monthly["금액(원)"].astype(float).tolist()
        raw_slope = calc_slope(monthly_vals)
        cv = calc_cv(monthly_vals)
        trend_features = calc_decline_trend_features(monthly_vals)

        first_products = cust_detail[cust_detail["월"].isin(first_half)]["품목코드"].nunique() if "품목코드" in cust_detail.columns else 0
        last_products = cust_detail[cust_detail["월"].isin(last_half)]["품목코드"].nunique() if "품목코드" in cust_detail.columns else 0
        product_decline = max(0, first_products - last_products)
        product_decline_ratio = (product_decline / max(1, first_products)) if first_products > 0 else 0.0

        return_info = return_lookup.get(str(cust_name), {})
        price_info = price_lookup.get(str(cust_name), {})

        rows.append({
            "거래처": str(cust_name),
            "전반부_평균매출": int(round(avg_first, 0)),
            "후반부_평균매출": int(round(avg_last, 0)),
            "실제감소액": int(round(decline_amount, 0)),
            "하락률(%)": round(decline_rate * 100, 1) if avg_first > 0 else 0.0,
            "전체_매출액": int(round(total_sales, 0)),
            "기울기": raw_slope,
            "보정기울기": trend_features["보정기울기"],
            "CV": cv,
            "최근음수비중": trend_features["최근음수비중"],
            "최근평균증감": trend_features["최근평균증감"],
            "변곡하락비율": trend_features["변곡하락비율"],
            "TSB예상대비하락": trend_features["TSB예상대비하락"],
            "간헐수요여부": trend_features["간헐수요여부"],
            "평균출고간격": trend_features["평균출고간격"],
            "보정방식": trend_features["보정방식"],
            "품목감소확산도": product_decline_ratio,
            "전반부_품목수": int(first_products),
            "후반부_품목수": int(last_products),
            "총반품금액": float(return_info.get("총반품금액", 0.0) or 0.0),
            "반품율(%)": float(return_info.get("반품율(%)", 0.0) or 0.0),
            "주요반품원인": str(return_info.get("주요반품원인", "반품 없음") or "반품 없음"),
            "반품분석": str(return_info.get("반품분석", "반품 이슈 없음") or "반품 이슈 없음"),
            "전반부_평균단가": float(price_info.get("전반부_평균단가", 0.0) or 0.0),
            "후반부_평균단가": float(price_info.get("후반부_평균단가", 0.0) or 0.0),
            "평균단가변화율(%)": float(price_info.get("평균단가변화율(%)", 0.0) or 0.0),
        })

    base_df = pd.DataFrame(rows)
    if base_df.empty:
        return base_df, first_half, last_half

    amount_component = (
        scale_to_100(base_df["실제감소액"]) * 0.80 +
        scale_to_100(base_df["하락률(%)"]) * 0.20
    ) * 0.50
    base_df["감소규모점수"] = amount_component.round(1)

    trend_component = (
        scale_to_100(base_df["보정기울기"], reverse=True) * 0.40 +
        scale_to_100(base_df["최근음수비중"]) * 0.30 +
        scale_to_100(base_df["최근평균증감"], reverse=True) * 0.20 +
        scale_to_100(base_df["TSB예상대비하락"]) * 0.10
    ) * 0.35
    base_df["추세하락점수"] = trend_component.round(1)

    spread_component = (scale_to_100(base_df["품목감소확산도"]) * 0.10).round(1)
    base_df["품목감소점수"] = spread_component

    alert_component = (scale_to_100(base_df["변곡하락비율"]) * 0.05).round(1)
    base_df["변곡경보점수"] = alert_component

    base_df["AI_우선순위점수"] = (
        base_df["감소규모점수"] +
        base_df["추세하락점수"] +
        base_df["품목감소점수"] +
        base_df["변곡경보점수"]
    ).round(1)

    base_df["진행현황"] = base_df.apply(infer_customer_sales_status, axis=1)
    base_df["분석_내역"] = base_df.apply(infer_customer_sales_analysis, axis=1)
    base_df["의심태그"] = base_df.apply(infer_decline_suspicion_tags, axis=1)

    result_df = base_df.sort_values(
        ["AI_우선순위점수", "실제감소액", "변곡하락비율", "보정기울기", "품목감소확산도"],
        ascending=[False, False, False, True, False]
    ).reset_index(drop=True)
    result_df["순위"] = range(1, len(result_df) + 1)
    return result_df, first_half, last_half

@st.cache_data(show_spinner=False, max_entries=CACHE_DATA_MEDIUM_MAX_ENTRIES)
def build_growth_priority_results(monthly_sales, detail_df, all_months, selected_end_month=None, selected_end_date=None, source_signature=""):
    if len(all_months) < 2:
        return pd.DataFrame(), [], []

    mid_idx = len(all_months) // 2
    first_half = all_months[:mid_idx] if mid_idx > 0 else [all_months[0]]
    last_half = all_months[mid_idx:] if mid_idx < len(all_months) else [all_months[-1]]

    recent_month = selected_end_month if (selected_end_month and selected_end_month in all_months) else all_months[-1]
    prev_month = (pd.Period(recent_month, freq="M") - 1).strftime("%Y-%m") if recent_month else None

    month_progress_ratio, latest_dt, month_end = get_month_progress_ratio_from_df(detail_df, "날짜")

    if selected_end_date is not None and recent_month is not None:
        selected_end_ts = pd.to_datetime(selected_end_date)
        if selected_end_ts.strftime("%Y-%m") == str(recent_month):
            month_end = selected_end_ts + pd.offsets.MonthEnd(0)
            latest_dt = selected_end_ts
            days_in_month = int(month_end.day)
            passed_days = int(selected_end_ts.day)
            month_progress_ratio = max(min(passed_days / days_in_month, 1.0), 0.01)
        else:
            latest_dt = selected_end_ts
            month_progress_ratio = 1.0

    detail_groups = detail_df.groupby("거래처", observed=True, sort=False).indices
    rows = []
    for cust_name, monthly_group in monthly_sales.groupby("거래처", observed=True, sort=False):
        cust_monthly = monthly_group.sort_values("월").copy()
        cust_detail = detail_df.iloc[detail_groups.get(cust_name, [])].copy()

        first_data = cust_monthly[cust_monthly["월"].isin(first_half)]["금액(원)"]
        last_data = cust_monthly[cust_monthly["월"].isin(last_half)]["금액(원)"]

        avg_first = float(first_data.mean()) if len(first_data) > 0 else 0.0
        avg_last = float(last_data.mean()) if len(last_data) > 0 else 0.0
        total_sales = float(cust_monthly["금액(원)"].sum())

        increase_amount = max(0.0, avg_last - avg_first)
        increase_rate = ((avg_last - avg_first) / avg_first * 100.0) if avg_first > 0 else (100.0 if avg_last > 0 else 0.0)

        monthly_vals = cust_monthly["금액(원)"].astype(float).tolist()
        slope = calc_slope(monthly_vals)
        cv = calc_cv(monthly_vals)

        recent_months = all_months[-3:] if len(all_months) >= 3 else all_months
        recent_data = cust_monthly[cust_monthly["월"].isin(recent_months)].sort_values("월")
        if len(recent_data) >= 2:
            recent_trend = recent_data["금액(원)"].pct_change().replace([np.inf, -np.inf], np.nan).dropna()
            recent_pos_ratio = float((recent_trend > 0).mean()) if len(recent_trend) > 0 else 0.0
            recent_avg_change = float(recent_trend.mean()) if len(recent_trend) > 0 else 0.0
        else:
            recent_pos_ratio = 0.0
            recent_avg_change = 0.0

        first_products = cust_detail[cust_detail["월"].isin(first_half)]["품목코드"].nunique() if "품목코드" in cust_detail.columns else 0
        last_products = cust_detail[cust_detail["월"].isin(last_half)]["품목코드"].nunique() if "품목코드" in cust_detail.columns else 0
        product_growth = max(0, last_products - first_products)
        product_growth_ratio = (product_growth / max(1, first_products)) if first_products > 0 else 0.0

        recent_sales = float(cust_monthly[cust_monthly["월"] == recent_month]["금액(원)"].sum()) if recent_month else 0.0
        prev_sales = float(cust_monthly[cust_monthly["월"] == prev_month]["금액(원)"].sum()) if prev_month else 0.0
        recent_full = recent_sales / month_progress_ratio if month_progress_ratio > 0 else recent_sales
        recent_inc_amt = max(0.0, recent_full - prev_sales)
        recent_inc_rate = ((recent_full - prev_sales) / prev_sales * 100.0) if prev_sales > 0 else (100.0 if recent_full > 0 else 0.0)

        rows.append({
            "거래처": str(cust_name),
            "전반부_평균매출": int(round(avg_first, 0)),
            "후반부_평균매출": int(round(avg_last, 0)),
            "실제증가액": int(round(increase_amount, 0)),
            "증가율(%)": round(increase_rate, 1),
            "전체_매출액": int(round(total_sales, 0)),
            "기울기": slope,
            "CV": cv,
            "최근양수비중": recent_pos_ratio,
            "최근평균증감": recent_avg_change,
            "품목증가확산도": product_growth_ratio,
            "최근월매출": int(round(recent_sales, 0)),
            "직전월매출": int(round(prev_sales, 0)),
            "최근월환산매출": int(round(recent_full, 0)),
            "최근월증가금액": int(round(recent_inc_amt, 0)),
            "최근월증가율(%)": round(recent_inc_rate, 1),
        })

    base_df = pd.DataFrame(rows)
    if base_df.empty:
        return base_df, first_half, last_half

    increase_component = (
        scale_to_100(base_df["실제증가액"]) * 0.35 +
        scale_to_100(base_df["증가율(%)"]) * 0.10
    )
    base_df["증가규모점수"] = increase_component.round(1)

    recent_component = (
        scale_to_100(base_df["최근월증가금액"]) * 0.22 +
        scale_to_100(base_df["최근월증가율(%)"]) * 0.08
    )
    base_df["최근월증가점수"] = recent_component.round(1)

    trend_component = (
        scale_to_100(base_df["기울기"]) * 0.08 +
        scale_to_100(base_df["최근양수비중"]) * 0.04 +
        scale_to_100(base_df["최근평균증감"]) * 0.03
    )
    base_df["추세상승점수"] = trend_component.round(1)

    spread_component = (scale_to_100(base_df["품목증가확산도"]) * 0.10).round(1)
    base_df["품목증가점수"] = spread_component

    base_df["AI_우선순위점수"] = (
        base_df["증가규모점수"] +
        base_df["최근월증가점수"] +
        base_df["추세상승점수"] +
        base_df["품목증가점수"]
    ).round(1)

    base_df["분석_내역"] = base_df.apply(infer_customer_growth_reason, axis=1)

    result_df = base_df.sort_values(
        ["AI_우선순위점수", "최근월증가금액", "실제증가액", "기울기"],
        ascending=[False, False, False, False]
    ).reset_index(drop=True)
    result_df["순위"] = range(1, len(result_df) + 1)
    result_df["recent_month"] = recent_month
    result_df["prev_month"] = prev_month
    result_df["month_progress_ratio"] = month_progress_ratio
    result_df["latest_dt"] = latest_dt
    result_df["month_end"] = month_end
    return result_df, first_half, last_half


@st.cache_data(show_spinner=False, max_entries=CACHE_DATA_MEDIUM_MAX_ENTRIES)
def build_quote_reference(q_ref):
    if q_ref is None or q_ref.empty:
        return pd.DataFrame(), pd.DataFrame(), pd.DataFrame(), pd.DataFrame()

    df = q_ref.copy()
    required_cols = {"날짜", "품목코드", "거래처", "수량(M2)", "금액(원)", "단가(원/M2)"}
    if not required_cols.issubset(set(df.columns)):
        return pd.DataFrame(), pd.DataFrame(), pd.DataFrame(), pd.DataFrame()

    if "품목명(공식)" not in df.columns:
        df["품목명(공식)"] = ""
    if "점착제코드" not in df.columns:
        df["점착제코드"] = ""
    if "점착제명" not in df.columns:
        df["점착제명"] = ""
    if "재단구분" not in df.columns:
        df["재단구분"] = ""
    if "기준폭" not in df.columns:
        df["기준폭"] = pd.NA

    df["날짜"] = pd.to_datetime(df["날짜"], errors="coerce")
    df["월"] = df["날짜"].dt.strftime("%Y-%m")
    df = df[df["월"].notna() & (df["월"] != "")].copy()

    df["품목코드"] = to_text_series(df["품목코드"], strip=True)
    df["거래처"] = to_text_series(df["거래처"], strip=True)
    df["품목명(공식)"] = to_text_series(df["품목명(공식)"])
    df["점착제코드"] = to_text_series(df["점착제코드"], strip=True)
    df["점착제명"] = to_text_series(df["점착제명"])
    df["재단구분"] = to_text_series(df["재단구분"], strip=True)
    df["기준폭"] = pd.to_numeric(df["기준폭"], errors="coerce")
    df = df.sort_values(["품목코드", "점착제코드", "거래처", "날짜"], kind="mergesort")

    positive_unit_df = _positive_price_frame(df)

    overview = (
        df.groupby(["품목코드", "점착제코드", "점착제명"], dropna=False)
        .agg(
            최저단가=("단가(원/M2)", "min"),
            최고단가=("단가(원/M2)", "max"),
            거래처수=("거래처", "nunique"),
            총출고횟수=("수량(M2)", "count"),
            총량_M2=("수량(M2)", "sum"),
            총매출액=("금액(원)", "sum"),
            개월수=("월", "nunique"),
        )
        .reset_index()
    )
    overview["월평균_출고량"] = np.where(overview["개월수"] > 0, overview["총량_M2"] / overview["개월수"], 0)
    overview["월평균_매출"] = np.where(overview["개월수"] > 0, overview["총매출액"] / overview["개월수"], 0)

    overview_group_cols = ["품목코드", "점착제코드", "점착제명"]
    cut_history = build_group_history_frame(
        df[df["재단구분"].str.strip() != ""],
        overview_group_cols,
        "재단구분",
        "재단구분",
    )
    base_width_history = build_group_history_frame(
        df[df["기준폭"].notna()],
        overview_group_cols,
        "기준폭",
        "기준폭이력",
    )
    if not cut_history.empty:
        overview = overview.merge(cut_history, on=overview_group_cols, how="left")
    else:
        overview["재단구분"] = ""
    if not base_width_history.empty:
        overview = overview.merge(base_width_history, on=overview_group_cols, how="left")
    else:
        overview["기준폭이력"] = ""

    # ── 가로폭이력 (거래처별 검색 탭과 동일한 방식: 실제 출고된 가로폭 값을 콤마로 나열) ──
    if "가로폭(mm)" in df.columns:
        width_history_src = df[pd.to_numeric(df["가로폭(mm)"], errors="coerce").notna()]
        width_history = build_group_history_frame(
            width_history_src,
            overview_group_cols,
            "가로폭(mm)",
            "가로폭이력",
        )
    else:
        width_history = pd.DataFrame()
    if not width_history.empty:
        overview = overview.merge(width_history, on=overview_group_cols, how="left")
    else:
        overview["가로폭이력"] = ""
    overview["가로폭이력"] = (
        overview["가로폭이력"]
        .fillna("")
        .astype(str)
        .replace(["nan", "NaN", "None", "<NA>", "NaT"], "")
    )

    if not positive_unit_df.empty:
        overview_recent = (
            positive_unit_df
            .sort_values("날짜", kind="mergesort")
            .groupby(overview_group_cols, as_index=False)
            .tail(1)[overview_group_cols + ["날짜"]]
            .rename(columns={"날짜": "최근날짜"})
        )
        overview_min_recent = (
            positive_unit_df
            .sort_values(overview_group_cols + ["단가(원/M2)", "날짜"], ascending=[True, True, True, True, False], kind="mergesort")
            .groupby(overview_group_cols, as_index=False)
            .head(1)[overview_group_cols + ["날짜"]]
            .rename(columns={"날짜": "최저단가최근날짜"})
        )
        overview_max_recent = (
            positive_unit_df
            .sort_values(overview_group_cols + ["단가(원/M2)", "날짜"], ascending=[True, True, True, False, False], kind="mergesort")
            .groupby(overview_group_cols, as_index=False)
            .head(1)[overview_group_cols + ["날짜"]]
            .rename(columns={"날짜": "최고단가최근날짜"})
        )
        overview = overview.merge(overview_recent, on=overview_group_cols, how="left")
        overview = overview.merge(overview_min_recent, on=overview_group_cols, how="left")
        overview = overview.merge(overview_max_recent, on=overview_group_cols, how="left")
    else:
        overview["최근날짜"] = pd.NaT
        overview["최저단가최근날짜"] = pd.NaT
        overview["최고단가최근날짜"] = pd.NaT
    overview["최근날짜"] = pd.to_datetime(overview["최근날짜"], errors="coerce").dt.strftime("%Y-%m-%d").fillna("")
    overview["최저단가최근날짜"] = pd.to_datetime(overview["최저단가최근날짜"], errors="coerce").dt.strftime("%Y-%m-%d").fillna("")
    overview["최고단가최근날짜"] = pd.to_datetime(overview["최고단가최근날짜"], errors="coerce").dt.strftime("%Y-%m-%d").fillna("")

    monthly_pc = (
        df.groupby(["품목코드", "거래처", "월"], dropna=False)
        .agg(월출고량=("수량(M2)", "sum"), 월매출=("금액(원)", "sum"))
        .reset_index()
        .sort_values(["품목코드", "거래처", "월"])
    )

    item_meta = (
        df.sort_values("날짜")
        .groupby(["품목코드", "거래처"], as_index=False)
        .tail(1)[["품목코드", "거래처", "품목명(공식)", "점착제코드", "점착제명"]]
    )

    recent_unit = (
        positive_unit_df
        .sort_values("날짜", kind="mergesort")
        .groupby(["품목코드", "거래처"], as_index=False)
        .tail(1)[["품목코드", "거래처", "단가(원/M2)", "날짜"]]
        .rename(columns={"단가(원/M2)": "최근단가", "날짜": "최근날짜"})
    )

    unit_extreme = (
        positive_unit_df
        .groupby(["품목코드", "거래처"], dropna=False)
        .agg(
            최저단가=("단가(원/M2)", "min"),
            최고단가=("단가(원/M2)", "max"),
            총매출액=("금액(원)", "sum"),
            총량_M2=("수량(M2)", "sum"),
            개월수=("월", "nunique"),
        )
        .reset_index()
    )
    unit_min_recent = (
        positive_unit_df
        .sort_values(["품목코드", "거래처", "단가(원/M2)", "날짜"], ascending=[True, True, True, False], kind="mergesort")
        .groupby(["품목코드", "거래처"], as_index=False)
        .head(1)[["품목코드", "거래처", "날짜"]]
        .rename(columns={"날짜": "최저단가최근날짜"})
    )
    unit_max_recent = (
        positive_unit_df
        .sort_values(["품목코드", "거래처", "단가(원/M2)", "날짜"], ascending=[True, True, False, False], kind="mergesort")
        .groupby(["품목코드", "거래처"], as_index=False)
        .head(1)[["품목코드", "거래처", "날짜"]]
        .rename(columns={"날짜": "최고단가최근날짜"})
    )
    unit_extreme["월평균_출고량"] = np.where(unit_extreme["개월수"] > 0, unit_extreme["총량_M2"] / unit_extreme["개월수"], 0)
    unit_extreme["월평균_매출"] = np.where(unit_extreme["개월수"] > 0, unit_extreme["총매출액"] / unit_extreme["개월수"], 0)

    ref_detail = (
        monthly_pc.groupby(["품목코드", "거래처"], dropna=False)
        .agg(
            개월수=("월", "nunique"),
            월평균_출고량=("월출고량", "mean"),
            월평균_매출=("월매출", "mean"),
            총매출액=("월매출", "sum"),
            매출CV=("월매출", calc_cv),
            매출기울기=("월매출", lambda s: calc_slope(s.tolist())),
        )
        .reset_index()
    )
    if ref_detail.empty:
        return overview, pd.DataFrame(), pd.DataFrame(), pd.DataFrame()

    stable_threshold = np.maximum(1.0, ref_detail["월평균_매출"].to_numpy(dtype=float) * 0.02)
    slope_values = pd.to_numeric(ref_detail["매출기울기"], errors="coerce").fillna(0.0).to_numpy(dtype=float)
    ref_detail["최근추세"] = np.select(
        [slope_values < 0, np.abs(slope_values) < stable_threshold],
        ["감소", "안정"],
        default="성장",
    )

    ref_detail = ref_detail.merge(item_meta, on=["품목코드", "거래처"], how="left")
    ref_detail = ref_detail.merge(recent_unit, on=["품목코드", "거래처"], how="left")
    ref_detail = ref_detail.merge(
        unit_extreme[["품목코드", "거래처", "최저단가", "최고단가"]],
        on=["품목코드", "거래처"], how="left"
    )
    ref_detail = ref_detail.merge(unit_min_recent, on=["품목코드", "거래처"], how="left")
    ref_detail = ref_detail.merge(unit_max_recent, on=["품목코드", "거래처"], how="left")

    ref_detail["최근날짜"] = pd.to_datetime(ref_detail["최근날짜"], errors="coerce")
    latest_overall_date = pd.to_datetime(df["날짜"], errors="coerce").max()

    if pd.notna(latest_overall_date):
        ref_detail["최근단가경과일"] = (latest_overall_date - ref_detail["최근날짜"]).dt.days
    else:
        ref_detail["최근단가경과일"] = np.nan

    ref_detail["최저단가최근날짜"] = pd.to_datetime(ref_detail["최저단가최근날짜"], errors="coerce").dt.strftime("%Y-%m-%d").fillna("")
    ref_detail["최고단가최근날짜"] = pd.to_datetime(ref_detail["최고단가최근날짜"], errors="coerce").dt.strftime("%Y-%m-%d").fillna("")

    recent_price = pd.to_numeric(ref_detail["최근단가"], errors="coerce")
    min_price = pd.to_numeric(ref_detail["최저단가"], errors="coerce")
    max_price = pd.to_numeric(ref_detail["최고단가"], errors="coerce")
    price_span = max_price - min_price

    ref_detail["최근단가위치(%)"] = np.nan
    valid_recent_mask = recent_price.notna()
    ref_detail.loc[valid_recent_mask, "최근단가위치(%)"] = 50.0
    valid_span_mask = valid_recent_mask & (price_span > 0)
    ref_detail.loc[valid_span_mask, "최근단가위치(%)"] = (
        ((recent_price[valid_span_mask] - min_price[valid_span_mask]) / price_span[valid_span_mask]) * 100
    ).clip(0, 100)

    def infer_quote_price_context(row):
        age = row.get("최근단가경과일")
        pos = row.get("최근단가위치(%)")
        notes = []
        if pd.notna(age):
            age = float(age)
            if age <= 31:
                notes.append("최신단가")
            elif age >= 90:
                notes.append("단가일자 확인필요")
        if pd.notna(pos):
            pos = float(pos)
            if pos >= 80:
                notes.append("최근단가 고점권")
            elif pos <= 20:
                notes.append("최근단가 저점권")
            else:
                notes.append("최근단가 중간권")
        return " / ".join(notes) if notes else "판단보류"

    ref_detail["단가판단"] = ref_detail.apply(infer_quote_price_context, axis=1)

    prod_bench = ref_detail.groupby("품목코드").agg(
        qty_p70=("월평균_출고량", lambda s: np.nanpercentile(s, 70) if len(s.dropna()) > 0 else 0),
        sales_p70=("월평균_매출", lambda s: np.nanpercentile(s, 70) if len(s.dropna()) > 0 else 0),
        unit_p30=("최근단가", lambda s: np.nanpercentile(s.dropna(), 30) if len(s.dropna()) > 0 else 0),
        cv_p30=("매출CV", lambda s: np.nanpercentile(s, 30) if len(s.dropna()) > 0 else 0),
    ).reset_index()

    ref_detail = ref_detail.merge(prod_bench, on="품목코드", how="left")

    types = []
    comments = []
    for _, r in ref_detail.iterrows():
        tags = []
        desc = []

        is_bulk = r["월평균_출고량"] >= r["qty_p70"] and r["qty_p70"] > 0
        is_high_sales = r["월평균_매출"] >= r["sales_p70"] and r["sales_p70"] > 0
        is_growth = r["최근추세"] == "성장"
        is_price_sensitive = pd.notna(r.get("최근단가")) and r["unit_p30"] > 0 and r["최근단가"] <= r["unit_p30"]
        is_small_test = r["월평균_매출"] < max(500000, r["sales_p70"] * 0.3)
        is_stable = r["매출CV"] <= r["cv_p30"]

        if is_bulk and is_high_sales:
            tags.append("대량출고형+고매출핵심형")
            desc.append("월평균 출고량과 매출 기여도가 모두 높은 핵심 거래처")
        if is_price_sensitive:
            tags.append("가격민감형")
            desc.append("최근단가가 상대적으로 낮은 편")
        if is_growth:
            tags.append("성장형")
            desc.append("최근 월매출 추세가 상승")
        if is_small_test:
            tags.append("소량테스트형")
            desc.append("월매출 규모가 낮아 테스트성 거래 가능성")
        if is_stable:
            tags.append("안정거래형")
            desc.append("월별 변동이 낮아 거래가 안정적")

        if len(tags) == 0:
            tags.append("일반거래형")
            desc.append("평균적인 거래 패턴")

        types.append(tags[0])
        comments.append(" / ".join(desc[:3]))

    ref_detail["업체성향"] = types
    ref_detail["AI분석"] = comments
    ref_detail["대표점수"] = (
        scale_to_100(ref_detail["총매출액"]).values * 0.35 +
        scale_to_100(ref_detail["월평균_출고량"]).values * 0.25 +
        scale_to_100(ref_detail["월평균_매출"]).values * 0.20 +
        scale_to_100(ref_detail["매출기울기"]).values * 0.10 +
        scale_to_100(ref_detail["최근단가"], reverse=True).values * 0.10
    )

    representative = (
        ref_detail.sort_values(["품목코드", "대표점수", "총매출액"], ascending=[True, False, False])
        .groupby("품목코드", as_index=False)
        .head(5)
        .reset_index(drop=True)
    )
    representative["최근날짜"] = pd.to_datetime(representative["최근날짜"], errors="coerce").dt.strftime("%Y-%m-%d")
    if "최근단가경과일" in representative.columns:
        representative["최근단가경과일"] = pd.to_numeric(representative["최근단가경과일"], errors="coerce").round(0)

    special_rows = []

    def pick_top(df_in, cond, label, sort_cols, ascending):
        sub = df_in[cond].copy()
        if sub.empty:
            return
        picked = (
            sub.sort_values(sort_cols, ascending=ascending)
            .groupby("품목코드", as_index=False)
            .head(3)
            .copy()
        )
        picked["대표구분"] = label
        special_rows.append(picked)

    pick_top(ref_detail, ref_detail["업체성향"] == "대량출고형+고매출핵심형", "대량출고형+고매출핵심형", ["품목코드", "총매출액", "월평균_출고량"], [True, False, False])
    pick_top(ref_detail, ref_detail["업체성향"] == "가격민감형", "가격민감형", ["품목코드", "최근단가", "총매출액"], [True, True, False])
    pick_top(ref_detail, ref_detail["업체성향"] == "성장형", "성장형", ["품목코드", "매출기울기", "총매출액"], [True, False, False])
    pick_top(ref_detail, ref_detail["업체성향"] == "소량테스트형", "소량테스트형", ["품목코드", "월평균_매출", "최근단가"], [True, True, True])

    lowest_unit = ref_detail.sort_values(["품목코드", "최저단가", "총매출액"], ascending=[True, True, False]).groupby("품목코드", as_index=False).head(3).copy()
    lowest_unit["대표구분"] = "최저단가 대표업체"
    special_rows.append(lowest_unit)

    highest_unit = ref_detail.sort_values(["품목코드", "최고단가", "총매출액"], ascending=[True, False, False]).groupby("품목코드", as_index=False).head(3).copy()
    highest_unit["대표구분"] = "최고단가 대표업체"
    special_rows.append(highest_unit)

    special_reference = pd.concat(special_rows, ignore_index=True) if special_rows else pd.DataFrame()
    if not special_reference.empty:
        special_reference = special_reference.sort_values(
            ["품목코드", "대표구분", "총매출액", "거래처"],
            ascending=[True, True, False, True]
        ).reset_index(drop=True)
        special_reference["최근날짜"] = pd.to_datetime(special_reference["최근날짜"], errors="coerce").dt.strftime("%Y-%m-%d")
        if "최근단가경과일" in special_reference.columns:
            special_reference["최근단가경과일"] = pd.to_numeric(special_reference["최근단가경과일"], errors="coerce").round(0)

    return overview, representative, special_reference, ref_detail


PRODUCT_LINER_HINTS = [
    "백그", "옥그", "황박", "옥박", "백박", "투명데", "은무데", "은광데",
    "백색데", "크라프트", "양P", "양S", "중S", "초S", "WG", "CP", "코벡"
]



def normalize_product_search_text(value):
    if value is None:
        return ""
    return "".join(str(value).strip().lower().split())



def split_material_and_spec(part):
    part = str(part or "").strip()
    if not part:
        return "", ""
    digit_match = next((i for i, ch in enumerate(part) if ch.isdigit()), None)
    if digit_match is None:
        return part, ""
    return part[:digit_match].strip(), part[digit_match:].strip()



def parse_product_bom_components(product_code, adhesive_code=""):
    code = str(product_code or "").strip()
    left, right = code.split("/", 1) if "/" in code else (code, "")
    left = left.strip()
    adhesive = str(adhesive_code or "").strip() or right.strip()

    facestock = ""
    facestock_spec = ""
    liner = ""
    liner_spec = ""

    first_digit_idx = next((i for i, ch in enumerate(left) if ch.isdigit()), None)
    if first_digit_idx is not None:
        facestock = left[:first_digit_idx].strip()
        remainder = left[first_digit_idx:]
        spec_chars = []
        split_at = len(remainder)
        for idx, ch in enumerate(remainder):
            if ch.isdigit() or ("A" <= ch <= "Z") or ("a" <= ch <= "z") or ch in ".-_()":
                spec_chars.append(ch)
            else:
                split_at = idx
                break
        facestock_spec = "".join(spec_chars).strip()
        liner_part = remainder[split_at:].strip()
    else:
        liner_part = ""
        split_idx = None
        for hint in PRODUCT_LINER_HINTS:
            pos = left.find(hint, 1)
            if pos > 0 and (split_idx is None or pos < split_idx):
                split_idx = pos
        if split_idx is not None:
            facestock = left[:split_idx].strip()
            liner_part = left[split_idx:].strip()
        else:
            facestock = left.strip()

    liner, liner_spec = split_material_and_spec(liner_part)

    return {
        "원지": facestock,
        "원지(평량/두께)": facestock_spec,
        "이형지": liner,
        "이형지(평량/두께)": liner_spec,
        "점착제": adhesive,
        "_원지검색": normalize_product_search_text(facestock),
        "_원지사양검색": normalize_product_search_text(facestock_spec),
        "_이형지검색": normalize_product_search_text(liner),
        "_이형지사양검색": normalize_product_search_text(liner_spec),
        "_점착제검색": normalize_product_search_text(adhesive),
    }


@st.cache_data(show_spinner=False, max_entries=CACHE_DATA_MEDIUM_MAX_ENTRIES)
def build_product_bom_lookup(product_codes):
    rows = []
    for code in pd.Series(list(product_codes or [])).dropna().astype(str).unique().tolist():
        parsed = parse_product_bom_components(code)
        parsed["품목코드"] = code
        rows.append(parsed)
    return pd.DataFrame(rows)



def build_group_history_frame(df, group_cols, value_col, output_col):
    valid_group_cols = [c for c in (group_cols or []) if c in df.columns]
    if df is None or df.empty or not valid_group_cols or value_col not in df.columns:
        return pd.DataFrame(columns=valid_group_cols + [output_col])

    history = (
        df.groupby(valid_group_cols, dropna=False)[value_col]
        .apply(join_unique_width_text)
        .reset_index()
        .rename(columns={value_col: output_col})
    )
    return history


@st.cache_data(show_spinner=False, max_entries=CACHE_DATA_MEDIUM_MAX_ENTRIES)
def build_customer_monthly_scale_profile(q_all):
    if q_all is None or q_all.empty:
        return pd.DataFrame(columns=["거래처", "거래처월평균매출", "거래처총개월수", "거래처총매출"])

    required_cols = {"날짜", "거래처", "금액(원)"}
    if not required_cols.issubset(set(q_all.columns)):
        return pd.DataFrame(columns=["거래처", "거래처월평균매출", "거래처총개월수", "거래처총매출"])

    df = q_all.copy()
    df["날짜"] = pd.to_datetime(df["날짜"], errors="coerce")
    df = df[df["날짜"].notna()].copy()
    if df.empty:
        return pd.DataFrame(columns=["거래처", "거래처월평균매출", "거래처총개월수", "거래처총매출"])

    df["거래처"] = to_text_series(df["거래처"], strip=True)
    df["금액(원)"] = pd.to_numeric(df["금액(원)"], errors="coerce").fillna(0)
    df["월"] = df["날짜"].dt.strftime("%Y-%m")

    monthly = (
        df.groupby(["거래처", "월"], dropna=False)["금액(원)"]
        .sum()
        .reset_index(name="월매출")
    )
    profile = (
        monthly.groupby("거래처", dropna=False)
        .agg(
            거래처월평균매출=("월매출", "mean"),
            거래처총개월수=("월", "nunique"),
            거래처총매출=("월매출", "sum"),
        )
        .reset_index()
    )
    return profile


def build_default_quote_price_rules(default_date=None, target_product_code=""):
    base_date = pd.to_datetime(default_date if default_date is not None else "2026-04-15", errors="coerce")
    if pd.isna(base_date):
        base_date = pd.Timestamp("2026-04-15")
    rows = [{
        "적용구분": "품목코드" if str(target_product_code).strip() else "전체",
        "적용값": str(target_product_code).strip() if str(target_product_code).strip() else "",
        "인상기준일": base_date.date(),
        "인상률(%)": 0.0,
    }]
    return pd.DataFrame(rows)


def normalize_quote_price_rules(rules_df, default_date=None, target_product_code=""):
    default_df = build_default_quote_price_rules(default_date=default_date, target_product_code=target_product_code)
    if rules_df is None:
        return default_df.assign(우선순위=4 if str(target_product_code).strip() else 1)

    work = rules_df.copy()
    for col in ["적용구분", "적용값", "인상기준일", "인상률(%)"]:
        if col not in work.columns:
            work[col] = default_df[col].iloc[0]

    work["적용구분"] = work["적용구분"].fillna("전체").astype(str).str.strip()
    work["적용값"] = to_text_series(work["적용값"], strip=True)
    work["인상기준일"] = pd.to_datetime(work["인상기준일"], errors="coerce")
    work["인상률(%)"] = pd.to_numeric(work["인상률(%)"], errors="coerce").fillna(0.0)

    allowed_scope = ["품목코드", "점착제코드", "품목명키워드", "전체"]
    work.loc[~work["적용구분"].isin(allowed_scope), "적용구분"] = "전체"
    work = work[work["인상기준일"].notna()].copy()
    if work.empty:
        work = default_df.copy()
        work["인상기준일"] = pd.to_datetime(work["인상기준일"], errors="coerce")

    priority_map = {"품목코드": 4, "점착제코드": 3, "품목명키워드": 2, "전체": 1}
    work["우선순위"] = work["적용구분"].map(priority_map).fillna(1).astype(int)
    work = work.sort_values(["인상기준일", "우선순위", "적용값"], ascending=[True, False, True]).reset_index(drop=True)
    return work[["적용구분", "적용값", "인상기준일", "인상률(%)", "우선순위"]]


def quote_price_rule_mask(df, rule):
    scope = str(rule.get("적용구분", "전체")).strip()
    value = str(rule.get("적용값", "")).strip()
    if scope == "품목코드":
        return df.get("품목코드", pd.Series("", index=df.index)).astype(str).str.strip() == value
    if scope == "점착제코드":
        return df.get("점착제코드", pd.Series("", index=df.index)).astype(str).str.strip() == value
    if scope == "품목명키워드":
        if value == "":
            return pd.Series(False, index=df.index)
        return df.get("품목명(공식)", pd.Series("", index=df.index)).astype(str).str.contains(value, case=False, na=False, regex=False)
    return pd.Series(True, index=df.index)


def apply_quote_price_adjustments(work, rules_df, direct_compare_days=23, default_date=None, target_product_code=""):
    if work is None or work.empty:
        return work

    df = work.copy()
    df["최근날짜_dt"] = pd.to_datetime(df.get("최근날짜"), errors="coerce")
    df["최근단가"] = pd.to_numeric(df.get("최근단가"), errors="coerce")
    df["레퍼런스단가"] = df["최근단가"]
    df["단가보정계수"] = 1.0
    df["적용인상률(%)"] = 0.0
    df["단가인상기준일"] = ""
    df["인상반영내역"] = ""

    rules = normalize_quote_price_rules(rules_df, default_date=default_date, target_product_code=target_product_code)
    if rules.empty:
        df["비교판정"] = "인상률 미설정(최근단가 그대로 사용)"
        return df

    for event_date, event_rules in rules.groupby("인상기준일", sort=True):
        event_ts = pd.Timestamp(event_date)
        assigned_rate = pd.Series(np.nan, index=df.index, dtype=float)
        assigned_desc = pd.Series("", index=df.index, dtype=object)

        for _, rule in event_rules.sort_values("우선순위", ascending=False).iterrows():
            scope_mask = quote_price_rule_mask(df, rule)
            fill_mask = assigned_rate.isna() & scope_mask
            rate_val = float(rule.get("인상률(%)", 0.0) or 0.0)
            rule_value = str(rule.get("적용값", "")).strip()
            rule_label = str(rule.get("적용구분", "전체")).strip()
            rule_suffix = f"({rule_label}:{rule_value})" if rule_value else f"({rule_label})"
            assigned_rate.loc[fill_mask] = rate_val
            assigned_desc.loc[fill_mask] = f"{event_ts.strftime('%Y-%m-%d')} {rate_val:.2f}% {rule_suffix}"

        apply_mask = (
            df["최근단가"].notna() &
            df["최근날짜_dt"].notna() &
            (df["최근날짜_dt"] < event_ts) &
            assigned_rate.notna()
        )
        if apply_mask.any():
            factor = 1.0 + (assigned_rate.fillna(0.0) / 100.0)
            df.loc[apply_mask, "단가보정계수"] = df.loc[apply_mask, "단가보정계수"] * factor.loc[apply_mask]
            existing = to_text_series(df.loc[apply_mask, "인상반영내역"])
            addition = to_text_series(assigned_desc.loc[apply_mask])
            df.loc[apply_mask, "인상반영내역"] = np.where(
                existing.str.strip() != "",
                existing + " / " + addition,
                addition,
            )
            df.loc[apply_mask, "단가인상기준일"] = event_ts.strftime("%Y-%m-%d")

    df["레퍼런스단가"] = (df["최근단가"] * df["단가보정계수"]).round(3)
    df["적용인상률(%)"] = ((df["단가보정계수"] - 1.0) * 100.0).round(2)

    df["비교판정"] = np.where(
        df["적용인상률(%)"] > 0,
        "인상률 반영 레퍼런스",
        "최근단가 그대로 사용"
    )
    return df


def attach_reference_price_to_item_detail(show_df, rate_map=None, default_rule_date=None):
    """[품목별 변화율 상세] 표용: 최근단가일자(최근단가 왼쪽)와 레퍼런스단가(최근단가 오른쪽) 컬럼을 붙여 반환합니다.

    레퍼런스단가는 [견적 레퍼런스] 탭과 동일한 기준을 사용합니다.
    기준일(기본 2026-04-15) + 품목현황 시트 인상률 → 최근단가일자가 기준일 이전이면
    최근단가 × (1 + 인상률), 기준일 이후(인상 후 출고)이면 최근단가 그대로.
    """
    if show_df is None or show_df.empty or "최근단가" not in show_df.columns:
        return show_df

    work = show_df.copy()
    base_date = pd.to_datetime(default_rule_date if default_rule_date is not None else "2026-04-15", errors="coerce")
    if pd.isna(base_date):
        base_date = pd.Timestamp("2026-04-15")

    if "최근단가일자" in work.columns:
        date_src = work["최근단가일자"]
    elif "최근일자" in work.columns:
        date_src = work["최근일자"]
    else:
        date_src = pd.Series(pd.NaT, index=work.index)
    work["최근단가일자"] = pd.to_datetime(date_src, errors="coerce").dt.strftime("%Y-%m-%d")
    work["최근단가일자"] = work["최근단가일자"].fillna("")

    if "품목코드" in work.columns:
        codes = work["품목코드"].astype(str).str.strip()
    else:
        # 품목표시 = "품목코드 | 품목명(공식)" 형식 → 앞부분이 품목코드
        codes = work["품목표시"].astype(str).str.split("|", n=1, regex=False).str[0].str.strip()

    adj_input = pd.DataFrame({
        "품목코드": codes.values,
        "최근날짜": work["최근단가일자"].replace("", np.nan).values,
        "최근단가": pd.to_numeric(work["최근단가"], errors="coerce").values,
    })
    rules_df = build_sheet_rate_rules(adj_input["품목코드"].drop_duplicates().tolist(), rate_map or {}, base_date)
    adjusted = apply_quote_price_adjustments(adj_input, rules_df=rules_df, default_date=base_date)
    ref_price = pd.to_numeric(adjusted["레퍼런스단가"], errors="coerce").round(0)
    work["레퍼런스단가"] = ref_price.astype("Int64").values

    ordered = [c for c in work.columns if c not in ("최근단가일자", "레퍼런스단가")]
    if "최근단가" in ordered:
        pos = ordered.index("최근단가")
        ordered = ordered[:pos] + ["최근단가일자", "최근단가", "레퍼런스단가"] + ordered[pos + 1:]
    else:
        ordered = ordered + ["최근단가일자", "레퍼런스단가"]
    return work[ordered]


ITEM_PROFIT_REVIEW_COLUMNS = [
    "거래처", "최근 날짜", "레퍼런스단가", "제조원가Ⅰ", "공헌이익률", "제조원가Ⅱ", "영업이익률",
    "출고횟수", "월평균 출고량", "월평균 매출", "총수량(M2)", "총매출", "예상영업이익",
]


def build_item_profitability_review_frame(q_scope, cost_lookup_df, product_label, customer=None, rate_map=None, default_rule_date=None):
    """[거래처별 매출 분석] 선택 품목 블록용 수익성 표.

    [품목별 수익성] 탭과 동일한 컬럼·산식(build_item_profitability_pack + apply_quote_price_adjustments)으로
    선택 품목(·선택 거래처)의 수익성 행을 반환합니다.
    레퍼런스단가는 [견적 레퍼런스] 탭과 동일 기준(기준일 2026-04-15 + 품목현황 인상률, 최근날짜가 기준일 이전만 보정)을 사용합니다.
    """
    cols = list(ITEM_PROFIT_REVIEW_COLUMNS)
    if q_scope is None or q_scope.empty or "품목코드" not in q_scope.columns:
        return pd.DataFrame(columns=cols)

    code = str(product_label or "").split("|", 1)[0].strip()
    q_item = q_scope[q_scope["품목코드"].astype(str).str.strip() == code].copy()
    if q_item.empty:
        return pd.DataFrame(columns=cols)

    pack = build_item_profitability_pack(q_item, cost_lookup_df)
    if pack is None or pack.empty:
        return pd.DataFrame(columns=cols)

    show = pack[pack["품목표시"].astype(str).str.strip() == str(product_label).strip()].copy()
    if customer is not None and str(customer).strip() != "" and "거래처" in show.columns:
        show = show[show["거래처"].astype(str).str.strip() == str(customer).strip()].copy()
    if show.empty:
        return pd.DataFrame(columns=cols)

    base_date = pd.to_datetime(default_rule_date if default_rule_date is not None else "2026-04-15", errors="coerce")
    if pd.isna(base_date):
        base_date = pd.Timestamp("2026-04-15")

    rules_df = build_sheet_rate_rules([code], rate_map or {}, base_date)
    if rules_df is None or rules_df.empty:
        rules_df = build_default_quote_price_rules(default_date=base_date, target_product_code=code)

    show = apply_quote_price_adjustments(
        show, rules_df=rules_df, default_date=base_date, target_product_code=code,
    )
    show["레퍼런스단가"] = pd.to_numeric(show.get("레퍼런스단가"), errors="coerce")
    show["레퍼런스단가"] = show["레퍼런스단가"].where(show["레퍼런스단가"].notna(), pd.to_numeric(show.get("최근단가"), errors="coerce"))
    show["공헌이익률"] = show.apply(lambda r: _margin_ratio(r.get("레퍼런스단가"), r.get("제조원가Ⅰ(㎡)")), axis=1)
    show["영업이익률"] = show.apply(lambda r: _margin_ratio(r.get("레퍼런스단가"), r.get("제조원가Ⅱ(㎡)")), axis=1)
    show["예상영업이익"] = show.apply(lambda r: _profit_amount(r.get("레퍼런스단가"), r.get("제조원가Ⅱ(㎡)"), r.get("총량_M2")), axis=1)

    show = show.rename(columns={
        "최근날짜": "최근 날짜",
        "제조원가Ⅰ(㎡)": "제조원가Ⅰ",
        "제조원가Ⅱ(㎡)": "제조원가Ⅱ",
        "월평균_출고량": "월평균 출고량",
        "월평균_매출": "월평균 매출",
        "총량_M2": "총수량(M2)",
        "매출액": "총매출",
    })
    _sort_cols = [c for c in ["총매출", "거래처"] if c in show.columns]
    if _sort_cols:
        show = show.sort_values(_sort_cols, ascending=[False, True][:len(_sort_cols)])
    show = show.reset_index(drop=True)
    return show[[c for c in cols if c in show.columns]]


def similarity_to_target(values, target):
    vals = pd.to_numeric(values, errors="coerce").fillna(0)
    target = float(target) if target is not None else 0.0
    if target <= 0:
        out = pd.Series(np.where(vals > 0, 60.0, 50.0), index=vals.index, dtype=float)
        return out
    rel_diff = (vals - target).abs() / max(target, 1.0)
    score = 100.0 / (1.0 + rel_diff)
    return score.clip(0, 100)


def summarize_quote_recommendation_reason(row):
    reasons = []
    if float(row.get("거래처규모적합도", 0)) >= 80:
        reasons.append("거래처 월평균 매출 규모 유사")
    if float(row.get("예상품목매출적합도", 0)) >= 80:
        reasons.append("예상 품목 월매출 유사")
    if float(row.get("예상품목수량적합도", 0)) >= 80:
        reasons.append("예상 품목 월수량 유사")
    if float(row.get("최근성점수", 0)) >= 85:
        reasons.append("최근 단가 데이터 최신")
    if float(row.get("안정성점수", 0)) >= 70:
        reasons.append("월별 매출 변동 낮음")
    applied_rate = float(pd.to_numeric(pd.Series([row.get("적용인상률(%)", 0)]), errors="coerce").fillna(0).iloc[0])
    if applied_rate > 0:
        reasons.append(f"인상률 {applied_rate:.2f}% 반영")
    price_judgement = str(row.get("단가판단", "")).strip()
    if price_judgement:
        reasons.append(price_judgement)
    return " / ".join(reasons[:4]) if reasons else "유사 조건 기반 일반 추천"


@st.cache_data(show_spinner=False, max_entries=CACHE_DATA_MEDIUM_MAX_ENTRIES)
def build_new_customer_quote_recommendation(q_all, ref_detail, target_product_code, expected_company_monthly_sales, expected_item_monthly_sales, expected_item_monthly_qty, price_rule_df=None, direct_compare_days=23, top_n=12):
    empty_summary = pd.DataFrame()
    empty_reco = pd.DataFrame()

    if ref_detail is None or ref_detail.empty or not target_product_code:
        return empty_summary, empty_reco

    work = ref_detail.copy()
    work["품목코드"] = to_text_series(work["품목코드"], strip=True)
    work = work[work["품목코드"] == str(target_product_code)].copy()
    if work.empty:
        return empty_summary, empty_reco

    customer_profile = build_customer_monthly_scale_profile(q_all)
    if not customer_profile.empty:
        work = work.merge(customer_profile, on="거래처", how="left")
    else:
        work["거래처월평균매출"] = np.nan
        work["거래처총개월수"] = np.nan
        work["거래처총매출"] = np.nan

    default_rule_date = pd.Timestamp("2026-04-15")
    work = apply_quote_price_adjustments(
        work,
        rules_df=price_rule_df,
        direct_compare_days=direct_compare_days,
        default_date=default_rule_date,
        target_product_code=target_product_code,
    )

    num_cols = [
        "월평균_출고량", "월평균_매출", "총매출액", "매출CV", "매출기울기",
        "최근단가", "레퍼런스단가", "최저단가", "최고단가", "최근단가경과일", "최근단가위치(%)",
        "거래처월평균매출", "거래처총개월수", "거래처총매출", "개월수", "적용인상률(%)"
    ]
    for col in num_cols:
        if col in work.columns:
            work[col] = pd.to_numeric(work[col], errors="coerce")

    def positive_median(series, fallback=0.0):
        ser = pd.to_numeric(series, errors="coerce")
        ser = ser[ser > 0]
        if len(ser) == 0:
            return float(fallback)
        return float(np.nanmedian(ser))

    target_company = float(expected_company_monthly_sales) if float(expected_company_monthly_sales or 0) > 0 else positive_median(work.get("거래처월평균매출", pd.Series(dtype=float)))
    target_item_sales = float(expected_item_monthly_sales) if float(expected_item_monthly_sales or 0) > 0 else positive_median(work.get("월평균_매출", pd.Series(dtype=float)))
    target_item_qty = float(expected_item_monthly_qty) if float(expected_item_monthly_qty or 0) > 0 else positive_median(work.get("월평균_출고량", pd.Series(dtype=float)))

    work["거래처규모적합도"] = similarity_to_target(work.get("거래처월평균매출", 0), target_company)
    work["예상품목매출적합도"] = similarity_to_target(work.get("월평균_매출", 0), target_item_sales)
    work["예상품목수량적합도"] = similarity_to_target(work.get("월평균_출고량", 0), target_item_qty)
    work["거래처규모우대점수"] = scale_to_100(work.get("거래처월평균매출", 0)).fillna(50.0)

    age = pd.to_numeric(work.get("최근단가경과일", np.nan), errors="coerce")
    work["최근성점수"] = np.select(
        [age <= 31, age <= 62, age <= 93, age <= 186],
        [100.0, 85.0, 65.0, 40.0],
        default=20.0,
    )
    work.loc[age.isna(), "최근성점수"] = 35.0

    if "매출CV" in work.columns:
        work["안정성점수"] = scale_to_100(work["매출CV"].fillna(work["매출CV"].median() if work["매출CV"].notna().any() else 0), reverse=True)
    else:
        work["안정성점수"] = 50.0

    pos = pd.to_numeric(work.get("최근단가위치(%)", np.nan), errors="coerce").fillna(50.0)
    work["가격레퍼런스점수"] = (100.0 - (pos - 45.0).abs() * 2.0).clip(0, 100)
    activity = scale_to_100(work.get("개월수", 0)).fillna(50.0) * 0.5 + scale_to_100(work.get("총매출액", 0)).fillna(50.0) * 0.5
    work["활동성점수"] = activity.round(1)

    work["견적추천점수"] = (
        work["거래처규모적합도"] * 0.32 +
        work["거래처규모우대점수"] * 0.10 +
        work["예상품목매출적합도"] * 0.22 +
        work["예상품목수량적합도"] * 0.16 +
        work["최근성점수"] * 0.10 +
        work["안정성점수"] * 0.05 +
        work["가격레퍼런스점수"] * 0.03 +
        work["활동성점수"] * 0.02
    ).round(1)

    work["추천사유"] = work.apply(summarize_quote_recommendation_reason, axis=1)
    work = work.sort_values(
        ["견적추천점수", "거래처규모적합도", "거래처규모우대점수", "예상품목매출적합도", "예상품목수량적합도", "최근성점수", "총매출액"],
        ascending=[False, False, False, False, False, False, False]
    ).reset_index(drop=True)
    work["추천순위"] = range(1, len(work) + 1)
    work["적합도등급"] = pd.cut(
        work["견적추천점수"],
        bins=[-np.inf, 60, 75, 90, np.inf],
        labels=["C", "B", "A", "S"],
    ).astype(str)

    top_n = max(3, int(top_n))
    top_ref = work.head(min(top_n, len(work))).copy()
    price_pool = pd.to_numeric(top_ref.get("레퍼런스단가", top_ref.get("최근단가", np.nan)), errors="coerce").dropna()
    if len(price_pool) == 0:
        return empty_summary, work

    weights = top_ref.loc[price_pool.index, "견적추천점수"].clip(lower=1).astype(float)
    if float(weights.sum()) <= 0:
        weights = pd.Series(np.ones(len(price_pool)), index=price_pool.index)

    recommended_base = float(np.average(price_pool, weights=weights))
    recommended_low = float(np.nanpercentile(price_pool, 25))
    recommended_high = float(np.nanpercentile(price_pool, 75))
    median_recent_age = float(np.nanmedian(pd.to_numeric(top_ref.get("최근단가경과일", np.nan), errors="coerce"))) if top_ref.get("최근단가경과일") is not None and pd.to_numeric(top_ref.get("최근단가경과일", np.nan), errors="coerce").notna().any() else np.nan

    summary = pd.DataFrame([{
        "품목코드": str(target_product_code),
        "입력_거래처월평균매출": int(round(target_company, 0)) if target_company > 0 else 0,
        "입력_품목예상월매출": int(round(target_item_sales, 0)) if target_item_sales > 0 else 0,
        "입력_품목예상월수량": round(target_item_qty, 1) if target_item_qty > 0 else 0,
        "추천하한단가": int(round(recommended_low, 0)),
        "추천기준단가": int(round(recommended_base, 0)),
        "추천상한단가": int(round(recommended_high, 0)),
        "활용레퍼런스수": int(len(top_ref)),
        "전체후보수": int(len(work)),
        "상위레퍼런스최근단가중앙경과일": int(round(median_recent_age, 0)) if pd.notna(median_recent_age) else 0,
        "추천기준": "거래처 규모 + 예상 품목 매출/수량 + 최근성 + 안정성 + 단가인상기준일 반영",
    }])

    return summary, work


def draw_quote_reference_chart(special_df):
    if special_df is None or special_df.empty:
        st.info("차트로 표시할 대표 업체 데이터가 없습니다.")
        return

    price_col = "레퍼런스단가" if "레퍼런스단가" in special_df.columns else "최근단가"
    required_cols = {"품목코드", "거래처", price_col}
    if not required_cols.issubset(set(special_df.columns)):
        st.info("차트에 필요한 컬럼이 부족합니다.")
        return

    chart_df = special_df.copy()
    chart_df[price_col] = pd.to_numeric(chart_df[price_col], errors="coerce")
    chart_df = chart_df[chart_df[price_col].notna()].copy()
    if chart_df.empty:
        st.info("차트로 표시할 대표 업체 데이터가 없습니다.")
        return

    items = chart_df["품목코드"].astype(str).unique().tolist()
    color_map = build_color_map(items)
    fig = go.Figure()
    y_label = "레퍼런스단가" if price_col == "레퍼런스단가" else "최근단가"

    for item in items:
        sub = chart_df[chart_df["품목코드"].astype(str) == str(item)].copy()
        custom_cols = [c for c in ["최근날짜", "단가인상기준일", "적용인상률(%)", "최근단가", "단가판단"] if c in sub.columns]
        customdata = sub[custom_cols].to_numpy() if custom_cols else None
        custom_index = {col: i for i, col in enumerate(custom_cols)}
        hover_lines = [
            f"품목코드: {item}<br>",
            "거래처: %{x}<br>",
            f"{y_label}: %{{y:,.0f}}원/M2<br>",
        ]
        if "최근날짜" in custom_index:
            hover_lines.append(f"최근날짜: %{{customdata[{custom_index['최근날짜']}]}}<br>")
        if "단가인상기준일" in custom_index:
            hover_lines.append(f"단가인상기준일: %{{customdata[{custom_index['단가인상기준일']}]}}<br>")
        if "적용인상률(%)" in custom_index:
            hover_lines.append(f"적용인상률: %{{customdata[{custom_index['적용인상률(%)']}]}}%<br>")
        if price_col != "최근단가" and "최근단가" in custom_index:
            hover_lines.append(f"최근단가: %{{customdata[{custom_index['최근단가']}]}}원/M2<br>")
        if "단가판단" in custom_index:
            hover_lines.append(f"단가판단: %{{customdata[{custom_index['단가판단']}]}}<br>")
        hover_lines.append("구분: %{text}<extra></extra>")

        fig.add_trace(go.Scatter(
            x=sub["거래처"],
            y=sub[price_col],
            mode="markers+text",
            name=str(item),
            text=sub["대표구분"] if "대표구분" in sub.columns else "",
            textposition="top center",
            marker=dict(size=11, color=color_map[str(item)], line=dict(width=1, color="white")),
            hovertemplate="".join(hover_lines),
            customdata=customdata,
        ))

    fig.update_layout(
        height=460,
        margin=dict(l=20, r=45, t=30, b=90),
        xaxis=dict(title="", tickangle=-35, automargin=True),
        yaxis=dict(title=f"{y_label}(원/M2)", tickformat=",.0f", automargin=True),
        legend=dict(orientation="h", yanchor="top", y=-0.28, x=0, xanchor="left")
    )
    render_plotly_chart(fig, use_container_width=True, key="quote_reference_chart_main")


@st.cache_data(show_spinner=False, max_entries=CACHE_DATA_MEDIUM_MAX_ENTRIES)
def build_return_decline_item_analysis(q):
    if q is None or q.empty:
        return {}

    df = q.copy()
    df["월"] = pd.to_datetime(df["날짜"], errors="coerce").dt.strftime("%Y-%m")
    df = df[df["월"].notna() & (df["월"] != "")].copy()
    df = safe_make_product_label(df)
    df = build_return_base(df)

    all_months = sorted(df["월"].unique().tolist())
    if len(all_months) < 2:
        return {
            "all_months": all_months,
            "item_rank": pd.DataFrame(),
            "item_monthly": pd.DataFrame(),
            "item_customer_monthly": pd.DataFrame(),
            "return_reason_df": pd.DataFrame(),
            "customer_return_reason_df": pd.DataFrame(),
        }

    mid_idx = len(all_months) // 2
    first_half = all_months[:mid_idx] if mid_idx > 0 else [all_months[0]]
    last_half = all_months[mid_idx:] if mid_idx < len(all_months) else [all_months[-1]]

    item_monthly = (
        df.groupby(["품목코드", "품목표시", "월"], dropna=False, observed=True)
        .agg(
            매출액=("금액(원)", "sum"),
            출고량=("수량(M2)", "sum"),
            반품금액=("반품금액_표준", "sum"),
            반품수량=("반품수량_표준", "sum"),
        )
        .reset_index()
    )
    item_monthly["날짜축"] = pd.to_datetime(item_monthly["월"] + "-01", errors="coerce")

    item_customer_monthly = (
        df.groupby(["품목코드", "품목표시", "거래처", "월"], dropna=False, observed=True)
        .agg(
            매출액=("금액(원)", "sum"),
            출고량=("수량(M2)", "sum"),
            반품금액=("반품금액_표준", "sum"),
            반품수량=("반품수량_표준", "sum"),
        )
        .reset_index()
    )
    item_customer_monthly["거래처"] = item_customer_monthly["거래처"].astype(str).str.strip()
    item_customer_monthly["날짜축"] = pd.to_datetime(item_customer_monthly["월"] + "-01", errors="coerce")

    return_reason_df = (
        df[df["반품여부_표준"]]
        .groupby(["품목코드", "품목표시", "거래처"], as_index=False)
        .agg(
            반품금액=("반품금액_표준", "sum"),
            반품수량=("반품수량_표준", "sum"),
            주요반품원인=("반품원인_표준", summarize_return_reason_text),
        )
    )
    if not return_reason_df.empty:
        return_reason_df["거래처"] = return_reason_df["거래처"].astype(str).str.strip()

    customer_return_reason_df = (
        df[df["반품여부_표준"]]
        .groupby(["품목표시", "거래처"], as_index=False)
        .agg(주요반품원인=("반품원인_표준", summarize_return_reason_text))
    )
    if not customer_return_reason_df.empty:
        customer_return_reason_df["거래처"] = customer_return_reason_df["거래처"].astype(str).str.strip()

    item_customer_by_code = {
        str(prod_code): g.copy()
        for prod_code, g in item_customer_monthly.groupby("품목코드", dropna=False, observed=True)
    }
    return_reason_by_code = {
        str(prod_code): g.copy()
        for prod_code, g in return_reason_df.groupby("품목코드", dropna=False, observed=True)
    } if not return_reason_df.empty else {}

    rows = []
    for (prod_code, prod_label), g in item_monthly.groupby(["품목코드", "품목표시"], observed=True):
        g = g.sort_values("월").copy()
        first_avg = g[g["월"].isin(first_half)]["매출액"].mean() if len(g[g["월"].isin(first_half)]) > 0 else 0
        last_avg = g[g["월"].isin(last_half)]["매출액"].mean() if len(g[g["월"].isin(last_half)]) > 0 else 0
        decline_amt = max(0.0, first_avg - last_avg)
        decline_rate = ((decline_amt / first_avg) * 100) if first_avg > 0 else 0
        slope = calc_slope(g["매출액"].tolist())

        cust_sub = item_customer_by_code.get(str(prod_code), pd.DataFrame()).copy()
        first_c = (
            cust_sub[cust_sub["월"].isin(first_half)]
            .groupby("거래처", as_index=False)["매출액"]
            .mean()
            .rename(columns={"매출액": "전반평균"})
        )
        last_c = (
            cust_sub[cust_sub["월"].isin(last_half)]
            .groupby("거래처", as_index=False)["매출액"]
            .mean()
            .rename(columns={"매출액": "후반평균"})
        )
        cc = first_c.merge(last_c, on="거래처", how="outer").fillna(0)
        cc["감소금액"] = cc["전반평균"] - cc["후반평균"]
        decline_customer_cnt = int((cc["감소금액"] > 0).sum()) if not cc.empty else 0

        total_sales = float(g["매출액"].sum())
        total_return_amt = float(g["반품금액"].sum())
        return_rate = (total_return_amt / total_sales * 100) if total_sales > 0 else 0

        rr = return_reason_by_code.get(str(prod_code), pd.DataFrame()).copy()
        top_reason = "반품 없음" if rr.empty else summarize_return_reason_text(rr["주요반품원인"])

        rows.append({
            "품목코드": str(prod_code),
            "품목표시": str(prod_label),
            "전체매출액": total_sales,
            "전반부_평균매출": int(round(first_avg, 0)),
            "후반부_평균매출": int(round(last_avg, 0)),
            "감소금액": int(round(decline_amt, 0)),
            "하락률(%)": round(decline_rate, 1),
            "감소고객사수": decline_customer_cnt,
            "반품금액": int(round(total_return_amt, 0)),
            "반품율(%)": round(return_rate, 1),
            "최근기울기": slope,
            "주요반품원인": top_reason,
        })

    item_rank = pd.DataFrame(rows)
    if not item_rank.empty:
        item_rank["품목하락점수"] = (
            scale_to_100(item_rank["감소금액"]) * 0.45 +
            scale_to_100(item_rank["하락률(%)"]) * 0.20 +
            scale_to_100(item_rank["감소고객사수"]) * 0.15 +
            scale_to_100(item_rank["반품금액"]) * 0.10 +
            scale_to_100(item_rank["최근기울기"], reverse=True) * 0.10
        ).round(1)
        item_rank["AI분석"] = item_rank.apply(
            lambda r: infer_ai_return_analysis(r) + " | " + infer_customer_item_decline_reason(r),
            axis=1
        )
        item_rank = item_rank.sort_values(
            ["품목하락점수", "감소금액", "하락률(%)"],
            ascending=[False, False, False]
        ).reset_index(drop=True)
        item_rank["순위"] = range(1, len(item_rank) + 1)

    item_rank = optimize_dataframe_memory(item_rank)
    item_monthly = optimize_dataframe_memory(item_monthly)
    item_customer_monthly = optimize_dataframe_memory(item_customer_monthly)
    return_reason_df = optimize_dataframe_memory(return_reason_df)
    customer_return_reason_df = optimize_dataframe_memory(customer_return_reason_df)

    return {
        "all_months": all_months,
        "first_half": first_half,
        "last_half": last_half,
        "item_rank": item_rank,
        "item_monthly": item_monthly,
        "item_customer_monthly": item_customer_monthly,
        "return_reason_df": return_reason_df,
        "customer_return_reason_df": customer_return_reason_df,
    }


@st.cache_data(show_spinner=False, max_entries=CACHE_DATA_MEDIUM_MAX_ENTRIES)
def build_growth_item_analysis(q):
    if q is None or q.empty:
        return {}

    df = q.copy()
    df["날짜"] = pd.to_datetime(df["날짜"], errors="coerce")
    df["월"] = df["날짜"].dt.strftime("%Y-%m")
    df = df[df["월"].notna() & (df["월"] != "")].copy()
    df = safe_make_product_label(df)

    for c in ["금액(원)", "수량(M2)"]:
        if c in df.columns:
            df[c] = pd.to_numeric(df[c], errors="coerce").fillna(0)
        else:
            df[c] = 0

    all_months = sorted(df["월"].unique().tolist())
    if len(all_months) < 2:
        return {
            "all_months": all_months,
            "item_rank": pd.DataFrame(),
            "item_monthly": pd.DataFrame(),
            "item_customer_monthly": pd.DataFrame(),
            "growth_customer_summary": pd.DataFrame(),
            "recent_month": None,
            "prev_month": None,
            "month_progress_ratio": 1.0,
            "latest_dt": None,
        }

    mid_idx = len(all_months) // 2
    first_half = all_months[:mid_idx] if mid_idx > 0 else [all_months[0]]
    last_half = all_months[mid_idx:] if mid_idx < len(all_months) else [all_months[-1]]

    recent_month = all_months[-1]
    prev_month = all_months[-2] if len(all_months) >= 2 else None

    month_progress_ratio, latest_dt, month_end = get_month_progress_ratio_from_df(df, "날짜")

    item_monthly = (
        df.groupby(["품목코드", "품목표시", "월"], dropna=False, observed=True)
        .agg(
            매출액=("금액(원)", "sum"),
            출고량=("수량(M2)", "sum"),
            출고횟수=("금액(원)", "count"),
            활성고객수=("거래처", "nunique"),
        )
        .reset_index()
    )
    item_monthly["날짜축"] = pd.to_datetime(item_monthly["월"] + "-01", errors="coerce")

    item_customer_monthly = (
        df.groupby(["품목코드", "품목표시", "거래처", "월"], dropna=False, observed=True)
        .agg(
            매출액=("금액(원)", "sum"),
            출고량=("수량(M2)", "sum"),
            출고횟수=("금액(원)", "count"),
        )
        .reset_index()
    )
    item_customer_monthly["거래처"] = item_customer_monthly["거래처"].astype(str).str.strip()
    item_customer_monthly["날짜축"] = pd.to_datetime(item_customer_monthly["월"] + "-01", errors="coerce")

    item_customer_by_code = {
        str(prod_code): g.copy()
        for prod_code, g in item_customer_monthly.groupby("품목코드", dropna=False, observed=True)
    }

    rows = []
    for (prod_code, prod_label), g in item_monthly.groupby(["품목코드", "품목표시"], observed=True):
        g = g.sort_values("월").copy()

        first_avg = g[g["월"].isin(first_half)]["매출액"].mean() if len(g[g["월"].isin(first_half)]) > 0 else 0
        last_avg = g[g["월"].isin(last_half)]["매출액"].mean() if len(g[g["월"].isin(last_half)]) > 0 else 0

        increase_amt = max(0.0, last_avg - first_avg)
        increase_rate = ((last_avg - first_avg) / first_avg * 100) if first_avg > 0 else (100.0 if last_avg > 0 else 0.0)
        slope = calc_slope(g["매출액"].tolist())

        recent_row = g[g["월"] == recent_month]
        prev_row = g[g["월"] == prev_month] if prev_month else pd.DataFrame()

        recent_sales = float(recent_row["매출액"].sum()) if not recent_row.empty else 0.0
        prev_sales = float(prev_row["매출액"].sum()) if not prev_row.empty else 0.0
        recent_ship_cnt = float(recent_row["출고횟수"].sum()) if not recent_row.empty else 0.0
        recent_active_customers = float(recent_row["활성고객수"].sum()) if not recent_row.empty else 0.0

        recent_calc = calc_recent_month_increase_score(
            recent_sales=recent_sales,
            prev_sales=prev_sales,
            progress_ratio=month_progress_ratio,
            recent_ship_cnt=recent_ship_cnt,
            recent_active_customers=recent_active_customers,
            recent_slope=slope
        )

        cust_sub = item_customer_by_code.get(str(prod_code), pd.DataFrame()).copy()

        first_c = (
            cust_sub[cust_sub["월"].isin(first_half)]
            .groupby("거래처", as_index=False)["매출액"]
            .mean()
            .rename(columns={"매출액": "전반평균"})
        )
        last_c = (
            cust_sub[cust_sub["월"].isin(last_half)]
            .groupby("거래처", as_index=False)["매출액"]
            .mean()
            .rename(columns={"매출액": "후반평균"})
        )
        cc = first_c.merge(last_c, on="거래처", how="outer").fillna(0)
        cc["증가금액"] = cc["후반평균"] - cc["전반평균"]
        increase_customer_cnt = int((cc["증가금액"] > 0).sum()) if not cc.empty else 0

        active_months = int((g["매출액"] > 0).sum())
        total_sales = float(g["매출액"].sum())

        rows.append({
            "품목코드": str(prod_code),
            "품목표시": str(prod_label),
            "전체매출액": total_sales,
            "전반부_평균매출": int(round(first_avg, 0)),
            "후반부_평균매출": int(round(last_avg, 0)),
            "증가금액": int(round(increase_amt, 0)),
            "증가율(%)": round(increase_rate, 1),
            "증가고객사수": increase_customer_cnt,
            "지속출고개월수": active_months,
            "최근월매출": int(round(recent_sales, 0)),
            "직전월매출": int(round(prev_sales, 0)),
            "최근월출고횟수": int(round(recent_ship_cnt, 0)),
            "최근월활성고객수": int(round(recent_active_customers, 0)),
            "최근기울기": slope,
            "최근월환산매출": int(round(recent_calc["최근월환산매출"], 0)),
            "최근월증가금액": int(round(recent_calc["최근월증가금액"], 0)),
            "최근월증가율(%)": round(recent_calc["최근월증가율(%)"], 1),
            "저출고고증가보너스": round(recent_calc["저출고고증가보너스"], 1),
            "집중출고보너스": round(recent_calc["집중출고보너스"], 1),
        })

    item_rank = pd.DataFrame(rows)
    if not item_rank.empty:
        item_rank["품목증가점수"] = (
            scale_to_100(item_rank["최근월증가금액"]) * 0.30 +
            scale_to_100(item_rank["최근월증가율(%)"]) * 0.22 +
            scale_to_100(item_rank["증가금액"]) * 0.15 +
            scale_to_100(item_rank["증가율(%)"]) * 0.10 +
            scale_to_100(item_rank["증가고객사수"]) * 0.08 +
            scale_to_100(item_rank["지속출고개월수"]) * 0.07 +
            scale_to_100(item_rank["최근기울기"]) * 0.05 +
            scale_to_100(item_rank["저출고고증가보너스"]) * 0.02 +
            scale_to_100(item_rank["집중출고보너스"]) * 0.01
        ).round(1)

        item_rank["AI분석"] = item_rank.apply(
            lambda r: infer_ai_growth_analysis(r) + " | " + infer_customer_item_growth_reason(r),
            axis=1
        )
        item_rank = item_rank.sort_values(
            ["품목증가점수", "최근월증가금액", "최근월증가율(%)", "증가금액"],
            ascending=[False, False, False, False]
        ).reset_index(drop=True)
        item_rank["순위"] = range(1, len(item_rank) + 1)

    growth_customer_rows = []
    for (prod_code, prod_label, cust_name), g in item_customer_monthly.groupby(["품목코드", "품목표시", "거래처"], observed=True):
        g = g.sort_values("월").copy()

        first_vals = g[g["월"].isin(first_half)]["매출액"]
        last_vals = g[g["월"].isin(last_half)]["매출액"]

        first_avg = float(first_vals.mean()) if len(first_vals) > 0 else 0.0
        last_avg = float(last_vals.mean()) if len(last_vals) > 0 else 0.0
        increase_amt = max(0.0, last_avg - first_avg)
        increase_rate = ((last_avg - first_avg) / first_avg * 100.0) if first_avg > 0 else (100.0 if last_avg > 0 else 0.0)

        recent_row = g[g["월"] == recent_month]
        prev_row = g[g["월"] == prev_month] if prev_month else pd.DataFrame()

        recent_sales = float(recent_row["매출액"].sum()) if not recent_row.empty else 0.0
        prev_sales = float(prev_row["매출액"].sum()) if not prev_row.empty else 0.0
        recent_ship_cnt = float(recent_row["출고횟수"].sum()) if not recent_row.empty else 0.0

        recent_calc = calc_recent_month_increase_score(
            recent_sales=recent_sales,
            prev_sales=prev_sales,
            progress_ratio=month_progress_ratio,
            recent_ship_cnt=recent_ship_cnt,
            recent_active_customers=1,
            recent_slope=calc_slope(g["매출액"].tolist())
        )

        active_months = int((g["매출액"] > 0).sum())
        slope = calc_slope(g["매출액"].tolist())

        growth_customer_rows.append({
            "품목코드": str(prod_code),
            "품목표시": str(prod_label),
            "거래처": str(cust_name).strip(),
            "전반부_평균매출": int(round(first_avg, 0)),
            "후반부_평균매출": int(round(last_avg, 0)),
            "증가금액": int(round(increase_amt, 0)),
            "증가율(%)": round(increase_rate, 1),
            "최근월매출": int(round(recent_sales, 0)),
            "직전월매출": int(round(prev_sales, 0)),
            "최근월환산매출": int(round(recent_calc["최근월환산매출"], 0)),
            "최근월증가금액": int(round(recent_calc["최근월증가금액"], 0)),
            "최근월증가율(%)": round(recent_calc["최근월증가율(%)"], 1),
            "최근월출고횟수": int(round(recent_ship_cnt, 0)),
            "지속출고개월수": active_months,
            "최근기울기": slope,
        })

    growth_customer_summary = pd.DataFrame(growth_customer_rows)
    if not growth_customer_summary.empty:
        growth_customer_summary["증가원인"] = growth_customer_summary.apply(infer_customer_item_growth_reason, axis=1)
        growth_customer_summary["AI분석"] = growth_customer_summary.apply(infer_ai_growth_analysis, axis=1)

    item_rank = optimize_dataframe_memory(item_rank)
    item_monthly = optimize_dataframe_memory(item_monthly)
    item_customer_monthly = optimize_dataframe_memory(item_customer_monthly)
    growth_customer_summary = optimize_dataframe_memory(growth_customer_summary)

    return {
        "all_months": all_months,
        "first_half": first_half,
        "last_half": last_half,
        "item_rank": item_rank,
        "item_monthly": item_monthly,
        "item_customer_monthly": item_customer_monthly,
        "growth_customer_summary": growth_customer_summary,
        "recent_month": recent_month,
        "prev_month": prev_month,
        "month_progress_ratio": month_progress_ratio,
        "latest_dt": latest_dt,
        "month_end": month_end,
    }


@st.cache_data(show_spinner=False, max_entries=CACHE_DATA_MEDIUM_MAX_ENTRIES)
def build_customer_sales_analysis(q, selected_end_month=None):
    if q is None or q.empty:
        return {
            "customer_summary": pd.DataFrame(),
            "customer_monthly": pd.DataFrame(),
            "customer_item_summary": pd.DataFrame(),
            "customer_item_monthly": pd.DataFrame(),
            "all_months": [],
        }

    df = q.copy()
    df["날짜"] = pd.to_datetime(df["날짜"], errors="coerce")
    df["월"] = df["날짜"].dt.strftime("%Y-%m")
    df = df[df["월"].notna() & (df["월"] != "")].copy()
    df = safe_make_product_label(df)

    for c in ["금액(원)", "수량(M2)", "단가(원/M2)", "가로폭(mm)"]:
        if c in df.columns:
            df[c] = pd.to_numeric(df[c], errors="coerce").fillna(0)
        else:
            df[c] = 0

    all_months = sorted(df["월"].dropna().astype(str).unique().tolist())

    customer_summary = (
        df.groupby("거래처", as_index=False, observed=True)
        .agg(
            총매출액=("금액(원)", "sum"),
            총판매량=("수량(M2)", "sum"),
            품목수=("품목표시", "nunique"),
            최근일자=("날짜", "max"),
        )
        .sort_values(["총매출액", "거래처"], ascending=[False, True])
        .reset_index(drop=True)
    )

    customer_monthly = (
        df.groupby(["거래처", "월"], as_index=False, observed=True)
        .agg(매출액=("금액(원)", "sum"))
        .sort_values(["거래처", "월"])
        .reset_index(drop=True)
    )
    customer_monthly["날짜축"] = pd.to_datetime(customer_monthly["월"] + "-01", errors="coerce")

    customer_item_monthly = (
        df.groupby(["거래처", "품목표시", "월"], as_index=False, observed=True)
        .agg(
            매출액=("금액(원)", "sum"),
            판매량=("수량(M2)", "sum"),
        )
        .sort_values(["거래처", "품목표시", "월"])
        .reset_index(drop=True)
    )
    customer_item_monthly["날짜축"] = pd.to_datetime(customer_item_monthly["월"] + "-01", errors="coerce")

    item_summary = (
        df.groupby(["거래처", "품목표시"], as_index=False, observed=True)
        .agg(
            총매출액=("금액(원)", "sum"),
            총판매량=("수량(M2)", "sum"),
            평균단가=("단가(원/M2)", "mean"),
            최근가로폭=("가로폭(mm)", lambda s: s.dropna().iloc[-1] if len(s.dropna()) > 0 else np.nan),
            최근일자=("날짜", "max"),
        )
    )

    if not customer_item_monthly.empty:
        base_map = (
            customer_item_monthly.sort_values(["거래처", "품목표시", "월"])
            .groupby(["거래처", "품목표시"], as_index=False, observed=True)
            .first()[["거래처", "품목표시", "매출액"]]
            .rename(columns={"매출액": "기준월매출"})
        )
        if selected_end_month:
            last_map = (
                customer_item_monthly[
                    customer_item_monthly["월"].astype(str) == str(selected_end_month)
                ]
                .groupby(["거래처", "품목표시"], as_index=False, observed=True)["매출액"]
                .sum()
                .rename(columns={"매출액": "최근월매출"})
            )
        else:
            last_map = (
                customer_item_monthly.sort_values(["거래처", "품목표시", "월"])
                .groupby(["거래처", "품목표시"], as_index=False, observed=True)
                .last()[["거래처", "품목표시", "매출액"]]
                .rename(columns={"매출액": "최근월매출"})
            )
        item_summary = item_summary.merge(base_map, on=["거래처", "품목표시"], how="left")
        item_summary = item_summary.merge(last_map, on=["거래처", "품목표시"], how="left")
    else:
        item_summary["기준월매출"] = 0
        item_summary["최근월매출"] = 0

    recent_price = (
        df.sort_values("날짜")
        .groupby(["거래처", "품목표시"], as_index=False, observed=True)
        .tail(1)[["거래처", "품목표시", "날짜", "단가(원/M2)"]]
        .rename(columns={"단가(원/M2)": "최근단가", "날짜": "최근단가일자"})
    )
    item_summary = item_summary.merge(recent_price, on=["거래처", "품목표시"], how="left")

    width_hist = (
        df.groupby(["거래처", "품목표시"], as_index=False, observed=True)["가로폭(mm)"]
        .apply(lambda s: ", ".join([
            str(int(v)) if pd.notna(v) and float(v).is_integer() else str(v)
            for v in pd.Series(s).dropna().unique()
        ]))
        .reset_index()
        .rename(columns={"가로폭(mm)": "가로폭이력"})
    )
    item_summary = item_summary.merge(width_hist, on=["거래처", "품목표시"], how="left")

    item_summary["기준월매출"] = pd.to_numeric(item_summary["기준월매출"], errors="coerce").fillna(0)
    item_summary["최근월매출"] = pd.to_numeric(item_summary["최근월매출"], errors="coerce").fillna(0)
    item_summary["변화율(%)"] = np.where(
        item_summary["기준월매출"] == 0,
        np.nan,
        ((item_summary["최근월매출"] - item_summary["기준월매출"]) / item_summary["기준월매출"]) * 100.0
    )

    analysis_rows = []
    if len(all_months) >= 2 and not customer_monthly.empty:
        mid_idx = len(all_months) // 2
        first_half = all_months[:mid_idx] if mid_idx > 0 else [all_months[0]]
        last_half = all_months[mid_idx:] if mid_idx < len(all_months) else [all_months[-1]]

        for cust_name in customer_monthly["거래처"].dropna().astype(str).unique():
            cust_month = customer_monthly[customer_monthly["거래처"].astype(str) == str(cust_name)].sort_values("월").copy()
            cust_detail = df[df["거래처"].astype(str) == str(cust_name)].copy()

            first_data = cust_month[cust_month["월"].isin(first_half)]["매출액"]
            last_data = cust_month[cust_month["월"].isin(last_half)]["매출액"]

            avg_first = float(first_data.mean()) if len(first_data) > 0 else 0.0
            avg_last = float(last_data.mean()) if len(last_data) > 0 else 0.0
            delta = avg_last - avg_first
            decline_amount = avg_first - avg_last
            total_sales = float(cust_month["매출액"].sum())

            if avg_first > 0:
                decline_rate = (decline_amount / avg_first) * 100.0
            else:
                decline_rate = 0.0

            monthly_vals = cust_month["매출액"].astype(float).tolist()
            slope = calc_slope(monthly_vals)
            cv = calc_cv(monthly_vals)

            recent_months = all_months[-3:] if len(all_months) >= 3 else all_months
            recent_data = cust_month[cust_month["월"].isin(recent_months)].sort_values("월")
            if len(recent_data) >= 2:
                recent_trend = recent_data["매출액"].pct_change().replace([np.inf, -np.inf], np.nan).dropna()
                recent_neg_ratio = float((recent_trend < 0).mean()) if len(recent_trend) > 0 else 0.0
                recent_avg_change = float(recent_trend.mean()) if len(recent_trend) > 0 else 0.0
            else:
                recent_neg_ratio = 0.0
                recent_avg_change = 0.0

            first_products = cust_detail[cust_detail["월"].isin(first_half)]["품목표시"].nunique() if "품목표시" in cust_detail.columns else 0
            last_products = cust_detail[cust_detail["월"].isin(last_half)]["품목표시"].nunique() if "품목표시" in cust_detail.columns else 0
            product_decline = max(0, first_products - last_products)
            product_decline_ratio = (product_decline / max(1, first_products)) if first_products > 0 else 0.0

            analysis_rows.append({
                "거래처": str(cust_name),
                "전체_매출액": int(round(total_sales, 0)),
                "전반부_평균매출": int(round(avg_first, 0)),
                "후반부_평균매출": int(round(avg_last, 0)),
                "평균증감액": int(round(delta, 0)),
                "실제감소액": int(round(max(0.0, decline_amount), 0)),
                "하락률(%)": round(decline_rate, 1),
                "기울기": slope,
                "CV": cv,
                "최근음수비중": recent_neg_ratio,
                "최근평균증감": recent_avg_change,
                "전반부_품목수": int(first_products),
                "후반부_품목수": int(last_products),
                "품목감소확산도": round(product_decline_ratio, 3),
            })

    customer_analysis = pd.DataFrame(analysis_rows)

    if not customer_analysis.empty:
        base_score = (
            scale_to_100(customer_analysis["전체_매출액"]) * 0.35 +
            scale_to_100(customer_analysis["후반부_평균매출"]) * 0.20 +
            scale_to_100(customer_analysis["기울기"]) * 0.15 +
            scale_to_100(customer_analysis["최근평균증감"]) * 0.10 +
            scale_to_100(customer_analysis["품목감소확산도"], reverse=True) * 0.10 +
            scale_to_100(customer_analysis["CV"], reverse=True) * 0.10
        ).round(1)

        customer_analysis["AI_평가점수"] = base_score
        customer_analysis["진행현황"] = customer_analysis.apply(infer_customer_sales_status, axis=1)
        customer_analysis["분석_내역"] = customer_analysis.apply(infer_customer_sales_analysis, axis=1)

        customer_analysis["AI분석"] = customer_analysis.apply(
            lambda r: (
                f"진행현황 {r.get('진행현황', '안정')} | "
                f"매출규모 {int(r.get('전체_매출액', 0)):,}원 | "
                f"전반 {int(r.get('전반부_평균매출', 0)):,}원 → 후반 {int(r.get('후반부_평균매출', 0)):,}원 | "
                f"{'감소 압력 존재' if float(r.get('기울기', 0)) < 0 else '상승/회복 흐름'}"
            ),
            axis=1
        )

        customer_summary = customer_summary.merge(
            customer_analysis,
            on="거래처",
            how="left"
        )
    else:
        customer_summary["전체_매출액"] = customer_summary["총매출액"]
        customer_summary["전반부_평균매출"] = 0
        customer_summary["후반부_평균매출"] = 0
        customer_summary["평균증감액"] = 0
        customer_summary["실제감소액"] = 0
        customer_summary["하락률(%)"] = 0.0
        customer_summary["기울기"] = 0.0
        customer_summary["CV"] = 0.0
        customer_summary["최근음수비중"] = 0.0
        customer_summary["최근평균증감"] = 0.0
        customer_summary["전반부_품목수"] = 0
        customer_summary["후반부_품목수"] = 0
        customer_summary["품목감소확산도"] = 0.0
        customer_summary["AI_평가점수"] = 50.0
        customer_summary["진행현황"] = "안정"
        customer_summary["분석_내역"] = "분석 기간 부족 또는 거래 데이터 부족"
        customer_summary["AI분석"] = "분석 기간 부족"

    item_analysis_rows = []
    if len(all_months) >= 2 and not customer_item_monthly.empty:
        mid_idx = len(all_months) // 2
        first_half = all_months[:mid_idx] if mid_idx > 0 else [all_months[0]]
        last_half = all_months[mid_idx:] if mid_idx < len(all_months) else [all_months[-1]]

        grouped = customer_item_monthly.groupby(["거래처", "품목표시"], dropna=False, observed=True)
        for (cust_name, item_name), g in grouped:
            g = g.sort_values("월").copy()
            first_vals = g[g["월"].isin(first_half)]["매출액"]
            last_vals = g[g["월"].isin(last_half)]["매출액"]

            first_avg = float(first_vals.mean()) if len(first_vals) > 0 else 0.0
            last_avg = float(last_vals.mean()) if len(last_vals) > 0 else 0.0
            delta_avg = last_avg - first_avg

            item_analysis_rows.append({
                "거래처": str(cust_name),
                "품목표시": str(item_name),
                "전반부_평균매출": int(round(first_avg, 0)),
                "후반부_평균매출": int(round(last_avg, 0)),
                "평균증감액": int(round(delta_avg, 0)),
            })

    item_analysis_df = pd.DataFrame(item_analysis_rows)
    if not item_analysis_df.empty:
        item_summary = item_summary.merge(
            item_analysis_df,
            on=["거래처", "품목표시"],
            how="left"
        )
    else:
        item_summary["전반부_평균매출"] = 0
        item_summary["후반부_평균매출"] = 0
        item_summary["평균증감액"] = 0

    item_summary = item_summary.sort_values(["거래처", "총매출액", "품목표시"], ascending=[True, False, True]).reset_index(drop=True)

    return {
        "customer_summary": customer_summary,
        "customer_monthly": customer_monthly,
        "customer_item_summary": item_summary,
        "customer_item_monthly": customer_item_monthly,
        "all_months": all_months,
    }


@st.cache_data(show_spinner=False, max_entries=CACHE_DATA_MEDIUM_MAX_ENTRIES)
def build_customer_integrated_analysis(q, selected_customers_tuple, selected_end_month=None):
    if q is None or q.empty:
        return {
            "integrated_summary": pd.DataFrame(),
            "integrated_monthly": pd.DataFrame(),
            "integrated_item_summary": pd.DataFrame(),
            "integrated_item_monthly": pd.DataFrame(),
            "raw_df": pd.DataFrame(),
            "all_months": [],
            "group_name": "선택거래처합계",
            "selected_customers": [],
        }

    selected_customers = [str(x).strip() for x in (selected_customers_tuple or []) if str(x).strip() != ""]

    df = q.copy()
    df["날짜"] = pd.to_datetime(df["날짜"], errors="coerce")
    df["월"] = df["날짜"].dt.strftime("%Y-%m")
    df = df[df["월"].notna() & (df["월"] != "")].copy()
    df = safe_make_product_label(df)

    if "거래처" in df.columns:
        df["거래처"] = df["거래처"].astype(str).str.strip()

    if selected_customers:
        df = df[df["거래처"].isin(selected_customers)].copy()

    if df.empty:
        return {
            "integrated_summary": pd.DataFrame(),
            "integrated_monthly": pd.DataFrame(),
            "integrated_item_summary": pd.DataFrame(),
            "integrated_item_monthly": pd.DataFrame(),
            "raw_df": pd.DataFrame(),
            "all_months": [],
            "group_name": "선택거래처합계",
            "selected_customers": selected_customers,
        }

    for c in ["금액(원)", "수량(M2)", "단가(원/M2)", "가로폭(mm)"]:
        if c in df.columns:
            df[c] = pd.to_numeric(df[c], errors="coerce").fillna(0)
        else:
            df[c] = 0

    all_months = sorted(df["월"].dropna().astype(str).unique().tolist())
    group_name = "선택거래처합계" if len(selected_customers) >= 2 else (selected_customers[0] if len(selected_customers) == 1 else "전체거래처합계")

    summary_total_sales = float(df["금액(원)"].sum())
    summary_total_qty = float(df["수량(M2)"].sum())
    summary_item_count = int(df["품목표시"].nunique()) if "품목표시" in df.columns else 0
    summary_recent_date = pd.to_datetime(df["날짜"], errors="coerce").max()

    integrated_monthly = (
        df.groupby("월", as_index=False)
        .agg(매출액=("금액(원)", "sum"))
        .sort_values("월")
        .reset_index(drop=True)
    )
    integrated_monthly["날짜축"] = pd.to_datetime(integrated_monthly["월"] + "-01", errors="coerce")

    integrated_item_monthly = (
        df.groupby(["품목표시", "월"], as_index=False)
        .agg(
            매출액=("금액(원)", "sum"),
            판매량=("수량(M2)", "sum"),
        )
        .sort_values(["품목표시", "월"])
        .reset_index(drop=True)
    )
    integrated_item_monthly["날짜축"] = pd.to_datetime(integrated_item_monthly["월"] + "-01", errors="coerce")

    integrated_item_summary = (
        df.groupby("품목표시", as_index=False)
        .agg(
            총매출액=("금액(원)", "sum"),
            총판매량=("수량(M2)", "sum"),
            평균단가=("단가(원/M2)", "mean"),
            최근가로폭=("가로폭(mm)", lambda s: s.dropna().iloc[-1] if len(s.dropna()) > 0 else np.nan),
            최근일자=("날짜", "max"),
        )
    )

    if not integrated_item_monthly.empty:
        base_map = (
            integrated_item_monthly.sort_values(["품목표시", "월"])
            .groupby(["품목표시"], as_index=False)
            .first()[["품목표시", "매출액"]]
            .rename(columns={"매출액": "기준월매출"})
        )
        if selected_end_month:
            last_map = (
                integrated_item_monthly[
                    integrated_item_monthly["월"].astype(str) == str(selected_end_month)
                ]
                .groupby(["품목표시"], as_index=False)["매출액"]
                .sum()
                .rename(columns={"매출액": "최근월매출"})
            )
        else:
            last_map = (
                integrated_item_monthly.sort_values(["품목표시", "월"])
                .groupby(["품목표시"], as_index=False)
                .last()[["품목표시", "매출액"]]
                .rename(columns={"매출액": "최근월매출"})
            )
        integrated_item_summary = integrated_item_summary.merge(base_map, on=["품목표시"], how="left")
        integrated_item_summary = integrated_item_summary.merge(last_map, on=["품목표시"], how="left")
    else:
        integrated_item_summary["기준월매출"] = 0
        integrated_item_summary["최근월매출"] = 0

    recent_price = (
        df.sort_values("날짜")
        .groupby(["품목표시"], as_index=False)
        .tail(1)[["품목표시", "날짜", "단가(원/M2)"]]
        .rename(columns={"단가(원/M2)": "최근단가", "날짜": "최근단가일자"})
    )
    integrated_item_summary = integrated_item_summary.merge(recent_price, on=["품목표시"], how="left")

    width_hist = (
        df.groupby(["품목표시"], as_index=False)["가로폭(mm)"]
        .apply(lambda s: ", ".join([
            str(int(v)) if pd.notna(v) and float(v).is_integer() else str(v)
            for v in pd.Series(s).dropna().unique()
        ]))
        .reset_index()
        .rename(columns={"가로폭(mm)": "가로폭이력"})
    )
    integrated_item_summary = integrated_item_summary.merge(width_hist, on=["품목표시"], how="left")

    integrated_item_summary["기준월매출"] = pd.to_numeric(integrated_item_summary["기준월매출"], errors="coerce").fillna(0)
    integrated_item_summary["최근월매출"] = pd.to_numeric(integrated_item_summary["최근월매출"], errors="coerce").fillna(0)
    integrated_item_summary["변화율(%)"] = np.where(
        integrated_item_summary["기준월매출"] == 0,
        np.nan,
        ((integrated_item_summary["최근월매출"] - integrated_item_summary["기준월매출"]) / integrated_item_summary["기준월매출"]) * 100.0
    )

    if len(all_months) >= 2 and not integrated_monthly.empty:
        mid_idx = len(all_months) // 2
        first_half = all_months[:mid_idx] if mid_idx > 0 else [all_months[0]]
        last_half = all_months[mid_idx:] if mid_idx < len(all_months) else [all_months[-1]]

        first_data = integrated_monthly[integrated_monthly["월"].isin(first_half)]["매출액"]
        last_data = integrated_monthly[integrated_monthly["월"].isin(last_half)]["매출액"]

        avg_first = float(first_data.mean()) if len(first_data) > 0 else 0.0
        avg_last = float(last_data.mean()) if len(last_data) > 0 else 0.0
        delta = avg_last - avg_first
        decline_amount = avg_first - avg_last
        decline_rate = (decline_amount / avg_first) * 100.0 if avg_first > 0 else 0.0

        monthly_vals = integrated_monthly["매출액"].astype(float).tolist()
        slope = calc_slope(monthly_vals)
        cv = calc_cv(monthly_vals)

        recent_months = all_months[-3:] if len(all_months) >= 3 else all_months
        recent_data = integrated_monthly[integrated_monthly["월"].isin(recent_months)].sort_values("월")
        if len(recent_data) >= 2:
            recent_trend = recent_data["매출액"].pct_change().replace([np.inf, -np.inf], np.nan).dropna()
            recent_neg_ratio = float((recent_trend < 0).mean()) if len(recent_trend) > 0 else 0.0
            recent_avg_change = float(recent_trend.mean()) if len(recent_trend) > 0 else 0.0
        else:
            recent_neg_ratio = 0.0
            recent_avg_change = 0.0

        first_products = df[df["월"].isin(first_half)]["품목표시"].nunique() if "품목표시" in df.columns else 0
        last_products = df[df["월"].isin(last_half)]["품목표시"].nunique() if "품목표시" in df.columns else 0
        product_decline = max(0, first_products - last_products)
        product_decline_ratio = (product_decline / max(1, first_products)) if first_products > 0 else 0.0

        integrated_summary = pd.DataFrame([{
            "분석대상": group_name,
            "선택거래처수": len(selected_customers) if len(selected_customers) > 0 else df["거래처"].nunique(),
            "전체_매출액": int(round(summary_total_sales, 0)),
            "총판매량": float(summary_total_qty),
            "품목수": int(summary_item_count),
            "최근일자": summary_recent_date,
            "전반부_평균매출": int(round(avg_first, 0)),
            "후반부_평균매출": int(round(avg_last, 0)),
            "평균증감액": int(round(delta, 0)),
            "실제감소액": int(round(max(0.0, decline_amount), 0)),
            "하락률(%)": round(decline_rate, 1),
            "기울기": slope,
            "CV": cv,
            "최근음수비중": recent_neg_ratio,
            "최근평균증감": recent_avg_change,
            "전반부_품목수": int(first_products),
            "후반부_품목수": int(last_products),
            "품목감소확산도": round(product_decline_ratio, 3),
        }])

        integrated_summary["AI_평가점수"] = 50.0
        integrated_summary["진행현황"] = integrated_summary.apply(infer_customer_sales_status, axis=1)
        integrated_summary["분석_내역"] = integrated_summary.apply(infer_customer_sales_analysis, axis=1)
        integrated_summary["AI분석"] = integrated_summary.apply(
            lambda r: (
                f"분석대상 {r.get('분석대상', group_name)} | "
                f"진행현황 {r.get('진행현황', '안정')} | "
                f"매출규모 {int(r.get('전체_매출액', 0)):,}원 | "
                f"전반 {int(r.get('전반부_평균매출', 0)):,}원 → 후반 {int(r.get('후반부_평균매출', 0)):,}원 | "
                f"{'감소 압력 존재' if float(r.get('기울기', 0)) < 0 else '상승/회복 흐름'}"
            ),
            axis=1
        )
    else:
        integrated_summary = pd.DataFrame([{
            "분석대상": group_name,
            "선택거래처수": len(selected_customers) if len(selected_customers) > 0 else df["거래처"].nunique(),
            "전체_매출액": int(round(summary_total_sales, 0)),
            "총판매량": float(summary_total_qty),
            "품목수": int(summary_item_count),
            "최근일자": summary_recent_date,
            "전반부_평균매출": 0,
            "후반부_평균매출": 0,
            "평균증감액": 0,
            "실제감소액": 0,
            "하락률(%)": 0.0,
            "기울기": 0.0,
            "CV": 0.0,
            "최근음수비중": 0.0,
            "최근평균증감": 0.0,
            "전반부_품목수": 0,
            "후반부_품목수": 0,
            "품목감소확산도": 0.0,
            "AI_평가점수": 50.0,
            "진행현황": "안정",
            "분석_내역": "분석 기간 부족 또는 거래 데이터 부족",
            "AI분석": "분석 기간 부족",
        }])

    item_analysis_rows = []
    if len(all_months) >= 2 and not integrated_item_monthly.empty:
        mid_idx = len(all_months) // 2
        first_half = all_months[:mid_idx] if mid_idx > 0 else [all_months[0]]
        last_half = all_months[mid_idx:] if mid_idx < len(all_months) else [all_months[-1]]

        grouped = integrated_item_monthly.groupby(["품목표시"], dropna=False)
        for item_name, g in grouped:
            if isinstance(item_name, tuple):
                item_name = item_name[0]
            g = g.sort_values("월").copy()
            first_vals = g[g["월"].isin(first_half)]["매출액"]
            last_vals = g[g["월"].isin(last_half)]["매출액"]

            first_avg = float(first_vals.mean()) if len(first_vals) > 0 else 0.0
            last_avg = float(last_vals.mean()) if len(last_vals) > 0 else 0.0
            delta_avg = last_avg - first_avg

            item_analysis_rows.append({
                "품목표시": str(item_name),
                "전반부_평균매출": int(round(first_avg, 0)),
                "후반부_평균매출": int(round(last_avg, 0)),
                "평균증감액": int(round(delta_avg, 0)),
            })

    item_analysis_df = pd.DataFrame(item_analysis_rows)
    if not item_analysis_df.empty:
        integrated_item_summary = integrated_item_summary.merge(
            item_analysis_df,
            on=["품목표시"],
            how="left"
        )
    else:
        integrated_item_summary["전반부_평균매출"] = 0
        integrated_item_summary["후반부_평균매출"] = 0
        integrated_item_summary["평균증감액"] = 0

    integrated_item_summary = integrated_item_summary.sort_values(
        ["총매출액", "품목표시"], ascending=[False, True]
    ).reset_index(drop=True)

    return {
        "integrated_summary": integrated_summary,
        "integrated_monthly": integrated_monthly,
        "integrated_item_summary": integrated_item_summary,
        "integrated_item_monthly": integrated_item_monthly,
        "raw_df": df.copy(),
        "all_months": all_months,
        "group_name": group_name,
        "selected_customers": selected_customers,
    }


DEFAULT_FILE = "data.xlsx"


def get_session_dataset(uploaded, path):
    """Keep one private dataset per session; never share mutable frames across users."""
    if uploaded is not None:
        # Streamlit gives each uploaded file an ID; replacing even same-named files invalidates it.
        upload_id = getattr(uploaded, "file_id", None)
        raw = None if upload_id is not None else uploaded.getvalue()
        source_key = ("upload", upload_id, uploaded.name, uploaded.size,
                      None if raw is None else hashlib.sha256(raw).hexdigest())
    else:
        stat = os.stat(path)
        source_key = ("local", os.path.realpath(path), stat.st_size,
                      stat.st_mtime_ns, stat.st_ctime_ns)
        raw = None
    source_key = ("loader-v2",) + source_key
    cached = st.session_state.get("_perf_dataset")
    if cached is None or cached["source_key"] != source_key:
        if raw is None:
            if uploaded is not None:
                raw = uploaded.getvalue()
            else:
                with open(path, "rb") as source:
                    raw = source.read()
                after = os.stat(path)
                if (stat.st_size, stat.st_mtime_ns, stat.st_ctime_ns) != (
                        after.st_size, after.st_mtime_ns, after.st_ctime_ns):
                    raise RuntimeError("데이터 파일이 읽는 중 변경되었습니다. 잠시 후 새로고침해 주세요.")
        signature = hashlib.sha256(raw).hexdigest()
        with st.spinner("데이터를 처음 준비하고 있습니다. 이후 검색에는 준비된 데이터를 재사용합니다."):
            frames = load_excel(raw)
            cached = {"source_key": source_key, "signature": signature,
                      "frames": frames, "cost_lookup": build_cost_lookup(frames[5], frames[6]),
                      "item_rate_map": build_item_increase_rate_map(frames[7])}
        for key in ("_perf_option_scope", "_perf_applied_scope"):
            st.session_state.pop(key, None)
        st.session_state["_perf_dataset"] = cached
    return cached


def get_option_pairs(rec, signature, dept_col, manager_col, departments, managers,
                     customers, start, end):
    key = (signature, dept_col, manager_col, tuple(departments), tuple(managers),
           tuple(customers), start, end)
    cached = st.session_state.get("_perf_option_scope")
    if cached is None or cached[0] != key:
        cols = list(dict.fromkeys(c for c in ["날짜", dept_col, manager_col, "거래처",
                                             "품목코드", "점착제코드"] if c in rec.columns))
        scope = apply_filters(rec[cols], dept_col=dept_col, manager_col=manager_col,
                              sel_dept=departments, sel_manager=managers, sel_cust=customers,
                              start_ts=start, end_ts=end)
        cached = (key, build_filter_pair_frame(scope))
        st.session_state["_perf_option_scope"] = cached
    return cached[1]


def get_applied_scopes(rec, signature, dept_col, manager_col, departments, managers,
                       customers, products, adhesives, start, end):
    key = (signature, dept_col, manager_col, tuple(departments), tuple(managers),
           tuple(customers), tuple(products), tuple(adhesives), start, end)
    cached = st.session_state.get("_perf_applied_scope")
    if cached is None or cached[0] != key:
        scope = apply_filters(rec, dept_col=dept_col, manager_col=manager_col,
                              sel_dept=departments, sel_manager=managers, sel_cust=customers,
                              start_ts=start, end_ts=end)
        # Independent frame objects preserve caller isolation without copying column buffers.
        result = (apply_filters(scope, sel_prod=products, sel_adh=adhesives)
                  if products or adhesives else scope.copy(deep=False))
        cached = (key, scope, result)
        st.session_state["_perf_applied_scope"] = cached
    # Shallow copies use pandas copy-on-write; cached frames must remain untouched.
    return cached[1].copy(deep=False), cached[2].copy(deep=False)

st.markdown('<div class="app-main-title">출고 이력 검색(거래처/품목/가로폭/점착제)</div>', unsafe_allow_html=True)

uploaded = st.session_state.get("sidebar_data_uploader")

if uploaded is None and not os.path.exists(DEFAULT_FILE):
    st.error("기본 데이터 파일(data.xlsx)을 찾을 수 없습니다. 사이드바에서 파일을 업로드해 주세요.")
    st.stop()

dataset = get_session_dataset(uploaded, DEFAULT_FILE)
rec, alias, prod, adh, cust, bom, raw_cost, item_status = dataset["frames"]
cost_lookup = dataset["cost_lookup"]
item_rate_map = dataset["item_rate_map"]

st.sidebar.markdown('<div class="sidebar-filter-title">검색 필터</div>', unsafe_allow_html=True)

dept_col = "담당부서" if "담당부서" in rec.columns else ("영업담당부서" if "영업담당부서" in rec.columns else None)
manager_col = "담당자" if "담당자" in rec.columns else None

filter_source_signature = dataset["signature"]
filter_meta_cache_key = f"{filter_source_signature}|{dept_col}|{manager_col}"
if st.session_state.get("_filter_meta_cache_key") != filter_meta_cache_key:
    st.session_state["_filter_meta_cache_key"] = filter_meta_cache_key
    st.session_state["_filter_meta_cache_value"] = build_sidebar_filter_metadata(
        rec,
        dept_col=dept_col,
        manager_col=manager_col,
    )

dept_options, manager_options, cust_options, prod_options, adh_options, date_min, date_max = st.session_state.get(
    "_filter_meta_cache_value",
    ([], [], [], [], [], None, None),
)
default_start_date = get_default_filter_start_date(date_min, date_max)

if st.session_state.get("_filter_loaded_signature") != filter_source_signature:
    reset_filter_state_defaults(date_min=date_min, date_max=date_max, reset_applied=True)
    st.session_state["_filter_loaded_signature"] = filter_source_signature

initialize_filter_state("flt_has_applied", False)
initialize_filter_state("flt_sel_dept", [])
initialize_filter_state("flt_sel_manager", [])
initialize_filter_state("flt_sel_cust", [])
initialize_filter_state("flt_sel_prod", [])
initialize_filter_state("flt_sel_adh", [])
if default_start_date is not None:
    initialize_filter_state("flt_start_date", default_start_date)
if date_max is not None and pd.notna(date_max):
    initialize_filter_state("flt_end_date", date_max.date())

initialize_filter_state("flt_widget_sel_dept", sanitize_multiselect_state(st.session_state.get("flt_sel_dept", []), dept_options))
initialize_filter_state("flt_widget_sel_manager", sanitize_multiselect_state(st.session_state.get("flt_sel_manager", []), manager_options))
initialize_filter_state("flt_widget_sel_cust", sanitize_multiselect_state(st.session_state.get("flt_sel_cust", []), cust_options))
initialize_filter_state("flt_widget_sel_prod", sanitize_multiselect_state(st.session_state.get("flt_sel_prod", []), prod_options))
initialize_filter_state("flt_widget_sel_adh", sanitize_multiselect_state(st.session_state.get("flt_sel_adh", []), adh_options))
initialize_filter_state("flt_prod_option_query", "")
initialize_filter_state("flt_adh_option_query", "")
if date_min is not None and pd.notna(date_min):
    initialize_filter_state("flt_widget_start_date", sanitize_date_state(st.session_state.get("flt_start_date", default_start_date if default_start_date is not None else date_min.date()), date_min.date(), date_max.date() if date_max is not None and pd.notna(date_max) else None))
if date_max is not None and pd.notna(date_max):
    initialize_filter_state("flt_widget_end_date", sanitize_date_state(st.session_state.get("flt_end_date", date_max.date()), date_min.date() if date_min is not None and pd.notna(date_min) else None, date_max.date()))

# 업로드 파일이 바뀌거나 옵션 목록이 달라져도 이전 값이 잔류하지 않도록 위젯 상태를 정리
st.session_state["flt_sel_dept"] = sanitize_multiselect_state(st.session_state.get("flt_sel_dept", []), dept_options)
st.session_state["flt_sel_manager"] = sanitize_multiselect_state(st.session_state.get("flt_sel_manager", []), manager_options)
st.session_state["flt_sel_cust"] = sanitize_multiselect_state(st.session_state.get("flt_sel_cust", []), cust_options)
st.session_state["flt_sel_prod"] = sanitize_multiselect_state(st.session_state.get("flt_sel_prod", []), prod_options)
st.session_state["flt_sel_adh"] = sanitize_multiselect_state(st.session_state.get("flt_sel_adh", []), adh_options)
st.session_state["flt_widget_sel_dept"] = sanitize_multiselect_state(st.session_state.get("flt_widget_sel_dept", []), dept_options)
st.session_state["flt_widget_sel_manager"] = sanitize_multiselect_state(st.session_state.get("flt_widget_sel_manager", []), manager_options)
st.session_state["flt_widget_sel_cust"] = sanitize_multiselect_state(st.session_state.get("flt_widget_sel_cust", []), cust_options)
st.session_state["flt_widget_sel_prod"] = sanitize_multiselect_state(st.session_state.get("flt_widget_sel_prod", []), prod_options)
st.session_state["flt_widget_sel_adh"] = sanitize_multiselect_state(st.session_state.get("flt_widget_sel_adh", []), adh_options)
if date_min is not None and pd.notna(date_min):
    st.session_state["flt_start_date"] = sanitize_date_state(st.session_state.get("flt_start_date", default_start_date if default_start_date is not None else date_min.date()), date_min.date(), date_max.date() if date_max is not None and pd.notna(date_max) else None)
    st.session_state["flt_widget_start_date"] = sanitize_date_state(st.session_state.get("flt_widget_start_date", default_start_date if default_start_date is not None else date_min.date()), date_min.date(), date_max.date() if date_max is not None and pd.notna(date_max) else None)
if date_max is not None and pd.notna(date_max):
    st.session_state["flt_end_date"] = sanitize_date_state(st.session_state.get("flt_end_date", date_max.date()), date_min.date() if date_min is not None and pd.notna(date_min) else None, date_max.date())
    st.session_state["flt_widget_end_date"] = sanitize_date_state(st.session_state.get("flt_widget_end_date", date_max.date()), date_min.date() if date_min is not None and pd.notna(date_min) else None, date_max.date())

widget_sel_dept_for_options = sanitize_multiselect_state(st.session_state.get("flt_widget_sel_dept", []), dept_options)
widget_sel_manager_for_options = sanitize_multiselect_state(st.session_state.get("flt_widget_sel_manager", []), manager_options)
widget_sel_cust_for_options = sanitize_multiselect_state(st.session_state.get("flt_widget_sel_cust", []), cust_options)
widget_start_date_for_options = sanitize_date_state(
    st.session_state.get("flt_widget_start_date", default_start_date if default_start_date is not None else (date_min.date() if date_min is not None and pd.notna(date_min) else None)),
    date_min.date() if date_min is not None and pd.notna(date_min) else None,
    date_max.date() if date_max is not None and pd.notna(date_max) else None,
) if date_min is not None and pd.notna(date_min) else None
widget_end_date_for_options = sanitize_date_state(
    st.session_state.get("flt_widget_end_date", date_max.date() if date_max is not None and pd.notna(date_max) else None),
    date_min.date() if date_min is not None and pd.notna(date_min) else None,
    date_max.date() if date_max is not None and pd.notna(date_max) else None,
) if date_max is not None and pd.notna(date_max) else None

widget_start_ts_for_options = pd.to_datetime(widget_start_date_for_options) if widget_start_date_for_options is not None else None
widget_end_ts_for_options = pd.to_datetime(widget_end_date_for_options) if widget_end_date_for_options is not None else None
if widget_end_ts_for_options is not None:
    widget_end_ts_for_options = widget_end_ts_for_options + pd.Timedelta(days=1) - pd.Timedelta(microseconds=1)

option_pair_df = get_option_pairs(
    rec, filter_source_signature, dept_col, manager_col,
    widget_sel_dept_for_options, widget_sel_manager_for_options,
    widget_sel_cust_for_options, widget_start_ts_for_options, widget_end_ts_for_options,
)

cross_prod_options, cross_adh_options = build_cross_filtered_option_sets(
    option_pair_df,
    prod_query=st.session_state.get("flt_prod_option_query", ""),
    adh_query=st.session_state.get("flt_adh_option_query", ""),
)

prod_display_options, prod_match_count = build_option_view(
    tuple(cross_prod_options),
    query=st.session_state.get("flt_prod_option_query", ""),
    selected_values=tuple(st.session_state.get("flt_widget_sel_prod", [])),
    limit=200,
)
adh_display_options, adh_match_count = build_option_view(
    tuple(cross_adh_options),
    query=st.session_state.get("flt_adh_option_query", ""),
    selected_values=tuple(st.session_state.get("flt_widget_sel_adh", [])),
    limit=200,
)

st.sidebar.text_input("품목코드 옵션 찾기", key="flt_prod_option_query", placeholder="예: HY80")
st.sidebar.caption(f"품목코드 후보: {prod_match_count:,}건" + (" (표시 최대 200건)" if prod_match_count > 200 else ""))
st.sidebar.text_input("점착제코드 옵션 찾기", key="flt_adh_option_query", placeholder="예: P700")
st.sidebar.caption(f"점착제코드 후보: {adh_match_count:,}건" + (" (표시 최대 200건)" if adh_match_count > 200 else ""))

sidebar_filter_container = st.sidebar.container()
with sidebar_filter_container:
    render_filter_multiselect_expander(
        "담당부서",
        dept_options,
        key="flt_widget_sel_dept",
        placeholder="Choose options",
    )
    render_filter_multiselect_expander(
        "담당자",
        manager_options,
        key="flt_widget_sel_manager",
        placeholder="Choose options",
    )
    render_filter_multiselect_expander(
        "거래처",
        cust_options,
        key="flt_widget_sel_cust",
        placeholder="Choose options",
    )
    render_filter_multiselect_expander(
        "품목코드",
        prod_display_options,
        key="flt_widget_sel_prod",
        placeholder="Choose options",
    )
    render_filter_multiselect_expander(
        "점착제코드",
        adh_display_options,
        key="flt_widget_sel_adh",
        placeholder="Choose options",
    )

    if date_min is not None and pd.notna(date_min) and date_max is not None and pd.notna(date_max):
        date_col1, date_col2 = st.columns(2)
        with date_col1:
            st.date_input(
                "시작일",
                min_value=date_min.date(),
                max_value=date_max.date(),
                key="flt_widget_start_date"
            )
        with date_col2:
            st.date_input(
                "종료일",
                min_value=date_min.date(),
                max_value=date_max.date(),
                key="flt_widget_end_date"
            )

    apply_col, reset_col = st.columns(2)
    apply_filters_clicked = apply_col.button("필터 적용", use_container_width=True)
    reset_filters_clicked = reset_col.button(
        "초기화",
        use_container_width=True,
        on_click=reset_filter_state_defaults,
        kwargs={"date_min": date_min, "date_max": date_max, "reset_applied": False},
    )

if apply_filters_clicked:
    set_filter_state_pair("flt_sel_dept", "flt_widget_sel_dept", sanitize_multiselect_state(st.session_state.get("flt_widget_sel_dept", []), dept_options))
    set_filter_state_pair("flt_sel_manager", "flt_widget_sel_manager", sanitize_multiselect_state(st.session_state.get("flt_widget_sel_manager", []), manager_options))
    set_filter_state_pair("flt_sel_cust", "flt_widget_sel_cust", sanitize_multiselect_state(st.session_state.get("flt_widget_sel_cust", []), cust_options))
    set_filter_state_pair("flt_sel_prod", "flt_widget_sel_prod", sanitize_multiselect_state(st.session_state.get("flt_widget_sel_prod", []), prod_options))
    set_filter_state_pair("flt_sel_adh", "flt_widget_sel_adh", sanitize_multiselect_state(st.session_state.get("flt_widget_sel_adh", []), adh_options))
    if date_min is not None and pd.notna(date_min):
        set_filter_state_pair("flt_start_date", "flt_widget_start_date", sanitize_date_state(st.session_state.get("flt_widget_start_date", date_min.date()), date_min.date(), date_max.date() if date_max is not None and pd.notna(date_max) else None))
    if date_max is not None and pd.notna(date_max):
        set_filter_state_pair("flt_end_date", "flt_widget_end_date", sanitize_date_state(st.session_state.get("flt_widget_end_date", date_max.date()), date_min.date() if date_min is not None and pd.notna(date_min) else None, date_max.date()))
    st.session_state["flt_has_applied"] = True

sel_dept = sanitize_multiselect_state(st.session_state.get("flt_sel_dept", []), dept_options)
sel_manager = sanitize_multiselect_state(st.session_state.get("flt_sel_manager", []), manager_options)
sel_cust = sanitize_multiselect_state(st.session_state.get("flt_sel_cust", []), cust_options)
sel_prod = sanitize_multiselect_state(st.session_state.get("flt_sel_prod", []), prod_options)
sel_adh = sanitize_multiselect_state(st.session_state.get("flt_sel_adh", []), adh_options)

sdate = sanitize_date_state(st.session_state.get("flt_start_date") if date_min is not None and pd.notna(date_min) else None, date_min.date() if date_min is not None and pd.notna(date_min) else None, date_max.date() if date_max is not None and pd.notna(date_max) else None)
edate = sanitize_date_state(st.session_state.get("flt_end_date") if date_max is not None and pd.notna(date_max) else None, date_min.date() if date_min is not None and pd.notna(date_min) else None, date_max.date() if date_max is not None and pd.notna(date_max) else None)
selected_end_month = None
start_ts = None
end_ts = None

if sdate is not None and edate is not None:
    if sdate > edate:
        st.sidebar.error("시작일은 종료일보다 늦을 수 없습니다.")
        st.stop()
    start_ts = pd.Timestamp(sdate)
    end_ts = pd.Timestamp(edate) + pd.Timedelta(days=1) - pd.Timedelta(microseconds=1)
    selected_end_month = pd.Timestamp(edate).strftime("%Y-%m")

st.sidebar.markdown("---")
st.sidebar.caption("💡 견적 레퍼런스: 품목코드·점착제코드·기간 필터 위주로 사용하세요.")
lazy_tab_labels = [
    "🔎 품목 검색",
    "🧭 견적 레퍼런스(업체별)",
    "📊 거래처별 매출 분석",
    "📊 거래처통합분석",
    "🧾 원자재 원가 조회",
    "🔄 제품 대체 전환",
    "🏷️ 견적 레퍼런스",
    "💰 품목별 수익성",
    "🏢 업체별 수익성 시뮬레이션",
    "📉 매출 하락 분석",
    "📈 매출 상승 분석",
    "📉 매출 감소 품목 분석",
    "📈 매출 증가 품목 분석",
    "🗂️ 원자료",
]
default_nav_tab = "🔎 품목 검색"


def _sync_from_sidebar_tab():
    selected = st.session_state.get("lazy_active_tab", default_nav_tab)
    if selected not in lazy_tab_labels:
        selected = default_nav_tab
    st.session_state["active_main_tab"] = selected
    st.session_state["main_tab_value"] = selected


def _sync_from_main_tab():
    selected = st.session_state.get("main_tab_value", default_nav_tab)
    if selected not in lazy_tab_labels:
        selected = default_nav_tab
    st.session_state["active_main_tab"] = selected
    if st.session_state.get("lazy_tabs_enabled", True):
        st.session_state["lazy_active_tab"] = selected


initialize_filter_state("active_main_tab", default_nav_tab)
if st.session_state.get("active_main_tab") not in lazy_tab_labels:
    st.session_state["active_main_tab"] = default_nav_tab
current_active_tab = st.session_state.get("active_main_tab", default_nav_tab)
st.session_state["main_tab_value"] = current_active_tab
st.session_state["lazy_active_tab"] = current_active_tab

st.sidebar.toggle(
    "고속 모드(선택 탭만 계산)",
    value=True,
    key="lazy_tabs_enabled",
    help="켜면 선택한 탭만 무거운 계산을 실행하여 속도를 높입니다.",
)
lazy_tabs_enabled = st.session_state.get("lazy_tabs_enabled", True)
if lazy_tabs_enabled:
    st.sidebar.selectbox(
        "고속 모드 계산 대상",
        options=lazy_tab_labels,
        key="lazy_active_tab",
        on_change=_sync_from_sidebar_tab,
    )
else:
    st.session_state["lazy_active_tab"] = current_active_tab

st.pills(
    "메인 탭",
    options=lazy_tab_labels,
    selection_mode="single",
    key="main_tab_value",
    on_change=_sync_from_main_tab,
)
active_main_tab = st.session_state.get("active_main_tab", current_active_tab)
lazy_active_tab = st.session_state.get("lazy_active_tab", active_main_tab)

filters_ready = bool(st.session_state.get("flt_has_applied", False))
filter_wait_message = "검색 필터를 설정한 뒤 '필터 적용'을 눌러 주세요. 초기화 후에는 이전 결과를 유지하고, 다시 적용할 때만 새 결과를 계산합니다."

if filters_ready:
    q_quote_scope, q = get_applied_scopes(
        rec, filter_source_signature, dept_col, manager_col,
        sel_dept, sel_manager, sel_cust, sel_prod, sel_adh, start_ts, end_ts,
    )
    st.sidebar.caption(f"현재 필터 결과: {len(q):,}건")
else:
    q_quote_scope = rec.iloc[0:0].copy()
    q = rec.iloc[0:0].copy()
    st.sidebar.caption("현재 필터 결과: 적용 전")

st.sidebar.markdown("---")
with st.sidebar.expander("시스템 정보 (버전 확인)", expanded=False):
    # [추가] requirements.txt 버전 고정 전, 실제 설치된 버전을 확인용.
    # 배포된 앱에서는 오른쪽 아래 'Manage app' 로그에서도 확인할 수 있습니다.
    st.caption("버전 고정 전 실제 설치 버전 확인용입니다.")
    st.write(f"**Streamlit** : `{st.__version__}`")
    st.write(f"**Pandas** : `{pd.__version__}`")
    st.write(f"**NumPy** : `{np.__version__}`")
    st.write(f"**Plotly** : `{getattr(plotly, '__version__', '확인 불가')}`")
    st.write(f"**Python** : `{sys.version.split()[0]}`")
    st.write(f"**확인 시각** : `{pd.Timestamp.now().strftime('%Y-%m-%d %H:%M')}`")

with st.sidebar.expander("데이터 파일 관리", expanded=False):
    uploaded = st.file_uploader("엑셀 파일 업로드", type=["xlsx"], key="sidebar_data_uploader")
    st.caption("업로드 시 해당 파일을 우선 사용하고, 미업로드 시 기본 data.xlsx를 사용합니다.")

if active_main_tab == "🔎 품목 검색":
    if lazy_tabs_enabled and lazy_active_tab != "🔎 품목 검색":
        st.caption("고속 모드에서 이 탭은 선택 시 계산합니다.")
    else:
            st.subheader("🔎 품목 검색 — 시작일 ~ 종료일 데이터 기준")

            q_recent = q_quote_scope.copy()
            if dept_col and sel_dept:
                q_recent = q_recent[q_recent[dept_col].astype(str).str.strip().isin(sel_dept)]
            if manager_col and sel_manager:
                q_recent = q_recent[q_recent[manager_col].astype(str).str.strip().isin(sel_manager)]
            if sel_cust and "거래처" in q_recent.columns:
                q_recent = q_recent[q_recent["거래처"].astype(str).isin(sel_cust)]
            if sel_prod and "품목코드" in q_recent.columns:
                q_recent = q_recent[q_recent["품목코드"].astype(str).isin(sel_prod)]
            if sel_adh and "점착제코드" in q_recent.columns:
                q_recent = q_recent[q_recent["점착제코드"].astype(str).isin(sel_adh)]

            # ── 조회 기간: 고정 '최근 6개월' 대신 사이드바의 시작일/종료일을 그대로 사용 ──
            period_start_dt = pd.to_datetime(start_ts, errors="coerce") if start_ts is not None else pd.NaT
            period_end_dt = pd.to_datetime(end_ts, errors="coerce") if end_ts is not None else pd.NaT
            if pd.isna(period_end_dt) and "날짜" in q_recent.columns:
                period_end_dt = pd.to_datetime(q_recent["날짜"], errors="coerce").max()
            if pd.isna(period_start_dt) and "날짜" in q_recent.columns:
                period_start_dt = pd.to_datetime(q_recent["날짜"], errors="coerce").min()
            if "날짜" in q_recent.columns and (pd.notna(period_start_dt) or pd.notna(period_end_dt)):
                recent_dates = pd.to_datetime(q_recent["날짜"], errors="coerce")
                _from_dt = period_start_dt if pd.notna(period_start_dt) else recent_dates.min()
                _to_dt = period_end_dt if pd.notna(period_end_dt) else recent_dates.max()
                q_recent = q_recent[
                    recent_dates.between(pd.Timestamp(_from_dt), pd.Timestamp(_to_dt), inclusive="both")
                ]

            if "단가(원/M2)" in q_recent.columns:
                q_recent = q_recent[q_recent["단가(원/M2)"].notna() & (q_recent["단가(원/M2)"] > 0)]

            for col in ["품목코드", "품목명(공식)"]:
                if col in q_recent.columns:
                    q_recent = q_recent[~q_recent[col].astype(str).str.contains("샘플", case=False, na=False)]

            filter_cols = st.columns(5)
            facestock_kw = filter_cols[0].text_input("원지", key="product_search_facestock", placeholder="예: 모조")
            facestock_spec_kw = filter_cols[1].text_input("원지(평량/두께)", key="product_search_facestock_spec", placeholder="예: 80")
            liner_kw = filter_cols[2].text_input("이형지", key="product_search_liner", placeholder="예: 백그")
            liner_spec_kw = filter_cols[3].text_input("이형지(평량/두께)", key="product_search_liner_spec", placeholder="예: 100")
            adhesive_kw = filter_cols[4].text_input("점착제", key="product_search_adhesive", placeholder="예: 270")

            if not filters_ready:
                st.info(filter_wait_message)
            elif q_recent.empty:
                st.warning("시작일 ~ 종료일 조건에 맞는 데이터가 없습니다.")
            else:
                bom_lookup = build_product_bom_lookup(tuple(sorted(q_recent["품목코드"].dropna().astype(str).unique().tolist())))
                q_recent_search = q_recent.merge(bom_lookup, on="품목코드", how="left") if not bom_lookup.empty else q_recent.copy()

                search_rules = [
                    ("_원지검색", facestock_kw),
                    ("_원지사양검색", facestock_spec_kw),
                    ("_이형지검색", liner_kw),
                    ("_이형지사양검색", liner_spec_kw),
                    ("_점착제검색", adhesive_kw),
                ]
                for col_name, keyword in search_rules:
                    normalized_kw = normalize_product_search_text(keyword)
                    if normalized_kw:
                        if col_name not in q_recent_search.columns:
                            q_recent_search[col_name] = ""
                        q_recent_search = q_recent_search[
                            to_text_series(q_recent_search[col_name]).str.contains(normalized_kw, case=False, na=False)
                        ]

                period_label = "기간 정보 없음"
                if pd.notna(period_start_dt) and pd.notna(period_end_dt):
                    period_label = f"{pd.Timestamp(period_start_dt).strftime('%Y-%m-%d')} ~ {pd.Timestamp(period_end_dt).strftime('%Y-%m-%d')}"
                st.caption(f"조회 기간(시작일 ~ 종료일): {period_label} · 조회건수: {len(q_recent_search):,}건")

                if q_recent_search.empty:
                    st.info("입력한 BOM 조건과 일치하는 품목이 없습니다.")
                else:
                    recent_overview, _, _, _ = build_quote_reference(q_recent_search)
                    # ── 기준폭이력 오른쪽에 표시할 제조원가Ⅰ 금액(BOM_제조원가 연동) 결합 ──
                    #    값이 없으면 빈칸으로 두어(0원 아님) 오해하지 않도록 문자열로 포맷합니다.
                    if (
                        not recent_overview.empty
                        and cost_lookup is not None
                        and not cost_lookup.empty
                        and "제조원가Ⅰ(㎡)" in cost_lookup.columns
                    ):
                        _ps_cost = cost_lookup[["품목코드", "제조원가Ⅰ(㎡)"]].copy()
                        _ps_cost["품목코드"] = to_text_series(_ps_cost["품목코드"], strip=True)
                        _ps_cost = _ps_cost.drop_duplicates(subset=["품목코드"], keep="first")
                        recent_overview["품목코드"] = to_text_series(recent_overview["품목코드"], strip=True)
                        recent_overview = recent_overview.merge(_ps_cost, on="품목코드", how="left")
                    if "제조원가Ⅰ(㎡)" not in recent_overview.columns:
                        recent_overview["제조원가Ⅰ(㎡)"] = np.nan
                    recent_overview["제조원가Ⅰ"] = recent_overview["제조원가Ⅰ(㎡)"].apply(
                        lambda v: _fmt_value(v, 1)
                    )
                    overview_cols = [
                        "품목코드", "점착제코드", "재단구분", "기준폭이력", "가로폭이력", "제조원가Ⅰ", "최저단가최근날짜", "최저단가", "최고단가최근날짜", "최고단가", "거래처수",
                        "총출고횟수", "월평균_출고량", "월평균_매출", "총량_M2", "총매출액"
                    ]
                    overview_cols = [c for c in overview_cols if c in recent_overview.columns]
                    product_search_view = recent_overview[overview_cols].copy() if overview_cols else pd.DataFrame()
                    if not product_search_view.empty:
                        product_search_view = product_search_view.rename(columns={
                            "최저단가최근날짜": "일자(低)",
                            "최고단가최근날짜": "일자(高)",
                        })

                    if not product_search_view.empty:
                        sort_cols = [c for c in ["품목코드", "점착제코드", "일자(低)", "일자(高)"] if c in product_search_view.columns]
                        if sort_cols:
                            product_search_view = product_search_view.sort_values(sort_cols, kind="mergesort").reset_index(drop=True)

                    product_search_table_height = calc_table_height(
                        product_search_view,
                        min_rows=6,
                        max_rows=14,
                    )

                    product_search_event = clean_and_safe_display(
                        product_search_view,
                        height=product_search_table_height,
                        pinned_cols=["품목코드"],
                        text_cols=["품목코드", "점착제코드", "재단구분", "기준폭이력", "가로폭이력", "제조원가Ⅰ", "일자(低)", "일자(高)"],
                        column_width_overrides={
                            "품목코드": 165,
                            "점착제코드": 90,
                            "재단구분": 90,
                            "기준폭이력": 120,
                            "가로폭이력": 260,
                            "제조원가Ⅰ": 88,
                            "일자(低)": 95,
                            "최저단가": 70,
                            "일자(高)": 95,
                            "최고단가": 70,
                            "거래처수": 70,
                            "총출고횟수": 85,
                            "월평균_출고량": 95,
                            "월평균_매출": 95,
                            "총량_M2": 85,
                            "총매출액": 110,
                        },
                        selection_key="product_search_row_select",
                        selection_mode="multi-row",
                    )

                    # ── 신규: 선택 품목 거래처별 분석 ──
                    #    원가 카드는 '드롭다운으로 1개 선택' / 거래처별 출고 이력은 '선택 품목별 블록 순차 표시'
                    _ps_sel_rows = []
                    if product_search_event is not None:
                        try:
                            _ps_sel = product_search_event["selection"]
                        except Exception:
                            _ps_sel = getattr(product_search_event, "selection", None)
                        if _ps_sel is not None:
                            try:
                                _ps_sel_rows = list(_ps_sel["rows"])
                            except Exception:
                                try:
                                    _ps_sel_rows = list(_ps_sel.rows)
                                except Exception:
                                    _ps_sel_rows = []

                    # 체크박스 다중 선택 → 품목코드 목록(표 순서 유지 · 중복 제거)
                    _ps_selected_codes = []
                    for _ps_r in _ps_sel_rows:
                        try:
                            _ps_ri = int(_ps_r)
                        except Exception:
                            continue
                        if 0 <= _ps_ri < len(product_search_view):
                            _ps_code = str(product_search_view.iloc[_ps_ri]["품목코드"])
                            if _ps_code not in _ps_selected_codes:
                                _ps_selected_codes.append(_ps_code)

                    if _ps_selected_codes:
                        st.markdown("---")
                        _ps_multi = len(_ps_selected_codes) > 1
                        _ps_rule_date = pd.Timestamp("2026-04-15")

                        if _ps_multi:
                            st.markdown(f"#### 선택 품목 거래처별 분석 — {len(_ps_selected_codes)}개 품목")
                            st.caption("원가 카드는 아래 드롭다운에서 고른 품목 1개만 표시하고, 거래처별 출고 이력은 선택한 품목 전체를 순서대로 블록으로 쌓아 보여줍니다.")
                            st.caption("선택 품목: " + " · ".join(_ps_selected_codes))

                            # ── 원가 카드: 드롭다운으로 1개 품목 선택 ──
                            _ps_cost_pick_key = "product_search_cost_card_pick"
                            if st.session_state.get(_ps_cost_pick_key) not in _ps_selected_codes:
                                st.session_state[_ps_cost_pick_key] = _ps_selected_codes[0]
                            _ps_cost_pick = str(st.selectbox(
                                "원가 카드로 확인할 품목 (1개 선택)",
                                options=_ps_selected_codes,
                                key=_ps_cost_pick_key,
                                help="원가 카드는 한 번에 1개 품목만 표시합니다. 이력 표는 선택 품목 전체가 아래에 순서대로 표시됩니다.",
                            ))
                            _ps_cost_row = (
                                cost_lookup[cost_lookup["품목코드"].astype(str) == _ps_cost_pick].copy()
                                if (cost_lookup is not None and not cost_lookup.empty and "품목코드" in cost_lookup.columns)
                                else pd.DataFrame()
                            )
                            _ps_cost_info = _ps_cost_row.iloc[0] if not _ps_cost_row.empty else pd.Series(dtype=object)
                            render_product_cost_card(
                                _ps_cost_pick,
                                _ps_cost_info,
                                heading="##### 원가 카드 (BOM_제조원가 연동)",
                                caption="선택한 품목코드의 제조원가 — [견적 레퍼런스] 탭의 원가 카드와 동일한 데이터를 표시합니다. (위 드롭다운에서 고른 1개 품목)",
                            )
                            _ps_graph_code = _ps_cost_pick
                        else:
                            _ps_single_code = str(_ps_selected_codes[0])
                            st.markdown(f"#### 선택 품목 거래처별 분석 — {_ps_single_code}")
                            st.caption("👥 거래처별 검색 탭과 동일한 표를, 선택한 품목 1개만 계산해 탭 이동 없이 바로 보여줍니다. (고속 모드 원칙 유지 · 리스트에서 다른 품목을 클릭하면 이 표만 교체됩니다)")
                            _ps_cost_row = (
                                cost_lookup[cost_lookup["품목코드"].astype(str) == _ps_single_code].copy()
                                if (cost_lookup is not None and not cost_lookup.empty and "품목코드" in cost_lookup.columns)
                                else pd.DataFrame()
                            )
                            _ps_cost_info = _ps_cost_row.iloc[0] if not _ps_cost_row.empty else pd.Series(dtype=object)
                            render_product_cost_card(
                                _ps_single_code,
                                _ps_cost_info,
                                heading="##### 원가 카드 (BOM_제조원가 연동)",
                                caption="선택한 품목코드의 제조원가 — [견적 레퍼런스] 탭의 원가 카드와 동일한 데이터를 표시합니다.",
                            )
                            _ps_graph_code = _ps_single_code

                        # ── [추가] 선택 품목 월별 매출 그래프 (거래처별 매출분석 탭과 동일 형식) ──
                        st.markdown("#### 선택 품목 월별 매출 그래프")
                        if _ps_multi:
                            st.caption(f"위 원가 카드에서 고른 품목({_ps_graph_code}) 기준입니다. (그래프는 원가 카드와 동일하게 품목 1개만 표시합니다)")
                        _ps_graph_src = (
                            q_recent[q_recent["품목코드"].astype(str).str.strip() == str(_ps_graph_code).strip()].copy()
                            if ("품목코드" in q_recent.columns and not q_recent.empty)
                            else pd.DataFrame()
                        )
                        if not _ps_graph_src.empty and "날짜" in _ps_graph_src.columns:
                            _ps_graph_src["날짜"] = pd.to_datetime(_ps_graph_src["날짜"], errors="coerce")
                            _ps_graph_src = _ps_graph_src[_ps_graph_src["날짜"].notna()].copy()
                            _ps_graph_src["월"] = _ps_graph_src["날짜"].dt.strftime("%Y-%m")
                            for _ps_gc in ["금액(원)", "수량(M2)"]:
                                _ps_graph_src[_ps_gc] = (
                                    pd.to_numeric(_ps_graph_src[_ps_gc], errors="coerce").fillna(0)
                                    if _ps_gc in _ps_graph_src.columns else 0
                                )
                            _ps_graph_month = (
                                _ps_graph_src.groupby("월", as_index=False)
                                .agg(매출액=("금액(원)", "sum"), 판매량=("수량(M2)", "sum"))
                                .sort_values("월")
                                .reset_index(drop=True)
                            )
                        else:
                            _ps_graph_month = pd.DataFrame()

                        if _ps_graph_month.empty:
                            st.info("선택 품목의 월별 매출 그래프를 생성할 데이터가 없습니다.")
                        else:
                            _ps_graph_all_months = (
                                sorted(pd.to_datetime(q_recent["날짜"], errors="coerce").dropna().dt.strftime("%Y-%m").unique().tolist())
                                if "날짜" in q_recent.columns else []
                            )
                            month_axis_single = build_month_axis_frame(
                                _ps_graph_all_months if _ps_graph_all_months else _ps_graph_month["월"].tolist()
                            )
                            single_sales = align_monthly_series(month_axis_single, _ps_graph_month[["월", "매출액"]], "매출액")
                            single_qty = align_monthly_series(month_axis_single, _ps_graph_month[["월", "판매량"]], "판매량")

                            fig_single = go.Figure()
                            fig_single.add_trace(go.Bar(
                                x=single_qty["날짜축"],
                                y=single_qty["판매량"],
                                name="월출고 수량(M2)",
                                marker_color="rgba(54, 162, 235, 0.58)",
                                text=[f"{v:,.1f}" if pd.notna(v) and v != 0 else "" for v in single_qty["판매량"]],
                                textposition="outside",
                                yaxis="y2",
                                hovertemplate="월: %{x|%Y-%m}<br>출고량: %{y:,.1f} M2<extra></extra>",
                            ))
                            fig_single.add_trace(go.Scatter(
                                x=single_sales["날짜축"],
                                y=single_sales["매출액"],
                                mode="lines+markers+text",
                                name=str(_ps_graph_code),
                                line=dict(color="#e74c3c", width=3),
                                marker=dict(size=8),
                                text=[sales_to_manwon_label(v) if pd.notna(v) and v != 0 else "" for v in single_sales["매출액"]],
                                textposition="top center",
                                textfont=dict(size=9),
                                cliponaxis=False,
                                hovertemplate="월: %{x|%Y-%m}<br>매출: %{y:,.0f}원<extra></extra>",
                            ))
                            fig_single.update_layout(
                                title=f"{_ps_graph_code} 월별 매출 / 출고량 추이",
                                height=430,
                                hovermode="x unified",
                                margin=dict(l=20, r=55, t=40, b=90),
                                yaxis=dict(title="매출액(원)", tickformat=",", automargin=True),
                                yaxis2=dict(
                                    title="출고량(M2)",
                                    overlaying="y",
                                    side="right",
                                    tickformat=",.1f",
                                    automargin=True,
                                    showgrid=False,
                                ),
                                legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1),
                            )
                            fig_single = add_year_month_axis(fig_single, month_axis_single["날짜축"])
                            render_plotly_chart(fig_single, use_container_width=True, key=f"ps_item_monthly_{_ps_graph_code}")

                        st.markdown(
                            f"###### 거래처별 출고 이력 — 선택 품목 {len(_ps_selected_codes)}개 순차 표시"
                            if _ps_multi else "###### 거래처별 출고 이력"
                        )

                        # ── 거래처별 출고 이력: 선택 품목별 블록 순차 표시 ──
                        _ps_block_total = len(_ps_selected_codes)
                        for _ps_block_i, _ps_code in enumerate(_ps_selected_codes, start=1):
                            _ps_code = str(_ps_code)
                            if _ps_block_total > 1:
                                if _ps_block_i > 1:
                                    st.markdown("---")
                                st.markdown(f"### {_ps_block_i} / {_ps_block_total} · 품목 {_ps_code}")
                                st.caption("이 품목의 거래처별 출고 이력을 품목 1개만 계산해 보여줍니다. (아래에서 행을 클릭하면 해당 거래처 원자료가 표시됩니다)")

                            _ps_src = q[q["품목코드"].astype(str) == _ps_code].copy() if "품목코드" in q.columns else pd.DataFrame()
                            _ps_cust_df = build_customer_history_table(_ps_src)

                            # 견적 레퍼런스 탭과 동일 사양: 기본 인상기준일 2026-04-15 + 품목현황 시트 인상률,
                            # 최근날짜가 기준일 이전이면 레퍼런스단가 = 최근단가 × (1 + 인상률)
                            if not _ps_cust_df.empty and "최근날짜" in _ps_cust_df.columns and "최근단가" in _ps_cust_df.columns:
                                _ps_rule_df = build_default_quote_price_rules(default_date=_ps_rule_date, target_product_code=_ps_code)
                                _ps_rate_hit = lookup_item_increase_rate(_ps_code, item_rate_map)
                                if _ps_rate_hit is not None:
                                    _ps_rule_df["인상률(%)"] = float(_ps_rate_hit["rate"])
                                _ps_adj = apply_quote_price_adjustments(
                                    _ps_cust_df,
                                    rules_df=_ps_rule_df,
                                    default_date=_ps_rule_date,
                                    target_product_code=_ps_code,
                                )
                                _ps_cust_df = _ps_cust_df.copy()
                                for _c in ["단가인상기준일", "적용인상률(%)", "레퍼런스단가"]:
                                    _ps_cust_df[_c] = _ps_adj[_c].values
                                _ps_cols = list(_ps_cust_df.columns)
                                _ps_new = ["단가인상기준일", "적용인상률(%)", "레퍼런스단가"]
                                _ps_base = [c for c in _ps_cols if c not in _ps_new]
                                _ps_pos = _ps_base.index("최근날짜") + 1
                                _ps_cust_df = _ps_cust_df[_ps_base[:_ps_pos] + _ps_new + _ps_base[_ps_pos:]]
                                if _ps_rate_hit is not None:
                                    st.caption(f"💹 단가 인상 반영: 기준일 2026-04-15 · 품목현황 인상률 {float(_ps_rate_hit['rate']):,.2f}% — 최근날짜가 기준일 이전인 거래처만 레퍼런스단가에 반영됩니다. (견적 레퍼런스 탭과 동일 기준)")
                                else:
                                    st.caption("ℹ️ 품목현황 시트에서 이 품목의 인상률을 찾지 못해 적용인상률 0.00% (레퍼런스단가 = 최근단가)로 표시합니다.")

                            if _ps_cust_df.empty:
                                st.info(f"'{_ps_code}' 품목이 현재 사이드바 필터(품목코드·점착제코드) 결과에 포함되지 않습니다. 사이드바 필터를 조정하거나 '초기화' 후 다시 시도해 주세요.")
                                continue

                            _ps_n_cust = _ps_cust_df["거래처"].nunique() if "거래처" in _ps_cust_df.columns else 0
                            if start_ts is not None and end_ts is not None:
                                _ps_period_txt = f"{start_ts.strftime('%Y-%m-%d')} ~ {end_ts.strftime('%Y-%m-%d')}"
                            else:
                                _ps_period_txt = "적용된 필터 기간"
                            st.caption(f"적용 기간: {_ps_period_txt} · 거래처 {_ps_n_cust}개 · {len(_ps_cust_df):,}행")

                            # 품목별로 위젯 key를 분리해 다중 블록에서 충돌하지 않도록 함
                            _ps_key_suffix = f"{_ps_block_i}_{abs(hash(_ps_code)) % 100000}"
                            _ps_cust_event = clean_and_safe_display(
                                _ps_cust_df,
                                pinned_cols=["거래처", "품목코드"],
                                text_cols=["거래처", "품목코드", "점착제코드", "점착제명", "재단구분", "기준폭이력", "가로폭이력", "최근날짜", "단가인상기준일", "담당자"],
                                height=calc_table_height(_ps_cust_df),
                                column_width_overrides={
                                    "거래처": 170,
                                    "품목코드": 145,
                                    "점착제코드": 95,
                                    "점착제명": 120,
                                    "재단구분": 90,
                                    "기준폭이력": 120,
                                    "가로폭이력": 260,
                                    "최근날짜": 95,
                                    "단가인상기준일": 105,
                                    "적용인상률(%)": 95,
                                    "레퍼런스단가": 95,
                                    "최근단가": 70,
                                    "출고횟수": 70,
                                    "월평균_출고량": 95,
                                    "월평균_매출": 95,
                                    "총량_M2": 80,
                                    "매출액": 105,
                                    "담당자": 95,
                                },
                                selection_key=f"ps_cust_history_select_{_ps_key_suffix}",
                            )
                            st.caption("위 목록에서 거래처 행을 클릭하면 해당 거래처의 원자료(필터 적용됨과 동일한 구성)가 아래에 표시됩니다 — 탭 이동 없이 이력과 원자료를 한 화면에서 확인할 수 있습니다.")

                            _ps_raw_rows = []
                            if _ps_cust_event is not None:
                                try:
                                    _ps_payload = _ps_cust_event["selection"]
                                except Exception:
                                    _ps_payload = getattr(_ps_cust_event, "selection", None)
                                if _ps_payload is not None:
                                    try:
                                        _ps_raw_rows = list(_ps_payload["rows"])
                                    except Exception:
                                        try:
                                            _ps_raw_rows = list(getattr(_ps_payload, "rows", []) or [])
                                        except Exception:
                                            _ps_raw_rows = []

                            if not _ps_raw_rows:
                                st.info("위 '거래처별 출고 이력'에서 거래처 행을 클릭하면 해당 거래처·품목·점착제의 원자료 전체(날짜 최신순)가 여기에 표시됩니다.")
                            else:
                                _ps_sel_row = _ps_cust_df.iloc[int(_ps_raw_rows[0])]
                                _ps_raw_matched = _ps_src.copy()
                                for _c in ["거래처", "품목코드", "점착제코드", "점착제명"]:
                                    if _c in _ps_raw_matched.columns:
                                        _left = _ps_raw_matched[_c].fillna("").astype(str).str.strip().replace({"nan": "", "None": "", "NaT": ""})
                                        _rv = _ps_sel_row.get(_c)
                                        _right = "" if pd.isna(_rv) else str(_rv).strip()
                                        _ps_raw_matched = _ps_raw_matched[_left == _right]
                                st.markdown("#### 🗂️ 원자료 보기 — 선택 거래처 (필터 적용됨)")
                                if _ps_raw_matched.empty:
                                    st.info("해당 조합의 원자료가 없습니다.")
                                else:
                                    _ps_raw_priority_cols = [
                                        "날짜", "거래처", "담당부서", "영업담당부서", "담당자", "재단구분",
                                        "품목코드", "점착제코드", "점착제명", "기준폭", "가로폭(mm)", "길이(m)", "수량(M2)", "가로폭이력",
                                        "단가(원/M2)", "금액(원)", "최근날짜", "최근단가", "비고"
                                    ]
                                    _ps_raw_cols = [c for c in _ps_raw_priority_cols if c in _ps_raw_matched.columns]
                                    _ps_raw_cols += [c for c in _ps_raw_matched.columns if c not in _ps_raw_cols]
                                    _ps_raw_display = _ps_raw_matched[_ps_raw_cols].copy()
                                    if "날짜" in _ps_raw_display.columns:
                                        _ps_raw_display = _ps_raw_display.sort_values("날짜", ascending=False)
                                    _ps_raw_total = len(_ps_raw_display)
                                    _ps_raw_qty = pd.to_numeric(_ps_raw_display["수량(M2)"], errors="coerce").sum() if "수량(M2)" in _ps_raw_display.columns else 0.0
                                    _ps_raw_amt = pd.to_numeric(_ps_raw_display["금액(원)"], errors="coerce").sum() if "금액(원)" in _ps_raw_display.columns else 0.0
                                    _ps_raw_cap = 5000
                                    if _ps_raw_total > _ps_raw_cap:
                                        st.caption(f"속도 최적화를 위해 상위 {_ps_raw_cap:,}행만 표시합니다 (원자료 탭과 동일 규칙). 전체 {_ps_raw_total:,}행은 CSV로 내려받을 수 있습니다.")
                                    else:
                                        st.caption(f"원자료 {_ps_raw_total:,}행 · 총수량 {_ps_raw_qty:,.1f}㎡ · 총금액 {int(round(_ps_raw_amt)):,}원")
                                    st.download_button(
                                        "📥 거래처 원자료 CSV 다운로드",
                                        data=_ps_raw_display.to_csv(index=False, encoding="utf-8-sig").encode("utf-8-sig"),
                                        file_name=f"품목검색_거래처원자료_{_ps_block_i}.csv",
                                        mime="text/csv",
                                        key=f"download_ps_cust_raw_csv_{_ps_key_suffix}",
                                    )
                                    if _ps_raw_total > _ps_raw_cap:
                                        _ps_raw_display = _ps_raw_display.head(_ps_raw_cap)
                                    clean_and_safe_display(
                                        _ps_raw_display,
                                        pinned_cols=["거래처", "품목코드"],
                                        text_cols=["거래처", "품목코드", "점착제코드", "점착제명", "재단구분", "가로폭이력", "최근날짜", "월", "비고", "담당부서", "영업담당부서", "담당자"],
                                        height=calc_table_height(_ps_raw_display, min_rows=3, max_rows=18),
                                        column_width_overrides={
                                            "날짜": 95,
                                            "거래처": 120,
                                            "담당부서": 110,
                                            "영업담당부서": 120,
                                            "담당자": 95,
                                            "재단구분": 90,
                                            "품목코드": 145,
                                            "점착제코드": 95,
                                            "점착제명": 120,
                                            "기준폭": 90,
                                            "가로폭(mm)": 90,
                                            "길이(m)": 90,
                                            "가로폭이력": 220,
                                            "수량(M2)": 90,
                                            "단가(원/M2)": 95,
                                            "금액(원)": 95,
                                            "최근날짜": 95,
                                            "최근단가": 85,
                                            "비고": 220,
                                        },
                                    )

if active_main_tab == "🏷️ 견적 레퍼런스":
    if lazy_tabs_enabled and lazy_active_tab != "🏷️ 견적 레퍼런스":
        st.caption("고속 모드에서 이 탭은 선택 시 계산합니다.")
    else:
            st.subheader("🏷️ 견적 레퍼런스 — 기준 견적가 & 판매 동향")
            q_ref = q.copy()

            if "단가(원/M2)" in q_ref.columns:
                q_ref = q_ref[q_ref["단가(원/M2)"].notna() & (q_ref["단가(원/M2)"] > 0)]

            for col in ["품목코드", "품목명(공식)"]:
                if col in q_ref.columns:
                    q_ref = q_ref[~q_ref[col].astype(str).str.contains("샘플", case=False, na=False)]

            if not filters_ready:
                st.info(filter_wait_message)
            elif q_ref.empty:
                st.warning("조건에 맞는 데이터가 없습니다.")
            else:
                overview, rep_ref, special_ref, ref_detail = build_quote_reference(q_ref)
                default_rule_date = pd.Timestamp("2026-04-15")
                selected_quote_product = ""
                price_rule_df = None

                st.markdown("---")
                st.markdown("### 1) 신규 거래처 견적용 추천 레퍼런스")
                st.caption("거래처 월평균 매출 규모와 해당 품목의 예상 월매출·월수량을 함께 반영해 유사 레퍼런스를 추천합니다. 기존 탭 계산 로직은 유지하고, 이 섹션만 별도 캐시 분석으로 추가했습니다.")

                if ref_detail.empty:
                    st.info("추천 레퍼런스를 계산할 상세 데이터가 없습니다.")
                else:
                    product_options = sorted(ref_detail["품목코드"].dropna().astype(str).unique().tolist())
                    if not product_options:
                        st.info("선택 가능한 품목코드가 없습니다.")
                    else:
                        if len(product_options) == 1:
                            selected_quote_product = product_options[0]
                            st.caption(f"분석 대상 품목코드: {selected_quote_product}")
                        else:
                            selected_quote_product = st.selectbox(
                                "신규 견적 기준 품목코드",
                                options=product_options,
                                key="quote_ref_target_product"
                            )

                        customer_profile_df = build_customer_monthly_scale_profile(q_quote_scope)
                        base_item_detail = ref_detail[ref_detail["품목코드"].astype(str) == str(selected_quote_product)].copy()
                        base_item_scope = q[q["품목코드"].astype(str) == str(selected_quote_product)].copy() if "품목코드" in q.columns else pd.DataFrame()
                        if not customer_profile_df.empty and not base_item_detail.empty:
                            base_item_detail = base_item_detail.merge(customer_profile_df, on="거래처", how="left")

                        def _safe_median(series, default=0.0):
                            ser = pd.to_numeric(series, errors="coerce")
                            ser = ser[ser > 0]
                            if len(ser) == 0:
                                return default
                            return float(np.nanmedian(ser))

                        default_company_sales = int(round(_safe_median(base_item_detail.get("거래처월평균매출", pd.Series(dtype=float)), 0), 0)) if not base_item_detail.empty else 0
                        default_item_sales = int(round(_safe_median(base_item_detail.get("월평균_매출", pd.Series(dtype=float)), 0), 0)) if not base_item_detail.empty else 0
                        default_item_qty = round(_safe_median(base_item_detail.get("월평균_출고량", pd.Series(dtype=float)), 0), 1) if not base_item_detail.empty else 0.0

                        if not base_item_scope.empty and "가로폭(mm)" in base_item_scope.columns:
                            width_series = pd.to_numeric(base_item_scope["가로폭(mm)"], errors="coerce")
                            width_series = width_series[width_series > 0]
                            if len(width_series) > 0:
                                median_width = float(np.nanmedian(width_series))
                                default_width_value = (median_width / 1000.0) if median_width > 20 else median_width
                            else:
                                default_width_value = 1.0
                        else:
                            default_width_value = 1.0
                        default_width_value = round(default_width_value if default_width_value > 0 else 1.0, 3)
                        default_qty_input = round((default_item_qty / default_width_value), 1) if default_width_value > 0 else round(default_item_qty, 1)

                        company_sales_key = f"quote_ref_expected_company_sales_text_{selected_quote_product}"
                        item_sales_key = f"quote_ref_expected_item_sales_text_{selected_quote_product}"
                        width_key = f"quote_ref_expected_item_width_text_{selected_quote_product}"
                        qty_key = f"quote_ref_expected_item_qty_text_{selected_quote_product}"

                        col_q1, col_q2, col_q3, col_q4 = st.columns(4)
                        with col_q1:
                            company_sales_raw = formatted_numeric_text_input(
                                "신규 거래처 예상 월평균 매출액(원)",
                                default_company_sales,
                                key=company_sales_key,
                                decimals=0,
                            )
                        with col_q2:
                            item_sales_raw = formatted_numeric_text_input(
                                "해당 품목 예상 월매출액(원)",
                                default_item_sales,
                                key=item_sales_key,
                                decimals=0,
                            )
                        with col_q3:
                            width_raw = formatted_numeric_text_input(
                                "해당 품목 예상 지폭",
                                default_width_value,
                                key=width_key,
                                decimals=3,
                            )
                        with col_q4:
                            qty_raw = formatted_numeric_text_input(
                                "해당 품목 예상 수량",
                                default_qty_input,
                                key=qty_key,
                                decimals=1,
                            )

                        expected_company_monthly_sales = parse_numeric_text_input(company_sales_raw, default_company_sales)
                        expected_item_monthly_sales = parse_numeric_text_input(item_sales_raw, default_item_sales)
                        expected_item_width = parse_numeric_text_input(width_raw, default_width_value)
                        expected_item_qty_input = parse_numeric_text_input(qty_raw, default_qty_input)
                        expected_item_monthly_qty = max(0.0, float(expected_item_width) * float(expected_item_qty_input))

                        st.caption(
                            f"계산된 해당 품목 예상 월수량(M2): {format_number_text(expected_item_monthly_qty, 1)} = 지폭 {format_number_text(expected_item_width, 3)} × 수량 {format_number_text(expected_item_qty_input, 1)}"
                        )

                        latest_quote_dt = pd.to_datetime(q_quote_scope.get("날짜"), errors="coerce").max() if isinstance(q_quote_scope, pd.DataFrame) and "날짜" in q_quote_scope.columns else pd.NaT
                        default_rule_date = pd.Timestamp("2026-04-15")
                        auto_compare_days = int(max(0, (latest_quote_dt - default_rule_date).days)) if pd.notna(latest_quote_dt) else 23
                        auto_compare_days = auto_compare_days if auto_compare_days > 0 else 23

                        st.markdown("#### 단가 인상 반영 설정")
                        st.caption("가장 유연한 방식은 인상 이벤트를 누적 관리하는 것입니다. 아래 표에서 품목/점착제/키워드별 인상 기준일과 인상률을 여러 줄로 등록할 수 있고, 최근단가가 해당 기준일 이전이면 레퍼런스단가에 자동 반영됩니다. 같은 날짜에 여러 규칙이 있으면 더 구체적인 규칙(품목코드 → 점착제코드 → 품목명키워드 → 전체)을 우선 적용합니다. 날짜는 'YYYY-MM-DD' 형식으로 입력해 주세요 (예: 2026-04-30).")

                        if pd.notna(latest_quote_dt):
                            st.caption(
                                f"현재 선택 데이터 최신일자: {latest_quote_dt.strftime('%Y-%m-%d')} / 기본 인상 기준일: {default_rule_date.strftime('%Y-%m-%d')}"
                            )
                        else:
                            st.caption(
                                f"기본 인상 기준일: {default_rule_date.strftime('%Y-%m-%d')}"
                            )

                        # 인상기준일 직접 비교 경과일은 인상기준일 기반 계산으로 대체 (위젯 삭제)
                        direct_compare_days = 0

                        rule_default_df = build_default_quote_price_rules(default_date=default_rule_date, target_product_code=selected_quote_product)
                        # 품목현황 시트의 품목명별 인상률을 기본값으로 적용 (아래 표에서 직접 수정 가능)
                        _sheet_rate = None
                        _sheet_code = ""
                        _hit = lookup_item_increase_rate(selected_quote_product, item_rate_map)
                        if _hit is not None:
                            _sheet_rate = _hit["rate"]
                            _sheet_code = _hit.get("code", "")
                            rule_default_df["인상률(%)"] = float(_sheet_rate)
                        # 인상기준일을 datetime.date 객체로 변환 → DateColumn 캘린더 위젯 + YYYY/MM/DD 자동 서식화 지원
                        rule_default_display = rule_default_df.copy()
                        if "인상기준일" in rule_default_display.columns:
                            parsed_dates = pd.to_datetime(rule_default_display["인상기준일"], errors="coerce")
                            rule_default_display["인상기준일"] = parsed_dates.apply(
                                lambda x: x.date() if pd.notna(x) else None
                            )

                        rule_editor_height = calc_table_height(
                            rule_default_display if not rule_default_display.empty else pd.DataFrame(index=range(2)),
                            min_rows=2,
                            max_rows=max(2, min(len(rule_default_display), 6))
                        )

                        if _sheet_rate is not None:
                            _code_txt = f" (품목현황 코드: {_sheet_code})" if _sheet_code else ""
                            st.caption(f"✅ 품목현황 시트 기본 인상률: {_sheet_rate:,.2f}%{_code_txt} — 아래 표에서 수정하면 수정한 값이 우선 적용됩니다.")
                        else:
                            _sheet_codes = sorted({v.get("code", "") for v in item_rate_map.values() if v.get("code")})
                            _near = [c for c in _sheet_codes if c and str(selected_quote_product).strip() and (c[:6] == str(selected_quote_product).strip()[:6])]
                            _near_txt = f" 유사 코드 후보: {', '.join(_near[:5])}" if _near else ""
                            st.caption(f"ℹ️ 품목현황 시트에서 이 품목명의 인상률을 찾지 못해 기본값 0.00을 사용합니다.{_near_txt} 시트의 품목명이 품목코드 표기와 일치하는지 확인하거나, 아래 표에 직접 입력해 주세요.")
                        price_rule_df = st.data_editor(
                            rule_default_display,
                            key=f"quote_ref_price_rule_editor_{selected_quote_product}_{'r%g' % _sheet_rate if _sheet_rate is not None else 'rnone'}",
                            use_container_width=True,
                            height=rule_editor_height,
                            hide_index=True,
                            num_rows="dynamic",
                            column_config={
                                "적용구분": st.column_config.SelectboxColumn(
                                    "적용구분",
                                    options=["품목코드", "점착제코드", "품목명키워드", "전체"],
                                    width="small",
                                ),
                                "적용값": st.column_config.TextColumn("적용값", width="medium"),
                                "인상기준일": st.column_config.DateColumn(
                                    "인상기준일",
                                    format="YYYY/MM/DD",
                                    help="캘린더에서 선택하거나 8자리 숫자로 입력(예: 20260501 → 2026/05/01)",
                                    width="small",
                                ),
                                "인상률(%)": st.column_config.NumberColumn("인상률(%)", format="%.2f", width="small"),
                            },
                            column_order=["적용구분", "적용값", "인상기준일", "인상률(%)"],
                        )

                        # 활용 레퍼런스 수 (Top N) 슬라이더 - 품목별 별도 저장
                        top_n_key = f"quote_ref_top_n_{selected_quote_product}"
                        top_n_value = st.slider(
                            "활용 레퍼런스 수 (Top N)",
                            min_value=3,
                            max_value=25,
                            value=20,
                            step=1,
                            key=top_n_key,
                            help="추천 기준단가 산정에 활용할 상위 유사 레퍼런스 개수. 적을수록 유사도 높은 거래처만 활용, 많을수록 분위수 안정성 향상."
                        )

                        reco_summary, reco_detail = build_new_customer_quote_recommendation(
                            q_quote_scope,
                            ref_detail,
                            selected_quote_product,
                            float(expected_company_monthly_sales),
                            float(expected_item_monthly_sales),
                            float(expected_item_monthly_qty),
                            price_rule_df=price_rule_df,
                            direct_compare_days=int(direct_compare_days),
                            top_n=int(top_n_value),
                        )

                        if reco_summary.empty or reco_detail.empty:
                            st.info("추천 레퍼런스를 계산할 수 있는 데이터가 부족합니다.")
                        else:
                            st.markdown("#### 추천 기준단가 요약")

                            reco_summary = reco_summary.copy()
                            cost_row = cost_lookup[cost_lookup["품목코드"].astype(str) == str(selected_quote_product)].copy() if not cost_lookup.empty else pd.DataFrame()
                            cost_info = cost_row.iloc[0] if not cost_row.empty else pd.Series(dtype=object)
                            if not cost_row.empty:
                                for src, dst in [("제조원가Ⅰ(㎡)", "제조원가Ⅰ"), ("제조원가Ⅱ(㎡)", "제조원가Ⅱ")]:
                                    reco_summary[dst] = cost_info.get(src, np.nan)
                                reco_summary["추천하한_영업이익률(%)"] = reco_summary["추천하한단가"].apply(lambda v: _margin_ratio(v, cost_info.get("제조원가Ⅱ(㎡)")))
                                reco_summary["추천기준_영업이익률(%)"] = reco_summary["추천기준단가"].apply(lambda v: _margin_ratio(v, cost_info.get("제조원가Ⅱ(㎡)")))
                                reco_summary["추천상한_영업이익률(%)"] = reco_summary["추천상한단가"].apply(lambda v: _margin_ratio(v, cost_info.get("제조원가Ⅱ(㎡)")))

                            summary_main_cols = [
                                "품목코드", "입력_거래처월평균매출", "입력_품목예상월매출", "입력_품목예상월수량",
                                "추천하한단가", "추천기준단가", "추천상한단가", "활용레퍼런스수", "전체후보수",
                                "상위레퍼런스최근단가중앙경과일"
                            ]
                            summary_main_cols = [c for c in summary_main_cols if c in reco_summary.columns]
                            summary_profit_cols = [
                                "품목코드", "추천하한_영업이익률(%)", "추천기준_영업이익률(%)", "추천상한_영업이익률(%)",
                                "제조원가Ⅰ", "제조원가Ⅱ"
                            ]
                            summary_profit_cols = [c for c in summary_profit_cols if c in reco_summary.columns]

                            clean_and_safe_display(
                                reco_summary[summary_main_cols],
                                pinned_cols=["품목코드"],
                                text_cols=["품목코드"],
                                height=calc_table_height(reco_summary, min_rows=1, max_rows=2),
                                column_width_overrides={
                                    "품목코드": 145,
                                    "입력_거래처월평균매출": 118,
                                    "입력_품목예상월매출": 112,
                                    "입력_품목예상월수량": 98,
                                    "추천하한단가": 82,
                                    "추천기준단가": 82,
                                    "추천상한단가": 82,
                                    "활용레퍼런스수": 74,
                                    "전체후보수": 74,
                                    "상위레퍼런스최근단가중앙경과일": 108,
                                },
                            )

                            if "추천기준" in reco_summary.columns and reco_summary["추천기준"].notna().any():
                                st.info(f"추천 기준: {str(reco_summary['추천기준'].iloc[0])}")

                            if summary_profit_cols:
                                st.markdown("##### 원가·영업이익률 요약")
                                profit_summary_view = reco_summary[summary_profit_cols].copy().rename(columns={
                                    "추천하한_영업이익률(%)": "하한 영업이익률(%)",
                                    "추천기준_영업이익률(%)": "기준 영업이익률(%)",
                                    "추천상한_영업이익률(%)": "상한 영업이익률(%)",
                                })
                                clean_and_safe_display(
                                    profit_summary_view,
                                    pinned_cols=["품목코드"],
                                    text_cols=["품목코드"],
                                    height=calc_table_height(profit_summary_view, min_rows=1, max_rows=2),
                                    column_width_overrides={
                                        "품목코드": 145,
                                        "하한 영업이익률(%)": 112,
                                        "기준 영업이익률(%)": 112,
                                        "상한 영업이익률(%)": 112,
                                        "제조원가Ⅰ": 88,
                                        "제조원가Ⅱ": 88,
                                    },
                                )

                            st.markdown("#### 유사 레퍼런스 TOP")
                            st.caption("이익률 표기는 요청하신 예시와 동일하게 원가 대비 방식((판매단가-원가) ÷ 원가)으로 계산했습니다. 공헌이익률은 제조원가Ⅰ, 영업이익률은 제조원가Ⅱ 기준입니다.")
                            st.markdown("#### 원가 카드 (BOM_제조원가 연동)")
                            card_columns = ["구분", "품목코드", "원지", "이형지", "점착제", "합지공정", "재단공정", "로스율", "운송판관비", "제조원가Ⅰ", "제조원가Ⅱ"]
                            if cost_row.empty:
                                cost_display = pd.DataFrame([
                                    {
                                        "구분": "BOM구성",
                                        "품목코드": selected_quote_product,
                                        "원지": "",
                                        "이형지": "",
                                        "점착제": "",
                                        "합지공정": "",
                                        "재단공정": "",
                                        "로스율": "",
                                        "운송판관비": "",
                                        "제조원가Ⅰ": "",
                                        "제조원가Ⅱ": "",
                                    },
                                    {
                                        "구분": "원가(㎡)",
                                        "품목코드": "",
                                        "원지": "",
                                        "이형지": "",
                                        "점착제": "",
                                        "합지공정": "",
                                        "재단공정": "",
                                        "로스율": "",
                                        "운송판관비": "",
                                        "제조원가Ⅰ": "",
                                        "제조원가Ⅱ": "",
                                    },
                                ], columns=card_columns)
                            else:
                                cost_display = pd.DataFrame([
                                    {
                                        "구분": "BOM구성",
                                        "품목코드": selected_quote_product,
                                        "원지": cost_info.get("원지", ""),
                                        "이형지": cost_info.get("이형지", ""),
                                        "점착제": cost_info.get("점착제", ""),
                                        "합지공정": cost_info.get("합지공정", ""),
                                        "재단공정": cost_info.get("재단공정", ""),
                                        "로스율": _fmt_pct((float(cost_info.get("로스율", np.nan)) * 100.0) if pd.notna(cost_info.get("로스율", np.nan)) else np.nan),
                                        "운송판관비": "",
                                        "제조원가Ⅰ": "",
                                        "제조원가Ⅱ": "",
                                    },
                                    {
                                        "구분": "원가(㎡)",
                                        "품목코드": "",
                                        "원지": _fmt_value(cost_info.get("원지원가"), 1),
                                        "이형지": _fmt_value(cost_info.get("이형지원가"), 1),
                                        "점착제": _fmt_value(cost_info.get("점착제원가"), 1),
                                        "합지공정": _fmt_value(cost_info.get("합지원가"), 1),
                                        "재단공정": _fmt_value(cost_info.get("재단원가"), 1),
                                        "로스율": _fmt_value(cost_info.get("로스원가"), 1),
                                        "운송판관비": _fmt_value(cost_info.get("운송판관비"), 1),
                                        "제조원가Ⅰ": _fmt_value(cost_info.get("제조원가Ⅰ(㎡)"), 1),
                                        "제조원가Ⅱ": _fmt_value(cost_info.get("제조원가Ⅱ(㎡)"), 1),
                                    },
                                ], columns=card_columns)
                            render_compact_html_table(
                                cost_display,
                                height=calc_table_height(cost_display, min_rows=2, max_rows=2) + 18,
                                column_width_overrides={
                                    "구분": 80,
                                    "품목코드": 145,
                                    "원지": 88,
                                    "이형지": 88,
                                    "점착제": 88,
                                    "합지공정": 88,
                                    "재단공정": 88,
                                    "로스율": 84,
                                    "운송판관비": 88,
                                    "제조원가Ⅰ": 84,
                                    "제조원가Ⅱ": 84,
                                },
                                center_cols=list(cost_display.columns),
                            )

                            reco_cols = [
                                "추천순위", "적합도등급", "품목코드", "거래처", "거래처월평균매출", "월평균_매출", "월평균_출고량",
                                "최근날짜", "단가인상기준일", "적용인상률(%)", "레퍼런스단가", "최근단가", "담당자", "비교판정", "단가판단", "견적추천점수",
                                "거래처규모적합도", "거래처규모우대점수", "예상품목매출적합도", "예상품목수량적합도", "최근성점수", "안정성점수", "인상반영내역", "추천사유"
                            ]
                            reco_top = reco_detail.head(int(top_n_value)).copy()
                            # 최근단가경과일 대신 담당자 표시 (해당 거래처·품목의 가장 최근 출고 담당자)
                            _mgr_map_ref = build_latest_manager_map(q_quote_scope, on_cols=("품목코드", "거래처"))
                            for _c in ("품목코드", "거래처"):
                                reco_top[_c] = reco_top[_c].astype(str).str.strip()
                            if not _mgr_map_ref.empty:
                                reco_top = reco_top.drop(columns=["담당자"], errors="ignore").merge(_mgr_map_ref, on=["품목코드", "거래처"], how="left")
                            else:
                                reco_top["담당자"] = ""
                            reco_top["담당자"] = reco_top["담당자"].fillna("")
                            reco_cols = [c for c in reco_cols if c in reco_top.columns]
                            clean_and_safe_display(
                                reco_top[reco_cols],
                                pinned_cols=["추천순위", "품목코드", "거래처"],
                                text_cols=["적합도등급", "품목코드", "거래처", "최근날짜", "단가인상기준일", "담당자", "비교판정", "단가판단", "인상반영내역", "추천사유"],
                                height=calc_table_height(reco_top, min_rows=5, max_rows=int(top_n_value)),
                                column_width_overrides={
                                    "추천순위": 60,
                                    "적합도등급": 70,
                                    "품목코드": 145,
                                    "거래처": 150,
                                    "거래처월평균매출": 120,
                                    "월평균_매출": 105,
                                    "월평균_출고량": 95,
                                    "최근날짜": 95,
                                    "단가인상기준일": 105,
                                    "적용인상률(%)": 100,
                                    "레퍼런스단가": 95,
                                    "최근단가": 85,
                                    "담당자": 95,
                                    "비교판정": 125,
                                    "단가판단": 150,
                                    "견적추천점수": 95,
                                    "거래처규모적합도": 105,
                                    "거래처규모우대점수": 105,
                                    "예상품목매출적합도": 120,
                                    "예상품목수량적합도": 120,
                                    "최근성점수": 85,
                                    "안정성점수": 85,
                                    "인상반영내역": 220,
                                    "추천사유": 320,
                                },
                            )

                            reco_csv = reco_top[reco_cols].to_csv(index=False, encoding="utf-8-sig").encode("utf-8-sig")
                            st.download_button(
                                "📥 신규 거래처 견적 추천 레퍼런스 CSV 다운로드",
                                data=reco_csv,
                                file_name=f"신규거래처_견적추천레퍼런스_{selected_quote_product}.csv",
                                mime="text/csv",
                                key="download_new_quote_reference_csv",
                            )



                # 편집표 규칙(선택 품목, 사용자 수정값 우선) + 표에 나오는 다른 품목은 품목현황 인상률을 자동 연동
                _ref_codes = []
                for _ref_df in (rep_ref, special_ref):
                    if _ref_df is not None and not _ref_df.empty and "품목코드" in _ref_df.columns:
                        _ref_codes += _ref_df["품목코드"].dropna().astype(str).tolist()
                _editor_codes = []
                if price_rule_df is not None and not price_rule_df.empty and {"적용구분", "적용값"} <= set(price_rule_df.columns):
                    _editor_codes = price_rule_df.loc[price_rule_df["적용구분"].astype(str).str.strip() == "품목코드", "적용값"].astype(str).str.strip().tolist()
                _sheet_rules = build_sheet_rate_rules(_ref_codes, item_rate_map, default_rule_date, exclude_codes=_editor_codes)
                if price_rule_df is not None and not price_rule_df.empty:
                    ref_rule_df = pd.concat([price_rule_df, _sheet_rules], ignore_index=True) if not _sheet_rules.empty else price_rule_df
                else:
                    ref_rule_df = _sheet_rules if not _sheet_rules.empty else price_rule_df

                adjusted_rep_ref = apply_quote_price_adjustments(
                    rep_ref,
                    rules_df=ref_rule_df,
                    default_date=default_rule_date,
                    target_product_code=selected_quote_product,
                ) if rep_ref is not None and not rep_ref.empty else rep_ref
                adjusted_special_ref = apply_quote_price_adjustments(
                    special_ref,
                    rules_df=ref_rule_df,
                    default_date=default_rule_date,
                    target_product_code=selected_quote_product,
                ) if special_ref is not None and not special_ref.empty else special_ref

                st.markdown("### 2) 품목 기준 견적 레퍼런스")
                overview_cols = [
                    "품목코드", "점착제코드", "재단구분", "기준폭이력", "최근날짜", "최저단가최근날짜", "최저단가", "최고단가최근날짜", "최고단가", "거래처수",
                    "총출고횟수", "월평균_출고량", "월평균_매출", "총량_M2", "총매출액"
                ]
                overview_cols = [c for c in overview_cols if c in overview.columns]

                clean_and_safe_display(
                    overview[overview_cols] if overview_cols else pd.DataFrame(),
                    pinned_cols=["품목코드"],
                    text_cols=["품목코드", "점착제코드", "재단구분", "기준폭이력", "최근날짜", "최저단가최근날짜", "최고단가최근날짜"],
                    height=None,
                    column_width_overrides={
                        "품목코드": 145,
                        "점착제코드": 75,
                        "재단구분": 80,
                        "기준폭이력": 100,
                        "최근날짜": 95,
                        "최저단가최근날짜": 95,
                        "최저단가": 55,
                        "최고단가최근날짜": 95,
                        "최고단가": 55,
                        "거래처수": 30,
                        "총출고횟수": 30,
                        "월평균_출고량": 65,
                        "월평균_매출": 65,
                        "총량_M2": 65,
                        "총매출액": 95,
                    },
                )

                st.markdown("### 3) 업체 성향 AI 분석 기반 대표 레퍼런스")
                st.caption("최근단가와 단가 인상 반영 기준을 함께 보여, 인상 전후 비교를 대표 거래처 관점에서 바로 확인할 수 있도록 정리했습니다.")
                rep_cols = [
                    "품목코드", "거래처", "업체성향", "AI분석",
                    "최근날짜", "단가인상기준일", "적용인상률(%)", "레퍼런스단가", "최근단가", "단가판단",
                    "최저단가", "최고단가", "월평균_출고량", "월평균_매출", "최근추세", "총매출액"
                ]
                rep_cols = [c for c in rep_cols if c in adjusted_rep_ref.columns]

                clean_and_safe_display(
                    adjusted_rep_ref[rep_cols] if rep_cols else pd.DataFrame(),
                    pinned_cols=["품목코드", "거래처"],
                    text_cols=["품목코드", "거래처", "업체성향", "AI분석", "최근날짜", "단가인상기준일", "최근추세", "단가판단"],
                    height=None,
                    column_width_overrides={
                        "품목코드": 145,
                        "거래처": 145,
                        "업체성향": 130,
                        "AI분석": 360,
                        "최근날짜": 95,
                        "단가인상기준일": 105,
                        "적용인상률(%)": 92,
                        "레퍼런스단가": 90,
                        "최근단가": 80,
                        "단가판단": 160,
                        "최저단가": 80,
                        "최고단가": 80,
                        "월평균_출고량": 95,
                        "월평균_매출": 95,
                        "최근추세": 85,
                        "총매출액": 100,
                    },
                )

                st.markdown("### 4) 대표 업체 레퍼런스 확장")
                special_cols = [
                    "대표구분", "품목코드", "거래처", "업체성향", "최근날짜", "단가인상기준일", "적용인상률(%)", "레퍼런스단가", "최근단가",
                    "단가판단", "최저단가", "최고단가", "월평균_출고량", "월평균_매출", "최근추세", "총매출액", "AI분석"
                ]
                special_cols = [c for c in special_cols if c in adjusted_special_ref.columns]

                clean_and_safe_display(
                    adjusted_special_ref[special_cols] if (adjusted_special_ref is not None and not adjusted_special_ref.empty and special_cols) else pd.DataFrame(columns=special_cols),
                    pinned_cols=["대표구분", "품목코드", "거래처"],
                    text_cols=["대표구분", "품목코드", "거래처", "업체성향", "최근날짜", "단가인상기준일", "최근추세", "AI분석", "단가판단"],
                    height=None,
                    column_width_overrides={
                        "대표구분": 150,
                        "품목코드": 145,
                        "거래처": 145,
                        "업체성향": 130,
                        "최근날짜": 95,
                        "단가인상기준일": 105,
                        "적용인상률(%)": 92,
                        "레퍼런스단가": 90,
                        "최근단가": 80,
                        "단가판단": 160,
                        "최저단가": 80,
                        "최고단가": 80,
                        "월평균_출고량": 95,
                        "월평균_매출": 95,
                        "최근추세": 85,
                        "총매출액": 100,
                        "AI분석": 360,
                    },
                )

                st.markdown("### 5) 대표 업체 레퍼런스단가 비교")
                draw_quote_reference_chart(adjusted_special_ref)

                export_df = adjusted_special_ref[special_cols] if (adjusted_special_ref is not None and not adjusted_special_ref.empty and special_cols) else pd.DataFrame(columns=special_cols)
                rep_csv = export_df.to_csv(index=False, encoding="utf-8-sig").encode("utf-8-sig")
                st.download_button(
                    "📥 대표 업체 레퍼런스 CSV 다운로드",
                    data=rep_csv,
                    file_name="대표업체_레퍼런스.csv",
                    mime="text/csv",
                )


if active_main_tab == "🧭 견적 레퍼런스(업체별)":
    if lazy_tabs_enabled and lazy_active_tab != "🧭 견적 레퍼런스(업체별)":
        st.caption("고속 모드에서 이 탭은 선택 시 계산합니다.")
    else:
            st.subheader("🧭 견적 레퍼런스(업체별) — 품목검색 + 견적 진행업체 유사품목·매출 분석")
            st.caption(
                "품목검색 탭과 동일한 화면·구성에 견적 전용 섹션을 추가한 탭입니다. "
                "여기서 선택한 거래처(견적 진행업체)는 품목 검색·원가 카드·거래처별 출고 이력에는 영향을 주지 않고, "
                "유사품목군 분석과 매출분석 자료에만 적용됩니다."
            )

            q_recent = q_quote_scope.copy()
            if dept_col and sel_dept:
                q_recent = q_recent[q_recent[dept_col].astype(str).str.strip().isin(sel_dept)]
            if manager_col and sel_manager:
                q_recent = q_recent[q_recent[manager_col].astype(str).str.strip().isin(sel_manager)]
            if sel_cust and "거래처" in q_recent.columns:
                q_recent = q_recent[q_recent["거래처"].astype(str).isin(sel_cust)]
            if sel_prod and "품목코드" in q_recent.columns:
                q_recent = q_recent[q_recent["품목코드"].astype(str).isin(sel_prod)]
            if sel_adh and "점착제코드" in q_recent.columns:
                q_recent = q_recent[q_recent["점착제코드"].astype(str).isin(sel_adh)]

            period_start_dt = pd.to_datetime(start_ts, errors="coerce") if start_ts is not None else pd.NaT
            period_end_dt = pd.to_datetime(end_ts, errors="coerce") if end_ts is not None else pd.NaT
            if pd.isna(period_end_dt) and "날짜" in q_recent.columns:
                period_end_dt = pd.to_datetime(q_recent["날짜"], errors="coerce").max()
            if pd.isna(period_start_dt) and "날짜" in q_recent.columns:
                period_start_dt = pd.to_datetime(q_recent["날짜"], errors="coerce").min()
            if "날짜" in q_recent.columns and (pd.notna(period_start_dt) or pd.notna(period_end_dt)):
                _qc2_dates = pd.to_datetime(q_recent["날짜"], errors="coerce")
                _qc2_from = period_start_dt if pd.notna(period_start_dt) else _qc2_dates.min()
                _qc2_to = period_end_dt if pd.notna(period_end_dt) else _qc2_dates.max()
                q_recent = q_recent[_qc2_dates.between(pd.Timestamp(_qc2_from), pd.Timestamp(_qc2_to), inclusive="both")]

            if "단가(원/M2)" in q_recent.columns:
                q_recent = q_recent[q_recent["단가(원/M2)"].notna() & (q_recent["단가(원/M2)"] > 0)]
            for col in ["품목코드", "품목명(공식)"]:
                if col in q_recent.columns:
                    q_recent = q_recent[~q_recent[col].astype(str).str.contains("샘플", case=False, na=False)]

            _qc2_filter_cols = st.columns(5)
            _qc2_facestock = _qc2_filter_cols[0].text_input("원지", key="qc2_facestock", placeholder="예: 모조")
            _qc2_facestock_spec = _qc2_filter_cols[1].text_input("원지(평량/두께)", key="qc2_facestock_spec", placeholder="예: 80")
            _qc2_liner = _qc2_filter_cols[2].text_input("이형지", key="qc2_liner", placeholder="예: 백그")
            _qc2_liner_spec = _qc2_filter_cols[3].text_input("이형지(평량/두께)", key="qc2_liner_spec", placeholder="예: 100")
            _qc2_adhesive = _qc2_filter_cols[4].text_input("점착제", key="qc2_adhesive", placeholder="예: 270")

            def _qc2_fmt_int(v, signed=False):
                _f = pd.to_numeric(pd.Series([v]), errors="coerce").iloc[0]
                if pd.isna(_f):
                    return ""
                _i = int(round(float(_f)))
                if signed and _i > 0:
                    return f"+{_i:,}"
                return f"{_i:,}"

            if not filters_ready:
                st.info(filter_wait_message)
            elif q_recent.empty:
                st.warning("시작일 ~ 종료일 조건에 맞는 데이터가 없습니다.")
            else:
                _qc2_rule_date = pd.Timestamp("2026-04-15")

                # ── 1) 품목 검색: 품목검색 탭과 동일 구성 ──
                bom_lookup = build_product_bom_lookup(tuple(sorted(q_recent["품목코드"].dropna().astype(str).unique().tolist())))
                q_recent_search = q_recent.merge(bom_lookup, on="품목코드", how="left") if not bom_lookup.empty else q_recent.copy()

                _qc2_search_rules = [
                    ("_원지검색", _qc2_facestock),
                    ("_원지사양검색", _qc2_facestock_spec),
                    ("_이형지검색", _qc2_liner),
                    ("_이형지사양검색", _qc2_liner_spec),
                    ("_점착제검색", _qc2_adhesive),
                ]
                for _qc2_col_name, _qc2_kw in _qc2_search_rules:
                    _qc2_nkw = normalize_product_search_text(_qc2_kw)
                    if _qc2_nkw:
                        if _qc2_col_name not in q_recent_search.columns:
                            q_recent_search[_qc2_col_name] = ""
                        q_recent_search = q_recent_search[
                            to_text_series(q_recent_search[_qc2_col_name]).str.contains(_qc2_nkw, case=False, na=False)
                        ]

                _qc2_period_label = "기간 정보 없음"
                if pd.notna(period_start_dt) and pd.notna(period_end_dt):
                    _qc2_period_label = f"{pd.Timestamp(period_start_dt).strftime('%Y-%m-%d')} ~ {pd.Timestamp(period_end_dt).strftime('%Y-%m-%d')}"
                st.caption(f"조회 기간(시작일 ~ 종료일): {_qc2_period_label} · 조회건수: {len(q_recent_search):,}건")

                if q_recent_search.empty:
                    st.info("입력한 BOM 조건과 일치하는 품목이 없습니다.")
                else:
                    _qc2_overview, _, _, _ = build_quote_reference(q_recent_search)
                    if (
                        not _qc2_overview.empty
                        and cost_lookup is not None
                        and not cost_lookup.empty
                        and "제조원가Ⅰ(㎡)" in cost_lookup.columns
                    ):
                        _qc2_cost = cost_lookup[["품목코드", "제조원가Ⅰ(㎡)"]].copy()
                        _qc2_cost["품목코드"] = to_text_series(_qc2_cost["품목코드"], strip=True)
                        _qc2_cost = _qc2_cost.drop_duplicates(subset=["품목코드"], keep="first")
                        _qc2_overview["품목코드"] = to_text_series(_qc2_overview["품목코드"], strip=True)
                        _qc2_overview = _qc2_overview.merge(_qc2_cost, on="품목코드", how="left")
                    if "제조원가Ⅰ(㎡)" not in _qc2_overview.columns:
                        _qc2_overview["제조원가Ⅰ(㎡)"] = np.nan
                    _qc2_overview["제조원가Ⅰ"] = _qc2_overview["제조원가Ⅰ(㎡)"].apply(lambda v: _fmt_value(v, 1))
                    _qc2_overview_cols = [
                        "품목코드", "점착제코드", "재단구분", "기준폭이력", "가로폭이력", "제조원가Ⅰ",
                        "최저단가최근날짜", "최저단가", "최고단가최근날짜", "최고단가", "거래처수",
                        "총출고횟수", "월평균_출고량", "월평균_매출", "총량_M2", "총매출액"
                    ]
                    _qc2_overview_cols = [c for c in _qc2_overview_cols if c in _qc2_overview.columns]
                    _qc2_view = _qc2_overview[_qc2_overview_cols].copy() if _qc2_overview_cols else pd.DataFrame()
                    if not _qc2_view.empty:
                        _qc2_view = _qc2_view.rename(columns={
                            "최저단가최근날짜": "일자(低)",
                            "최고단가최근날짜": "일자(高)",
                        })
                        _qc2_sc = [c for c in ["품목코드", "점착제코드", "일자(低)", "일자(高)"] if c in _qc2_view.columns]
                        if _qc2_sc:
                            _qc2_view = _qc2_view.sort_values(_qc2_sc, kind="mergesort").reset_index(drop=True)

                    st.markdown("#### 1) 품목 검색 (품목검색 탭과 동일 — 견적 기준 품목을 체크하세요)")
                    _qc2_event = clean_and_safe_display(
                        _qc2_view,
                        height=calc_table_height(_qc2_view, min_rows=6, max_rows=14),
                        pinned_cols=["품목코드"],
                        text_cols=["품목코드", "점착제코드", "재단구분", "기준폭이력", "가로폭이력", "제조원가Ⅰ", "일자(低)", "일자(高)"],
                        column_width_overrides={
                            "품목코드": 165,
                            "점착제코드": 90,
                            "재단구분": 90,
                            "기준폭이력": 120,
                            "가로폭이력": 260,
                            "제조원가Ⅰ": 88,
                            "일자(低)": 95,
                            "최저단가": 70,
                            "일자(高)": 95,
                            "최고단가": 70,
                            "거래처수": 70,
                            "총출고횟수": 85,
                            "월평균_출고량": 95,
                            "월평균_매출": 95,
                            "총량_M2": 85,
                            "총매출액": 110,
                        },
                        selection_key="qc2_row_select",
                        selection_mode="multi-row",
                    )

                    _qc2_sel_rows = []
                    if _qc2_event is not None:
                        try:
                            _qc2_payload = _qc2_event["selection"]
                        except Exception:
                            _qc2_payload = getattr(_qc2_event, "selection", None)
                        if _qc2_payload is not None:
                            try:
                                _qc2_sel_rows = list(_qc2_payload["rows"])
                            except Exception:
                                try:
                                    _qc2_sel_rows = list(_qc2_payload.rows)
                                except Exception:
                                    _qc2_sel_rows = []
                    _qc2_selected_codes = []
                    for _qc2_r in _qc2_sel_rows:
                        try:
                            _qc2_ri = int(_qc2_r)
                        except Exception:
                            continue
                        if 0 <= _qc2_ri < len(_qc2_view):
                            _qc2_code = str(_qc2_view.iloc[_qc2_ri]["품목코드"])
                            if _qc2_code not in _qc2_selected_codes:
                                _qc2_selected_codes.append(_qc2_code)

                    if not _qc2_selected_codes:
                        st.info("위 품목 목록에서 견적 기준 품목을 체크하면, 아래에 [원가 카드 → 견적 진행업체 선택 → 유사품목군 분석 → 매출분석 자료 → 거래처별 출고 이력(원자료 보기)]가 표시됩니다.")
                    else:
                        # 원가차이 계산용 BOM 제조원가Ⅰ 맵
                        _qc2_mfg_map = {}
                        if cost_lookup is not None and not cost_lookup.empty and {"품목코드", "제조원가Ⅰ(㎡)"} <= set(cost_lookup.columns):
                            _qc2_mfg_tmp = cost_lookup.copy()
                            _qc2_mfg_tmp["품목코드"] = to_text_series(_qc2_mfg_tmp["품목코드"], strip=True)
                            _qc2_mfg_map = dict(zip(
                                _qc2_mfg_tmp["품목코드"],
                                pd.to_numeric(_qc2_mfg_tmp["제조원가Ⅰ(㎡)"], errors="coerce"),
                            ))

                        # 업체 분석은 기간·담당부서·담당자·거래처 조건만 적용된 범위를 사용합니다.
                        _qc2_company_names = to_text_series(q_quote_scope["거래처"], strip=True)
                        _qc2_cust_options = sorted(_qc2_company_names[_qc2_company_names.ne("")].unique().tolist())

                        _qc2_block_total = len(_qc2_selected_codes)
                        # ── 2) 원가 카드 (공통): 다중 선택 시 드롭다운으로 1개 품목만 표시 (품목검색 탭과 동일) ──
                        if _qc2_block_total > 1:
                            st.markdown("#### 2) 원가 카드 (BOM_제조원가 연동 — 드롭다운에서 1개 선택)")
                            st.caption("원가 카드는 아래 드롭다운에서 고른 품목 1개만 표시하고, 견적 진행업체 선택·유사품목군 분석·매출분석·거래처별 출고 이력은 선택한 품목 전체를 순서대로 블록으로 보여줍니다.")
                            st.caption("선택 품목: " + " · ".join(_qc2_selected_codes))
                            _qc2_cost_pick_key = "qc2_cost_card_pick"
                            if st.session_state.get(_qc2_cost_pick_key) not in _qc2_selected_codes:
                                st.session_state[_qc2_cost_pick_key] = _qc2_selected_codes[0]
                            _qc2_cost_pick = str(st.selectbox(
                                "원가 카드로 확인할 품목 (1개 선택)",
                                options=_qc2_selected_codes,
                                key=_qc2_cost_pick_key,
                                help="원가 카드는 한 번에 1개 품목만 표시합니다. 아래 블록의 분석·이력 표는 선택 품목 전체가 순서대로 표시됩니다.",
                            ))
                            _qc2_cost_row_df = (
                                cost_lookup[cost_lookup["품목코드"].astype(str) == _qc2_cost_pick].copy()
                                if (cost_lookup is not None and not cost_lookup.empty and "품목코드" in cost_lookup.columns)
                                else pd.DataFrame()
                            )
                            _qc2_cost_info = _qc2_cost_row_df.iloc[0] if not _qc2_cost_row_df.empty else pd.Series(dtype=object)
                            render_product_cost_card(
                                _qc2_cost_pick,
                                _qc2_cost_info,
                                caption="선택한 품목코드의 제조원가 — [견적 레퍼런스] 탭의 원가 카드와 동일한 데이터를 표시합니다. (위 드롭다운에서 고른 1개 품목)",
                            )
                        # 6) 거래처별 출고 이력은 좌측 검색탭에서 거래처를 선택했더라도
                        #    선택 품목에 대한 모든 거래처의 출고 내역을 보여줘야 하므로
                        #    '거래처' 조건만 제외한 스코프를 별도로 계산한다.
                        _qc2_allcust_base = apply_filters(
                            rec,
                            dept_col=dept_col, manager_col=manager_col,
                            sel_dept=sel_dept, sel_manager=sel_manager, sel_cust=[],
                            sel_prod=sel_prod, sel_adh=sel_adh,
                            start_ts=start_ts, end_ts=end_ts,
                        )
                        for _qc2_bi, _qc2_code in enumerate(_qc2_selected_codes, start=1):
                            _qc2_code = str(_qc2_code)
                            st.markdown("---")
                            if _qc2_block_total > 1:
                                st.markdown(f"### {_qc2_bi} / {_qc2_block_total} · 품목 {_qc2_code}")
                            else:
                                st.markdown(f"### 선택 품목 견적 분석 — {_qc2_code}")
                            _qc2_suffix = f"{_qc2_bi}_{abs(hash(_qc2_code)) % 100000}"

                            # ── 2) 원가 카드 (품목검색 탭과 동일) — 다중 선택 시 위 공통 드롭다운으로 대체 ──
                            if _qc2_block_total == 1:
                                st.markdown("#### 2) 원가 카드 (BOM_제조원가 연동)")
                                _qc2_cost_row_df = (
                                    cost_lookup[cost_lookup["품목코드"].astype(str) == _qc2_code].copy()
                                    if (cost_lookup is not None and not cost_lookup.empty and "품목코드" in cost_lookup.columns)
                                    else pd.DataFrame()
                                )
                                _qc2_cost_info = _qc2_cost_row_df.iloc[0] if not _qc2_cost_row_df.empty else pd.Series(dtype=object)
                                render_product_cost_card(
                                    _qc2_code,
                                    _qc2_cost_info,
                                    caption="선택한 품목코드의 제조원가 — [견적 레퍼런스] 탭의 원가 카드와 동일한 데이터를 표시합니다.",
                                )

                            _qc2_src = q_recent[q_recent["품목코드"].astype(str) == _qc2_code].copy() if "품목코드" in q_recent.columns else pd.DataFrame()
                            # 모든 거래처 포함 소스 (사이드바 거래처 필터 무시 · 기간/부서/담당자/품목/점착제 필터는 동일 적용)
                            _qc2_src_all = (
                                _qc2_allcust_base[_qc2_allcust_base["품목코드"].astype(str) == _qc2_code].copy()
                                if ("품목코드" in _qc2_allcust_base.columns and not _qc2_allcust_base.empty)
                                else _qc2_src.copy()
                            )
                            if "단가(원/M2)" in _qc2_src_all.columns:
                                _qc2_src_all = _qc2_src_all[_qc2_src_all["단가(원/M2)"].notna() & (_qc2_src_all["단가(원/M2)"] > 0)]
                            for _qc2_ac in ("품목코드", "품목명(공식)"):
                                if _qc2_ac in _qc2_src_all.columns:
                                    _qc2_src_all = _qc2_src_all.loc[~to_text_series(_qc2_src_all[_qc2_ac]).str.contains("샘플", case=False, na=False)]
                            # ── 3) 견적 진행업체 선택 (유사품목군 분석·매출분석에만 적용) ──
                            st.markdown("#### 3) 견적 진행업체 선택")
                            st.caption(
                                "적용된 기간·담당부서·담당자·거래처 조건에 해당하는 업체를 선택할 수 있습니다. "
                                "품목코드·점착제코드·BOM 검색 조건으로 업체의 출고와 매출을 제한하지 않습니다. "
                                "여기서 선택한 거래처는 아래 [유사품목군 분석]과 [매출분석 자료]에만 적용됩니다 — 품목 검색·원가 카드·거래처별 출고 이력에는 영향을 주지 않습니다."
                            )
                            if _qc2_cust_options:
                                if st.session_state.get(f"qc2_cust_select_{_qc2_suffix}") not in _qc2_cust_options:
                                    st.session_state[f"qc2_cust_select_{_qc2_suffix}"] = _qc2_cust_options[0]
                                _qc2_customer = st.selectbox(
                                    "견적 진행업체 (전체 거래처 중 선택 — 유사품목군 분석·매출분석 대상)",
                                    options=_qc2_cust_options,
                                    key=f"qc2_cust_select_{_qc2_suffix}",
                                )
                            else:
                                _qc2_customer = ""
                                st.info("현재 검색필터 스코프에 거래처가 없습니다. 사이드바 필터를 조정해 주세요.")

                            # ── 4) 유사품목군 분석 (견적 진행업체의 유사제품 출고이력) ──
                            st.markdown("#### 4) 유사품목군 분석 — 견적 진행업체의 유사제품 출고이력")
                            st.caption(
                                "원지 동일 · 이형지/점착제 대체 유사제품 현황을 군으로 구분해 보여줍니다. "
                                "원가차이(원/㎡)는 기준품목 대비 BOM 제조원가Ⅰ 차이로 매칭구분 오른쪽에 표시하며, "
                                "레퍼런스단가·출고량·매출 등 수치는 천단위 정수로 표기합니다."
                            )
                            _qc2_company_src = q_quote_scope.loc[_qc2_company_names.eq(_qc2_customer)] if _qc2_customer else q_quote_scope.iloc[0:0]
                            _qc2_sim_src = _qc2_company_src
                            for _qc2_col in ("품목코드", "품목명(공식)"):
                                if _qc2_col in _qc2_sim_src.columns:
                                    _qc2_sim_src = _qc2_sim_src.loc[~to_text_series(_qc2_sim_src[_qc2_col]).str.contains("샘플", case=False, na=False)]
                            _qc2_sim = build_similar_product_history_frame(
                                _qc2_sim_src, _qc2_code, cost_lookup, item_rate_map, _qc2_rule_date
                            )
                            if not _qc2_customer:
                                st.info("위에서 견적 진행업체를 선택해 주세요.")
                            elif _qc2_sim.empty:
                                st.info(f"선택한 견적 진행업체({_qc2_customer})의 적용 기간 내 출고 중 기준품목과 원지가 일치하는 유효 단가 이력이 없습니다.")
                            else:
                                _qc2_base_mfg = _qc2_mfg_map.get(_qc2_code, np.nan)
                                _qc2_sim["원가차이(원/㎡)"] = _qc2_sim["품목코드"].map(
                                    lambda c: (_qc2_mfg_map.get(c, np.nan) - _qc2_base_mfg)
                                    if (pd.notna(_qc2_mfg_map.get(c, np.nan)) and pd.notna(_qc2_base_mfg))
                                    else np.nan
                                )
                                # 대체 자재별 실제 원가 기여액 표기 (예: +113 (P700: 221원))
                                # BOM_제조원가의 이형지원가/점착제원가를 품목코드별로 조회해 차액 계산
                                _qc2_liner_cost_map, _qc2_adh_cost_map = {}, {}
                                if cost_lookup is not None and not cost_lookup.empty and "품목코드" in cost_lookup.columns:
                                    _qc2_cost_tmp = cost_lookup.copy()
                                    _qc2_cost_tmp["품목코드"] = to_text_series(_qc2_cost_tmp["품목코드"], strip=True)
                                    if "이형지원가" in _qc2_cost_tmp.columns:
                                        _qc2_liner_cost_map = dict(zip(
                                            _qc2_cost_tmp["품목코드"],
                                            pd.to_numeric(_qc2_cost_tmp["이형지원가"], errors="coerce"),
                                        ))
                                    if "점착제원가" in _qc2_cost_tmp.columns:
                                        _qc2_adh_cost_map = dict(zip(
                                            _qc2_cost_tmp["품목코드"],
                                            pd.to_numeric(_qc2_cost_tmp["점착제원가"], errors="coerce"),
                                        ))
                                _qc2_base_liner_cost = _qc2_liner_cost_map.get(_qc2_code, np.nan)
                                _qc2_base_adh_cost = _qc2_adh_cost_map.get(_qc2_code, np.nan)

                                def _qc2_cost_detail(r):
                                    parts = []
                                    if str(r.get("매칭구분", "")) in ("이형지 대체", "이형지+점착제 대체"):
                                        _lv = _qc2_liner_cost_map.get(r["품목코드"], np.nan)
                                        if pd.notna(_lv) and pd.notna(_qc2_base_liner_cost):
                                            parts.append(f"{r['이형지']}: {_qc2_fmt_int(_lv - _qc2_base_liner_cost, signed=True)}원")
                                    if str(r.get("매칭구분", "")) in ("점착제 대체", "이형지+점착제 대체"):
                                        _av = _qc2_adh_cost_map.get(r["품목코드"], np.nan)
                                        if pd.notna(_av) and pd.notna(_qc2_base_adh_cost):
                                            parts.append(f"{r['점착제코드']}: {_qc2_fmt_int(_av - _qc2_base_adh_cost, signed=True)}원")
                                    return " · ".join(parts)

                                _qc2_sim["원가차이_상세"] = _qc2_sim.apply(_qc2_cost_detail, axis=1)
                                _qc2_sim["원가차이(원/㎡)"] = _qc2_sim.apply(
                                    lambda r: (
                                        f"{_qc2_fmt_int(r['원가차이(원/㎡)'], signed=True)}"
                                        + (f" ({r['원가차이_상세']})" if r["원가차이_상세"] else "")
                                        if pd.notna(r["원가차이(원/㎡)"])
                                        else ""
                                    ),
                                    axis=1,
                                )
                                # 수치컬럼은 원본 숫자 유지 → clean_and_safe_display의 NumberColumn 경로가
                                # 오른쪽 정렬 + 천단위 콤마 포맷(%,.0f)을 자동 적용 (3번째 사진과 동일 정렬)
                                for _qc2_numcol in ["레퍼런스단가", "월평균_출고량", "월평균_매출", "기준폭", "길이(m)", "출고횟수"]:
                                    if _qc2_numcol in _qc2_sim.columns:
                                        _qc2_sim[_qc2_numcol] = pd.to_numeric(_qc2_sim[_qc2_numcol], errors="coerce")
                                _qc2_grp_order = ["이형지 대체", "점착제 대체", "이형지+점착제 대체", "동일 사양(기준품목)", "동일 사양"]
                                _qc2_grp_desc = {
                                    "이형지 대체": "기준품목과 원지·점착제 동일, 이형지만 상이 → 이형지 차액만 반영해 참고단가로 견적 가능",
                                    "점착제 대체": "점착제 등급 상이 — 원가 차액 별도 확인 필요",
                                    "이형지+점착제 대체": "이형지·점착제 모두 상이 — 원가차이 합산 비교",
                                    "동일 사양(기준품목)": "기준품목 자체의 출고 이력",
                                    "동일 사양": "원지·이형지·점착제 사양이 일치하는 다른 품목의 출고 이력",
                                }
                                _qc2_sim_cols = [
                                    "품목명(품목코드)", "이형지", "점착제코드", "매칭구분", "원가차이(원/㎡)",
                                    "재단구분", "기준폭", "길이(m)", "출고횟수", "가로폭이력", "최근날짜",
                                    "레퍼런스단가", "월평균_출고량", "월평균_매출",
                                ]
                                _qc2_sim_cols = [c for c in _qc2_sim_cols if c in _qc2_sim.columns]
                                _qc2_gi = 0
                                for _qc2_label in _qc2_grp_order:
                                    _qc2_sub = _qc2_sim[_qc2_sim["매칭구분"] == _qc2_label]
                                    if _qc2_sub.empty:
                                        continue
                                    _qc2_gi += 1
                                    st.markdown(
                                        f"**▣ 군 {_qc2_gi} — {_qc2_label}**  \n"
                                        f"<span style='font-size:0.82rem;color:#5b6675'>{_qc2_grp_desc.get(_qc2_label, '')}</span>",
                                        unsafe_allow_html=True,
                                    )
                                    _qc2_right_align_cols = {
                                        "원가차이(원/㎡)", "기준폭", "길이(m)", "출고횟수",
                                        "레퍼런스단가", "월평균_출고량", "월평균_매출",
                                    }
                                    clean_and_safe_display(
                                        _qc2_sub[_qc2_sim_cols],
                                        pinned_cols=["품목명(품목코드)"],
                                        text_cols=[c for c in _qc2_sim_cols if c not in _qc2_right_align_cols],
                                        height=calc_table_height(_qc2_sub),
                                        column_width_overrides={
                                            "품목명(품목코드)": 170,
                                            "이형지": 78,
                                            "점착제코드": 72,
                                            "매칭구분": 108,
                                            "원가차이(원/㎡)": 88,
                                            "재단구분": 76,
                                            "기준폭": 62,
                                            "길이(m)": 58,
                                            "출고횟수": 62,
                                            "가로폭이력": 150,
                                            "최근날짜": 80,
                                            "레퍼런스단가": 84,
                                            "월평균_출고량": 84,
                                            "월평균_매출": 88,
                                        },
                                    )
                                st.caption("원가차이(원/㎡) = 해당 품목 BOM 제조원가Ⅰ − 기준품목 BOM 제조원가Ⅰ (BOM 데이터가 없는 품목은 빈칸)")

                            # ── 5) 매출분석 자료 & 업체별 상세 분석 (거래처별 매출 분석 탭과 동일) ──
                            st.markdown("#### 5) 매출분석 자료 & 업체별 상세 분석 (거래처별 매출 분석 탭과 동일)")
                            _qc2_summary = pd.DataFrame()
                            _qc2_cmonthly = pd.DataFrame()
                            _qc2_isummary = pd.DataFrame()
                            _qc2_imonthly = pd.DataFrame()
                            _qc2_months = []
                            if not _qc2_customer:
                                st.info("위 [3) 견적 진행업체 선택]에서 업체를 선택하면 매출분석 자료가 표시됩니다.")
                            else:
                                # 거래처별 매출 분석과 같은 집계 함수에 업체의 전체 품목 매출을 전달합니다.
                                # 단가가 없는 행이나 반품 등은 상단의 견적 단가 필터로 제거하지 않습니다.
                                _qc2_pack_src = _qc2_company_src
                                if _qc2_pack_src.empty:
                                    st.info(f"선택 업체({_qc2_customer})의 출고 데이터가 없습니다.")
                                else:
                                    _qc2_pack = build_customer_sales_analysis(_qc2_pack_src)
                                    _qc2_summary = _qc2_pack["customer_summary"]
                                    _qc2_cmonthly = _qc2_pack["customer_monthly"]
                                    _qc2_isummary = _qc2_pack["customer_item_summary"]
                                    _qc2_imonthly = _qc2_pack["customer_item_monthly"]
                                    _qc2_months = _qc2_pack["all_months"]

                                    st.markdown("##### 5-1) 매출분석 자료")
                                    if _qc2_summary.empty:
                                        st.info("매출분석 자료가 없습니다.")
                                    else:
                                        _qc2_show_sum = _qc2_summary.copy()
                                        if "최근일자" in _qc2_show_sum.columns:
                                            _qc2_show_sum["최근일자"] = pd.to_datetime(_qc2_show_sum["최근일자"], errors="coerce").dt.strftime("%Y-%m-%d")
                                        _qc2_sum_cols = [
                                            "거래처", "AI_평가점수", "진행현황", "전체_매출액",
                                            "전반부_평균매출", "후반부_평균매출", "평균증감액",
                                            "실제감소액", "하락률(%)", "전반부_품목수", "후반부_품목수",
                                            "품목감소확산도", "총판매량", "품목수", "최근일자", "분석_내역", "AI분석"
                                        ]
                                        _qc2_sum_cols = [c for c in _qc2_sum_cols if c in _qc2_show_sum.columns]
                                        clean_and_safe_display(
                                            _qc2_show_sum[_qc2_sum_cols],
                                            pinned_cols=["거래처"],
                                            text_cols=["거래처", "진행현황", "최근일자", "분석_내역", "AI분석"],
                                            height=calc_table_height(_qc2_show_sum),
                                            column_width_overrides={
                                                "거래처": 140,
                                                "AI_평가점수": 95,
                                                "진행현황": 90,
                                                "전체_매출액": 110,
                                                "전반부_평균매출": 110,
                                                "후반부_평균매출": 110,
                                                "평균증감액": 95,
                                                "실제감소액": 95,
                                                "하락률(%)": 85,
                                                "전반부_품목수": 100,
                                                "후반부_품목수": 100,
                                                "품목감소확산도": 110,
                                                "총판매량": 95,
                                                "품목수": 70,
                                                "최근일자": 90,
                                                "분석_내역": 240,
                                                "AI분석": 260,
                                            },
                                        )

                                    st.markdown("##### 5-2) 업체별 상세 분석 — 업체 전체 월별 매출 추이")
                                    if _qc2_cmonthly.empty:
                                        st.info("월별 매출 추이 데이터가 없습니다.")
                                    else:
                                        # build_customer_sales_analysis가 반환하는 customer_monthly의 매출 컬럼명은 '매출액'
                                        if "매출액" not in _qc2_cmonthly.columns:
                                            _qc2_cmonthly["매출액"] = pd.to_numeric(_qc2_cmonthly.get("금액(원)", 0), errors="coerce").fillna(0)
                                        _qc2_cmonthly["매출액"] = pd.to_numeric(_qc2_cmonthly["매출액"], errors="coerce").fillna(0)
                                        _qc2_fig_total = go.Figure()
                                        _qc2_fig_total.add_trace(go.Scatter(
                                            x=_qc2_cmonthly["날짜축"],
                                            y=_qc2_cmonthly["매출액"],
                                            mode="lines+markers+text",
                                            name="월별 총매출",
                                            line=dict(color="#1f77b4", width=3),
                                            marker=dict(size=8),
                                            text=[sales_to_manwon_label(v) for v in _qc2_cmonthly["매출액"]],
                                            textposition="top center",
                                            textfont=dict(size=10, color="#1f77b4"),
                                            hovertemplate="월: %{x|%Y-%m}<br>매출: %{y:,.0f}원<br>만원단위: %{text}<extra></extra>",
                                        ))
                                        if len(_qc2_cmonthly) >= 2 and _qc2_cmonthly["매출액"].notna().any():
                                            _qc2_xn = np.arange(len(_qc2_cmonthly))
                                            _qc2_yn = _qc2_cmonthly["매출액"].values.astype(float)
                                            _qc2_coef = np.polyfit(_qc2_xn, _qc2_yn, 1)
                                            _qc2_fig_total.add_trace(go.Scatter(
                                                x=_qc2_cmonthly["날짜축"],
                                                y=_qc2_coef[0] * _qc2_xn + _qc2_coef[1],
                                                mode="lines",
                                                name="추세선",
                                                line=dict(color="red", dash="dash", width=2),
                                                hoverinfo="skip",
                                            ))
                                        _qc2_fig_total = apply_mobile_friendly_line_layout(
                                            _qc2_fig_total,
                                            _qc2_cmonthly["날짜축"],
                                            y_title="매출액(원)",
                                            height=430,
                                            y_values=_qc2_cmonthly["매출액"],
                                        )
                                        _qc2_fig_total.update_layout(title="업체 전체 월별 매출 추이", hovermode="x unified")
                                        render_plotly_chart(_qc2_fig_total, use_container_width=True, key=f"qc2_total_{_qc2_suffix}")

                                    st.markdown("##### 5-3) 품목별 매출 현황 & 매출 주도 상위 품목 월별 매출 추이 (Top 7)")
                                    if _qc2_isummary.empty:
                                        st.info("품목별 매출 데이터가 없습니다.")
                                    else:
                                        _qc2_isum_show = _qc2_isummary.copy()
                                        if "최근일자" in _qc2_isum_show.columns:
                                            _qc2_isum_show["최근일자"] = pd.to_datetime(_qc2_isum_show["최근일자"], errors="coerce").dt.strftime("%Y-%m-%d")
                                        _qc2_isum_cols = [
                                            "품목표시", "총매출액", "총판매량", "전반부_평균매출", "후반부_평균매출",
                                            "평균증감액", "최근월매출", "변화율(%)", "가로폭이력", "최근일자",
                                        ]
                                        _qc2_isum_cols = [c for c in _qc2_isum_cols if c in _qc2_isum_show.columns]
                                        _qc2_isum_show = _qc2_isum_show.sort_values(
                                            ["총매출액"], ascending=False
                                        ) if "총매출액" in _qc2_isum_show.columns else _qc2_isum_show
                                        clean_and_safe_display(
                                            _qc2_isum_show[_qc2_isum_cols],
                                            pinned_cols=["품목표시"],
                                            text_cols=["품목표시", "가로폭이력", "최근일자"],
                                            height=calc_table_height(_qc2_isum_show, min_rows=3, max_rows=14),
                                            column_width_overrides={
                                                "품목표시": 180,
                                                "총매출액": 100,
                                                "총판매량": 100,
                                                "전반부_평균매출": 120,
                                                "후반부_평균매출": 120,
                                                "평균증감액": 100,
                                                "최근월매출": 95,
                                                "변화율(%)": 85,
                                                "가로폭이력": 220,
                                                "최근일자": 95,
                                            },
                                        )

                                        _qc2_top7 = _qc2_isum_show.head(7).copy()
                                        if not _qc2_top7.empty:
                                            st.markdown("#### 매출 주도 상위 품목 월별 매출 추이 (Top 7)")
                                            _qc2_top_items = _qc2_top7["품목표시"].astype(str).tolist()
                                            _qc2_top_month = _qc2_imonthly[
                                                _qc2_imonthly["품목표시"].astype(str).isin(_qc2_top_items)
                                            ].copy()
                                            if not _qc2_top_month.empty:
                                                if "매출액" not in _qc2_top_month.columns:
                                                    _qc2_top_month["매출액"] = pd.to_numeric(_qc2_top_month.get("금액(원)", 0), errors="coerce").fillna(0)
                                                _qc2_top_month["매출액"] = pd.to_numeric(_qc2_top_month["매출액"], errors="coerce").fillna(0)
                                                _qc2_axis = build_month_axis_frame(_qc2_months)
                                                _qc2_fig_top = go.Figure()
                                                for _qc2_item_name in _qc2_top_items:
                                                    _qc2_sub = _qc2_top_month[_qc2_top_month["품목표시"].astype(str) == str(_qc2_item_name)].copy()
                                                    _qc2_aligned = align_monthly_series(_qc2_axis, _qc2_sub[["월", "매출액"]], "매출액")
                                                    _qc2_fig_top.add_trace(go.Scatter(
                                                        x=_qc2_aligned["날짜축"],
                                                        y=_qc2_aligned["매출액"],
                                                        mode="lines+markers+text",
                                                        name=_qc2_item_name,
                                                        text=[sales_to_manwon_label(v) if pd.notna(v) and v != 0 else "" for v in _qc2_aligned["매출액"]],
                                                        textposition="top center",
                                                        textfont=dict(size=9),
                                                        cliponaxis=False,
                                                        hovertemplate=f"품목: {_qc2_item_name}<br>월: %{{x|%Y-%m}}<br>매출: %{{y:,.0f}}원<extra></extra>",
                                                    ))
                                                _qc2_fig_top = apply_mobile_friendly_line_layout(
                                                    _qc2_fig_top,
                                                    _qc2_axis["날짜축"],
                                                    y_title="매출액(원)",
                                                    height=460,
                                                    y_values=_qc2_top_month["매출액"],
                                                )
                                                _qc2_fig_top.update_layout(
                                                    title="매출 주도 상위 품목 월별 매출 추이 (Top 7)",
                                                    hovermode="x unified",
                                                    legend=dict(orientation="h", yanchor="bottom", y=-0.32, x=0, xanchor="left"),
                                                )
                                                render_plotly_chart(_qc2_fig_top, use_container_width=True, key=f"qc2_top7_{_qc2_suffix}")

                            # ── 6) 거래처별 출고 이력 + 원자료 보기 (품목검색 탭과 동일) ──
                            st.markdown("#### 6) 거래처별 출고 이력 (품목검색 탭과 동일)")
                            st.caption("좌측 검색탭에서 거래처를 선택했더라도, 위에서 선택한 품목에 대한 모든 거래처의 출고 내역이 표시됩니다 — 견적 단가를 다른 업체들과 비교할 수 있습니다.")
                            _qc2_cust_df = build_customer_history_table(_qc2_src_all)

                            if not _qc2_cust_df.empty and "최근날짜" in _qc2_cust_df.columns and "최근단가" in _qc2_cust_df.columns:
                                _qc2_rule_df = build_default_quote_price_rules(default_date=_qc2_rule_date, target_product_code=_qc2_code)
                                _qc2_rate_hit = lookup_item_increase_rate(_qc2_code, item_rate_map)
                                if _qc2_rate_hit is not None:
                                    _qc2_rule_df["인상률(%)"] = float(_qc2_rate_hit["rate"])
                                _qc2_adj = apply_quote_price_adjustments(
                                    _qc2_cust_df,
                                    rules_df=_qc2_rule_df,
                                    default_date=_qc2_rule_date,
                                    target_product_code=_qc2_code,
                                )
                                _qc2_cust_df = _qc2_cust_df.copy()
                                for _qc2_c in ["단가인상기준일", "적용인상률(%)", "레퍼런스단가"]:
                                    _qc2_cust_df[_qc2_c] = _qc2_adj[_qc2_c].values
                                _qc2_cols = list(_qc2_cust_df.columns)
                                _qc2_new = ["단가인상기준일", "적용인상률(%)", "레퍼런스단가"]
                                _qc2_base = [c for c in _qc2_cols if c not in _qc2_new]
                                _qc2_pos = _qc2_base.index("최근날짜") + 1
                                _qc2_cust_df = _qc2_cust_df[_qc2_base[:_qc2_pos] + _qc2_new + _qc2_base[_qc2_pos:]]
                                if _qc2_rate_hit is not None:
                                    st.caption(f"💹 단가 인상 반영: 기준일 2026-04-15 · 품목현황 인상률 {float(_qc2_rate_hit['rate']):,.2f}% — 최근날짜가 기준일 이전인 거래처만 레퍼런스단가에 반영됩니다. (견적 레퍼런스 탭과 동일 기준)")
                                else:
                                    st.caption("ℹ️ 품목현황 시트에서 이 품목의 인상률을 찾지 못해 적용인상률 0.00% (레퍼런스단가 = 최근단가)로 표시합니다.")

                            if _qc2_cust_df.empty:
                                st.info(f"'{_qc2_code}' 품목이 현재 사이드바 필터 결과에 포함되지 않습니다. 사이드바 필터를 조정해 주세요.")
                            else:
                                _qc2_n_cust = _qc2_cust_df["거래처"].nunique() if "거래처" in _qc2_cust_df.columns else 0
                                if start_ts is not None and end_ts is not None:
                                    _qc2_period_txt = f"{start_ts.strftime('%Y-%m-%d')} ~ {end_ts.strftime('%Y-%m-%d')}"
                                else:
                                    _qc2_period_txt = "적용된 필터 기간"
                                st.caption(f"적용 기간: {_qc2_period_txt} · 거래처 {_qc2_n_cust}개 · {len(_qc2_cust_df):,}행")

                                # 한 화면(≈1,320px)에 담당자까지 모두 보이도록 컬럼폭 압축 + 긴 헤더 축약
                                # (거래처명·기준폭/가로폭 이력 등 긴 값은 말줄임 표시)
                                _qc2_cust_df = _qc2_cust_df.rename(columns={
                                    "단가인상기준일": "인상기준일",
                                    "적용인상률(%)": "인상률(%)",
                                })
                                _qc2_cust_event = clean_and_safe_display(
                                    _qc2_cust_df,
                                    pinned_cols=["거래처", "품목코드"],
                                    text_cols=["거래처", "품목코드", "점착제코드", "점착제명", "재단구분", "기준폭이력", "가로폭이력", "최근날짜", "인상기준일", "담당자"],
                                    height=calc_table_height(_qc2_cust_df),
                                    column_width_overrides={
                                        "거래처": 170,
                                        "품목코드": 145,
                                        "점착제코드": 74,
                                        "점착제명": 52,
                                        "재단구분": 62,
                                        "기준폭이력": 52,
                                        "가로폭이력": 150,
                                        "최근날짜": 72,
                                        "인상기준일": 70,
                                        "인상률(%)": 58,
                                        "레퍼런스단가": 68,
                                        "최근단가": 54,
                                        "출고횟수": 46,
                                        "월평균_출고량": 66,
                                        "월평균_매출": 70,
                                        "총량_M2": 78,
                                        "매출액": 88,
                                        "담당자": 54,
                                    },
                                    center_cols=["점착제코드", "재단구분", "기준폭이력"],
                                    selection_key=f"qc2_cust_history_select_{_qc2_suffix}",
                                )
                                st.caption("위 목록에서 거래처 행을 클릭하면 해당 거래처의 원자료(필터 적용됨과 동일한 구성)가 아래에 표시됩니다 — 탭 이동 없이 이력과 원자료를 한 화면에서 확인할 수 있습니다.")

                                _qc2_raw_rows = []
                                if _qc2_cust_event is not None:
                                    try:
                                        _qc2_payload2 = _qc2_cust_event["selection"]
                                    except Exception:
                                        _qc2_payload2 = getattr(_qc2_cust_event, "selection", None)
                                    if _qc2_payload2 is not None:
                                        try:
                                            _qc2_raw_rows = list(_qc2_payload2["rows"])
                                        except Exception:
                                            try:
                                                _qc2_raw_rows = list(getattr(_qc2_payload2, "rows", []) or [])
                                            except Exception:
                                                _qc2_raw_rows = []

                                if not _qc2_raw_rows:
                                    st.info("위 '거래처별 출고 이력'에서 거래처 행을 클릭하면 해당 거래처·품목·점착제의 원자료 전체(날짜 최신순)가 여기에 표시됩니다.")
                                else:
                                    _qc2_sel_row = _qc2_cust_df.iloc[int(_qc2_raw_rows[0])]
                                    _qc2_raw_matched = _qc2_src_all.copy()
                                    for _qc2_c in ["거래처", "품목코드", "점착제코드", "점착제명"]:
                                        if _qc2_c in _qc2_raw_matched.columns:
                                            _qc2_left = _qc2_raw_matched[_qc2_c].fillna("").astype(str).str.strip().replace({"nan": "", "None": "", "NaT": ""})
                                            _qc2_rv = _qc2_sel_row.get(_qc2_c)
                                            _qc2_right = "" if pd.isna(_qc2_rv) else str(_qc2_rv).strip()
                                            _qc2_raw_matched = _qc2_raw_matched[_qc2_left == _qc2_right]
                                    st.markdown("#### 🗂️ 원자료 보기 — 선택 거래처 (필터 적용됨)")
                                    if _qc2_raw_matched.empty:
                                        st.info("해당 조합의 원자료가 없습니다.")
                                    else:
                                        _qc2_raw_priority_cols = [
                                            "날짜", "거래처", "담당부서", "영업담당부서", "담당자", "재단구분",
                                            "품목코드", "점착제코드", "점착제명", "기준폭", "가로폭(mm)", "길이(m)", "수량(M2)", "가로폭이력",
                                            "단가(원/M2)", "금액(원)", "최근날짜", "최근단가", "비고"
                                        ]
                                        _qc2_raw_cols = [c for c in _qc2_raw_priority_cols if c in _qc2_raw_matched.columns]
                                        _qc2_raw_cols += [c for c in _qc2_raw_matched.columns if c not in _qc2_raw_cols]
                                        _qc2_raw_display = _qc2_raw_matched[_qc2_raw_cols].copy()
                                        if "날짜" in _qc2_raw_display.columns:
                                            _qc2_raw_display = _qc2_raw_display.sort_values("날짜", ascending=False)
                                        _qc2_raw_total = len(_qc2_raw_display)
                                        _qc2_raw_qty = pd.to_numeric(_qc2_raw_display["수량(M2)"], errors="coerce").sum() if "수량(M2)" in _qc2_raw_display.columns else 0.0
                                        _qc2_raw_amt = pd.to_numeric(_qc2_raw_display["금액(원)"], errors="coerce").sum() if "금액(원)" in _qc2_raw_display.columns else 0.0
                                        _qc2_raw_cap = 5000
                                        if _qc2_raw_total > _qc2_raw_cap:
                                            st.caption(f"속도 최적화를 위해 상위 {_qc2_raw_cap:,}행만 표시합니다 (원자료 탭과 동일 규칙). 전체 {_qc2_raw_total:,}행은 CSV로 내려받을 수 있습니다.")
                                        else:
                                            st.caption(f"원자료 {_qc2_raw_total:,}행 · 총수량 {_qc2_raw_qty:,.1f}㎡ · 총금액 {int(round(_qc2_raw_amt)):,}원")
                                        st.download_button(
                                            "📥 거래처 원자료 CSV 다운로드",
                                            data=_qc2_raw_display.to_csv(index=False, encoding="utf-8-sig").encode("utf-8-sig"),
                                            file_name=f"견적레퍼런스업체별_거래처원자료_{_qc2_bi}.csv",
                                            mime="text/csv",
                                            key=f"download_qc2_cust_raw_csv_{_qc2_suffix}",
                                        )
                                        if _qc2_raw_total > _qc2_raw_cap:
                                            _qc2_raw_display = _qc2_raw_display.head(_qc2_raw_cap)
                                        clean_and_safe_display(
                                            _qc2_raw_display,
                                            pinned_cols=["거래처", "품목코드"],
                                            text_cols=["거래처", "품목코드", "점착제코드", "점착제명", "재단구분", "가로폭이력", "최근날짜", "월", "비고", "담당부서", "영업담당부서", "담당자"],
                                            height=calc_table_height(_qc2_raw_display, min_rows=3, max_rows=18),
                                            column_width_overrides={
                                                "날짜": 95,
                                                "거래처": 120,
                                                "담당부서": 110,
                                                "영업담당부서": 120,
                                                "담당자": 95,
                                                "재단구분": 90,
                                                "품목코드": 145,
                                                "점착제코드": 95,
                                                "점착제명": 120,
                                                "기준폭": 90,
                                                "가로폭(mm)": 90,
                                                "길이(m)": 90,
                                                "가로폭이력": 220,
                                                "수량(M2)": 90,
                                                "단가(원/M2)": 95,
                                                "금액(원)": 95,
                                                "최근날짜": 95,
                                                "최근단가": 85,
                                                "비고": 220,
                                            },
                                        )

if active_main_tab == "🔄 제품 대체 전환":
    if lazy_tabs_enabled and lazy_active_tab != "🔄 제품 대체 전환":
        st.caption("고속 모드에서 이 탭은 선택 시 계산합니다.")
    else:
        st.subheader("🔄 제품 대체 전환 — 품목 대체 정보 기반 프로모션 판매")
        st.caption(
            "반품 등 보유 재고를 품목 대체 규칙(동일품목 → 폭 대체(−20mm) → 점착제 대체)으로 매칭하고, "
            "원가 기준 프로모션 판매가에 대한 업체별 할인률을 계산합니다. 기존 탭의 데이터·로직에는 영향을 주지 않습니다."
        )

        if not filters_ready:
            st.info(filter_wait_message)
        else:
            _sw_scope = q_quote_scope.copy() if not q_quote_scope.empty else pd.DataFrame()

            if _sw_scope.empty or "품목코드" not in _sw_scope.columns:
                st.warning("조건에 맞는 데이터가 없습니다.")
            else:
                import re as _re
                import html as _html

                # ── HTML 시안과 동일한 형식용 스타일 (sw- 접두어로 기존 스타일과 분리) ──
                st.markdown(
                    """<style>
                    .sw-h2{font-size:1.05rem;font-weight:800;color:#1c2430;margin:6px 0 4px;display:flex;align-items:center;gap:8px;}
                    .sw-step{display:inline-flex;width:22px;height:22px;border-radius:6px;background:#1c2430;color:#fff;align-items:center;justify-content:center;font-size:12px;font-weight:700;}
                    .sw-sub{font-size:0.84rem;color:#5b6675;margin-bottom:10px;}
                    .sw-lbl{font-size:0.875rem;color:#5b6675;font-weight:600;margin-bottom:5px;white-space:nowrap;}
                    .sw-input{border:1px solid rgba(49,51,63,0.2);border-radius:6px;background:#fff;height:38px;display:flex;align-items:center;padding:0 12px;font-size:0.98rem;font-weight:700;color:#1c2430;white-space:nowrap;}
                    .sw-formula{font-size:11px;color:#8b95a5;font-weight:500;white-space:nowrap;line-height:1.4;margin-top:26px;}
                    .sw-condrow{display:flex;flex-wrap:wrap;gap:8px;margin:10px 0 2px;}
                    .sw-cond{display:inline-flex;align-items:center;gap:6px;font-size:12px;font-weight:600;border-radius:8px;padding:5px 10px;border:1px solid #e2e7ee;background:#fafbfd;color:#5b6675;}
                    .sw-cond .sw-n{width:16px;height:16px;border-radius:50%;background:#1c2430;color:#fff;font-size:10px;display:inline-flex;align-items:center;justify-content:center;font-weight:700;}
                    .sw-cond.hl{border-color:#b7d6ff;background:#eaf1ff;color:#1e46a8;}
                    .sw-conv{display:flex;flex-wrap:wrap;gap:8px;margin-top:10px;}
                    .sw-tag{font-size:12px;background:#eef1f5;border-radius:8px;padding:5px 10px;color:#5b6675;}
                    .sw-tag b{color:#1c2430;}
                    .sw-kpis{display:grid;grid-template-columns:repeat(4,1fr);gap:10px;margin-top:8px;}
                    .sw-kpi{border:1px solid #e2e7ee;border-radius:10px;padding:10px 14px;background:#fafbfd;}
                    .sw-kpi .sw-k{font-size:11.5px;color:#8b95a5;font-weight:600;margin-bottom:3px;}
                    .sw-kpi .sw-v{font-size:18px;font-weight:800;letter-spacing:-.3px;color:#1c2430;}
                    .sw-kpi .sw-v.pos{color:#15803d;} .sw-kpi .sw-v.neg{color:#c02626;}
                    .sw-chip{font-size:12.5px;font-weight:700;border-radius:8px;padding:5px 12px;background:#eaf1ff;color:#1e46a8;border:1px solid #ccdaff;display:inline-block;}
                    .sw-chip.gray{background:#eef1f5;color:#5b6675;border-color:#e2e7ee;}
                    .sw-t3{font-size:12px;font-weight:700;border-radius:99px;padding:4px 11px;background:#e8f6ec;color:#15803d;border:1px solid #bfe5cc;display:inline-block;}
                    .sw-t3 .sw-r{font-weight:800;color:#0f6b31;}
                    .sw-headrow{display:flex;align-items:center;gap:10px;flex-wrap:wrap;margin:2px 0 10px;}
                    .sw-badge{display:inline-block;font-size:10.8px;font-weight:700;border-radius:6px;padding:2px 7px;white-space:nowrap;}
                    .sw-b-same{background:#eaf1ff;color:#2563eb;}
                    .sw-b-sub{background:#e6f7f5;color:#0d9488;}
                    .sw-b-excl{background:#fdeaea;color:#c02626;}
                    .sw-rank{display:inline-flex;min-width:22px;height:22px;padding:0 5px;border-radius:6px;align-items:center;justify-content:center;font-size:11.5px;font-weight:800;background:#eef1f5;color:#5b6675;}
                    .sw-rank.top{background:#15803d;color:#fff;}
                    .sw-disc{display:flex;align-items:center;gap:8px;}
                    .sw-disc-bar{position:relative;flex:0 0 64px;height:7px;border-radius:99px;background:#eef1f5;overflow:hidden;display:inline-block;}
                    .sw-disc-bar i{position:absolute;top:0;bottom:0;left:0;border-radius:99px;display:block;}
                    .sw-disc-val{font-weight:800;font-variant-numeric:tabular-nums;white-space:nowrap;}
                    .sw-d-strong{color:#15803d;} .sw-d-mid{color:#b45309;} .sw-d-low{color:#5b6675;} .sw-d-neg{color:#c02626;}
                    .sw-won{color:#8b95a5;font-weight:600;}
                    </style>""",
                    unsafe_allow_html=True,
                )

                def _sw_h2(step, text):
                    st.markdown(f'<div class="sw-h2"><span class="sw-step">{step}</span>{_html.escape(text)}</div>', unsafe_allow_html=True)

                # ── 1) 품목 대체 정보 ─────────────────────────────────────────
                _sw_h2(1, "품목 대체 정보")
                prod_options_list = sorted(_sw_scope["품목코드"].dropna().astype(str).unique().tolist())
                if not prod_options_list:
                    st.warning("선택 가능한 품목코드가 없습니다.")
                else:
                    if "sw_product" in st.session_state and st.session_state["sw_product"] not in prod_options_list:
                        st.session_state["sw_product"] = prod_options_list[0]

                    _sw_c1, _sw_c2, _sw_c3, _sw_c4, _sw_c5, _sw_c6 = st.columns([3, 1.1, 1.1, 1.1, 1.1, 1.5])
                    with _sw_c1:
                        base_code = st.selectbox("품목코드 (기준 품목)", prod_options_list, key="sw_product")
                    with _sw_c2:
                        sw_width = st.number_input("폭 (mm)", min_value=50, max_value=2000, value=185, step=5, key="sw_width")
                    with _sw_c3:
                        sw_length = st.number_input("길이 (m)", min_value=10, max_value=5000, value=1000, step=50, key="sw_length")
                    with _sw_c4:
                        sw_qty = st.number_input("수량 (롤)", min_value=1, max_value=999, value=15, step=1, key="sw_qty")

                    _sw_sqm_per_roll = float(sw_width) / 1000.0 * float(sw_length)
                    _sw_total_sqm = _sw_sqm_per_roll * float(sw_qty)
                    with _sw_c5:
                        st.markdown(
                            '<div class="sw-lbl">총수량 (자동)</div>'
                            f'<div class="sw-input">{_sw_total_sqm:,.0f} ㎡</div>',
                            unsafe_allow_html=True,
                        )
                    with _sw_c6:
                        st.markdown(
                            f'<div class="sw-formula">1롤 = {_sw_sqm_per_roll:,.1f}㎡ × {int(sw_qty):,}롤<br>= 총 {_sw_total_sqm:,.0f}㎡</div>',
                            unsafe_allow_html=True,
                        )

                    _sw_family = str(base_code).split("/")[0]
                    _sw_w_lo = float(sw_width) - 20.0
                    _sw_w_hi = float(sw_width)

                    # 기준 품목의 접착제코드 (조건 배지·필터 안내에 표시)
                    _sw_base_adh_set = set()
                    if "점착제코드" in _sw_scope.columns:
                        for _v in _sw_scope.loc[_sw_scope["품목코드"].astype(str) == str(base_code), "점착제코드"].tolist():
                            if pd.isna(_v):
                                continue
                            _sv = str(_v).strip()
                            if _sv:
                                _sw_base_adh_set.add(_sv)
                    _sw_base_adh_txt = ", ".join(sorted(_sw_base_adh_set))
                    _sw_chip1_adh = f' · 접착제 {_html.escape(_sw_base_adh_txt)}' if _sw_base_adh_txt else ""

                    st.markdown(
                        '<div class="sw-condrow">'
                        f'<span class="sw-cond hl"><span class="sw-n">1</span>동일 품목({_html.escape(base_code)}){_sw_chip1_adh} 사용 업체 — 최우선 추천</span>'
                        f'<span class="sw-cond"><span class="sw-n">2</span>폭 대체: 보유 폭 {sw_width:,.0f}mm → {_sw_w_lo:,.0f}~{_sw_w_hi:,.0f}mm 사용 업체 적용 가능 (−20mm 허용)</span>'
                        f'<span class="sw-cond"><span class="sw-n">3</span>점착제 대체: {_html.escape(_sw_family)}/* 사용 업체 대체품 적용 가능</span>'
                        '</div>',
                        unsafe_allow_html=True,
                    )

                    # ── 2) 원가 카드 (견적 레퍼런스 · BOM_제조원가 연동) ──────────
                    _sw_h2(2, "원가 카드 (견적 레퍼런스 · BOM_제조원가 연동)")
                    st.markdown('<div class="sw-sub">선택한 품목코드의 제조원가 — [견적 레퍼런스] 탭의 원가 카드와 동일한 데이터를 표시합니다.</div>', unsafe_allow_html=True)
                    _sw_cost_row = (
                        cost_lookup[cost_lookup["품목코드"].astype(str) == str(base_code)].copy()
                        if not cost_lookup.empty
                        else pd.DataFrame()
                    )
                    _sw_cost_info = _sw_cost_row.iloc[0] if not _sw_cost_row.empty else pd.Series(dtype=object)
                    _sw_card_columns = ["구분", "품목코드", "원지", "이형지", "점착제", "합지공정", "재단공정", "로스율", "운송판관비", "제조원가Ⅰ", "제조원가Ⅱ"]
                    if _sw_cost_row.empty:
                        _sw_cost_display = pd.DataFrame(
                            [
                                {
                                    "구분": "BOM구성",
                                    "품목코드": base_code,
                                    "원지": "", "이형지": "", "점착제": "", "합지공정": "",
                                    "재단공정": "", "로스율": "", "운송판관비": "", "제조원가Ⅰ": "", "제조원가Ⅱ": "",
                                },
                                {
                                    "구분": "원가(㎡)",
                                    "품목코드": "",
                                    "원지": "", "이형지": "", "점착제": "", "합지공정": "",
                                    "재단공정": "", "로스율": "", "운송판관비": "", "제조원가Ⅰ": "", "제조원가Ⅱ": "",
                                },
                            ],
                            columns=_sw_card_columns,
                        )
                    else:
                        _sw_cost_display = pd.DataFrame(
                            [
                                {
                                    "구분": "BOM구성",
                                    "품목코드": base_code,
                                    "원지": _sw_cost_info.get("원지", ""),
                                    "이형지": _sw_cost_info.get("이형지", ""),
                                    "점착제": _sw_cost_info.get("점착제", ""),
                                    "합지공정": _sw_cost_info.get("합지공정", ""),
                                    "재단공정": _sw_cost_info.get("재단공정", ""),
                                    "로스율": _fmt_pct((float(_sw_cost_info.get("로스율", np.nan)) * 100.0) if pd.notna(_sw_cost_info.get("로스율", np.nan)) else np.nan),
                                    "운송판관비": "",
                                    "제조원가Ⅰ": "",
                                    "제조원가Ⅱ": "",
                                },
                                {
                                    "구분": "원가(㎡)",
                                    "품목코드": "",
                                    "원지": _fmt_value(_sw_cost_info.get("원지원가"), 1),
                                    "이형지": _fmt_value(_sw_cost_info.get("이형지원가"), 1),
                                    "점착제": _fmt_value(_sw_cost_info.get("점착제원가"), 1),
                                    "합지공정": _fmt_value(_sw_cost_info.get("합지원가"), 1),
                                    "재단공정": _fmt_value(_sw_cost_info.get("재단원가"), 1),
                                    "로스율": _fmt_value(_sw_cost_info.get("로스원가"), 1),
                                    "운송판관비": _fmt_value(_sw_cost_info.get("운송판관비"), 1),
                                    "제조원가Ⅰ": _fmt_value(_sw_cost_info.get("제조원가Ⅰ(㎡)"), 1),
                                    "제조원가Ⅱ": _fmt_value(_sw_cost_info.get("제조원가Ⅱ(㎡)"), 1),
                                },
                            ],
                            columns=_sw_card_columns,
                        )
                    render_compact_html_table(
                        _sw_cost_display,
                        height=calc_table_height(_sw_cost_display, min_rows=2, max_rows=2) + 18,
                        column_width_overrides={
                            "구분": 80,
                            "품목코드": 145,
                            "원지": 88,
                            "이형지": 88,
                            "점착제": 88,
                            "합지공정": 88,
                            "재단공정": 88,
                            "로스율": 84,
                            "운송판관비": 90,
                            "제조원가Ⅰ": 92,
                            "제조원가Ⅱ": 92,
                        },
                    )
                    _sw_cost2 = float(_sw_cost_info.get("제조원가Ⅱ(㎡)", np.nan)) if pd.notna(_sw_cost_info.get("제조원가Ⅱ(㎡)", np.nan)) else np.nan
                    _sw_cost1 = float(_sw_cost_info.get("제조원가Ⅰ(㎡)", np.nan)) if pd.notna(_sw_cost_info.get("제조원가Ⅰ(㎡)", np.nan)) else np.nan

                    _sw_cost1_txt = f"{_sw_cost1 * _sw_sqm_per_roll:,.0f}원" if pd.notna(_sw_cost1) else "—"
                    _sw_cost2_txt = f"{_sw_cost2 * _sw_sqm_per_roll:,.0f}원" if pd.notna(_sw_cost2) else "—"
                    _sw_cost2_total_txt = f"{_sw_cost2 * _sw_total_sqm:,.0f}원" if pd.notna(_sw_cost2) else "—"
                    st.markdown(
                        '<div class="sw-conv">'
                        f'<span class="sw-tag">1롤 = <b>{sw_width / 1000.0:.3f}m × {int(sw_length):,}m = <b>{_sw_sqm_per_roll:,.1f}㎡</b></b></span>'
                        f'<span class="sw-tag">롤당 제조원가Ⅰ <b>약 {_sw_cost1_txt}</b></span>'
                        f'<span class="sw-tag">롤당 제조원가Ⅱ <b>약 {_sw_cost2_txt}</b></span>'
                        f'<span class="sw-tag"><b>{int(sw_qty)}</b>롤 총 제조원가Ⅱ 기준 <b>약 {_sw_cost2_total_txt}</b></span>'
                        '</div>',
                        unsafe_allow_html=True,
                    )

                    # ── 3) 프로모션 판매가 설정 (숫자 입력 + 슬라이더 바) ─────────
                    _sw_h2(3, "프로모션 판매가 설정 (원/㎡ 단위 — 최근단가와 동일 단위)")
                    st.markdown('<div class="sw-sub">원가를 기준으로 판매가를 정하면 아래 4) 표의 할인률·업체 이익이 실시간으로 다시 계산됩니다. 할인률(%) = (최근단가 − 프로모션 판매가) ÷ 최근단가 × 100</div>', unsafe_allow_html=True)

                    _SW_SLIDER_MIN = 650
                    _SW_SLIDER_MAX = 1050

                    def _sw_sync_slider_from_number():
                        try:
                            _v = float(st.session_state.get("sw_promo_value", 800.0))
                        except (TypeError, ValueError):
                            return
                        st.session_state["sw_promo_slider"] = float(min(max(_v, _SW_SLIDER_MIN), _SW_SLIDER_MAX))

                    def _sw_sync_number_from_slider():
                        st.session_state["sw_promo_value"] = float(st.session_state.get("sw_promo_slider", 800.0))

                    _sw_p1, _ = st.columns([1, 2])
                    with _sw_p1:
                        sw_promo = st.number_input(
                            "프로모션 판매가 (원/㎡)",
                            min_value=0.0,
                            max_value=100000.0,
                            value=800.0,
                            step=10.0,
                            key="sw_promo_value",
                            on_change=_sw_sync_slider_from_number,
                        )
                        st.slider(
                            "판매가 조절 바",
                            min_value=_SW_SLIDER_MIN,
                            max_value=_SW_SLIDER_MAX,
                            value=800,
                            step=5,
                            key="sw_promo_slider",
                            on_change=_sw_sync_number_from_slider,
                            help="숫자 입력 아래에서 바로 값을 움직일 수 있습니다.",
                        )

                    _sw_promo = float(sw_promo)
                    _sw_margin = _sw_promo - _sw_cost2 if pd.notna(_sw_cost2) else np.nan
                    _sw_margin_rate = (_sw_margin / _sw_cost2 * 100.0) if (pd.notna(_sw_cost2) and _sw_cost2) else np.nan
                    _sw_loss = (_sw_promo - _sw_cost2) * _sw_total_sqm if pd.notna(_sw_cost2) else np.nan

                    def _sw_kpi_html(k, v, cls="", d=""):
                        _d = f'<div class="sw-d" style="font-size:11px;color:#8b95a5;margin-top:2px;">{d}</div>' if d else ""
                        return f'<div class="sw-kpi"><div class="sw-k">{k}</div><div class="sw-v {cls}">{v}</div>{_d}</div>'

                    _sw_margin_txt = f"{_sw_margin:+,.1f}원/㎡" if pd.notna(_sw_margin) else "—"
                    _sw_margin_d = f"이익률 {_sw_margin_rate:+,.1f}% · (판매가−원가)÷원가" if pd.notna(_sw_margin_rate) else ""
                    st.markdown(
                        '<div class="sw-kpis">'
                        + _sw_kpi_html("제조원가Ⅱ 대비 마진", _sw_margin_txt, "pos" if (pd.notna(_sw_margin) and _sw_margin >= 0) else "neg", _sw_margin_d)
                        + _sw_kpi_html("롤당 판매가 환산", f"{_sw_promo * _sw_sqm_per_roll:,.0f}원", "", f"{_sw_sqm_per_roll:,.1f}㎡/롤 기준")
                        + _sw_kpi_html(f"{int(sw_qty)}롤 총 예상 매출", f"{_sw_promo * _sw_total_sqm:,.0f}원", "", (f"총 제조원가 약 {_sw_cost2_total_txt} 대비" if pd.notna(_sw_cost2) else ""))
                        + _sw_kpi_html("제조원가Ⅱ 기준 손실액", (f"{_sw_loss:,.0f}원" if pd.notna(_sw_loss) else "—"), ("neg" if (pd.notna(_sw_loss) and _sw_loss < 0) else "pos"), f"(판매가 {_sw_promo:,.0f} − 원가Ⅱ {_sw_cost2:,.1f}) × 총 {_sw_total_sqm:,.0f}㎡" if pd.notna(_sw_cost2) else "")
                        + '</div>',
                        unsafe_allow_html=True,
                    )

                    # ── 4) 매칭 계산 (거래처별 품목탭) ────────────────────────────
                    _sw_q = _sw_scope.copy()
                    if "날짜" in _sw_q.columns:
                        _sw_q["월"] = pd.to_datetime(_sw_q["날짜"], errors="coerce").dt.strftime("%Y-%m")
                    else:
                        _sw_q["월"] = ""
                    for _c in ["거래처", "품목코드", "점착제코드", "점착제명", "재단구분"]:
                        if _c in _sw_q.columns:
                            _sw_q[_c] = to_text_series(_sw_q[_c])

                    # 가로폭(mm) 하나하나가 개별 매칭 단위 — 해당 폭의 데이터값(횟수·최근단가 등)만 사용
                    if "가로폭(mm)" not in _sw_q.columns:
                        _sw_q["가로폭(mm)"] = np.nan
                    _sw_q = _sw_q.dropna(subset=["가로폭(mm)"])

                    _sw_key_cols = [c for c in ["거래처", "품목코드", "점착제코드", "점착제명", "재단구분", "가로폭(mm)"] if c in _sw_q.columns]
                    _sw_latest = build_filtered_recent_snapshot(_sw_q, _sw_key_cols, include_width_history=False)
                    _sw_g = (
                        _sw_q.groupby(_sw_key_cols, dropna=False)
                        .agg(
                            출고횟수=("수량(M2)", "count"),
                            총량_M2=("수량(M2)", "sum"),
                            매출액=("금액(원)", "sum"),
                            개월수=("월", "nunique"),
                        )
                        .reset_index()
                    )
                    _sw_g = _sw_g.merge(_sw_latest, on=_sw_key_cols, how="left")
                    _sw_g["월평균_출고량"] = np.where(_sw_g["개월수"] > 0, _sw_g["총량_M2"] / _sw_g["개월수"], np.nan)

                    # 영업담당자: 매칭 단위(거래처·품목·폭)별 가장 최근 출고건의 담당자
                    _sw_mgr_src = "담당자" if "담당자" in _sw_q.columns else None
                    if _sw_mgr_src:
                        _sw_mgr_tmp = _sw_q[_sw_key_cols + [_sw_mgr_src]].copy()
                        _sw_mgr_tmp["_dt"] = pd.to_datetime(_sw_q["날짜"], errors="coerce") if "날짜" in _sw_q.columns else pd.NaT
                        _sw_mgr_tmp[_sw_mgr_src] = _sw_mgr_tmp[_sw_mgr_src].fillna("").astype(str).str.strip().replace(["nan", "None"], "")
                        _sw_mgr_tmp = _sw_mgr_tmp[_sw_mgr_tmp[_sw_mgr_src] != ""]
                        _sw_mgr_map = (
                            _sw_mgr_tmp.sort_values("_dt", kind="mergesort")
                            .groupby(_sw_key_cols, dropna=False).tail(1)[_sw_key_cols + [_sw_mgr_src]]
                            .rename(columns={_sw_mgr_src: "_sw_mgr"})
                        )
                        _sw_g = _sw_g.merge(_sw_mgr_map, on=_sw_key_cols, how="left")
                    if "_sw_mgr" not in _sw_g.columns:
                        _sw_g["_sw_mgr"] = ""

                    def _sw_disc_html(d):
                        if d >= 15:
                            _cls = "sw-d-strong"
                        elif d >= 8:
                            _cls = "sw-d-mid"
                        elif d >= 0:
                            _cls = "sw-d-low"
                        else:
                            _cls = "sw-d-neg"
                        _sign = "" if d >= 0 else "−"
                        return f'<span class="sw-disc-val {_cls}">{_sign}{abs(d):,.1f}%</span>'

                    _sw_rank_rows = []
                    _sw_excl_rows = []
                    for _, r in _sw_g.iterrows():
                        _code = str(r.get("품목코드", "") or "")
                        if not _code.startswith(_sw_family):
                            continue
                        _w_val = r.get("가로폭(mm)", np.nan)
                        _cust = str(r.get("거래처", "") or "")
                        _cut = str(r.get("재단구분", "") or "")
                        _last_date = str(r.get("최근날짜", "") or "")
                        _last_price = r.get("최근단가", np.nan)

                        if not pd.notna(_w_val):
                            _sw_excl_rows.append({"품목코드": _code, "거래처": _cust, "재단구분": _cut, "가로폭(mm)": "", "출고횟수": int(r.get("출고횟수", 0) or 0), "최근날짜": _last_date, "최근단가": _last_price, "사유": "가로폭 정보 없음"})
                            continue
                        _w_val = float(_w_val)
                        if not (_sw_w_lo <= _w_val <= _sw_w_hi):
                            _reason = (
                                f"폭 초과 ({_w_val:,.0f}mm > 보유 폭 {_sw_w_hi:,.0f}mm)"
                                if _w_val > _sw_w_hi
                                else f"폭 미달 ({_w_val:,.0f}mm < 허용 하한 {_sw_w_lo:,.0f}mm)"
                            )
                            _sw_excl_rows.append({"품목코드": _code, "거래처": _cust, "재단구분": _cut, "가로폭(mm)": f"{_w_val:,.0f}", "출고횟수": int(r.get("출고횟수", 0) or 0), "최근날짜": _last_date, "최근단가": _last_price, "사유": _reason})
                            continue
                        if pd.isna(_last_price) or float(_last_price) <= 0:
                            _sw_excl_rows.append({"품목코드": _code, "거래처": _cust, "재단구분": _cut, "가로폭(mm)": f"{_w_val:,.0f}", "출고횟수": int(r.get("출고횟수", 0) or 0), "최근날짜": _last_date, "최근단가": _last_price, "사유": "최근단가 없음"})
                            continue

                        _is_same = (_code == str(base_code))
                        _tier1 = _is_same and abs(_w_val - _sw_w_hi) < 1e-6
                        _d_rate = (float(_last_price) - _sw_promo) / float(_last_price) * 100.0
                        _profit = (float(_last_price) - _sw_promo) * _sw_total_sqm
                        _adh_raw = r.get("점착제코드", "")
                        _adh_val = "" if pd.isna(_adh_raw) else str(_adh_raw).strip()
                        _sw_rank_rows.append(
                            {
                                "_tier1": _tier1,
                                "_w": _w_val,
                                "품목코드": _code,
                                "점착제코드": _adh_val,
                                "거래처": _cust,
                                "_is_same": _is_same,
                                "재단구분": _cut,
                                "출고횟수": int(r.get("출고횟수", 0) or 0),
                                "_date": _last_date,
                                "_price": float(_last_price),
                                "_d_rate": _d_rate,
                                "_avg_qty": float(r.get("월평균_출고량", 0.0) or 0.0),
                                "_profit": _profit,
                                "_mgr": "" if pd.isna(r.get("_sw_mgr", "")) else str(r.get("_sw_mgr", "") or ""),
                            }
                        )

                    _sw_h2(4, "판매가능한 업체와 품목")
                    st.caption(
                        "순위 규칙 — ① 월평균_출고량 높은 순 ② 출고횟수 많은 순 ③ 할인률(%) 높은 순"
                        f" · 폭 허용 구간 {_sw_w_lo:,.0f}~{_sw_w_hi:,.0f}mm (보유 폭 −20mm) · 출고횟수는 해당 가로폭의 출고 건수로 카운트"
                        " · 업체 이익 = (최근단가 − 프로모션 판매가) × 총수량(㎡)"
                    )
                    _sw_rank_df = pd.DataFrame(_sw_rank_rows)

                    # 안전장치: 접착제코드 컬럼이 어떤 경로로든 누락돼도 빈 값으로 생성해 KeyError 방지
                    if "점착제코드" not in _sw_rank_df.columns:
                        _sw_rank_df["점착제코드"] = ""

                    # ── 4-1) 접착제코드 필터 (기본값: 검색 결과 접착제코드 전체 선택) ──
                    _sw_adh_filter_applied = False
                    if not _sw_rank_df.empty and "점착제코드" in _sw_rank_df.columns:
                        _sw_adh_vals = _sw_rank_df["점착제코드"].astype(str).str.strip().replace("", "(미지정)")
                        _sw_rank_df["점착제코드"] = _sw_adh_vals
                        _sw_adh_unassigned = "(미지정)" in set(_sw_adh_vals.unique().tolist())
                        _sw_adh_options = sorted(set(_sw_adh_vals.unique().tolist()) - {"(미지정)"})
                        if _sw_adh_unassigned:
                            _sw_adh_options.append("(미지정)")
                        _sw_adh_sig = "||".join(_sw_adh_options)

                        def _sw_adh_select_all_cb():
                            _opts = st.session_state.get("sw_adh_opts_list") or []
                            st.session_state["sw_adh_filter"] = list(_opts)

                        if st.session_state.get("sw_adh_opts_sig") != _sw_adh_sig:
                            st.session_state["sw_adh_opts_sig"] = _sw_adh_sig
                            st.session_state["sw_adh_filter"] = list(_sw_adh_options)
                        st.session_state["sw_adh_opts_list"] = list(_sw_adh_options)

                        _sw_adh_ui, _sw_adh_btn = st.columns([4, 1.4])
                        with _sw_adh_ui:
                            _sw_adh_selected = st.multiselect(
                                "접착제코드 필터 (기본값: 전체 선택)",
                                options=_sw_adh_options,
                                key="sw_adh_filter",
                            )
                        with _sw_adh_btn:
                            st.markdown('<div class="sw-lbl">&nbsp;</div>', unsafe_allow_html=True)
                            st.button(
                                "🔄 전체 선택",
                                key="sw_adh_select_all_btn",
                                on_click=_sw_adh_select_all_cb,
                            )
                        st.caption(
                            "💡 기본값은 검색 결과에 포함된 접착제코드 전체 선택입니다. 호환되지 않는(대체 불가) 점착제코드를 선택 해제하면 "
                            "해당 접착제를 사용한 제품이 아래 목록·순위·CSV·매칭 원자료에서 모두 제외됩니다. 품목코드나 폭을 바꿔 검색 목록이 바뀌면 전체 선택으로 초기화됩니다."
                        )
                        _sw_adh_filter_applied = True
                        if len(_sw_adh_selected) < len(_sw_adh_options) and "점착제코드" in _sw_rank_df.columns:
                            _sw_rank_df = _sw_rank_df[_sw_rank_df["점착제코드"].astype(str).isin([str(x) for x in _sw_adh_selected])].copy()

                    def _sw_render_html_table(header_cells, body_rows, height):
                        _thead = "".join(f'<th style="position:sticky;top:0;z-index:2;background:#f8fafc;color:#111827;border-bottom:1px solid #e5e7eb;padding:8px 10px;text-align:center;white-space:normal;width:{w}px;min-width:{w}px;">{_html.escape(h).replace("&lt;br&gt;", "<br>")}</th>' for h, w in header_cells)
                        _tbody = "".join(f'<tr style="background:{bg};">{"".join(cells)}</tr>' for bg, cells in body_rows)
                        st.markdown(
                            f'<div style="border:1px solid #e5e7eb;border-radius:12px;overflow:auto;max-height:{int(height)}px;box-shadow:0 1px 2px rgba(15,23,42,0.04);">'
                            f'<table style="width:100%;border-collapse:separate;border-spacing:0;table-layout:fixed;font-size:0.84rem;">'
                            f'<thead><tr>{_thead}</tr></thead><tbody>{_tbody}</tbody>'
                            '</table></div>',
                            unsafe_allow_html=True,
                        )

                    if _sw_rank_df.empty:
                        if _sw_adh_filter_applied:
                            st.info("선택된 접착제코드가 없어 표시할 제품이 없습니다. 위 '접착제코드 필터'에서 점착제코드를 다시 선택하거나 '전체 선택'을 눌러 주세요.")
                        else:
                            st.info("매칭 가능한 거래처가 없습니다. 보유 폭이나 기준 품목을 바꿔 보세요.")
                    else:
                        _sw_rank_df = _sw_rank_df.sort_values(
                            ["_avg_qty", "출고횟수", "_d_rate"],
                            ascending=[False, False, False],
                            kind="mergesort",
                        ).reset_index(drop=True)
                        _sw_rank_df.insert(0, "순위", range(1, len(_sw_rank_df) + 1))

                        # 우선협의 TOP3 (순위 규칙 기준 거래처 첫 등장 순)
                        _sw_seen = set()
                        _sw_top3 = []
                        for _, rr in _sw_rank_df.iterrows():
                            if rr["거래처"] in _sw_seen:
                                continue
                            _sw_seen.add(rr["거래처"])
                            _sw_top3.append(rr)
                            if len(_sw_top3) == 3:
                                break
                        _sw_n_cust = _sw_rank_df["거래처"].nunique()
                        _sw_top3_html = "".join(
                            f'<span class="sw-t3">🏆 우선협의 {i + 1}위 {_html.escape(str(rr["거래처"]))} <span class="sw-r">최대 {rr["_d_rate"]:,.1f}%</span></span>'
                            for i, rr in enumerate(_sw_top3)
                        )
                        st.markdown(
                            '<div class="sw-headrow">'
                            f'<span class="sw-chip">매칭 거래처 {_sw_n_cust}개 · 품목 {len(_sw_rank_df)}건</span>'
                            '<span class="sw-chip gray">정렬: 월평균_출고량 ↓ → 출고횟수 ↓ → 할인률 ↓</span>'
                            + _sw_top3_html
                            + '</div>',
                            unsafe_allow_html=True,
                        )

                        _sw_match_display = pd.DataFrame(
                            {
                                "순위": pd.to_numeric(_sw_rank_df["순위"], errors="coerce"),
                                "품목코드": _sw_rank_df["품목코드"].astype(str),
                                "접착제코드": (_sw_rank_df["점착제코드"] if "점착제코드" in _sw_rank_df.columns else pd.Series("", index=_sw_rank_df.index)).astype(str),
                                "거래처": _sw_rank_df["거래처"].astype(str),
                                "매칭": np.where(_sw_rank_df["_is_same"].astype(bool), "동일품목", "점착제 대체"),
                                "재단구분": _sw_rank_df["재단구분"].astype(str),
                                "가로폭(mm)": pd.to_numeric(_sw_rank_df["_w"], errors="coerce"),
                                "폭차이(mm)": (pd.to_numeric(_sw_rank_df["_w"], errors="coerce") - float(sw_width)).round(0),
                                "출고횟수": pd.to_numeric(_sw_rank_df["출고횟수"], errors="coerce"),
                                "월평균_출고량": pd.to_numeric(_sw_rank_df["_avg_qty"], errors="coerce"),
                                "최근날짜": _sw_rank_df["_date"].astype(str),
                                "최근단가": pd.to_numeric(_sw_rank_df["_price"], errors="coerce"),
                                "프로모션판매가": float(_sw_promo),
                                "할인률(%)": pd.to_numeric(_sw_rank_df["_d_rate"], errors="coerce"),
                                "업체이익(원)": pd.to_numeric(_sw_rank_df["_profit"], errors="coerce"),
                                "영업담당자": (_sw_rank_df["_mgr"] if "_mgr" in _sw_rank_df.columns else pd.Series("", index=_sw_rank_df.index)).astype(str),
                            }
                        )
                        # 기존 탭들과 동일한 표준 표 + 행 선택 지원(품목검색 탭과 같은 방식)
                        _sw_match_event = clean_and_safe_display(
                            _sw_match_display,
                            height=calc_table_height(_sw_match_display, min_rows=3, max_rows=18),
                            pinned_cols=["순위", "품목코드", "접착제코드", "거래처"],
                            text_cols=["품목코드", "접착제코드", "거래처", "매칭", "재단구분", "최근날짜", "영업담당자"],
                            column_width_overrides={
                                "순위": 55,
                                "품목코드": 150,
                                "접착제코드": 95,
                                "거래처": 150,
                                "매칭": 92,
                                "재단구분": 88,
                                "가로폭(mm)": 95,
                                "폭차이(mm)": 90,
                                "출고횟수": 80,
                                "최근날짜": 95,
                                "최근단가": 85,
                                "프로모션판매가": 110,
                                "할인률(%)": 85,
                                "월평균_출고량": 105,
                                "업체이익(원)": 120,
                                "영업담당자": 115,
                            },
                            selection_key="sw_match_row_select",
                        )
                        st.caption("위 목록에서 행을 클릭하면 하단 '매칭 원자료 보기'가 자동으로 갱신됩니다. (품목검색 탭과 동일한 선택 방식 · 정렬 규칙은 기존과 동일)")

                        # 안전장치 2: CSV 생성 전에도 접착제코드 컬럼 존재 보장
                        if "점착제코드" not in _sw_rank_df.columns:
                            _sw_rank_df["점착제코드"] = ""
                        _sw_csv_df = _sw_rank_df[["순위", "품목코드", "점착제코드", "거래처", "_is_same", "재단구분", "_w", "출고횟수", "_avg_qty", "_date", "_price", "_d_rate", "_profit"]].copy()
                        _sw_csv_df.columns = ["순위", "품목코드", "접착제코드", "거래처", "매칭", "재단구분", "가로폭(mm)", "출고횟수", "월평균_출고량", "최근날짜", "최근단가", "할인률(%)", "업체 이익(원)"]
                        _sw_csv_df["영업담당자"] = (_sw_rank_df["_mgr"] if "_mgr" in _sw_rank_df.columns else pd.Series("", index=_sw_rank_df.index)).astype(str).values
                        _sw_csv_df["매칭"] = _sw_csv_df["매칭"].map(lambda v: "동일품목" if bool(v) else "점착제 대체")
                        _sw_csv_df["할인률(%)"] = _sw_csv_df["할인률(%)"].map(lambda v: f"{v:,.1f}")
                        _sw_csv = _sw_csv_df.to_csv(index=False, encoding="utf-8-sig").encode("utf-8-sig")
                        st.download_button(
                            "📥 판매가능 업체·품목 CSV 다운로드",
                            data=_sw_csv,
                            file_name="제품대체전환_매칭목록.csv",
                            mime="text/csv",
                        )

                        # ── 신규: 매칭 원자료 보기 (원자료 탭 형식 — 협의 근거 자료) ──
                        st.markdown("---")
                        st.markdown("#### 🗂️ 매칭 원자료 보기 — 협의 근거 자료")
                        st.caption(
                            "위 매칭 목록에서 행을 클릭하면 해당 품목코드·거래처·가로폭과 정확히 일치하는 원자료 전체(내용 모두)를 "
                            "원자료 탭과 동일한 컬럼·정렬(날짜 최신순)로 보여줍니다. 고객사 협의 시 출고 이력 근거로 바로 활용할 수 있습니다."
                        )

                        _sw_keys_all = _sw_rank_df[["품목코드", "거래처", "_w"]].drop_duplicates().rename(columns={"_w": "가로폭(mm)"})
                        _sw_keys_all["품목코드"] = _sw_keys_all["품목코드"].astype(str)
                        _sw_keys_all["거래처"] = _sw_keys_all["거래처"].astype(str)
                        _sw_keys_all["가로폭(mm)"] = pd.to_numeric(_sw_keys_all["가로폭(mm)"], errors="coerce")
                        _sw_keys_all = _sw_keys_all.dropna(subset=["가로폭(mm)"])

                        _sw_q_tmp = _sw_q.copy()
                        _sw_q_tmp["품목코드"] = _sw_q_tmp["품목코드"].astype(str)
                        _sw_q_tmp["거래처"] = _sw_q_tmp["거래처"].astype(str)
                        _sw_q_tmp["가로폭(mm)"] = pd.to_numeric(_sw_q_tmp["가로폭(mm)"], errors="coerce")

                        _sw_raw_view_mode = st.radio(
                            "보기 범위",
                            ["선택 항목만", "전체 매칭 일괄 보기"],
                            horizontal=True,
                            key="sw_raw_view_mode",
                        )

                        if _sw_raw_view_mode == "선택 항목만":
                            _sw_sel_rows_raw = []
                            if _sw_match_event is not None:
                                try:
                                    _sw_sel_payload = _sw_match_event["selection"]
                                except Exception:
                                    _sw_sel_payload = getattr(_sw_match_event, "selection", None)
                                if _sw_sel_payload is not None:
                                    try:
                                        _sw_sel_rows_raw = list(_sw_sel_payload["rows"])
                                    except Exception:
                                        try:
                                            _sw_sel_rows_raw = list(getattr(_sw_sel_payload, "rows", []) or [])
                                        except Exception:
                                            _sw_sel_rows_raw = []

                            if not _sw_sel_rows_raw:
                                st.info("위 '판매가능한 업체와 품목' 목록에서 행을 클릭하면 해당 조합의 원자료가 여기에 표시됩니다. ('전체 매칭 일괄 보기' 선택 시 모든 매칭 원자료를 한 번에 볼 수 있습니다.)")
                                _sw_raw_matched = pd.DataFrame()
                            else:
                                _sw_sel_row = _sw_rank_df.iloc[int(_sw_sel_rows_raw[0])]
                                _sw_sel_code = str(_sw_sel_row["품목코드"])
                                _sw_sel_cust = str(_sw_sel_row["거래처"])
                                _sw_sel_width = float(_sw_sel_row["_w"])
                                st.caption(f"선택 조합: {_sw_sel_code} / {_sw_sel_cust} / {_sw_sel_width:,.0f}mm")
                                _sw_raw_matched = _sw_q_tmp[
                                    (_sw_q_tmp["품목코드"] == _sw_sel_code)
                                    & (_sw_q_tmp["거래처"] == _sw_sel_cust)
                                    & (_sw_q_tmp["가로폭(mm)"] == _sw_sel_width)
                                ].copy()
                        else:
                            _sw_raw_matched = _sw_q_tmp.merge(
                                _sw_keys_all,
                                on=["품목코드", "거래처", "가로폭(mm)"],
                                how="inner",
                            )

                        if _sw_raw_matched.empty:
                            st.info("해당 조합의 원자료가 없습니다.")
                        else:
                            _sw_raw_priority_cols = [
                                "날짜", "거래처", "담당부서", "영업담당부서", "담당자", "재단구분",
                                "품목코드", "점착제코드", "점착제명", "기준폭", "가로폭(mm)", "길이(m)", "수량(M2)", "가로폭이력",
                                "단가(원/M2)", "금액(원)", "최근날짜", "최근단가", "비고"
                            ]
                            _sw_raw_cols = [c for c in _sw_raw_priority_cols if c in _sw_raw_matched.columns and c != "품목명(공식)"]
                            _sw_raw_cols += [c for c in _sw_raw_matched.columns if c not in _sw_raw_cols and c != "품목명(공식)"]

                            _sw_raw_display = _sw_raw_matched[_sw_raw_cols].copy()
                            if "날짜" in _sw_raw_display.columns:
                                _sw_raw_display = _sw_raw_display.sort_values("날짜", ascending=False)

                            _sw_raw_total = len(_sw_raw_display)
                            _sw_raw_qty = pd.to_numeric(_sw_raw_display["수량(M2)"], errors="coerce").sum() if "수량(M2)" in _sw_raw_display.columns else 0.0
                            _sw_raw_amt = pd.to_numeric(_sw_raw_display["금액(원)"], errors="coerce").sum() if "금액(원)" in _sw_raw_display.columns else 0.0
                            _sw_raw_cap = 5000

                            if _sw_raw_total > _sw_raw_cap:
                                st.caption(f"속도 최적화를 위해 상위 {_sw_raw_cap:,}행만 표시합니다 (원자료 탭과 동일 규칙). 전체 {_sw_raw_total:,}행은 CSV로 내려받을 수 있습니다.")
                            else:
                                st.caption(f"매칭 원자료 {_sw_raw_total:,}행 · 총수량 {_sw_raw_qty:,.1f}㎡ · 총금액 {int(round(_sw_raw_amt)):,}원")

                            _sw_raw_csv_cols = st.columns(2)
                            with _sw_raw_csv_cols[0]:
                                st.download_button(
                                    "📥 매칭 원자료 CSV 다운로드",
                                    data=_sw_raw_display.to_csv(index=False, encoding="utf-8-sig").encode("utf-8-sig"),
                                    file_name="제품대체전환_매칭원자료.csv",
                                    mime="text/csv",
                                    key="download_sw_raw_csv",
                                )

                            if _sw_raw_total > _sw_raw_cap:
                                _sw_raw_display = _sw_raw_display.head(_sw_raw_cap)

                            clean_and_safe_display(
                                _sw_raw_display,
                                pinned_cols=["거래처", "품목코드"],
                                text_cols=["거래처", "품목코드", "점착제코드", "점착제명", "재단구분", "가로폭이력", "최근날짜", "월", "비고", "담당부서", "영업담당부서", "담당자"],
                                height=calc_table_height(_sw_raw_display, min_rows=3, max_rows=18),
                                column_width_overrides={
                                    "날짜": 95,
                                    "거래처": 120,
                                    "담당부서": 110,
                                    "영업담당부서": 120,
                                    "담당자": 95,
                                    "재단구분": 90,
                                    "품목코드": 145,
                                    "점착제코드": 95,
                                    "점착제명": 120,
                                    "기준폭": 90,
                                    "가로폭(mm)": 90,
                                    "길이(m)": 90,
                                    "가로폭이력": 220,
                                    "수량(M2)": 90,
                                    "단가(원/M2)": 95,
                                    "금액(원)": 95,
                                    "최근날짜": 95,
                                    "최근단가": 85,
                                    "비고": 220,
                                },
                            )

                    _sw_excl_df = pd.DataFrame(_sw_excl_rows)
                    if not _sw_excl_df.empty:
                        with st.expander("제외 항목 보기 (폭 구간 밖 / 단가 없음)"):
                            _sw_ex_headers = [("품목코드", 150), ("거래처", 150), ("재단구분", 88), ("가로폭(mm)", 90), ("출고횟수", 75), ("최근날짜", 95), ("최근단가", 78), ("사유", 300)]
                            _sw_ex_body = []
                            for _, rr in _sw_excl_df.iterrows():
                                _cells = [
                                    f'<td style="border-bottom:1px solid #eef2f7;padding:7px 10px;text-align:left;vertical-align:middle;white-space:nowrap;font-weight:600;color:#5b6675;">{_html.escape(str(rr["품목코드"]))}</td>',
                                    f'<td style="border-bottom:1px solid #eef2f7;padding:7px 10px;text-align:left;vertical-align:middle;white-space:nowrap;color:#5b6675;">{_html.escape(str(rr["거래처"]))}</td>',
                                    f'<td style="border-bottom:1px solid #eef2f7;padding:7px 10px;text-align:left;vertical-align:middle;white-space:nowrap;color:#5b6675;">{_html.escape(str(rr["재단구분"]))}</td>',
                                    f'<td style="border-bottom:1px solid #eef2f7;padding:7px 10px;text-align:right;vertical-align:middle;white-space:nowrap;color:#5b6675;">{_html.escape(str(rr["가로폭(mm)"]))}</td>',
                                    f'<td style="border-bottom:1px solid #eef2f7;padding:7px 10px;text-align:right;vertical-align:middle;white-space:nowrap;color:#5b6675;">{int(rr["출고횟수"]):,}회</td>',
                                    f'<td style="border-bottom:1px solid #eef2f7;padding:7px 10px;text-align:right;vertical-align:middle;white-space:nowrap;color:#5b6675;">{_html.escape(str(rr["최근날짜"]))}</td>',
                                    f'<td style="border-bottom:1px solid #eef2f7;padding:7px 10px;text-align:right;vertical-align:middle;white-space:nowrap;color:#5b6675;">{rr["최근단가"]:,.0f}원</td>' if pd.notna(rr["최근단가"]) else '<td style="border-bottom:1px solid #eef2f7;padding:7px 10px;text-align:right;vertical-align:middle;white-space:nowrap;color:#5b6675;">—</td>',
                                    f'<td style="border-bottom:1px solid #eef2f7;padding:7px 10px;text-align:left;vertical-align:middle;white-space:nowrap;"><span class="sw-badge sw-b-excl">{_html.escape(str(rr["사유"]))}</span></td>',
                                ]
                                _sw_ex_body.append(("#fbfbfc", "".join(_cells)))
                            _sw_render_html_table(_sw_ex_headers, _sw_ex_body, height=calc_table_height(_sw_excl_df, min_rows=3, max_rows=18))
                            st.caption("매칭 규칙: 가로폭이 보유 폭 −20mm ~ 보유 폭 구간에 포함되고 최근단가가 있어야 매칭됩니다. 가로폭이 여러 개여도 각 폭별로 개별 데이터값(출고횟수·최근단가 등)으로 판정합니다.")

if active_main_tab == "💰 품목별 수익성":
    if lazy_tabs_enabled and lazy_active_tab != "💰 품목별 수익성":
        st.caption("고속 모드에서 이 탭은 선택 시 계산합니다.")
    else:
        st.subheader("💰 품목별 수익성")
        st.caption("최근 출고 이력을 기준으로 거래처별 현재 판매단가와 제조원가Ⅰ/Ⅱ 기준 수익성을 함께 봅니다. 출고횟수, 월평균 출고량, 월평균 매출을 함께 제공해 단가 조정 판단 근거로 활용할 수 있습니다.")
        st.caption("공헌이익률 = (판매단가 - 제조원가Ⅰ) ÷ 제조원가Ⅰ, 영업이익률 = (판매단가 - 제조원가Ⅱ) ÷ 제조원가Ⅱ")
        item_profit_df = build_item_profitability_pack(q, cost_lookup)
        if item_profit_df.empty:
            st.info("수익성 분석에 사용할 데이터가 없습니다.")
        else:
            product_options = item_profit_df[["품목코드", "품목표시"]].drop_duplicates().sort_values(["품목코드", "품목표시"])["품목표시"].astype(str).tolist()
            selected_item_profit = st.selectbox("수익성을 확인할 품목", options=product_options, key="item_profit_select")
            show_df = item_profit_df[item_profit_df["품목표시"].astype(str) == str(selected_item_profit)].copy()
            show_df = show_df.sort_values(["매출액", "거래처"], ascending=[False, True]).reset_index(drop=True)
            selected_item_code = str(show_df["품목코드"].dropna().astype(str).iloc[0]) if (not show_df.empty and "품목코드" in show_df.columns) else ""
            default_rule_date = pd.Timestamp("2026-04-15")
            recent_dt = pd.to_datetime(show_df.get("최근날짜"), errors="coerce") if "최근날짜" in show_df.columns else pd.Series(dtype="datetime64[ns]")
            need_adjust_ui = bool((recent_dt.notna() & (recent_dt <= default_rule_date)).any()) if not show_df.empty else False
            use_price_adjustment = True
            item_price_rule_df = build_default_quote_price_rules(default_date=default_rule_date, target_product_code=selected_item_code)
            if need_adjust_ui:
                ctl_col, info_col = st.columns([0.32, 0.68])
                with ctl_col:
                    use_price_adjustment = st.toggle(
                        "단가 인상 반영",
                        value=True,
                        key=f"item_profit_use_price_adjustment_{selected_item_code}",
                        help="ON이면 최근단가와 단가인상기준일을 비교해 레퍼런스단가로 수익성을 계산합니다.",
                    )
                with info_col:
                    st.caption(
                        f"기준일 {default_rule_date.strftime('%Y-%m-%d')} 이전 최근단가가 있는 거래처만 보정합니다. 모두 기준일 이후면 이 설정은 자동으로 숨겨집니다."
                    )
                if use_price_adjustment:
                    item_rule_display = item_price_rule_df.copy()
                    if "인상기준일" in item_rule_display.columns:
                        parsed_item_dates = pd.to_datetime(item_rule_display["인상기준일"], errors="coerce")
                        item_rule_display["인상기준일"] = parsed_item_dates.apply(lambda x: x.date() if pd.notna(x) else None)
                    item_price_rule_df = st.data_editor(
                        item_rule_display,
                        key=f"item_profit_price_rule_editor_{selected_item_code}",
                        use_container_width=True,
                        hide_index=True,
                        num_rows="dynamic",
                        height=92,
                        column_config={
                            "적용구분": st.column_config.SelectboxColumn("적용구분", options=["품목코드", "점착제코드", "품목명키워드", "전체"], width="small"),
                            "적용값": st.column_config.TextColumn("적용값", width="medium"),
                            "인상기준일": st.column_config.DateColumn("인상기준일", format="YYYY/MM/DD", width="small"),
                            "인상률(%)": st.column_config.NumberColumn("인상률(%)", format="%.2f", width="small"),
                        },
                        column_order=["적용구분", "적용값", "인상기준일", "인상률(%)"],
                    )
            if not show_df.empty:
                meta_cols = [c for c in ["품목코드", "거래처", "점착제코드", "품목명(공식)"] if c in q.columns]
                if meta_cols and {"품목코드", "거래처"}.issubset(set(meta_cols)):
                    meta_scope = q[q["품목코드"].astype(str) == selected_item_code].copy()
                    if "날짜" in meta_scope.columns:
                        meta_scope["날짜"] = pd.to_datetime(meta_scope["날짜"], errors="coerce")
                        meta_scope = meta_scope.sort_values("날짜")
                    meta_df = meta_scope.groupby(["품목코드", "거래처"], as_index=False).tail(1)[meta_cols]
                    show_df = show_df.merge(meta_df, on=["품목코드", "거래처"], how="left")
                if use_price_adjustment:
                    show_df = apply_quote_price_adjustments(
                        show_df,
                        rules_df=item_price_rule_df,
                        default_date=default_rule_date,
                        target_product_code=selected_item_code,
                    )
                else:
                    show_df["레퍼런스단가"] = pd.to_numeric(show_df.get("최근단가"), errors="coerce")
                    show_df["단가인상기준일"] = ""
                    show_df["적용인상률(%)"] = 0.0
                    show_df["비교판정"] = "최근단가 그대로 사용"
                show_df["레퍼런스단가"] = pd.to_numeric(show_df.get("레퍼런스단가"), errors="coerce")
                show_df["최근단가"] = pd.to_numeric(show_df.get("최근단가"), errors="coerce")
                show_df["판단기준단가"] = show_df["레퍼런스단가"].where(show_df["레퍼런스단가"].notna(), show_df["최근단가"])
                show_df["공헌이익률(%)"] = show_df.apply(lambda r: _margin_ratio(r.get("판단기준단가"), r.get("제조원가Ⅰ(㎡)")), axis=1)
                show_df["영업이익률(%)"] = show_df.apply(lambda r: _margin_ratio(r.get("판단기준단가"), r.get("제조원가Ⅱ(㎡)")), axis=1)
                show_df["예상영업이익(원)"] = show_df.apply(lambda r: _profit_amount(r.get("판단기준단가"), r.get("제조원가Ⅱ(㎡)"), r.get("총량_M2")), axis=1)
            total_profit = pd.to_numeric(show_df["예상영업이익(원)"], errors="coerce").sum(min_count=1)
            total_sales = pd.to_numeric(show_df["매출액"], errors="coerce").sum()
            total_qty = pd.to_numeric(show_df["총량_M2"], errors="coerce").sum()

            metric_cols = st.columns(4)
            with metric_cols[0]:
                st.metric("선택 품목 거래처 수", f"{len(show_df):,}")
            with metric_cols[1]:
                st.metric("선택 품목 총수량(㎡)", f"{0 if pd.isna(total_qty) else total_qty:,.1f}")
            with metric_cols[2]:
                st.metric("선택 품목 총매출", f"{int(round(total_sales, 0)):,}원")
            with metric_cols[3]:
                st.metric("예상 총영업이익", "" if pd.isna(total_profit) else f"{int(round(total_profit, 0)):,}원")

            display_df = show_df[[
                "거래처", "최근날짜", "판단기준단가", "제조원가Ⅰ(㎡)", "공헌이익률(%)",
                "제조원가Ⅱ(㎡)", "영업이익률(%)", "출고횟수", "월평균_출고량",
                "월평균_매출", "총량_M2", "매출액", "예상영업이익(원)",
                "최근단가", "단가인상기준일", "적용인상률(%)", "비교판정"
            ]].copy().rename(columns={
                "최근날짜": "최근 날짜",
                "판단기준단가": "레퍼런스단가",
                "제조원가Ⅰ(㎡)": "제조원가Ⅰ",
                "공헌이익률(%)": "공헌이익률",
                "제조원가Ⅱ(㎡)": "제조원가Ⅱ",
                "영업이익률(%)": "영업이익률",
                "월평균_출고량": "월평균 출고량",
                "월평균_매출": "월평균 매출",
                "총량_M2": "총수량(M2)",
                "매출액": "총매출",
                "예상영업이익(원)": "예상영업이익",
                "최근단가": "최근단가",
                "단가인상기준일": "단가인상기준일",
                "적용인상률(%)": "단가인상률(%)",
            })
            clean_and_safe_display(
                display_df,
                pinned_cols=["거래처"],
                text_cols=["거래처", "최근 날짜", "단가인상기준일", "비교판정"],
                height=None,
                column_width_overrides={
                    "거래처": 190,
                    "최근 날짜": 92,
                    "레퍼런스단가": 88,
                    "제조원가Ⅰ": 82,
                    "공헌이익률": 82,
                    "제조원가Ⅱ": 82,
                    "영업이익률": 82,
                    "출고횟수": 72,
                    "월평균 출고량": 96,
                    "월평균 매출": 108,
                    "총수량(M2)": 96,
                    "총매출": 108,
                    "예상영업이익": 112,
                    "최근단가": 82,
                    "단가인상기준일": 96,
                    "단가인상률(%)": 88,
                    "비교판정": 120,
                },
            )

if active_main_tab == "🏢 업체별 수익성 시뮬레이션":
    if lazy_tabs_enabled and lazy_active_tab != "🏢 업체별 수익성 시뮬레이션":
        st.caption("고속 모드에서 이 탭은 선택 시 계산합니다.")
    else:
        st.subheader("🏢 업체별 수익성 시뮬레이션")
        st.caption("예상 수익은 최근 3개월 가중 + 최근 6개월 추세를 반영한 최근 6개월 기반 투영값입니다. 조정단가를 입력하면 품목별 수익성과 업체 총수익 변화가 즉시 다시 계산됩니다.")
        st.caption("공헌이익률 = (판매단가 - 제조원가Ⅰ) ÷ 제조원가Ⅰ, 영업이익률 = (판매단가 - 제조원가Ⅱ) ÷ 제조원가Ⅱ")
        profit_pack = build_customer_profitability_pack(q, cost_lookup)
        summary_df = profit_pack["summary"]
        detail_df = profit_pack["detail"]
        monthly_df = profit_pack["monthly"]
        all_months = profit_pack["all_months"]
        if summary_df.empty or detail_df.empty:
            st.info("업체별 수익성 시뮬레이션 데이터가 없습니다.")
        else:
            summary_view = summary_df[[
                "거래처", "최근6개월매출", "최근6개월_월평균매출", "최근6개월_월평균출고량",
                "출고횟수", "품목수", "현재예상영업이익", "현재예상공헌이익",
                "최근3개월가중_월매출", "최근6개월추세_월매출", "가중추세_예상월매출"
            ]].copy().rename(columns={
                "최근6개월매출": "6개월 매출",
                "최근6개월_월평균매출": "월평균 매출",
                "최근6개월_월평균출고량": "월평균 출고량",
                "현재예상영업이익": "현재 예상영업이익",
                "현재예상공헌이익": "현재 예상공헌이익",
                "최근3개월가중_월매출": "최근3개월 가중월매출",
                "최근6개월추세_월매출": "최근6개월 추세월매출",
                "가중추세_예상월매출": "가중추세 예상월매출",
            })
            clean_and_safe_display(
                summary_view,
                pinned_cols=["거래처"],
                text_cols=["거래처"],
                height=calc_table_height(summary_view, max_rows=12),
                column_width_overrides={
                    "거래처": 170,
                    "6개월 매출": 108,
                    "월평균 매출": 108,
                    "월평균 출고량": 98,
                    "출고횟수": 72,
                    "품목수": 68,
                    "현재 예상영업이익": 112,
                    "현재 예상공헌이익": 112,
                    "최근3개월 가중월매출": 112,
                    "최근6개월 추세월매출": 112,
                    "가중추세 예상월매출": 112,
                },
            )
            customer_options = summary_df["거래처"].astype(str).tolist()
            selected_profit_customer = st.selectbox("시뮬레이션할 거래처", options=customer_options, key="customer_profit_select")
            cust_month = monthly_df[monthly_df["거래처"].astype(str) == str(selected_profit_customer)].copy()
            if not cust_month.empty:
                month_axis = build_month_axis_frame(all_months)
                series = align_monthly_series(month_axis, cust_month[["월", "매출액"]], "매출액")
                fig = go.Figure()
                fig.add_trace(go.Scatter(x=series["날짜축"], y=series["매출액"], mode="lines+markers+text", name="월매출", text=[sales_to_manwon_label(v) for v in series["매출액"]], textposition="top center", hovertemplate="월: %{x|%Y-%m}<br>매출: %{y:,.0f}원<extra></extra>"))
                if len(series) >= 2:
                    x_num = np.arange(len(series))
                    y_num = pd.to_numeric(series["매출액"], errors="coerce").fillna(0).values.astype(float)
                    slope, intercept = np.polyfit(x_num, y_num, 1)
                    fig.add_trace(go.Scatter(x=series["날짜축"], y=slope * x_num + intercept, mode="lines", name="추세선", line=dict(color="red", dash="dash"), hoverinfo="skip"))
                fig = apply_mobile_friendly_line_layout(fig, series["날짜축"], y_title="매출액(원)", height=410)
                fig.update_layout(title=f"{selected_profit_customer} 최근 6개월 매출 추이")
                render_plotly_chart(fig, key=f"profit_sim_chart_{selected_profit_customer}")
            cust_detail = detail_df[detail_df["거래처"].astype(str) == str(selected_profit_customer)].copy().reset_index(drop=True)
            if cust_detail.empty:
                st.info("선택 거래처의 품목 데이터가 없습니다.")
            else:
                editor_key = f"profit_editor_{selected_profit_customer}"
                adjust_state_key = f"{editor_key}_adjust_map"
                recent_dates = pd.to_datetime(cust_detail.get("최근날짜"), errors="coerce").dt.date if "최근날짜" in cust_detail.columns else pd.Series([None] * len(cust_detail))
                recent_prices = pd.to_numeric(cust_detail["최근단가"], errors="coerce")
                mfg1_values = pd.to_numeric(cust_detail["제조원가Ⅰ(㎡)"], errors="coerce")
                mfg2_values = pd.to_numeric(cust_detail["제조원가Ⅱ(㎡)"], errors="coerce")
                editor_seed = pd.DataFrame({
                    "품목코드": cust_detail["품목코드"].astype(str),
                    "최근날짜": recent_dates,
                    "최근단가": recent_prices,
                    "조정단가": recent_prices,
                    "제조원가Ⅰ": mfg1_values,
                    "공헌이익": np.nan,
                    "제조원가Ⅱ": mfg2_values,
                    "영업이익": np.nan,
                    "출고횟수": pd.to_numeric(cust_detail["출고횟수"], errors="coerce"),
                    "월평균_출고량": pd.to_numeric(cust_detail["월평균_출고량"], errors="coerce"),
                    "월평균_매출": pd.to_numeric(cust_detail["월평균_매출"], errors="coerce"),
                    "예상6개월수량(M2)": pd.to_numeric(cust_detail["예상6개월수량(M2)"], errors="coerce"),
                })
                previous_adjust_map = st.session_state.get(adjust_state_key, {})
                if isinstance(previous_adjust_map, dict) and previous_adjust_map:
                    prev_adjust_series = editor_seed["품목코드"].astype(str).map(previous_adjust_map)
                    editor_seed["조정단가"] = prev_adjust_series.where(prev_adjust_series.notna(), editor_seed["조정단가"])
                editor_seed["공헌이익"] = pd.to_numeric(editor_seed["조정단가"], errors="coerce") - pd.to_numeric(editor_seed["제조원가Ⅰ"], errors="coerce")
                editor_seed["영업이익"] = pd.to_numeric(editor_seed["조정단가"], errors="coerce") - pd.to_numeric(editor_seed["제조원가Ⅱ"], errors="coerce")
                st.markdown("#### 단가 조정 입력")
                edited = st.data_editor(
                    editor_seed,
                    use_container_width=True,
                    hide_index=True,
                    key=editor_key,
                    disabled=[c for c in editor_seed.columns if c != "조정단가"],
                    column_config={
                        "품목코드": st.column_config.TextColumn("품목코드", width=150, pinned=True),
                        "최근날짜": st.column_config.DateColumn("최근 날짜", format="YYYY-MM-DD", width=96),
                        "최근단가": st.column_config.NumberColumn("최근 단가", format="%,.0f", width=82),
                        "조정단가": st.column_config.NumberColumn("조정 단가", format="%,.0f", width=82),
                        "제조원가Ⅰ": st.column_config.NumberColumn("제조원가Ⅰ", format="%,.1f", width=82),
                        "공헌이익": st.column_config.NumberColumn("공헌이익", format="%,.1f", width=82),
                        "제조원가Ⅱ": st.column_config.NumberColumn("제조원가Ⅱ", format="%,.1f", width=82),
                        "영업이익": st.column_config.NumberColumn("영업이익", format="%,.1f", width=82),
                        "출고횟수": st.column_config.NumberColumn("출고횟수", format="%,.0f", width=72),
                        "월평균_출고량": st.column_config.NumberColumn("월평균 출고량", format="%,.1f", width=96),
                        "월평균_매출": st.column_config.NumberColumn("월평균 매출", format="%,.0f", width=108),
                        "예상6개월수량(M2)": st.column_config.NumberColumn("예상6개월 수량(M2)", format="%,.1f", width=104),
                    },
                )
                adjusted_map = dict(zip(edited["품목코드"].astype(str), pd.to_numeric(edited["조정단가"], errors="coerce")))
                normalized_previous_adjust_map = {str(k): (None if pd.isna(v) else float(v)) for k, v in previous_adjust_map.items()} if isinstance(previous_adjust_map, dict) else {}
                normalized_adjusted_map = {str(k): (None if pd.isna(v) else float(v)) for k, v in adjusted_map.items()}
                if normalized_adjusted_map != normalized_previous_adjust_map:
                    st.session_state[adjust_state_key] = normalized_adjusted_map
                    st.rerun()
                cust_detail["조정단가"] = cust_detail["품목코드"].astype(str).map(adjusted_map)
                cust_detail["조정_공헌이익률(%)"] = cust_detail.apply(lambda r: _margin_ratio(r.get("조정단가"), r.get("제조원가Ⅰ(㎡)")), axis=1)
                cust_detail["조정_영업이익률(%)"] = cust_detail.apply(lambda r: _margin_ratio(r.get("조정단가"), r.get("제조원가Ⅱ(㎡)")), axis=1)
                cust_detail["조정예상영업이익(6M)"] = cust_detail.apply(lambda r: _profit_amount(r.get("조정단가"), r.get("제조원가Ⅱ(㎡)"), r.get("예상6개월수량(M2)")), axis=1)
                cust_detail["이익증감액(6M)"] = cust_detail["조정예상영업이익(6M)"] - cust_detail["현재예상영업이익(6M)"]
                current_profit = pd.to_numeric(cust_detail["현재예상영업이익(6M)"], errors="coerce").sum(min_count=1)
                adjusted_profit = pd.to_numeric(cust_detail["조정예상영업이익(6M)"], errors="coerce").sum(min_count=1)
                profit_delta = adjusted_profit - current_profit if pd.notna(current_profit) and pd.notna(adjusted_profit) else np.nan
                m1, m2, m3 = st.columns(3)
                with m1:
                    st.metric("현재 예상 영업이익(6M)", "" if pd.isna(current_profit) else f"{int(round(current_profit, 0)):,}원")
                with m2:
                    st.metric("조정 후 예상 영업이익(6M)", "" if pd.isna(adjusted_profit) else f"{int(round(adjusted_profit, 0)):,}원")
                with m3:
                    st.metric("총 수익 변화", "" if pd.isna(profit_delta) else f"{int(round(profit_delta, 0)):,}원")
                result_display = cust_detail[[
                    "품목코드", "출고횟수", "월평균_출고량", "월평균_매출", "최근단가", "조정단가",
                    "제조원가Ⅰ(㎡)", "공헌이익률(%)", "조정_공헌이익률(%)", "제조원가Ⅱ(㎡)",
                    "영업이익률(%)", "조정_영업이익률(%)", "예상6개월수량(M2)",
                    "현재예상영업이익(6M)", "조정예상영업이익(6M)", "이익증감액(6M)"
                ]].copy().rename(columns={
                    "월평균_출고량": "월평균 출고량",
                    "월평균_매출": "월평균 매출",
                    "최근단가": "최근 단가",
                    "조정단가": "조정 단가",
                    "제조원가Ⅰ(㎡)": "제조원가Ⅰ",
                    "공헌이익률(%)": "공헌이익률",
                    "조정_공헌이익률(%)": "조정 공헌이익률",
                    "제조원가Ⅱ(㎡)": "제조원가Ⅱ",
                    "영업이익률(%)": "영업이익률",
                    "조정_영업이익률(%)": "조정 영업이익률",
                    "예상6개월수량(M2)": "예상6개월 수량(M2)",
                    "현재예상영업이익(6M)": "현재 예상영업이익(6M)",
                    "조정예상영업이익(6M)": "조정 후 예상영업이익(6M)",
                    "이익증감액(6M)": "이익 증감액(6M)",
                })
                st.markdown("#### 품목별 수익성 시뮬레이션 결과")
                clean_and_safe_display(
                    result_display,
                    pinned_cols=["품목코드"],
                    text_cols=["품목코드"],
                    height=None,
                    column_width_overrides={
                        "품목코드": 150,
                        "출고횟수": 72,
                        "월평균 출고량": 96,
                        "월평균 매출": 108,
                        "최근 단가": 82,
                        "조정 단가": 82,
                        "제조원가Ⅰ": 82,
                        "공헌이익률": 84,
                        "조정 공헌이익률": 92,
                        "제조원가Ⅱ": 82,
                        "영업이익률": 84,
                        "조정 영업이익률": 92,
                        "예상6개월 수량(M2)": 104,
                        "현재 예상영업이익(6M)": 114,
                        "조정 후 예상영업이익(6M)": 118,
                        "이익 증감액(6M)": 108,
                    },
                )


if active_main_tab == "🧾 원자재 원가 조회":
    if lazy_tabs_enabled and lazy_active_tab != "🧾 원자재 원가 조회":
        st.caption("고속 모드에서 이 탭은 선택 시 계산합니다.")
    else:
        st.subheader("🧾 원자재 원가 조회")
        st.caption("엑셀의 원자재_원가 시트를 검색/비교하기 쉽게 세로형으로 정리한 탭입니다. 파일을 새로 업로드하면 이 탭의 값도 함께 업데이트됩니다.")
        st.caption("같은 형식의 제품에서 이형지나 원자재만 바꿔 가격 차이를 볼 때, 먼저 이 탭에서 원자재 단가 차이를 확인한 뒤 견적 판단에 활용할 수 있습니다.")
        raw_ref_df = build_raw_material_reference_table(raw_cost)
        if raw_ref_df.empty:
            st.info("원자재_원가 시트 데이터가 없습니다.")
        else:
            raw_option_maps = build_raw_material_option_maps(raw_ref_df)
            view_custom, view_lookup, view_compare, view_product = st.tabs(["맞춤 BOM 비교", "원자재 검색", "원자재 비교", "제품 연계 비교"])

            with view_lookup:
                f1, f2 = st.columns([1, 1])
                with f1:
                    raw_kind = st.selectbox("원자재 구분", options=["전체"] + sorted(raw_ref_df["구분"].dropna().astype(str).unique().tolist()), key="raw_material_kind")
                with f2:
                    raw_keyword = st.text_input("원자재 검색", value="", key="raw_material_keyword", placeholder="예: 옥그, 황박90, W270H")
                filtered_raw = raw_ref_df.copy()
                if str(raw_kind) != "전체":
                    filtered_raw = filtered_raw[filtered_raw["구분"].astype(str) == str(raw_kind)].copy()
                keyword_norm = normalize_product_search_text(raw_keyword)
                if keyword_norm:
                    filtered_raw = filtered_raw[filtered_raw["검색키"].astype(str).str.contains(keyword_norm, na=False)].copy()
                st.markdown("#### 원자재 단가 목록")
                search_view_df = filtered_raw[["구분", "자재명", "원가(㎡)", "합지속도(mpm)"]] if not filtered_raw.empty else pd.DataFrame(columns=["구분", "자재명", "원가(㎡)", "합지속도(mpm)"])
                metric_count = len(search_view_df)
                avg_cost = pd.to_numeric(search_view_df.get("원가(㎡)"), errors="coerce").mean() if metric_count > 0 else np.nan
                min_cost = pd.to_numeric(search_view_df.get("원가(㎡)"), errors="coerce").min() if metric_count > 0 else np.nan
                avg_speed = pd.to_numeric(search_view_df.get("합지속도(mpm)"), errors="coerce").replace(0, np.nan).mean() if metric_count > 0 else np.nan
                m1, m2, m3, m4 = st.columns(4)
                with m1:
                    st.metric("검색 결과", f"{metric_count:,}")
                with m2:
                    st.metric("평균 원가(㎡)", "-" if pd.isna(avg_cost) else f"{avg_cost:,.1f}")
                with m3:
                    st.metric("최저 원가(㎡)", "-" if pd.isna(min_cost) else f"{min_cost:,.1f}")
                with m4:
                    st.metric("평균 합지속도", "-" if pd.isna(avg_speed) else f"{avg_speed:,.1f}")
                st.caption("추천 구성: 검색 결과는 상단 요약지표 + 하단 압축형 테이블 구조로 재배치했습니다. 원가·속도 숫자는 폭을 줄이고 가운데 정렬해 빠르게 비교할 수 있습니다.")
                render_compact_html_table(
                    search_view_df,
                    height=max(260, calc_table_height(search_view_df, min_rows=5, max_rows=10) + 36),
                    column_width_overrides={
                        "구분": 90,
                        "자재명": 190,
                        "원가(㎡)": 82,
                        "합지속도(mpm)": 96,
                    },
                    center_cols=["구분", "원가(㎡)", "합지속도(mpm)"],
                    empty_message="조건에 맞는 원자재가 없습니다.",
                )

            with view_compare:
                st.markdown("#### 원자재 가격 비교")
                compare_kind = st.selectbox("비교 구분", options=sorted(raw_ref_df["구분"].dropna().astype(str).unique().tolist()), key="raw_material_compare_kind")
                compare_df = raw_ref_df[raw_ref_df["구분"].astype(str) == str(compare_kind)].copy()
                compare_options = compare_df["자재명"].dropna().astype(str).tolist()
                if compare_options:
                    default_right = 1 if len(compare_options) > 1 else 0
                    c1, c2 = st.columns(2)
                    with c1:
                        base_material = st.selectbox("기준 자재", options=compare_options, key="raw_material_compare_left")
                    with c2:
                        target_material = st.selectbox("비교 자재", options=compare_options, index=default_right, key="raw_material_compare_right")
                    base_row = compare_df[compare_df["자재명"].astype(str) == str(base_material)].head(1)
                    target_row = compare_df[compare_df["자재명"].astype(str) == str(target_material)].head(1)
                    if not base_row.empty and not target_row.empty:
                        base_cost = float(pd.to_numeric(base_row["원가(㎡)"], errors="coerce").iloc[0]) if pd.notna(pd.to_numeric(base_row["원가(㎡)"], errors="coerce").iloc[0]) else np.nan
                        target_cost = float(pd.to_numeric(target_row["원가(㎡)"], errors="coerce").iloc[0]) if pd.notna(pd.to_numeric(target_row["원가(㎡)"], errors="coerce").iloc[0]) else np.nan
                        diff_cost = target_cost - base_cost if pd.notna(base_cost) and pd.notna(target_cost) else np.nan
                        diff_rate = (diff_cost / base_cost * 100.0) if pd.notna(diff_cost) and pd.notna(base_cost) and base_cost != 0 else np.nan
                        m1, m2, m3, m4 = st.columns(4)
                        with m1:
                            st.metric("기준 자재 원가", "" if pd.isna(base_cost) else f"{base_cost:,.1f}")
                        with m2:
                            st.metric("비교 자재 원가", "" if pd.isna(target_cost) else f"{target_cost:,.1f}")
                        with m3:
                            st.metric("원가 차이", "" if pd.isna(diff_cost) else f"{diff_cost:,.1f}")
                        with m4:
                            st.metric("차이율", "" if pd.isna(diff_rate) else f"{diff_rate:,.1f}%")
                        compare_view = pd.DataFrame([
                            {"구분": compare_kind, "자재명": base_material, "원가(㎡)": base_cost, "합지속도(mpm)": pd.to_numeric(base_row["합지속도(mpm)"], errors="coerce").iloc[0] if "합지속도(mpm)" in base_row.columns else np.nan},
                            {"구분": compare_kind, "자재명": target_material, "원가(㎡)": target_cost, "합지속도(mpm)": pd.to_numeric(target_row["합지속도(mpm)"], errors="coerce").iloc[0] if "합지속도(mpm)" in target_row.columns else np.nan},
                        ])
                        clean_and_safe_display(
                            compare_view,
                            pinned_cols=["구분", "자재명"],
                            text_cols=["구분", "자재명"],
                            height=calc_table_height(compare_view, min_rows=2, max_rows=2),
                            column_width_overrides={
                                "구분": 80,
                                "자재명": 160,
                                "원가(㎡)": 90,
                                "합지속도(mpm)": 100,
                            },
                        )

            with view_product:
                st.markdown("#### 제품 기준 원자재 교체 비교")
                st.caption("같은 형식의 제품에서 원지·이형지·점착제만 바꿨을 때 원가 차이와 최근 판매단가 기준 수익성 변화를 빠르게 보는 용도입니다.")
                material_map = {
                    "원지": {"name_col": "원지", "cost_col": "원지원가", "raw_kind": "원지"},
                    "이형지": {"name_col": "이형지", "cost_col": "이형지원가", "raw_kind": "이형지"},
                    "점착제": {"name_col": "점착제", "cost_col": "점착제원가", "raw_kind": "점착제"},
                    "합지": {"name_col": "합지공정", "cost_col": "합지원가", "raw_kind": "합지"},
                    "재단": {"name_col": "재단공정", "cost_col": "재단원가", "raw_kind": "재단"},
                }
                product_options = sorted(cost_lookup["품목코드"].dropna().astype(str).unique().tolist()) if (not cost_lookup.empty and "품목코드" in cost_lookup.columns) else []
                if not product_options:
                    st.info("비교할 품목 BOM 데이터가 없습니다.")
                else:
                    p1, p2 = st.columns([1.2, 0.8])
                    with p1:
                        base_product_code = st.selectbox("기준 품목코드", options=product_options, key="raw_material_product_code")
                    with p2:
                        material_group = st.selectbox("교체할 항목", options=list(material_map.keys()), key="raw_material_product_group")
                    focus = material_map[material_group]
                    product_row = cost_lookup[cost_lookup["품목코드"].astype(str) == str(base_product_code)].head(1)
                    if product_row.empty:
                        st.info("선택한 품목의 BOM 정보를 찾지 못했습니다.")
                    else:
                        current_name = str(product_row.iloc[0].get(focus["name_col"], "") or "")
                        current_component_cost = pd.to_numeric(pd.Series([product_row.iloc[0].get(focus["cost_col"], np.nan)]), errors="coerce").iloc[0]
                        candidate_pool = raw_ref_df[raw_ref_df["구분"].astype(str) == str(focus["raw_kind"])].copy()
                        candidate_options = candidate_pool["자재명"].dropna().astype(str).tolist()
                        if not candidate_options:
                            st.info("선택한 항목에 대한 대체 원자재 목록이 없습니다.")
                        else:
                            default_idx = 0
                            for idx, name in enumerate(candidate_options):
                                if str(name) != current_name:
                                    default_idx = idx
                                    break
                            alt_material = st.selectbox("비교할 대체 자재", options=candidate_options, index=default_idx, key="raw_material_alt_name")
                            alt_row = candidate_pool[candidate_pool["자재명"].astype(str) == str(alt_material)].head(1)
                            alt_cost = pd.to_numeric(alt_row["원가(㎡)"], errors="coerce").iloc[0] if not alt_row.empty else np.nan
                            current_mfg1 = pd.to_numeric(pd.Series([product_row.iloc[0].get("제조원가Ⅰ(㎡)", np.nan)]), errors="coerce").iloc[0]
                            current_mfg2 = pd.to_numeric(pd.Series([product_row.iloc[0].get("제조원가Ⅱ(㎡)", np.nan)]), errors="coerce").iloc[0]
                            cost_delta = alt_cost - current_component_cost if pd.notna(alt_cost) and pd.notna(current_component_cost) else np.nan
                            new_mfg1 = current_mfg1 - current_component_cost + alt_cost if pd.notna(current_mfg1) and pd.notna(current_component_cost) and pd.notna(alt_cost) else np.nan
                            new_mfg2 = current_mfg2 - current_component_cost + alt_cost if pd.notna(current_mfg2) and pd.notna(current_component_cost) and pd.notna(alt_cost) else np.nan
                            recent_price_ref = np.nan
                            if not q.empty and {"품목코드", "날짜", "단가(원/M2)"}.issubset(set(q.columns)):
                                product_price_scope = q[q["품목코드"].astype(str) == str(base_product_code)].copy()
                                if not product_price_scope.empty:
                                    product_price_scope["날짜"] = pd.to_datetime(product_price_scope["날짜"], errors="coerce")
                                    product_price_scope["단가(원/M2)"] = pd.to_numeric(product_price_scope["단가(원/M2)"], errors="coerce")
                                    product_price_scope = _positive_price_frame(product_price_scope)
                                    if not product_price_scope.empty:
                                        if "거래처" in product_price_scope.columns:
                                            recent_each = product_price_scope.sort_values("날짜").groupby("거래처", as_index=False).tail(1)
                                            recent_price_ref = pd.to_numeric(recent_each["단가(원/M2)"], errors="coerce").median()
                                        else:
                                            recent_price_ref = pd.to_numeric(product_price_scope.sort_values("날짜")["단가(원/M2)"], errors="coerce").tail(1).median()
                            current_op_margin = _margin_ratio(recent_price_ref, current_mfg2)
                            alt_op_margin = _margin_ratio(recent_price_ref, new_mfg2)
                            m1, m2, m3, m4 = st.columns(4)
                            with m1:
                                st.metric("현재 자재", current_name if current_name else "-")
                            with m2:
                                st.metric("대체 자재", alt_material if alt_material else "-")
                            with m3:
                                st.metric("원가 차이(㎡)", "" if pd.isna(cost_delta) else f"{cost_delta:,.1f}")
                            with m4:
                                st.metric("추정 제조원가Ⅱ 변화", "" if pd.isna(new_mfg2) or pd.isna(current_mfg2) else f"{(new_mfg2-current_mfg2):,.1f}")
                            compare_product_view = pd.DataFrame([
                                {"구분": "현재 사양", "자재명": current_name, "원가(㎡)": current_component_cost, "제조원가Ⅰ": current_mfg1, "제조원가Ⅱ": current_mfg2, "최근단가 기준 영업이익률(%)": current_op_margin},
                                {"구분": "대체안", "자재명": alt_material, "원가(㎡)": alt_cost, "제조원가Ⅰ": new_mfg1, "제조원가Ⅱ": new_mfg2, "최근단가 기준 영업이익률(%)": alt_op_margin},
                            ])
                            clean_and_safe_display(
                                compare_product_view,
                                pinned_cols=["구분", "자재명"],
                                text_cols=["구분", "자재명"],
                                height=calc_table_height(compare_product_view, min_rows=2, max_rows=2),
                                column_width_overrides={
                                    "구분": 88,
                                    "자재명": 170,
                                    "원가(㎡)": 90,
                                    "제조원가Ⅰ": 90,
                                    "제조원가Ⅱ": 90,
                                    "최근단가 기준 영업이익률(%)": 150,
                                },
                            )
                            if pd.notna(recent_price_ref):
                                st.caption(f"참고: 최근 판매단가 비교 기준은 선택 품목의 거래처별 최근단가 중앙값 {recent_price_ref:,.0f}원/㎡ 입니다.")
            with view_custom:
                st.markdown("#### 맞춤 BOM 비교")
                st.caption("신규 제품 견적 초안이나 기존 제품 대체안 비교용입니다. 좌우 각각 기존 품목을 그대로 불러오거나, 신규 BOM을 직접 구성한 뒤 제조원가Ⅰ/Ⅱ와 구성요소를 비교할 수 있습니다.")
                custom_product_options = sorted(cost_lookup["품목코드"].dropna().astype(str).unique().tolist()) if (not cost_lookup.empty and "품목코드" in cost_lookup.columns) else []

                def _build_custom_product_code(paper_name, liner_name, adh_name):
                    paper_name = str(paper_name or "").strip()
                    liner_name = str(liner_name or "").strip()
                    adh_name = str(adh_name or "").strip()
                    base_name = f"{paper_name}{liner_name}" if (paper_name or liner_name) else ""
                    if base_name and adh_name:
                        return f"{base_name}/{adh_name}"
                    if base_name:
                        return base_name
                    if adh_name:
                        return adh_name
                    return "신규 구성"

                def _get_raw_option_value(kind, name, field):
                    pool = raw_option_maps.get(kind, pd.DataFrame())
                    if pool is None or pool.empty:
                        return np.nan
                    row = pool[pool["자재명"].astype(str) == str(name)].head(1)
                    if row.empty or field not in row.columns:
                        return np.nan
                    return pd.to_numeric(row[field], errors="coerce").iloc[0]

                def _readonly_select(label, value, key):
                    display_value = "" if value is None or pd.isna(value) else str(value)
                    options = [display_value] if display_value else [""]
                    return st.selectbox(label, options=options, index=0, key=key, disabled=True)

                def _readonly_number(label, value, key, step=1.0, fmt="%.1f"):
                    numeric_value = pd.to_numeric(pd.Series([value]), errors="coerce").iloc[0]
                    if pd.isna(numeric_value):
                        numeric_value = 0.0
                    return st.number_input(label, value=float(numeric_value), step=float(step), format=fmt, key=key, disabled=True)

                left_col, right_col = st.columns(2)

                def _render_case_builder(side_prefix, title):
                    st.markdown(f"##### {title}")
                    mode = st.radio(
                        "구성 방식",
                        options=["기존 품목 불러오기", "신규 구성"],
                        horizontal=True,
                        key=f"{side_prefix}_mode"
                    )

                    existing_mode = (mode == "기존 품목 불러오기" and custom_product_options)
                    summary = {}

                    paper_options = [""] + raw_option_maps.get("원지", pd.DataFrame()).get("자재명", pd.Series(dtype=str)).dropna().astype(str).tolist()
                    liner_options = [""] + raw_option_maps.get("이형지", pd.DataFrame()).get("자재명", pd.Series(dtype=str)).dropna().astype(str).tolist()
                    adh_options = [""] + raw_option_maps.get("점착제", pd.DataFrame()).get("자재명", pd.Series(dtype=str)).dropna().astype(str).tolist()
                    lam_options = [""] + raw_option_maps.get("합지", pd.DataFrame()).get("자재명", pd.Series(dtype=str)).dropna().astype(str).tolist()
                    cut_options = [""] + raw_option_maps.get("재단", pd.DataFrame()).get("자재명", pd.Series(dtype=str)).dropna().astype(str).tolist()

                    if existing_mode:
                        product_code = st.selectbox(
                            "품목코드",
                            options=custom_product_options,
                            key=f"{side_prefix}_existing_product"
                        )
                        cost_row = cost_lookup[cost_lookup["품목코드"].astype(str) == str(product_code)].head(1)
                        summary = summarize_existing_bom_case(product_code, cost_row)
                        summary["구성명"] = str(summary.get("품목코드", "") or "")
                    else:
                        preview_code = _build_custom_product_code(
                            st.session_state.get(f"{side_prefix}_paper", ""),
                            st.session_state.get(f"{side_prefix}_liner", ""),
                            st.session_state.get(f"{side_prefix}_adh", ""),
                        )
                        _readonly_select("품목코드", preview_code, f"{side_prefix}_new_code_view")

                    row1_c1, row1_c2 = st.columns(2)
                    if existing_mode:
                        with row1_c1:
                            _readonly_select("원지", summary.get("원지", ""), f"{side_prefix}_existing_paper_view")
                        with row1_c2:
                            _readonly_select("이형지", summary.get("이형지", ""), f"{side_prefix}_existing_liner_view")
                    else:
                        with row1_c1:
                            paper_name = st.selectbox("원지", options=paper_options, key=f"{side_prefix}_paper")
                        with row1_c2:
                            liner_name = st.selectbox("이형지", options=liner_options, key=f"{side_prefix}_liner")

                    row2_c1, row2_c2 = st.columns(2)
                    if existing_mode:
                        with row2_c1:
                            _readonly_select("점착제", summary.get("점착제", ""), f"{side_prefix}_existing_adh_view")
                        with row2_c2:
                            _readonly_select("합지공정", summary.get("합지공정", ""), f"{side_prefix}_existing_lam_view")
                    else:
                        with row2_c1:
                            adh_name = st.selectbox("점착제", options=adh_options, key=f"{side_prefix}_adh")
                        with row2_c2:
                            lam_name = st.selectbox("합지공정", options=lam_options, key=f"{side_prefix}_lam")

                    row3_c1, row3_c2 = st.columns(2)
                    if existing_mode:
                        with row3_c1:
                            _readonly_select("재단공정", summary.get("재단공정", ""), f"{side_prefix}_existing_cut_view")
                        with row3_c2:
                            _readonly_number("로스율(%)", summary.get("로스율(%)"), f"{side_prefix}_existing_loss_view", step=0.1, fmt="%.1f")
                    else:
                        with row3_c1:
                            cut_name = st.selectbox("재단공정", options=cut_options, key=f"{side_prefix}_cut")
                        with row3_c2:
                            loss_rate_pct = st.number_input("로스율(%)", min_value=0.0, max_value=100.0, value=3.0, step=0.1, key=f"{side_prefix}_loss_rate")

                    row4_c1, row4_c2 = st.columns(2)
                    if existing_mode:
                        with row4_c1:
                            _readonly_number("운송판관비(㎡)", summary.get("운송판관비"), f"{side_prefix}_existing_transport_view", step=1.0, fmt="%.1f")
                        with row4_c2:
                            _readonly_number("합지속도(mpm)", summary.get("합지속도(mpm)"), f"{side_prefix}_existing_speed_view", step=1.0, fmt="%.1f")
                    else:
                        default_speed = _get_raw_option_value("합지", st.session_state.get(f"{side_prefix}_lam", ""), "합지속도(mpm)")
                        speed_key = f"{side_prefix}_lam_speed_input"
                        speed_src_key = f"{side_prefix}_lam_speed_source"
                        current_lam = str(st.session_state.get(f"{side_prefix}_lam", "") or "")
                        if st.session_state.get(speed_src_key) != current_lam:
                            st.session_state[speed_key] = float(default_speed) if pd.notna(default_speed) else 0.0
                            st.session_state[speed_src_key] = current_lam
                        with row4_c1:
                            transport_cost = st.number_input("운송판관비(㎡)", min_value=0.0, value=float(st.session_state.get(f"{side_prefix}_transport", 50.0) or 50.0), step=1.0, key=f"{side_prefix}_transport")
                        with row4_c2:
                            lam_speed_value = st.number_input("합지속도(mpm)", min_value=0.0, value=float(st.session_state.get(speed_key, float(default_speed) if pd.notna(default_speed) else 0.0) or 0.0), step=1.0, key=speed_key)
                        preview_code = _build_custom_product_code(paper_name, liner_name, adh_name)
                        summary = summarize_custom_bom_case(
                            preview_code,
                            {"원지": paper_name, "이형지": liner_name, "점착제": adh_name, "합지": lam_name, "재단": cut_name},
                            loss_rate_pct,
                            transport_cost,
                            raw_option_maps,
                            lam_speed_override=lam_speed_value if lam_speed_value > 0 else None,
                        )
                        summary["구성명"] = preview_code
                        summary["품목코드"] = preview_code

                    metric_cols = st.columns(4)
                    with metric_cols[0]:
                        st.metric("원자재합계", "-" if pd.isna(summary.get("원자재합계")) else f"{summary.get('원자재합계'):,.1f}")
                    with metric_cols[1]:
                        st.metric("로스원가", "-" if pd.isna(summary.get("로스원가")) else f"{summary.get('로스원가'):,.1f}")
                    with metric_cols[2]:
                        st.metric("제조원가Ⅰ", "-" if pd.isna(summary.get("제조원가Ⅰ")) else f"{summary.get('제조원가Ⅰ'):,.1f}")
                    with metric_cols[3]:
                        st.metric("제조원가Ⅱ", "-" if pd.isna(summary.get("제조원가Ⅱ")) else f"{summary.get('제조원가Ⅱ'):,.1f}")
                    return summary

                with left_col:
                    left_summary = _render_case_builder("custom_bom_left", "비교안 A")
                with right_col:
                    right_summary = _render_case_builder("custom_bom_right", "비교안 B")

                compare_metric_cols = st.columns(4)
                diff_m1 = (right_summary.get("제조원가Ⅰ") - left_summary.get("제조원가Ⅰ")) if pd.notna(left_summary.get("제조원가Ⅰ")) and pd.notna(right_summary.get("제조원가Ⅰ")) else np.nan
                diff_m2 = (right_summary.get("제조원가Ⅱ") - left_summary.get("제조원가Ⅱ")) if pd.notna(left_summary.get("제조원가Ⅱ")) and pd.notna(right_summary.get("제조원가Ⅱ")) else np.nan
                diff_raw = (right_summary.get("원자재합계") - left_summary.get("원자재합계")) if pd.notna(left_summary.get("원자재합계")) and pd.notna(right_summary.get("원자재합계")) else np.nan
                diff_loss = (right_summary.get("로스원가") - left_summary.get("로스원가")) if pd.notna(left_summary.get("로스원가")) and pd.notna(right_summary.get("로스원가")) else np.nan
                with compare_metric_cols[0]:
                    st.metric("원자재합계 차이(B-A)", "-" if pd.isna(diff_raw) else f"{diff_raw:,.1f}")
                with compare_metric_cols[1]:
                    st.metric("로스원가 차이(B-A)", "-" if pd.isna(diff_loss) else f"{diff_loss:,.1f}")
                with compare_metric_cols[2]:
                    st.metric("제조원가Ⅰ 차이(B-A)", "-" if pd.isna(diff_m1) else f"{diff_m1:,.1f}")
                with compare_metric_cols[3]:
                    st.metric("제조원가Ⅱ 차이(B-A)", "-" if pd.isna(diff_m2) else f"{diff_m2:,.1f}")

                case_summary_df = pd.DataFrame([
                    {
                        "품목코드": left_summary.get("품목코드", ""),
                        "제조원가Ⅰ": left_summary.get("제조원가Ⅰ", np.nan),
                        "제조원가Ⅱ": left_summary.get("제조원가Ⅱ", np.nan),
                        "원지": left_summary.get("원지", ""),
                        "이형지": left_summary.get("이형지", ""),
                        "점착제": left_summary.get("점착제", ""),
                        "합지공정": left_summary.get("합지공정", ""),
                        "재단공정": left_summary.get("재단공정", ""),
                        "원자재합계": left_summary.get("원자재합계", np.nan),
                        "로스율(%)": left_summary.get("로스율(%)", np.nan),
                        "로스원가": left_summary.get("로스원가", np.nan),
                        "운송판관비": left_summary.get("운송판관비", np.nan),
                    },
                    {
                        "품목코드": right_summary.get("품목코드", ""),
                        "제조원가Ⅰ": right_summary.get("제조원가Ⅰ", np.nan),
                        "제조원가Ⅱ": right_summary.get("제조원가Ⅱ", np.nan),
                        "원지": right_summary.get("원지", ""),
                        "이형지": right_summary.get("이형지", ""),
                        "점착제": right_summary.get("점착제", ""),
                        "합지공정": right_summary.get("합지공정", ""),
                        "재단공정": right_summary.get("재단공정", ""),
                        "원자재합계": right_summary.get("원자재합계", np.nan),
                        "로스율(%)": right_summary.get("로스율(%)", np.nan),
                        "로스원가": right_summary.get("로스원가", np.nan),
                        "운송판관비": right_summary.get("운송판관비", np.nan),
                    },
                ])
                st.markdown("##### 구성 요약")
                st.caption("행 순서: 1행 비교안 A · 2행 비교안 B")
                render_compact_html_table(
                    case_summary_df,
                    height=176,
                    column_width_overrides={
                        "품목코드": 150,
                        "제조원가Ⅰ": 88,
                        "제조원가Ⅱ": 88,
                        "원지": 88,
                        "이형지": 88,
                        "점착제": 88,
                        "합지공정": 88,
                        "재단공정": 88,
                        "원자재합계": 88,
                        "로스율(%)": 80,
                        "로스원가": 88,
                        "운송판관비": 88,
                    },
                    center_cols=["제조원가Ⅰ", "제조원가Ⅱ", "원자재합계", "로스율(%)", "로스원가", "운송판관비"],
                )

                component_compare_df = pd.DataFrame([
                    {"항목": "원지", "비교안 A": f"{left_summary.get('원지','')} / {_fmt_value(left_summary.get('원지원가'), 1)}", "비교안 B": f"{right_summary.get('원지','')} / {_fmt_value(right_summary.get('원지원가'), 1)}", "원가차이(B-A)": (right_summary.get("원지원가") - left_summary.get("원지원가")) if pd.notna(left_summary.get("원지원가")) and pd.notna(right_summary.get("원지원가")) else np.nan},
                    {"항목": "이형지", "비교안 A": f"{left_summary.get('이형지','')} / {_fmt_value(left_summary.get('이형지원가'), 1)}", "비교안 B": f"{right_summary.get('이형지','')} / {_fmt_value(right_summary.get('이형지원가'), 1)}", "원가차이(B-A)": (right_summary.get("이형지원가") - left_summary.get("이형지원가")) if pd.notna(left_summary.get("이형지원가")) and pd.notna(right_summary.get("이형지원가")) else np.nan},
                    {"항목": "점착제", "비교안 A": f"{left_summary.get('점착제','')} / {_fmt_value(left_summary.get('점착제원가'), 1)}", "비교안 B": f"{right_summary.get('점착제','')} / {_fmt_value(right_summary.get('점착제원가'), 1)}", "원가차이(B-A)": (right_summary.get("점착제원가") - left_summary.get("점착제원가")) if pd.notna(left_summary.get("점착제원가")) and pd.notna(right_summary.get("점착제원가")) else np.nan},
                    {"항목": "합지공정", "비교안 A": f"{left_summary.get('합지공정','')} / {_fmt_value(left_summary.get('합지원가'), 1)}", "비교안 B": f"{right_summary.get('합지공정','')} / {_fmt_value(right_summary.get('합지원가'), 1)}", "원가차이(B-A)": (right_summary.get("합지원가") - left_summary.get("합지원가")) if pd.notna(left_summary.get("합지원가")) and pd.notna(right_summary.get("합지원가")) else np.nan},
                    {"항목": "재단공정", "비교안 A": f"{left_summary.get('재단공정','')} / {_fmt_value(left_summary.get('재단원가'), 1)}", "비교안 B": f"{right_summary.get('재단공정','')} / {_fmt_value(right_summary.get('재단원가'), 1)}", "원가차이(B-A)": (right_summary.get("재단원가") - left_summary.get("재단원가")) if pd.notna(left_summary.get("재단원가")) and pd.notna(right_summary.get("재단원가")) else np.nan},
                    {"항목": "합지속도(mpm)", "비교안 A": _fmt_value(left_summary.get('합지속도(mpm)'), 1), "비교안 B": _fmt_value(right_summary.get('합지속도(mpm)'), 1), "원가차이(B-A)": np.nan},
                    {"항목": "원자재합계", "비교안 A": _fmt_value(left_summary.get('원자재합계'), 1), "비교안 B": _fmt_value(right_summary.get('원자재합계'), 1), "원가차이(B-A)": diff_raw},
                    {"항목": "로스율(%)", "비교안 A": _fmt_value(left_summary.get('로스율(%)'), 1), "비교안 B": _fmt_value(right_summary.get('로스율(%)'), 1), "원가차이(B-A)": np.nan},
                    {"항목": "로스원가", "비교안 A": _fmt_value(left_summary.get('로스원가'), 1), "비교안 B": _fmt_value(right_summary.get('로스원가'), 1), "원가차이(B-A)": diff_loss},
                    {"항목": "운송판관비", "비교안 A": _fmt_value(left_summary.get('운송판관비'), 1), "비교안 B": _fmt_value(right_summary.get('운송판관비'), 1), "원가차이(B-A)": (right_summary.get("운송판관비") - left_summary.get("운송판관비")) if pd.notna(left_summary.get("운송판관비")) and pd.notna(right_summary.get("운송판관비")) else np.nan},
                    {"항목": "제조원가Ⅰ", "비교안 A": _fmt_value(left_summary.get('제조원가Ⅰ'), 1), "비교안 B": _fmt_value(right_summary.get('제조원가Ⅰ'), 1), "원가차이(B-A)": diff_m1},
                    {"항목": "제조원가Ⅱ", "비교안 A": _fmt_value(left_summary.get('제조원가Ⅱ'), 1), "비교안 B": _fmt_value(right_summary.get('제조원가Ⅱ'), 1), "원가차이(B-A)": diff_m2},
                ])
                st.markdown("##### 구성요소 상세 비교")
                render_compact_html_table(
                    component_compare_df,
                    height=420,
                    column_width_overrides={
                        "항목": 110,
                        "비교안 A": 220,
                        "비교안 B": 220,
                        "원가차이(B-A)": 110,
                    },
                    center_cols=["항목", "원가차이(B-A)"],
                )

            st.caption("추천 활용: ① 원자재 검색에서 단가를 찾고, ② 원자재 비교에서 옥그·황박90 같은 자재 차이를 확인하고, ③ 제품 연계 비교 또는 맞춤 BOM 비교에서 기존/신규 구성의 제조원가 변화를 함께 판단하세요.")

if active_main_tab == "📉 매출 하락 분석":
    if lazy_tabs_enabled and lazy_active_tab != "📉 매출 하락 분석":
        st.caption("고속 모드에서 이 탭은 선택 시 계산합니다.")
    else:
            st.subheader("매출 하락 업체 분석")
            st.caption("감소금액 50% + 추세하락 35% + 품목감소확산 10% + 최근 변곡경보 5% (20일 컷오프·간헐수요 보정 반영)")

            if q.empty or "날짜" not in q.columns or "금액(원)" not in q.columns or "거래처" not in q.columns:
                st.warning("분석에 필요한 데이터가 부족합니다.")
            else:
                detail_df, monthly_sales, customer_total_monthly_all, product_monthly_all, all_months = build_analysis_cache(q, selected_end_date=edate, cutoff_day=20)
                priority_df, first_half, last_half = build_priority_results(
                    monthly_sales, detail_df, all_months, source_signature=filter_source_signature)

                if len(all_months) < 2:
                    st.info("분석 기간이 너무 짧습니다. (최소 2개월 필요)")
                elif priority_df.empty:
                    st.success("✅ 설정 기간 동안 매출이 하락한 업체가 없습니다.")
                else:
                    st.info(
                        "순위 산정 방식: "
                        "① 감소금액 50%, "
                        "② 2·3개월 롤링/TSB 보정 기반 추세하락 35%, "
                        "③ 품목 감소 확산 10%, "
                        "④ 최근 급락 변곡 경보 5%"
                    )

                    effective_end_ts, effective_end_month, include_current_month = resolve_effective_end_timestamp(edate, cutoff_day=20)
                    if effective_end_month:
                        st.caption(
                            f"분석 기준월은 {effective_end_month}이며, "
                            + ("종료월을 포함했습니다." if include_current_month else "종료일이 20일 이전이라 전월까지만 반영했습니다.")
                        )
                    top_count = max(1, int(np.ceil(len(priority_df) * 0.35)))
                    top_priority = priority_df.head(top_count).copy()

                    st.markdown("### 🎯 매출감소 추이 업체 LIST")
                    display_cols = [
                        "순위", "거래처", "AI_우선순위점수", "감소규모점수", "추세하락점수", "품목감소점수", "변곡경보점수",
                        "전체_매출액", "전반부_평균매출", "후반부_평균매출", "실제감소액", "하락률(%)", "의심태그", "분석_내역"
                    ]

                    edited_priority = clean_and_safe_display(
                        top_priority[display_cols],
                        key="priority_customers_editor",
                        editable=True,
                        pinned_cols=["순위", "거래처"],
                        text_cols=["거래처", "의심태그", "분석_내역"],
                        disabled_cols=display_cols,
                        column_width_overrides={
                            "순위": 55,
                            "거래처": 145,
                            "AI_우선순위점수": 95,
                            "감소규모점수": 95,
                            "추세하락점수": 95,
                            "품목감소점수": 95,
                            "변곡경보점수": 95,
                            "전체_매출액": 110,
                            "전반부_평균매출": 120,
                            "후반부_평균매출": 120,
                            "실제감소액": 100,
                            "하락률(%)": 85,
                            "의심태그": 220,
                            "분석_내역": 360,
                        },
                    )

                    if edited_priority is not None:
                        csv_priority = edited_priority.to_csv(index=False, encoding="utf-8-sig").encode("utf-8-sig")
                        st.download_button(
                            "📥 매출감소 추이 업체 LIST CSV 다운로드",
                            data=csv_priority,
                            file_name="매출감소추이_업체_LIST.csv",
                            mime="text/csv",
                        )

                    st.markdown("---")
                    st.markdown("### 🔍 업체별 상세 분석")

                    selected_customer = st.selectbox(
                        "분석할 업체를 선택하세요",
                        options=["선택하세요"] + [
                            f"{row['거래처']} (점수: {row['AI_우선순위점수']:.1f}점, 감소액: {row['실제감소액']:,}원)"
                            for _, row in top_priority.iterrows()
                        ],
                        key="customer_detail_select",
                    )

                    if selected_customer != "선택하세요":
                        selected_cust_name = selected_customer.split(" (점수:")[0]

                        customer_data = detail_df[detail_df["거래처"] == selected_cust_name].copy()
                        customer_total_monthly = customer_total_monthly_all[
                            customer_total_monthly_all["거래처"] == selected_cust_name
                        ].copy()
                        product_monthly = product_monthly_all[
                            product_monthly_all["거래처"] == selected_cust_name
                        ].copy()

                        if customer_data.empty:
                            st.warning("해당 업체 데이터가 없습니다.")
                        else:
                            st.markdown(f"## 📉 [{selected_cust_name}] 매출 추이 분석")
                            st.caption("전체 매출 감소 여부와 감소 기여 품목 분석")

                            pivot_prod = product_monthly.pivot_table(
                                index=["품목코드", "품목명(공식)", "품목표시"],
                                columns="월",
                                values="금액(원)",
                                aggfunc="sum",
                                fill_value=0
                            )

                            contribution_rows = []
                            for idx in pivot_prod.index:
                                prod_code, _, prod_label = idx
                                row = pivot_prod.loc[idx]

                                first_vals = [row[c] for c in first_half if c in row.index]
                                last_vals = [row[c] for c in last_half if c in row.index]

                                first_avg = float(np.mean(first_vals)) if len(first_vals) > 0 else 0.0
                                last_avg = float(np.mean(last_vals)) if len(last_vals) > 0 else 0.0
                                decline_amt = first_avg - last_avg

                                monthly_vals = product_monthly[
                                    product_monthly["품목표시"] == prod_label
                                ].sort_values("월")["금액(원)"]

                                total_sales = float(row.sum())
                                growth_amt = max(0.0, last_avg - first_avg)

                                contribution_rows.append({
                                    "품목코드": str(prod_code),
                                    "품목표시": str(prod_label),
                                    "전반부_평균": int(round(first_avg, 0)),
                                    "후반부_평균": int(round(last_avg, 0)),
                                    "감소액": int(round(decline_amt, 0)),
                                    "변화액": int(round(last_avg - first_avg, 0)),
                                    "변화율(%)": round(((last_avg - first_avg) / first_avg) * 100, 1) if first_avg > 0 else 0.0,
                                    "총매출": int(round(total_sales, 0)),
                                    "성장매출": int(round(growth_amt, 0)),
                                    "CV": round(calc_cv(monthly_vals), 3),
                                })

                            contribution_df = pd.DataFrame(contribution_rows)
                            if not contribution_df.empty:
                                contribution_df = contribution_df.sort_values("감소액", ascending=False).reset_index(drop=True)

                            st.markdown("### 📋 품목별 변화율 상세")
                            detail_cols = [
                                "품목코드", "전반부_평균", "후반부_평균",
                                "감소액", "변화액", "변화율(%)", "총매출", "성장매출", "CV"
                            ]
                            clean_and_safe_display(
                                contribution_df[detail_cols] if not contribution_df.empty else pd.DataFrame(columns=detail_cols),
                                pinned_cols=["품목코드"],
                                text_cols=["품목코드"],
                                column_width_overrides={
                                    "품목코드": 145,
                                    "전반부_평균": 95,
                                    "후반부_평균": 95,
                                    "감소액": 90,
                                    "변화액": 90,
                                    "변화율(%)": 85,
                                    "총매출": 95,
                                    "성장매출": 95,
                                    "CV": 70,
                                }
                            )

                            st.markdown("---")
                            st.markdown("### 📈 매출 및 품목별 변동 추이")

                            fig_total = go.Figure()
                            fig_total.add_trace(go.Scatter(
                                x=customer_total_monthly["날짜축"],
                                y=customer_total_monthly["금액(원)"],
                                mode="lines+markers+text",
                                name="월별 총매출",
                                line=dict(color="#1f77b4", width=3),
                                marker=dict(size=8),
                                text=[sales_to_manwon_label(v) for v in customer_total_monthly["금액(원)"]],
                                textposition="top center",
                                textfont=dict(size=10, color="#1f77b4"),
                                hovertemplate="월: %{x|%Y-%m}<br>매출: %{y:,.0f}원<br>만원단위: %{text}<extra></extra>",
                            ))

                            if len(customer_total_monthly) >= 2:
                                x_num = np.arange(len(customer_total_monthly))
                                y_num = customer_total_monthly["금액(원)"].values.astype(float)
                                coef = np.polyfit(x_num, y_num, 1)
                                trend = coef[0] * x_num + coef[1]
                                fig_total.add_trace(go.Scatter(
                                    x=customer_total_monthly["날짜축"],
                                    y=trend,
                                    mode="lines",
                                    name="추세선",
                                    line=dict(color="red", dash="dash", width=2),
                                    hoverinfo="skip",
                                ))

                            fig_total = apply_mobile_friendly_line_layout(
                                fig_total,
                                customer_total_monthly["날짜축"],
                                y_title="매출액(원)",
                                height=430
                            )
                            fig_total.update_layout(title="1️⃣ 업체 전체 월별 매출 추이")
                            render_plotly_chart(fig_total, use_container_width=True, key=f"tab4_total_{selected_cust_name}")

                            top_contrib = contribution_df.head(12).copy()
                            if not top_contrib.empty:
                                fig_contrib = go.Figure()
                                fig_contrib.add_trace(go.Bar(
                                    x=top_contrib["품목표시"],
                                    y=top_contrib["감소액"],
                                    marker_color=[
                                        "#d62728" if v > 0 else "#2ca02c"
                                        for v in top_contrib["감소액"]
                                    ],
                                    text=[f"{v:,}" for v in top_contrib["감소액"]],
                                    textposition="outside",
                                    name="감소액",
                                    hovertemplate="품목: %{x}<br>감소액: %{y:,.0f}원<extra></extra>",
                                ))
                                fig_contrib.update_layout(
                                    title="2️⃣ 품목별 매출 감소 기여도 (감소 큰 순)",
                                    height=450,
                                    yaxis_tickformat=",",
                                    xaxis_title="품목",
                                    yaxis_title="감소액(원)",
                                    margin=dict(l=20, r=45, t=35, b=120),
                                    xaxis=dict(automargin=True),
                                    yaxis=dict(automargin=True)
                                )
                                render_plotly_chart(fig_contrib, use_container_width=True, key=f"tab4_contrib_{selected_cust_name}")

                            top_products = contribution_df.head(5)["품목표시"].astype(str).tolist() if not contribution_df.empty else []
                            top_product_monthly = product_monthly[
                                product_monthly["품목표시"].astype(str).isin(top_products)
                            ].copy() if len(top_products) > 0 else pd.DataFrame()

                            if not top_product_monthly.empty:
                                fig_products = go.Figure()
                                pos_map = make_text_position_map(top_products)

                                for prod_label in top_products:
                                    sub = top_product_monthly[
                                        top_product_monthly["품목표시"] == prod_label
                                    ].sort_values("날짜축").copy()

                                    if sub.empty:
                                        continue

                                    fig_products.add_trace(go.Scatter(
                                        x=sub["날짜축"],
                                        y=sub["금액(원)"],
                                        mode="lines+markers+text",
                                        name=prod_label,
                                        line=dict(width=3),
                                        marker=dict(size=8),
                                        text=sub["만원라벨"],
                                        textposition=pos_map.get(prod_label, "top center"),
                                        textfont=dict(size=9),
                                        cliponaxis=False,
                                        hovertemplate=f"품목: {prod_label}<br>월: %{{x|%Y-%m}}<br>매출: %{{y:,.0f}}원<br>만원단위: %{{text}}<extra></extra>",
                                    ))

                                fig_products = apply_mobile_friendly_line_layout(
                                    fig_products,
                                    top_product_monthly["날짜축"],
                                    y_title="매출액(원)",
                                    height=460
                                )
                                fig_products.update_layout(
                                    title="3️⃣ 감소 주도 품목 월별 매출 추이 (Top 5)",
                                    legend=dict(
                                        orientation="h",
                                        yanchor="bottom",
                                        y=-0.35,
                                        x=0,
                                        xanchor="left"
                                    )
                                )
                                render_plotly_chart(fig_products, use_container_width=True, key=f"tab4_products_{selected_cust_name}")
                                st.caption("※ 각 포인트 값은 만원 단위입니다. 예: 4,500 = 4천5백만원")

                                show_helper, scale_ratio = should_show_helper_chart(top_product_monthly)

                                if show_helper:
                                    st.markdown("#### 3-1) 변화율 보조 그래프")

                                    indexed_df = make_indexed_series(
                                        top_product_monthly,
                                        group_col="품목표시",
                                        value_col="금액(원)",
                                        time_col="날짜축"
                                    )

                                    required_cols = {"품목표시", "날짜축", "지수값"}
                                    if indexed_df is not None and not indexed_df.empty and required_cols.issubset(set(indexed_df.columns)):
                                        indexed_df["지수라벨"] = indexed_df["지수값"].apply(
                                            lambda v: "" if pd.isna(v) else f"{v:,.0f}"
                                        )

                                        fig_idx = go.Figure()
                                        for prod_label in top_products:
                                            sub = indexed_df[
                                                indexed_df["품목표시"].astype(str) == str(prod_label)
                                            ].sort_values("날짜축").copy()

                                            if sub.empty:
                                                continue

                                            fig_idx.add_trace(go.Scatter(
                                                x=sub["날짜축"],
                                                y=sub["지수값"],
                                                mode="lines+markers+text",
                                                name=prod_label,
                                                line=dict(width=2),
                                                marker=dict(size=7),
                                                text=sub["지수라벨"],
                                                textposition=pos_map.get(prod_label, "top center"),
                                                textfont=dict(size=9),
                                                cliponaxis=False,
                                                hovertemplate=f"품목: {prod_label}<br>월: %{{x|%Y-%m}}<br>지수: %{{y:,.1f}}<extra></extra>",
                                                showlegend=True
                                            ))

                                        if len(fig_idx.data) > 0:
                                            fig_idx.add_hline(
                                                y=100,
                                                line_dash="dash",
                                                line_color="gray",
                                                opacity=0.7
                                            )

                                            fig_idx = apply_mobile_friendly_line_layout(
                                                fig_idx,
                                                indexed_df["날짜축"],
                                                y_title="지수값",
                                                height=460
                                            )
                                            fig_idx.update_layout(
                                                title=f"품목간 매출 규모 차이가 커서 추가 표시 (최대/최소 약 {scale_ratio:.1f}배)",
                                                legend=dict(
                                                    orientation="h",
                                                    yanchor="bottom",
                                                    y=-0.35,
                                                    x=0,
                                                    xanchor="left"
                                                )
                                            )
                                            render_plotly_chart(fig_idx, use_container_width=True, key=f"tab4_helper_{selected_cust_name}")
                                        else:
                                            st.info("변화율 보조 그래프를 생성할 데이터가 없습니다.")
                                    else:
                                        st.info("변화율 보조 그래프를 생성할 데이터가 없습니다.")

                            if not contribution_df.empty:
                                comp_df = contribution_df.head(12).copy()
                                fig_bar = go.Figure()
                                fig_bar.add_trace(go.Bar(
                                    x=comp_df["품목표시"],
                                    y=comp_df["전반부_평균"],
                                    name="전반부 평균",
                                    marker_color="#3498db",
                                    text=[f"{v:,.0f}" for v in comp_df["전반부_평균"]],
                                    textposition="outside"
                                ))
                                fig_bar.add_trace(go.Bar(
                                    x=comp_df["품목표시"],
                                    y=comp_df["후반부_평균"],
                                    name="후반부 평균",
                                    marker_color="#e74c3c",
                                    text=[f"{v:,.0f}" for v in comp_df["후반부_평균"]],
                                    textposition="outside"
                                ))
                                fig_bar.update_layout(
                                    title="4️⃣ 품목별 전반부 vs 후반부 평균 매출 비교",
                                    barmode="group",
                                    height=500,
                                    yaxis_tickformat=",",
                                    xaxis_title="품목",
                                    yaxis_title="매출액(원)",
                                    margin=dict(l=20, r=45, t=35, b=120),
                                    xaxis=dict(automargin=True),
                                    yaxis=dict(automargin=True)
                                )
                                render_plotly_chart(fig_bar, use_container_width=True, key=f"tab4_compare_{selected_cust_name}")

if active_main_tab == "📈 매출 상승 분석":
    if lazy_tabs_enabled and lazy_active_tab != "📈 매출 상승 분석":
        st.caption("고속 모드에서 이 탭은 선택 시 계산합니다.")
    else:
            st.subheader("매출 상승 업체 분석")
            st.caption("증가금액 중심 + 최근월 증가금액 30% 포함 + 상승추세 + 품목증가 확산")

            if q.empty or "날짜" not in q.columns or "금액(원)" not in q.columns or "거래처" not in q.columns:
                st.warning("분석에 필요한 데이터가 부족합니다.")
            else:
                detail_df, monthly_sales, customer_total_monthly_all, product_monthly_all, all_months = build_analysis_cache(q, selected_end_date=edate, cutoff_day=20)
                priority_df, first_half, last_half = build_growth_priority_results(
                    monthly_sales, detail_df, all_months,
                    selected_end_month=selected_end_month,
                    selected_end_date=edate,
                    source_signature=filter_source_signature
                )

                if len(all_months) < 2:
                    st.info("분석 기간이 너무 짧습니다. (최소 2개월 필요)")
                elif priority_df.empty:
                    st.success("✅ 설정 기간 동안 매출이 상승한 업체가 없습니다.")
                else:
                    recent_month = priority_df["recent_month"].iloc[0] if "recent_month" in priority_df.columns else None
                    prev_month = priority_df["prev_month"].iloc[0] if "prev_month" in priority_df.columns else None
                    month_progress_ratio = float(priority_df["month_progress_ratio"].iloc[0]) if "month_progress_ratio" in priority_df.columns else 1.0
                    latest_dt = priority_df["latest_dt"].iloc[0] if "latest_dt" in priority_df.columns else None

                    st.info(
                        "순위 산정 방식: "
                        "① 증가금액 규모 반영, "
                        "② 최근월 증가금액/증가율 반영(약 30%), "
                        "③ 상승 추세 반영, "
                        "④ 품목 증가 확산 반영"
                    )
                    if recent_month and latest_dt is not None:
                        st.caption(
                            f"최근월({recent_month})은 선택 종료일 {pd.to_datetime(latest_dt).strftime('%Y-%m-%d')} 기준이며 "
                            f"월 진행률 약 {month_progress_ratio * 100:.1f}%를 반영했습니다."
                        )

                    top_count = max(1, int(np.ceil(len(priority_df) * 0.35)))
                    top_priority = priority_df.head(top_count).copy()

                    st.markdown("### 🎯 매출증가 추이 업체 LIST")
                    display_cols = [
                        "순위", "거래처", "AI_우선순위점수", "증가규모점수", "최근월증가점수", "추세상승점수", "품목증가점수",
                        "전체_매출액", "전반부_평균매출", "후반부_평균매출",
                        "실제증가액", "증가율(%)", "최근월매출", "최근월증가금액", "최근월증가율(%)", "분석_내역"
                    ]
                    display_cols = [c for c in display_cols if c in top_priority.columns]

                    edited_priority = clean_and_safe_display(
                        top_priority[display_cols],
                        key="growth_priority_customers_editor",
                        editable=True,
                        pinned_cols=["순위", "거래처"],
                        text_cols=["거래처", "분석_내역"],
                        disabled_cols=display_cols,
                        column_width_overrides={
                            "순위": 55,
                            "거래처": 145,
                            "AI_우선순위점수": 95,
                            "증가규모점수": 95,
                            "최근월증가점수": 95,
                            "추세상승점수": 95,
                            "품목증가점수": 95,
                            "전체_매출액": 110,
                            "전반부_평균매출": 120,
                            "후반부_평균매출": 120,
                            "실제증가액": 100,
                            "증가율(%)": 85,
                            "최근월매출": 95,
                            "최근월증가금액": 105,
                            "최근월증가율(%)": 95,
                            "분석_내역": 360,
                        },
                    )

                    if edited_priority is not None:
                        csv_priority = edited_priority.to_csv(index=False, encoding="utf-8-sig").encode("utf-8-sig")
                        st.download_button(
                            "📥 매출증가 추이 업체 LIST CSV 다운로드",
                            data=csv_priority,
                            file_name="매출증가추이_업체_LIST.csv",
                            mime="text/csv",
                        )

                    st.markdown("---")
                    st.markdown("### 🔍 업체별 상세 분석")

                    selected_customer = st.selectbox(
                        "분석할 업체를 선택하세요",
                        options=["선택하세요"] + [
                            f"{row['거래처']} (점수: {row['AI_우선순위점수']:.1f}점, 최근월증가액: {int(row['최근월증가금액']):,}원)"
                            for _, row in top_priority.iterrows()
                        ],
                        key="growth_customer_detail_select",
                    )

                    if selected_customer != "선택하세요":
                        selected_cust_name = selected_customer.split(" (점수:")[0]

                        customer_data = detail_df[detail_df["거래처"] == selected_cust_name].copy()
                        customer_total_monthly = customer_total_monthly_all[
                            customer_total_monthly_all["거래처"] == selected_cust_name
                        ].copy()
                        product_monthly = product_monthly_all[
                            product_monthly_all["거래처"] == selected_cust_name
                        ].copy()

                        if customer_data.empty:
                            st.warning("해당 업체 데이터가 없습니다.")
                        else:
                            st.markdown(f"## 📈 [{selected_cust_name}] 매출 추이 분석")
                            st.caption("전체 매출 증가 여부와 증가 기여 품목 분석")

                            pivot_prod = product_monthly.pivot_table(
                                index=["품목코드", "품목명(공식)", "품목표시"],
                                columns="월",
                                values="금액(원)",
                                aggfunc="sum",
                                fill_value=0
                            )

                            contribution_rows = []
                            for idx in pivot_prod.index:
                                prod_code, _, prod_label = idx
                                row = pivot_prod.loc[idx]

                                first_vals = [row[c] for c in first_half if c in row.index]
                                last_vals = [row[c] for c in last_half if c in row.index]

                                first_avg = float(np.mean(first_vals)) if len(first_vals) > 0 else 0.0
                                last_avg = float(np.mean(last_vals)) if len(last_vals) > 0 else 0.0
                                increase_amt = max(0.0, last_avg - first_avg)

                                monthly_vals = product_monthly[
                                    product_monthly["품목표시"] == prod_label
                                ].sort_values("월")["금액(원)"]

                                recent_month_sales = float(
                                    product_monthly[
                                        (product_monthly["품목표시"] == prod_label) &
                                        (product_monthly["월"].astype(str) == str(recent_month))
                                    ]["금액(원)"].sum()
                                ) if recent_month else 0.0

                                prev_month_sales = float(
                                    product_monthly[
                                        (product_monthly["품목표시"] == prod_label) &
                                        (product_monthly["월"].astype(str) == str(prev_month))
                                    ]["금액(원)"].sum()
                                ) if prev_month else 0.0

                                recent_month_full = recent_month_sales / month_progress_ratio if month_progress_ratio > 0 else recent_month_sales
                                recent_month_increase = max(0.0, recent_month_full - prev_month_sales)
                                recent_month_increase_rate = (
                                    ((recent_month_full - prev_month_sales) / prev_month_sales) * 100.0
                                    if prev_month_sales > 0 else (100.0 if recent_month_full > 0 else 0.0)
                                )

                                total_sales = float(row.sum())

                                contribution_rows.append({
                                    "품목코드": str(prod_code),
                                    "품목표시": str(prod_label),
                                    "전반부_평균": int(round(first_avg, 0)),
                                    "후반부_평균": int(round(last_avg, 0)),
                                    "증가액": int(round(increase_amt, 0)),
                                    "변화액": int(round(last_avg - first_avg, 0)),
                                    "증가율(%)": round(((last_avg - first_avg) / first_avg) * 100, 1) if first_avg > 0 else 0.0,
                                    "최근월매출": int(round(recent_month_sales, 0)),
                                    "최근월증가금액": int(round(recent_month_increase, 0)),
                                    "최근월증가율(%)": round(recent_month_increase_rate, 1),
                                    "총매출": int(round(total_sales, 0)),
                                    "CV": round(calc_cv(monthly_vals), 3),
                                })

                            contribution_df = pd.DataFrame(contribution_rows)
                            if not contribution_df.empty:
                                contribution_df = contribution_df.sort_values(
                                    ["최근월증가금액", "증가액", "증가율(%)"],
                                    ascending=[False, False, False]
                                ).reset_index(drop=True)

                            st.markdown("### 📋 품목별 변화율 상세")
                            detail_cols = [
                                "품목코드", "전반부_평균", "후반부_평균",
                                "증가액", "변화액", "증가율(%)",
                                "최근월매출", "최근월증가금액", "최근월증가율(%)",
                                "총매출", "CV"
                            ]
                            detail_cols = [c for c in detail_cols if c in contribution_df.columns]
                            clean_and_safe_display(
                                contribution_df[detail_cols] if not contribution_df.empty else pd.DataFrame(columns=detail_cols),
                                pinned_cols=["품목코드"],
                                text_cols=["품목코드"],
                                column_width_overrides={
                                    "품목코드": 145,
                                    "전반부_평균": 95,
                                    "후반부_평균": 95,
                                    "증가액": 90,
                                    "변화액": 90,
                                    "증가율(%)": 85,
                                    "최근월매출": 95,
                                    "최근월증가금액": 105,
                                    "최근월증가율(%)": 95,
                                    "총매출": 95,
                                    "CV": 70,
                                }
                            )

                            st.markdown("---")
                            st.markdown("### 📈 매출 및 품목별 변동 추이")

                            fig_total = go.Figure()
                            fig_total.add_trace(go.Scatter(
                                x=customer_total_monthly["날짜축"],
                                y=customer_total_monthly["금액(원)"],
                                mode="lines+markers+text",
                                name="월별 총매출",
                                line=dict(color="#1f77b4", width=3),
                                marker=dict(size=8),
                                text=[sales_to_manwon_label(v) for v in customer_total_monthly["금액(원)"]],
                                textposition="top center",
                                textfont=dict(size=10, color="#1f77b4"),
                                hovertemplate="월: %{x|%Y-%m}<br>매출: %{y:,.0f}원<br>만원단위: %{text}<extra></extra>",
                            ))

                            if len(customer_total_monthly) >= 2:
                                x_num = np.arange(len(customer_total_monthly))
                                y_num = customer_total_monthly["금액(원)"].values.astype(float)
                                coef = np.polyfit(x_num, y_num, 1)
                                trend = coef[0] * x_num + coef[1]
                                fig_total.add_trace(go.Scatter(
                                    x=customer_total_monthly["날짜축"],
                                    y=trend,
                                    mode="lines",
                                    name="추세선",
                                    line=dict(color="red", dash="dash", width=2),
                                    hoverinfo="skip",
                                ))

                            fig_total = apply_mobile_friendly_line_layout(
                                fig_total,
                                customer_total_monthly["날짜축"],
                                y_title="매출액(원)",
                                height=430
                            )
                            fig_total.update_layout(title="1️⃣ 업체 전체 월별 매출 추이")
                            render_plotly_chart(fig_total, use_container_width=True, key=f"tab4b_total_{selected_cust_name}")

                            top_contrib = contribution_df.head(12).copy()
                            if not top_contrib.empty:
                                fig_contrib = go.Figure()
                                fig_contrib.add_trace(go.Bar(
                                    x=top_contrib["품목표시"],
                                    y=top_contrib["증가액"],
                                    marker_color=[
                                        "#2ca02c" if v > 0 else "#d62728"
                                        for v in top_contrib["증가액"]
                                    ],
                                    text=[f"{v:,}" for v in top_contrib["증가액"]],
                                    textposition="outside",
                                    name="증가액",
                                    hovertemplate="품목: %{x}<br>증가액: %{y:,.0f}원<extra></extra>",
                                ))
                                fig_contrib.update_layout(
                                    title="2️⃣ 품목별 매출 증가 기여도 (증가 큰 순)",
                                    height=450,
                                    yaxis_tickformat=",",
                                    xaxis_title="품목",
                                    yaxis_title="증가액(원)",
                                    margin=dict(l=20, r=45, t=35, b=120),
                                    xaxis=dict(automargin=True),
                                    yaxis=dict(automargin=True)
                                )
                                render_plotly_chart(fig_contrib, use_container_width=True, key=f"tab4b_contrib_{selected_cust_name}")

                            top_products = contribution_df.head(5)["품목표시"].astype(str).tolist() if not contribution_df.empty else []
                            top_product_monthly = product_monthly[
                                product_monthly["품목표시"].astype(str).isin(top_products)
                            ].copy() if len(top_products) > 0 else pd.DataFrame()

                            if not top_product_monthly.empty:
                                fig_products = go.Figure()
                                pos_map = make_text_position_map(top_products)

                                for prod_label in top_products:
                                    sub = top_product_monthly[
                                        top_product_monthly["품목표시"] == prod_label
                                    ].sort_values("날짜축").copy()

                                    if sub.empty:
                                        continue

                                    fig_products.add_trace(go.Scatter(
                                        x=sub["날짜축"],
                                        y=sub["금액(원)"],
                                        mode="lines+markers+text",
                                        name=prod_label,
                                        line=dict(width=3),
                                        marker=dict(size=8),
                                        text=sub["만원라벨"],
                                        textposition=pos_map.get(prod_label, "top center"),
                                        textfont=dict(size=9),
                                        cliponaxis=False,
                                        hovertemplate=f"품목: {prod_label}<br>월: %{{x|%Y-%m}}<br>매출: %{{y:,.0f}}원<br>만원단위: %{{text}}<extra></extra>",
                                    ))

                                fig_products = apply_mobile_friendly_line_layout(
                                    fig_products,
                                    top_product_monthly["날짜축"],
                                    y_title="매출액(원)",
                                    height=460
                                )
                                fig_products.update_layout(
                                    title="3️⃣ 증가 주도 품목 월별 매출 추이 (Top 5)",
                                    legend=dict(
                                        orientation="h",
                                        yanchor="bottom",
                                        y=-0.35,
                                        x=0,
                                        xanchor="left"
                                    )
                                )
                                render_plotly_chart(fig_products, use_container_width=True, key=f"tab4b_products_{selected_cust_name}")
                                st.caption("※ 각 포인트 값은 만원 단위입니다. 예: 4,500 = 4천5백만원")

                            if not contribution_df.empty:
                                comp_df = contribution_df.head(12).copy()
                                fig_bar = go.Figure()
                                fig_bar.add_trace(go.Bar(
                                    x=comp_df["품목표시"],
                                    y=comp_df["전반부_평균"],
                                    name="전반부 평균",
                                    marker_color="#3498db",
                                    text=[f"{v:,.0f}" for v in comp_df["전반부_평균"]],
                                    textposition="outside"
                                ))
                                fig_bar.add_trace(go.Bar(
                                    x=comp_df["품목표시"],
                                    y=comp_df["후반부_평균"],
                                    name="후반부 평균",
                                    marker_color="#2ca02c",
                                    text=[f"{v:,.0f}" for v in comp_df["후반부_평균"]],
                                    textposition="outside"
                                ))
                                fig_bar.update_layout(
                                    title="4️⃣ 품목별 전반부 vs 후반부 평균 매출 비교",
                                    barmode="group",
                                    height=500,
                                    yaxis_tickformat=",",
                                    xaxis_title="품목",
                                    yaxis_title="매출액(원)",
                                    margin=dict(l=20, r=45, t=35, b=120),
                                    xaxis=dict(automargin=True),
                                    yaxis=dict(automargin=True)
                                )
                                render_plotly_chart(fig_bar, use_container_width=True, key=f"tab4b_compare_{selected_cust_name}")

if active_main_tab == "📊 거래처별 매출 분석":
    if lazy_tabs_enabled and lazy_active_tab != "📊 거래처별 매출 분석":
        st.caption("고속 모드에서 이 탭은 선택 시 계산합니다.")
    else:
            st.subheader("📊 거래처별 매출 분석")
            st.caption("기존 매출하락/품목감소 분석에는 영향 없이 별도 탭으로 분리된 거래처 분석입니다.")

            if not filters_ready:
                st.info(filter_wait_message)
            elif q.empty:
                st.warning("조건에 맞는 데이터가 없습니다.")
            else:
                pack = build_customer_sales_analysis(q, selected_end_month=selected_end_month)
                customer_summary = pack["customer_summary"]
                customer_monthly = pack["customer_monthly"]
                customer_item_summary = pack["customer_item_summary"]
                customer_item_monthly = pack["customer_item_monthly"]
                all_months = pack["all_months"]

                if customer_summary.empty:
                    st.info("거래처 분석 데이터가 없습니다.")
                else:
                    st.markdown("### 1) 매출분석 자료")
                    show_summary = customer_summary.copy()
                    if "최근일자" in show_summary.columns:
                        show_summary["최근일자"] = pd.to_datetime(show_summary["최근일자"], errors="coerce").dt.strftime("%Y-%m-%d")

                    summary_cols = [
                        "거래처", "AI_평가점수", "진행현황", "전체_매출액",
                        "전반부_평균매출", "후반부_평균매출", "평균증감액",
                        "실제감소액", "하락률(%)", "전반부_품목수", "후반부_품목수",
                        "품목감소확산도", "총판매량", "품목수", "최근일자", "분석_내역", "AI분석"
                    ]
                    summary_cols = [c for c in summary_cols if c in show_summary.columns]

                    clean_and_safe_display(
                        show_summary[summary_cols].sort_values(
                            ["AI_평가점수", "전체_매출액", "거래처"],
                            ascending=[False, False, True]
                        ),
                        pinned_cols=["거래처"],
                        text_cols=["거래처", "진행현황", "최근일자", "분석_내역", "AI분석"],
                        column_width_overrides={
                            "거래처": 145,
                            "AI_평가점수": 85,
                            "진행현황": 85,
                            "전체_매출액": 110,
                            "전반부_평균매출": 120,
                            "후반부_평균매출": 120,
                            "평균증감액": 100,
                            "실제감소액": 100,
                            "하락률(%)": 85,
                            "전반부_품목수": 85,
                            "후반부_품목수": 85,
                            "품목감소확산도": 95,
                            "총판매량": 95,
                            "품목수": 70,
                            "최근일자": 95,
                            "분석_내역": 330,
                            "AI분석": 360,
                        }
                    )

                    customer_options = customer_summary["거래처"].dropna().astype(str).tolist()

                    if customer_options:
                        selected_customer = st.selectbox(
                            "분석할 업체를 선택하세요",
                            options=customer_options,
                            key="customer_sales_analysis_select_v2"
                        )

                        st.markdown("### 2) 업체별 상세 분석")
                        st.markdown("#### 업체 전체 월별 매출 추이")

                        cust_month = customer_monthly[customer_monthly["거래처"] == selected_customer].copy()
                        if not cust_month.empty:
                            month_axis = build_month_axis_frame(all_months if all_months else cust_month["월"].tolist())
                            series = align_monthly_series(month_axis, cust_month[["월", "매출액"]], "매출액")

                            fig = go.Figure()
                            fig.add_trace(go.Scatter(
                                x=series["날짜축"],
                                y=series["매출액"],
                                mode="lines+markers+text",
                                name="월매출",
                                line=dict(color="#1f77b4", width=3),
                                marker=dict(size=8),
                                text=[sales_to_manwon_label(v) for v in series["매출액"]],
                                textposition="top center",
                                textfont=dict(size=10, color="#1f77b4"),
                                hovertemplate="월: %{x|%Y-%m}<br>매출: %{y:,.0f}원<br>만원단위: %{text}<extra></extra>",
                            ))

                            if len(series) >= 2:
                                x_num = np.arange(len(series))
                                y_num = pd.to_numeric(series["매출액"], errors="coerce").fillna(0).values.astype(float)
                                coef = np.polyfit(x_num, y_num, 1)
                                trend = coef[0] * x_num + coef[1]
                                fig.add_trace(go.Scatter(
                                    x=series["날짜축"],
                                    y=trend,
                                    mode="lines",
                                    name="추세선",
                                    line=dict(color="red", dash="dash", width=2),
                                    hoverinfo="skip",
                                ))

                            fig = apply_mobile_friendly_line_layout(
                                fig,
                                series["날짜축"],
                                y_title="매출액(원)",
                                height=430
                            )
                            fig.update_layout(title="업체 전체 월별 매출 추이")
                            render_plotly_chart(fig, use_container_width=True, key=f"tab5_total_{selected_customer}")
                        else:
                            st.info("해당 업체의 월별 매출 데이터가 없습니다.")

                        st.markdown("#### 품목별 변화율 상세 (총매출순)")
                        item_detail = customer_item_summary[customer_item_summary["거래처"] == selected_customer].copy()

                        if not item_detail.empty:
                            show_cols = [
                                c for c in [
                                    "품목표시", "총매출액", "총판매량",
                                    "전반부_평균매출", "후반부_평균매출", "평균증감액",
                                    "최근단가일자", "최근단가", "최근월매출", "변화율(%)", "가로폭이력"
                                ] if c in item_detail.columns
                            ]
                            show_df = item_detail[show_cols].sort_values(["총매출액", "품목표시"], ascending=[False, True]).reset_index(drop=True)
                            # 최근단가 왼쪽 = 최근단가일자, 오른쪽 = 레퍼런스단가 (견적 레퍼런스 탭과 동일 기준)
                            show_df = attach_reference_price_to_item_detail(
                                show_df,
                                rate_map=item_rate_map,
                                default_rule_date=pd.Timestamp("2026-04-15"),
                            )

                            clean_and_safe_display(
                                show_df,
                                pinned_cols=["품목표시"],
                                text_cols=["품목표시", "가로폭이력", "최근단가일자"],
                                column_width_overrides={
                                    "품목표시": 180,
                                    "총매출액": 95,
                                    "총판매량": 95,
                                    "전반부_평균매출": 120,
                                    "후반부_평균매출": 120,
                                    "평균증감액": 100,
                                    "최근단가일자": 95,
                                    "최근단가": 85,
                                    "레퍼런스단가": 95,
                                    "최근월매출": 95,
                                    "변화율(%)": 85,
                                    "가로폭이력": 220,
                                }
                            )
                            st.caption("최근단가일자 = 최근단가가 적용된 마지막 출고일 · 레퍼런스단가 = 최근단가일자가 인상기준일(2026-04-15) 이전이면 품목현황 인상률을 반영한 단가(최근단가 × (1 + 인상률)), 이후면 최근단가와 동일 — [견적 레퍼런스] 탭과 동일 기준")

                            top7 = show_df.head(7).copy()

                            if not top7.empty:
                                st.markdown("#### 매출 주도 상위 품목 월별 매출 추이 (Top 7)")
                                top_items = top7["품목표시"].astype(str).tolist()

                                top_month = customer_item_monthly[
                                    (customer_item_monthly["거래처"] == selected_customer) &
                                    (customer_item_monthly["품목표시"].astype(str).isin(top_items))
                                ].copy()

                                if not top_month.empty:
                                    month_axis = build_month_axis_frame(all_months)
                                    fig_top = go.Figure()

                                    for item_name in top_items:
                                        sub = top_month[top_month["품목표시"].astype(str) == str(item_name)].copy()
                                        aligned = align_monthly_series(month_axis, sub[["월", "매출액"]], "매출액")
                                        fig_top.add_trace(go.Scatter(
                                            x=aligned["날짜축"],
                                            y=aligned["매출액"],
                                            mode="lines+markers+text",
                                            name=item_name,
                                            text=[sales_to_manwon_label(v) if pd.notna(v) and v != 0 else "" for v in aligned["매출액"]],
                                            textposition="top center",
                                            textfont=dict(size=9),
                                            cliponaxis=False,
                                            hovertemplate=f"품목: {item_name}<br>월: %{{x|%Y-%m}}<br>매출: %{{y:,.0f}}원<extra></extra>"
                                        ))

                                    fig_top = apply_mobile_friendly_line_layout(
                                        fig_top,
                                        month_axis["날짜축"],
                                        y_title="매출액(원)",
                                        height=460
                                    )
                                    fig_top.update_layout(
                                        title="매출 주도 상위 품목 월별 매출 추이 (Top 7)",
                                        hovermode="x unified",
                                        legend=dict(
                                            orientation="h",
                                            yanchor="bottom",
                                            y=-0.32,
                                            x=0,
                                            xanchor="left"
                                        )
                                    )
                                    render_plotly_chart(fig_top, use_container_width=True)

                            product_options = show_df["품목표시"].dropna().astype(str).tolist()
                            if product_options:
                                selected_product = st.selectbox(
                                    "원자료를 확인할 품목을 선택하세요",
                                    options=product_options,
                                    key="customer_item_raw_select_v2"
                                )

                                raw_cols = [c for c in [
                                    "날짜", "거래처", "품목코드", "품목명(공식)", "품목표시",
                                    "점착제코드", "가로폭(mm)", "수량(M2)", "단가(원/M2)", "금액(원)", "비고"
                                ] if c in q.columns]

                                raw_df = q.copy()
                                raw_df = safe_make_product_label(raw_df)

                                if "거래처" in raw_df.columns:
                                    raw_df = raw_df[raw_df["거래처"].astype(str).str.strip() == str(selected_customer).strip()]
                                if "품목표시" in raw_df.columns:
                                    raw_df = raw_df[raw_df["품목표시"].astype(str).str.strip() == str(selected_product).strip()]

                                selected_item_month = customer_item_monthly[
                                    (customer_item_monthly["거래처"].astype(str).str.strip() == str(selected_customer).strip()) &
                                    (customer_item_monthly["품목표시"].astype(str).str.strip() == str(selected_product).strip())
                                ].copy()

                                st.markdown("#### 선택 품목 월별 매출 그래프")
                                if not selected_item_month.empty:
                                    month_axis_single = build_month_axis_frame(all_months if all_months else selected_item_month["월"].tolist())
                                    single_sales = align_monthly_series(month_axis_single, selected_item_month[["월", "매출액"]], "매출액")
                                    single_qty = align_monthly_series(month_axis_single, selected_item_month[["월", "판매량"]], "판매량")

                                    fig_single = go.Figure()

                                    fig_single.add_trace(go.Bar(
                                        x=single_qty["날짜축"],
                                        y=single_qty["판매량"],
                                        name="월출고 수량(M2)",
                                        marker_color="rgba(54, 162, 235, 0.58)",
                                        text=[f"{v:,.1f}" if pd.notna(v) and v != 0 else "" for v in single_qty["판매량"]],
                                        textposition="outside",
                                        yaxis="y2",
                                        hovertemplate="월: %{x|%Y-%m}<br>출고량: %{y:,.1f} M2<extra></extra>",
                                    ))

                                    fig_single.add_trace(go.Scatter(
                                        x=single_sales["날짜축"],
                                        y=single_sales["매출액"],
                                        mode="lines+markers+text",
                                        name=selected_product,
                                        line=dict(color="#e74c3c", width=3),
                                        marker=dict(size=8),
                                        text=[sales_to_manwon_label(v) if pd.notna(v) and v != 0 else "" for v in single_sales["매출액"]],
                                        textposition="top center",
                                        textfont=dict(size=9),
                                        cliponaxis=False,
                                        hovertemplate="월: %{x|%Y-%m}<br>매출: %{y:,.0f}원<extra></extra>",
                                    ))

                                    fig_single.update_layout(
                                        title=f"{selected_product} 월별 매출 / 출고량 추이",
                                        height=430,
                                        hovermode="x unified",
                                        margin=dict(l=20, r=55, t=40, b=90),
                                        yaxis=dict(
                                            title="매출액(원)",
                                            tickformat=",",
                                            automargin=True
                                        ),
                                        yaxis2=dict(
                                            title="출고량(M2)",
                                            overlaying="y",
                                            side="right",
                                            tickformat=",.1f",
                                            automargin=True,
                                            showgrid=False
                                        ),
                                        legend=dict(
                                            orientation="h",
                                            yanchor="bottom",
                                            y=1.02,
                                            xanchor="right",
                                            x=1
                                        ),
                                    )
                                    fig_single = add_year_month_axis(fig_single, month_axis_single["날짜축"])
                                    render_plotly_chart(fig_single, use_container_width=True)
                                else:
                                    st.info("선택 품목의 월별 매출 그래프를 생성할 데이터가 없습니다.")

                                # ── [추가] 선택 품목 제조원가 카드 (현재 판매단가 적정성 확인) ──
                                _svc_code = str(selected_product).split("|", 1)[0].strip()
                                _svc_cost_df = (
                                    cost_lookup[cost_lookup["품목코드"].astype(str).str.strip() == _svc_code].copy()
                                    if (cost_lookup is not None and not cost_lookup.empty and "품목코드" in cost_lookup.columns)
                                    else pd.DataFrame()
                                )
                                _svc_cost_info = _svc_cost_df.iloc[0] if not _svc_cost_df.empty else pd.Series(dtype=object)
                                st.markdown("#### 제조원가 카드 (BOM_제조원가 연동)")
                                render_product_cost_card(
                                    _svc_code,
                                    _svc_cost_info,
                                    caption="선택한 품목코드의 제조원가 — [견적 레퍼런스] 탭의 원가 카드와 동일한 데이터를 표시합니다. 현재 판매단가가 적정한지 확인하는 용도입니다.",
                                )

                                # ── [추가] 선택 품목 수익성 ([품목별 수익성] 탭 연계) ──
                                st.markdown("#### 선택 품목 수익성 ([품목별 수익성] 탭 연계)")
                                st.caption("공헌이익률 = (레퍼런스단가 − 제조원가Ⅰ) ÷ 제조원가Ⅰ, 영업이익률 = (레퍼런스단가 − 제조원가Ⅱ) ÷ 제조원가Ⅱ · 레퍼런스단가는 [견적 레퍼런스] 기준(기준일 2026-04-15 + 품목현황 인상률, 최근 이력이 기준일 이전인 거래처만 보정)을 적용합니다.")
                                _svc_profit = build_item_profitability_review_frame(
                                    q,
                                    cost_lookup,
                                    selected_product,
                                    customer=selected_customer,
                                    rate_map=item_rate_map,
                                    default_rule_date=pd.Timestamp("2026-04-15"),
                                )
                                if _svc_profit.empty:
                                    st.info("선택 품목·거래처의 수익성 데이터(제조원가 포함)가 없습니다.")
                                else:
                                    clean_and_safe_display(
                                        _svc_profit,
                                        pinned_cols=["거래처"],
                                        text_cols=["거래처", "최근 날짜"],
                                        height=None,
                                        column_width_overrides={
                                            "거래처": 190,
                                            "최근 날짜": 92,
                                            "레퍼런스단가": 88,
                                            "제조원가Ⅰ": 82,
                                            "공헌이익률": 82,
                                            "제조원가Ⅱ": 82,
                                            "영업이익률": 82,
                                            "출고횟수": 72,
                                            "월평균 출고량": 96,
                                            "월평균 매출": 108,
                                            "총수량(M2)": 96,
                                            "총매출": 108,
                                            "예상영업이익": 112,
                                        },
                                    )

                                # ── [추가] 선택 품목 전체 거래처 출고 이력 (견적 레퍼런스 탭 6) 연계, 거래처 필터 미적용) ──
                                st.markdown("#### 거래처별 출고 이력 — 선택 품목 전체 거래처 ([견적 레퍼런스] 탭과 동일)")
                                st.caption("선택한 품목을 출고한 모든 거래처의 최근단가·레퍼런스단가·출고량·매출을 보여줍니다. 사이드바 '거래처' 필터와 무관하게 전체 거래처를 대상으로 하며, 담당부서·담당자·기간 필터만 적용됩니다.")
                                _svc_need_cols = list(dict.fromkeys(c for c in [
                                    "날짜", dept_col, manager_col, "거래처", "품목코드", "품목명(공식)", "점착제코드", "점착제명",
                                    "재단구분", "기준폭", "가로폭(mm)", "수량(M2)", "단가(원/M2)", "금액(원)", "담당자",
                                ] if c and c in rec.columns))
                                _svc_scope_src = rec[_svc_need_cols].copy() if _svc_need_cols else pd.DataFrame()
                                if not _svc_scope_src.empty and "품목코드" in _svc_scope_src.columns:
                                    _svc_scope_src = _svc_scope_src[_svc_scope_src["품목코드"].astype(str).str.strip() == _svc_code].copy()
                                _svc_all_src = apply_filters(
                                    _svc_scope_src,
                                    dept_col=dept_col,
                                    manager_col=manager_col,
                                    sel_dept=sel_dept,
                                    sel_manager=sel_manager,
                                    start_ts=start_ts,
                                    end_ts=end_ts,
                                )
                                if not _svc_all_src.empty and "단가(원/M2)" in _svc_all_src.columns:
                                    _svc_all_src = _svc_all_src[_svc_all_src["단가(원/M2)"].notna() & (_svc_all_src["단가(원/M2)"] > 0)]
                                for _svc_col in ["품목코드", "품목명(공식)"]:
                                    if _svc_col in _svc_all_src.columns:
                                        _svc_all_src = _svc_all_src[~_svc_all_src[_svc_col].astype(str).str.contains("샘플", case=False, na=False)]
                                _svc_cust_df = build_customer_history_table(_svc_all_src)
                                _svc_rule_date = pd.Timestamp("2026-04-15")
                                _svc_rate_hit = lookup_item_increase_rate(_svc_code, item_rate_map)
                                if not _svc_cust_df.empty and "최근날짜" in _svc_cust_df.columns and "최근단가" in _svc_cust_df.columns:
                                    _svc_rule_df = build_default_quote_price_rules(default_date=_svc_rule_date, target_product_code=_svc_code)
                                    if _svc_rate_hit is not None:
                                        _svc_rule_df["인상률(%)"] = float(_svc_rate_hit["rate"])
                                    _svc_adj = apply_quote_price_adjustments(
                                        _svc_cust_df,
                                        rules_df=_svc_rule_df,
                                        default_date=_svc_rule_date,
                                        target_product_code=_svc_code,
                                    )
                                    for _svc_c in ["단가인상기준일", "적용인상률(%)", "레퍼런스단가"]:
                                        _svc_cust_df[_svc_c] = _svc_adj[_svc_c].values
                                    _svc_base_cols = [c for c in _svc_cust_df.columns if c not in ("최근단가", "단가인상기준일", "적용인상률(%)", "레퍼런스단가")]
                                    _svc_pos = (_svc_base_cols.index("최근날짜") + 1) if "최근날짜" in _svc_base_cols else len(_svc_base_cols)
                                    _svc_cust_df = _svc_cust_df[_svc_base_cols[:_svc_pos] + ["단가인상기준일", "적용인상률(%)", "레퍼런스단가", "최근단가"] + _svc_base_cols[_svc_pos:]]
                                if _svc_cust_df.empty:
                                    st.info(f"'{_svc_code}' 품목의 출고 이력이 현재 필터(기간·담당부서·담당자)에 없습니다.")
                                else:
                                    _svc_n_cust = _svc_cust_df["거래처"].nunique() if "거래처" in _svc_cust_df.columns else 0
                                    if start_ts is not None and end_ts is not None:
                                        _svc_period_txt = f"{start_ts.strftime('%Y-%m-%d')} ~ {end_ts.strftime('%Y-%m-%d')}"
                                    else:
                                        _svc_period_txt = "적용된 필터 기간"
                                    st.caption(f"적용 기간: {_svc_period_txt} · 거래처 {_svc_n_cust}개 · {len(_svc_cust_df):,}행")
                                    if _svc_rate_hit is not None:
                                        st.caption(f"💹 단가 인상 반영: 기준일 2026-04-15 · 품목현황 인상률 {float(_svc_rate_hit['rate']):,.2f}% — 최근날짜가 기준일 이전인 거래처만 레퍼런스단가에 반영됩니다. (견적 레퍼런스 탭과 동일 기준)")
                                    else:
                                        st.caption("ℹ️ 품목현황 시트에서 이 품목의 인상률을 찾지 못해 적용인상률 0.00% (레퍼런스단가 = 최근단가)로 표시합니다.")
                                    _svc_tot_qty = pd.to_numeric(_svc_cust_df.get("총량_M2"), errors="coerce").sum() if "총량_M2" in _svc_cust_df.columns else np.nan
                                    _svc_tot_amt = pd.to_numeric(_svc_cust_df.get("매출액"), errors="coerce").sum() if "매출액" in _svc_cust_df.columns else np.nan
                                    _svc_wavg = (_svc_tot_amt / _svc_tot_qty) if (pd.notna(_svc_tot_qty) and pd.notna(_svc_tot_amt) and _svc_tot_qty > 0) else np.nan
                                    _svc_mc = st.columns(4)
                                    _svc_mc[0].metric("전체 거래처 수", f"{int(_svc_n_cust):,}")
                                    _svc_mc[1].metric("총 출고량(㎡)", f"{0 if pd.isna(_svc_tot_qty) else _svc_tot_qty:,.1f}")
                                    _svc_mc[2].metric("총 매출액", f"{0 if pd.isna(_svc_tot_amt) else int(round(_svc_tot_amt)):,}원")
                                    _svc_mc[3].metric("가중평균단가(원/㎡)", "" if pd.isna(_svc_wavg) else f"{_svc_wavg:,.1f}")
                                    _svc_cust_df = _svc_cust_df.rename(columns={
                                        "단가인상기준일": "인상기준일",
                                        "적용인상률(%)": "인상률(%)",
                                    })
                                    clean_and_safe_display(
                                        _svc_cust_df,
                                        pinned_cols=["거래처", "품목코드"],
                                        text_cols=["거래처", "품목코드", "점착제코드", "점착제명", "재단구분", "기준폭이력", "가로폭이력", "최근날짜", "인상기준일", "담당자"],
                                        height=calc_table_height(_svc_cust_df, max_rows=14),
                                        column_width_overrides={
                                            "거래처": 170,
                                            "품목코드": 145,
                                            "점착제코드": 74,
                                            "점착제명": 52,
                                            "재단구분": 62,
                                            "기준폭이력": 52,
                                            "가로폭이력": 150,
                                            "최근날짜": 72,
                                            "인상기준일": 70,
                                            "인상률(%)": 58,
                                            "레퍼런스단가": 68,
                                            "최근단가": 54,
                                            "출고횟수": 46,
                                            "월평균_출고량": 66,
                                            "월평균_매출": 70,
                                            "총량_M2": 78,
                                            "매출액": 88,
                                            "담당자": 54,
                                        },
                                        center_cols=["점착제코드", "재단구분", "기준폭이력"],
                                    )

                                st.markdown("#### 선택 품목 원자료")
                                if raw_df.empty:
                                    st.info("선택한 품목의 원자료가 없습니다.")
                                else:
                                    if "날짜" in raw_df.columns:
                                        raw_df = raw_df.sort_values("날짜", ascending=False)
                                    clean_and_safe_display(
                                        raw_df[raw_cols],
                                        pinned_cols=["날짜", "거래처", "품목코드"],
                                        text_cols=["날짜", "거래처", "품목코드", "품목명(공식)", "품목표시", "점착제코드", "비고"],
                                        column_width_overrides={
                                            "날짜": 95,
                                            "거래처": 145,
                                            "품목코드": 145,
                                            "품목명(공식)": 180,
                                            "품목표시": 180,
                                            "점착제코드": 80,
                                            "가로폭(mm)": 80,
                                            "수량(M2)": 90,
                                            "단가(원/M2)": 85,
                                            "금액(원)": 95,
                                            "비고": 220,
                                        }
                                    )
                        else:
                            st.info("해당 업체의 품목별 분석 데이터가 없습니다.")

if active_main_tab == "📊 거래처통합분석":
    if lazy_tabs_enabled and lazy_active_tab != "📊 거래처통합분석":
        st.caption("고속 모드에서 이 탭은 선택 시 계산합니다.")
    else:
            st.subheader("📊 거래처통합분석")
            st.caption("TAB5와 동일한 형식의 별도 통합 분석 탭입니다. 여러 거래처 선택 시 선택된 거래처의 합산 데이터를 상세분석으로 표시합니다.")

            if not filters_ready:
                st.info(filter_wait_message)
            elif q.empty:
                st.warning("조건에 맞는 데이터가 없습니다.")
            else:
                integrated_pack = build_customer_integrated_analysis(q, tuple(sel_cust), selected_end_month=selected_end_month)
                integrated_summary = integrated_pack["integrated_summary"]
                integrated_monthly = integrated_pack["integrated_monthly"]
                integrated_item_summary = integrated_pack["integrated_item_summary"]
                integrated_item_monthly = integrated_pack["integrated_item_monthly"]
                integrated_raw_df = integrated_pack["raw_df"]
                all_months = integrated_pack["all_months"]
                group_name = integrated_pack["group_name"]
                selected_customers_used = integrated_pack["selected_customers"]

                if integrated_summary.empty:
                    st.info("통합 분석 데이터가 없습니다.")
                else:
                    if selected_customers_used and len(selected_customers_used) >= 2:
                        st.info(f"선택 거래처 {len(selected_customers_used)}개 합산 분석: {', '.join(selected_customers_used[:10])}" + (" ..." if len(selected_customers_used) > 10 else ""))
                    elif selected_customers_used and len(selected_customers_used) == 1:
                        st.info(f"선택 거래처 단일 분석: {selected_customers_used[0]}")
                    else:
                        st.info("거래처 필터 미선택 상태이므로 현재 조건의 전체 거래처 합산 기준으로 분석합니다.")

                    st.markdown("### 1) 매출분석 자료")
                    show_summary = integrated_summary.copy()
                    if "최근일자" in show_summary.columns:
                        show_summary["최근일자"] = pd.to_datetime(show_summary["최근일자"], errors="coerce").dt.strftime("%Y-%m-%d")

                    summary_cols = [
                        "분석대상", "선택거래처수", "AI_평가점수", "진행현황", "전체_매출액",
                        "전반부_평균매출", "후반부_평균매출", "평균증감액",
                        "실제감소액", "하락률(%)", "전반부_품목수", "후반부_품목수",
                        "품목감소확산도", "총판매량", "품목수", "최근일자", "분석_내역", "AI분석"
                    ]
                    summary_cols = [c for c in summary_cols if c in show_summary.columns]

                    clean_and_safe_display(
                        show_summary[summary_cols],
                        pinned_cols=["분석대상"],
                        text_cols=["분석대상", "진행현황", "최근일자", "분석_내역", "AI분석"],
                        column_width_overrides={
                            "분석대상": 170,
                            "선택거래처수": 85,
                            "AI_평가점수": 85,
                            "진행현황": 85,
                            "전체_매출액": 110,
                            "전반부_평균매출": 120,
                            "후반부_평균매출": 120,
                            "평균증감액": 100,
                            "실제감소액": 100,
                            "하락률(%)": 85,
                            "전반부_품목수": 85,
                            "후반부_품목수": 85,
                            "품목감소확산도": 95,
                            "총판매량": 95,
                            "품목수": 70,
                            "최근일자": 95,
                            "분석_내역": 330,
                            "AI분석": 360,
                        }
                    )

                    st.markdown("### 2) 업체별 상세 분석")
                    st.markdown("#### 업체 전체 월별 매출 추이")

                    if not integrated_monthly.empty:
                        month_axis = build_month_axis_frame(all_months if all_months else integrated_monthly["월"].tolist())
                        series = align_monthly_series(month_axis, integrated_monthly[["월", "매출액"]], "매출액")

                        fig = go.Figure()
                        fig.add_trace(go.Scatter(
                            x=series["날짜축"],
                            y=series["매출액"],
                            mode="lines+markers+text",
                            name="월매출",
                            line=dict(color="#1f77b4", width=3),
                            marker=dict(size=8),
                            text=[sales_to_manwon_label(v) for v in series["매출액"]],
                            textposition="top center",
                            textfont=dict(size=10, color="#1f77b4"),
                            hovertemplate="월: %{x|%Y-%m}<br>매출: %{y:,.0f}원<br>만원단위: %{text}<extra></extra>",
                        ))

                        if len(series) >= 2:
                            x_num = np.arange(len(series))
                            y_num = pd.to_numeric(series["매출액"], errors="coerce").fillna(0).values.astype(float)
                            coef = np.polyfit(x_num, y_num, 1)
                            trend = coef[0] * x_num + coef[1]
                            fig.add_trace(go.Scatter(
                                x=series["날짜축"],
                                y=trend,
                                mode="lines",
                                name="추세선",
                                line=dict(color="red", dash="dash", width=2),
                                hoverinfo="skip",
                            ))

                        fig = apply_mobile_friendly_line_layout(
                            fig,
                            series["날짜축"],
                            y_title="매출액(원)",
                            height=430
                        )
                        fig.update_layout(title=f"{group_name} 월별 매출 추이")
                        render_plotly_chart(fig, use_container_width=True, key=f"tab5b_total_{group_name}")
                    else:
                        st.info("월별 매출 데이터가 없습니다.")

                    st.markdown("#### 품목별 변화율 상세 (총매출순)")
                    item_detail = integrated_item_summary.copy()

                    if not item_detail.empty:
                        show_cols = [
                            c for c in [
                                "품목표시", "총매출액", "총판매량",
                                "전반부_평균매출", "후반부_평균매출", "평균증감액",
                                "최근단가일자", "최근단가", "최근월매출", "변화율(%)", "가로폭이력"
                            ] if c in item_detail.columns
                        ]
                        show_df = item_detail[show_cols].sort_values(["총매출액", "품목표시"], ascending=[False, True]).reset_index(drop=True)
                        # 최근단가 왼쪽 = 최근단가일자, 오른쪽 = 레퍼런스단가 (견적 레퍼런스 탭과 동일 기준)
                        show_df = attach_reference_price_to_item_detail(
                            show_df,
                            rate_map=item_rate_map,
                            default_rule_date=pd.Timestamp("2026-04-15"),
                        )

                        clean_and_safe_display(
                            show_df,
                            pinned_cols=["품목표시"],
                            text_cols=["품목표시", "가로폭이력", "최근단가일자"],
                            column_width_overrides={
                                "품목표시": 180,
                                "총매출액": 95,
                                "총판매량": 95,
                                "전반부_평균매출": 120,
                                "후반부_평균매출": 120,
                                "평균증감액": 100,
                                "최근단가일자": 95,
                                "최근단가": 85,
                                "레퍼런스단가": 95,
                                "최근월매출": 95,
                                "변화율(%)": 85,
                                "가로폭이력": 220,
                            }
                        )
                        st.caption("최근단가일자 = 최근단가가 적용된 마지막 출고일 · 레퍼런스단가 = 최근단가일자가 인상기준일(2026-04-15) 이전이면 품목현황 인상률을 반영한 단가(최근단가 × (1 + 인상률)), 이후면 최근단가와 동일 — [견적 레퍼런스] 탭과 동일 기준")

                        top7 = show_df.head(7).copy()

                        if not top7.empty:
                            st.markdown("#### 매출 주도 상위 품목 월별 매출 추이 (Top 7)")
                            top_items = top7["품목표시"].astype(str).tolist()

                            top_month = integrated_item_monthly[
                                integrated_item_monthly["품목표시"].astype(str).isin(top_items)
                            ].copy()

                            if not top_month.empty:
                                month_axis = build_month_axis_frame(all_months)
                                fig_top = go.Figure()

                                for item_name in top_items:
                                    sub = top_month[top_month["품목표시"].astype(str) == str(item_name)].copy()
                                    aligned = align_monthly_series(month_axis, sub[["월", "매출액"]], "매출액")
                                    fig_top.add_trace(go.Scatter(
                                        x=aligned["날짜축"],
                                        y=aligned["매출액"],
                                        mode="lines+markers+text",
                                        name=item_name,
                                        text=[sales_to_manwon_label(v) if pd.notna(v) and v != 0 else "" for v in aligned["매출액"]],
                                        textposition="top center",
                                        textfont=dict(size=9),
                                        cliponaxis=False,
                                        hovertemplate=f"품목: {item_name}<br>월: %{{x|%Y-%m}}<br>매출: %{{y:,.0f}}원<extra></extra>"
                                    ))

                                fig_top = apply_mobile_friendly_line_layout(
                                    fig_top,
                                    month_axis["날짜축"],
                                    y_title="매출액(원)",
                                    height=460
                                )
                                fig_top.update_layout(
                                    title="매출 주도 상위 품목 월별 매출 추이 (Top 7)",
                                    hovermode="x unified",
                                    legend=dict(
                                        orientation="h",
                                        yanchor="bottom",
                                        y=-0.32,
                                        x=0,
                                        xanchor="left"
                                    )
                                )
                                render_plotly_chart(fig_top, use_container_width=True, key=f"tab5b_top7_{group_name}")

                        product_options = show_df["품목표시"].dropna().astype(str).tolist()
                        if product_options:
                            selected_product = st.selectbox(
                                "원자료를 확인할 품목을 선택하세요",
                                options=product_options,
                                key="customer_integrated_item_raw_select_v1"
                            )

                            raw_cols = [c for c in [
                                "날짜", "거래처", "품목코드", "점착제코드", "가로폭(mm)", "길이(m)",
                                "수량(M2)", "단가(원/M2)", "금액(원)", "비고"
                            ] if c in integrated_raw_df.columns]

                            raw_df = integrated_raw_df.copy()
                            raw_df = safe_make_product_label(raw_df)

                            if "품목표시" in raw_df.columns:
                                raw_df = raw_df[raw_df["품목표시"].astype(str).str.strip() == str(selected_product).strip()]

                            selected_item_month = integrated_item_monthly[
                                integrated_item_monthly["품목표시"].astype(str).str.strip() == str(selected_product).strip()
                            ].copy()

                            st.markdown("#### 선택 품목 월별 매출 그래프")
                            if not selected_item_month.empty:
                                month_axis_single = build_month_axis_frame(all_months if all_months else selected_item_month["월"].tolist())
                                single_sales = align_monthly_series(month_axis_single, selected_item_month[["월", "매출액"]], "매출액")
                                single_qty = align_monthly_series(month_axis_single, selected_item_month[["월", "판매량"]], "판매량")

                                fig_single = go.Figure()

                                fig_single.add_trace(go.Bar(
                                    x=single_qty["날짜축"],
                                    y=single_qty["판매량"],
                                    name="월출고 수량(M2)",
                                    marker_color="rgba(54, 162, 235, 0.58)",
                                    text=[f"{v:,.1f}" if pd.notna(v) and v != 0 else "" for v in single_qty["판매량"]],
                                    textposition="outside",
                                    yaxis="y2",
                                    hovertemplate="월: %{x|%Y-%m}<br>출고량: %{y:,.1f} M2<extra></extra>",
                                ))

                                fig_single.add_trace(go.Scatter(
                                    x=single_sales["날짜축"],
                                    y=single_sales["매출액"],
                                    mode="lines+markers+text",
                                    name=selected_product,
                                    line=dict(color="#e74c3c", width=3),
                                    marker=dict(size=8),
                                    text=[sales_to_manwon_label(v) if pd.notna(v) and v != 0 else "" for v in single_sales["매출액"]],
                                    textposition="top center",
                                    textfont=dict(size=9),
                                    cliponaxis=False,
                                    hovertemplate="월: %{x|%Y-%m}<br>매출: %{y:,.0f}원<extra></extra>",
                                ))

                                fig_single.update_layout(
                                    title=f"{selected_product} 월별 매출 / 출고량 추이",
                                    height=430,
                                    hovermode="x unified",
                                    margin=dict(l=20, r=55, t=40, b=90),
                                    yaxis=dict(
                                        title="매출액(원)",
                                        tickformat=",",
                                        automargin=True
                                    ),
                                    yaxis2=dict(
                                        title="출고량(M2)",
                                        overlaying="y",
                                        side="right",
                                        tickformat=",.1f",
                                        automargin=True,
                                        showgrid=False
                                    ),
                                    legend=dict(
                                        orientation="h",
                                        yanchor="bottom",
                                        y=1.02,
                                        xanchor="right",
                                        x=1
                                    ),
                                )
                                fig_single = add_year_month_axis(fig_single, month_axis_single["날짜축"])
                                render_plotly_chart(fig_single, use_container_width=True, key=f"tab5b_single_{group_name}_{selected_product}")
                            else:
                                st.info("선택 품목의 월별 매출 그래프를 생성할 데이터가 없습니다.")

                            # ── [추가] 선택 품목 제조원가 카드 (거래처별 매출분석 탭과 동일) ──
                            _itg_code = str(selected_product).split("|", 1)[0].strip()
                            _itg_cost_df = (
                                cost_lookup[cost_lookup["품목코드"].astype(str).str.strip() == _itg_code].copy()
                                if (cost_lookup is not None and not cost_lookup.empty and "품목코드" in cost_lookup.columns)
                                else pd.DataFrame()
                            )
                            _itg_cost_info = _itg_cost_df.iloc[0] if not _itg_cost_df.empty else pd.Series(dtype=object)
                            st.markdown("#### 제조원가 카드 (BOM_제조원가 연동)")
                            render_product_cost_card(
                                _itg_code,
                                _itg_cost_info,
                                caption="선택한 품목코드의 제조원가 — [견적 레퍼런스] 탭의 원가 카드와 동일한 데이터를 표시합니다. 현재 판매단가가 적정한지 확인하는 용도입니다.",
                            )

                            # ── [추가] 선택 품목 수익성 ([품목별 수익성] 탭 연계, 통합 선택 범위) ──
                            st.markdown("#### 선택 품목 수익성 ([품목별 수익성] 탭 연계)")
                            st.caption("공헌이익률 = (레퍼런스단가 − 제조원가Ⅰ) ÷ 제조원가Ⅰ, 영업이익률 = (레퍼런스단가 − 제조원가Ⅱ) ÷ 제조원가Ⅱ · 레퍼런스단가는 [견적 레퍼런스] 기준(기준일 2026-04-15 + 품목현황 인상률, 최근 이력이 기준일 이전인 거래처만 보정)을 적용합니다. · 통합 선택 범위(선택 거래처 합산 기준)의 거래처별 행을 표시합니다.")
                            _itg_profit = build_item_profitability_review_frame(
                                integrated_raw_df,
                                cost_lookup,
                                selected_product,
                                customer=None,
                                rate_map=item_rate_map,
                                default_rule_date=pd.Timestamp("2026-04-15"),
                            )
                            if _itg_profit.empty:
                                st.info("선택 품목·거래처의 수익성 데이터(제조원가 포함)가 없습니다.")
                            else:
                                clean_and_safe_display(
                                    _itg_profit,
                                    pinned_cols=["거래처"],
                                    text_cols=["거래처", "최근 날짜"],
                                    height=None,
                                    column_width_overrides={
                                        "거래처": 190,
                                        "최근 날짜": 92,
                                        "레퍼런스단가": 88,
                                        "제조원가Ⅰ": 82,
                                        "공헌이익률": 82,
                                        "제조원가Ⅱ": 82,
                                        "영업이익률": 82,
                                        "출고횟수": 72,
                                        "월평균 출고량": 96,
                                        "월평균 매출": 108,
                                        "총수량(M2)": 96,
                                        "총매출": 108,
                                        "예상영업이익": 112,
                                    },
                                )

                            # ── [추가] 선택 품목 전체 거래처 출고 이력 (견적 레퍼런스 탭 6) 연계, 거래처 필터 미적용) ──
                            st.markdown("#### 거래처별 출고 이력 — 선택 품목 전체 거래처 ([견적 레퍼런스] 탭과 동일)")
                            st.caption("선택한 품목을 출고한 모든 거래처의 최근단가·레퍼런스단가·출고량·매출을 보여줍니다. 사이드바 '거래처' 필터와 무관하게 전체 거래처를 대상으로 하며, 담당부서·담당자·기간 필터만 적용됩니다.")
                            _itg_need_cols = list(dict.fromkeys(c for c in [
                                "날짜", dept_col, manager_col, "거래처", "품목코드", "품목명(공식)", "점착제코드", "점착제명",
                                "재단구분", "기준폭", "가로폭(mm)", "수량(M2)", "단가(원/M2)", "금액(원)", "담당자",
                            ] if c and c in rec.columns))
                            _itg_scope_src = rec[_itg_need_cols].copy() if _itg_need_cols else pd.DataFrame()
                            if not _itg_scope_src.empty and "품목코드" in _itg_scope_src.columns:
                                _itg_scope_src = _itg_scope_src[_itg_scope_src["품목코드"].astype(str).str.strip() == _itg_code].copy()
                            _itg_all_src = apply_filters(
                                _itg_scope_src,
                                dept_col=dept_col,
                                manager_col=manager_col,
                                sel_dept=sel_dept,
                                sel_manager=sel_manager,
                                start_ts=start_ts,
                                end_ts=end_ts,
                            )
                            if not _itg_all_src.empty and "단가(원/M2)" in _itg_all_src.columns:
                                _itg_all_src = _itg_all_src[_itg_all_src["단가(원/M2)"].notna() & (_itg_all_src["단가(원/M2)"] > 0)]
                            for _itg_col in ["품목코드", "품목명(공식)"]:
                                if _itg_col in _itg_all_src.columns:
                                    _itg_all_src = _itg_all_src[~_itg_all_src[_itg_col].astype(str).str.contains("샘플", case=False, na=False)]
                            _itg_cust_df = build_customer_history_table(_itg_all_src)
                            _itg_rule_date = pd.Timestamp("2026-04-15")
                            _itg_rate_hit = lookup_item_increase_rate(_itg_code, item_rate_map)
                            if not _itg_cust_df.empty and "최근날짜" in _itg_cust_df.columns and "최근단가" in _itg_cust_df.columns:
                                _itg_rule_df = build_default_quote_price_rules(default_date=_itg_rule_date, target_product_code=_itg_code)
                                if _itg_rate_hit is not None:
                                    _itg_rule_df["인상률(%)"] = float(_itg_rate_hit["rate"])
                                _itg_adj = apply_quote_price_adjustments(
                                    _itg_cust_df,
                                    rules_df=_itg_rule_df,
                                    default_date=_itg_rule_date,
                                    target_product_code=_itg_code,
                                )
                                for _itg_c in ["단가인상기준일", "적용인상률(%)", "레퍼런스단가"]:
                                    _itg_cust_df[_itg_c] = _itg_adj[_itg_c].values
                                _itg_base_cols = [c for c in _itg_cust_df.columns if c not in ("최근단가", "단가인상기준일", "적용인상률(%)", "레퍼런스단가")]
                                _itg_pos = (_itg_base_cols.index("최근날짜") + 1) if "최근날짜" in _itg_base_cols else len(_itg_base_cols)
                                _itg_cust_df = _itg_cust_df[_itg_base_cols[:_itg_pos] + ["단가인상기준일", "적용인상률(%)", "레퍼런스단가", "최근단가"] + _itg_base_cols[_itg_pos:]]
                            if _itg_cust_df.empty:
                                st.info(f"'{_itg_code}' 품목의 출고 이력이 현재 필터(기간·담당부서·담당자)에 없습니다.")
                            else:
                                _itg_n_cust = _itg_cust_df["거래처"].nunique() if "거래처" in _itg_cust_df.columns else 0
                                if start_ts is not None and end_ts is not None:
                                    _itg_period_txt = f"{start_ts.strftime('%Y-%m-%d')} ~ {end_ts.strftime('%Y-%m-%d')}"
                                else:
                                    _itg_period_txt = "적용된 필터 기간"
                                st.caption(f"적용 기간: {_itg_period_txt} · 거래처 {_itg_n_cust}개 · {len(_itg_cust_df):,}행")
                                if _itg_rate_hit is not None:
                                    st.caption(f"💹 단가 인상 반영: 기준일 2026-04-15 · 품목현황 인상률 {float(_itg_rate_hit['rate']):,.2f}% — 최근날짜가 기준일 이전인 거래처만 레퍼런스단가에 반영됩니다. (견적 레퍼런스 탭과 동일 기준)")
                                else:
                                    st.caption("ℹ️ 품목현황 시트에서 이 품목의 인상률을 찾지 못해 적용인상률 0.00% (레퍼런스단가 = 최근단가)로 표시합니다.")
                                _itg_tot_qty = pd.to_numeric(_itg_cust_df.get("총량_M2"), errors="coerce").sum() if "총량_M2" in _itg_cust_df.columns else np.nan
                                _itg_tot_amt = pd.to_numeric(_itg_cust_df.get("매출액"), errors="coerce").sum() if "매출액" in _itg_cust_df.columns else np.nan
                                _itg_wavg = (_itg_tot_amt / _itg_tot_qty) if (pd.notna(_itg_tot_qty) and pd.notna(_itg_tot_amt) and _itg_tot_qty > 0) else np.nan
                                _itg_mc = st.columns(4)
                                _itg_mc[0].metric("전체 거래처 수", f"{int(_itg_n_cust):,}")
                                _itg_mc[1].metric("총 출고량(㎡)", f"{0 if pd.isna(_itg_tot_qty) else _itg_tot_qty:,.1f}")
                                _itg_mc[2].metric("총 매출액", f"{0 if pd.isna(_itg_tot_amt) else int(round(_itg_tot_amt)):,}원")
                                _itg_mc[3].metric("가중평균단가(원/㎡)", "" if pd.isna(_itg_wavg) else f"{_itg_wavg:,.1f}")
                                _itg_cust_df = _itg_cust_df.rename(columns={
                                    "단가인상기준일": "인상기준일",
                                    "적용인상률(%)": "인상률(%)",
                                })
                                clean_and_safe_display(
                                    _itg_cust_df,
                                    pinned_cols=["거래처", "품목코드"],
                                    text_cols=["거래처", "품목코드", "점착제코드", "점착제명", "재단구분", "기준폭이력", "가로폭이력", "최근날짜", "인상기준일", "담당자"],
                                    height=calc_table_height(_itg_cust_df, max_rows=14),
                                    column_width_overrides={
                                        "거래처": 170,
                                        "품목코드": 145,
                                        "점착제코드": 74,
                                        "점착제명": 52,
                                        "재단구분": 62,
                                        "기준폭이력": 52,
                                        "가로폭이력": 150,
                                        "최근날짜": 72,
                                        "인상기준일": 70,
                                        "인상률(%)": 58,
                                        "레퍼런스단가": 68,
                                        "최근단가": 54,
                                        "출고횟수": 46,
                                        "월평균_출고량": 66,
                                        "월평균_매출": 70,
                                        "총량_M2": 78,
                                        "매출액": 88,
                                        "담당자": 54,
                                    },
                                    center_cols=["점착제코드", "재단구분", "기준폭이력"],
                                )

                            st.markdown("#### 선택 품목 원자료")
                            if raw_df.empty:
                                st.info("선택한 품목의 원자료가 없습니다.")
                            else:
                                if "날짜" in raw_df.columns:
                                    raw_df = raw_df.sort_values("날짜", ascending=False)
                                clean_and_safe_display(
                                    raw_df[raw_cols],
                                    pinned_cols=["날짜", "거래처", "품목코드"],
                                    text_cols=["날짜", "거래처", "품목코드", "점착제코드", "비고"],
                                    column_width_overrides={
                                        "날짜": 95,
                                        "거래처": 145,
                                        "품목코드": 145,
                                        "점착제코드": 80,
                                        "가로폭(mm)": 80,
                                        "길이(m)": 80,
                                        "수량(M2)": 90,
                                        "단가(원/M2)": 85,
                                        "금액(원)": 95,
                                        "비고": 220,
                                    }
                                )
                    else:
                        st.info("통합 품목별 분석 데이터가 없습니다.")

if active_main_tab == "📉 매출 감소 품목 분석":
    if lazy_tabs_enabled and lazy_active_tab != "📉 매출 감소 품목 분석":
        st.caption("고속 모드에서 이 탭은 선택 시 계산합니다.")
    else:
            st.subheader("📉 매출 감소 품목 분석")
            st.caption("반품은 금액(원) 음수 기준, 반품 원인은 음수 행의 비고 내용을 사용합니다.")

            if q.empty or "날짜" not in q.columns or "금액(원)" not in q.columns or "품목코드" not in q.columns:
                st.warning("분석에 필요한 데이터가 부족합니다.")
            else:
                pack = build_return_decline_item_analysis(q)
                item_rank = pack.get("item_rank", pd.DataFrame())
                item_monthly = pack.get("item_monthly", pd.DataFrame())
                item_customer_monthly = pack.get("item_customer_monthly", pd.DataFrame())
                return_reason_df = pack.get("return_reason_df", pd.DataFrame())
                customer_return_reason_df = pack.get("customer_return_reason_df", pd.DataFrame())
                first_half = pack.get("first_half", [])
                last_half = pack.get("last_half", [])

                if item_rank.empty:
                    st.info("분석할 품목 데이터가 없습니다.")
                else:
                    top_count = max(1, int(np.ceil(len(item_rank) * 0.35)))
                    top_items = item_rank.head(top_count).copy()

                    st.info(
                        "품목 우선순위: 감소금액, 하락률, 감소고객사수, 반품금액, 최근 하락추세를 반영하여 상위 35% 품목을 우선 분석합니다."
                    )

                    st.markdown("### 1) 감소 품목 우선순위 LIST (상위 35%)")
                    rank_cols = [
                        "순위", "품목코드", "품목하락점수",
                        "전체매출액", "전반부_평균매출", "후반부_평균매출",
                        "감소금액", "하락률(%)", "감소고객사수",
                        "반품금액", "반품율(%)", "주요반품원인", "AI분석"
                    ]
                    rank_cols = [c for c in rank_cols if c in top_items.columns]

                    clean_and_safe_display(
                        top_items[rank_cols],
                        pinned_cols=["순위", "품목코드"],
                        text_cols=["품목코드", "주요반품원인", "AI분석"],
                        height=None,
                        column_width_overrides={
                            "순위": 55,
                            "품목코드": 145,
                            "품목하락점수": 95,
                            "전체매출액": 105,
                            "전반부_평균매출": 120,
                            "후반부_평균매출": 120,
                            "감소금액": 95,
                            "하락률(%)": 85,
                            "감소고객사수": 90,
                            "반품금액": 95,
                            "반품율(%)": 85,
                            "주요반품원인": 220,
                            "AI분석": 360,
                        },
                    )

                    decline_export_df = top_items[rank_cols].copy()
                    decline_csv = decline_export_df.to_csv(index=False, encoding="utf-8-sig").encode("utf-8-sig")
                    st.download_button(
                        "📥 감소 품목 우선순위 CSV 다운로드",
                        data=decline_csv,
                        file_name="매출감소_품목우선순위.csv",
                        mime="text/csv",
                        key="download_decline_item_rank_csv"
                    )

                    st.markdown("---")
                    st.markdown("### 2) 선택 품목별 업체 감소현황")

                    item_options = top_items["품목표시"].astype(str).tolist()
                    selected_item = item_options[0] if len(item_options) > 0 else None

                    if selected_item:
                        selected_item_current = st.session_state.get("decline_item_select_top_aligned_v6", selected_item)
                        if selected_item_current not in item_options:
                            selected_item_current = selected_item
                        item_row = top_items[top_items["품목표시"].astype(str) == str(selected_item_current)].copy()
                        top_metrics = [
                            ("품목하락점수", "-"),
                            ("감소금액", "-"),
                            ("하락률", "-"),
                            ("반품금액", "-"),
                        ]
                        if not item_row.empty:
                            rr = item_row.iloc[0]
                            top_metrics = [
                                ("품목하락점수", f"{rr['품목하락점수']:,.1f}"),
                                ("감소금액", f"{int(rr['감소금액']):,} 원"),
                                ("하락률", f"{rr['하락률(%)']:,.1f}%"),
                                ("반품금액", f"{int(rr['반품금액']):,} 원"),
                            ]

                        selected_item = render_balanced_select_metric_row(
                            "품목 선택",
                            item_options,
                            "decline_item_select_top_aligned_v6",
                            top_metrics,
                            index=item_options.index(selected_item_current) if selected_item_current in item_options else 0,
                            select_ratio=2.8,
                            metric_ratio=1.0,
                        )

                        item_row = top_items[top_items["품목표시"].astype(str) == str(selected_item)].copy()
                        item_month = item_monthly[item_monthly["품목표시"].astype(str) == str(selected_item)].copy()
                        item_cust = item_customer_monthly[item_customer_monthly["품목표시"].astype(str) == str(selected_item)].copy()
                        item_cust["거래처"] = item_cust["거래처"].astype(str).str.strip()
                        item_return = return_reason_df[return_reason_df["품목표시"].astype(str) == str(selected_item)].copy()
                        reason_by_customer = customer_return_reason_df[
                            customer_return_reason_df["품목표시"].astype(str) == str(selected_item)
                        ].copy()

                        common_month_axis = build_month_axis_frame(
                            item_month["월"].unique().tolist() if not item_month.empty else []
                        )

                        st.markdown("#### 선택 품목 월별 추이")
                        if not item_month.empty and not common_month_axis.empty:
                            item_month_plot = align_monthly_series(
                                common_month_axis,
                                item_month[["월", "매출액"]].copy(),
                                "매출액"
                            )

                            fig_item = go.Figure()
                            fig_item.add_trace(go.Scatter(
                                x=item_month_plot["날짜축"],
                                y=item_month_plot["매출액"],
                                mode="lines+markers",
                                name="월매출",
                                line=dict(width=3, color="#1f77b4"),
                                marker=dict(size=8),
                                cliponaxis=False,
                                hovertemplate="월: %{x|%Y-%m}<br>판매금액: %{y:,.0f}원<extra></extra>",
                            ))
                            fig_item = apply_mobile_friendly_line_layout(
                                fig_item,
                                common_month_axis["날짜축"],
                                y_title="판매금액(원)",
                                height=380
                            )
                            render_plotly_chart(
                                fig_item,
                                use_container_width=True,
                                key=f"item_monthly_chart_{selected_item}_v5"
                            )
                        else:
                            st.info("선택 품목의 월별 추이 데이터가 없습니다.")

                        if not item_cust.empty:
                            first_c = (
                                item_cust[item_cust["월"].isin(first_half)]
                                .groupby("거래처", as_index=False)
                                .agg(
                                    전반부_평균매출=("매출액", "mean"),
                                    전반부_반품금액=("반품금액", "sum"),
                                )
                            )
                            last_c = (
                                item_cust[item_cust["월"].isin(last_half)]
                                .groupby("거래처", as_index=False)
                                .agg(
                                    후반부_평균매출=("매출액", "mean"),
                                    후반부_반품금액=("반품금액", "sum"),
                                )
                            )

                            cust_summary = first_c.merge(last_c, on="거래처", how="outer").fillna(0)
                            cust_summary["거래처"] = cust_summary["거래처"].astype(str).str.strip()
                            cust_summary["감소금액"] = cust_summary["전반부_평균매출"] - cust_summary["후반부_평균매출"]
                            cust_summary["하락률(%)"] = np.where(
                                cust_summary["전반부_평균매출"] > 0,
                                ((cust_summary["전반부_평균매출"] - cust_summary["후반부_평균매출"]) / cust_summary["전반부_평균매출"]) * 100,
                                0
                            )
                            cust_summary["반품금액"] = cust_summary["전반부_반품금액"] + cust_summary["후반부_반품금액"]
                            cust_summary["반품율(%)"] = np.where(
                                cust_summary["전반부_평균매출"].abs() + cust_summary["후반부_평균매출"].abs() > 0,
                                cust_summary["반품금액"] / (cust_summary["전반부_평균매출"].abs() + cust_summary["후반부_평균매출"].abs()) * 100,
                                0
                            )

                            if not reason_by_customer.empty:
                                reason_by_customer["거래처"] = reason_by_customer["거래처"].astype(str).str.strip()
                                cust_summary = cust_summary.merge(
                                    reason_by_customer[["거래처", "주요반품원인"]].drop_duplicates(),
                                    on="거래처",
                                    how="left"
                                )
                            else:
                                cust_summary["주요반품원인"] = np.nan

                            cust_summary["주요반품원인"] = cust_summary["주요반품원인"].fillna("반품 없음")

                            slope_map = (
                                item_cust.sort_values(["거래처", "월"])
                                .groupby("거래처")["매출액"]
                                .apply(lambda s: calc_slope(s.tolist()))
                                .reset_index(name="최근기울기")
                            )
                            cust_summary = cust_summary.merge(slope_map, on="거래처", how="left")

                            cust_summary["감소원인"] = cust_summary.apply(infer_customer_item_decline_reason, axis=1)
                            cust_summary["AI반품분석"] = cust_summary.apply(infer_ai_return_analysis, axis=1)

                            cust_summary = cust_summary.sort_values(
                                ["감소금액", "하락률(%)", "반품금액"],
                                ascending=[False, False, False]
                            ).reset_index(drop=True)
                            cust_summary["순위"] = range(1, len(cust_summary) + 1)

                            st.markdown("#### 업체별 월판매 현황")
                            customer_options = cust_summary.sort_values("순위")["거래처"].dropna().astype(str).str.strip().tolist()

                            if len(customer_options) > 0:
                                selected_customer = st.session_state.get("decline_item_customer_select_v6", customer_options[0])
                                if selected_customer not in customer_options:
                                    selected_customer = customer_options[0]
                                selected_row = cust_summary[
                                    cust_summary["거래처"].astype(str).str.strip() == str(selected_customer).strip()
                                ].copy()
                                customer_metrics = [
                                    ("순위", "-"),
                                    ("감소금액", "-"),
                                    ("하락률", "-"),
                                    ("반품금액", "-"),
                                ]
                                if not selected_row.empty:
                                    sr = selected_row.iloc[0]
                                    customer_metrics = [
                                        ("순위", f"{int(sr['순위']):,}"),
                                        ("감소금액", f"{int(sr['감소금액']):,} 원"),
                                        ("하락률", f"{float(sr['하락률(%)']):,.1f}%"),
                                        ("반품금액", f"{int(sr['반품금액']):,} 원"),
                                    ]

                                selected_customer = render_balanced_select_metric_row(
                                    "업체 선택",
                                    customer_options,
                                    "decline_item_customer_select_v6",
                                    customer_metrics,
                                    index=customer_options.index(selected_customer) if selected_customer in customer_options else 0,
                                    select_ratio=2.8,
                                    metric_ratio=1.0,
                                )

                                selected_customer = str(selected_customer).strip()
                                st.markdown(f"#### {selected_item} / {selected_customer} 월별 판매 추이")

                                selected_customer_month = item_cust.copy()
                                selected_customer_month["거래처"] = selected_customer_month["거래처"].astype(str).str.strip()
                                selected_customer_month = selected_customer_month[
                                    selected_customer_month["거래처"] == selected_customer
                                ].copy()

                                if not common_month_axis.empty:
                                    selected_customer_month_plot = align_monthly_series(
                                        common_month_axis,
                                        selected_customer_month[["월", "매출액"]].copy() if not selected_customer_month.empty else pd.DataFrame(columns=["월", "매출액"]),
                                        "매출액"
                                    )

                                    fig_item_customer = go.Figure()
                                    fig_item_customer.add_trace(go.Scatter(
                                        x=selected_customer_month_plot["날짜축"],
                                        y=selected_customer_month_plot["매출액"],
                                        mode="lines+markers",
                                        name=selected_customer,
                                        line=dict(width=3, color="#1f77b4"),
                                        marker=dict(size=8),
                                        cliponaxis=False,
                                        hovertemplate="월: %{x|%Y-%m}<br>판매금액: %{y:,.0f}원<extra></extra>",
                                    ))
                                    fig_item_customer = apply_mobile_friendly_line_layout(
                                        fig_item_customer,
                                        common_month_axis["날짜축"],
                                        y_title="판매금액(원)",
                                        height=380
                                    )
                                    render_plotly_chart(
                                        fig_item_customer,
                                        use_container_width=True,
                                        key=f"item_customer_monthly_chart_{selected_item}_{selected_customer}_v5"
                                    )
                                else:
                                    st.info("선택한 업체의 해당 품목 판매금액 월별 데이터가 없습니다.")
                            else:
                                st.info("선택 가능한 업체가 없습니다.")

                            st.markdown("#### 업체별 감소현황 Data")
                            customer_display_cols = [
                                "순위", "거래처", "전반부_평균매출", "후반부_평균매출",
                                "감소금액", "하락률(%)", "반품금액", "반품율(%)",
                                "주요반품원인", "AI반품분석", "감소원인"
                            ]
                            customer_display_cols = [c for c in customer_display_cols if c in cust_summary.columns]

                            clean_and_safe_display(
                                cust_summary[customer_display_cols],
                                pinned_cols=["순위", "거래처"],
                                text_cols=["거래처", "주요반품원인", "AI반품분석", "감소원인"],
                                height=None,
                                column_width_overrides={
                                    "순위": 55,
                                    "거래처": 145,
                                    "전반부_평균매출": 120,
                                    "후반부_평균매출": 120,
                                    "감소금액": 95,
                                    "하락률(%)": 85,
                                    "반품금액": 95,
                                    "반품율(%)": 85,
                                    "주요반품원인": 220,
                                    "AI반품분석": 320,
                                    "감소원인": 320,
                                },
                            )

                            cust_export_df = cust_summary[customer_display_cols].copy()
                            cust_csv = cust_export_df.to_csv(index=False, encoding="utf-8-sig").encode("utf-8-sig")
                            st.download_button(
                                "📥 선택 품목 업체 감소현황 CSV 다운로드",
                                data=cust_csv,
                                file_name=f"매출감소_업체현황_{selected_item}.csv",
                                mime="text/csv",
                                key="download_decline_customer_csv"
                            )

                            st.markdown("#### 선택 품목 원자료")
                            selected_item_raw = safe_make_product_label(q.copy())
                            selected_item_raw = selected_item_raw[
                                selected_item_raw["품목표시"].astype(str) == str(selected_item)
                            ].copy()

                            if "날짜" in selected_item_raw.columns:
                                selected_item_raw = selected_item_raw.sort_values("날짜", ascending=False)

                            raw_cols = [c for c in [
                                "날짜", "거래처", "품목코드",
                                "점착제코드", "가로폭(mm)", "수량(M2)", "단가(원/M2)", "금액(원)", "비고"
                            ] if c in selected_item_raw.columns]

                            if selected_item_raw.empty:
                                st.info("선택한 품목의 원자료가 없습니다.")
                            else:
                                clean_and_safe_display(
                                    selected_item_raw[raw_cols],
                                    pinned_cols=["날짜", "거래처", "품목코드"],
                                    text_cols=["날짜", "거래처", "품목코드", "점착제코드", "비고"],
                                    column_width_overrides={
                                        "날짜": 95,
                                        "거래처": 140,
                                        "품목코드": 140,
                                        "점착제코드": 90,
                                        "가로폭(mm)": 85,
                                        "수량(M2)": 95,
                                        "단가(원/M2)": 95,
                                        "금액(원)": 105,
                                        "비고": 220,
                                    }
                                )

                            st.markdown("#### 품목 반품 원인 요약")
                            if item_return.empty:
                                st.info("해당 품목의 반품 데이터가 없습니다.")
                            else:
                                item_return_sorted = item_return.copy()
                                item_return_sorted["거래처"] = item_return_sorted["거래처"].astype(str).str.strip()
                                if "반품금액" in item_return_sorted.columns:
                                    item_return_sorted["반품금액"] = pd.to_numeric(item_return_sorted["반품금액"], errors="coerce").fillna(0)
                                    item_return_sorted = item_return_sorted.sort_values(
                                        ["반품금액", "반품수량", "거래처"],
                                        ascending=[False, False, True]
                                    ).reset_index(drop=True)

                                clean_and_safe_display(
                                    item_return_sorted[["거래처", "반품금액", "반품수량", "주요반품원인"]],
                                    text_cols=["거래처", "주요반품원인"],
                                    height=None,
                                    column_width_overrides={
                                        "거래처": 140,
                                        "반품금액": 75,
                                        "반품수량": 75,
                                        "주요반품원인": 280,
                                    },
                                )
                        else:
                            st.info("업체별 감소현황 데이터가 없습니다.")

if active_main_tab == "📈 매출 증가 품목 분석":
    if lazy_tabs_enabled and lazy_active_tab != "📈 매출 증가 품목 분석":
        st.caption("고속 모드에서 이 탭은 선택 시 계산합니다.")
    else:
            st.subheader("📈 매출 증가 품목 분석")
            st.caption("최근월 진행률을 반영한 환산 매출 기준 + 전반/후반 증가 + 출고패턴 + 최근 상승추세를 반영합니다.")

            if q.empty or "날짜" not in q.columns or "금액(원)" not in q.columns or "품목코드" not in q.columns:
                st.warning("분석에 필요한 데이터가 부족합니다.")
            else:
                pack = build_growth_item_analysis(q)
                item_rank = pack.get("item_rank", pd.DataFrame())
                item_monthly = pack.get("item_monthly", pd.DataFrame())
                item_customer_monthly = pack.get("item_customer_monthly", pd.DataFrame())
                growth_customer_summary = pack.get("growth_customer_summary", pd.DataFrame())
                first_half = pack.get("first_half", [])
                last_half = pack.get("last_half", [])
                all_months = pack.get("all_months", [])
                recent_month = pack.get("recent_month")
                prev_month = pack.get("prev_month")
                month_progress_ratio = pack.get("month_progress_ratio", 1.0)
                latest_dt = pack.get("latest_dt", None)
                month_end = pack.get("month_end", None)

                if item_rank.empty:
                    st.info("분석할 품목 데이터가 없습니다.")
                else:
                    top_count = max(1, int(np.ceil(len(item_rank) * 0.30)))
                    top_items = item_rank.head(top_count).copy()

                    progress_pct = month_progress_ratio * 100.0
                    if latest_dt is not None and month_end is not None:
                        st.info(
                            f"최근월({recent_month})은 {latest_dt.strftime('%Y-%m-%d')} 기준 데이터로, "
                            f"월 진행률 약 {progress_pct:.1f}%를 반영해 환산 매출을 계산했습니다. "
                            f"직전월({prev_month}) 대비 최근월 증가세를 우선 확인합니다."
                        )

                    st.markdown("### 1) 증가 품목 우선순위 LIST (상위 30%)")
                    rank_cols = [
                        "순위", "품목코드", "품목증가점수",
                        "전체매출액", "전반부_평균매출", "후반부_평균매출",
                        "증가금액", "증가율(%)",
                        "최근월매출", "직전월매출", "최근월환산매출",
                        "최근월증가금액", "최근월증가율(%)",
                        "최근월출고횟수", "최근월활성고객수", "지속출고개월수",
                        "AI분석"
                    ]
                    rank_cols = [c for c in rank_cols if c in top_items.columns]

                    clean_and_safe_display(
                        top_items[rank_cols],
                        pinned_cols=["순위", "품목코드"],
                        text_cols=["품목코드", "AI분석"],
                        height=None,
                        column_width_overrides={
                            "순위": 55,
                            "품목코드": 145,
                            "품목증가점수": 95,
                            "전체매출액": 105,
                            "전반부_평균매출": 120,
                            "후반부_평균매출": 120,
                            "증가금액": 95,
                            "증가율(%)": 85,
                            "최근월매출": 95,
                            "직전월매출": 95,
                            "최근월환산매출": 105,
                            "최근월증가금액": 105,
                            "최근월증가율(%)": 95,
                            "최근월출고횟수": 90,
                            "최근월활성고객수": 95,
                            "지속출고개월수": 95,
                            "AI분석": 380,
                        },
                    )

                    growth_export_df = top_items[rank_cols].copy()
                    growth_csv = growth_export_df.to_csv(index=False, encoding="utf-8-sig").encode("utf-8-sig")
                    st.download_button(
                        "📥 증가 품목 우선순위 CSV 다운로드",
                        data=growth_csv,
                        file_name="매출증가_품목우선순위.csv",
                        mime="text/csv",
                        key="download_growth_item_rank_csv"
                    )

                    st.markdown("---")
                    st.markdown("### 2) 선택 품목별 업체 증가현황")

                    item_options = top_items["품목표시"].astype(str).tolist()
                    selected_item = item_options[0] if len(item_options) > 0 else None

                    if selected_item:
                        selected_item_current = st.session_state.get("growth_item_select_top_aligned_v2", selected_item)
                        if selected_item_current not in item_options:
                            selected_item_current = selected_item
                        item_row = top_items[top_items["품목표시"].astype(str) == str(selected_item_current)].copy()
                        top_metrics = [
                            ("품목증가점수", "-"),
                            ("최근월증가금액", "-"),
                            ("최근월증가율", "-"),
                            ("지속출고개월수", "-"),
                        ]
                        if not item_row.empty:
                            rr = item_row.iloc[0]
                            top_metrics = [
                                ("품목증가점수", f"{rr['품목증가점수']:,.1f}"),
                                ("최근월증가금액", f"{int(rr['최근월증가금액']):,} 원"),
                                ("최근월증가율", f"{rr['최근월증가율(%)']:,.1f}%"),
                                ("지속출고개월수", f"{int(rr['지속출고개월수']):,} 개월"),
                            ]

                        selected_item = render_balanced_select_metric_row(
                            "품목 선택",
                            item_options,
                            "growth_item_select_top_aligned_v2",
                            top_metrics,
                            index=item_options.index(selected_item_current) if selected_item_current in item_options else 0,
                            select_ratio=2.8,
                            metric_ratio=1.0,
                        )

                        item_row = top_items[top_items["품목표시"].astype(str) == str(selected_item)].copy()
                        item_month = item_monthly[item_monthly["품목표시"].astype(str) == str(selected_item)].copy()
                        item_cust = item_customer_monthly[item_customer_monthly["품목표시"].astype(str) == str(selected_item)].copy()
                        item_cust["거래처"] = item_cust["거래처"].astype(str).str.strip()

                        common_month_axis = build_month_axis_frame(
                            item_month["월"].unique().tolist() if not item_month.empty else []
                        )

                        st.markdown("#### 선택 품목 월별 추이")
                        if not item_month.empty and not common_month_axis.empty:
                            item_month_plot = align_monthly_series(
                                common_month_axis,
                                item_month[["월", "매출액"]].copy(),
                                "매출액"
                            )

                            fig_item = go.Figure()
                            fig_item.add_trace(go.Scatter(
                                x=item_month_plot["날짜축"],
                                y=item_month_plot["매출액"],
                                mode="lines+markers",
                                name="월매출",
                                line=dict(width=3, color="#1f77b4"),
                                marker=dict(size=8),
                                cliponaxis=False,
                                hovertemplate="월: %{x|%Y-%m}<br>판매금액: %{y:,.0f}원<extra></extra>",
                            ))
                            fig_item = apply_mobile_friendly_line_layout(
                                fig_item,
                                common_month_axis["날짜축"],
                                y_title="판매금액(원)",
                                height=380
                            )
                            render_plotly_chart(
                                fig_item,
                                use_container_width=True,
                                key=f"growth_item_monthly_chart_{selected_item}_v1"
                            )
                        else:
                            st.info("선택 품목의 월별 추이 데이터가 없습니다.")

                        st.markdown("#### 매출증가 상위 10개 업체 월별 매출 추이")
                        if not growth_customer_summary.empty:
                            item_cust_growth = growth_customer_summary[
                                growth_customer_summary["품목표시"].astype(str) == str(selected_item)
                            ].copy()

                            if not item_cust_growth.empty:
                                top10_customers = (
                                    item_cust_growth.sort_values(
                                        ["최근월증가금액", "최근월증가율(%)", "증가금액"],
                                        ascending=[False, False, False]
                                    )
                                    .head(10)["거래처"]
                                    .astype(str)
                                    .tolist()
                                )

                                top10_month = item_cust[
                                    item_cust["거래처"].astype(str).isin(top10_customers)
                                ].copy()

                                if not top10_month.empty:
                                    month_axis = build_month_axis_frame(all_months)
                                    fig_top10 = go.Figure()

                                    for cust_name in top10_customers:
                                        sub = top10_month[top10_month["거래처"].astype(str) == str(cust_name)].copy()
                                        aligned = align_monthly_series(month_axis, sub[["월", "매출액"]], "매출액")

                                        fig_top10.add_trace(go.Scatter(
                                            x=aligned["날짜축"],
                                            y=aligned["매출액"],
                                            mode="lines+markers",
                                            name=str(cust_name),
                                            cliponaxis=False,
                                            hovertemplate=f"업체: {cust_name}<br>월: %{{x|%Y-%m}}<br>매출: %{{y:,.0f}}원<extra></extra>"
                                        ))

                                    fig_top10 = apply_mobile_friendly_line_layout(
                                        fig_top10,
                                        month_axis["날짜축"],
                                        y_title="매출액(원)",
                                        height=460
                                    )
                                    fig_top10.update_layout(
                                        title="매출증가 상위 10개 업체 월별 매출 추이",
                                        hovermode="x unified",
                                        legend=dict(
                                            orientation="h",
                                            yanchor="bottom",
                                            y=-0.35,
                                            x=0,
                                            xanchor="left"
                                        )
                                    )
                                    render_plotly_chart(fig_top10, use_container_width=True, key=f"growth_top10_{selected_item}")
                                else:
                                    st.info("상위 증가 업체 월별 그래프 데이터가 없습니다.")
                            else:
                                st.info("선택 품목의 증가 업체 데이터가 없습니다.")
                        else:
                            st.info("업체 증가 분석 데이터가 없습니다.")

                        if not item_cust.empty:
                            first_c = (
                                item_cust[item_cust["월"].isin(first_half)]
                                .groupby("거래처", as_index=False)
                                .agg(
                                    전반부_평균매출=("매출액", "mean"),
                                )
                            )
                            last_c = (
                                item_cust[item_cust["월"].isin(last_half)]
                                .groupby("거래처", as_index=False)
                                .agg(
                                    후반부_평균매출=("매출액", "mean"),
                                )
                            )

                            recent_c = (
                                item_cust[item_cust["월"] == recent_month]
                                .groupby("거래처", as_index=False)
                                .agg(
                                    최근월매출=("매출액", "sum"),
                                    최근월출고횟수=("출고횟수", "sum"),
                                )
                            )

                            prev_c = (
                                item_cust[item_cust["월"] == prev_month]
                                .groupby("거래처", as_index=False)
                                .agg(
                                    직전월매출=("매출액", "sum"),
                                )
                            ) if prev_month else pd.DataFrame(columns=["거래처", "직전월매출"])

                            cust_summary = first_c.merge(last_c, on="거래처", how="outer").fillna(0)
                            cust_summary["거래처"] = cust_summary["거래처"].astype(str).str.strip()
                            cust_summary = cust_summary.merge(recent_c, on="거래처", how="left")
                            cust_summary = cust_summary.merge(prev_c, on="거래처", how="left")
                            cust_summary = cust_summary.fillna(0)

                            cust_summary["증가금액"] = cust_summary["후반부_평균매출"] - cust_summary["전반부_평균매출"]
                            cust_summary["증가율(%)"] = np.where(
                                cust_summary["전반부_평균매출"] > 0,
                                ((cust_summary["후반부_평균매출"] - cust_summary["전반부_평균매출"]) / cust_summary["전반부_평균매출"]) * 100,
                                0
                            )
                            cust_summary["최근월환산매출"] = np.where(
                                month_progress_ratio > 0,
                                cust_summary["최근월매출"] / month_progress_ratio,
                                cust_summary["최근월매출"]
                            )
                            cust_summary["최근월증가금액"] = np.maximum(0, cust_summary["최근월환산매출"] - cust_summary["직전월매출"])
                            cust_summary["최근월증가율(%)"] = np.where(
                                cust_summary["직전월매출"] > 0,
                                ((cust_summary["최근월환산매출"] - cust_summary["직전월매출"]) / cust_summary["직전월매출"]) * 100,
                                np.where(cust_summary["최근월환산매출"] > 0, 100.0, 0.0)
                            )

                            slope_map = (
                                item_cust.sort_values(["거래처", "월"])
                                .groupby("거래처")["매출액"]
                                .apply(lambda s: calc_slope(s.tolist()))
                                .reset_index(name="최근기울기")
                            )
                            active_map = (
                                item_cust.groupby("거래처")["매출액"]
                                .apply(lambda s: int((pd.to_numeric(s, errors="coerce").fillna(0) > 0).sum()))
                                .reset_index(name="지속출고개월수")
                            )

                            cust_summary = cust_summary.merge(slope_map, on="거래처", how="left")
                            cust_summary = cust_summary.merge(active_map, on="거래처", how="left")
                            cust_summary["증가원인"] = cust_summary.apply(infer_customer_item_growth_reason, axis=1)
                            cust_summary["AI분석"] = cust_summary.apply(infer_ai_growth_analysis, axis=1)

                            cust_summary = cust_summary.sort_values(
                                ["최근월증가금액", "최근월증가율(%)", "증가금액", "최근기울기"],
                                ascending=[False, False, False, False]
                            ).reset_index(drop=True)
                            cust_summary["순위"] = range(1, len(cust_summary) + 1)

                            st.markdown("#### 업체별 월판매 현황")
                            customer_options = cust_summary.sort_values("순위")["거래처"].dropna().astype(str).str.strip().tolist()

                            if len(customer_options) > 0:
                                selected_customer = st.session_state.get("growth_item_customer_select_v2", customer_options[0])
                                if selected_customer not in customer_options:
                                    selected_customer = customer_options[0]
                                selected_row = cust_summary[
                                    cust_summary["거래처"].astype(str).str.strip() == str(selected_customer).strip()
                                ].copy()
                                customer_metrics = [
                                    ("순위", "-"),
                                    ("최근월증가금액", "-"),
                                    ("최근월증가율", "-"),
                                    ("지속출고개월수", "-"),
                                ]
                                if not selected_row.empty:
                                    sr = selected_row.iloc[0]
                                    customer_metrics = [
                                        ("순위", f"{int(sr['순위']):,}"),
                                        ("최근월증가금액", f"{int(sr['최근월증가금액']):,} 원"),
                                        ("최근월증가율", f"{float(sr['최근월증가율(%)']):,.1f}%"),
                                        ("지속출고개월수", f"{int(sr['지속출고개월수']):,} 개월"),
                                    ]

                                selected_customer = render_balanced_select_metric_row(
                                    "업체 선택",
                                    customer_options,
                                    "growth_item_customer_select_v2",
                                    customer_metrics,
                                    index=customer_options.index(selected_customer) if selected_customer in customer_options else 0,
                                    select_ratio=2.8,
                                    metric_ratio=1.0,
                                )

                                selected_customer = str(selected_customer).strip()
                                st.markdown(f"#### {selected_item} / {selected_customer} 월별 판매 추이")

                                selected_customer_month = item_cust.copy()
                                selected_customer_month["거래처"] = selected_customer_month["거래처"].astype(str).str.strip()
                                selected_customer_month = selected_customer_month[
                                    selected_customer_month["거래처"] == selected_customer
                                ].copy()

                                if not common_month_axis.empty:
                                    selected_customer_sales = align_monthly_series(
                                        common_month_axis,
                                        selected_customer_month[["월", "매출액"]].copy() if not selected_customer_month.empty else pd.DataFrame(columns=["월", "매출액"]),
                                        "매출액"
                                    )
                                    selected_customer_qty = align_monthly_series(
                                        common_month_axis,
                                        selected_customer_month[["월", "출고량"]].copy() if (not selected_customer_month.empty and "출고량" in selected_customer_month.columns) else pd.DataFrame(columns=["월", "출고량"]),
                                        "출고량"
                                    )

                                    fig_item_customer = go.Figure()

                                    fig_item_customer.add_trace(go.Bar(
                                        x=selected_customer_qty["날짜축"],
                                        y=selected_customer_qty["출고량"],
                                        name="판매량(M2)",
                                        marker_color="rgba(54, 162, 235, 0.55)",
                                        text=[f"{v:,.1f}" if pd.notna(v) and v != 0 else "" for v in selected_customer_qty["출고량"]],
                                        textposition="outside",
                                        yaxis="y2",
                                        hovertemplate="월: %{x|%Y-%m}<br>판매량: %{y:,.1f} M2<extra></extra>",
                                    ))

                                    fig_item_customer.add_trace(go.Scatter(
                                        x=selected_customer_sales["날짜축"],
                                        y=selected_customer_sales["매출액"],
                                        mode="lines+markers+text",
                                        text=[sales_to_manwon_label(v) if pd.notna(v) and v != 0 else "" for v in selected_customer_sales["매출액"]],
                                        textposition="top center",
                                        name="매출액",
                                        line=dict(width=3, color="#ff5a3c"),
                                        marker=dict(size=8),
                                        cliponaxis=False,
                                        hovertemplate="월: %{x|%Y-%m}<br>매출액: %{y:,.0f}원<br>만원: %{text}<extra></extra>",
                                    ))

                                    fig_item_customer.update_layout(
                                        title=f"{selected_item} / {selected_customer} 월별 판매 추이",
                                        height=430,
                                        hovermode="x unified",
                                        margin=dict(l=20, r=60, t=40, b=90),
                                        yaxis=dict(
                                            title="매출액(원)",
                                            tickformat=",",
                                            automargin=True
                                        ),
                                        yaxis2=dict(
                                            title="판매량(M2)",
                                            overlaying="y",
                                            side="right",
                                            tickformat=",.1f",
                                            automargin=True,
                                            showgrid=False
                                        ),
                                        legend=dict(
                                            orientation="h",
                                            yanchor="bottom",
                                            y=1.02,
                                            xanchor="right",
                                            x=1
                                        ),
                                        uniformtext_minsize=8,
                                        uniformtext_mode="hide",
                                    )

                                    fig_item_customer = add_year_month_axis(fig_item_customer, common_month_axis["날짜축"])
                                    render_plotly_chart(
                                        fig_item_customer,
                                        use_container_width=True,
                                        key=f"growth_item_customer_monthly_chart_{selected_item}_{selected_customer}_v2"
                                    )
                                else:
                                    st.info("선택한 업체의 해당 품목 판매금액 월별 데이터가 없습니다.")
                            else:
                                st.info("선택 가능한 업체가 없습니다.")

                            st.markdown("#### 업체별 증가현황 Data")
                            customer_display_cols = [
                                "순위", "거래처", "전반부_평균매출", "후반부_평균매출",
                                "증가금액", "증가율(%)",
                                "최근월매출", "직전월매출", "최근월환산매출",
                                "최근월증가금액", "최근월증가율(%)",
                                "최근월출고횟수", "지속출고개월수",
                                "AI분석", "증가원인"
                            ]
                            customer_display_cols = [c for c in customer_display_cols if c in cust_summary.columns]

                            clean_and_safe_display(
                                cust_summary[customer_display_cols],
                                pinned_cols=["순위", "거래처"],
                                text_cols=["거래처", "AI분석", "증가원인"],
                                height=None,
                                column_width_overrides={
                                    "순위": 55,
                                    "거래처": 145,
                                    "전반부_평균매출": 120,
                                    "후반부_평균매출": 120,
                                    "증가금액": 95,
                                    "증가율(%)": 85,
                                    "최근월매출": 95,
                                    "직전월매출": 95,
                                    "최근월환산매출": 105,
                                    "최근월증가금액": 105,
                                    "최근월증가율(%)": 95,
                                    "최근월출고횟수": 95,
                                    "지속출고개월수": 95,
                                    "AI분석": 300,
                                    "증가원인": 320,
                                },
                            )

                            cust_export_df = cust_summary[customer_display_cols].copy()
                            cust_csv = cust_export_df.to_csv(index=False, encoding="utf-8-sig").encode("utf-8-sig")
                            st.download_button(
                                "📥 선택 품목 업체 증가현황 CSV 다운로드",
                                data=cust_csv,
                                file_name=f"매출증가_업체현황_{selected_item}.csv",
                                mime="text/csv",
                                key="download_growth_customer_csv"
                            )

                            st.markdown("#### 선택 품목 원자료")
                            selected_item_raw = safe_make_product_label(q.copy())
                            selected_item_raw["거래처"] = selected_item_raw["거래처"].astype(str).str.strip()
                            selected_item_raw["품목표시"] = selected_item_raw["품목표시"].astype(str).str.strip()

                            selected_item_raw = selected_item_raw[
                                (selected_item_raw["품목표시"] == str(selected_item).strip()) &
                                (selected_item_raw["거래처"] == str(selected_customer).strip())
                            ].copy()

                            if "날짜" in selected_item_raw.columns:
                                selected_item_raw = selected_item_raw.sort_values("날짜", ascending=False)

                            raw_cols = [c for c in [
                                "날짜", "거래처", "품목코드", "품목표시",
                                "점착제코드", "가로폭(mm)", "수량(M2)", "단가(원/M2)", "금액(원)", "비고"
                            ] if c in selected_item_raw.columns]

                            if selected_item_raw.empty:
                                st.info("선택한 품목 + 업체의 원자료가 없습니다.")
                            else:
                                clean_and_safe_display(
                                    selected_item_raw[raw_cols],
                                    pinned_cols=["날짜", "거래처", "품목코드"],
                                    text_cols=["날짜", "거래처", "품목코드", "품목표시", "점착제코드", "비고"],
                                    column_width_overrides={
                                        "날짜": 95,
                                        "거래처": 140,
                                        "품목코드": 140,
                                        "품목표시": 220,
                                        "점착제코드": 90,
                                        "가로폭(mm)": 85,
                                        "수량(M2)": 95,
                                        "단가(원/M2)": 95,
                                        "금액(원)": 105,
                                        "비고": 220,
                                    }
                                )
                        else:
                            st.info("업체별 증가현황 데이터가 없습니다.")

if active_main_tab == "🗂️ 원자료":
    if lazy_tabs_enabled and lazy_active_tab != "🗂️ 원자료":
        st.caption("고속 모드에서 이 탭은 선택 시 계산합니다.")
    else:
            st.subheader("원자료(필터 적용됨)")
            if not filters_ready:
                st.info(filter_wait_message)
                st.stop()
            raw_priority_cols = [
                "날짜", "거래처", "담당부서", "영업담당부서", "담당자", "재단구분",
                "품목코드", "점착제코드", "점착제명", "기준폭", "가로폭(mm)", "길이(m)", "수량(M2)", "가로폭이력",
                "단가(원/M2)", "금액(원)", "최근날짜", "최근단가", "비고"
            ]
            raw_cols = [c for c in raw_priority_cols if c in q.columns and c != "품목명(공식)"]
            raw_cols += [c for c in q.columns if c not in raw_cols and c != "품목명(공식)"]

            raw_display_df = q[raw_cols].copy()
            if "날짜" in raw_display_df.columns:
                raw_display_df = raw_display_df.sort_values("날짜", ascending=False)
            raw_total_rows = len(raw_display_df)
            raw_preview_limit = 5000
            if raw_total_rows > raw_preview_limit:
                st.caption(f"속도 최적화를 위해 상위 {raw_preview_limit:,}행만 표시합니다. 전체 {raw_total_rows:,}행은 CSV로 내려받을 수 있습니다.")
                raw_csv = raw_display_df.to_csv(index=False, encoding="utf-8-sig").encode("utf-8-sig")
                st.download_button(
                    "📥 원자료 전체 CSV 다운로드",
                    data=raw_csv,
                    file_name="원자료_필터결과.csv",
                    mime="text/csv",
                    key="download_raw_data_csv",
                )
                raw_display_df = raw_display_df.head(raw_preview_limit)
            else:
                st.caption(f"필터 적용 원자료 {raw_total_rows:,}행")

            clean_and_safe_display(
                raw_display_df,
                pinned_cols=["거래처", "품목코드"],
                text_cols=["거래처", "품목코드", "점착제코드", "점착제명", "재단구분", "가로폭이력", "최근날짜", "월", "비고", "담당부서", "영업담당부서", "담당자"],
                column_width_overrides={
                    "날짜": 95,
                    "거래처": 120,
                    "담당부서": 110,
                    "영업담당부서": 120,
                    "담당자": 95,
                    "재단구분": 90,
                    "품목코드": 145,
                    "품목표시": 220,
                    "점착제코드": 95,
                    "점착제명": 120,
                    "기준폭": 90,
                    "가로폭(mm)": 90,
                    "길이(m)": 90,
                    "가로폭이력": 220,
                    "수량(M2)": 90,
                    "단가(원/M2)": 95,
                    "금액(원)": 95,
                    "최근날짜": 95,
                    "최근단가": 85,
                    "비고": 220,
                },
            )
