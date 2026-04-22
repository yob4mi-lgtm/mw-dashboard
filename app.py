# -*- coding: utf-8 -*-
"""
MW 모형 기반 주거 수요 분석 대시보드 (Dark Mode, Slim)
- 종속변수(Y): 점유면적
- 독립변수(X): dummy1 ~ dummy5
- OLS 회귀분석 (statsmodels, 상수항 제외)
- 필터: 기초지자체 + 점유형태 (상단 크게 배치)
- P-value 소수 5자리
"""

import os
import numpy as np
import pandas as pd
import streamlit as st
import statsmodels.api as sm

# ---------------- 페이지 설정 ----------------
st.set_page_config(
    page_title="MW 모형 주거 수요 분석 대시보드",
    page_icon="🏠",
    layout="wide",
    initial_sidebar_state="collapsed",
)

# ---------------- 다크모드 스타일 ----------------
DARK_CSS = """
<style>
/* 전체 배경 */
.stApp, [data-testid="stAppViewContainer"] {
    background-color: #0E1117 !important;
    color: #F5F5F5 !important;
}
/* 사이드바 숨김 (사용 안 함) */
[data-testid="stSidebar"] { display: none !important; }
[data-testid="collapsedControl"] { display: none !important; }

/* 헤더 */
[data-testid="stHeader"] { background: rgba(14, 17, 23, 0.0); }
/* 제목/텍스트 */
h1, h2, h3, h4, h5, h6, p, span, label, div {
    color: #F5F5F5;
}

/* === 필터 박스 (메인 상단) === */
.filter-box {
    background: linear-gradient(135deg, #1A2234 0%, #1F2838 100%);
    border: 1px solid #3A4254;
    border-radius: 14px;
    padding: 22px 26px 10px 26px;
    margin-bottom: 18px;
    box-shadow: 0 4px 14px rgba(0,0,0,0.25);
}
.filter-title {
    color: #6EC1FF !important;
    font-size: 1.05rem !important;
    font-weight: 700 !important;
    letter-spacing: 0.5px;
    margin-bottom: 14px;
}

/* 필터 라벨 — 크고 또렷하게 */
.main label, .main label p,
[data-testid="stForm"] label p {
    color: #FFFFFF !important;
    font-weight: 700 !important;
    font-size: 1.05rem !important;
    margin-bottom: 8px !important;
}

/* Multiselect/selectbox 위젯 본체 — 크게 */
[data-baseweb="select"] > div,
.stMultiSelect div[data-baseweb="select"] > div,
.stSelectbox div[data-baseweb="select"] > div {
    background-color: #242B3A !important;
    border: 2px solid #3A4254 !important;
    color: #FFFFFF !important;
    min-height: 58px !important;
    font-size: 1.05rem !important;
    border-radius: 10px !important;
}
[data-baseweb="select"] > div:hover,
.stMultiSelect div[data-baseweb="select"] > div:hover,
.stSelectbox div[data-baseweb="select"] > div:hover {
    border-color: #6EC1FF !important;
}

/* 위젯 내부 모든 텍스트 흰색 */
[data-baseweb="select"] *,
[data-baseweb="tag"] *,
[data-baseweb="popover"] *,
[data-baseweb="menu"] * {
    color: #FFFFFF !important;
}

/* 멀티셀렉트 칩(tag) — 큼직하게 */
[data-baseweb="tag"] {
    background-color: #2F6FB5 !important;
    color: #FFFFFF !important;
    border: none !important;
    height: auto !important;
    padding: 4px 10px !important;
    font-size: 0.95rem !important;
    margin: 3px !important;
}
[data-baseweb="tag"] span {
    color: #FFFFFF !important;
    font-weight: 600 !important;
}

/* 드롭다운 열렸을 때 옵션 — 큼직하게 */
[data-baseweb="popover"] [role="listbox"] {
    background-color: #1A1F2B !important;
    max-height: 420px !important;
}
[data-baseweb="popover"] [role="option"] {
    background-color: #1A1F2B !important;
    color: #FFFFFF !important;
    padding: 12px 16px !important;
    font-size: 1.02rem !important;
}
[data-baseweb="popover"] [role="option"]:hover {
    background-color: #2F6FB5 !important;
}
/* 선택된 옵션 체크마크 강조 */
[data-baseweb="popover"] [role="option"][aria-selected="true"] {
    background-color: #234566 !important;
}

/* Placeholder */
input::placeholder, [data-baseweb="select"] input::placeholder {
    color: #9BA4B5 !important;
    font-size: 1rem !important;
}

/* 데이터프레임 */
[data-testid="stDataFrame"] {
    background-color: #1A1F2B;
    border-radius: 8px;
}
/* Expander */
[data-testid="stExpander"] {
    background-color: #1A1F2B;
    border: 1px solid #2A2F3C;
    border-radius: 8px;
}
/* 메트릭 카드 */
[data-testid="stMetric"] {
    background-color: #1A1F2B;
    padding: 14px 18px;
    border-radius: 12px;
    border: 1px solid #2A2F3C;
}
[data-testid="stMetricLabel"] p { color: #C9D1E0 !important; font-size: 0.85rem; }
[data-testid="stMetricValue"] { color: #6EC1FF !important; }
/* Alert */
[data-testid="stAlert"] {
    background-color: #2A2F3C;
    color: #FFD97A;
    border-left: 4px solid #FFB020;
}
/* Divider */
hr { border-color: #2A2F3C !important; }
/* Caption */
.stCaption, [data-testid="stCaptionContainer"] p { color: #C9D1E0 !important; }
</style>
"""
st.markdown(DARK_CSS, unsafe_allow_html=True)


# ---------------- 상수 ----------------
DATA_PATH_PARQUET = os.path.join(os.path.dirname(__file__), "data.parquet")
DATA_PATH_XLSX = os.path.join(os.path.dirname(__file__), "data.xlsx")
SHEET_NAME = "MW"
Y_COL = "점유면적"
X_COLS = ["dummy1", "dummy2", "dummy3", "dummy4", "dummy5"]
# R의 lm()과 동일하게 회귀변수(y + X)에서만 결측치 제거
MODEL_COLS = X_COLS + [Y_COL]


# ---------------- 데이터 로드 ----------------
@st.cache_data(show_spinner=True)
def load_data() -> pd.DataFrame:
    # Parquet 우선 로드 (훨씬 빠르고 작음), 없으면 xlsx 폴백
    if os.path.exists(DATA_PATH_PARQUET):
        df = pd.read_parquet(DATA_PATH_PARQUET)
    else:
        df = pd.read_excel(DATA_PATH_XLSX, sheet_name=SHEET_NAME)
    for c in X_COLS:
        df[c] = pd.to_numeric(df[c], errors="coerce")
    df[Y_COL] = pd.to_numeric(df[Y_COL], errors="coerce")
    # 회귀변수(y+X)만 결측 제거 → R lm()과 동일 (11,680행 유지)
    df = df.dropna(subset=MODEL_COLS).reset_index(drop=True)
    # 점유형태는 필터용. NaN은 -1(=미상)으로 보존해 회귀표본에서 제외하지 않음
    df["점유형태"] = df["점유형태"].fillna(-1).astype(int)
    return df


try:
    df_raw = load_data()
except Exception as e:
    st.error(f"데이터 로드 중 오류가 발생했습니다: {e}")
    st.stop()


# ---------------- 헤더 ----------------
st.title("🏠 MW 모형 기반 주거 수요 분석 대시보드")
st.caption(
    "종속변수: **점유면적** | 독립변수: **dummy1 ~ dummy5** | 모델: **OLS (상수항 제외)**"
)


# ---------------- 분석범위 필터 (메인 상단, 큼직하게) ----------------
ALL_LABEL = "전체"

st.markdown('<div class="filter-box">', unsafe_allow_html=True)
st.markdown('<div class="filter-title">🔍 분석 범위 설정</div>', unsafe_allow_html=True)

f1, f2 = st.columns([3, 1])

with f1:
    # 시군구 결측치는 필터 목록에서 제외 (회귀표본에는 유지)
    basis_list = sorted(df_raw["시군구"].dropna().unique().tolist())
    basis_options = [ALL_LABEL] + basis_list
    selected_basis = st.multiselect(
        "기초지자체 (시·군·구)",
        options=basis_options,
        default=[ALL_LABEL],
        placeholder="지자체를 선택하세요 (다중 선택 가능)",
    )

with f2:
    occupancy_choice = st.selectbox(
        "점유형태",
        options=[1, 2, 3],
        index=2,
        format_func=lambda x: {1: "1. 자가", 2: "2. 임대", 3: "3. 전체"}[x],
    )

st.markdown('</div>', unsafe_allow_html=True)


# ---------------- 데이터 필터링 ----------------
df = df_raw.copy()

# 기초지자체 필터 — '전체'면 시군구 NaN도 포함 (R lm() 기본값과 동일)
if ALL_LABEL not in selected_basis and len(selected_basis) > 0:
    df = df[df["시군구"].isin([b for b in selected_basis if b != ALL_LABEL])]

# 점유형태 필터 — 1/2 선택 시에만 필터, '3. 전체'는 NaN(=-1) 포함
if occupancy_choice in (1, 2):
    df = df[df["점유형태"] == int(occupancy_choice)]


# ---------------- 예외 처리 ----------------
n = len(df)
MIN_SAMPLES = len(X_COLS) + 1
if n < MIN_SAMPLES:
    st.warning("⚠️ 데이터가 부족하여 분석을 진행할 수 없습니다.")
    st.stop()

X_check = df[X_COLS]
zero_var_cols = [c for c in X_COLS if X_check[c].nunique() < 2]
if len(zero_var_cols) == len(X_COLS):
    st.warning("⚠️ 데이터가 부족하여 분석을 진행할 수 없습니다. (모든 독립변수의 분산이 0)")
    st.stop()


# ---------------- OLS 회귀분석 (상수항 제외) ----------------
X = df[X_COLS].astype(float)
y = df[Y_COL].astype(float)

try:
    model = sm.OLS(y, X).fit()
except Exception as e:
    st.error(f"회귀분석 중 오류가 발생했습니다: {e}")
    st.stop()


# ---------------- 모델 요약 ----------------
st.subheader("📋 회귀분석 결과 요약 (상수항 제외)")

# R lm()과 호환되는 비중심(uncentered) R² 계산
# R²_uncentered = 1 - SSE / SS_total(원점 기준)
sse = float(np.sum((y - model.predict(X)) ** 2))
ss_tot_uncentered = float(np.sum(y ** 2))
r2_uncentered = 1 - sse / ss_tot_uncentered if ss_tot_uncentered > 0 else np.nan
# Adjusted uncentered R²: 1 - (1 - R²)*(n)/(n - k) (상수항 없을 때 R 관례)
n_obs = int(model.nobs)
k = len(X_COLS)
adj_r2_uncentered = 1 - (1 - r2_uncentered) * n_obs / (n_obs - k) if (n_obs - k) > 0 else np.nan
# R과 동일한 F-stat (상수항 없는 모형 기준): (SS_model / k) / (SSE / (n-k))
ss_model_unc = ss_tot_uncentered - sse
f_stat_r = (ss_model_unc / k) / (sse / (n_obs - k)) if (n_obs - k) > 0 else np.nan

colA, colB, colC, colD, colE = st.columns(5)
colA.metric("N (표본수)", f"{n_obs:,}")
colB.metric("R² (R호환)", f"{r2_uncentered:.4f}", help="R lm()의 Multiple R-squared와 동일 (비중심 기준)")
colC.metric("Adj. R² (R호환)", f"{adj_r2_uncentered:.4f}")
colD.metric("F-statistic", f"{f_stat_r:,.2f}", help=f"df = ({k}, {n_obs-k})")
colE.metric("Residual SE", f"{np.sqrt(model.mse_resid):.2f}")

with st.expander("ℹ️ R 호환 R² vs Python(statsmodels) 기본 R² 차이"):
    st.markdown(
        f"""
        - **R lm() 기본값 (비중심 R²)**: `{r2_uncentered:.4f}` — 상수항 없는 모형에서 원점 기준으로 계산
        - **statsmodels 기본값 (중심 R²)**: `{model.rsquared:.4f}` — 평균 기준으로 계산
        - 두 값 모두 **계수·표준오차·t값·p값은 완전히 동일**합니다. R² 공식만 다를 뿐이에요.
        - 본 대시보드는 **R 결과와 일치하도록 비중심 R²를 우선 표시**합니다.
        """
    )

# 계수 표
coef_df = pd.DataFrame(
    {
        "변수": model.params.index,
        "회귀계수(Coef.)": model.params.values,
        "표준오차(Std.Err)": model.bse.values,
        "t-value": model.tvalues.values,
        "P-value": model.pvalues.values,
        "[0.025 (95% CI)": model.conf_int()[0].values,
        "0.975] (95% CI)": model.conf_int()[1].values,
    }
)


def highlight_pvalue(val):
    try:
        v = float(val)
    except Exception:
        return ""
    if v < 0.001:
        return "background-color: #1f77b4; color: white; font-weight: bold;"
    elif v < 0.05:
        return "background-color: #3A6EA5; color: white; font-weight: bold;"
    elif v < 0.1:
        return "background-color: #7A6B2E; color: white;"
    return ""


styled = (
    coef_df.style.format(
        {
            "회귀계수(Coef.)": "{:,.4f}",
            "표준오차(Std.Err)": "{:,.4f}",
            "t-value": "{:,.3f}",
            "P-value": "{:,.5f}",
            "[0.025 (95% CI)": "{:,.4f}",
            "0.975] (95% CI)": "{:,.4f}",
        }
    )
    .map(highlight_pvalue, subset=["P-value"])
    .set_properties(
        **{
            "background-color": "#1A1F2B",
            "color": "#F5F5F5",
            "border-color": "#2A2F3C",
        }
    )
)

st.dataframe(styled, width="stretch", hide_index=True)
st.caption("🎨 P-value 색상: **진파랑** p<0.001 / **파랑** p<0.05 / **카키** p<0.1")

with st.expander("📑 전체 statsmodels 요약 보기"):
    st.text(model.summary().as_text())


# ---------------- 데이터 미리보기 ----------------
with st.expander("🗂 필터링된 원본 데이터 (상위 200행)"):
    st.dataframe(
        df[["시군구", "점유형태"] + X_COLS + [Y_COL]].head(200),
        width="stretch",
        hide_index=True,
    )

st.markdown("---")
st.caption("© MW 모형 주거 수요 분석 대시보드 | Dark Mode | OLS (no-intercept) | Streamlit + statsmodels")
