from io import BytesIO
from pathlib import Path

import streamlit as st
import pandas as pd
import plotly.graph_objects as go
import openpyxl
import numpy as np

_DATA_XLSX = "핵심상품_성장일지.xlsx"


def _find_workbook_on_disk() -> Path | None:
    """스크립트 폴더부터 위로 올라가며 엑셀 파일을 찾는다 (최대 15단계)."""
    cur = Path(__file__).resolve().parent
    for _ in range(15):
        candidate = cur / _DATA_XLSX
        if candidate.is_file():
            return candidate
        parent = cur.parent
        if parent == cur:
            break
        cur = parent
    return None


def _df_from_workbook(wb):
    ws = wb.active
    h = [c.value for c in ws[1]]
    df = pd.DataFrame(list(ws.iter_rows(min_row=2, values_only=True)), columns=h)
    df["날짜"] = pd.to_datetime(df["시작날짜"])
    return df

st.set_page_config(
    page_title="순위를 가장 빠르게 올린 ROAS는 몇 %였을까?",
    page_icon="📈", layout="wide"
)

st.markdown("""
<style>
    header[data-testid="stHeader"] { display:none !important; }
    .stAppToolbar { display:none !important; }
    #MainMenu { visibility:hidden !important; }
    footer { visibility:hidden !important; }
    .block-container { padding:2rem 2.5rem 4rem !important; max-width:1100px !important; }
    .stApp { background-color:#f8f9fa !important; }
    div[data-testid="stSidebar"] > div { background-color:#fff; border-right:1px solid #e9ecef; }

    .page-head {
      border-bottom: 2px solid #dee2e6;
      padding-bottom: 14px;
      margin: 0 0 20px 0;
    }
    .page-title { font-size:24px; font-weight:800; color:#212529; margin:0; line-height:1.35; }

    .kpi-card  { background:#fff; border:1px solid #e9ecef; border-radius:12px;
                 padding:16px 20px; margin-bottom:8px; }
    .kpi-label { font-size:11px; color:#868e96; margin-bottom:4px; }
    .kpi-value { font-size:24px; font-weight:800; margin-bottom:4px; line-height:1; }
    .kpi-desc  { font-size:11px; color:#868e96; }
    .kpi-badge { display:inline-block; font-size:10px; font-weight:700;
                 padding:2px 9px; border-radius:20px; margin-top:6px; }

    .chart-card  { background:#fff; border:1px solid #e9ecef; border-radius:12px;
                   padding:16px 18px; margin-bottom:12px; }
    .chart-title { font-size:13px; font-weight:700; color:#212529; margin-bottom:3px; }
    .chart-sub   { font-size:11px; color:#868e96; margin-bottom:4px; }
    .view-badge  { display:inline-block; font-size:10px; font-weight:700;
                   padding:2px 9px; border-radius:20px; margin-bottom:6px;
                   background:#f1f3f5; color:#495057; }

    .chart-summary {
      margin-top: 12px;
      padding: 12px 14px;
      background: #fff;
      border: 1px solid #e9ecef;
      border-radius: 10px;
      font-size: 12px;
      color: #495057;
      line-height: 1.65;
      box-shadow: 0 1px 2px rgba(0,0,0,0.04);
    }
    .chart-summary-label {
      display: block;
      font-size: 10px;
      font-weight: 700;
      letter-spacing: 0.05em;
      color: #868e96;
      margin-bottom: 6px;
    }

    .tl3-wrap {
      margin-top: 36px;
      padding: 0;
      background: #fff;
      border-radius: 16px;
      border: 1px solid #e9ecef;
      box-shadow: 0 6px 22px rgba(25, 113, 194, 0.07);
      overflow: hidden;
    }
    .tl3-accent {
      height: 4px;
      background: linear-gradient(90deg, #1971c2 0%, #4dabf7 100%);
    }
    .tl3-inner { padding: 18px 22px 20px; }
    .tl3-kicker {
      display: flex;
      align-items: center;
      justify-content: space-between;
      flex-wrap: wrap;
      gap: 8px;
      margin-bottom: 14px;
    }
    .tl3-badge {
      font-size: 11px;
      font-weight: 800;
      letter-spacing: 0.18em;
      color: #fff;
      background: #1971c2;
      padding: 6px 14px;
      border-radius: 6px;
    }
    .tl3-os {
      font-size: 10px;
      font-weight: 700;
      letter-spacing: 0.1em;
      color: #868e96;
    }
    .tl3-line {
      display: flex;
      gap: 12px;
      align-items: flex-start;
      padding: 13px 14px;
      margin-bottom: 8px;
      background: #f8fafc;
      border-radius: 12px;
      border: 1px solid #e9ecef;
      font-size: 14px;
      font-weight: 500;
      color: #343a40;
      line-height: 1.65;
    }
    .tl3-line:last-child { margin-bottom: 0; }
    .tl3-n {
      flex-shrink: 0;
      width: 28px;
      height: 28px;
      border-radius: 8px;
      background: #e7f1ff;
      color: #1971c2;
      font-size: 13px;
      font-weight: 800;
      text-align: center;
      line-height: 28px;
    }
    .tl3-line strong { color: #1864ab; font-weight: 800; }

    .sec-divider { font-size:11px; font-weight:700; letter-spacing:.05em; color:#adb5bd;
                   padding-bottom:8px; border-bottom:1px solid #e9ecef;
                   margin:24px 0 14px; }
</style>
""", unsafe_allow_html=True)

# ── 데이터 로드 ──────────────────────────────────────────────
@st.cache_data
def load_data_from_path(path_str: str):
    wb = openpyxl.load_workbook(path_str, read_only=False, data_only=False)
    return _df_from_workbook(wb)


_disk_path = _find_workbook_on_disk()
if _disk_path is not None:
    df = load_data_from_path(str(_disk_path))
else:
    st.warning(
        f"폴더 안에서 `{_DATA_XLSX}` 를 찾지 못했어요. "
        "엑셀을 프로젝트 상위 폴더에 두거나, 아래에서 파일을 직접 선택해 주세요."
    )
    _up = st.file_uploader("엑셀 파일 선택 (.xlsx)", type=["xlsx"], key="growth_xlsx")
    if _up is None:
        st.info("위에서 `.xlsx` 파일을 고르면 분석 화면이 나와요.")
        st.stop()
    _wb = openpyxl.load_workbook(BytesIO(_up.getvalue()), read_only=False, data_only=False)
    df = _df_from_workbook(_wb)

# ── ROAS 집계 ─────────────────────────────────────────────────
roas_grp = df.groupby("목표ROAS(%)").agg(
    주수=("순위", "count"),
    순위_평균=("순위", "mean"),
).reset_index().sort_values("목표ROAS(%)")

roas_grp["순위_기울기"] = roas_grp["순위_평균"].diff().abs().fillna(0)
roas_grp["누적_기울기"] = roas_grp["순위_기울기"].cumsum()
roas_grp["효율"] = roas_grp["순위_기울기"] / 50  # ROAS 100% 당 상승폭 (구간 간격 50%)
roas_grp["이전순위"] = roas_grp["순위_평균"].shift(1)

# 최적 구간
best_idx   = roas_grp["순위_기울기"].idxmax()
best_roas  = int(roas_grp.loc[best_idx, "목표ROAS(%)"])
best_slope = roas_grp.loc[best_idx, "순위_기울기"]
best_rank  = roas_grp.loc[best_idx, "순위_평균"]

ROAS_LABELS = [f"{int(r)}%" for r in roas_grp["목표ROAS(%)"]]

# ── 차트 공통 스타일 ──────────────────────────────────────────
PLOT_BG    = "rgba(0,0,0,0)"
PAPER_BG   = "rgba(0,0,0,0)"
FONT_COLOR = "#495057"
GRID_COLOR = "rgba(180,180,180,0.15)"
BLUE_HL    = "#1971c2"
BLUE_DIM   = "rgba(55,138,221,0.22)"

def base_layout(h=280, yaxis=None, xaxis=None, **kw):
    """yaxis/xaxis는 기본값에 병합해 전달 (update_layout에 yaxis를 두 번 넣지 않도록)."""
    ydef = dict(gridcolor=GRID_COLOR, zeroline=False)
    if yaxis:
        ydef = {**ydef, **yaxis}
    xdef = dict(showgrid=False, zeroline=False)
    if xaxis:
        xdef = {**xdef, **xaxis}
    showlegend = kw.pop("showlegend", False)
    margin = dict(l=10, r=10, t=10, b=10)
    _m = kw.pop("margin", None)
    if isinstance(_m, dict):
        margin = {**margin, **_m}
    return dict(
        plot_bgcolor=PLOT_BG, paper_bgcolor=PAPER_BG,
        font=dict(family="Arial", size=11, color=FONT_COLOR),
        margin=margin,
        showlegend=showlegend,
        height=h,
        xaxis=xdef,
        yaxis=ydef,
        **kw
    )

def bar_colors(series, highlight_val):
    return [BLUE_HL if int(v) == int(highlight_val) else BLUE_DIM for v in series]

# ── 사이드바 ──────────────────────────────────────────────────
with st.sidebar:
    st.markdown("### 심갈량 OS")
    st.markdown('<p style="font-size:12px;color:#868e96;margin-top:-8px;">핵심상품 · 성장일지</p>',
                unsafe_allow_html=True)
    st.markdown("---")
    st.markdown("**분석 주제**")
    st.markdown("""
    <div style="font-size:12px;color:#1971c2;font-weight:700;
                padding:7px 10px;background:#dbe9ff;border-radius:8px;margin-bottom:4px;">
      📈 주제 01 · 순위상승 최적 ROAS
    </div>
    """, unsafe_allow_html=True)
    st.markdown("---")
    st.markdown("""
    <p style="font-size:12px;color:#495057;line-height:1.8;">
    기간: 2025-12-29 ~ 2026-12-21<br>
    총 52주 · ROAS 구간 14개<br><br>
    데이터: 핵심상품_성장일지.xlsx<br>
    (시트 첫 행 기준 자동 로드)
    </p>
    """, unsafe_allow_html=True)

# ── 페이지 헤더(주제 한 줄만) ─────────────────────────────────
st.markdown(
    '<div class="page-head">'
    '<div class="page-title">순위를 가장 빠르게 올린<br>ROAS는 몇 %였을까?</div>'
    "</div>",
    unsafe_allow_html=True,
)

# ── KPI 카드 3개 ──────────────────────────────────────────────
k1, k2, k3 = st.columns(3)
with k1:
    st.markdown(f"""
    <div class="kpi-card" style="border-left:4px solid #1971c2;">
      <div class="kpi-label">순위상승 최적 ROAS</div>
      <div class="kpi-value" style="color:#1971c2;">{best_roas}%</div>
      <span class="kpi-badge" style="background:#dbe9ff;color:#1971c2;">상승폭 최대 구간</span>
    </div>""", unsafe_allow_html=True)
with k2:
    st.markdown(f"""
    <div class="kpi-card" style="border-left:4px solid #12b886;">
      <div class="kpi-label">{best_roas}% 진입 후 평균 순위</div>
      <div class="kpi-value" style="color:#0ca678;">{best_rank:.0f}위</div>
      <span class="kpi-badge" style="background:#d3f9d8;color:#0ca678;">최대 순위 도약</span>
    </div>""", unsafe_allow_html=True)
with k3:
    eff_zone = "650~750%"
    st.markdown(f"""
    <div class="kpi-card" style="border-left:4px solid #e67700;">
      <div class="kpi-label">상승 효율 집중 구간</div>
      <div class="kpi-value" style="color:#e67700;">{eff_zone}</div>
      <span class="kpi-badge" style="background:#fff3bf;color:#e67700;">효율 집중 구간</span>
    </div>""", unsafe_allow_html=True)

# ── 관점별 차트 렌더링 ────────────────────────────────────────
def render_chart(title, sub, badge, fig, summary: str):
    st.markdown('<div class="chart-card">', unsafe_allow_html=True)
    st.markdown(f'<span class="view-badge">{badge}</span>', unsafe_allow_html=True)
    st.markdown(f'<div class="chart-title">{title}</div>', unsafe_allow_html=True)
    st.markdown(f'<div class="chart-sub">{sub}</div>', unsafe_allow_html=True)
    st.plotly_chart(fig, use_container_width=True, config={"displayModeBar": False})
    st.markdown(
        f'<div class="chart-summary">'
        f'<span class="chart-summary-label">핵심요약</span>'
        f"{summary}"
        f"</div>",
        unsafe_allow_html=True,
    )
    st.markdown("</div>", unsafe_allow_html=True)

# 6개 관점 항상 표시 (2열 그리드)
pairs = ["관점 1", "관점 2", "관점 3", "관점 4", "관점 5", "관점 6"]
_roas_max_eff = int(roas_grp.loc[roas_grp["효율"].idxmax(), "목표ROAS(%)"])
_cum_last = float(roas_grp["누적_기울기"].iloc[-1])

for i in range(0, len(pairs), 2):
    chunk = pairs[i:i+2]
    cols = st.columns(len(chunk)) if len(chunk) < 2 else st.columns(2)

    for col, view_key in zip(cols, chunk):
        with col:

            # ── 관점 1: 상승폭 단독 막대 ──
            if view_key == "관점 1":
                fig = go.Figure(go.Bar(
                    x=ROAS_LABELS,
                    y=roas_grp["순위_기울기"],
                    marker_color=bar_colors(roas_grp["목표ROAS(%)"], best_roas),
                    marker_line_width=0,
                ))
                fig.update_traces(marker_cornerradius=4)
                fig.update_layout(**base_layout(
                    yaxis=dict(title="순위 상승폭 (위)", gridcolor=GRID_COLOR)))
                render_chart(
                    "구간별 순위 상승폭",
                    "각 ROAS 구간 진입 시 직전 대비 순위가 몇 위 올랐나",
                    "관점 1 · 상승폭 절대값",
                    fig,
                    summary=(
                        f"<strong>{best_roas}%</strong> 구간에서 직전 구간 대비 순위 상승폭이 "
                        f"약 <strong>{best_slope:.0f}위</strong>로 가장 커요. "
                        "막대가 높을수록 그 ROAS로 넘어갔을 때 순위가 크게 뛴 구간입니다."
                    ),
                )

            # ── 관점 2: 순위 흐름 꺾은선 ──
            elif view_key == "관점 2":
                pt_colors = [BLUE_HL if int(r) == best_roas else "#378ADD"
                             for r in roas_grp["목표ROAS(%)"]]
                pt_sizes  = [12 if int(r) == best_roas else 5
                             for r in roas_grp["목표ROAS(%)"]]
                pt_symbols= ["star" if int(r) == best_roas else "circle"
                             for r in roas_grp["목표ROAS(%)"]]
                fig = go.Figure(go.Scatter(
                    x=ROAS_LABELS, y=roas_grp["순위_평균"],
                    mode="lines+markers",
                    line=dict(color="rgba(55,138,221,0.6)", width=2.5),
                    fill="tozeroy", fillcolor="rgba(55,138,221,0.08)",
                    marker=dict(color=pt_colors, size=pt_sizes, symbol=pt_symbols),
                ))
                fig.update_layout(**base_layout(
                    yaxis=dict(title="평균 순위 (위)", autorange="reversed",
                               gridcolor=GRID_COLOR, range=[52, 0])))
                render_chart(
                    "ROAS별 평균 순위 추이 — 흐름과 변곡점",
                    "각 구간에서 머문 순위 평균 · 기울기가 가파를수록 효율 높음",
                    "관점 2 · 순위 흐름",
                    fig,
                    summary=(
                        "ROAS가 올라갈수록 평균 순위(숫자가 작을수록 상위)는 전반적으로 좋아지는 흐름이에요. "
                        f"별 표시는 상승폭이 가장 컸던 <strong>{best_roas}%</strong> 구간입니다."
                    ),
                )

            # ── 관점 3: 투자 효율 ──
            elif view_key == "관점 3":
                eff_colors = []
                for e in roas_grp["효율"]:
                    if e >= 0.12:   eff_colors.append(BLUE_HL)
                    elif e >= 0.08: eff_colors.append("rgba(55,138,221,0.55)")
                    else:           eff_colors.append(BLUE_DIM)
                fig = go.Figure(go.Bar(
                    x=ROAS_LABELS,
                    y=roas_grp["효율"],
                    marker_color=eff_colors,
                    marker_line_width=0,
                ))
                fig.update_traces(marker_cornerradius=4)
                fig.update_layout(**base_layout(
                    yaxis=dict(title="순위상승 / ROAS 100%",
                               gridcolor=GRID_COLOR)))
                render_chart(
                    "ROAS 100% 올릴 때마다 순위가 몇 위 올랐나",
                    "광고비 1단위당 순위 상승 효율 — 투자 대비 순위 효과",
                    "관점 3 · 투자 효율",
                    fig,
                    summary=(
                        "ROAS 구간을 넓힐 때 순위가 얼마나 효율적으로 좋아졌는지(상승폭 기준)를 막대로 본 거예요. "
                        f"이번 데이터에서는 <strong>{_roas_max_eff}%</strong> 부근에서 막대가 가장 높게 나옵니다."
                    ),
                )

            # ── 관점 4: 누적 상승 ──
            elif view_key == "관점 4":
                pt_colors2= [BLUE_HL if int(r) == best_roas else "#378ADD"
                              for r in roas_grp["목표ROAS(%)"]]
                pt_sizes2 = [12 if int(r) == best_roas else 5
                              for r in roas_grp["목표ROAS(%)"]]
                fig = go.Figure(go.Scatter(
                    x=ROAS_LABELS, y=roas_grp["누적_기울기"],
                    mode="lines+markers",
                    line=dict(color="rgba(55,138,221,0.6)", width=2.5),
                    fill="tozeroy",
                    fillcolor="rgba(55,138,221,0.1)",
                    marker=dict(color=pt_colors2, size=pt_sizes2),
                ))
                fig.update_layout(**base_layout(
                    yaxis=dict(title="누적 순위 상승폭 (위)", gridcolor=GRID_COLOR)))
                render_chart(
                    "구간별 누적 순위 상승폭",
                    "350%에서 시작해 각 구간까지 누적된 총 상승폭",
                    "관점 4 · 누적 상승",
                    fig,
                    summary=(
                        "앞 구간들의 상승폭을 계속 더한 누적 그래프예요. "
                        f"마지막 구간까지 합치면 약 <strong>{_cum_last:.0f}위</strong>까지 쌓인 상태로 보면 됩니다."
                    ),
                )

            # ── 관점 5: 진입 전후 비교 ──
            elif view_key == "관점 5":
                valid = roas_grp.dropna(subset=["이전순위"])
                x5 = [f"{int(r)}%" for r in valid["목표ROAS(%)"]]
                fig = go.Figure()
                fig.add_trace(go.Bar(
                    name="진입 전 순위",
                    x=x5,
                    y=valid["이전순위"],
                    marker_color="rgba(55,138,221,0.18)",
                    marker_line_width=0,
                ))
                fig.add_trace(go.Bar(
                    name="진입 후 순위",
                    x=x5,
                    y=valid["순위_평균"],
                    marker_color=[BLUE_HL if int(r) == best_roas else "rgba(55,138,221,0.55)"
                                  for r in valid["목표ROAS(%)"]],
                    marker_line_width=0,
                ))
                fig.update_traces(marker_cornerradius=3)
                fig.update_layout(**base_layout(
                    showlegend=True,
                    legend=dict(
                        font=dict(size=10),
                        orientation="h",
                        x=0.5,
                        xanchor="center",
                        y=1.14,
                        yanchor="top",
                    ),
                    margin=dict(l=10, r=10, t=56, b=10),
                    barmode="group",
                    yaxis=dict(title="순위 (위)", autorange="reversed",
                               gridcolor=GRID_COLOR, range=[52, 0])))
                render_chart(
                    "ROAS 구간 진입 전후 순위 비교",
                    "진입 전(이전 구간) vs 진입 후(해당 구간) — 낙차가 클수록 효과 큼",
                    "관점 5 · 진입 전후 비교",
                    fig,
                    summary=(
                        "연한 막대는 진입 전 순위, 진한 막대는 진입 후 순위예요. "
                        "진입 후가 더 아래(숫자가 더 작음)일수록 그 구간에서 순위가 잘 오른 거고, "
                        "두 막대 간격이 클수록 체감 효과가 큽니다."
                    ),
                )

            # ── 관점 6: 산점도 ──
            elif view_key == "관점 6":
                fig = go.Figure()
                for _, row in roas_grp.iterrows():
                    r = row["목표ROAS(%)"]
                    is_best = int(r) == best_roas
                    rank_val = row["순위_평균"]
                    slope_val= row["순위_기울기"]
                    color = BLUE_HL if is_best else (
                        "rgba(29,158,117,0.65)" if rank_val <= 5
                        else "rgba(55,138,221,0.45)"
                    )
                    fig.add_trace(go.Scatter(
                        x=[slope_val], y=[rank_val],
                        mode="markers+text",
                        marker=dict(
                            color=color, size=14 if is_best else 9,
                            line=dict(
                                color="#fff" if is_best else "rgba(0,0,0,0)",
                                width=2 if is_best else 0,
                            )
                        ),
                        text=[f"{int(r)}%"],
                        textposition="top center",
                        textfont=dict(size=8,
                                      color=BLUE_HL if is_best else "#868e96"),
                        hovertemplate=f"{int(r)}%<br>상승폭: {slope_val:.1f}위<br>평균순위: {rank_val:.1f}위<extra></extra>",
                    ))
                fig.update_layout(**base_layout(
                    yaxis=dict(title="도달 순위 (낮을수록 좋음)",
                               autorange="reversed",
                               gridcolor=GRID_COLOR, range=[52, 0]),
                    xaxis=dict(title="구간 상승폭 (클수록 좋음) →",
                               showgrid=True, gridcolor=GRID_COLOR)))
                render_chart(
                    "상승폭 × 도달순위 산점도 — 최적점은 어디?",
                    "X=상승폭 클수록 좋음 · Y=순위 낮을수록 좋음 · 오른쪽 위가 이상적",
                    "관점 6 · 산점도",
                    fig,
                    summary=(
                        "가로는 구간 상승폭, 세로는 그때의 평균 순위예요. "
                        "<strong>오른쪽·위</strong>로 갈수록 ‘많이 올랐는데 순위도 좋다’에 가깝습니다. "
                        f"강조된 점은 상승폭이 가장 큰 <strong>{best_roas}%</strong> 구간이에요."
                    ),
                )

# ── 3줄 요약(페이지 하단) ────────────────────────────────────
_roas_min = int(roas_grp["목표ROAS(%)"].iloc[0])
_roas_max = int(roas_grp["목표ROAS(%)"].iloc[-1])
_n_roas = len(roas_grp)
st.markdown(
    f"""
<div class="tl3-wrap">
  <div class="tl3-accent"></div>
  <div class="tl3-inner">
    <div class="tl3-kicker">
      <span class="tl3-badge">3줄 요약</span>
      <span class="tl3-os">심갈량 OS</span>
    </div>
    <div class="tl3-line">
      <span class="tl3-n">1</span>
      <div>
        목표 ROAS <strong>{_roas_min}% ~ {_roas_max}%</strong>를 <strong>{_n_roas}개 구간</strong>으로 나눠
        위 차트들처럼 같은 데이터를 여러 각도에서 본 거예요.
      </div>
    </div>
    <div class="tl3-line">
      <span class="tl3-n">2</span>
      <div>
        직전 구간 대비 <strong>한 번에</strong> 순위가 가장 많이 오른 구간은 <strong>{best_roas}%</strong>이고,
        상승폭은 약 <strong>{best_slope:.1f}위</strong> · 그때 평균 순위는 <strong>{best_rank:.0f}위</strong>예요.
      </div>
    </div>
    <div class="tl3-line">
      <span class="tl3-n">3</span>
      <div>
        투자 효율은 <strong>{_roas_max_eff}%</strong> 부근이 가장 높고, 누적 순위 상승은
        <strong>{_cum_last:.0f}위</strong>까지 — <strong>상승폭·효율·누적</strong>을 같이 보고 목표 ROAS를 정하면 돼요.
      </div>
    </div>
  </div>
</div>
""",
    unsafe_allow_html=True,
)
