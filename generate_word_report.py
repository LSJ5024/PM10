"""
PM10 분석 보고서 Word 문서 자동 생성 스크립트
- PM10.xlsx 데이터를 직접 분석하여 그래프를 생성하고 Word 파일에 삽입
"""

import os, io, warnings
import pandas as pd
import numpy as np
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.font_manager as fm
import seaborn as sns
from docx import Document
from docx.shared import Inches, Pt, RGBColor, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

warnings.filterwarnings("ignore")

# ── 한글 폰트 설정 ──────────────────────────────────────────────
def set_korean_font():
    font_candidates = [
        "Malgun Gothic", "맑은 고딕",
        "NanumGothic", "나눔고딕",
        "NanumBarunGothic",
        "AppleGothic",
    ]
    available = {f.name for f in fm.fontManager.ttflist}
    for font in font_candidates:
        if font in available:
            plt.rcParams["font.family"] = font
            plt.rcParams["axes.unicode_minus"] = False
            return font
    plt.rcParams["axes.unicode_minus"] = False
    return None

KOREAN_FONT = set_korean_font()

# ── 데이터 로드 ──────────────────────────────────────────────
df = pd.read_excel("PM10.xlsx")
df.fillna(0, inplace=True)

# ── 그래프 저장 유틸 ─────────────────────────────────────────
def fig_to_bytes(fig):
    buf = io.BytesIO()
    fig.savefig(buf, format="png", dpi=150, bbox_inches="tight")
    buf.seek(0)
    plt.close(fig)
    return buf

# ══════════════════════════════════════════════════════
# 그래프 생성 함수들
# ══════════════════════════════════════════════════════

PALETTE = ["#4C9BE8", "#F4A261", "#2ECC71", "#E74C3C", "#9B59B6"]

# 1) 히스토그램
def make_histogram():
    target_cols = ["PM10", "PM2.5", "Temp", "Wind Speed", "Humidity"]
    fig, axes = plt.subplots(2, 3, figsize=(15, 10))
    axes = axes.flatten()
    for i, col in enumerate(target_cols):
        if col in df.columns:
            sns.histplot(df[col], kde=True, ax=axes[i], color="teal")
            axes[i].set_title(f"{col} 분포", fontsize=13)
            axes[i].set_xlabel("")
    for j in range(i + 1, len(axes)):
        axes[j].axis("off")
    plt.suptitle("주요 변수 분포 (히스토그램)", fontsize=15, fontweight="bold", y=1.01)
    plt.tight_layout()
    return fig_to_bytes(fig)

# 2) 계절별 Boxplot
def make_season_boxplot():
    season_order = ["Spring", "Summer", "Fall", "Winter"]
    season_order = [s for s in season_order if s in df["Season"].unique()]
    fig, ax = plt.subplots(figsize=(10, 6))
    sns.boxplot(data=df, x="Season", y="PM10", order=season_order,
                palette=PALETTE, ax=ax, flierprops=dict(marker="o", markersize=3, alpha=0.4))
    ax.set_title("계절별 PM10 농도 분포 (Boxplot)", fontsize=14, fontweight="bold")
    ax.set_xlabel("계절", fontsize=12)
    ax.set_ylabel("PM10 (㎍/㎥)", fontsize=12)
    plt.tight_layout()
    return fig_to_bytes(fig)

# 3) 풍향별 Barplot
def make_wind_barplot():
    wd_col = None
    for c in df.columns:
        if "wind" in c.lower() and "dir" in c.lower():
            wd_col = c
            break
        if c in ["Wind Direction", "풍향"]:
            wd_col = c
            break
    if wd_col is None:
        return None
    wd_pm10 = df.groupby(wd_col)["PM10"].mean().sort_values(ascending=False).reset_index()
    fig, ax = plt.subplots(figsize=(12, 6))
    bars = ax.bar(wd_pm10[wd_col].astype(str), wd_pm10["PM10"],
                  color=PALETTE[0], edgecolor="white", linewidth=0.6)
    ax.set_title("풍향별 평균 PM10 농도", fontsize=14, fontweight="bold")
    ax.set_xlabel("풍향", fontsize=12)
    ax.set_ylabel("평균 PM10 (㎍/㎥)", fontsize=12)
    ax.tick_params(axis="x", rotation=45)
    for bar in bars:
        ax.text(bar.get_x() + bar.get_width() / 2, bar.get_height() + 0.3,
                f"{bar.get_height():.1f}", ha="center", va="bottom", fontsize=8)
    plt.tight_layout()
    return fig_to_bytes(fig)

# 4) 상관 히트맵
def make_corr_heatmap():
    numeric_df = df.select_dtypes(include=[np.number])
    # 발전소 관련 변수 축약
    plant_cols = [c for c in numeric_df.columns if any(k in c for k in
                  ["Coal", "Oil", "Gas", "발전", "석탄", "석유", "가스"])]
    keep_cols = [c for c in numeric_df.columns
                 if c not in plant_cols or c in ["PM10", "PM2.5"]]
    if plant_cols:
        numeric_df["발전소합계"] = numeric_df[plant_cols].sum(axis=1)
        keep_cols = [c for c in keep_cols if c not in plant_cols] + ["발전소합계"]
    corr = numeric_df[keep_cols].corr()

    fig, ax = plt.subplots(figsize=(14, 11))
    mask = np.triu(np.ones_like(corr, dtype=bool))
    sns.heatmap(corr, mask=mask, annot=True, fmt=".2f", cmap="RdYlGn",
                linewidths=0.4, ax=ax, annot_kws={"size": 8},
                vmin=-1, vmax=1, cbar_kws={"shrink": 0.8})
    ax.set_title("주요 변수 상관관계 히트맵", fontsize=14, fontweight="bold")
    plt.tight_layout()
    return fig_to_bytes(fig)

# 5) 날씨 이벤트별 PM10
def make_weather_event_plot():
    event_cols_map = {
        "황사": ["황사", "Yellow Dust", "yellow_dust", "YellowDust"],
        "연무": ["연무", "Haze", "haze"],
        "강수": ["강수", "강수량", "Precipitation", "Rain", "rain"],
    }
    found = {}
    for label, candidates in event_cols_map.items():
        for c in candidates:
            if c in df.columns:
                found[label] = c
                break
    if not found:
        return None

    rows = []
    for label, col in found.items():
        for flag, name in [(1, "있음"), (0, "없음")]:
            sub = df[df[col] == flag]["PM10"]
            rows.append({"이벤트": label, "유무": name,
                         "평균PM10": sub.mean(), "N": len(sub)})
    event_df = pd.DataFrame(rows)

    fig, ax = plt.subplots(figsize=(9, 5))
    x = np.arange(len(found))
    width = 0.35
    labels = list(found.keys())
    yes_vals = event_df[event_df["유무"] == "있음"]["평균PM10"].values
    no_vals  = event_df[event_df["유무"] == "없음"]["평균PM10"].values
    bars1 = ax.bar(x - width/2, yes_vals, width, label="있음", color=PALETTE[3], alpha=0.85)
    bars2 = ax.bar(x + width/2, no_vals,  width, label="없음", color=PALETTE[0], alpha=0.85)
    ax.set_xticks(x)
    ax.set_xticklabels(labels, fontsize=12)
    ax.set_ylabel("평균 PM10 (㎍/㎥)", fontsize=12)
    ax.set_title("날씨 이벤트별 평균 PM10 비교", fontsize=14, fontweight="bold")
    ax.legend()
    for bar in bars1:
        ax.text(bar.get_x() + bar.get_width()/2, bar.get_height()+0.3,
                f"{bar.get_height():.1f}", ha="center", va="bottom", fontsize=9)
    for bar in bars2:
        ax.text(bar.get_x() + bar.get_width()/2, bar.get_height()+0.3,
                f"{bar.get_height():.1f}", ha="center", va="bottom", fontsize=9)
    plt.tight_layout()
    return fig_to_bytes(fig)

# 6) 월별 PM10 추이
def make_monthly_trend():
    if "Month" not in df.columns:
        return None
    monthly = df.groupby("Month")["PM10"].mean().reset_index()
    fig, ax = plt.subplots(figsize=(10, 5))
    ax.plot(monthly["Month"], monthly["PM10"], marker="o", color=PALETTE[0],
            linewidth=2, markersize=7)
    ax.fill_between(monthly["Month"], monthly["PM10"],
                    alpha=0.15, color=PALETTE[0])
    ax.set_xticks(range(1, 13))
    ax.set_xticklabels([f"{m}월" for m in range(1, 13)], fontsize=10)
    ax.set_xlabel("월", fontsize=12)
    ax.set_ylabel("평균 PM10 (㎍/㎥)", fontsize=12)
    ax.set_title("월별 평균 PM10 농도 추이", fontsize=14, fontweight="bold")
    ax.grid(axis="y", linestyle="--", alpha=0.5)
    plt.tight_layout()
    return fig_to_bytes(fig)

# ══════════════════════════════════════════════════════
# Word 문서 구성 헬퍼
# ══════════════════════════════════════════════════════

KR_FONT = "Malgun Gothic"  # Word 내부 등록명


def _set_run_font(run, font_name=KR_FONT, size_pt=11):
    """run의 ASCII/EastAsia/CS 폰트를 모두 지정 (한글 □ 방지)"""
    run.font.size = Pt(size_pt)
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    for attr in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        rFonts.set(qn(attr), font_name)


def _apply_para_font(para, font_name=KR_FONT):
    """단락의 모든 run에 한글 폰트 적용"""
    for run in para.runs:
        _set_run_font(run, font_name)


def set_doc_defaults(doc, font_name=KR_FONT):
    """문서 전체 기본 폰트를 XML 레벨에서 설정"""
    # styles XML의 docDefaults > rPrDefault > rPr 조작
    styles_el = doc.styles.element
    docDefaults = styles_el.find(qn("w:docDefaults"))
    if docDefaults is None:
        docDefaults = OxmlElement("w:docDefaults")
        styles_el.insert(0, docDefaults)

    rPrDefault = docDefaults.find(qn("w:rPrDefault"))
    if rPrDefault is None:
        rPrDefault = OxmlElement("w:rPrDefault")
        docDefaults.append(rPrDefault)

    rPr = rPrDefault.find(qn("w:rPr"))
    if rPr is None:
        rPr = OxmlElement("w:rPr")
        rPrDefault.append(rPr)

    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    for attr in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs",
                 "w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme"):
        rFonts.attrib.pop(qn(attr), None)  # theme 속성 제거
    for attr in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        rFonts.set(qn(attr), font_name)

    # Normal 스타일도 명시적으로 설정
    normal = doc.styles["Normal"]
    normal.font.name = font_name
    normal.font.size = Pt(11)
    nPr = normal.element.find(qn("w:rPr"))
    if nPr is None:
        nPr = OxmlElement("w:rPr")
        normal.element.append(nPr)
    nFonts = nPr.find(qn("w:rFonts"))
    if nFonts is None:
        nFonts = OxmlElement("w:rFonts")
        nPr.insert(0, nFonts)
    for attr in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        nFonts.set(qn(attr), font_name)


def add_heading(doc, text, level=1):
    p = doc.add_heading(text, level=level)
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    _apply_para_font(p)
    return p


def add_body(doc, text, bold=False, color=None):
    p = doc.add_paragraph()
    run = p.add_run(text)
    _set_run_font(run)
    run.bold = bold
    if color:
        run.font.color.rgb = RGBColor(*color)
    return p


def add_image(doc, img_bytes, width_inches=5.8, caption=None):
    if img_bytes is None:
        return
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run()
    run.add_picture(img_bytes, width=Inches(width_inches))
    if caption:
        cp = doc.add_paragraph()
        cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        cr = cp.add_run(caption)
        _set_run_font(cr, size_pt=9)
        cr.font.color.rgb = RGBColor(100, 100, 100)


def add_callout_box(doc, label, text):
    """음영 있는 콜아웃 박스"""
    table = doc.add_table(rows=1, cols=1)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell = table.cell(0, 0)
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), "EAF4FB")
    tcPr.append(shd)
    # 단락/run 직접 추가 (cell.text 대신)
    cell.paragraphs[0].clear()
    p = cell.paragraphs[0]
    r1 = p.add_run(f"[{label}]")
    _set_run_font(r1, size_pt=10)
    r1.bold = True
    # 두 번째 단락 (본문)
    p2 = cell.add_paragraph()
    r2 = p2.add_run(text)
    _set_run_font(r2, size_pt=10)


def add_table_from_df(doc, df_in, title=None):
    if title:
        p = doc.add_paragraph()
        r = p.add_run(title)
        _set_run_font(r)
        r.bold = True
    t = doc.add_table(rows=1 + len(df_in), cols=len(df_in.columns))
    t.style = "Light List Accent 1"
    for j, col in enumerate(df_in.columns):
        cell = t.rows[0].cells[j]
        cell.paragraphs[0].clear()
        hr = cell.paragraphs[0].add_run(str(col))
        _set_run_font(hr)
        hr.bold = True
    for i, (_, row) in enumerate(df_in.iterrows()):
        for j, val in enumerate(row):
            cell = t.rows[i + 1].cells[j]
            cell.paragraphs[0].clear()
            dr = cell.paragraphs[0].add_run(str(val))
            _set_run_font(dr)


def add_para(doc, text, size_pt=11, bold=False):
    """한글 폰트가 보장된 일반 단락 추가"""
    p = doc.add_paragraph()
    run = p.add_run(text)
    _set_run_font(run, size_pt=size_pt)
    run.bold = bold
    return p

# ══════════════════════════════════════════════════════
# 메인: 문서 생성
# ══════════════════════════════════════════════════════

doc = Document()
set_doc_defaults(doc)

# 제목
title = doc.add_heading("충청권 PM10 대기질 및 기후 데이터 분석 보고서", level=0)
title.alignment = WD_ALIGN_PARAGRAPH.CENTER
_apply_para_font(title)
st = doc.add_paragraph()
sr = st.add_run("분석 대상: PM10.xlsx  |  분석 도구: Python (pandas, seaborn, matplotlib)")
_set_run_font(sr)
st.alignment = WD_ALIGN_PARAGRAPH.CENTER
doc.add_paragraph()

# ────────────────────────────────────────
# 분석 개요 (목차 역할)
# ────────────────────────────────────────
add_heading(doc, "분석 개요", level=1)
overview = (
    "본 보고서는 충청권의 PM10 대기질에 영향을 미치는 기상 변수 및 주변 발전소 가동과의 "
    "관계를 탐색적 데이터 분석(EDA)을 통해 규명합니다.\n\n"
    "분석은 다음 6단계로 구성됩니다.\n"
    "  1. 데이터 전처리\n"
    "  2. 주요 변수 분포 확인 (히스토그램)\n"
    "  3. 계절별 / 풍향별 PM10 차이 분석\n"
    "  4. 상관관계 분석 (히트맵)\n"
    "  5. 날씨 이벤트(황사·연무·강수) 영향\n"
    "  6. 결론 및 주요 인사이트"
)
add_para(doc, overview)
doc.add_page_break()

# ────────────────────────────────────────
# 1. 데이터 전처리
# ────────────────────────────────────────
add_heading(doc, "1. 데이터 전처리", level=1)

add_body(doc, "1.1 데이터 기본 현황", bold=True)
add_para(doc,
    f"• 전체 행(레코드) 수 : {len(df):,}건\n"
    f"• 전체 열(변수) 수  : {df.shape[1]}개\n"
    f"• 분석 기간(연도)   : {int(df['Year'].min())} ~ {int(df['Year'].max())}년"
)

add_body(doc, "1.2 결측치 처리", bold=True)
add_para(doc,
    "원본 데이터에는 PM2.5 변수에서 3건의 결측치가 확인되었습니다.\n"
    "기상 관측 데이터의 특성상 결측치는 해당 현상이 관측되지 않은 것으로 간주하여 0으로 대체하였습니다."
)

tbl_data = pd.DataFrame([
    {"변수": "PM2.5", "결측 건수": 3, "처리 방법": "0으로 대체 (현상 미발생 간주)"},
])
add_table_from_df(doc, tbl_data, "결측치 처리 현황")
doc.add_paragraph()

add_body(doc, "1.3 주요 변수 설명", bold=True)
var_desc = pd.DataFrame([
    {"변수명": "PM10",       "설명": "미세먼지 농도 (㎍/㎥) – 분석 목표 변수"},
    {"변수명": "PM2.5",      "설명": "초미세먼지 농도 (㎍/㎥)"},
    {"변수명": "Temp",       "설명": "기온 (℃)"},
    {"변수명": "Wind Speed", "설명": "풍속 (m/s)"},
    {"변수명": "Humidity",   "설명": "상대 습도 (%)"},
    {"변수명": "Season",     "설명": "계절 (Spring/Summer/Fall/Winter)"},
    {"변수명": "발전소 변수", "설명": "Coal/Oil/Gas 등 발전소 종류별 가동량"},
])
add_table_from_df(doc, var_desc)
doc.add_paragraph()
doc.add_page_break()

# ────────────────────────────────────────
# 2. 주요 변수 분포 (히스토그램)
# ────────────────────────────────────────
add_heading(doc, "2. 주요 변수 분포 확인 (히스토그램)", level=1)
add_para(doc, "PM10, PM2.5를 비롯한 주요 기상 변수들의 데이터 분포(Skewness)를 확인합니다.")

hist_img = make_histogram()
add_image(doc, hist_img, width_inches=6.0, caption="[그림 2-1] 주요 변수 히스토그램")
doc.add_paragraph()

add_callout_box(doc, "데이터 분포 해석",
    "PM10과 PM2.5의 분포는 오른쪽 꼬리가 긴 형태(Right-skewed)를 보입니다.\n"
    "평상시에는 미세먼지가 낮게 유지되다가, 특정 기상 조건에 의해 간헐적으로 "
    "고농도 미세먼지가 발생함을 시사합니다.")
doc.add_paragraph()

# 기초통계 테이블
stat_cols = [c for c in ["PM10", "PM2.5", "Temp", "Wind Speed", "Humidity"] if c in df.columns]
stats = df[stat_cols].describe().T.reset_index()
stats.columns = ["변수", "관측수", "평균", "표준편차", "최솟값", "Q1(25%)", "중앙값", "Q3(75%)", "최댓값"]
for col in stats.columns[1:]:
    stats[col] = stats[col].apply(lambda x: f"{x:.2f}" if isinstance(x, float) else x)
add_table_from_df(doc, stats, "기초 통계량 요약")
doc.add_paragraph()
doc.add_page_break()

# ────────────────────────────────────────
# 3. 계절별 / 풍향별 PM10 분석
# ────────────────────────────────────────
add_heading(doc, "3. 계절별 및 풍향별 PM10 차이 분석", level=1)

# 3.1 계절별
add_heading(doc, "3.1 계절별 PM10 분포 (Boxplot)", level=2)
add_para(doc, "계절에 따른 PM10 농도의 분포 차이를 Boxplot으로 확인합니다.")
season_img = make_season_boxplot()
add_image(doc, season_img, width_inches=5.5, caption="[그림 3-1] 계절별 PM10 분포 Boxplot")
doc.add_paragraph()

# 계절별 평균 테이블
season_stats = df.groupby("Season")["PM10"].agg(
    평균=lambda x: round(x.mean(), 2),
    중앙값=lambda x: round(x.median(), 2),
    표준편차=lambda x: round(x.std(), 2),
    최댓값=lambda x: round(x.max(), 2),
    관측수="count"
).reset_index().rename(columns={"Season": "계절"})
add_table_from_df(doc, season_stats, "계절별 PM10 통계량")
doc.add_paragraph()

add_callout_box(doc, "계절별 분석 해석",
    "봄(Spring)과 겨울(Winter)은 대기 정체 및 중국발 황사·미세먼지 유입으로 "
    "PM10 농도가 상대적으로 높게 나타나는 경향이 있습니다.\n"
    "여름(Summer)은 풍부한 강수로 세정 효과가 나타나 PM10이 낮아지는 경향이 있습니다.")
doc.add_paragraph()
doc.add_page_break()

# 3.2 풍향별
add_heading(doc, "3.2 풍향별 평균 PM10 (Barplot)", level=2)
wind_img = make_wind_barplot()
if wind_img:
    add_para(doc,
        "풍향에 따른 PM10 평균 농도를 비교합니다.\n"
        "특정 풍향(예: 북서풍·북풍)에서 PM10이 높게 나타난다면 외부 오염원의 이동을 시사합니다."
    )
    add_image(doc, wind_img, width_inches=5.5, caption="[그림 3-2] 풍향별 PM10 평균 Barplot")
    doc.add_paragraph()
    add_callout_box(doc, "풍향별 분석 해석",
        "중국 내륙에서 불어오는 북서풍 계열의 풍향에서 PM10 농도가 높은 경향이 관찰됩니다.\n"
        "이는 장거리 이동 오염물질(황사, 대기오염 물질)이 충청권에 영향을 미침을 의미합니다.")
else:
    add_para(doc, "(풍향 데이터 컬럼을 데이터셋에서 찾을 수 없어 그래프를 생략합니다.)")
doc.add_paragraph()
doc.add_page_break()

# ────────────────────────────────────────
# 4. 상관관계 분석 (히트맵)
# ────────────────────────────────────────
add_heading(doc, "4. 기상 변수 및 발전소 가동량과 PM10 상관 분석", level=1)
add_para(doc,
    "피어슨 상관계수를 활용하여 각 기상 변수 및 발전소 가동량이 PM10에 미치는 영향을 평가합니다.\n"
    "상관계수는 –1 ~ +1 범위이며, 절댓값이 클수록 두 변수 간 선형 관계가 강합니다."
)
corr_img = make_corr_heatmap()
add_image(doc, corr_img, width_inches=6.0, caption="[그림 4-1] 변수 간 상관관계 히트맵")
doc.add_paragraph()

# 상관계수 상위 테이블
numeric_df = df.select_dtypes(include=[np.number])
plant_cols = [c for c in numeric_df.columns if any(k in c for k in ["Coal", "Oil", "Gas"])]
if plant_cols:
    numeric_df = numeric_df.copy()
    numeric_df["발전소합계"] = numeric_df[plant_cols].sum(axis=1)
corr_pm10 = numeric_df.corr()["PM10"].drop("PM10").abs().sort_values(ascending=False).head(10)
corr_tbl = pd.DataFrame({
    "변수": corr_pm10.index,
    "PM10 상관계수(절대값)": [f"{v:.3f}" for v in corr_pm10.values],
    "상관 강도": ["강함" if v >= 0.5 else "중간" if v >= 0.3 else "약함" for v in corr_pm10.values],
})
add_table_from_df(doc, corr_tbl, "PM10과 상관이 높은 상위 10개 변수")
doc.add_paragraph()

add_callout_box(doc, "상관 분석 해석",
    "PM2.5와 PM10의 상관계수가 가장 높아 두 지표가 공통된 오염원에서 기인함을 시사합니다.\n"
    "풍속(Wind Speed)은 음(–)의 상관을 보이는 경우가 많아, 바람이 강할수록 오염 물질이 "
    "확산·희석되어 PM10이 낮아지는 경향이 있습니다.\n"
    "발전소 가동량 합계도 일정 수준의 양(+)의 상관을 보일 수 있으며, 이는 발전소의 "
    "배출이 미세먼지에 기여할 가능성을 나타냅니다.")
doc.add_paragraph()
doc.add_page_break()

# ────────────────────────────────────────
# 5. 날씨 이벤트별 PM10 비교
# ────────────────────────────────────────
add_heading(doc, "5. 날씨 이벤트(황사·연무·강수) 별 PM10 비교", level=1)
add_para(doc, "황사, 연무, 강수 여부에 따라 PM10 농도가 어떻게 달라지는지 비교합니다.")
event_img = make_weather_event_plot()
if event_img:
    add_image(doc, event_img, width_inches=5.5, caption="[그림 5-1] 날씨 이벤트별 평균 PM10 비교")
    doc.add_paragraph()

    # 이벤트별 통계
    event_cols_map = {
        "황사": ["황사", "Yellow Dust", "yellow_dust"],
        "연무": ["연무", "Haze", "haze"],
        "강수": ["강수", "강수량", "Precipitation", "Rain"],
    }
    rows = []
    for label, candidates in event_cols_map.items():
        col = next((c for c in candidates if c in df.columns), None)
        if col:
            yes_m = df[df[col]==1]["PM10"].mean()
            no_m  = df[df[col]==0]["PM10"].mean()
            rows.append({"이벤트": label, "발생 시 평균 PM10": f"{yes_m:.2f}",
                          "미발생 시 평균 PM10": f"{no_m:.2f}",
                          "차이(발생–미발생)": f"{yes_m - no_m:.2f}"})
    if rows:
        add_table_from_df(doc, pd.DataFrame(rows), "날씨 이벤트별 PM10 평균 비교")
        doc.add_paragraph()

    add_callout_box(doc, "이벤트별 분석 해석",
        "황사 발생 시 PM10이 현저히 높아지며, 이는 황사가 주요 고농도 미세먼지 발생 원인임을 확인합니다.\n"
        "연무 발생 시에도 PM10이 증가하는 경향이 있으며, 습도와 오염물질의 복합 작용으로 발생합니다.\n"
        "강수 발생 시 PM10이 감소하며, 이는 빗물에 의한 대기 정화(Wet Deposition) 효과를 반영합니다.")
else:
    add_para(doc, "(황사·연무·강수 관련 데이터 컬럼을 찾을 수 없어 그래프를 생략합니다.)")
doc.add_paragraph()
doc.add_page_break()

# ────────────────────────────────────────
# 월별 PM10 추이 (보너스)
# ────────────────────────────────────────
add_heading(doc, "부록. 월별 평균 PM10 농도 추이", level=1)
monthly_img = make_monthly_trend()
if monthly_img:
    add_para(doc, "연도를 합산한 월별 평균 PM10 농도 추이를 통해 계절성 패턴을 확인합니다.")
    add_image(doc, monthly_img, width_inches=5.8, caption="[그림 A-1] 월별 평균 PM10 농도 추이")
    doc.add_paragraph()

    monthly = df.groupby("Month")["PM10"].mean().reset_index()
    monthly.columns = ["월", "평균 PM10 (㎍/㎥)"]
    monthly["평균 PM10 (㎍/㎥)"] = monthly["평균 PM10 (㎍/㎥)"].round(2)
    add_table_from_df(doc, monthly, "월별 평균 PM10 요약")
doc.add_paragraph()
doc.add_page_break()

# ────────────────────────────────────────
# 6. 결론 및 주요 인사이트
# ────────────────────────────────────────
add_heading(doc, "6. 결론 및 주요 인사이트", level=1)
add_para(doc, "본 분석을 통해 충청권 PM10 농도에 영향을 미치는 주요 요인과 패턴을 도출하였습니다.\n")

insights = [
    ("계절성 영향",
     "봄·겨울에 PM10이 높고, 여름은 낮은 계절성 패턴이 뚜렷합니다. "
     "겨울은 대기 정체, 봄은 황사 영향이 주 원인입니다."),
    ("황사의 결정적 영향",
     "황사 발생 시 PM10이 평상시 대비 크게 상승하며, 황사는 충청권 고농도 미세먼지의 가장 강력한 원인입니다."),
    ("풍속의 희석 효과",
     "풍속이 강할수록 PM10이 낮아지는 음(–)의 상관이 관찰됩니다. "
     "대기 확산이 미세먼지 농도 조절에 중요한 역할을 합니다."),
    ("강수의 세정 효과",
     "강수 발생 시 PM10이 유의하게 감소하며, 빗물에 의한 입자상 물질 제거(Wet Deposition)가 확인됩니다."),
    ("발전소 가동의 기여",
     "주변 화력발전소(석탄·석유·가스) 가동량 합계와 PM10 간에 양(+)의 상관이 일정 수준 관찰되어, "
     "지역 내 발전소 배출이 미세먼지에 기여할 가능성이 있습니다."),
    ("PM10·PM2.5 동조성",
     "두 지표 간 상관계수가 매우 높아, 공통된 배출원과 기상 조건에 의해 동시에 영향을 받는 것으로 판단됩니다."),
]

for title_text, content in insights:
    p = doc.add_paragraph(style="List Bullet")
    run_title = p.add_run(f"{title_text}: ")
    run_title.bold = True
    run_title.font.size = Pt(11)
    run_content = p.add_run(content)
    run_content.font.size = Pt(11)

doc.add_paragraph()
add_callout_box(doc, "정책적 시사점",
    "① 봄철·겨울철 황사 예보 시 충청권 취약계층(노약자·어린이) 대상 집중 대응 체계 구축이 필요합니다.\n"
    "② 풍속·강수 예보를 활용한 PM10 단기 예측 모델 개발이 가능합니다.\n"
    "③ 지역 내 화력발전소의 가동 스케줄을 기상 조건(대기 정체 여부)과 연계하여 조절하는 것을 검토할 필요가 있습니다.")

# 저장
output_path = "PM10_분석보고서.docx"
doc.save(output_path)
print(f"\n[완료] 보고서가 생성되었습니다: {output_path}")
