"""가계부 CSV/엑셀 파일을 읽어 요약표와 그래프를 만드는 스크립트.

사용법:
    python analyze.py 내파일.csv
    python analyze.py 내파일.xlsx --out 결과폴더

필요한 열: 날짜, 금액
있으면 쓰는 열: 분류(없으면 '미분류'), 구분(수입/지출, 없으면 모두 지출로 봅니다)
"""
import argparse
import logging
import sys
from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib import font_manager
from matplotlib.ticker import FuncFormatter
import pandas as pd

logging.getLogger("matplotlib.font_manager").setLevel(logging.ERROR)

# ---------------------------------------------------------------- 한글 글꼴
# 운영체제마다 들어 있는 한글 글꼴이 달라서, 있는 것 중 첫 번째를 씁니다.
KOREAN_FONTS = [
    "Malgun Gothic",        # 윈도우
    "AppleGothic", "Apple SD Gothic Neo",  # 맥
    "NanumGothic", "NanumBarunGothic",
    "Noto Sans CJK KR", "Noto Sans KR",
    "WenQuanYi Zen Hei",    # 리눅스 기본 패키지에 흔히 있음
]


def set_korean_font():
    installed = {f.name for f in font_manager.fontManager.ttflist}
    for name in KOREAN_FONTS:
        if name in installed:
            plt.rcParams["font.family"] = name
            plt.rcParams["axes.unicode_minus"] = False  # 음수 기호 깨짐 방지
            return name
    print("경고: 한글 글꼴을 찾지 못했습니다. 그래프의 한글이 깨질 수 있습니다.\n"
          "      나눔고딕(NanumGothic) 등을 설치한 뒤 다시 실행해 주세요.",
          file=sys.stderr)
    return None


# ---------------------------------------------------------------- 색과 모양
BLUE = "#257de0"
TEXT = "#191919"
TEXT_SUB = "#666666"
GRID = "#e5e5e5"


def style_axes(ax):
    for side in ("top", "right", "left"):
        ax.spines[side].set_visible(False)
    ax.spines["bottom"].set_color(GRID)
    ax.tick_params(colors=TEXT_SUB, length=0)
    ax.set_axisbelow(True)


def won(x, _=None):
    """금액을 '12만' 처럼 짧게 표시합니다."""
    if abs(x) >= 10_000:
        return f"{x / 10_000:,.0f}만"
    return f"{x:,.0f}"


# ---------------------------------------------------------------- 데이터 읽기
def load(path: Path) -> pd.DataFrame:
    if path.suffix.lower() in (".xlsx", ".xls"):
        df = pd.read_excel(path)
    else:
        df = None
        for enc in ("utf-8-sig", "cp949"):  # 엑셀에서 저장한 CSV는 cp949인 경우가 많습니다
            try:
                df = pd.read_csv(path, encoding=enc)
                break
            except UnicodeDecodeError:
                continue
        if df is None:
            sys.exit("파일 인코딩을 읽지 못했습니다. UTF-8로 저장해 주세요.")

    df.columns = [str(c).strip() for c in df.columns]
    missing = [c for c in ("날짜", "금액") if c not in df.columns]
    if missing:
        sys.exit(f"필요한 열이 없습니다: {', '.join(missing)}\n현재 열: {', '.join(df.columns)}")

    df["날짜"] = pd.to_datetime(df["날짜"], errors="coerce")
    df["금액"] = pd.to_numeric(
        df["금액"].astype(str).str.replace(r"[,원\s]", "", regex=True), errors="coerce")
    bad = df["날짜"].isna() | df["금액"].isna()
    if bad.any():
        print(f"알림: 날짜나 금액을 읽을 수 없는 {bad.sum()}행은 건너뜁니다.")
    df = df[~bad].copy()

    if "분류" not in df.columns:
        df["분류"] = "미분류"
    df["분류"] = df["분류"].fillna("미분류")
    if "구분" not in df.columns:
        df["구분"] = "지출"
    df["월"] = df["날짜"].dt.to_period("M").astype(str)
    return df


# ---------------------------------------------------------------- 그래프
def chart_monthly(spend: pd.DataFrame, out: Path):
    monthly = spend.groupby("월")["금액"].sum()
    fig, ax = plt.subplots(figsize=(8, 4.5), dpi=150)
    bars = ax.bar(monthly.index, monthly.values, width=0.55, color=BLUE)
    ax.bar_label(bars, labels=[won(v) + "원" for v in monthly.values],
                 padding=4, color=TEXT, fontsize=9)
    ax.yaxis.set_major_formatter(FuncFormatter(won))
    ax.grid(axis="y", color=GRID, linewidth=0.8)
    style_axes(ax)
    ax.set_title("월별 지출 합계", loc="left", fontsize=14, color=TEXT, pad=14)
    ax.set_ylim(0, monthly.max() * 1.15)
    fig.tight_layout()
    fig.savefig(out)
    plt.close(fig)


def chart_category(spend: pd.DataFrame, out: Path):
    cat = spend.groupby("분류")["금액"].sum().sort_values()
    total = cat.sum()
    fig, ax = plt.subplots(figsize=(8, 0.5 * len(cat) + 1.4), dpi=150)
    bars = ax.barh(cat.index, cat.values, height=0.6, color=BLUE)
    ax.bar_label(bars, labels=[f"{won(v)}원 ({v / total:.0%})" for v in cat.values],
                 padding=4, color=TEXT, fontsize=9)
    ax.set_xticks([])  # 막대마다 금액이 적혀 있어 아래 눈금은 생략합니다
    style_axes(ax)
    ax.spines["bottom"].set_visible(False)
    ax.tick_params(axis="y", colors=TEXT)
    ax.set_title("분류별 지출 (전체 기간)", loc="left", fontsize=14, color=TEXT, pad=14)
    ax.set_xlim(0, cat.max() * 1.3)
    fig.tight_layout()
    fig.savefig(out)
    plt.close(fig)


# ---------------------------------------------------------------- 요약표
def write_summary(df: pd.DataFrame, spend: pd.DataFrame, out: Path):
    by_month = spend.pivot_table(index="분류", columns="월", values="금액",
                                 aggfunc="sum", fill_value=0)
    by_month["합계"] = by_month.sum(axis=1)
    by_month = by_month.sort_values("합계", ascending=False)
    by_month.loc["합계"] = by_month.sum()

    income = df[df["구분"] == "수입"].groupby("월")["금액"].sum()
    expense = spend.groupby("월")["금액"].sum()
    flow = pd.DataFrame({"수입": income, "지출": expense}).fillna(0)
    flow["남은 돈"] = flow["수입"] - flow["지출"]

    with pd.ExcelWriter(out, engine="openpyxl") as xw:
        flow.to_excel(xw, sheet_name="월별 수입·지출")
        by_month.to_excel(xw, sheet_name="분류×월 지출")
        cols = ["날짜", "분류", "내용", "금액"] if "내용" in spend else ["날짜", "분류", "금액"]
        top10 = spend.sort_values("금액", ascending=False).head(10)[cols].copy()
        top10["날짜"] = top10["날짜"].dt.strftime("%Y-%m-%d")
        top10.to_excel(xw, sheet_name="큰 지출 TOP10", index=False)
        for ws in xw.book.worksheets:
            ws.column_dimensions["A"].width = 14
            for row in ws.iter_rows(min_row=2):
                for c in row:
                    if isinstance(c.value, (int, float)):
                        c.number_format = "#,##0"
    return flow


def main():
    p = argparse.ArgumentParser(description="가계부 파일을 요약하고 그래프를 만듭니다.")
    p.add_argument("file", type=Path, help="CSV 또는 엑셀(.xlsx) 파일")
    p.add_argument("--out", type=Path, default=Path("결과"), help="결과를 저장할 폴더 (기본: 결과)")
    a = p.parse_args()

    if not a.file.exists():
        sys.exit(f"파일이 없습니다: {a.file}")
    set_korean_font()
    df = load(a.file)
    spend = df[df["구분"] != "수입"]
    if spend.empty:
        sys.exit("지출 데이터가 없습니다.")

    a.out.mkdir(parents=True, exist_ok=True)
    chart_monthly(spend, a.out / "월별_지출.png")
    chart_category(spend, a.out / "분류별_지출.png")
    flow = write_summary(df, spend, a.out / "요약.xlsx")

    print(f"\n기간: {df['날짜'].min():%Y-%m-%d} ~ {df['날짜'].max():%Y-%m-%d} ({len(df)}건)")
    print(f"총 지출: {spend['금액'].sum():,.0f}원 / 월평균 {spend.groupby('월')['금액'].sum().mean():,.0f}원")
    top = spend.groupby("분류")["금액"].sum().sort_values(ascending=False)
    print(f"가장 많이 쓴 분류: {top.index[0]} ({top.iloc[0]:,.0f}원)")
    if flow["수입"].sum() > 0:
        print(f"총 수입 {flow['수입'].sum():,.0f}원 중 남은 돈 {flow['남은 돈'].sum():,.0f}원")
    print(f"\n결과 저장 위치: {a.out.resolve()}")
    for f in ("월별_지출.png", "분류별_지출.png", "요약.xlsx"):
        print(f"  - {f}")


if __name__ == "__main__":
    main()
