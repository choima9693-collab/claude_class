"""삼성닷컴 냉장고 상품 모니터링 대시보드.

실행: streamlit run app.py
기획: 대시보드_UIUX_기획서.md
"""
import os
import re
from pathlib import Path

import pandas as pd
import plotly.graph_objects as go
import streamlit as st

BASE = Path(__file__).resolve().parent
CHANGE_LOG = BASE / "변경사항" / "변경사항.xlsx"

# 색은 대상에 고정한다 (필터를 바꿔도 유지)
TYPE_ORDER = ["1도어", "4도어", "2도어", "양문형", "기타(미표기)"]
TYPE_COLORS = {"1도어": "#257de0", "4도어": "#f47230", "2도어": "#00b894",
               "양문형": "#f2a600", "기타(미표기)": "#a3a3a3"}
SCATTER_COLORS = {"1도어": "#257de0", "4도어": "#f47230", "그 외": "#00b894"}
SELLER_COLORS = {"삼성닷컴": "#257de0", "11번가": "#f47230", "SSG": "#00b894", "쿠팡": "#f2a600"}
KIND_COLORS = {"신규": "#257de0", "단종": "#f47230"}
HIGH, LOW = "#ec4647", "#257de0"

ACCESSORY = r"병꽂이|선반|부품|모터|가스켓|패킹|호환|필터|서랍|손잡이"


# ── 파일 읽기 ───────────────────────────────────────────────
@st.cache_data(show_spinner=False)
def read_excel(path: str, mtime: float) -> pd.DataFrame:
    # mtime 은 캐시 키: 파일이 바뀌면 다시 읽는다
    df = pd.read_excel(path)
    df.columns = [str(c).strip() for c in df.columns]
    return df


def load(path) -> pd.DataFrame:
    return read_excel(str(path), os.path.getmtime(path))


def find_latest_db():
    dated = []
    for path in BASE.glob("*.xlsx"):
        m = re.match(r"삼성닷컴Product_DB_?(\d{4}_\d{2}_\d{2})(?:_(\d{6}))?\.xlsx$", path.name)
        if m:
            dated.append(((m.group(1), m.group(2) or "000000"), path))
    if dated:
        return max(dated)[1]
    others = [p for p in BASE.glob("삼성닷컴_ProductDB*.xlsx")]
    return max(others, key=os.path.getmtime) if others else None


# ── 가공 ────────────────────────────────────────────────────
def door_type(name: str) -> str:
    m = re.search(r"([124])도어|(양문형)", str(name))
    if not m:
        return "기타(미표기)"
    return f"{m.group(1)}도어" if m.group(1) else "양문형"


def total_liter(name: str, fallback) -> float | None:
    """상품명의 L 표기. '901/583L' 처럼 묶여 있으면 합산."""
    m = re.search(r"(\d+(?:\.\d+)?(?:/\d+(?:\.\d+)?)*)\s*L(?![A-Za-z])", str(name))
    if m:
        return sum(float(v) for v in m.group(1).split("/"))
    m = re.search(r"\d+(?:\.\d+)?", str(fallback))
    return float(m.group()) if m else None


def prepare_products(df: pd.DataFrame) -> pd.DataFrame:
    df = df.dropna(subset=["모델명"]).copy()
    df["모델명"] = df["모델명"].astype(str).str.strip()
    df = df.drop_duplicates("모델명")
    df["도어유형"] = [door_type(n) for n in df["상품명"]]
    df["총용량(L)"] = pd.to_numeric([total_liter(n, c) for n, c in zip(df["상품명"], df["용량"])])
    for col in ["가격", "별점", "리뷰"]:
        df[col] = pd.to_numeric(df[col], errors="coerce")
    df.loc[df["리뷰"].fillna(0) == 0, "별점"] = float("nan")      # 리뷰 없는 0점은 결측
    return df


def text(value) -> str:
    return "" if pd.isna(value) else str(value).strip()


def prepare_changes(df: pd.DataFrame, models: set) -> pd.DataFrame:
    df = df.copy()
    df = df.rename(columns={c: "변동" for c in df.columns if c.startswith("변동사항")})
    for col in ["날짜", "변동", "상품명", "모델명", "용량", "옵션"]:
        if col not in df.columns:
            df[col] = None
    df["날짜"] = [re.sub(r"\D", "", re.sub(r"\.0$", "", text(v)))[:8] for v in df["날짜"]]
    df = df[df["날짜"].str.len() == 8].copy()
    for col in ["변동", "상품명", "모델명", "용량", "옵션"]:
        df[col] = [text(v) for v in df[col]]
    df["점검일"] = pd.to_datetime(df["날짜"], format="%Y%m%d", errors="coerce")
    df["냉장고"] = [m in models or bool(re.search("냉장|냉동|김치", n))
                  for m, n in zip(df["모델명"], df["상품명"])]
    return df.dropna(subset=["점검일"]).drop_duplicates(["날짜", "변동", "모델명"])


def load_malls() -> pd.DataFrame:
    frames = []
    for path in BASE.glob("*/수집/*_data_*.xlsx"):
        if path.name.startswith("~$"):
            continue
        df = load(path).rename(columns={"대상_모델명": "대상모델", "대상_용량": "대상용량"})
        if "대상모델" not in df.columns:                      # SSG·쿠팡 형식
            df = df.rename(columns={"모델명": "대상모델", "용량": "대상용량"})
        if df.empty or "대상모델" not in df.columns:
            continue
        frames.append(df)
    if not frames:
        return pd.DataFrame()
    df = pd.concat(frames, ignore_index=True)
    for col in ["대상용량", "상품구분", "가격단위", "상품URL", "별점", "리뷰수"]:
        if col not in df.columns:
            df[col] = None
    df["대상모델"] = df["대상모델"].astype(str).str.strip()
    for col in ["할인가", "별점", "리뷰수"]:
        df[col] = pd.to_numeric(df[col], errors="coerce")
    # 쇼핑몰·모델별 가장 최근 수집분만, 같은 상품은 한 번만
    latest = df.groupby(["쇼핑몰", "대상모델"])["수집일자"].transform("max")
    return df[df["수집일자"] == latest].drop_duplicates(["쇼핑몰", "대상모델", "상품명", "할인가"])


def judge(row, samsung_price: dict) -> tuple:
    """(동일상품 여부, 일치 기준 또는 제외 사유)"""
    squash = lambda v: re.sub(r"[^0-9A-Z]", "", str(v).upper())
    name, model = str(row["상품명"]), row["대상모델"]
    if model.upper().startswith("SM-"):                       # 휴대폰: 기본 모델코드 + 용량
        capacity = squash(text(row["대상용량"]))
        if squash(model)[:7] not in squash(name):
            return False, "모델코드 불일치"
        if capacity and capacity not in squash(name):
            return False, "용량 불일치"
        basis = "기본모델+용량"
    else:
        if squash(model) not in squash(name):
            return False, "모델코드 불일치"
        basis = "모델코드"
    if re.search(ACCESSORY, name):
        return False, "부품·액세서리"
    if "중고" in name + text(row["상품구분"]):
        return False, "중고"
    if re.search("렌탈|렌털", name + text(row["상품구분"])) or text(row["가격단위"]) == "월":
        return False, "렌탈(월 요금)"
    if pd.isna(row["할인가"]):
        return False, "가격 없음"
    reference = samsung_price.get(model)
    if reference and row["할인가"] < reference * 0.3:
        return False, "삼성닷컴 가격의 30% 미만"
    return True, basis


# ── 차트 ────────────────────────────────────────────────────
def style(fig, height=360, **layout):
    fig.update_layout(template="plotly_white", height=height, margin=dict(l=10, r=10, t=10, b=10),
                      font=dict(color="#191919"), legend=dict(orientation="h", y=1.12, x=0),
                      **layout)
    return fig


def show(fig):
    st.plotly_chart(fig, width="stretch", theme=None, config={"displayModeBar": False})


def donut(df):
    count = df["도어유형"].value_counts().reindex(TYPE_ORDER).dropna()
    fig = go.Figure(go.Pie(
        labels=count.index, values=count.values, hole=0.62, sort=False,
        marker=dict(colors=[TYPE_COLORS[t] for t in count.index], line=dict(color="#ffffff", width=2)),
        textinfo="label+percent", textposition="outside",
        hovertemplate="%{label}<br>%{value}개 모델 (%{percent})<extra></extra>"))
    fig.add_annotation(text=f"<b>{int(count.sum())}</b><br>모델", showarrow=False, font_size=18)
    return style(fig, showlegend=False)


def diverging(priced):
    overall = priced["가격"].mean()
    g = priced.groupby("도어유형")["가격"].agg(["mean", "count"])
    g["diff"] = (g["mean"] - overall) / 10000
    g = g.sort_values("diff")
    fig = go.Figure(go.Bar(
        x=g["diff"], y=[f"{t} (n={int(n)})" for t, n in zip(g.index, g["count"])], orientation="h",
        marker=dict(color=[HIGH if v >= 0 else LOW for v in g["diff"]], cornerradius=4),
        text=[f"{v:+,.0f}만" for v in g["diff"]], textposition="outside", cliponaxis=False,
        customdata=g["mean"], hovertemplate="%{y}<br>평균 %{customdata:,.0f}원<br>편차 %{x:+,.1f}만원<extra></extra>"))
    span = max(g["diff"].abs().max() * 1.35, 1)
    fig.update_xaxes(range=[-span, span], title="전체 평균 대비 (만원)", zeroline=True,
                     zerolinecolor="#666666", zerolinewidth=1.5)
    return style(fig, bargap=0.35), overall


def scatter(priced):
    fig = go.Figure()
    group = priced["도어유형"].where(priced["도어유형"].isin(["1도어", "4도어"]), "그 외")
    for label, color in SCATTER_COLORS.items():
        part = priced[group == label]
        if part.empty:
            continue
        fig.add_trace(go.Scatter(
            x=part["총용량(L)"], y=part["가격"], mode="markers", name=label,
            marker=dict(color=color, size=10, line=dict(color="#ffffff", width=1.5)),
            customdata=part[["상품명", "모델명", "옵션"]].fillna("-"),
            hovertemplate="<b>%{customdata[0]}</b><br>%{customdata[1]} · %{customdata[2]}"
                          "<br>%{x:,.0f}L · %{y:,.0f}원<extra></extra>"))
    fig.update_xaxes(title="총용량 (L)")
    fig.update_yaxes(title="최대 혜택가 (원)", tickformat=",")
    return style(fig, height=430, showlegend=True)


def trend(changes):
    days = sorted(changes["점검일"].unique())
    labels = [pd.Timestamp(d).strftime("%Y-%m-%d") for d in days]
    fig = go.Figure()
    for kind, color in KIND_COLORS.items():
        values = [int(((changes["점검일"] == d) & (changes["변동"] == kind)).sum()) for d in days]
        fig.add_trace(go.Scatter(
            x=labels, y=values, name=kind, mode="lines+markers+text",
            line=dict(color=color, width=2), marker=dict(size=10, symbol="circle" if kind == "신규" else "diamond"),
            text=[f"{kind} {v}" for v in values], textposition="top center" if kind == "신규" else "bottom center",
            hovertemplate="%{x}<br>" + kind + " %{y}건<extra></extra>"))
    top = max([len(changes[changes["점검일"] == d]) for d in days] + [1])
    fig.update_xaxes(type="category", title="점검일")
    fig.update_yaxes(title="건수", range=[-0.6, top + 0.8], dtick=max(1, top // 5))
    return style(fig, height=320, showlegend=True)


def grouped(compare):
    fig = go.Figure()
    for seller, color in SELLER_COLORS.items():
        part = compare[compare["판매처"] == seller]
        if part.empty:
            continue
        fig.add_trace(go.Bar(
            x=part["모델명"], y=part["가격"], name=seller,
            marker=dict(color=color, cornerradius=4),
            text=[f"{v / 10000:,.1f}만" for v in part["가격"]], textposition="outside", cliponaxis=False,
            hovertemplate="%{x}<br>" + seller + " %{y:,.0f}원<extra></extra>"))
    fig.update_yaxes(title="최저가 (원)", tickformat=",", range=[0, compare["가격"].max() * 1.18])
    fig.update_xaxes(type="category")
    gap = max(0.4, 0.85 - 0.15 * compare["모델명"].nunique())     # 모델이 적을 때 막대가 두꺼워지지 않게
    return style(fig, barmode="group", bargap=gap, bargroupgap=0.06, showlegend=True)


# ── 화면 ────────────────────────────────────────────────────
def main():
    st.set_page_config(page_title="냉장고 상품 모니터링", layout="wide")

    db_path = find_latest_db()
    if db_path is None:
        st.error("삼성닷컴 상품 DB 엑셀 파일이 없습니다. Product_Monitoring.ipynb 를 먼저 실행하세요.")
        st.stop()
    products = prepare_products(load(db_path))
    changes_all = (prepare_changes(load(CHANGE_LOG), set(products["모델명"])) if CHANGE_LOG.exists()
                   else prepare_changes(pd.DataFrame(), set()))
    malls = load_malls()

    with st.sidebar:
        st.header("필터")
        present = [t for t in TYPE_ORDER if t in set(products["도어유형"])]
        types = st.multiselect("도어유형 (현재 상품 현황)", present, default=present)
        include_other = st.checkbox("냉장고 외 카테고리 이력 포함", value=False,
                                    help="변경사항.xlsx 의 휴대폰·TV 등 이력을 함께 봅니다.")
        st.button("새로고침", help="파일이 바뀌었으면 다시 읽습니다.")

    view = products[products["도어유형"].isin(types)]
    priced = view.dropna(subset=["가격"])

    # 점검일 행(변동 없음 포함)과 실제 변동 행
    log = changes_all if include_other else changes_all[changes_all["냉장고"] | (changes_all["모델명"] == "")]
    moved = log[log["변동"].isin(["신규", "단종"]) & (log["모델명"] != "")]
    last_day = log["점검일"].max() if len(log) else None
    day_text = last_day.strftime("%Y-%m-%d") if last_day is not None else "-"

    # 외부몰 판정: 변경사항에 있는 모델만
    samsung_price = products.dropna(subset=["가격"]).set_index("모델명")["가격"].to_dict()
    targets = set(moved["모델명"])
    candidates = malls[malls["대상모델"].isin(targets)].copy() if len(malls) else pd.DataFrame()
    if len(candidates):
        verdicts = [judge(r, samsung_price) for _, r in candidates.iterrows()]
        candidates["동일상품"] = [v[0] for v in verdicts]
        candidates["판정"] = [v[1] for v in verdicts]
        same = candidates[candidates["동일상품"]]
        excluded = candidates[~candidates["동일상품"]]
    else:
        same = excluded = pd.DataFrame()

    st.title("삼성닷컴 냉장고 상품 모니터링")
    st.caption(f"기준 DB: {db_path.name} · 최근 점검일: {day_text}")

    # KPI 4개
    k1, k2, k3, k4 = st.columns(4)
    with k1.container(border=True):
        st.metric("현재 판매 모델", f"{len(view):,}개")
        average = f" · 평균 {priced['가격'].mean() / 10000:,.0f}만원" if len(priced) else ""
        st.caption(f"가격 표시 {len(priced):,}개{average}")
    for column, kind in ((k2, "신규"), (k3, "단종")):
        with column.container(border=True):
            rows = moved[moved["변동"] == kind]
            st.metric(f"{kind} 상품", f"{int((rows['점검일'] == last_day).sum()):,}건")
            st.caption(f"{day_text} 기준 · 누적 {len(rows):,}건")
    with k4.container(border=True):
        found = same["대상모델"].nunique() if len(same) else 0
        st.metric("외부몰 동일상품 확인", f"{found} / {len(targets)} 모델")
        st.caption(f"동일상품 {len(same):,}건 · 제외 {len(excluded):,}건")

    # ① 현재 상품 현황
    st.header("① 현재 상품 현황")
    if view.empty:
        st.info("선택한 도어유형이 없습니다.")
    else:
        left, right = st.columns(2)
        with left:
            st.subheader("도어유형별 모델 구성")
            show(donut(view))
        with right:
            st.subheader("도어유형별 평균가 편차")
            if priced.empty:
                st.info("가격이 표시된 모델이 없습니다.")
            else:
                fig, overall = diverging(priced)
                st.caption(f"0 = 선택 범위의 평균 최대 혜택가 {overall:,.0f}원 · 빨강 높음, 파랑 낮음")
                show(fig)
        st.subheader("총용량과 최대 혜택가")
        plotted = priced.dropna(subset=["총용량(L)"])
        st.caption(f"{len(view):,}개 중 가격·용량이 있는 {len(plotted):,}개만 표시. "
                   "묶음 상품(예: 901/583L)의 용량은 합산.")
        if plotted.empty:
            st.info("표시할 데이터가 없습니다.")
        else:
            show(scatter(plotted))
        with st.expander("상품 목록 표"):
            st.dataframe(view[["상품명", "모델명", "도어유형", "총용량(L)", "옵션", "가격", "구독_월납부액", "별점", "리뷰"]],
                         hide_index=True, width="stretch",
                         column_config={"가격": st.column_config.NumberColumn(format="localized"),
                                        "구독_월납부액": st.column_config.NumberColumn(format="localized")})

    # ② 신상품 변화
    st.header("② 신상품·단종 변화")
    if log.empty:
        st.info("변경사항 이력이 없습니다.")
    else:
        st.subheader("점검일별 신규·단종")
        show(trend(log))
    info = products.set_index("모델명")[["가격", "별점", "리뷰"]]
    for kind in ("신규", "단종"):
        st.subheader(f"{kind} 상품")
        rows = moved[moved["변동"] == kind].sort_values("점검일", ascending=False)
        if rows.empty:
            st.info(f"기록된 {kind} 상품이 없습니다.")
            continue
        table = rows[["점검일", "상품명", "모델명", "용량", "옵션"]]
        if kind == "신규":
            table = table.join(info, on="모델명")
        st.dataframe(table, hide_index=True, width="stretch",
                     column_config={"점검일": st.column_config.DateColumn(format="YYYY-MM-DD"),
                                    "가격": st.column_config.NumberColumn("삼성닷컴 가격", format="localized")})
    st.caption("용량은 변경사항.xlsx 의 원본 값입니다. 단종은 목록 페이지에서 사라진 것을 뜻합니다.")

    # ③ 외부 쇼핑몰 현황
    st.header("③ 외부 쇼핑몰 현황 (동일상품만)")
    if same.empty:
        st.info("변경사항 모델과 동일한 상품이 수집 데이터에 없습니다.")
    else:
        lowest = same.groupby(["대상모델", "쇼핑몰"], as_index=False)["할인가"].min()
        compare = lowest.rename(columns={"대상모델": "모델명", "쇼핑몰": "판매처", "할인가": "가격"})
        ours = [{"모델명": m, "판매처": "삼성닷컴", "가격": samsung_price[m]}
                for m in compare["모델명"].unique() if m in samsung_price]
        if ours:
            compare = pd.concat([pd.DataFrame(ours), compare], ignore_index=True)
        st.subheader("동일상품 판매처별 최저가")
        show(grouped(compare))
        missing = [m for m in lowest["대상모델"].unique() if m not in samsung_price]
        if missing:
            st.caption("삼성닷컴 가격이 없어 비교 막대가 빠진 모델: " + ", ".join(missing))
        table = same.copy()
        table["삼성닷컴 가격"] = table["대상모델"].map(samsung_price)
        table["가격차(%)"] = ((table["할인가"] / table["삼성닷컴 가격"] - 1) * 100).round(1)
        st.dataframe(table[["수집일자", "쇼핑몰", "대상모델", "상품명", "할인가", "삼성닷컴 가격", "가격차(%)",
                            "별점", "리뷰수", "판정", "상품URL"]],
                     hide_index=True, width="stretch",
                     column_config={"할인가": st.column_config.NumberColumn(format="localized"),
                                    "삼성닷컴 가격": st.column_config.NumberColumn(format="localized"),
                                    "수집일자": st.column_config.NumberColumn(format="%d"),
                                    "상품URL": st.column_config.LinkColumn("링크", display_text="열기")})
    if len(excluded):
        with st.expander(f"동일상품에서 제외한 수집 결과 {len(excluded)}건"):
            st.dataframe(excluded[["쇼핑몰", "대상모델", "상품명", "할인가", "판정"]],
                         hide_index=True, width="stretch")
    waiting = sorted(targets - set(candidates["대상모델"] if len(candidates) else []))
    if waiting:
        st.caption("외부몰 수집 결과가 없는 모델: " + ", ".join(waiting))


main()
