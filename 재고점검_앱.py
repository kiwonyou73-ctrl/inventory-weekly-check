"""재고점검_앱.py — 주간 재고 점검 Streamlit 화면.

실행:  python -m streamlit run 재고점검_앱.py
계산은 하지 않는다. 재고점검.py를 그대로 돌리고, 결과 파일 출력/재고점검_<기준일>.xlsx 를 읽어 보여 준다.
받은파일/ · 물류관리.xlsx · 재고기준.yaml 은 읽기만 한다.
"""
import datetime as dt
import os
import subprocess
import sys
from pathlib import Path

import warnings

import openpyxl
import pandas as pd
import streamlit as st

warnings.filterwarnings("ignore", module="openpyxl")
ROOT = Path(__file__).resolve().parent
받은 = ROOT / "받은파일"
출력 = ROOT / "출력"

st.set_page_config(page_title="재고 점검", page_icon="📦", layout="wide")


# ───────────────────────── 파일 ─────────────────────────

def 기준일_목록():
    out = []
    if 받은.exists():
        for d in 받은.iterdir():
            if d.is_dir():
                try:
                    out.append(dt.date.fromisoformat(d.name))
                except ValueError:
                    pass
    return sorted(out, reverse=True)


def 받은파일_확인(T):
    d = 받은 / T.isoformat()
    ymd = T.strftime("%Y%m%d")
    return {
        "재고현황": sorted(d.glob(f"WMS_재고현황_로트별_{ymd}.xlsx")),
        "수불내역": sorted(d.glob("WMS_수불내역_*_*.csv")),
        "발주잔량": sorted(d.glob(f"구매_발주잔량_{ymd}.xlsx")),
    }


def 결과경로(T):
    return 출력 / f"재고점검_{T.isoformat()}.xlsx", 출력 / f"품절안내_{T.isoformat()}.md"


def 점검_실행(T):
    env = dict(os.environ, PYTHONUTF8="1", PYTHONIOENCODING="utf-8")
    return subprocess.run([sys.executable, "-X", "utf8", str(ROOT / "재고점검.py"), T.isoformat()],
                          cwd=ROOT, capture_output=True, text=True, encoding="utf-8", env=env)


# ───────────────────────── 결과 읽기 ─────────────────────────

def _날짜정리(df):
    for c in df.columns:
        if pd.api.types.is_datetime64_any_dtype(df[c]):
            df[c] = df[c].dt.date
    return df


@st.cache_data(show_spinner=False)
def 결과_읽기(path_str, mtime):
    path = Path(path_str)
    xl = pd.ExcelFile(path)
    res = {}
    for name in xl.sheet_names:
        if name in ("요약", "발주추천"):
            continue
        res[name] = _날짜정리(pd.read_excel(xl, sheet_name=name))
    발주 = pd.read_excel(xl, sheet_name="발주추천", usecols="A:S")
    res["발주추천"] = _날짜정리(발주.dropna(subset=["품목코드"]))
    공급 = pd.read_excel(xl, sheet_name="발주추천", usecols="U:Z")
    res["공급사별"] = _날짜정리(공급.dropna(subset=[공급.columns[0]]))

    # 요약 시트: 섹션 제목으로 잘라 읽는다
    ws = openpyxl.load_workbook(path, read_only=True, data_only=True)["요약"]
    rows = [list(r) for r in ws.iter_rows(values_only=True)]
    요약 = {"제목": rows[0][0] if rows else "", "할일": [], "경고": None, "단종": None, "기준": []}

    def 표(시작):
        h = [c for c in rows[시작 + 1] if c is not None]
        data = []
        for r in rows[시작 + 2:]:
            if not r or r[0] is None:
                break
            data.append(r[:len(h)])
        return pd.DataFrame(data, columns=h)

    for i, r in enumerate(rows):
        a = r[0] if r else None
        if isinstance(a, str) and a[:2] in ("1.", "2.", "3.") and len(a) > 10:
            요약["할일"].append(a)
        elif a == "경고별 건수":
            요약["경고"] = 표(i)
        elif a == "단종 품목 재고":
            단종 = 표(i)
            # 날짜와 «재고 없음» · «유통기한 없음» 글자가 섞인 열 → 글자로 통일
            단종["가장 빠른 유통기한"] = 단종["가장 빠른 유통기한"].map(
                lambda v: v.date().isoformat() if isinstance(v, dt.datetime) else str(v))
            요약["단종"] = 단종
        elif a == "기준":
            for r2 in rows[i + 1:]:
                if r2 and r2[0]:
                    요약["기준"].append((r2[0], r2[1]))
    res["요약"] = 요약
    return res


# ───────────────────────── 화면 ─────────────────────────

st.title("📦 주간 재고 점검")

days = 기준일_목록()
with st.sidebar:
    st.header("기준일")
    if not days:
        st.error("받은파일/ 아래에 기준일(YYYY-MM-DD) 폴더가 없습니다.")
        st.stop()
    T = st.selectbox("받은파일 폴더", days, format_func=lambda d: f"{d} ({'월화수목금토일'[d.weekday()]})")
    if T.weekday() != 0:
        st.warning("월요일이 아닙니다.")

    st.subheader("받은 파일")
    files = 받은파일_확인(T)
    빠짐 = [k for k, v in files.items() if not v]
    for k, v in files.items():
        st.write(("✅ " if v else "❌ ") + k + (f" — {v[0].name}" if v else " — 없음"))

    xlsx, md = 결과경로(T)
    if xlsx.exists():
        st.caption(f"결과 파일 있음 · {dt.datetime.fromtimestamp(xlsx.stat().st_mtime):%Y-%m-%d %H:%M}")
    실행 = st.button("점검 실행" if not xlsx.exists() else "다시 점검 (덮어쓰기)",
                   type="primary", disabled=bool(빠짐), width="stretch")
    if 빠짐:
        st.error("파일이 빠져 있어 실행할 수 없습니다: " + ", ".join(빠짐))
    st.caption("계산 규칙은 재고기준.yaml · 재고점검.py에 있습니다. 이 화면은 받은 파일을 고치지 않습니다.")

if 실행:
    with st.spinner(f"{T} 점검 중…"):
        r = 점검_실행(T)
    if r.returncode != 0:
        st.error("재고점검.py가 오류로 끝났습니다.")
        st.code((r.stderr or r.stdout).strip(), language=None)
        st.stop()
    st.session_state["로그"] = (T, r.stdout)
    st.success("점검을 마쳤습니다.")

if not xlsx.exists():
    st.info(f"{T} 결과가 아직 없습니다. 왼쪽에서 «점검 실행»을 누르세요.")
    st.stop()

R = 결과_읽기(str(xlsx), xlsx.stat().st_mtime)
요약 = R["요약"]

st.subheader(요약["제목"])

# 핵심 숫자
경 = 요약["경고"]


def 건수(이름):
    if 경 is None:
        return None
    m = 경[경["경고"] == 이름]
    return int(m["건수"].iloc[0]) if len(m) else None


발주 = R["발주추천"]
c = st.columns(6)
c[0].metric("발주 추천", f"{len(발주)}품목", f"{int(발주['추천 박스'].sum()):,}박스", delta_color="off")
c[1].metric("품절", 건수("품절"))
c[2].metric("입고 전 품절", 건수("입고 전 품절"))
c[3].metric("발주해도 품절", 건수("발주해도 품절"))
위험 = R["유통기한"]
위험ea = int(위험.loc[위험["구분"] == "폐기 위험", "위험 수량(EA)"].sum()) if len(위험) else 0
c[4].metric("폐기 위험", f"{위험ea:,}EA")
기준없음 = R.get("기준 없음")
c[5].metric("기준 없음", 0 if 기준없음 is None else len(기준없음))

st.markdown("#### 이번 주에 할 일")
for t in 요약["할일"]:
    st.markdown(f"- {t}")

if 기준없음 is not None and len(기준없음):
    st.warning(f"품목 시트에 없는 품목코드 {len(기준없음)}개는 계산에서 뺐습니다 — «기준 없음» 탭을 보세요. "
               "기준값은 추측해서 채우지 않습니다.")

d1, d2, _ = st.columns([1, 1, 3])
d1.download_button("결과 엑셀 받기", xlsx.read_bytes(), file_name=xlsx.name,
                   mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
if md.exists():
    d2.download_button("영업팀 안내문 받기", md.read_bytes(), file_name=md.name, mime="text/markdown")

탭이름 = ["경고별 건수", "발주추천", "품절경고", "유통기한", "단종 재고", "지난주 대비", "기준 없음", "점검", "로트 · 품목별"]
tabs = st.tabs(탭이름)

with tabs[0]:
    if 경 is not None:
        st.dataframe(경, hide_index=True, width="stretch")
    if 요약["기준"]:
        st.markdown("**기준**")
        st.dataframe(pd.DataFrame(요약["기준"], columns=["항목", "내용"]), hide_index=True, width="stretch")

with tabs[1]:
    st.markdown("**공급사별 합계**")
    st.dataframe(R["공급사별"], hide_index=True, width="stretch")
    st.markdown("**품목별 추천**")
    g = st.multiselect("공급사", sorted(발주["공급사"].unique()), placeholder="전체")
    v = 발주[발주["공급사"].isin(g)] if g else 발주
    st.dataframe(v, hide_index=True, width="stretch",
                 column_config={c: st.column_config.NumberColumn(format="%.1f")
                                for c in ["일평균 출고(EA/일)", "재주문점(EA)", "목표 재고(EA)", "부족(EA)"]})

with tabs[2]:
    p = R["품절경고"]
    k = st.multiselect("경고", ["품절", "입고 전 품절", "발주해도 품절"], placeholder="전체")
    st.dataframe(p[p["경고"].isin(k)] if k else p, hide_index=True, width="stretch",
                 column_config={"일평균 출고(EA/일)": st.column_config.NumberColumn(format="%.1f"),
                                "소진 일수": st.column_config.NumberColumn(format="%.1f")})
    if md.exists():
        with st.expander("영업팀 안내문 미리보기"):
            st.markdown(md.read_text(encoding="utf-8"))

with tabs[3]:
    u = R["유통기한"]
    k = st.multiselect("구분", ["유통기한 지남", "출고 기한 지남", "폐기 위험"], placeholder="전체")
    st.dataframe(u[u["구분"].isin(k)] if k else u, hide_index=True, width="stretch",
                 column_config={"일평균 출고(EA/일)": st.column_config.NumberColumn(format="%.1f")})

with tabs[4]:
    if 요약["단종"] is not None:
        st.dataframe(요약["단종"], hide_index=True, width="stretch")
        st.caption("단종 품목은 발주하지 않고 남은 재고는 임박 관리만 합니다 (작업메모 9).")

with tabs[5]:
    st.dataframe(R.get("지난주 대비", pd.DataFrame()), hide_index=True, width="stretch")

with tabs[6]:
    if 기준없음 is None or not len(기준없음):
        st.success("품목 시트에 없는 품목코드가 없습니다.")
    else:
        st.markdown("품목 시트(물류관리.xlsx)에 아래 «넣을 값»을 채운 뒤 다시 점검하면 계산에 들어갑니다. "
                    "«발주잔량에 적힌 공급사»는 파일에 적힌 사실일 뿐, 넣을 값으로 정한 것이 아닙니다.")
        st.dataframe(기준없음, hide_index=True, width="stretch")

with tabs[7]:
    st.dataframe(R["점검"], hide_index=True, width="stretch")

with tabs[8]:
    which = st.radio("시트", ["로트", "품목별"], horizontal=True)
    st.dataframe(R[which], hide_index=True, width="stretch")

if "로그" in st.session_state and st.session_state["로그"][0] == T:
    with st.expander("마지막 실행 로그"):
        st.code(st.session_state["로그"][1], language=None)
