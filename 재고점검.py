"""재고점검.py — 재고기준.yaml에 따라 로트별 유통기한 점검을 한다.

사용법:  python 재고점검.py 2026-03-02
결과:    출력/재고점검_2026-03-02.xlsx

시트: 요약 · 발주추천(①) · 품절경고(②) · 유통기한(③) · 로트 · 품목별 · 점검. 단종 재고(④)는 요약 시트에.
받은파일/ 아래 파일은 읽기만 하고 고치지 않는다.
"""
import argparse
import csv
import datetime as dt
import math
import sys
from collections import defaultdict
from pathlib import Path

import openpyxl
import yaml
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parent
기준파일 = ROOT / "재고기준.yaml"

상태_가능 = "출고 가능"
상태_기한지남 = "출고 기한 지남"
상태_유통지남 = "유통기한 지남"


class 점검기록:
    """데이터 이상을 모아 «점검» 시트로 낸다."""

    def __init__(self):
        self.rows = []
        # 품목 시트에 없는 품목코드 → 어느 파일에 무엇으로 나왔는지 (기준을 추측해 채우지 않고 점검에서 뺌)
        self.기준없음 = defaultdict(lambda: {"파일": set(), "품목명": "", "재고EA": 0, "로트": set(),
                                         "발주박스": 0, "발주번호": [], "발주공급사": set(), "입고예정일": None,
                                         "수불행": 0})

    def add(self, 수준, 파일, 내용, 건수=None, 예=""):
        self.rows.append((수준, 파일, 내용, 건수, 예))


# ───────────────────────── 읽기 ─────────────────────────

def 날짜로(v, 형식들):
    """엑셀 날짜 / 텍스트 날짜 / 빈칸 → (date 또는 None, 원래 형식 이름)."""
    if v is None or (isinstance(v, str) and not v.strip()):
        return None, "빈칸"
    if isinstance(v, dt.datetime):
        return v.date(), "엑셀 날짜"
    if isinstance(v, dt.date):
        return v, "엑셀 날짜"
    s = str(v).strip()
    for f in 형식들:
        try:
            return dt.datetime.strptime(s, f).date(), f"텍스트 {f}"
        except ValueError:
            pass
    raise ValueError(f"알 수 없는 날짜 형식: {v!r}")


def 품목_읽기(cfg):
    wb = openpyxl.load_workbook(ROOT / cfg["품목_파일"], read_only=True, data_only=True)
    rows = list(wb[cfg["품목_시트"]].iter_rows(values_only=True))
    wb.close()
    h = list(rows[0])
    items = {}
    for r in rows[1:]:
        if r[0] is None:
            continue
        d = dict(zip(h, r))
        code = str(d["품목코드"]).strip()
        items[code] = {
            "품목명": d["품목명"],
            "카테고리": d["카테고리"],
            "보관": d["보관"],
            "공급사": d["공급사"],
            "리드타임": int(d["리드타임(일)"]),
            "입수": int(d["입수(EA/박스)"]),
            "최소발주": int(d["최소발주(박스)"]),
            "유통기한일": d["유통기한(일)"],
            "상태": d["상태"],
        }
    return items


def 재고_읽기(cfg, T, items, chk):
    path = ROOT / cfg["받은파일_폴더"] / T.isoformat() / cfg["재고현황_파일"].format(yyyymmdd=T.strftime("%Y%m%d"))
    if not path.exists():
        sys.exit(f"재고현황 파일이 없습니다: {path}")
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    rows = list(wb[cfg["재고현황_시트"]].iter_rows(values_only=True))
    wb.close()
    h = list(rows[0])
    need = ["로케이션", "품목코드", "로트번호", "유통기한", "가용수량", "단위"]
    miss = [c for c in need if c not in h]
    if miss:
        sys.exit(f"재고현황에 컬럼이 없습니다: {miss}")
    ix = {c: h.index(c) for c in need}

    형식수 = defaultdict(int)
    없는코드, 단위이상, 날짜오류, 빈유통 = [], [], [], []
    seen = defaultdict(int)
    out = []
    for n, r in enumerate(rows[1:], start=2):
        if all(v is None for v in r):
            continue
        code = str(r[ix["품목코드"]]).strip()
        lot = str(r[ix["로트번호"]]).strip()
        if code not in items:
            없는코드.append(f"{n}행 {code}")
            g = chk.기준없음[code]
            g["파일"].add("재고현황")
            if "품목명" in h and r[h.index("품목명")]:
                g["품목명"] = str(r[h.index("품목명")])
            g["재고EA"] += int(r[ix["가용수량"]] or 0)
            g["로트"].add(lot)
            continue
        try:
            exp, fmt = 날짜로(r[ix["유통기한"]], cfg["유통기한_텍스트_형식"])
        except ValueError:
            날짜오류.append(f"{n}행 {r[ix['유통기한']]!r}")
            continue
        형식수[fmt] += 1
        if str(r[ix["단위"]]).strip() != cfg["재고_단위"]:
            단위이상.append(f"{n}행 {r[ix['단위']]}")
            continue
        if exp is None and items[code]["유통기한일"]:
            빈유통.append(f"{n}행 {code} {lot}")
        seen[tuple(r)] += 1
        out.append({"행": n, "로케이션": r[ix["로케이션"]], "품목코드": code, "로트번호": lot,
                    "유통기한": exp, "수량": int(r[ix["가용수량"]])})

    f = path.name
    chk.add("정보", f, "유통기한 형식별 행 수 (모두 날짜로 바꿔 계산)", None,
            ", ".join(f"{k} {v}" for k, v in sorted(형식수.items())))
    for 목록, 내용 in [(없는코드, "품목 시트에 없는 품목코드 (계산 제외 → «기준 없음» 시트)"),
                     (단위이상, "단위가 EA가 아님 (계산 제외)"),
                     (날짜오류, "읽을 수 없는 유통기한 (계산 제외)"),
                     (빈유통, "유통기한(일)이 있는 품목인데 유통기한 빈칸 (출고 가능으로 처리)")]:
        if 목록:
            chk.add("확인", f, 내용, len(목록), ", ".join(목록[:5]))
    dup = [k for k, v in seen.items() if v > 1]
    if dup:
        chk.add("확인", f, "완전히 같은 행이 2번 이상 (그대로 합산함 — 중복이면 수량이 많게 잡힘)", len(dup),
                ", ".join(f"{d[0]}/{d[1]}/{d[3]} {d[5]}EA" for d in dup[:5]))
    같은자리 = defaultdict(list)
    for r in out:
        같은자리[(r["로케이션"], r["품목코드"], r["로트번호"])].append(r["수량"])
    겹침 = [(k, v) for k, v in 같은자리.items() if len(v) > 1 and len(set(v)) > 1]
    if 겹침:
        chk.add("확인", f, "로케이션·품목·로트가 같은데 수량이 다른 행 (그대로 합산함)", len(겹침),
                ", ".join(f"{k[0]}/{k[1]}/{k[2]} {'+'.join(map(str, v))}EA" for k, v in 겹침[:5]))
    return out, path


def 수불_읽기(cfg, T, items, chk):
    """기준일 ≤ T 인 모든 폴더의 수불 csv를 합친다. 겹치는 날짜는 가장 최근 폴더 파일을 쓴다."""
    base = ROOT / cfg["받은파일_폴더"]
    files = []
    for d in sorted(base.iterdir()):
        if not d.is_dir():
            continue
        try:
            fd = dt.date.fromisoformat(d.name)
        except ValueError:
            continue
        if fd > T:
            continue
        for p in sorted(d.glob(cfg["수불_파일_패턴"])):
            files.append((fd, p))
    if not files:
        sys.exit(f"수불 csv가 없습니다: {base}/<기준일>/{cfg['수불_파일_패턴']}")

    by_date = {}  # 일자 → (폴더일, 파일) : 그 날짜를 맡을 파일
    data = {}
    for fd, p in files:
        rows = []
        with open(p, encoding=cfg["수불_인코딩"], newline="") as fh:
            rd = csv.DictReader(fh)
            for c in ["일자", "품목코드", "구분", "수량"]:
                if c not in rd.fieldnames:
                    sys.exit(f"{p.name}에 컬럼이 없습니다: {c}")
            for r in rd:
                rows.append((dt.date.fromisoformat(r["일자"].strip()), r["품목코드"].strip(),
                             r["구분"].strip(), int(r["수량"])))
        data[p] = rows
        for day in {r[0] for r in rows}:
            if day not in by_date or by_date[day][0] <= fd:
                by_date[day] = (fd, p)

    merged, 겹침 = [], 0
    for fd, p in files:
        for r in data[p]:
            if by_date[r[0]][1] == p:
                merged.append(r)
            else:
                겹침 += 1

    names = ", ".join(p.name for _, p in files)
    chk.add("정보", "수불내역", f"합친 파일 {len(files)}개", len(merged), names)
    if 겹침:
        chk.add("정보", "수불내역", "다른 파일과 날짜가 겹쳐 뺀 행 (최근 폴더 파일 우선)", 겹침, "")
    days = sorted(by_date)
    빠진날 = [days[0] + dt.timedelta(i) for i in range((days[-1] - days[0]).days + 1)
             if days[0] + dt.timedelta(i) not in by_date]
    if 빠진날:
        chk.add("확인", "수불내역", "거래가 하나도 없는 날짜 (파일 누락일 수 있음)", len(빠진날),
                ", ".join(d.isoformat() for d in 빠진날[:5]))
    E = T - dt.timedelta(1)
    if days[-1] != E:
        chk.add("확인", "수불내역", f"수불 마지막 일자가 기준일 전날({E})이 아님 — 일평균이 틀어질 수 있음", None,
                days[-1].isoformat())
    없는 = sorted({r[1] for r in merged if r[1] not in items})
    if 없는:
        chk.add("확인", "수불내역", "품목 시트에 없는 품목코드 (계산 제외 → «기준 없음» 시트)", len(없는), ", ".join(없는[:5]))
        for r in merged:
            if r[1] not in items:
                chk.기준없음[r[1]]["파일"].add("수불내역")
                chk.기준없음[r[1]]["수불행"] += 1
    return [r for r in merged if r[1] in items], (days[0], days[-1])


def 발주잔량_읽기(cfg, T, items, chk):
    """발주잔량(박스)을 읽어 품목별 입고예정 EA · 가장 빠른 입고예정일 · 발주번호를 모은다."""
    path = ROOT / cfg["받은파일_폴더"] / T.isoformat() / cfg["발주잔량_파일"].format(yyyymmdd=T.strftime("%Y%m%d"))
    if not path.exists():
        sys.exit(f"발주잔량 파일이 없습니다: {path}")
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    rows = list(wb[cfg["발주잔량_시트"]].iter_rows(values_only=True))
    wb.close()
    h = list(rows[0])
    need = ["발주번호", "품목코드", "입고예정일", "잔량(박스)"]
    miss = [c for c in need if c not in h]
    if miss:
        sys.exit(f"발주잔량에 컬럼이 없습니다: {miss}")
    ix = {c: h.index(c) for c in need}
    po = {}
    없는코드, 단종, 날짜오류, 지연 = [], [], [], []
    for n, r in enumerate(rows[1:], start=2):
        if all(v is None for v in r):
            continue
        code = str(r[ix["품목코드"]]).strip()
        잔량 = int(r[ix["잔량(박스)"]] or 0)
        if 잔량 <= 0:
            continue
        if code not in items:
            없는코드.append(f"{n}행 {code}")
            g = chk.기준없음[code]
            g["파일"].add("발주잔량")
            g["발주박스"] += 잔량
            g["발주번호"].append(str(r[ix["발주번호"]]))
            if "공급사" in h and r[h.index("공급사")]:
                g["발주공급사"].add(str(r[h.index("공급사")]))
            try:
                d0, _ = 날짜로(r[ix["입고예정일"]], cfg["유통기한_텍스트_형식"])
                g["입고예정일"] = min(g["입고예정일"] or d0, d0) if d0 else g["입고예정일"]
            except ValueError:
                pass
            continue
        try:
            due, _ = 날짜로(r[ix["입고예정일"]], cfg["유통기한_텍스트_형식"])
        except ValueError:
            due = None
        if due is None:
            날짜오류.append(f"{n}행 {code}")
            continue
        if items[code]["상태"] == "단종":
            단종.append(f"{r[ix['발주번호']]} {code}")
        if due < T:
            지연.append(f"{r[ix['발주번호']]} {code} {due} {잔량}박스")
        p = po.setdefault(code, {"박스": 0, "EA": 0, "첫입고일": due, "발주번호": [], "지연": False})
        p["박스"] += 잔량
        p["EA"] += 잔량 * items[code]["입수"]
        p["첫입고일"] = min(p["첫입고일"], due)
        p["발주번호"].append(str(r[ix["발주번호"]]))
        p["지연"] = p["지연"] or due < T
    f = path.name
    for 목록, 내용 in [(없는코드, "품목 시트에 없는 품목코드 (계산 제외 → «기준 없음» 시트)"),
                     (날짜오류, "입고예정일을 읽을 수 없음 (계산 제외)"),
                     (단종, "단종 품목에 발주잔량이 있음"),
                     (지연, "입고예정일이 기준일보다 지났는데 잔량이 남음 (입고 지연)")]:
        if 목록:
            chk.add("확인", f, 내용, len(목록), ", ".join(목록[:5]))
    return po


# ───────────────────────── 계산 ─────────────────────────

def 일평균(cfg, T, 수불, items):
    """R1: 기준일 전날까지 28일의 «출고» 합 ÷ 28. 첫 출고가 그 안이면 첫 출고일부터 센 일수로 나눔."""
    n = cfg["일평균_일수"]
    E = T - dt.timedelta(1)
    S = E - dt.timedelta(n - 1)
    구분 = set(cfg["일평균_구분"])
    합 = defaultdict(int)
    첫 = {}
    for day, code, g, q in 수불:
        if g not in 구분 or day > E:
            continue
        if code not in 첫 or day < 첫[code]:
            첫[code] = day
        if day >= S:
            합[code] += q
    res = {}
    for code in items:
        if code not in 첫:
            res[code] = (0.0, 0, 0, None)
            continue
        분모 = n if 첫[code] < S else (E - 첫[code]).days + 1
        res[code] = (합[code] / 분모, 합[code], 분모, 첫[code])
    return res, (S, E)


def 출고기한(exp, 유통기한일, 분모):
    if exp is None or not 유통기한일:
        return None
    return exp - dt.timedelta(days=math.ceil(유통기한일 / 분모))


def 로트_계산(cfg, T, 재고, items, D):
    """로트(품목+로트번호) 단위로 모아 상태와 폐기 위험 수량을 낸다."""
    lots = {}
    for r in 재고:
        k = (r["품목코드"], r["로트번호"])
        if k not in lots:
            lots[k] = {"품목코드": k[0], "로트번호": k[1], "유통기한": r["유통기한"],
                       "수량": 0, "로케이션": [], "유통기한들": set()}
        L = lots[k]
        L["수량"] += r["수량"]
        if r["로케이션"] not in L["로케이션"]:
            L["로케이션"].append(r["로케이션"])
        L["유통기한들"].add(r["유통기한"])

    충돌 = []
    for L in lots.values():
        if len(L["유통기한들"]) > 1:  # 같은 로트에 유통기한이 둘 이상 → 이른 날짜로 (보수적)
            충돌.append(f"{L['품목코드']}/{L['로트번호']}")
            L["유통기한"] = min(d for d in L["유통기한들"] if d) if any(L["유통기한들"]) else None
        it = items[L["품목코드"]]
        exp = L["유통기한"]
        L["출고기한"] = 출고기한(exp, it["유통기한일"], cfg["출고기한_분모"])
        if L["출고기한"] is None:
            L["상태"] = 상태_가능
        elif exp < T:
            L["상태"] = 상태_유통지남
        elif L["출고기한"] < T:
            L["상태"] = 상태_기한지남
        else:
            L["상태"] = 상태_가능
        L["남은일수"] = (exp - T).days if exp else None
        L["출고가능_남은일수"] = (L["출고기한"] - T).days if L["출고기한"] else None
        L["팔림"] = None
        L["폐기위험"] = 0

    # 폐기 위험: 품목별 출고 가능 로트를 유통기한 빠른 순(FEFO)으로, 일평균만큼 팔린다고 봄
    by_item = defaultdict(list)
    for L in lots.values():
        if L["상태"] == 상태_가능 and L["출고기한"] is not None:
            by_item[L["품목코드"]].append(L)
    for code, ls in by_item.items():
        d = D[code][0]
        ls.sort(key=lambda x: (x["유통기한"], x["로트번호"]))
        팔린합 = 0
        for L in ls:
            일수 = (L["출고기한"] - T).days + 1  # 기준일과 마지막 출고 가능일 포함
            누적가능 = math.floor(d * 일수 + 1e-9)
            팔림 = max(0, min(L["수량"], 누적가능 - 팔린합))
            팔린합 += 팔림
            L["팔림"] = 팔림
            L["폐기위험"] = L["수량"] - 팔림
    return lots, 충돌


경고_품절 = "품절"
경고_입고전 = "입고 전 품절"
경고_발주해도 = "발주해도 품절"
경고순서 = [경고_품절, 경고_입고전, 경고_발주해도]


def 품절_계산(T, items, D, lots, po):
    """② 품절 경고: 판매 중이고 일평균 > 0 인 품목만."""
    A = defaultdict(int)
    for L in lots.values():
        if L["상태"] == 상태_가능:
            A[L["품목코드"]] += L["수량"]
    out = []
    for code, it in items.items():
        d = D[code][0]
        if it["상태"] != "판매" or d <= 0:
            continue
        a = A[code]
        소진일수 = a / d
        예상일 = T + dt.timedelta(days=math.floor(소진일수 + 1e-9))
        p = po.get(code)
        if a == 0:
            경고 = 경고_품절
        elif p and 예상일 < p["첫입고일"]:
            경고 = 경고_입고전
        elif not p and 소진일수 < it["리드타임"]:
            경고 = 경고_발주해도
        else:
            continue
        out.append({"경고": 경고, "품목코드": code, "품목명": it["품목명"], "공급사": it["공급사"],
                    "보관": it["보관"], "일평균": d, "출고가능재고": a, "소진일수": 소진일수,
                    "품절예상일": 예상일, "리드타임": it["리드타임"],
                    "입고EA": p["EA"] if p else 0, "입고박스": p["박스"] if p else 0,
                    "첫입고일": p["첫입고일"] if p else None, "지연": bool(p and p["지연"]),
                    "발주번호": ", ".join(p["발주번호"]) if p else ""})
    out.sort(key=lambda r: (경고순서.index(r["경고"]), r["품절예상일"], -r["일평균"], r["품목코드"]))
    return out


def 발주_계산(cfg, items, D, lots, po):
    """① 발주 추천: 판매 중이고 일평균 > 0. 가용 재고 < 재주문점이면 목표 재고까지 박스로 올림."""
    A = defaultdict(int)
    for L in lots.values():
        if L["상태"] == 상태_가능:
            A[L["품목코드"]] += L["수량"]
    안전 = cfg["안전재고_일수"]
    주기 = cfg["발주_주기_일"]
    out = []
    for code, it in items.items():
        d = D[code][0]
        if it["상태"] != "판매" or d <= 0:
            continue
        q = po[code]["EA"] if code in po else 0
        가용 = A[code] + q
        ss = 안전[it["보관"]]
        rop = d * (it["리드타임"] + ss)
        if not 가용 < rop:
            continue
        tgt = d * (it["리드타임"] + ss + 주기)
        부족 = tgt - 가용
        계산박스 = math.ceil(부족 / it["입수"] - 1e-9)
        박스 = max(계산박스, it["최소발주"])
        out.append({"공급사": it["공급사"], "품목코드": code, "품목명": it["품목명"], "보관": it["보관"],
                    "일평균": d, "출고가능": A[code], "입고예정": q, "가용": 가용, "리드타임": it["리드타임"],
                    "안전일수": ss, "재주문점": rop, "목표": tgt, "부족": 부족, "입수": it["입수"],
                    "최소발주": it["최소발주"], "계산박스": 계산박스, "박스": 박스, "EA": 박스 * it["입수"],
                    "최소발주적용": 박스 > 계산박스})
    out.sort(key=lambda r: (r["공급사"], r["품목코드"]))
    return out


def 날(d):
    return f"{d.month}/{d.day}({'월화수목금토일'[d.weekday()]})"


def 안내문(T, 경고들, 경로):
    """영업팀에 보낼 품절 안내 (마크다운)."""
    묶음 = {k: [r for r in 경고들 if r["경고"] == k] for k in 경고순서}
    L = [f"# 품절 안내 ({T.year}년 {T.month}월 {T.day}일({'월화수목금토일'[T.weekday()]}) 기준)", "",
         "영업팀 안녕하세요, 물류팀입니다.",
         f"{T.month}/{T.day} 아침 재고 기준으로 품절이거나 곧 품절될 품목을 알려드립니다. "
         "고객사 주문·약속 전에 확인 부탁드립니다.", "",
         f"- **지금 품절** {len(묶음[경고_품절])}개 — 출고할 수 있는 재고가 없습니다.",
         f"- **입고 전 품절 예상** {len(묶음[경고_입고전])}개 — 다음 입고가 들어오기 전에 재고가 떨어집니다.",
         f"- **발주해도 품절 예상** {len(묶음[경고_발주해도])}개 — 들어오는 발주가 없고, 오늘 발주해도 도착 전에 재고가 떨어집니다.",
         "", "품절 예상일은 최근 4주 하루 평균 출고량으로 계산한 날짜라 주문이 몰리면 더 빨라질 수 있습니다.", ""]

    def 표(rows, 헤더, 값):
        t = ["| " + " | ".join(헤더) + " |", "|" + "---|" * len(헤더)]
        t += ["| " + " | ".join(값(r)) + " |" for r in rows]
        return t + [""]

    if 묶음[경고_품절]:
        L += [f"## 1. 지금 품절 ({len(묶음[경고_품절])}개)", ""]
        L += 표(묶음[경고_품절], ["품목", "코드", "하루 평균 출고", "다음 입고"],
               lambda r: [r["품목명"], r["품목코드"], f"{r['일평균']:.0f}개",
                          (f"{날(r['첫입고일'])} {r['입고EA']:,}개" + (" (입고 지연)" if r["지연"] else ""))
                          if r["첫입고일"] else "발주 없음"])
    if 묶음[경고_입고전]:
        L += [f"## 2. 입고 전 품절 예상 ({len(묶음[경고_입고전])}개)", ""]
        L += 표(묶음[경고_입고전], ["품목", "코드", "남은 재고", "품절 예상", "다음 입고"],
               lambda r: [r["품목명"], r["품목코드"], f"{r['출고가능재고']:,}개", 날(r["품절예상일"]),
                          f"{날(r['첫입고일'])} {r['입고EA']:,}개"])
    if 묶음[경고_발주해도]:
        L += [f"## 3. 발주해도 품절 예상 ({len(묶음[경고_발주해도])}개)", ""]
        L += 표(묶음[경고_발주해도], ["품목", "코드", "남은 재고", "품절 예상", "오늘 발주 시 도착"],
               lambda r: [r["품목명"], r["품목코드"], f"{r['출고가능재고']:,}개", 날(r["품절예상일"]),
                          날(T + dt.timedelta(days=r["리드타임"]))])
    L += ["문의는 물류팀으로 주세요."]
    경로.write_text("\n".join(L) + "\n", encoding="utf-8")


def 결과_읽기(path):
    """지난/이번 결과 xlsx에서 비교할 값을 시트 헤더 이름으로 읽는다."""
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)

    def 표(이름, 키열):
        if 이름 not in wb.sheetnames:
            return []
        rows = list(wb[이름].iter_rows(values_only=True))
        if not rows:
            return []
        h = list(rows[0])
        k = h.index(키열)
        out = []
        for r in rows[1:]:
            if r[k] is None:
                break
            out.append({c: r[i] for i, c in enumerate(h) if c is not None and i < len(r) and h.index(c) == i})
        return out

    res = {"발주": {r["품목코드"]: (r["공급사"], r["추천 박스"]) for r in 표("발주추천", "품목코드")},
           "품절": {r["품목코드"]: (r["경고"], r["품목명"]) for r in 표("품절경고", "품목코드")},
           "유통": defaultdict(lambda: [0, 0]),
           "단종EA": sum(r["수량(EA)"] for r in 표("로트", "품목코드") if r["품목상태"] == "단종"),
           "기준없음": {r["품목코드"] for r in 표("기준 없음", "품목코드")}}
    for r in 표("유통기한", "품목코드"):
        res["유통"][r["구분"]][0] += 1
        res["유통"][r["구분"]][1] += r["위험 수량(EA)"]
    wb.close()
    return res


def 지난결과_찾기(cfg, T):
    best = None
    for p in (ROOT / cfg["출력_폴더"]).glob("재고점검_*.xlsx"):
        try:
            d = dt.date.fromisoformat(p.stem.split("_", 1)[1])
        except ValueError:
            continue
        if d < T and (best is None or d > best[0]):
            best = (d, p)
    return best


def 비교_행(지난, 이번):
    rows = []

    def 수(구분, 항목, a, b, 단위=""):
        rows.append([구분, 항목, a, b, b - a, 단위])

    박스 = lambda m: sum(v[1] for v in m.values())
    수("발주", "발주 추천 품목", len(지난["발주"]), len(이번["발주"]), "품목")
    수("발주", "발주 추천 박스", 박스(지난["발주"]), 박스(이번["발주"]), "박스")
    for k in 경고순서:
        수("품절", k, sum(1 for v in 지난["품절"].values() if v[0] == k),
          sum(1 for v in 이번["품절"].values() if v[0] == k), "품목")
    for k in (상태_유통지남, 상태_기한지남, "폐기 위험"):
        수("유통기한", f"{k} 로트", 지난["유통"][k][0], 이번["유통"][k][0], "로트")
        수("유통기한", f"{k} 수량", 지난["유통"][k][1], 이번["유통"][k][1], "EA")
    수("단종", "단종 품목 재고", 지난["단종EA"], 이번["단종EA"], "EA")
    수("데이터", "기준 없음 품목코드", len(지난["기준없음"]), len(이번["기준없음"]), "개")

    a, b = 지난["품절"], 이번["품절"]
    새 = [f"{c} {b[c][1]} ({b[c][0]})" for c in sorted(b) if c not in a]
    풀림 = [f"{c} {a[c][1]} ({a[c][0]})" for c in sorted(a) if c not in b]
    바뀜 = [f"{c} {b[c][1]} ({a[c][0]} → {b[c][0]})" for c in sorted(b) if c in a and a[c][0] != b[c][0]]
    for 항목, 목록 in [("새로 품절 경고", 새), ("품절 경고 풀림", 풀림), ("경고 종류 바뀜", 바뀜)]:
        rows.append(["품절 변동", 항목, None, len(목록), None, ", ".join(목록)])
    a, b = 지난["발주"], 이번["발주"]
    rows.append(["발주 변동", "새로 발주 추천", None, sum(1 for c in b if c not in a), None,
                 ", ".join(sorted(c for c in b if c not in a))])
    rows.append(["발주 변동", "발주 추천에서 빠짐", None, sum(1 for c in a if c not in b), None,
                 ", ".join(sorted(c for c in a if c not in b))])
    공급 = sorted({v[0] for v in a.values()} | {v[0] for v in b.values()})
    for g in 공급:
        x = sum(v[1] for v in a.values() if v[0] == g)
        y = sum(v[1] for v in b.values() if v[0] == g)
        수("공급사별 박스", g, x, y, "박스")
    새코드 = sorted(이번["기준없음"] - 지난["기준없음"])
    if 새코드:
        rows.append(["데이터", "새로 나온 기준 없음 코드", None, len(새코드), None, ", ".join(새코드)])
    return rows


# ───────────────────────── 쓰기 ─────────────────────────

헤더채움 = PatternFill("solid", fgColor="DDE4EE")
상태색 = {상태_유통지남: "F4CCCC", 상태_기한지남: "FCE5CD", "폐기 위험": "FFF2CC",
       "품절": "F4CCCC", "입고 전 품절": "FCE5CD", "발주해도 품절": "FFF2CC"}


def 시트(wb, 이름, 헤더, rows, 폭=None, 날짜열=(), 소수열=(), 색열=None):
    ws = wb.create_sheet(이름)
    ws.append(헤더)
    for c in ws[1]:
        c.font = Font(bold=True)
        c.fill = 헤더채움
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for r in rows:
        ws.append(list(r))
    for j, h in enumerate(헤더, start=1):
        col = get_column_letter(j)
        if h in 날짜열:
            for c in ws[col][1:]:
                c.number_format = "yyyy-mm-dd"
        if h in 소수열:
            for c in ws[col][1:]:
                c.number_format = "0.00"
        w = (폭 or {}).get(h) or max(8, min(40, max(len(str(v)) if v is not None else 0
                                                   for v in [h] + [r[j - 1] for r in rows]) * 1.6))
        ws.column_dimensions[col].width = w
    if 색열 and rows:
        j = 헤더.index(색열) + 1
        for row in ws.iter_rows(min_row=2):
            color = 상태색.get(row[j - 1].value)
            if color:
                row[j - 1].fill = PatternFill("solid", fgColor=color)
    ws.freeze_panes = "A2"
    if rows:
        ws.auto_filter.ref = ws.dimensions
    return ws


def main():
    ap = argparse.ArgumentParser(description="재고기준.yaml에 따른 로트·유통기한 점검")
    ap.add_argument("기준일", help="YYYY-MM-DD (받은파일/ 아래 폴더 이름)")
    a = ap.parse_args()
    try:
        T = dt.date.fromisoformat(a.기준일)
    except ValueError:
        sys.exit("기준일은 YYYY-MM-DD 형식으로 주세요. 예: python 재고점검.py 2026-03-02")

    cfg = yaml.safe_load(기준파일.read_text(encoding="utf-8"))["실행설정"]
    chk = 점검기록()
    if T.weekday() != 0:
        chk.add("확인", "기준일", "기준일이 월요일이 아님", None, f"{T} ({'월화수목금토일'[T.weekday()]})")

    items = 품목_읽기(cfg)
    재고, 재고경로 = 재고_읽기(cfg, T, items, chk)
    수불, 수불기간 = 수불_읽기(cfg, T, items, chk)
    D, (S, E) = 일평균(cfg, T, 수불, items)
    lots, 충돌 = 로트_계산(cfg, T, 재고, items, D)
    po = 발주잔량_읽기(cfg, T, items, chk)
    경고들 = 품절_계산(T, items, D, lots, po)
    if 충돌:
        chk.add("확인", 재고경로.name, "같은 로트인데 유통기한이 다름 (이른 날짜로 계산)", len(충돌), ", ".join(충돌[:5]))
    n유통 = sum(1 for L in lots.values() if L["상태"] == 상태_유통지남)
    if n유통:
        chk.add("확인", 재고경로.name, "유통기한이 이미 지난 로트가 가용수량에 들어 있음", n유통,
                ", ".join([f"{L['품목코드']}/{L['로트번호']}" for L in lots.values() if L["상태"] == 상태_유통지남][:5]))

    def 행공통(L):
        it = items[L["품목코드"]]
        return [L["품목코드"], it["품목명"], it["상태"], it["보관"], L["로트번호"], ", ".join(L["로케이션"]),
                L["수량"], L["유통기한"], it["유통기한일"], L["출고기한"], L["남은일수"], L["출고가능_남은일수"]]

    order = sorted(lots.values(), key=lambda L: (L["품목코드"], L["유통기한"] or dt.date.max, L["로트번호"]))

    # 시트 «유통기한»: 출고 기한 지남 · 유통기한 지남 · 폐기 위험
    경고 = []
    for L in order:
        if L["상태"] in (상태_유통지남, 상태_기한지남):
            구분, 위험 = L["상태"], L["수량"]
        elif L["폐기위험"] > 0:
            구분, 위험 = "폐기 위험", L["폐기위험"]
        else:
            continue
        it = items[L["품목코드"]]
        경고.append([구분] + 행공통(L) + [D[L["품목코드"]][0], L["팔림"], 위험, round(위험 / it["입수"], 1)])
    순서 = {상태_유통지남: 0, 상태_기한지남: 1, "폐기 위험": 2}
    경고.sort(key=lambda r: (순서[r[0]], r[11] if r[11] is not None else 0, r[1]))

    공통헤더 = ["품목코드", "품목명", "품목상태", "보관", "로트번호", "로케이션", "수량(EA)", "유통기한",
             "유통기한(일)", "마지막 출고 가능일", "유통기한까지 남은 일수", "출고 가능 남은 일수"]
    날짜 = ("유통기한", "마지막 출고 가능일", "첫 출고일")

    # 요약
    상태별 = defaultdict(lambda: [0, 0])
    for L in lots.values():
        상태별[L["상태"]][0] += 1
        상태별[L["상태"]][1] += L["수량"]
    위험로트 = [L for L in lots.values() if L["폐기위험"] > 0]
    품목위험 = defaultdict(int)
    for L in 위험로트:
        품목위험[L["품목코드"]] += L["폐기위험"]

    발주들 = 발주_계산(cfg, items, D, lots, po)
    경고수 = {k: sum(1 for r in 경고들 if r["경고"] == k) for k in 경고순서}
    md_rel = f"{cfg['출력_폴더']}/품절안내_{T.isoformat()}.md"

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "요약"
    굵게 = Font(bold=True)
    제목 = Font(bold=True, size=14)
    소제목 = Font(bold=True, size=12)

    def 표머리(row, 값들):
        ws.append(값들)
        for c in ws[ws.max_row]:
            c.font = 굵게
            c.fill = 헤더채움
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    # 이번 주에 할 일 (숫자 근거 포함)
    공급사합 = defaultdict(lambda: {"품목": 0, "박스": 0, "EA": 0})
    for r in 발주들:
        g = 공급사합[r["공급사"]]
        g["품목"] += 1
        g["박스"] += r["박스"]
        g["EA"] += r["EA"]
    총박스 = sum(r["박스"] for r in 발주들)
    총EA = sum(r["EA"] for r in 발주들)
    발주해도코드 = {r["품목코드"] for r in 경고들 if r["경고"] == 경고_발주해도}
    급한발주 = sum(1 for r in 발주들 if r["품목코드"] in 발주해도코드)
    if 발주들:
        큰곳 = max(공급사합.items(), key=lambda kv: kv[1]["박스"])
        할일1 = (f"발주: 판매 품목 {len(발주들)}개의 가용 재고가 재주문점보다 적어 공급사 {len(공급사합)}곳에 "
               f"{총박스:,}박스({총EA:,}EA)를 발주한다. 가장 많은 곳은 {큰곳[0]} {큰곳[1]['박스']:,}박스이고, "
               f"이 중 {급한발주}개 품목은 오늘 발주해도 도착 전에 품절된다(«발주추천» 시트).")
    else:
        할일1 = "발주: 가용 재고가 재주문점보다 적은 판매 품목이 없어 이번 주 발주는 없다."
    지연품목 = sum(1 for r in 경고들 if r["지연"])
    할일2 = (f"품절: 지금 품절 {경고수[경고_품절]}개 · 입고 전 품절 {경고수[경고_입고전]}개 · "
           f"발주해도 품절 {경고수[경고_발주해도]}개, 모두 {len(경고들)}개 품목을 영업팀에 안내하고({md_rel}), "
           f"입고가 늦어진 발주가 걸린 {지연품목}개 품목은 구매팀에 입고일을 확인한다.")
    못나감 = [L for L in lots.values() if L["상태"] in (상태_유통지남, 상태_기한지남)]
    큰위험 = max(품목위험.items(), key=lambda kv: kv[1]) if 품목위험 else None
    할일3 = (f"유통기한: 출고할 수 없는 로트 {len(못나감)}개({sum(L['수량'] for L in 못나감):,}EA — "
           f"유통기한 지남 {상태별[상태_유통지남][0]}개 · 출고 기한 지남 {상태별[상태_기한지남][0]}개)를 출고 대상에서 빼고, "
           f"기한 안에 못 팔 폐기 위험 {sum(L['폐기위험'] for L in 위험로트):,}EA({len(위험로트)}개 로트)의 처리를 정한다"
           + (f" — 가장 큰 품목은 {items[큰위험[0]]['품목명']}({큰위험[0]}) {큰위험[1]:,}EA." if 큰위험 else "."))

    ws.append([f"재고 점검표 — {T.isoformat()}({'월화수목금토일'[T.weekday()]})"])
    ws["A1"].font = 제목
    ws.append([])
    ws.append(["이번 주에 할 일"])
    ws.cell(ws.max_row, 1).font = 소제목
    for i, t in enumerate([할일1, 할일2, 할일3], start=1):
        ws.append([f"{i}. {t}"])
        r = ws.max_row
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=10)
        ws.cell(r, 1).alignment = Alignment(wrap_text=True, vertical="top")
        ws.row_dimensions[r].height = 48
    ws.append([])

    ws.append(["경고별 건수"])
    ws.cell(ws.max_row, 1).font = 소제목
    표머리(None, ["구분", "경고", "건수", "단위", "수량", "볼 시트"])
    n점검 = sum(1 for r in chk.rows if r[0] == "확인")
    for row in [
        ["발주", "발주 추천", len(발주들), "품목", f"{총박스:,}박스 · {총EA:,}EA", "발주추천"],
        ["품절", 경고_품절, 경고수[경고_품절], "품목", "", "품절경고"],
        ["품절", 경고_입고전, 경고수[경고_입고전], "품목", "", "품절경고"],
        ["품절", 경고_발주해도, 경고수[경고_발주해도], "품목", "", "품절경고"],
        ["유통기한", 상태_유통지남, 상태별[상태_유통지남][0], "로트", f"{상태별[상태_유통지남][1]:,}EA", "유통기한"],
        ["유통기한", 상태_기한지남, 상태별[상태_기한지남][0], "로트", f"{상태별[상태_기한지남][1]:,}EA", "유통기한"],
        ["유통기한", "폐기 위험", len(위험로트), "로트", f"{sum(L['폐기위험'] for L in 위험로트):,}EA", "유통기한"],
        ["데이터", "기준 없음 (품목 시트에 없는 코드, 점검에서 뺌)", len(chk.기준없음), "코드", "", "기준 없음"],
        ["데이터", "확인할 점검 항목", n점검, "항목", "", "점검"],
    ]:
        ws.append(row)
        c = ws.cell(ws.max_row, 2)
        if c.value in 상태색:
            c.fill = PatternFill("solid", fgColor=상태색[c.value])
    ws.append([])

    # 단종 품목 재고 (메모 9: 발주하지 않고 임박 관리만)
    ws.append(["단종 품목 재고"])
    ws.cell(ws.max_row, 1).font = 소제목
    표머리(None, ["품목코드", "품목명", "보관", "재고(EA)", "재고(박스)", "로트 수", "출고 가능(EA)",
               "출고 불가(EA)", "폐기 위험(EA)", "가장 빠른 유통기한"])
    단종합 = [0, 0.0]
    for code, it in items.items():
        if it["상태"] != "단종":
            continue
        ls = [L for L in lots.values() if L["품목코드"] == code]
        qty = sum(L["수량"] for L in ls)
        가능 = sum(L["수량"] for L in ls if L["상태"] == 상태_가능)
        exps = [L["유통기한"] for L in ls if L["유통기한"]]
        ws.append([code, it["품목명"], it["보관"], qty, round(qty / it["입수"], 1), len(ls), 가능, qty - 가능,
                   품목위험.get(code, 0), min(exps) if exps else ("재고 없음" if not ls else "유통기한 없음")])
        ws.cell(ws.max_row, 10).number_format = "yyyy-mm-dd"
        단종합[0] += qty
        단종합[1] += qty / it["입수"]
    ws.append(["합계", "", "", 단종합[0], round(단종합[1], 1)])
    for c in ws[ws.max_row]:
        c.font = 굵게
    ws.append([])

    ws.append(["기준"])
    ws.cell(ws.max_row, 1).font = 소제목
    for k, v in [
        ("재고현황", 재고경로.relative_to(ROOT).as_posix()),
        ("수불 기간(합친 결과)", f"{수불기간[0]} ~ {수불기간[1]}"),
        ("일평균 구간", f"{S} ~ {E} (28일, 첫 출고가 이 안이면 첫 출고일부터)"),
        ("출고 기한", "마지막 출고 가능일 = 유통기한 − ceil(유통기한(일) ÷ 3)"),
        ("재주문점 · 목표 재고", "일평균 × (리드타임 + 안전일수) · 일평균 × (리드타임 + 안전일수 + 7), 안전일수 냉장 3 · 냉동/상온 7"),
        ("로트 상태(로트 수 / EA)", " · ".join(f"{s} {상태별[s][0]} / {상태별[s][1]:,}" for s in (상태_가능, 상태_기한지남, 상태_유통지남))),
        ("작성", dt.datetime.now().strftime("%Y-%m-%d %H:%M") + " · 재고점검.py · 재고기준.yaml 버전 "
         + str(yaml.safe_load(기준파일.read_text(encoding="utf-8")).get("버전"))),
    ]:
        ws.append([k, v])
        ws.cell(ws.max_row, 1).font = 굵게
    for col, w in zip("ABCDEFGHIJ", [16, 30, 8, 10, 18, 10, 13, 13, 13, 18]):
        ws.column_dimensions[col].width = w

    # 발주추천
    ws2 = 시트(wb, "발주추천", ["공급사", "품목코드", "품목명", "보관", "일평균 출고(EA/일)", "출고 가능 재고(EA)",
                            "입고 예정(EA)", "가용 재고(EA)", "리드타임(일)", "안전재고 일수", "재주문점(EA)",
                            "목표 재고(EA)", "부족(EA)", "입수(EA/박스)", "최소발주(박스)", "추천 박스", "추천 EA",
                            "최소발주 적용", "품절 경고"],
               [[r["공급사"], r["품목코드"], r["품목명"], r["보관"], r["일평균"], r["출고가능"], r["입고예정"],
                 r["가용"], r["리드타임"], r["안전일수"], r["재주문점"], r["목표"], r["부족"], r["입수"],
                 r["최소발주"], r["박스"], r["EA"], "예" if r["최소발주적용"] else "",
                 next((w["경고"] for w in 경고들 if w["품목코드"] == r["품목코드"]), "")] for r in 발주들],
               소수열=("일평균 출고(EA/일)", "재주문점(EA)", "목표 재고(EA)", "부족(EA)"), 색열="품절 경고")
    본표범위 = ws2.dimensions
    c0 = 21  # U열부터 공급사별 합계
    헤더 = ["공급사", "품목 수", "추천 박스", "추천 EA", "리드타임(일)", "도착 예정일"]
    for j, h in enumerate(헤더):
        c = ws2.cell(1, c0 + j, h)
        c.font = 굵게
        c.fill = 헤더채움
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    LT = {it["공급사"]: it["리드타임"] for it in items.values()}
    rows = sorted(공급사합.items(), key=lambda kv: -kv[1]["박스"])
    for i, (g, v) in enumerate(rows, start=2):
        for j, val in enumerate([g, v["품목"], v["박스"], v["EA"], LT[g], T + dt.timedelta(days=LT[g])]):
            ws2.cell(i, c0 + j, val)
        ws2.cell(i, c0 + 5).number_format = "yyyy-mm-dd"
    i = len(rows) + 2
    for j, val in enumerate(["합계", len(발주들), 총박스, 총EA]):
        ws2.cell(i, c0 + j, val).font = 굵게
    for j, w in enumerate([12, 8, 10, 10, 10, 12]):
        ws2.column_dimensions[get_column_letter(c0 + j)].width = w
    ws2.auto_filter.ref = 본표범위

    시트(wb, "품절경고", ["경고", "품목코드", "품목명", "공급사", "보관", "일평균 출고(EA/일)", "출고 가능 재고(EA)",
                     "소진 일수", "품절 예상일", "리드타임(일)", "입고 예정(EA)", "입고 예정(박스)", "입고예정일(가장 빠른)",
                     "입고 지연", "발주번호"],
         [[r["경고"], r["품목코드"], r["품목명"], r["공급사"], r["보관"], r["일평균"], r["출고가능재고"],
           r["소진일수"], r["품절예상일"], r["리드타임"], r["입고EA"], r["입고박스"], r["첫입고일"],
           "지연" if r["지연"] else "", r["발주번호"]] for r in 경고들],
         날짜열=("품절 예상일", "입고예정일(가장 빠른)"), 소수열=("일평균 출고(EA/일)", "소진 일수"), 색열="경고")

    시트(wb, "유통기한", ["구분"] + 공통헤더 + ["일평균 출고(EA/일)", "기한 내 팔림(EA)", "위험 수량(EA)", "위험 수량(박스)"],
         경고, 날짜열=날짜, 소수열=("일평균 출고(EA/일)",), 색열="구분")

    로트행 = [[L["상태"]] + 행공통(L) + [D[L["품목코드"]][0], L["팔림"], L["폐기위험"]] for L in order]
    시트(wb, "로트", ["로트 상태"] + 공통헤더 + ["일평균 출고(EA/일)", "기한 내 팔림(EA)", "폐기 위험(EA)"],
         로트행, 날짜열=날짜, 소수열=("일평균 출고(EA/일)",), 색열="로트 상태")

    품목행 = []
    for code, it in items.items():
        d, 합, 분모, 첫 = D[code]
        재고합 = sum(L["수량"] for L in lots.values() if L["품목코드"] == code)
        품목행.append([code, it["품목명"], it["상태"], it["보관"], it["유통기한일"], 합, 분모, d, 첫, 재고합,
                     품목위험.get(code, 0)])
    시트(wb, "품목별", ["품목코드", "품목명", "품목상태", "보관", "유통기한(일)", "28일 출고합(EA)", "분모(일)",
                    "일평균 출고(EA/일)", "첫 출고일", "재고(EA)", "폐기 위험(EA)"],
         품목행, 날짜열=날짜, 소수열=("일평균 출고(EA/일)",))

    시트(wb, "점검", ["수준", "파일", "내용", "건수", "예"], chk.rows, 폭={"내용": 60, "예": 70})

    # 기준 없음: 품목 시트에 없는 코드. 기준을 추측해 채우지 않고, 품목 시트에 넣을 칸을 비워 둔다.
    if chk.기준없음:
        bw = []
        for code, g in sorted(chk.기준없음.items()):
            bw.append([code, " · ".join(sorted(g["파일"])), g["품목명"], g["재고EA"], len(g["로트"]),
                       g["발주박스"], ", ".join(g["발주번호"]), ", ".join(sorted(g["발주공급사"])),
                       g["입고예정일"], g["수불행"], None, None, None, None, None])
        wsb = 시트(wb, "기준 없음", ["품목코드", "나온 파일", "품목명(재고현황)", "재고(EA)", "로트 수", "발주잔량(박스)",
                                 "발주번호", "발주잔량에 적힌 공급사", "입고예정일", "수불 행 수",
                                 "넣을 값: 공급사", "넣을 값: 리드타임(일)", "넣을 값: 입수(EA/박스)",
                                 "넣을 값: 최소발주(박스)", "넣을 값: 유통기한(일)"],
                   bw, 날짜열=("입고예정일",))
        for row in wsb.iter_rows(min_row=1, min_col=11, max_col=15):
            for c in row:
                c.fill = PatternFill("solid", fgColor="FFF2CC")
        wb.move_sheet(wsb, offset=-(len(wb.sheetnames) - 2))

    out = ROOT / cfg["출력_폴더"] / f"재고점검_{T.isoformat()}.xlsx"
    out.parent.mkdir(exist_ok=True)
    wb.save(out)

    # 지난 기준일 대비: 저장한 이번 결과와 지난 결과 파일을 같은 방법으로 읽어 비교
    지난 = 지난결과_찾기(cfg, T)
    if 지난:
        비교 = 비교_행(결과_읽기(지난[1]), 결과_읽기(out))
        제목 = f"지난 기준일 {지난[0]} 결과({지난[1].name})와 비교"
    else:
        비교 = [["", "비교할 지난 결과 없음", None, None, None, f"{cfg['출력_폴더']}/ 에 {T} 이전 재고점검_*.xlsx가 없음"]]
        제목 = "지난 결과 없음"
    wsc = 시트(wb, "지난주 대비", ["구분", "항목", "지난", "이번", "변화", "내용"], 비교, 폭={"항목": 26, "내용": 90})
    wb.move_sheet(wsc, offset=-(len(wb.sheetnames) - 2))
    wb["요약"].append(["지난 기준일 비교", 제목 + " → «지난주 대비» 시트"])
    wb["요약"].cell(wb["요약"].max_row, 1).font = Font(bold=True)
    wb.save(out)
    md = out.parent / f"품절안내_{T.isoformat()}.md"
    안내문(T, 경고들, md)

    print(f"저장: {out.relative_to(ROOT).as_posix()}")
    print("\n[이번 주에 할 일]")
    for i, t in enumerate([할일1, 할일2, 할일3], start=1):
        print(f"{i}. {t}")
    print("\n[경고별 건수]")
    print(f"로트 상태: " + " · ".join(f"{s} {상태별[s][0]}개({상태별[s][1]:,}EA)"
                                    for s in (상태_가능, 상태_기한지남, 상태_유통지남)))
    print(f"폐기 위험: {len(위험로트)}개 로트, {sum(L['폐기위험'] for L in 위험로트):,}EA")
    print(f"발주 추천: {len(발주들)}개 품목, {sum(r['박스'] for r in 발주들):,}박스")
    print("품절 경고: " + " · ".join(f"{k} {sum(1 for r in 경고들 if r['경고'] == k)}개" for k in 경고순서))
    print(f"안내문: {md.relative_to(ROOT).as_posix()}")
    if chk.기준없음:
        print(f"기준 없음: {len(chk.기준없음)}개 — " + ", ".join(
            f"{c}({'·'.join(sorted(g['파일']))})" for c, g in sorted(chk.기준없음.items())))
    else:
        print("기준 없음: 0개")
    print("\n[공급사별 발주 합계] 공급사 | 품목 | 박스 | EA | 도착 예정일")
    LT공급 = {it["공급사"]: it["리드타임"] for it in items.values()}
    for g, v in sorted(공급사합.items(), key=lambda kv: -kv[1]["박스"]):
        print(f"{g} | {v['품목']} | {v['박스']:,} | {v['EA']:,} | {T + dt.timedelta(days=LT공급[g])}")
    print(f"합계 | {len(발주들)} | {총박스:,} | {총EA:,} |")
    print(f"\n[지난 기준일 대비] {제목}")
    if 지난:
        for r in 비교:
            if r[0] == "공급사별 박스" and r[4] == 0:
                continue
            if r[5] and r[2] is None:
                print(f"{r[0]} · {r[1]}: {r[3]}건 — {r[5]}")
            else:
                print(f"{r[0]} · {r[1]}: {r[2]:,} → {r[3]:,} ({r[4]:+,}{r[5]})")


if __name__ == "__main__":
    main()
