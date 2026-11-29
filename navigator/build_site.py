# -*- coding: utf-8 -*-
"""
build_site.py — 자격증 법령 네비게이터 (통합 1파일 빌더 · v2: Q-RADAR 단일 원장 · B안 노선도)
================================================================
두 화면을 '한 개의 index.html'로 굽는다. 상단 탭을 누르면 페이지 이동 없이
보이는 화면만 바뀐다(SPA식).
  · 탭1 「법령 제개정에 따른 자격증 활용도 모니터링」 — 법령 카드(월별 기간선택 + 검색)
  · 탭2 「자격증별 채용시장 우대사항 모니터링」      — 자격증 카드(빈도순 배지 + 2차 팝업)
서버 불필요(GitHub Actions → Pages).

[실행]
  운영(기본):
    클라우드 → QRADAR_SA_JSON, QRADAR_SHEET_ID, QRADAR_WORKSHEET(기본 "국가기술자격 관련법령")
    ※ v2(2026-07-05): 시트 2개(monitor+RADAR) → Q-RADAR 통합 대장 1개로 단일화. 스킨=B안 「법령 노선도」.
  로컬 테스트 → LOCAL_XLSX, LOCAL_SHEET
  옵션: M_MAX(기본 5000), R_MAX(기본 9999), OUT_DIR(기본 dist)
"""
import os, re, json, html, hashlib, datetime, shutil
from collections import defaultdict, Counter
from urllib.parse import quote

OUT_DIR = os.environ.get("OUT_DIR", "dist")
M_MAX = int(os.environ.get("M_MAX", "5000"))
R_MAX = int(os.environ.get("R_MAX", "9999"))

MCOL = {"law":"법령명","ministry":"소관부처","date":"시행일자","kind":"개정유형",
        "summary1":"활용도_상세","summary2":"주요 제·개정내용",
        "certs":"관련 종목","article":"근거조문","link":"조문별 다이렉트 링크"}
RCOL = {"law":"법령명","article":"근거조문","pref":"우대분류","certs":"관련 종목",
        "t1type":"Track1_취급유형","t1risk":"Track1_위험도","t2":"Track2_효용코드",
        "sjb":"중처법대상","detail":"상세 분석 결과","summary":"조문 요약","rel":"연관도",
        "eff":"시행일자","reason":"검토사유","links":"조문별 다이렉트 링크","flag":"우대여부","review":"검토필요"}
PREF_ORDER = ["의무고용","직무권한부여","인사우대","시험면제","기타"]
PREF_COLOR = {"의무고용":"#C0492F","직무권한부여":"#1F6FB2","인사우대":"#0F6E56","시험면제":"#5B4BB0","기타":"#8A8F98"}

def py_pref_badge(p):
    """파이썬 측 우대분류 뱃지 HTML (JS의 pfBadge와 동일 모양)."""
    p = str(p or "기타").strip() or "기타"
    return f'<span class="pf" style="--c:{PREF_COLOR.get(p,"#8A8F98")}">{esc(p)}</span>'

TRACK1_TYPE = {
 "A":["신분형성형","자격 취득이 행정청 면허로 이어져 평생 직업·신분을 부여하는 유형."],
 "B":["영업요건형","사업 등록·허가·지정 시 자격자 보유가 의무인 유형."],
 "C":["직역독점형","특정 직무(선임·배치·서명·확인)를 자격자만 수행할 수 있는 유형."],
 "D":["인사가산형","공무원·근로자의 채용·승진·평정·보수에 부가로 우대되는 유형."],
 "E":["검정연계형","다른 자격·시험의 응시자격·시험면제와 연계되는 유형."]}
TRACK1_RISK = {
 "N":["무관","자격이 직역 진입 조건이 아니라 부가우대만 주는 경우."],
 "L":["저위험","자격이 진입 조건이나 학력·경력·유사자격으로 우회 가능."],
 "M":["중위험","법령이 인정하는 복수 자격 중 하나로 대체 가능(우회로 존재)."],
 "H":["고위험","자격과 경력을 동시에 요구해 경력 선행 조건이 되는 경우."],
 "C":["임계위험","단일 자격만 인정되어 대체 경로가 없는 경우."]}
TRACK2 = {
 "Ⅰ-1":["면허전환형","Ⅰ 직업창출형","자격 취득이 행정청 면허로 이어져 평생 직업·신분을 부여."],
 "Ⅰ-2":["개업창업형","Ⅰ 직업창출형","자격자 본인이 단독으로 직무를 수행·서명할 수 있어 1인 사업이 가능."],
 "Ⅰ-3":["자격연계형","Ⅰ 직업창출형","자격 취득이 다른 법령의 자격(자격증 발급·자격 부여)을 얻는 요건·경로가 되는 유형."],
 "Ⅰ-4":["등록·인정형","Ⅰ 직업창출형","자격 취득이 기술자 등급 인정·등록·신고의 요건이 되어 경력수첩·등록증 등 신분이 생기는 유형."],
 "Ⅰ-5":["영업우대형","Ⅰ 직업창출형","영업의 면허·허가·등록에서 자격자 본인이 우선순위·우대를 받는 유형(보장은 아님)."],
 "Ⅱ-1":["등록필수형","Ⅱ 취업관문형","사업체 등록·허가 시 자격자를 일정 인원 이상 보유해야 하는 유형."],
 "Ⅱ-2":["지정인력형","Ⅱ 취업관문형","국가 지정·위탁·대행 기관(검사·검정·인증·진단 등)의 인력 요건."],
 "Ⅱ-3":["전속배치형","Ⅱ 취업관문형","사업장에 단일 자격자만 선임 가능(대체 불가). 매우 드문 유형."],
 "Ⅱ-4":["선택배치형","Ⅱ 취업관문형","법령이 인정하는 복수 자격 중 택일하여 선임하는 유형."],
 "Ⅱ-5":["현장배치형","Ⅱ 취업관문형","공사·사업장 규모·종별에 따라 자격자를 배치하는 유형."],
 "Ⅲ-1":["부가우대(시험면제)","Ⅲ 부가우대형","다른 자격·면허·임용시험에서 시험과목을 면제받는 유형."],
 "Ⅲ-2":["부가우대(인사)","Ⅲ 부가우대형","채용·보수·평정·승진 등 인사에서 우대받는 유형."],
 "Ⅲ-3":["부가우대(위촉·자문)","Ⅲ 부가우대형","위원회·심의위원·시험위원 등 자문성 위촉 자격."],
 "Ⅳ-0":["제외","분류 외","중복·삭제·이관 등 분류 대상에서 제외된 조항."]}


# ───────── 공통 유틸 ─────────
def _sheet_key(v):
    m = re.search(r"/d/([A-Za-z0-9_-]+)", str(v or "")); return m.group(1) if m else str(v or "").strip()
def _client(raw): 
    import gspread; return gspread.service_account_from_dict(json.loads(raw.strip(), strict=False))
def digits(v): return re.sub(r"\D", "", str(v or ""))[:8]
def fmt_date(v):
    d = digits(v); return f"{d[:4]}.{d[4:6]}.{d[6:]}" if len(d) == 8 else str(v or "")
def esc(v): return html.escape(str(v or "").strip())
def law_url_name(name): return f"https://www.law.go.kr/법령/{quote(str(name or '').strip())}"

# 사전에 '·'(가운뎃점)가 포함된 정식 종목명 (분리 시 보호해야 함)
DOT_CERTS = ["항공전기·전자정비기능사"]
# ★2026-09-16 포괄형 종목 토큰 — core/hrdk_law_core/certs.py 의 SCOPE_TOKEN_ALL 과 같은 값.
#   (네비게이터는 core 패키지에 의존하지 않으므로 값을 여기 한 번 더 둔다. 바꿀 때 두 곳 함께.)
#   법령이 개별 종목 대신 '국가기술자격 취득자' 전체를 우대하면 관련 종목 칸에 이 토큰만 들어온다.
#   → 종목 카드로 만들지 않고, 우대여부 O이면 '전 종목 공통 우대' 로 별도 섹션에 표시한다.
SCOPE_TOKEN_ALL = "[전종목]"

def is_scope_all(raw):
    """관련 종목 칸이 포괄형 토큰([전종목])을 담고 있는가."""
    return SCOPE_TOKEN_ALL in re.sub(r"\s", "", str(raw or ""))

def split_certs(raw):
    """관련 종목 문자열 분리. 괄호 안 쉼표 + 사전의 가운뎃점 종목명을 보호한 뒤
    쉼표/슬래시/가운뎃점/줄바꿈으로 분리한다."""
    s = str(raw or "")
    # 1) 사전의 '·' 종목명 보호 (가운뎃점을 임시기호로)
    for dc in DOT_CERTS:
        s = s.replace(dc, dc.replace("·", "㉿"))
    # 2) 괄호 안 쉼표 보호
    s = re.sub(r"\(([^)]*)\)", lambda m: "(" + m.group(1).replace(",", "§") + ")", s)
    # 3) 분리 후 복원
    parts = [c.strip().replace("§", ",").replace("㉿", "·") for c in re.split(r"[,/·\n]", s) if c.strip()]
    # '없음'류 무효 토큰 제거 — 빈칸과 완전 동일 취급 (유령 '없음' 자격증 그룹 방지)
    # 포괄형 토큰 [전종목]은 종목명이 아니므로 제외 (is_scope_all 로 별도 판별)
    return [c for c in parts if c not in ("없음", "-", "–", "해당없음") and re.sub(r"\s", "", c) != SCOPE_TOKEN_ALL]

def fmt_eff(s):
    """시행일자 표기: '20220103' → '2022.01.03'. 형식 다르면 원문 그대로."""
    d = re.sub(r"\D", "", str(s or ""))
    if len(d) == 8:
        return f"{d[:4]}.{d[4:6]}.{d[6:]}"
    return str(s or "").strip()

def parse_links(raw):
    """'▶ 법령명 제71조\\nhttps://...\\n▶ ...\\nhttps://...' → [{'t':제목,'u':url}].
    제목 줄(▶) 다음에 오는 http(s) 줄을 짝지어 묶는다."""
    s = str(raw or "").strip()
    if not s:
        return []
    lines = [ln.strip() for ln in s.splitlines() if ln.strip()]
    out, pend = [], None
    for ln in lines:
        if ln.startswith("http"):
            label = pend or "법령 원문"
            out.append({"t": re.sub(r"^▶\s*", "", label), "u": ln})
            pend = None
        else:
            pend = ln
    # 제목 없이 URL만 있거나, ▶만 있고 URL 없는 경우도 안전 처리
    return out
def tok(v): return str(v or "").split(" ")[0].strip()  # "B (영업요건형)" -> "B"


# ───────── 로드 (v2: Q-RADAR 단일 원장) ─────────
# 통합 대장 탭 하나를 한 번만 읽어(캐시) 두 화면이 나눠 쓴다.
_LEDGER = None
def load_ledger():
    global _LEDGER
    if _LEDGER is not None:
        return _LEDGER
    ws_name = os.environ.get("QRADAR_WORKSHEET", "국가기술자격 관련법령")
    lx = os.environ.get("LOCAL_XLSX", "").strip()
    if lx:
        import pandas as pd
        sh = os.environ.get("LOCAL_SHEET", ws_name)
        _LEDGER = pd.read_excel(lx, sheet_name=sh).fillna("").to_dict("records")
        return _LEDGER
    gc = _client(os.environ["QRADAR_SA_JSON"])
    # ★2026-09-05: 구글 503 일시 장애 대응 — 접속 5회 지수 백오프 (백업 1차 방어와 동일)
    import time as _t
    _wait = 20
    for _n in range(1, 6):
        try:
            _LEDGER = gc.open_by_key(_sheet_key(os.environ["QRADAR_SHEET_ID"])).worksheet(ws_name).get_all_records()
            if _n > 1: print(f"· 시트 접속 성공 ({_n}차 시도)")
            break
        except Exception as _e:
            print(f"  ⚠ 시트 접속 {_n}차 실패 — {_e}")
            if _n == 5: raise
            _t.sleep(_wait); _wait *= 2
    return _LEDGER

def _nospace(s): return re.sub(r"\s+", "", str(s or ""))

def load_monitor():
    """화면1(활용도 모니터링): 연관도 = 연관높음·단순관련 — 구 monitor 탭과 동일 범위."""
    keep = {"연관높음", "단순관련"}
    return [r for r in load_ledger() if str(r.get("연관도") or "").strip() in keep]

def load_radar():
    """화면2(우대사항): 기본(R_SCOPE=pref)은 진짜 우대만(연관도=우대 또는 실우대분류 4종).
    R_SCOPE=all 이면 v1처럼 관련 법령 전체 포함(비우대는 '기타' 배지)."""
    if os.environ.get("R_SCOPE", "pref").strip().lower() == "all":
        return load_ledger()
    REAL_PREF = {"의무고용", "직무권한부여", "인사우대", "시험면제"}
    out = []
    for r in load_ledger():
        rel = str(r.get("연관도") or "").strip()
        pf = str(r.get(RCOL["pref"]) or "").strip()
        if rel == "우대" or pf in REAL_PREF:
            out.append(r)
    return out



# ───────── 총괄현황(OV) 데이터 ─────────
OV_DAYS = int(os.environ.get("OV_DAYS", "120"))
_REAL_PREF = {"의무고용", "직무권한부여", "인사우대", "시험면제"}

def load_overview():
    """총괄현황표 골격(성공 건수 dict, 실패일 dict). 실패일은 숨기지 않고
    공개 고정 문구로 표기(★2026-08-03 정직 표기 전환).
    시트 접근 실패 시 빈 dict → 대장 날짜만으로 표를 구성(무중단)."""
    try:
        lc = os.environ.get("LOCAL_OV_CSV", "").strip()
        if lc:
            import csv as _csv
            rows = list(_csv.DictReader(open(lc, encoding="utf-8-sig")))
        else:
            gc = _client(os.environ["QRADAR_SA_JSON"])
            rows = gc.open_by_key(_sheet_key(os.environ["QRADAR_SHEET_ID"])).worksheet(
                os.environ.get("QRADAR_OV_WS", "총괄현황표")).get_all_records()
    except Exception as _ov_e:
        print(f"  ⚠️ 총괄현황표 읽기 실패 — 대장 날짜만으로 구성(무중단): {str(_ov_e)[:60]}")
        return {}, {}   # ★버그픽스: []를 반환하면 build_ov의 sched.get()에서 전체 빌드가 죽음
    out, fails = {}, {}
    for r in rows:
        d = digits(r.get("시행일자"))
        if len(d) != 8:
            continue
        st = str(r.get("모니터링 상태") or "")
        if any(k in st for k in ("❌", "🔴", "실패")):
            fails[d] = True   # ★2026-08-03: 실패일 수집(공개 문구 표기용)
            continue
        try:
            out[d] = int(digits(r.get("총 검토건수")) or 0)
        except Exception:
            out[d] = 0
    return out, fails


def build_ov(midx, rc_idx):
    """총괄현황 페이로드: 골격=총괄현황표∪대장 날짜 / 수치=대장 재계산(합의 ⓐ)."""
    by = defaultdict(list)
    for r in load_ledger():
        d = digits(r.get("시행일자"))
        if len(d) == 8:
            by[d].append(r)
    sched, fails = load_overview()
    dates = sorted(set(by) | set(sched) | set(fails), reverse=True)[:OV_DAYS]
    WD = "월화수목금토일"
    ovd = []
    for d in dates:
        rl = by.get(d, [])
        # ★2026-08-03: 완전 실패일(성공 행·대장 행 모두 없음) → 공개 문구 행으로 표기
        if d in fails and d not in sched and not rl:
            dt = datetime.date(int(d[:4]), int(d[4:6]), int(d[6:8]))
            ovd.append({"d": f"{d[:4]}-{d[4:6]}-{d[6:8]}", "w": WD[dt.weekday()],
                        "g": 0, "t": 0, "r": 0, "p": 0, "b": {}, "L": [], "f": 1})
            continue
        rel = [r for r in rl if str(r.get("연관도") or "").strip() in ("연관높음", "단순관련")]
        pref = [r for r in rl if str(r.get("우대분류") or "").strip() in _REAL_PREF
                or str(r.get("연관도") or "").strip() == "우대"]
        pset = set(map(id, pref))
        b = Counter(str(r.get("우대분류") or "").strip() for r in pref)
        L = []
        for r in rl:
            k = (_nospace(r.get("법령명")), digits(r.get("시행일자")))
            e = {}
            if k in midx:
                e["i"] = midx[k]
            else:
                e["n"] = str(r.get("법령명") or "").strip()
                e["rl"] = str(r.get("연관도") or "").strip() or "해당없음"
                mj = str(r.get("주요 제·개정내용") or "").strip().lstrip("- ").split("\n")[0]
                if mj:
                    e["mj"] = mj[:90]
                cs = split_certs(r.get("관련 종목"))[:4]
                if cs:
                    e["ct"] = cs
            if id(r) in pset:
                e["pf"] = 1
                pn = str(r.get("우대분류") or "").strip()
                e["pn"] = pn if pn in _REAL_PREF else "기타"
            L.append(e)
        dt = datetime.date(int(d[:4]), int(d[4:6]), int(d[6:8]))
        ovd.append({"d": f"{d[:4]}-{d[4:6]}-{d[6:8]}", "w": WD[dt.weekday()],
                    "g": sched.get(d, len(rl)),
                    "t": len(rl), "r": len(rel), "p": len(pref),
                    "b": {k2: v for k2, v in b.items() if k2 in _REAL_PREF}, "L": L})
    # 스파크라인(최근 8주) + TOP5(최근 30일, 관계법령 기준)
    today = (datetime.datetime.utcnow() + datetime.timedelta(hours=9)).date()
    wk = lambda x: x - datetime.timedelta(days=x.weekday())
    w0 = wk(today) - datetime.timedelta(weeks=7)
    wcnt, tcnt = Counter(), Counter()
    t_idx = defaultdict(list)
    lim30 = today - datetime.timedelta(days=30)
    for d, rl in by.items():
        dt = datetime.date(int(d[:4]), int(d[4:6]), int(d[6:8]))
        if dt >= w0:
            wcnt[wk(dt)] += len(rl)
        if dt >= lim30:
            for r in rl:
                if str(r.get("연관도") or "").strip() in ("연관높음", "단순관련"):
                    i = midx.get((_nospace(r.get("법령명")), digits(r.get("시행일자"))))
                    for c in split_certs(r.get("관련 종목")):
                        tcnt[c] += 1
                        if i is not None:
                            t_idx[c].append(i)
    spark = [[f"{w.month}/{w.day}~", wcnt.get(w, 0)]
             for w in (w0 + datetime.timedelta(weeks=i) for i in range(8))]
    top = [[c, n, t_idx.get(c, [])] for c, n in tcnt.most_common(10)]
    fresh = max(sched) if sched else (dates[0] if dates else "")
    fresh = f"{fresh[:4]}-{fresh[4:6]}-{fresh[6:8]}" if fresh else "—"
    stats = {"tot": sum(len(v) for v in by.values()),
             "pref": sum(1 for v in by.values() for r in v
                         if str(r.get("우대분류") or "").strip() in _REAL_PREF)}
    return ovd, spark, top, fresh, stats

# ───────── monitor 데이터/카드 ─────────
def m_fields(row):
    certs = split_certs(row.get(MCOL["certs"]))
    arts = [a.strip() for a in re.split(r"[,\n;·]", str(row.get(MCOL["article"]) or "")) if a.strip()]
    mn = str(row.get(MCOL["ministry"]) or "").strip(); kd = str(row.get(MCOL["kind"]) or "").strip()
    dt = fmt_date(row.get(MCOL["date"]))
    lk_raw = str(row.get(MCOL["link"]) or "")
    art_links = parse_links(lk_raw)   # [{t,u}] — 조문별 하이퍼링크
    # 원문 대표 URL: 링크칸이 http로 시작하면 첫 URL, 아니면 법령명 검색 URL
    if art_links:
        base_url = art_links[0]["u"]
    elif lk_raw.strip().startswith("http"):
        base_url = lk_raw.strip()
    else:
        base_url = law_url_name(row.get(MCOL["law"]))
    return {"law":str(row.get(MCOL["law"]) or "").strip(), "month":digits(row.get(MCOL["date"]))[:6],
            "meta":" · ".join(x for x in [mn,dt,kd] if x), "mn":mn, "certs":certs,
            "summary_main":str(row.get(MCOL["summary2"]) or "").strip(),
            "summary_use":str(row.get(MCOL["summary1"]) or "").strip(),
            "articles":arts, "artlinks":art_links, "url":base_url}

def m_card(d, i):
    shown = d["certs"][:4]; extra = len(d["certs"]) - len(shown)
    chips = "".join(f'<span class="chip chip-go" data-c="{esc(c)}" title="이 종목으로 검색">{esc(c)}</span>' for c in shown) + (f'<span class="chip chip-more">+{extra}</span>' if extra>0 else "")
    summ = esc(d["summary_use"] or d["summary_main"] or "요약 준비 중입니다.")
    # meta("부처 · 날짜 · 유형")에서 날짜를 대장 왼쪽 열로 분리
    parts = [p.strip() for p in str(d["meta"] or "").split("·")]
    date_p = next((p for p in parts if re.match(r"\d{4}\.", p)), "")
    rest = " · ".join(p for p in parts if p and p != date_p)
    kind = parts[-1] if len(parts) >= 3 else ""
    return f"""
    <article class="card" data-i="{i}" data-month="{d['month']}">
      <div class="c-date">{esc(date_p) or '—'}<small>{esc(kind) if (kind and kind != date_p) else '시행'}</small></div>
      <h3 class="card-title"><button type="button" class="title-btn">{esc(d['law'])}</button></h3>
      <div class="card-head">{esc(rest)}</div>
      <p class="summary">{summ}</p>
      <div class="chips">{chips}</div>
      <div class="card-foot"><button type="button" class="detail-link">분석 상세 →</button>
        <a class="ext" href="{esc(d['url'])}" target="_blank" rel="noopener">법제처 원문</a></div>
    </article>"""


# ───────── radar 데이터/카드 ─────────
def r_pref_idx(p): return PREF_ORDER.index(p) if p in PREF_ORDER else len(PREF_ORDER)

def r_build(rows):
    entries = []                 # 고유 우대조항(법령·조문 단위)
    cert_map = defaultdict(list) # 자격증 -> entries 인덱스 참조
    nocert = []                  # 종목 미상(우대는 있으나 종목 특정 불가) 목록
    SKIP_REL = {"해당없음", "일반", ""}   # 공개 화면 제외 (연관높음/단순관련만 표시)
    for r in rows:
        rel = str(r.get(RCOL["rel"]) or "").strip()
        if rel in SKIP_REL:
            continue
        # 종목 분리: 괄호 안 쉼표는 보호('소방설비기사(기계분야)'가 안 깨지게)
        certs = split_certs(r.get(RCOL["certs"]))
        law = str(r.get(RCOL["law"]) or "").strip()
        sjb = str(r.get(RCOL["sjb"]) or "").strip() not in ("","비대상","해당없음")
        if not certs:
            # ★2026-09-16 우대여부 O 인 행만 '공통·미특정 우대법령' 섹션으로. (종전에는 우대 아닌
            #   단순관련 행 15건이 '우대법령' 간판 아래 노출되던 정합성 문제 → 차단)
            if str(r.get(RCOL["flag"]) or "").strip().upper() != "O":
                continue
            nc = {
                # k: "공통" = 전 종목 포괄형([전종목] 토큰) / "미특정" = 종목을 특정 못함
                # 공통 확정 표시는 검토필요가 아닐 때만 — 검토필요 O 인 토큰 행은 '미특정(검토 중)' 으로 보수 표기
                "k": "공통" if (is_scope_all(r.get(RCOL["certs"]))
                              and str(r.get(RCOL["review"]) or "").strip().upper() != "O") else "미특정",
                "law": law,
                "p": str(r.get(RCOL["pref"]) or "").strip() or "기타",
                "a": str(r.get(RCOL["article"]) or "").strip(),
                "e": fmt_eff(str(r.get(RCOL["eff"]) or "").strip()),
                "u": law_url_name(law),
                "t1": tok(r.get(RCOL["t1type"])), "t1r": tok(r.get(RCOL["t1risk"])),
                "t2": tok(r.get(RCOL["t2"])),
                "s": 1 if sjb else 0,
            }
            _det = str(r.get(RCOL["detail"]) or "").strip()          # 우대사항 상세 분석
            if _det: nc["d"] = _det
            _rsn = str(r.get(RCOL["reason"]) or "").strip()          # 검토사유(공개 순화 적용)
            if _rsn:
                if re.search(r"미확보|다운로드|추출 실패|자동검증|파일 전용", _rsn):
                    nc["r"] = "세부 자격 기준(별표) 자료를 보완·검토 중입니다."
                else:
                    nc["r"] = _rsn
            nocert.append(nc)
            continue
        e = {"law":law, "a":str(r.get(RCOL["article"]) or "").strip(),
             "p":str(r.get(RCOL["pref"]) or "").strip() or "기타",
             "t1":tok(r.get(RCOL["t1type"])), "t1r":tok(r.get(RCOL["t1risk"])), "t2":tok(r.get(RCOL["t2"])),
             "s":1 if sjb else 0}
        eff = str(r.get(RCOL["eff"]) or "").strip()       # 시행일자(제·개정일) 표시용
        if eff: e["e"] = fmt_eff(eff)
        e["_k"] = digits(eff)                              # ★내부 정렬키(최신 판별용, 출력 전 제거)
        det = str(r.get(RCOL["detail"]) or "").strip()    # 관련법령 탭의 상세 분석 결과(직접 보유)
        if det: e["d"] = det
        smy = str(r.get(RCOL["summary"]) or "").strip()   # ★2026-08-08: 조문 요약(무엇이 바뀌었나)
        if smy: e["sm"] = smy
        rsn = str(r.get(RCOL["reason"]) or "").strip()    # 검토사유
        # ★공개 화면 순화(2026-07-07): 내부 운영 문구(별표 미확보·다운로드 실패·자동검증
        #   무효화 등)는 국민 눈높이 고정 문구로 치환. 원문 사유는 시트(내부)에서만 열람.
        if rsn:
            if re.search(r"미확보|다운로드|추출 실패|자동검증|파일 전용", rsn):
                e["r"] = "세부 자격 기준(별표) 자료를 보완·검토 중입니다."
            else:
                e["r"] = rsn
        lk = parse_links(r.get(RCOL["links"]))             # 조문별 다이렉트 링크 [{t,u}]
        if lk: e["lk"] = lk
        ei = len(entries); entries.append(e)
        for c in certs: cert_map[c].append(ei)
    items = sorted(cert_map.items(), key=lambda kv: len({entries[ei]["law"] for ei in kv[1]}), reverse=True)[:R_MAX]
    certs_out = []
    for cert, idxs in items:
        # ★법령명 병합(2026-08-03, v3.9.3): 같은 법령의 복수 제·개정 행(MST 상이)은
        #   대국민 팝업에 1행으로 '병합' 노출 — 근거조문·링크는 전 행 합집합(무손실),
        #   시행일자·상세분석·분류는 최신 행 기준. 택1이 아닌 병합인 이유: 분석 원본이
        #   '개정 조문 중심'이라 행 간 근거가 보완 관계일 수 있음(별표는 매회 전체 포함).
        #   원본 로그·집계 law_count 불변. 대장(Phase 2)도 동일 원칙 적용 예정.
        groups = {}
        for ei in idxs:
            groups.setdefault(entries[ei]["law"], []).append(ei)
        merged_idxs = []
        for lw, eis in groups.items():
            if len(eis) == 1:
                merged_idxs.append(eis[0]); continue
            eis.sort(key=lambda ei: (entries[ei].get("_k",""), ei))   # 과거→최신
            m = dict(entries[eis[-1]])                                 # 최신 행 사본이 대표
            seen_a, arts = set(), []
            for ei in eis:
                for t in [x.strip() for x in re.split(r"[,·]", entries[ei].get("a","")) if x.strip()]:
                    if t not in seen_a: seen_a.add(t); arts.append(t)
            if arts: m["a"] = ", ".join(arts)
            seen_l, lks = set(), []
            for ei in eis:
                for l in (entries[ei].get("lk") or []):
                    k = l.get("t") or l.get("u")
                    if k and k not in seen_l: seen_l.add(k); lks.append(l)
            if lks: m["lk"] = lks
            mi = len(entries); entries.append(m); merged_idxs.append(mi)
        idxs = merged_idxs
        prefs = [p for p,_ in Counter(entries[ei]["p"] for ei in idxs).most_common()]
        idxs_sorted = sorted(idxs, key=lambda ei:(r_pref_idx(entries[ei]["p"]), entries[ei]["law"]))
        certs_out.append({"cert":cert, "prefs":prefs,
                          "law_count":len({entries[ei]["law"] for ei in idxs}),
                          "sjb":any(entries[ei]["s"] for ei in idxs), "idx":idxs_sorted})
    # 종목 미상: 법령명 기준 중복 제거(여러 조문이 같은 법령이면 하나로)
    seen_nc, nocert_uniq = set(), []
    for x in sorted(nocert, key=lambda z: z["law"]):
        if x["law"] in seen_nc: continue
        seen_nc.add(x["law"]); nocert_uniq.append(x)
    for e in entries: e.pop("_k", None)                 # ★내부 정렬키 제거
    return certs_out, entries, len(cert_map), nocert_uniq

# ───────── 종목 딥링크 (★2026-09-09 · 규격 v1.3.1 §2 / Q-Page 요청 항목 B) ─────────
# 카드에 Q-Net 종목코드를 부여해 #/q/{코드} 진입을 가능하게 한다.
# 코드 출처 = 연계 패키지의 번역 사전(codemap, Q-Page 종목마스터 파생 · 부속서 A-5).
# 실패 시 코드 없이 진행 — 딥링크만 비활성화되고 화면·기능은 종전과 동일(격리).
DEEPLINK_YEAR = int(os.environ.get("QPAGE_BASE_YEAR", "2024"))   # 명찰 세대와 동일 기본값

def load_font_face():
    """navigator/fonts/의 서브셋 woff2를 base64로 읽어 @font-face <style>을 돌려준다.

    ★2026-09-15 작업지시(웹폰트 내장) §3: 실사용∪KS완성형 2,565자 서브셋(가변 1파일).
    파일이 없으면 경고 후 빈 문자열 — 시스템 글꼴 폴백(§3-4)으로 화면은 계속 뜬다.
    """
    fp = os.path.join(os.path.dirname(os.path.abspath(__file__)), "fonts", "Pretendard-QRadar.woff2")
    try:
        import base64
        b64 = base64.b64encode(open(fp, "rb").read()).decode("ascii")
        print(f"  · 웹폰트 내장: Pretendard 서브셋 {os.path.getsize(fp)//1024}KB (base64 {len(b64)//1024}KB)")
        return ("<style>@font-face{font-family:'Pretendard';font-style:normal;"
                "font-weight:45 930;font-display:swap;"
                "src:url(data:font/woff2;base64," + b64 + ") format('woff2')}</style>")
    except FileNotFoundError:
        print(f"  ⚠ 폰트 파일 없음({fp}) → 시스템 글꼴 폴백으로 진행(내장 생략)")
        return ""


def load_cert_codes():
    """{정규화 종목명: 종목코드} 사전과 사전 파일 경로를 돌려준다. 실패 시 ({}, None)."""
    try:
        import sys
        sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
        from migrate_tool.pref_export import codemap          # 단일 소스(연도 세대 규칙 포함)
        name2code, _ = codemap.load_maps(year=DEEPLINK_YEAR)
        src = next((c for c in codemap.DEFAULT_CANDIDATES if c.exists()), None)
        return name2code, src
    except Exception as e:
        print(f"  ⚠ 딥링크 코드 사전 로드 실패 → 딥링크 비활성(화면 영향 없음): {e}")
        return {}, None

def attach_codes(certs_out, name2code):
    """certs_out 각 항목에 code 필드 부여(찾지 못하면 빈 문자열)."""
    if not name2code:
        for d in certs_out: d["code"] = ""
        return 0
    n = 0
    for d in certs_out:
        code = name2code.get(re.sub(r"[\s·]", "", str(d.get("cert") or "")), "")
        d["code"] = code
        if code: n += 1
    return n

def check_code_sync(certs_out, dist_dir, src_path):
    """대조 검증(외부 호출 없음 · Q-Page 회신 2026-09-09 §3 이행).

    ① 카드 코드 집합 ↔ 같은 빌드가 만든 pref_export.json items 키 대조
    ② 사전 파일이 오래되면 경고 — 양쪽 산출물이 같은 사전 파생이라
       '통째로 낡은 사전'은 ①로 잡히지 않는 사각지대이므로 별도 감시.
    """
    codes = {d["code"] for d in certs_out if d.get("code")}
    print(f"  · 딥링크 코드 부여: {len(codes)}/{len(certs_out)}종목 (기준연도 {DEEPLINK_YEAR})")
    blank = [d["cert"] for d in certs_out if not d.get("code")]
    if blank:
        print(f"  ⚠ 코드 미부여 {len(blank)}종목(딥링크 없음): {', '.join(blank[:10])}"
              + (" …" if len(blank) > 10 else ""))
    try:
        with open(os.path.join(dist_dir, "pref_export.json"), encoding="utf-8") as f:
            keys = set(json.load(f).get("items", {}).keys())
        only_json = sorted(keys - codes)
        if only_json:
            print(f"  ⚠ pref_export.json에만 있는 코드 {len(only_json)}건: {', '.join(only_json[:10])}"
                  + (" …" if len(only_json) > 10 else ""))
        else:
            print(f"  · 대조 검증 ✓ 카드 코드 ⊇ pref_export items({len(keys)}건)")
    except FileNotFoundError:
        print("  · 대조 검증 생략(pref_export.json 미생성 — 게시 스텝 이전이거나 실패)")
    except Exception as e:
        print(f"  ⚠ 대조 검증 실패(비치명): {e}")
    try:
        if src_path:
            age = (datetime.datetime.now() - datetime.datetime.fromtimestamp(
                os.path.getmtime(src_path))).days
            if age > 400:
                print(f"  ⚠ 종목코드 사전이 {age}일 경과 — 종목마스터 개정 반영이 누락됐을 수 있습니다"
                      f" (build_codemap.py로 재생성 권장 · 부속서 A-5 연 1회).")
    except Exception:
        pass

def r_card(d, i):
    sjb = '<span class="sjb-badge">⚠ 중대재해처벌법 관련</span>' if d["sjb"] else ""
    return f"""
    <article class="card rcard" data-i="{i}" data-code="{esc(d.get('code') or '')}">
      <h3 class="cert"><button type="button" class="title-btn">{esc(d['cert'])}</button></h3>
      <div class="card-foot">
        <div class="foot-meta"><span class="lc">우대 법령 {d['law_count']}개</span>{sjb}</div>
        <div class="foot-action"><button type="button" class="detail-link">우대 근거 상세 →</button></div>
      </div>
    </article>"""


# ───────── 조립 ─────────
def build():
    # monitor
    mrows = [r for r in load_monitor() if len(digits(r.get(MCOL["date"]))) == 8]
    mrows.sort(key=lambda r: digits(r.get(MCOL["date"])), reverse=True)
    mrows = mrows[:M_MAX]
    mdata = [m_fields(r) for r in mrows]
    midx = {(_nospace(r.get(MCOL["law"])), digits(r.get(MCOL["date"]))): i
            for i, r in enumerate(mrows)}
    months = sorted({d["month"] for d in mdata if d["month"]})
    def_to = months[-1] if months else ""; def_from = months[-2] if len(months)>=2 else def_to
    m_total_certs = len({c for d in mdata for c in d["certs"]})
    m_opts = "".join(f'<option value="{m}">{m[:4]}.{m[4:6]}</option>' for m in reversed(months))
    m_cards = "\n".join(m_card(d,i) for i,d in enumerate(mdata)) or '<p class="empty">표시할 법령이 없습니다.</p>'

    # radar
    rrows = load_radar()
    rcerts, rentries, r_total, nocert = r_build(rrows)
    _name2code, _codemap_src = load_cert_codes()          # ★딥링크: 종목코드 부여
    attach_codes(rcerts, _name2code)
    globals()["_DEEPLINK_STATE"] = (rcerts, _codemap_src)  # main()의 대조 검증용
    rc_idx = {d["cert"]: i for i, d in enumerate(rcerts)}
    ovd, ovspark, ovtop, ovfresh, ovstat = build_ov(midx, rc_idx)
    r_cards = "\n".join(r_card(d,i) for i,d in enumerate(rcerts)) or '<p class="empty">자료가 없습니다.</p>'
    # 종목 미상 우대법령 섹션 (자격증 그리드 맨 아래 접이식)
    if nocert:
        nocert_banner = (
            '<button type="button" class="nocert-banner" id="nocert-open">'
            '<span class="nc-ic">🔎</span>'
            '<span class="nc-btxt"><b>전 종목 공통·종목 미특정 우대법령</b> '
            '<span class="nc-cnt">' + str(len(nocert)) + '건</span></span>'
            '<span class="nc-bsub">모든 종목에 공통 적용되거나 종목 특정이 어려운 우대 법령 · 눌러서 보기 →</span>'
            '</button>')
        nocert_json = json.dumps(nocert, ensure_ascii=False).replace("</", "<\\/")
    else:
        nocert_banner = ""
        nocert_json = "[]"

    _mset = set()
    for d in mdata:
        for m in re.split(r"[,·/]", d.get("mn","") or ""):
            m = m.strip()
            if m: _mset.add(m)
    mins_opts = "".join(f'<option value="{esc(m)}">{esc(m)}</option>' for m in sorted(_mset))
    brief_src = os.environ.get("BRIEF_PDF", "briefing_public/latest.pdf")
    if os.path.exists(brief_src):
        os.makedirs(os.path.join(OUT_DIR, "briefing"), exist_ok=True)
        shutil.copy(brief_src, os.path.join(OUT_DIR, "briefing", "latest.pdf"))
        # ★2026-08-05: PDF 임베드(object)는 내장 뷰어 없는 PC·HTML 저장본에서 검게
        #   표출되는 한계 → 빌드 시 쪽별 PNG로 변환해 이미지로 표출(뷰어 불필요·
        #   저장본 호환·모바일 안정). 변환 도구(pdftoppm) 부재 시 종전 방식 자동 폴백.
        pages = []
        if shutil.which("pdftoppm"):
            import subprocess, glob as _g
            for _old in _g.glob(os.path.join(OUT_DIR, "briefing", "page-*.png")):
                os.remove(_old)
            try:
                subprocess.run(["pdftoppm", "-png", "-r", "110",
                                os.path.join(OUT_DIR, "briefing", "latest.pdf"),
                                os.path.join(OUT_DIR, "briefing", "page")],
                               check=True, timeout=120)
                pages = sorted(_g.glob(os.path.join(OUT_DIR, "briefing", "page-*.png")))
            except Exception as _e:
                print(f"  ⚠ 브리핑 이미지 변환 실패 → PDF 임베드 폴백: {_e}")
        if pages:
            imgs = "".join(
                f'<img class="brief-page" src="briefing/{os.path.basename(_p)}" '
                f'alt="월간 이슈브리핑 {_i+1}쪽" loading="lazy">'
                for _i, _p in enumerate(pages))
            brief_html = ('<p class="brief-cap"><a class="brief-dl" href="briefing/latest.pdf" '
                          'download>PDF 원본 내려받기 ⬇</a> 직전 월 이슈브리핑 — 담당자 검토 후 '
                          '게시본입니다.</p>' + imgs)
        else:
            brief_html = ('<object class="brief-pdf" data="briefing/latest.pdf" type="application/pdf">'
                          '<p>브라우저에서 PDF를 표시할 수 없습니다. <a href="briefing/latest.pdf">내려받기</a></p></object>'
                          '<p class="brief-cap">직전 월 이슈브리핑 — 담당자 검토 후 게시본입니다. '
                          '<a href="briefing/latest.pdf" download>PDF 내려받기 ⬇</a></p>')
    else:
        brief_html = '<p class="brief-empty">이달의 브리핑은 담당자 검토 후 게시될 예정입니다.</p>'

    out = PAGE
    repl = {
      "@@M_OPTS@@":m_opts, "@@M_DEF_FROM@@":def_from, "@@M_DEF_TO@@":def_to,
      "@@M_TOTAL_CERTS@@":str(m_total_certs), "@@M_CARDS@@":m_cards,
      "@@R_CARDS@@":r_cards, "@@R_TOTAL@@":str(r_total), "@@NOCERT@@":nocert_banner, "@@NOCERT_JSON@@":nocert_json,
      "@@BUILT_AT@@":(datetime.datetime.utcnow() + datetime.timedelta(hours=9)).strftime("%Y.%m.%d"),
      "@@FONT_FACE@@":load_font_face(),  # ★2026-09-04 KST 보정(249행 관례와 통일) — UTC 러너의 새벽 빌드가 전날로 각인되던 문제
      "@@MLAWS@@":json.dumps(mdata, ensure_ascii=False).replace("</","<\\/"),
      "@@RCERTS@@":json.dumps(rcerts, ensure_ascii=False).replace("</","<\\/"),
      "@@RENTRIES@@":json.dumps(rentries, ensure_ascii=False).replace("</","<\\/"),
      "@@T1TYPE@@":json.dumps(TRACK1_TYPE, ensure_ascii=False),
      "@@T1RISK@@":json.dumps(TRACK1_RISK, ensure_ascii=False),
      "@@T2@@":json.dumps(TRACK2, ensure_ascii=False),
      "@@PFC@@":json.dumps(PREF_COLOR, ensure_ascii=False),
      "@@OVD@@":json.dumps(ovd, ensure_ascii=False).replace("</","<\\/"),
      "@@OVSPARK@@":json.dumps(ovspark, ensure_ascii=False),
      "@@MINS@@":mins_opts, "@@OVTOT@@":f"{ovstat['tot']:,}", "@@OVPREF@@":f"{ovstat['pref']:,}",
      "@@BRIEF@@":brief_html,
      "@@OVTOP@@":json.dumps(ovtop, ensure_ascii=False).replace("</","<\\/"),
      "@@OVFRESH@@":ovfresh,
    }
    for k,v in repl.items(): out = out.replace(k,v)
    return out, len(mdata), len(rcerts), r_total

# ─────────────────────────────────────────────────────────────
# ★2026-11-23 data.json 내보내기 — 외부 재사용(응시추이 보고서 스킬 등)용 기계판독 사본
#   · 공개 범위·수위는 화면과 동일: 연관도 해당없음·일반·빈칸 행 제외, 검토사유 내부 문구 순화
#   · pref_export.json(Q-PAGE 규격 v1.4 계약물)과 별개 파일 — 그쪽 규격·내용은 건드리지 않음
#   · 추가 시트 읽기 0회(load_ledger 캐시 재사용) · 실패해도 사이트 배포에는 영향 없음(main 참조)
#   · 게시 위치: https://gjtjdwns1008-dev.github.io/hrdk-q-radar/data.json (일 4회 빌드마다 갱신)
# ─────────────────────────────────────────────────────────────
_REASON_INTERNAL = re.compile(r"미확보|다운로드|추출 실패|자동검증|파일 전용")

def _iso_date(v):
    d = digits(v)
    return f"{d[:4]}-{d[4:6]}-{d[6:]}" if len(d) == 8 else str(v or "").strip()

def export_data_json(out_dir):
    rows = load_ledger()
    name2code, _src = load_cert_codes()
    skip = {"해당없음", "일반", ""}
    laws, by_code, unmatched = [], {}, {}
    n_pref = 0
    for r in rows:
        rel = str(r.get("연관도") or "").strip()
        if rel in skip:
            continue
        raw_certs = r.get(RCOL["certs"])
        certs = split_certs(raw_certs)
        codes = [name2code.get(re.sub(r"[\s·]", "", c), "") for c in certs] if name2code else [""] * len(certs)
        rsn = str(r.get(RCOL["reason"]) or "").strip()
        if rsn and _REASON_INTERNAL.search(rsn):
            rsn = "세부 자격 기준(별표) 자료를 보완·검토 중입니다."   # 공개 화면과 동일 순화
        pref = "O" if str(r.get(RCOL["flag"]) or "").strip().upper() == "O" else ""
        d = {
            "id": str(r.get("MST_ID") or "").strip(),
            "law": str(r.get(RCOL["law"]) or "").strip(),
            "ministry": str(r.get("소관부처") or "").strip(),
            "eff": _iso_date(r.get(RCOL["eff"])),
            "kind": str(r.get("개정유형") or "").strip(),
            "rel": rel,
            "pref": pref,
            "pclass": str(r.get(RCOL["pref"]) or "").strip(),
            "certs": certs,
            "codes": codes,
            "scope_all": bool(is_scope_all(raw_certs)),
            "t1": tok(r.get(RCOL["t1type"])), "t1r": tok(r.get(RCOL["t1risk"])), "t2": tok(r.get(RCOL["t2"])),
            "sjb": str(r.get(RCOL["sjb"]) or "").strip() not in ("", "비대상", "해당없음"),
            "article": str(r.get(RCOL["article"]) or "").strip(),
            "summary": str(r.get(RCOL["summary"]) or "").strip(),
            "detail": str(r.get(RCOL["detail"]) or "").strip(),
            "review": "O" if str(r.get(RCOL["review"]) or "").strip().upper() == "O" else "",
            "reason": rsn,
            "links": parse_links(r.get(RCOL["links"])),
        }
        i = len(laws); laws.append(d)
        if pref:
            n_pref += 1
        for c, cd in zip(certs, codes):
            if cd:
                by_code.setdefault(cd, {"name": c, "rows": []})["rows"].append(i)
            else:
                unmatched.setdefault(c, []).append(i)
    # ★종목코드 × 법령 묶음 — 응시추이 분석용: 같은 법령의 제·개정 행들을 묶어
    #   '대장 내 최초/최신 시행일'(first_eff/last_eff)을 준다.
    #   주의: first_eff 는 '우리 대장(2022 직능연 기준선 + 2026-06~ 일일 감시) 안에서의 최초'이지
    #   조항의 역사적 탄생일이 아니다 — 탄생일은 법제처 연혁 백필(별도 과제) 전까지 제공하지 않음.
    for v in by_code.values():
        g = {}
        for i in v["rows"]:
            lw = laws[i]["law"]
            e = g.setdefault(lw, {"law": lw, "first_eff": "", "last_eff": "", "rows": []})
            e["rows"].append(i)
            d8 = re.sub(r"\D", "", laws[i]["eff"])[:8]
            if len(d8) == 8:
                iso = f"{d8[:4]}-{d8[4:6]}-{d8[6:]}"
                if not e["first_eff"] or iso < e["first_eff"]:
                    e["first_eff"] = iso
                if not e["last_eff"] or iso > e["last_eff"]:
                    e["last_eff"] = iso
        v["laws"] = sorted(g.values(), key=lambda x: (x["first_eff"] or "9999", x["law"]))
    # 분석 프롬프트 버전: pipeline/brain.py 에서 문자열만 읽는다(모듈 import 아님 — 의존성 無)
    pv = ""
    try:
        bp = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "pipeline", "brain.py")
        m = re.search(r'PROMPT_VERSION\s*=\s*"([^"]+)"', open(bp, encoding="utf-8").read())
        pv = m.group(1) if m else ""
    except Exception:
        pass
    from datetime import datetime as _dt, timezone as _tz, timedelta as _td
    payload = {
        "meta": {
            "schema": 1,
            "source": "HRDK Q-RADAR (국가기술자격 법령 모니터링)",
            "generated": _dt.now(_tz(_td(hours=9))).strftime("%Y-%m-%d %H:%M:%S KST"),
            "prompt_version": pv,
            "code_year": DEEPLINK_YEAR,
            "laws": len(laws), "pref_rows": n_pref,
            "codes": len(by_code), "unmatched_certs": len(unmatched),
            "note": "공개 화면과 같은 범위·수위의 기계판독 사본. 종목코드별 우대 '집계'는 pref_export.json(규격 v1.4) 참조.",
        },
        "laws": laws,
        "by_code": by_code,
        "unmatched": unmatched,
    }
    p = os.path.join(out_dir, "data.json")
    with open(p, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, separators=(",", ":"))
    print(f"✅ data.json: 법령 {len(laws)}행 · 우대 {n_pref} · 종목코드 {len(by_code)} · 미매칭 종목명 {len(unmatched)} ({os.path.getsize(p)//1024:,}KB)")


def main():
    out, nm, nr, total = build()
    os.makedirs(OUT_DIR, exist_ok=True)
    p = os.path.join(OUT_DIR, "index.html")
    open(p,"w",encoding="utf-8").write(out)
    print(f"✅ 생성: {p}  (법령 {nm}건 / 자격증 {nr}개[전체 {total}])")
    _st = globals().get("_DEEPLINK_STATE")
    if _st:
        check_code_sync(_st[0], OUT_DIR, _st[1])
    try:                                           # ★2026-11-23 data.json — 실패해도 배포는 계속
        export_data_json(OUT_DIR)
    except Exception as e:
        print(f"  ⚠ data.json 내보내기 실패(사이트 배포는 계속): {e}")


PAGE = r"""<!DOCTYPE html>
<html lang="ko"><head>
<meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1, viewport-fit=cover">
<title>자격증 법령 네비게이터 · HRDK</title>
@@FONT_FACE@@<!-- 웹폰트 내장(★2026-09-15 작업지시 §3): CDN 의존 제거 — 오프라인·CDN 장애 시에도 동일 표시.
     Noto Serif KR은 로드만 되고 미사용(실측)이라 내장 없이 제거. -->
<style>
/* ═══ B안 「법령 노선도」 — 교통 사인 시스템: 노선색·역명판·정거장 ═══ */
:root{--bg:#FAFBFD;--ink:#101828;--navy:#1F3864;--mut:#5D6B7E;--line:#E4E8EF;--hrdk:#0072CE;
--l1:#C0492F;--l2:#1F6FB2;--l3:#0F6E56;--l4:#5B4BB0;--l5:#8A8F98;--go:#00A86B;--go-txt:#00795C;/* B-4: 글자 전용 초록(4.5:1 충족) — 도형·배지 배경은 --go 유지 */
--sans:'Pretendard',-apple-system,sans-serif;--accent:#1F6FB2;--hrdk:#005EB8}
*{margin:0;padding:0;box-sizing:border-box}
body{font-family:var(--sans);background:var(--bg);color:var(--ink);font-size:15px;line-height:1.65}
.wrap{max-width:1080px;margin:0 auto;padding:0 22px}
button{font-family:inherit;cursor:pointer}

/* 노선 스트립(시그니처): 우대분류 5색 노선 */
.ai-note{background:#FBF6F1;border-bottom:1px solid #E8DED2;color:#6b4634;font-size:13px}
.ai-note .wrap{padding:9px 22px}
.ov-trust{margin-top:14px;background:#F5F7FA;border:1px solid #E1E7EF;border-radius:12px;padding:10px 16px;font-size:13.5px;color:#445;display:flex;gap:16px;flex-wrap:wrap}
.chip-go{cursor:pointer}.chip-go:hover{text-decoration:underline}
.mcsv{border:1.5px solid rgba(255,255,255,.8);background:rgba(255,255,255,.14);color:#fff;border-radius:999px;padding:11px 16px;font-size:13.5px;font-weight:700;cursor:pointer}
.mcsv:hover{background:rgba(255,255,255,.26)}
.cg-desc{padding:14px 18px 0;font-size:13.5px;color:#4A5567;line-height:1.78;word-break:keep-all}
.brief-page{width:100%;display:block;border:1px solid var(--line);border-radius:10px;margin:0 0 12px;box-shadow:0 1px 6px rgba(0,0,0,.06)}
.brief-dl{display:inline-block;background:#2e4a6b;color:#fff;padding:7px 14px;border-radius:8px;font-weight:700;text-decoration:none;margin-right:8px}
.brief-dl:hover{background:#3d5a80}
.brief-pdf{width:100%;height:min(78vh,900px);height:min(78dvh,900px);border:1px solid var(--line);border-radius:12px;background:#fff}
.brief-cap{margin-top:10px;font-size:13px;color:var(--mut)}
.brief-empty{padding:44px 10px;text-align:center;color:var(--mut);font-size:15px}
/* ★2026-08-09 은은한 마감 — 팝업 떠오름 · 카드 그림자 · 모션 민감 존중 */
.modal.open .modal-backdrop{animation:qfade .18s ease-out}
.modal.open .modal-panel{animation:qrise .2s ease-out}
@keyframes qfade{from{opacity:0}to{opacity:1}}
@keyframes qrise{from{opacity:0;transform:translateX(-50%) translateY(14px)}to{opacity:1;transform:translateX(-50%) translateY(0)}}
#grid-m .card,.rcard{transition:transform .16s ease,box-shadow .16s ease,border-color .16s ease}
@media (prefers-reduced-motion:reduce){.modal.open .modal-backdrop,.modal.open .modal-panel{animation:none}#grid-m .card,.rcard{transition:none}}
.fab{position:fixed;right:18px;bottom:calc(22px + env(safe-area-inset-bottom,0px));display:flex;flex-direction:column;gap:10px;z-index:60}
.fab-btn{width:46px;height:46px;border-radius:50%;border:1px solid #D8DFE8;background:#fff;color:#2E4A6B;font-size:18px;font-weight:800;cursor:pointer;box-shadow:0 4px 14px rgba(20,40,70,.18)}
.fab-btn:hover{background:#F2F6FB}
.fab-top{background:#2E4A6B;color:#fff;border-color:#2E4A6B}
.fab-top:hover{background:#3D5A80}
.fab-menu{position:fixed;right:74px;bottom:calc(22px + env(safe-area-inset-bottom,0px));background:#fff;border:1px solid #D8DFE8;border-radius:14px;box-shadow:0 10px 30px rgba(20,40,70,.2);padding:8px;z-index:61;display:flex;flex-direction:column;gap:4px}
.fab-mi{border:0;background:#fff;text-align:left;padding:9px 14px;border-radius:9px;font-size:13.5px;font-weight:700;color:#2E4A6B;cursor:pointer;white-space:nowrap}
.fab-mi:hover{background:#EEF3F9}
.fab-toast{position:fixed;right:18px;bottom:calc(82px + env(safe-area-inset-bottom,0px));background:#1F3557;color:#fff;font-size:13px;padding:9px 14px;border-radius:10px;z-index:62;box-shadow:0 6px 18px rgba(0,0,0,.25)}
@media(max-width:707px){.fab{right:12px;bottom:calc(14px + env(safe-area-inset-bottom,0px))}.fab-menu{right:64px;bottom:calc(14px + env(safe-area-inset-bottom,0px))}}
.gov-bar{background:#fff;border-bottom:1px solid var(--line)}
.gov-bar .wrap{display:flex;justify-content:space-between;gap:14px;padding:8px 22px;font-size:12px;color:var(--mut)}
.gov-bar b{color:var(--navy);font-weight:700}
header.site{background:#fff;position:relative}
header.site::after{content:"";display:block;height:6px;background:linear-gradient(90deg,var(--l1) 0 20%,var(--l2) 20% 40%,var(--l3) 40% 60%,var(--l4) 60% 80%,var(--l5) 80% 100%)}
header.site .wrap{padding-top:26px}
.doc-head{display:flex;align-items:center;justify-content:space-between;gap:16px;padding-bottom:18px}
.logo{font-weight:800;font-size:clamp(24px,3.6vw,34px);letter-spacing:-.02em;line-height:1.25}
.logo em{font-style:normal;color:var(--navy)}
.logo .doc-sub{display:flex;align-items:center;gap:7px;font-size:12.5px;font-weight:600;color:var(--mut);letter-spacing:.06em;margin-bottom:7px}
.logo .doc-sub::before{content:"";width:10px;height:10px;border-radius:50%;background:#fff;border:3px solid var(--navy)}
.qpage-box{flex:none;display:flex;flex-direction:column;align-items:flex-end;gap:6px}
.qpage-ask{font-size:12px;font-weight:700;color:var(--muted);letter-spacing:-.2px}
@media (max-width:640px){.qpage-box{align-items:flex-start}.qpage-ask{font-size:11.5px}}
/* ★2026-09-09 자매 서비스(Q-Page) 바로가기 — 종전 가동 배지(seal-stamp) 자리.
   가동 표기는 상단 gov-bar 문구로 통합해 중복 제거. */
.qpage-link{flex:none;display:flex;align-items:center;gap:8px;font-size:12.5px;font-weight:700;color:var(--go-txt);
background:#EBF9F2;border:1.5px solid #BFEBD6;border-radius:999px;padding:8px 15px;line-height:1.2;
text-decoration:none;transition:background .15s,border-color .15s}
.qpage-link:hover,.qpage-link:focus-visible{background:#DCF3E7;border-color:#8FDCBB}
.qpage-link .qp-ext{font-weight:800}
@media (max-width:640px){.qpage-link{font-size:11.5px;padding:7px 12px}}
.doc-intro{max-width:900px;margin:0 0 3px;font-size:14.5px;color:#3F4A58;line-height:1.65;word-break:keep-all}
.doc-guide{max-width:900px;margin:0 0 16px;font-size:13px;color:#7C8798;line-height:1.7;word-break:keep-all}
.doc-guide b{color:var(--navy);font-weight:600}
.tabs{display:flex;gap:10px;row-gap:10px;flex-wrap:wrap;padding-bottom:16px}
.tab{appearance:none;border:2px solid var(--line);background:#fff;border-radius:999px;padding:12px 19px;font-size:14.5px;white-space:nowrap;flex:0 0 auto;font-weight:800;color:var(--mut);display:inline-flex;align-items:center;gap:9px;cursor:pointer;transition:border-color .15s,color .15s,box-shadow .15s}
.tab::before{content:"";width:9px;height:9px;border-radius:50%;background:var(--line);flex:none;transition:background .15s,box-shadow .15s}
.tab:hover{border-color:var(--navy);color:var(--navy)}
.tab.active{background:var(--navy);border-color:var(--navy);color:#fff;box-shadow:0 8px 20px rgba(27,42,74,.30)}
.tab.active::before{background:var(--l1);box-shadow:0 0 0 3px rgba(255,255,255,.35)}
.tab:focus-visible{outline:2.5px solid var(--l2);outline-offset:2px}

/* hero: 정거장 안내판 */
.hero{background:#fff;border-bottom:1px solid var(--line)}
.hero .wrap{padding:40px 22px 34px}
.eyebrow{display:inline-flex;align-items:center;gap:8px;font-size:12.5px;font-weight:700;color:var(--navy);background:#EEF3FB;border-radius:999px;padding:6px 14px;margin-bottom:16px}
.hero h1{font-weight:800;font-size:clamp(22px,3.4vw,32px);line-height:1.42;letter-spacing:-.015em;max-width:740px}
.hero h1 strong{color:#fff;background:var(--navy);border-radius:10px;padding:1px 12px;font-variant-numeric:tabular-nums}
.lead{margin-top:14px;color:var(--mut);font-size:15.5px;max-width:none;word-break:keep-all}
.lead::after{content:"";display:block;margin-top:22px;height:4px;max-width:420px;border-radius:99px;
background:linear-gradient(90deg,var(--l2),var(--l3));position:relative}

/* toolbar */
.toolbar{background:var(--hrdk);border-bottom:none;position:sticky;top:0;z-index:10;box-shadow:0 2px 12px rgba(6,45,96,.22)}
.toolbar .wrap{display:flex;flex-wrap:wrap;align-items:center;gap:12px 24px;padding:12px 22px}
.trow{display:flex;align-items:center;gap:9px;flex-wrap:wrap}
.trow>span{font-size:13.5px;font-weight:700;color:#fff}
select{appearance:none;border:1.5px solid rgba(255,255,255,.55);background:rgba(255,255,255,.13);border-radius:12px;padding:9px 32px 9px 13px;font-size:13.5px;font-family:inherit;font-weight:600;color:#fff;
background-image:url("data:image/svg+xml,%3Csvg width='9' height='6' viewBox='0 0 9 6' xmlns='http://www.w3.org/2000/svg'%3E%3Cpath d='M1 1l3.5 3.5L8 1' stroke='%23FFFFFF' fill='none' stroke-width='1.8'/%3E%3C/svg%3E");background-repeat:no-repeat;background-position:right 12px center}
select:focus{outline:none;border-color:#fff;background-color:rgba(255,255,255,.22)}
select option{color:var(--ink);background:#fff}
.search{display:flex;align-items:center;gap:10px;border:2px solid rgba(255,255,255,.85);background:rgba(255,255,255,.15);border-radius:999px;padding:12px 19px;min-width:min(520px,78vw);color:#fff;transition:border-color .15s,background .15s,box-shadow .15s}
.search:focus-within{border-color:#fff;background:rgba(255,255,255,.26);box-shadow:0 0 0 4px rgba(255,255,255,.24)}
.search svg{flex:none}
.search input{border:none;outline:none;background:none;font-size:15.5px;font-family:inherit;flex:1;color:#fff}
.search input::placeholder{color:rgba(255,255,255,.80);font-weight:500}
.search input::-webkit-search-cancel-button{filter:invert(1)}
.count{font-size:13px;color:#fff;font-weight:600}.cnt-note{font-size:11.5px;color:rgba(255,255,255,.75);font-weight:600}.count b{color:#fff;font-weight:800;font-variant-numeric:tabular-nums}

/* 화면1: 노선 카드 — 좌측 노선 라인 + 정거장 도트 */
main .wrap{padding:26px 22px 60px}
#grid-m{display:grid;gap:13px}
#grid-m .card{position:relative;background:#fff;border:1.5px solid var(--line);border-radius:16px;padding:18px 20px 16px 46px;transition:border-color .15s, transform .15s}
#grid-m .card:hover{border-color:var(--navy);transform:translateX(3px);box-shadow:0 6px 18px rgba(31,53,87,.10)}
#grid-m .card::before{content:"";position:absolute;left:22px;top:16px;bottom:16px;width:5px;border-radius:99px;background:var(--l2)}
#grid-m .card::after{content:"";position:absolute;box-sizing:border-box;left:16.5px;top:22px;width:16px;height:16px;border-radius:50%;background:#fff;border:3px solid var(--l2)}
.c-date{display:inline-flex;align-items:baseline;gap:6px;font-size:12.5px;font-weight:800;color:var(--navy);background:#EEF3FB;border-radius:8px;padding:3px 10px;font-variant-numeric:tabular-nums;margin-bottom:7px}
.c-date small{font-weight:600;color:var(--mut)}
.card-title{font-size:17.5px;font-weight:800;line-height:1.4;letter-spacing:-.01em}
.title-btn{appearance:none;border:none;background:none;font:inherit;color:var(--ink);text-align:left;padding:0}
.title-btn:hover{color:var(--l2)}
.card-head{font-size:12.5px;color:var(--mut);margin-top:3px}
.summary{font-size:13.5px;color:#4A5567;margin-top:8px;display:-webkit-box;-webkit-line-clamp:2;-webkit-box-orient:vertical;overflow:hidden}
.chips{display:flex;flex-wrap:wrap;gap:6px;margin-top:10px}
.chip{display:inline-flex;align-items:center;gap:6px;font-size:12px;font-weight:600;background:#F2F5F9;border-radius:999px;padding:4px 11px;color:#3C475A}
.chip::before{content:"";width:6px;height:6px;border-radius:50%;background:var(--navy)}
.chip-more{background:none;border:1.5px dashed var(--line)}.chip-more::before{display:none}
#grid-m .card-foot{display:flex;align-items:center;gap:14px;margin-top:13px}
.detail-link{appearance:none;background:var(--navy);border:none;color:#fff;font-size:12.5px;font-weight:700;padding:8px 16px;border-radius:999px}
.detail-link:hover{background:var(--l2)}
.ext{font-size:12.5px;font-weight:600;color:var(--mut);text-decoration:none}
.ext:hover{color:var(--l2)}.ext::after{content:" ↗"}

/* 화면2: 역명판 카드 */
.rgrid{display:grid;grid-template-columns:repeat(auto-fill,minmax(228px,1fr));gap:13px}
.rcard{background:#fff;border:1.5px solid var(--line);border-radius:16px;padding:16px;display:flex;flex-direction:column;gap:10px;transition:border-color .15s,transform .15s}
.rcard:hover{border-color:var(--navy);transform:translateY(-2px);box-shadow:0 8px 20px rgba(31,53,87,.12)}
.rcard .cert{font-size:16px;font-weight:800;line-height:1.4;letter-spacing:-.01em;display:flex;gap:9px}
.rcard .cert::before{content:"";flex:none;margin-top:5px;width:11px;height:11px;border-radius:50%;background:#fff;border:3.5px solid var(--navy)}
.rcard .card-foot{margin-top:auto;display:flex;flex-direction:column;gap:9px}
.foot-meta{display:flex;flex-wrap:wrap;gap:6px;align-items:center}
.lc{font-size:12px;font-weight:700;color:var(--navy);background:#EEF3FB;border-radius:999px;padding:3px 10px}
.gov-bar .gb-live,.gb-live{color:var(--go-txt);font-weight:800}  /* B-4: gov-bar b 규칙보다 우선하도록 구체화 */
.skip-link{position:absolute;left:-9999px;top:0;z-index:1000;background:var(--hrdk);color:#fff;padding:10px 18px;border-radius:0 0 10px 0;font-weight:700;text-decoration:none}
.skip-link:focus{left:0}
#main-content{outline:none}
.sjb-badge{font-size:11px;font-weight:700;color:var(--l1);background:#FBEDEA;border-radius:999px;padding:3px 9px}
.rcard .detail-link{background:none;border:1.5px solid var(--line);color:var(--navy);width:100%;border-radius:12px}
.rcard .detail-link:hover{border-color:var(--navy);background:#EEF3FB}
.noresult{display:none;text-align:center;color:var(--mut);padding:60px 0}
.noresult.show{display:block}

/* 종목미상 배너 */
.nocert-banner{display:flex;align-items:center;gap:12px;width:100%;text-align:left;background:#FFF9EC;
border:1.5px solid #F2DFAE;border-radius:16px;padding:14px 18px;margin-bottom:16px}
.nocert-banner:hover{border-color:#E3C36B}
.nc-ic{font-size:18px}.nc-btxt b{font-size:14.5px;font-weight:800}
.nc-cnt{color:#B37D10;font-weight:800;font-variant-numeric:tabular-nums}
.nc-bsub{margin-left:auto;font-size:12.5px;color:var(--mut)}

/* 분류 안내 */
.clsguide{border:1.5px solid var(--line);border-radius:16px;background:#fff;margin:22px 0 6px;overflow:hidden}
.clsguide summary{list-style:none;display:flex;align-items:center;gap:9px;padding:14px 18px;font-weight:800;font-size:14.5px;cursor:pointer;background:var(--hrdk);color:#fff}
.clsguide summary:hover{filter:brightness(1.07)}
.clsguide summary .cg-arrow{color:#fff}
.clsguide summary .cg-sub{color:rgba(255,255,255,.78)}
.clsguide summary::-webkit-details-marker{display:none}
.cg-ic{font-size:16px}.cg-sub{font-weight:500;font-size:12.5px;color:var(--mut)}
.cg-arrow{margin-left:auto;color:var(--mut);transition:transform .18s}
.clsguide[open] .cg-arrow{transform:rotate(180deg)}
.cg-body{padding:2px 18px 18px;border-top:1.5px solid var(--line)}
.cg-block{margin-top:16px;border:2.5px solid #C9D3E4;border-radius:14px;background:#FBFCFE;padding:14px 16px 12px}
.cg-head{font-weight:800;font-size:13.5px;color:var(--navy);margin-bottom:10px;padding-bottom:9px;border-bottom:1.5px solid #E7ECF4}
.cg-head span{font-weight:500;font-size:12px;color:var(--mut);margin-left:7px}
.cg-tbl{width:100%;border-collapse:collapse;font-size:13px}
.cg-tbl th{background:#F4F6FA;text-align:left;padding:8px 11px;font-size:12px;color:var(--mut);font-weight:700}
.cg-tbl th:first-child{border-radius:9px 0 0 9px}.cg-tbl th:last-child{border-radius:0 9px 9px 0}
.cg-tbl td{padding:8px 11px;border-bottom:1px solid #EEF1F6;vertical-align:top}
.cg-tbl tr:last-child td{border-bottom:none}
.cg-tag{display:inline-block;color:#fff;background:var(--c,#8A8F98);font-weight:700;font-size:12px;padding:3px 11px;border-radius:999px;white-space:nowrap}
.cg-code{display:inline-block;min-width:36px;text-align:center;background:#EEF3FB;color:var(--navy);font-weight:800;font-size:12px;padding:2.5px 7px;border-radius:8px;font-variant-numeric:tabular-nums}
.cg-code.warn{background:#FBF3E2;color:#B37D10}.cg-code.danger{background:#FBEDEA;color:var(--l1)}
.cg-code.dim,.cg-area.dim{background:#F2F3F5;color:var(--mut)}
.cg-area{font-weight:800;color:var(--c,var(--navy));font-size:12.5px}
.cg-area small{font-weight:500;color:var(--mut)}
.cg-row2{display:grid;grid-template-columns:1.5fr 1fr;gap:18px}
.cg-note{margin-top:15px;font-size:12px;color:var(--mut);line-height:1.9;border-top:1.5px solid var(--line);padding-top:12px}

/* 모달 */
.modal{position:fixed;inset:0;display:none;z-index:50}
.modal.open{display:block}
.modal-backdrop{position:absolute;inset:0;background:rgba(16,24,40,.45)}
.modal-panel{position:absolute;top:4vh;left:50%;transform:translateX(-50%);width:min(760px,94vw);max-height:92vh;max-height:calc(92dvh - env(safe-area-inset-bottom,0px));overflow-y:auto;
background:#fff;border-radius:22px;padding:32px 34px 28px;scrollbar-width:thin;scrollbar-color:#AEBBD0 transparent}
.modal-panel::-webkit-scrollbar{width:11px}
.modal-panel::-webkit-scrollbar-track{background:transparent;margin:40px 0}
.modal-panel::-webkit-scrollbar-thumb{background:#C3CDDD;border-radius:99px;border:3.5px solid #fff}
.modal-panel::-webkit-scrollbar-thumb:hover{background:var(--navy)}
.modal-panel::before{content:"";position:sticky;top:-32px;display:block;height:6px;margin:-32px -34px 26px;border-radius:22px 22px 0 0;
background:linear-gradient(90deg,var(--l1) 0 20%,var(--l2) 20% 40%,var(--l3) 40% 60%,var(--l4) 60% 80%,var(--l5) 80% 100%)}
.modal-close{position:sticky;top:0;float:right;appearance:none;border:none;background:#F2F5F9;width:36px;height:36px;border-radius:50%;font-size:19px;color:var(--mut);z-index:2}
.modal-close:hover{background:#E4E8EF;color:var(--ink)}
.m-title,.m-cert{font-weight:800;font-size:22px;line-height:1.35;letter-spacing:-.015em;padding-right:44px}
.m-meta{font-size:13px;color:var(--mut);margin-top:7px;padding-bottom:14px;border-bottom:1.5px solid var(--line)}
.m-sec{margin-top:16px;border:2px solid #D3DCEA;border-radius:14px;background:#FBFCFE;padding:14px 16px}
.m-sec h4{font-size:13px;font-weight:800;color:var(--navy);margin-bottom:10px;padding-bottom:9px;border-bottom:2px solid #E7ECF4;display:flex;align-items:center;gap:7px}
.m-sec h4::before{content:"";width:8px;height:8px;border-radius:50%;background:#fff;border:2.5px solid var(--navy)}
.m-sec p{font-size:14px;color:#3C475A}
.m-chips{display:flex;flex-wrap:wrap;gap:6px}
.m-arts{margin-left:19px;font-size:13.5px;color:#3C475A}
.m-arts li{margin:3px 0}
.m-none{font-size:13px;color:var(--mut)}
.m-ext{display:inline-block;margin-top:22px;background:var(--navy);color:#fff;text-decoration:none;font-size:13px;font-weight:700;padding:10px 18px;border-radius:999px}
.m-ext:hover{background:var(--l2)}
.m-pfs{display:flex;gap:7px;flex-wrap:wrap;margin:11px 0 4px}
.pf{display:inline-block;color:#fff;background:var(--c,#8A8F98);font-weight:700;font-size:12px;padding:3.5px 12px;border-radius:999px}
.law{border:1.5px solid var(--line);border-radius:14px;background:#fff;padding:12px 14px;margin-top:9px;cursor:pointer;transition:border-color .15s}
.law:hover{border-color:var(--navy)}
.law-h{display:flex;align-items:center;gap:8px;flex-wrap:wrap}
.law-name{font-weight:800;font-size:14.5px}
.law-go{margin-left:auto;font-size:12px;color:var(--navy);font-weight:700}
.law-m{font-size:12.5px;color:var(--mut);margin-top:4px}
.law-eff{margin-left:9px;color:var(--navy);font-weight:600}
.tag-t2{font-size:11px;font-weight:700;background:#EEF3FB;color:var(--navy);padding:2px 8px;border-radius:999px}
.tag-sjb{font-size:11px;font-weight:700;background:#FBEDEA;color:var(--l1);padding:2px 8px;border-radius:999px}
.trk{display:grid;grid-template-columns:118px 1fr;gap:2px 13px;border-bottom:1px solid #EEF1F6;padding:9px 2px}
.trk .k{font-size:12px;color:var(--mut);font-weight:700;padding-top:2px}
.trk .v{font-size:14px;font-weight:800}
.trk .v .sub{font-weight:500;color:var(--mut);font-size:12.5px}
.trk .d{grid-column:2;font-size:12.5px;color:var(--mut)}
.artlinks{display:flex;flex-wrap:wrap;gap:8px}
.artlink{font-size:12.5px;font-weight:600;text-decoration:none;color:var(--navy);background:#EEF3FB;padding:6px 13px;border-radius:999px}
.artlink:hover{background:var(--navy);color:#fff}
.m2-law{font-size:13px;color:var(--mut)}
.m2-art{font-weight:800}
.m2-acts{display:flex;flex-wrap:wrap;gap:10px;align-items:center;margin-top:22px}
.m2-back{border:0;background:#EEF3FB;color:var(--navy);font-size:12.5px;font-weight:800;padding:8px 14px;border-radius:999px;cursor:pointer;font-family:inherit;margin-bottom:16px}
.m2-back:hover{background:#DEE8F6}
.m2-usetag{font-size:11.5px;font-weight:800;color:#5B7EA6;letter-spacing:.4px;margin-bottom:6px}
.m2-jump{border:2px solid var(--navy);background:#fff;color:var(--navy);font-size:13px;font-weight:700;padding:9px 17px;border-radius:999px;cursor:pointer;font-family:inherit}
.m2-jump:hover{background:#EEF3FB}
.m2-ext{display:inline-block;margin-top:0;background:var(--navy);color:#fff;text-decoration:none;font-size:13px;font-weight:700;padding:10px 18px;border-radius:999px}
.m2-ext:hover{background:var(--l2)}
.note,.note-sec{font-size:12.5px;color:var(--mut)}
.nc-item{border:1.5px solid var(--line);border-radius:14px;background:#fff;padding:13px 15px;margin-top:10px}
.nc-h{display:flex;gap:8px;align-items:center;flex-wrap:wrap}
.nc-law{font-weight:800;font-size:14.5px}
.nc-tags{display:flex;flex-wrap:wrap;gap:6px;margin:8px 0}
.nc-tag{display:inline-block;font-size:11px;font-weight:700;padding:3px 9px;border-radius:999px;background:#EEF3FB;color:var(--navy);border:1.5px solid #D7E3F2}
.nc-tag.warn{background:#FBEDEA;color:var(--l1);border-color:#F3D5CE}
.nc-tag.common{background:#E8F5EE;color:#0F6E56;border-color:#BFE3D0}
.nc-det{margin:8px 0;padding:10px 12px;background:#F7FAFC;border-left:3px solid var(--accent);border-radius:0 8px 8px 0;font-size:12.5px;line-height:1.65;color:#33404F}
.nc-det b{color:var(--navy);font-size:11.5px}
.nc-r{font-size:12px;color:var(--mut);margin-top:5px}
.nc-art{font-size:12.5px;color:#3C475A;margin-top:4px}
.nc-desc{font-size:13px;color:var(--mut);margin:8px 0 2px;line-height:1.8}
.nc-ext{font-size:12.5px;font-weight:700;color:var(--l2);text-decoration:none}
footer{border-top:1.5px solid var(--line);margin-top:20px;background:#fff}
footer .wrap{padding:20px 22px 34px;font-size:12.5px;color:var(--mut);line-height:1.9}
footer b{color:var(--navy)}
@media (max-width:760px){
  .doc-head{flex-direction:column;align-items:flex-start;gap:12px;padding-bottom:12px}
  .doc-guide{display:none}
  .doc-intro{font-size:13.5px;margin-bottom:14px}
  .tabs{width:100%;overflow-x:auto}
  .tab{white-space:nowrap;font-size:13.5px;padding:11px 17px}
  #grid-m .card{padding-left:40px}
  .cg-row2{grid-template-columns:1fr}
  .modal-panel{padding:24px 18px}.modal-panel::before{margin:-24px -18px 20px}
  .nc-bsub{display:none}
}
[hidden]{display:none !important;}

/* ── 총괄현황(OV) ── */
#view-ov .ov-hero{margin-top:6px}
.ov-h1{font-weight:800;font-size:clamp(20px,2.8vw,26px);letter-spacing:-.015em;color:var(--ink)}
.ov-lead{margin-top:8px;color:var(--mut);font-size:15px;word-break:keep-all}
.ov-failrow td{background:#FBF6F1}
.ov-failmsg{color:#8a5a44;font-size:13.5px;font-weight:600}
.ov-fresh{display:inline-flex;align-items:center;gap:7px;margin-top:12px;background:#EDF7F1;color:#0F6E56;border:1.5px solid #CBE7D8;font-weight:700;font-size:12.5px;padding:6px 13px;border-radius:999px}
.ov-strip{display:grid;grid-template-columns:1.15fr 1fr;gap:16px;margin-top:20px}
.ov-card{background:#fff;border:2px solid var(--line);border-radius:16px;padding:16px 18px}
.ov-card h3{font-size:13px;color:var(--navy);font-weight:800;margin-bottom:10px}
.ov-card h3 span{font-weight:500;color:var(--mut);font-size:11.5px;margin-left:6px}
.ov-card.fill{display:flex;flex-direction:column}
.ov-spark{display:flex;align-items:flex-end;gap:8px;flex:1 1 auto;min-height:78px;padding-top:6px;margin-bottom:19px}
.ov-spark .b{flex:1;background:linear-gradient(180deg,#7FA6D9,#3E6AA8);border-radius:6px 6px 3px 3px;position:relative;min-width:14px}
.ov-spark .b:hover{filter:brightness(1.12)}
.ov-spark .b i{position:absolute;top:-18px;left:50%;transform:translateX(-50%);font-style:normal;font-size:10.5px;color:var(--mut);font-weight:700}
.ov-spark .b u{position:absolute;bottom:-19px;left:50%;transform:translateX(-50%);text-decoration:none;font-size:10px;color:#9AA5B4;white-space:nowrap}
.ov-chips{display:flex;flex-wrap:wrap;gap:8px}
.ov-chip{border:1.5px solid #D7E3F2;background:#F4F8FD;color:var(--navy);font-weight:700;font-size:12.5px;padding:7px 12px;border-radius:999px;cursor:pointer;transition:.13s}
.ov-chip:hover{background:var(--navy);color:#fff;border-color:var(--navy)}
.ov-chip small{font-weight:600;opacity:.65;margin-left:4px}
.ov-today{margin-top:18px;font-size:13.5px;color:var(--mut)}
.ov-today b{color:var(--ink)}
.ov-tblcard{margin-top:12px;background:#fff;border:2px solid var(--line);border-radius:16px}
.ov-tbl{width:100%;border-collapse:separate;border-spacing:0;font-size:13.5px}
.ov-tbl th{position:sticky;top:0;z-index:2;background:#F4F6FA;text-align:left;padding:11px 14px;font-size:12px;color:var(--mut);font-weight:700;border-bottom:1.5px solid var(--line)}
.ov-tbl th:first-child{border-radius:14px 0 0 0}.ov-tbl th:last-child{border-radius:0 14px 0 0}
.ov-tbl td{padding:11px 14px;border-bottom:1px solid #EEF1F6;vertical-align:middle}
.ov-tbl tr:last-child td{border-bottom:none}
.ov-tbl tbody tr:hover td{background:#FAFCFF}
.ov-dt{font-weight:800;color:var(--ink);white-space:nowrap}
.ov-dt small{display:block;font-weight:600;color:#9AA5B4;font-size:10.5px}
.ov-st{font-size:12.5px;font-weight:700;white-space:nowrap}
.ov-st.ok{color:#0F6E56}.ov-st.none{color:#9AA5B4}
.ov-up{margin-left:6px;font-size:12px}
.ov-cnt{appearance:none;border:1.5px solid #D7E3F2;background:#F4F8FD;color:var(--navy);font-weight:800;font-size:13px;min-width:64px;padding:6px 10px;border-radius:10px;cursor:pointer;transition:.13s}
.ov-cnt:hover{background:var(--navy);color:#fff;border-color:var(--navy)}
.ov-cnt.zero{background:#F6F7F9;border-color:#E7EAF0;color:#B6BEC9;cursor:default;font-weight:700}
.ov-pb{display:inline-block;font-size:11px;font-weight:800;padding:3px 9px;border-radius:999px;margin:1.5px 3px 1.5px 0;white-space:nowrap}
.ov-pb.m{background:#FBEDEA;color:var(--l1)}.ov-pb.j{background:#EAF2FB;color:var(--l2)}
.ov-pb.e{background:#F0EDFA;color:var(--l4)}.ov-pb.h{background:#EDF7F1;color:var(--l3)}
.ov-gv{display:inline-block;border:1.5px solid #D7E3F2;background:#F4F8FD;color:var(--navy);font-weight:800;font-size:13px;min-width:64px;padding:6px 10px;border-radius:10px;text-align:center}
.ov-gv.zero{background:#F6F7F9;border-color:#E7EAF0;color:#B6BEC9;font-weight:700}
.ov-dash{color:#B6BEC9}.ov-nil{color:#9AA5B4;font-size:12.5px}
.ov-more{display:block;width:100%;border:none;background:#F7F9FC;color:var(--mut);font-weight:700;font-size:13px;padding:12px;cursor:pointer;border-radius:0 0 14px 14px}
.ov-more:hover{color:var(--navy)}
.ov-csv{margin:14px 0 4px;display:flex;justify-content:flex-end}
.ov-csv button{border:1.5px solid var(--line);background:#fff;border-radius:10px;padding:8px 14px;font-size:12.5px;font-weight:700;color:var(--mut);cursor:pointer}
.ov-csv button:hover{border-color:var(--navy);color:var(--navy)}
.ov-lrow{display:block;width:100%;text-align:left;border:1.5px solid var(--line);background:#FBFCFE;border-radius:13px;padding:12px 14px;margin-top:10px;cursor:pointer;transition:.13s}
.ov-lrow:hover{border-color:var(--navy)}
.ov-lrow .nm{font-weight:800;font-size:13.5px;color:var(--ink)}
.ov-lrow .mt{margin-top:4px;font-size:12px;color:var(--mut)}
.ov-tag{display:inline-block;font-size:10.5px;font-weight:800;padding:2px 8px;border-radius:999px;margin-right:6px}
.ov-tag.hi{background:#FBEDEA;color:var(--l1)}.ov-tag.md{background:#EEF3FB;color:var(--l2)}.ov-tag.dim{background:#F2F3F5;color:var(--mut)}
@media (max-width:760px){
  .ov-strip{grid-template-columns:1fr}
  .ov-tbl thead{display:none}
  .ov-tbl tr{display:block;border-bottom:6px solid #F4F6FA;padding:6px 2px}
  .ov-tbl td{display:flex;justify-content:space-between;align-items:center;border:none;padding:7px 12px}
  .ov-tbl td::before{content:attr(data-l);font-size:11px;color:var(--mut);font-weight:700}
}
</style>
</head><body>
<a class="skip-link" href="#main-content">본문 바로가기</a><!-- B-1 -->
<div class="gov-bar"><div class="wrap"><b>한국산업인력공단</b><span>국가기술자격 × 국가법령정보센터</span><span>@@BUILT_AT@@ 발행 · <b class="gb-live">매일 새벽 자동 분석 갱신 중</b></span></div></div>
<header class="site"><div class="wrap">
  <div class="doc-head">
    <span class="logo"><span class="doc-sub">법령 → 자격증 → 채용, 한 노선으로</span>자격증 <em>법령 네비게이터</em></span>
    <span class="qpage-box">
      <span class="qpage-ask">국가기술자격 통계가 궁금하다면?</span>
      <a class="qpage-link" href="https://gjtjdwns1008-dev.github.io/hrdk-q-page/" target="_blank" rel="noopener"
         title="국가기술자격 종목별 응시·취득·취업 통계 (새 창)">종목별 통계 한눈에 보기 — Q-Page <span class="qp-ext">↗</span></a>
    </span>
  </div>
  <p class="doc-intro">국가기술자격과 관련된 법령을 매일 새벽 전수 분석해 공개합니다.</p>
  <p class="doc-guide">아래 네 개 노선 중 원하는 곳에서 출발하세요 — 오늘의 운행 현황은 <b>총괄현황</b>, 법령별 분석은 <b>활용도</b>, 자격증에서 출발하려면 <b>우대사항</b>, 한 달 요약은 <b>이슈브리핑</b>입니다.</p>
  <nav class="tabs">
    <button type="button" class="tab active" data-view="ov">법령 모니터링 총괄현황</button>
    <button type="button" class="tab" data-view="monitor">법령 제개정에 따른 자격증 활용도 모니터링</button>
    <button type="button" class="tab" data-view="radar">자격증별 채용시장 우대사항 모니터링</button>
    <button type="button" class="tab" data-view="brief">월간 이슈브리핑</button>
  </nav>
</div></header>

<main id="main-content" tabindex="-1"><!-- B-1 도착점 · B-3 초점 컨테이너 -->
<div class="ai-note"><div class="wrap">ⓘ 본 화면의 법령 분석은 AI가 작성하고 담당자의 검증 절차를 거친 <b>참고 정보</b>입니다. 법적 효력이 있는 판단은 반드시 <b>법제처 원문</b>을 확인하시기 바랍니다.</div></div>

<!-- ===== 화면4: 월간 이슈브리핑 ===== -->
<section id="view-brief" hidden>
  <div class="hero"><div class="wrap">
    <div class="eyebrow">🗞 한 달의 변화를 한 부로</div>
    <h1>월간 이슈브리핑</h1>
    <p class="lead">매월 자동 생성된 브리핑을 담당자가 검토한 뒤 게시합니다. 직전 월 발행본을 열람하실 수 있습니다.</p>
  </div></div>
  <main><div class="wrap">@@BRIEF@@</div></main>
</section>

<!-- ===== 화면1: 활용도 모니터링 ===== -->
<section id="view-ov">
 <div class="wrap">
  <div class="ov-hero">
    <h2 class="ov-h1">법령 모니터링 총괄현황</h2>
    <p class="ov-lead">매일 새벽 수집된 법령을 날짜별로 한눈에. 수치를 누르면 그날의 법령 목록과 활용도·우대사항 분석까지 이어집니다.</p>
    <span class="ov-fresh">🛰️ 매일 새벽 자동 수집 · 시행일자 기준 반영 완료 <b>@@OVFRESH@@</b></span>
  </div>
  <div class="ov-strip">
    <div class="ov-card fill"><h3>주간 수집 추이 <span>최근 8주 · 검토 법령 수</span></h3><div class="ov-spark" id="ov-spark"></div></div>
    <div class="ov-card"><h3>기간 TOP 10 종목 <span>최근 30일 · 관계법령 등장 횟수</span></h3><div class="ov-chips" id="ov-top"></div></div>
  </div>
  <div class="ov-trust">🛡 누적 검토 <b>@@OVTOT@@건</b> · 우대 조항 축적 <b>@@OVPREF@@건</b> · 법령 임의 폐기 <b>0건</b> · 매일 새벽 자동 갱신</div>
  <p class="ov-today" id="ov-today"></p>
  <div class="ov-tblcard">
    <table class="ov-tbl"><thead><tr><th>날짜</th><th>총 제·개정법령</th><th>총 검토 법령</th><th>관계법령</th><th>우대법령</th><th>우대 내역</th></tr></thead><tbody id="ov-tb"></tbody></table>
    <button type="button" class="ov-more" id="ov-more">지난 이력 더 보기 ▾</button>
  </div>
  <div class="ov-csv"><button type="button" id="ov-csv">⬇ 표 데이터 CSV 다운로드</button></div>
 </div>
</section>

<section id="view-monitor" hidden>
  <div class="hero"><div class="wrap">
    <div class="eyebrow" id="heroPeriod"></div>
    <h1>선택한 기간, 자격증과 관련해<br><strong id="heroN">0</strong>건의 법령이 바뀌었습니다.</h1>
    <p class="lead">매일 새벽 국가법령정보센터를 살펴 국가기술자격과 관련된 제·개정 법령만 골라, 알기 쉽게 정리합니다. 기간을 고르거나 검색해 보세요.</p>
  </div></div>
  <div class="toolbar"><div class="wrap">
    <div class="trow period"><span>기간</span>
      <select id="mfrom">@@M_OPTS@@</select><span>~</span><select id="mto">@@M_OPTS@@</select>
      <span class="count" aria-live="polite"><b id="cnt">0</b>건 표시 중</span></div>
    <div class="trow">
      <select id="scope" aria-label="검색 범위"><option value="all">전체검색</option><option value="law">법령명</option><option value="cert">자격명칭</option><option value="detail">상세내용</option></select>
      <select id="minf" aria-label="소관부처 필터"><option value="">부처 전체</option>@@MINS@@</select>
      <div class="search"><svg width="17" height="17" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><circle cx="11" cy="11" r="7"/><path d="M21 21l-4.3-4.3"/></svg>
        <input id="qm" type="search" placeholder="법령명, 자격명칭, 상세내용 검색을 통해 관심내용을 확인하세요!" aria-label="검색"></div>
      <button type="button" id="m-csv" class="mcsv" title="현재 화면의 검색 결과를 CSV로 저장">⬇ 결과 CSV</button>
    </div>
  </div></div>
  <main><div class="wrap"><div class="grid" id="grid-m">@@M_CARDS@@</div><p class="noresult" id="nores-m">조건에 맞는 법령이 없습니다.</p></div></main>
</section>

<!-- ===== 화면2: 자격증 우대사항 ===== -->
<section id="view-radar" hidden>
  <div class="hero"><div class="wrap">
    <div class="eyebrow">🚉 자격증 정거장에서 출발하기</div>
    <h1>내 자격증, 어떤 법에서 우대받나요?</h1>
    <p class="lead">자격증을 고르면 그 자격을 우대(의무고용·직무권한·인사우대·시험면제)하는 법령과 근거 조문을 한눈에 봅니다.</p>
  </div></div>
  <div class="wrap">
    <details class="clsguide" open>
      <summary><span class="cg-ic">📊</span> 분류 체계 안내 <span class="cg-sub">— 상세 화면의 분류 표기는 이렇게 읽어요 · 이 띠를 누르면 안내가 열리고 닫힙니다</span><span class="cg-arrow">▾</span></summary>
      <div class="cg-body">
        <p class="cg-desc">이 안내는 화면 곳곳의 분류 표기를 읽는 방법입니다. 본 서비스는 하나의 법령을 세 가지 눈으로 분석합니다. 먼저 <b>우대분류(5종)</b>는 법령이 자격 취득자에게 주는 실익의 성격 — 반드시 채용·배치해야 하는지(의무고용), 자격자만 할 수 있는 일인지(직무권한부여), 채용·보수·승진에서 유리한지(인사우대), 다른 시험이 면제되는지(시험면제) — 를 구분합니다. <b>Track 1(정책 관점)</b>은 법령이 자격을 어떤 방식으로 다루는지(취급유형 A~E)와 제도 변화의 파급 정도(위험도)를 나타내는 제도 관리자의 지표이고, <b>Track 2(구직자 관점)</b>는 취득자에게 생기는 노동시장 실익을 효용코드(Ⅰ 직업창출 · Ⅱ 취업관문 · Ⅲ 부가우대)로 나타내는 국민의 지표입니다. 아래 표에서 각 코드의 정의를 확인하세요.</p>
        <div class="cg-block">
          <div class="cg-head">우대분류 <span>법령이 자격에 부여하는 우대의 성격</span></div>
          <table class="cg-tbl">
            <tr><th>분류</th><th>활용 유형</th></tr>
            <tr><td><span class="cg-tag" style="--c:#C0492F">의무고용</span></td><td>사업체를 <b>등록·허가</b>하기 위해 자격 취득자를 고용(배치)해야 하는 경우. 조사·검사·검정·관리 업무의 민간 위탁 대상 기관 지정도 포함.</td></tr>
            <tr><td><span class="cg-tag" style="--c:#1F6FB2">직무권한부여</span></td><td>고용을 전제하지 않고 <b>자격자만 수행</b>할 수 있는 직무(확인·측정, 서류 작성·검토, 능력 산정, 업무 책임 등). 위원 위촉·선발·임명도 포함.</td></tr>
            <tr><td><span class="cg-tag" style="--c:#0F6E56">인사우대</span></td><td><b>채용</b>(임용 특전·시험과목 면제·점수 가산·경력경쟁채용·전직시험), <b>보수</b>(특수업무수당·노임단가 가산), <b>평정·승진</b>(가산점) 우대.</td></tr>
            <tr><td><span class="cg-tag" style="--c:#5B4BB0">시험면제</span></td><td>자격 <b>취득을 위한 시험(검정)에서의 면제</b>. (채용 관련 시험면제는 인사우대로 분류)</td></tr>
            <tr><td><span class="cg-tag" style="--c:#8A8F98">기타</span></td><td>직접적인 자격 우대에 해당하지 않는 경우.</td></tr>
          </table>
        </div>

        <div class="cg-row2">
          <div class="cg-block">
            <div class="cg-head">정책 관점 · Track 1 <span>① 자격을 다루는 방식 (취급유형)</span></div>
            <table class="cg-tbl">
              <tr><th>코드</th><th>유형 · 정의</th></tr>
              <tr><td><span class="cg-code">A</span></td><td><b>신분형성형</b> — 자격이 면허로 전환돼 평생 직업·신분 부여 (건설기계조종사, 이용사·미용사)</td></tr>
              <tr><td><span class="cg-code">B</span></td><td><b>영업요건형</b> — 사업 등록·허가·지정 시 자격자 보유 의무 (건설업·측량업 등록)</td></tr>
              <tr><td><span class="cg-code">C</span></td><td><b>직역독점형</b> — 특정 직무를 자격자만 수행(선임·배치·서명) (안전관리자, 환경기술인)</td></tr>
              <tr><td><span class="cg-code">D</span></td><td><b>인사가산형</b> — 채용·승진·평정·보수 부가 우대 (공무원 가점, 노임 가산)</td></tr>
              <tr><td><span class="cg-code">E</span></td><td><b>검정연계형</b> — 타 자격·시험의 응시자격·면제 연계 (시험 면제)</td></tr>
              <tr><td><span class="cg-code dim">Z</span></td><td><b>제외</b> — 자격을 직접 다루지 않는 조항</td></tr>
            </table>
          </div>
          <div class="cg-block">
            <div class="cg-head">정책 관점 · Track 1 <span>② 경력이음 위험도 (모순 강도)</span></div>
            <table class="cg-tbl">
              <tr><th>코드</th><th>강도 · 정의</th></tr>
              <tr><td><span class="cg-code">N</span></td><td><b>무관</b> — 자격이 직역 진입 조건 아님(부가우대만)</td></tr>
              <tr><td><span class="cg-code">L</span></td><td><b>저위험</b> — 학력·경력·유사자격으로 우회 가능</td></tr>
              <tr><td><span class="cg-code">M</span></td><td><b>중위험</b> — 복수 자격 중 택일로 대체 가능</td></tr>
              <tr><td><span class="cg-code warn">H</span></td><td><b>고위험 ★</b> — 자격+경력 동시 요구</td></tr>
              <tr><td><span class="cg-code danger">C</span></td><td><b>임계위험 ★★</b> — 단일 자격만 인정(대체 경로 없음)</td></tr>
              <tr><td><span class="cg-code dim">X</span></td><td><b>해당없음</b> — 취급유형이 Z일 때 (Z↔X 짝)</td></tr>
            </table>
          </div>
        </div>

        <div class="cg-block">
          <div class="cg-head">국민 취업 정보 관점 · Track 2 <span>구직자에게 주는 노동시장 효용 (14종)</span></div>
          <table class="cg-tbl cg-t2">
            <tr><th>영역</th><th>코드</th><th>세부유형 · 정의</th></tr>
            <tr><td rowspan="5" class="cg-area" style="--c:#1F6FB2">Ⅰ 직업창출형<br><small>자격으로 직업·사업이 열림</small></td><td><span class="cg-code">Ⅰ-1</span></td><td><b>면허전환형</b> — 자격→면허 발급으로 평생 직업·신분</td></tr>
            <tr><td><span class="cg-code">Ⅰ-2</span></td><td><b>개업창업형</b> — 자격자가 단독 수행(확인·서명·진단) → 1인 사업 가능</td></tr>
            <tr><td><span class="cg-code">Ⅰ-3</span></td><td><b>자격연계형</b> — 자격→다른 법령의 자격(자격증 발급·자격 부여)</td></tr>
            <tr><td><span class="cg-code">Ⅰ-4</span></td><td><b>등록·인정형</b> — 자격→기술자 등급 인정·등록(경력수첩·등록증)</td></tr>
            <tr><td><span class="cg-code">Ⅰ-5</span></td><td><b>영업우대형</b> — 영업의 면허·허가·등록에서 우선순위·우대</td></tr>
            <tr><td rowspan="5" class="cg-area" style="--c:#2E8B6F">Ⅱ 취업관문형<br><small>자격이 채용 요건</small></td><td><span class="cg-code">Ⅱ-1</span></td><td><b>등록필수형</b> — 사업체 등록·허가 시 자격자 보유 의무</td></tr>
            <tr><td><span class="cg-code">Ⅱ-2</span></td><td><b>지정인력형</b> — 지정·위탁·대행 기관 인력 요건(검사·인증)</td></tr>
            <tr><td><span class="cg-code">Ⅱ-3</span></td><td><b>전속배치형</b> — 단일 자격자만 선임(대체 불가, 매우 드묾)</td></tr>
            <tr><td><span class="cg-code">Ⅱ-4</span></td><td><b>선택배치형</b> — 복수 자격 중 택일 선임(안전관리자 등)</td></tr>
            <tr><td><span class="cg-code">Ⅱ-5</span></td><td><b>현장배치형</b> — 공사·사업장 규모별 배치 의무</td></tr>
            <tr><td rowspan="3" class="cg-area" style="--c:#C28A2B">Ⅲ 부가우대형<br><small>입직 후 효용</small></td><td><span class="cg-code">Ⅲ-1</span></td><td><b>시험면제</b> — 다른 자격·임용시험 과목 면제</td></tr>
            <tr><td><span class="cg-code">Ⅲ-2</span></td><td><b>인사</b> — 채용·보수·평정·승진 우대(가산점 등)</td></tr>
            <tr><td><span class="cg-code">Ⅲ-3</span></td><td><b>위촉·자문</b> — 위원·심의위원 등 자문성 위촉</td></tr>
            <tr><td class="cg-area dim">Ⅳ 제외</td><td><span class="cg-code dim">Ⅳ-0</span></td><td><b>제외</b> — 중복·삭제·이관·정의 조항 등</td></tr>
          </table>
        </div>
        <p class="cg-note">
          <b>출처</b><br>
          · <b>우대분류</b> — 한국직업능력연구원 「국가기술자격 우대 법령 검토안」(2022.1.3. 기준, 168개 법률 / 383개 조항)<br>
          · <b>정책 관점(Track 1) · 국민 취업 정보 관점(Track 2)</b> — 위 검토안을 토대로 AI 분석을 통해 재구성한 매트릭스 분류 체계 (한국산업인력공단 자격품질관리국 자격품질기획부 검토)
        </p>
      </div>
    </details>
  </div>
  <div class="toolbar"><div class="wrap"><div class="trow">
    <div class="search"><svg width="17" height="17" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><circle cx="11" cy="11" r="7"/><path d="M21 21l-4.3-4.3"/></svg>
      <input id="qr" type="search" placeholder="자격증 이름으로 검색 (예: 전기기사)" aria-label="검색"></div>
    <span class="count" aria-live="polite">자격증 <b id="cntr">0</b>개 <span class="cnt-note">(자격 통폐합·명칭변경 등이 포함된 수치)</span></span>
  </div></div></div>
  <main><div class="wrap">@@NOCERT@@<div class="grid rgrid" id="grid-r">@@R_CARDS@@</div><p class="noresult" id="nores-r">해당 자격증이 없습니다.</p></div></main>
</section>

</main>
<footer><div class="wrap"><b>안내</b> · 이 페이지는 AI가 법령 원문을 분석하고 정리하였습니다. 정확한 법적 효력은 반드시 <a href="https://www.law.go.kr" target="_blank" rel="noopener" style="color:var(--accent)">국가법령정보센터</a> 원문을 확인하세요. 출처: 국가법령정보센터 | 생성일 @@BUILT_AT@@ | 한국산업인력공단 실증(PoC)</div></footer>

<div class="modal" id="modal" aria-hidden="true" role="dialog" aria-modal="true"><div class="modal-backdrop"></div><div class="modal-panel"><button class="modal-close" aria-label="닫기">&times;</button><div id="m-body"></div></div></div>
<div class="modal" id="modal2" aria-hidden="true" role="dialog" aria-modal="true"><div class="modal-backdrop"></div><div class="modal-panel"><button class="modal-close" aria-label="닫기">&times;</button><div id="m2-body"></div></div></div>

<div id="fab" class="fab" hidden>
  <button type="button" class="fab-btn" id="fab-nav" title="화면 이동" aria-label="화면 이동 메뉴">☰</button>
  <button type="button" class="fab-btn" id="fab-copy" title="현재 주소 복사" aria-label="현재 주소 복사">🔗</button>
  <button type="button" class="fab-btn fab-top" id="fab-top" title="맨 위로" aria-label="맨 위로">↑</button>
</div>
<div id="fab-menu" class="fab-menu" hidden></div>
<div id="fab-toast" class="fab-toast" hidden>주소가 복사되었습니다</div>

<script>
var OVD=@@OVD@@,OVSPARK=@@OVSPARK@@,OVTOP=@@OVTOP@@;
var MLAWS=@@MLAWS@@, RCERTS=@@RCERTS@@, RENTRIES=@@RENTRIES@@, T1TYPE=@@T1TYPE@@, T1RISK=@@T1RISK@@, T2=@@T2@@, PFC=@@PFC@@;
var NOCERT=@@NOCERT_JSON@@;
function escq(s){return String(s==null?'':s).replace(/[&<>"']/g,function(c){return ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'})[c];});}
function tok(v){return String(v||'').split(' ')[0].trim();}
function lawUrl(n){return 'https://www.law.go.kr/법령/'+encodeURIComponent(String(n||'').trim());}
function pfBadge(p){return '<span class="pf" style="--c:'+(PFC[p]||'#8A8F98')+'">'+escq(p)+'</span>';}

// ── 탭 전환 ──
var tabs=[].slice.call(document.querySelectorAll('.tab'));
var views={ov:document.getElementById('view-ov'),monitor:document.getElementById('view-monitor'),radar:document.getElementById('view-radar'),brief:document.getElementById('view-brief')};
tabs.forEach(function(t){t.addEventListener('click',function(){
  tabs.forEach(function(x){x.classList.remove('active');}); t.classList.add('active');
  for(var k in views) views[k].hidden=(k!==t.dataset.view);
  window.scrollTo(0,0);
  document.title=t.textContent.trim()+' — 자격증 법령 네비게이터';        // B-2
  var v=views[t.dataset.view];                                            // B-3
  if(v){v.setAttribute('tabindex','-1');v.focus({preventScroll:true});}
});});

// ── 플로팅 바 (★2026-08-06): 맨 위로 · 화면 이동 · 주소 복사 ──
(function(){
 var fab=document.getElementById('fab'),menu=document.getElementById('fab-menu'),
     toast=document.getElementById('fab-toast');
 if(!fab)return;
 tabs.forEach(function(t){
   var b=document.createElement('button');b.type='button';b.className='fab-mi';
   b.textContent=t.textContent;
   b.addEventListener('click',function(){t.click();menu.hidden=true;});
   menu.appendChild(b);
 });
 window.addEventListener('scroll',function(){
   var on=window.scrollY>360; fab.hidden=!on; if(!on)menu.hidden=true;
 },{passive:true});
 document.getElementById('fab-top').addEventListener('click',function(){
   window.scrollTo({top:0,behavior:'smooth'});});
 document.getElementById('fab-nav').addEventListener('click',function(){
   menu.hidden=!menu.hidden;});
 document.getElementById('fab-copy').addEventListener('click',function(){
   var u=location.href.split('#')[0];
   function done(){toast.hidden=false;setTimeout(function(){toast.hidden=true;},1800);}
   function fb(){var i=document.createElement('input');i.value=u;document.body.appendChild(i);
     i.select();try{document.execCommand('copy');done();}catch(e){}document.body.removeChild(i);}
   if(navigator.clipboard&&navigator.clipboard.writeText){
     navigator.clipboard.writeText(u).then(done,fb);}else fb();
 });
 document.addEventListener('click',function(ev){
   if(!menu.hidden&&!menu.contains(ev.target)&&ev.target.id!=='fab-nav')menu.hidden=true;});
})();

// ── monitor 검색/기간 ──
var gm=document.getElementById('grid-m'), mcards=[].slice.call(gm.querySelectorAll('.card'));
var qm=document.getElementById('qm'), scope=document.getElementById('scope');
var mfrom=document.getElementById('mfrom'), mto=document.getElementById('mto'), nresM=document.getElementById('nores-m');
var minf=document.getElementById('minf');
mfrom.value="@@M_DEF_FROM@@"; mto.value="@@M_DEF_TO@@";
MLAWS.forEach(function(o){var cs=(o.certs||[]).join(' ');
  o._law=(o.law||'').toLowerCase(); o._cert=cs.toLowerCase();
  o._det=((o.summary_use||'')+' '+(o.summary_main||'')+' '+(o.meta||'')).toLowerCase();
  o._all=((o.law||'')+' '+(o.meta||'')+' '+cs+' '+(o.summary_use||'')+' '+(o.summary_main||'')).toLowerCase();
  o._mns=(o.mn||'').split(/[,·\/]/).map(function(x){return x.trim();}).filter(Boolean);});
function hay(c){var o=MLAWS[+c.dataset.i];var s=scope.value;return s==='law'?o._law:s==='cert'?o._cert:s==='detail'?o._det:o._all;}
function fmtM(m){return m?m.slice(0,4)+'.'+m.slice(4,6):'';}
function filterM(){var term=(qm.value||'').trim().toLowerCase();var a=mfrom.value,b=mto.value;if(a>b){var t=a;a=b;b=t;}var s=0;
  var mv=minf?minf.value:'';
  mcards.forEach(function(c){var o=MLAWS[+c.dataset.i];var on=(c.dataset.month>=a&&c.dataset.month<=b)&&(!mv||(o._mns||[]).indexOf(mv)!==-1)&&(!term||(hay(c)||'').indexOf(term)!==-1);c.style.display=on?'':'none';if(on)s++;});
  document.getElementById('cnt').textContent=s;document.getElementById('heroN').textContent=s;
  document.getElementById('heroPeriod').textContent=fmtM(a)+' ~ '+fmtM(b)+' 기간';nresM.style.display=s?'none':'block';}
[qm,scope,mfrom,mto,minf].forEach(function(el){el.addEventListener('input',filterM);el.addEventListener('change',filterM);});
filterM();
document.getElementById('grid-m').addEventListener('click',function(ev){var t=ev.target.closest('.chip-go');if(!t)return;scope.value='cert';qm.value=t.dataset.c||'';filterM();window.scrollTo({top:0,behavior:'smooth'});});
var mcv=document.getElementById('m-csv');if(mcv)mcv.addEventListener('click',function(){
 var rows=[['법령명','소관부처·시행일·유형','관련 종목','주요 제·개정내용']];
 mcards.forEach(function(c){if(c.style.display==='none')return;var o=MLAWS[+c.dataset.i];
  rows.push([o.law,(o.meta||''),(o.certs||[]).join(' '),(o.summary_main||'').replace(/\n/g,' ')]);});
 var blob=new Blob(['\ufeff'+rows.map(function(r){return r.map(function(x){return '"'+String(x).replace(/"/g,'""')+'"';}).join(',');}).join('\n')],{type:'text/csv'});
 var a=document.createElement('a');a.href=URL.createObjectURL(blob);a.download='법령검색결과.csv';a.click();});

// ── radar 검색 ──
var gr=document.getElementById('grid-r'), rcards=[].slice.call(gr.querySelectorAll('.card'));
var qr=document.getElementById('qr'), nresR=document.getElementById('nores-r');
function filterR(){var t=(qr.value||'').trim().toLowerCase(),s=0;
  rcards.forEach(function(c){var on=!t||RCERTS[+c.dataset.i].cert.toLowerCase().indexOf(t)!==-1;c.style.display=on?'':'none';if(on)s++;});
  document.getElementById('cntr').textContent=s;nresR.style.display=s?'none':'block';}
qr.addEventListener('input',filterR);filterR();

// ── 모달 ──
var modal=document.getElementById('modal'),mb=document.getElementById('m-body');
var modal2=document.getElementById('modal2'),mb2=document.getElementById('m2-body');
function sec(t,inner){return inner?'<div class="m-sec"><h4>'+t+'</h4>'+inner+'</div>':'';}
// ★2026-08-12: 모바일 뒤로가기 = 팝업 닫기 (터치 기기 한정 스위치 — PC 동작 불변)
var MOB_BACK = !!(window.matchMedia && window.matchMedia('(pointer:coarse)').matches
                  && window.history && history.pushState);
var POPGUARD = false;
function openM(modalEl){
  if(MOB_BACK && !modalEl.classList.contains('open')) history.pushState({qrModal:1},'');modalEl.classList.add('open');modalEl.setAttribute('aria-hidden','false');document.body.style.overflow='hidden';var p=modalEl.querySelector('.modal-panel');if(p)p.scrollTop=0;}
function closeModal(){
  if(MOB_BACK && !POPGUARD && modal.classList.contains('open')){history.back();return;}
  modal.classList.remove('open');modal.setAttribute('aria-hidden','true');if(!modal2.classList.contains('open'))document.body.style.overflow='';
  if(window.__qrClearHash)window.__qrClearHash();
  var at=document.querySelector('.tab.active');
  if(at)document.title=at.textContent.trim()+' — 자격증 법령 네비게이터';}
function closeModal2(){
  if(MOB_BACK && !POPGUARD && modal2.classList.contains('open')){history.back();return;}
  modal2.classList.remove('open');modal2.setAttribute('aria-hidden','true');if(!modal.classList.contains('open'))document.body.style.overflow='';}
if(MOB_BACK) window.addEventListener('popstate', function(){
  POPGUARD = true;
  if(modal2.classList.contains('open')) closeModal2();
  else if(modal.classList.contains('open')) closeModal();
  POPGUARD = false;
});

// 종목 미상 우대법령 팝업
function openNocert(){
  if(!NOCERT||!NOCERT.length)return;
  var list=NOCERT.slice().sort(function(a,b){return (a.k==='공통'?0:1)-(b.k==='공통'?0:1);});  // 공통 먼저
  var items=list.map(function(x){
    var h='<div class="nc-item"><div class="nc-h">'+pfBadge(x.p||'기타')+'<span class="nc-law">'+escq(x.law)+'</span>';
    if(x.k==='공통')h+='<span class="nc-tag common">🌐 전 종목 공통 우대</span>';
    if(x.e)h+='<span class="law-eff">시행 '+escq(x.e)+'</span>';
    h+='</div>';
    // 분류 배지 3종 — 코드를 한글명으로 변환(T1TYPE/T1RISK/T2 매핑, 관련법령 탭과 동일)
    var tags='';
    if(x.t1){var v=T1TYPE[x.t1];tags+='<span class="nc-tag">'+escq(x.t1+(v?' ('+v[0]+')':''))+'</span>';}
    if(x.t1r){var v=T1RISK[x.t1r];tags+='<span class="nc-tag">'+escq(x.t1r+(v?' ('+v[0]+')':''))+'</span>';}
    if(x.t2){var v=T2[x.t2];tags+='<span class="nc-tag">'+escq(x.t2+(v?' ('+v[0]+')':''))+'</span>';}
    if(x.s)tags+='<span class="nc-tag warn">⚠ 중대재해처벌법</span>';
    if(tags)h+='<div class="nc-tags">'+tags+'</div>';
    if(x.a)h+='<div class="nc-art">📖 '+escq(x.a)+'</div>';
    if(x.d)h+='<div class="nc-det"><b>우대사항 분석</b><br>'+escq(x.d)+'</div>';
    if(x.r)h+='<div class="nc-r">📌 '+(x.k==='공통'?'참고':'종목 미특정 사유')+': '+escq(x.r)+'</div>';
    h+='<a class="nc-ext" href="'+escq(x.u)+'" target="_blank" rel="noopener">법제처에서 원문 확인 →</a></div>';
    return h;
  }).join('');
  var nCommon=list.filter(function(x){return x.k==='공통';}).length;
  mb2.innerHTML='<h2 class="m2-law">🔎 전 종목 공통·종목 미특정 우대법령 <span class="nc-cnt">'+NOCERT.length+'건</span></h2>'
    +'<p class="nc-desc"><b>🌐 전 종목 공통 우대</b>('+nCommon+'건)는 법령이 특정 종목이 아니라 <b>국가기술자격 취득자 전체</b>에 '
    +'우대(가점·시험면제 등)를 주는 경우로, 어떤 종목이든 해당됩니다. '
    +'나머지('+(NOCERT.length-nCommon)+'건)는 <b>우대 조항은 확인되었으나</b> 구체적인 종목이 별표·하위 규정 등에 위임되어 '
    +'<b>개별 종목을 특정하지 못한</b> 경우입니다. 실제 적용 종목은 각 법령 원문(특히 별표)을 직접 확인해 주세요.</p>'+items;
  openM(modal2);
}
var ncBtn=document.getElementById('nocert-open');
if(ncBtn)ncBtn.addEventListener('click',openNocert);

// monitor 법령 상세
function monitorHTML(d){
  var certs=(d.certs||[]).map(function(c){return '<span class="chip">'+escq(c)+'</span>';}).join('');
  var arts=(d.articles||[]).map(function(a){return '<li>'+escq(a)+'</li>';}).join('');
  var linkHtml='';
  if(d.artlinks&&d.artlinks.length){var chips='';
    for(var k=0;k<d.artlinks.length;k++){chips+='<a class="artlink" href="'+escq(d.artlinks[k].u)+'" target="_blank" rel="noopener">'+escq(d.artlinks[k].t)+' →</a>';}
    linkHtml='<div class="m-sec"><h4>조문별 원문 바로가기</h4><div class="artlinks">'+chips+'</div></div>';}
  return '<h2 class="m-title">'+escq(d.law)+'</h2><div class="m-meta">'+escq(d.meta)+'</div>'
    +sec('주요 제·개정 내용',d.summary_main?'<p>'+escq(d.summary_main)+'</p>':'')
    +sec('자격증 활용 분석',d.summary_use?'<p>'+escq(d.summary_use)+'</p>':'')
    +sec('관련 자격종목 ('+((d.certs||[]).length)+'개)',certs?'<div class="m-chips">'+certs+'</div>':'<p class="m-none">없음</p>')
    +sec('근거 조문',arts?'<ul class="m-arts">'+arts+'</ul>':'<p class="m-none">표기된 조문 없음</p>')
    +linkHtml
    +'<a class="m-ext" href="'+escq(d.url)+'" target="_blank" rel="noopener">법제처에서 원문 보기 →</a>';
}
function openMonitor(i){var d=MLAWS[i];if(!d)return; mb.innerHTML=monitorHTML(d); openM(modal);}
// radar 자격증 상세(1차)
function openCert(i){var d=RCERTS[i];if(!d)return;
  var pfs=(d.prefs||[]).map(pfBadge).join('');
  var laws=(d.idx||[]).map(function(ei){var l=RENTRIES[ei];var t2n=(T2[l.t2]||[l.t2])[0];var tags='';
    if(l.t2)tags+=' <span class="tag-t2">'+escq(l.t2+' '+t2n)+'</span>';
    if(l.s)tags+=' <span class="tag-sjb">중처법</span>';
    return '<div class="law" data-ei="'+ei+'"><div class="law-h">'+pfBadge(l.p)+'<span class="law-name">'+escq(l.law)+'</span>'+tags+'<span class="law-go">상세 →</span></div><div class="law-m">'+escq(l.a)+(l.e?'<span class="law-eff">시행 '+escq(l.e)+'</span>':'')+'</div></div>';
  }).join('');
  mb.innerHTML='<h2 class="m-cert">'+escq(d.cert)+'</h2>'
    +'<div class="m-pfs">'+pfs+'</div><div class="m-sec"><h4>이 자격증을 우대하는 법령 ('+(d.idx||[]).length+'건)</h4>'+laws+'</div>';
  openM(modal); if(window.__qrSyncHash)window.__qrSyncHash(i); document.title=d.cert+' 우대 법령 — 자격증 법령 네비게이터';}
// radar 법령 상세(2차)
function trkBlock(k,code,name,desc,sub){return '<div class="trk"><div class="k">'+k+'</div><div class="v">'+escq(code)+(name?' · '+escq(name):'')+(sub?' <span class="sub">('+escq(sub)+')</span>':'')+'</div>'+(desc?'<div class="d">'+escq(desc)+'</div>':'')+'</div>';}
function openLaw(ei){var l=RENTRIES[ei];if(!l)return;
  var h='<h2 class="m2-law">'+escq(l.law)+'</h2><div class="m2-art">'+escq(l.a)+(l.e?' · 시행 '+escq(l.e):'')+'</div><div class="m-pfs" style="margin-top:12px;">'+pfBadge(l.p)+'</div>';
  if(l.sm)h+='<div class="m-sec"><h4>조문 요약 · 무엇이 바뀌었나</h4><p style="margin:0;font-size:14.5px;line-height:1.7;">'+escq(l.sm)+'</p></div>';
  h+='<div class="m-sec"><h4>상세 분석 결과</h4>'+(l.d?'<p style="margin:0;font-size:14.5px;line-height:1.7;">'+escq(l.d)+'</p>':'<p style="margin:0;font-size:14px;color:var(--muted);">상세 분석 결과는 일일 분석(관련법령) 연동 시 표시됩니다.</p>')+'</div>';
  if(l.r)h+='<div class="m-sec note-sec"><h4>📌 참고: 직접 확인이 필요한 내용</h4><p style="margin:0;font-size:13.5px;line-height:1.65;color:#8A5A00;">'+escq(l.r)+'</p></div>';
  var tt=T1TYPE[l.t1],tr=T1RISK[l.t1r];
  h+='<div class="m-sec"><h4>정책 관점 분류 (Track 1)</h4>';
  if(tt)h+=trkBlock('자격을 다루는 방식 · 취급유형',l.t1,tt[0],tt[1]);
  if(tr)h+=trkBlock('경력이음 위험도',l.t1r,tr[0],tr[1]);
  if(!tt&&!tr)h+='<p class="law-m">분류 정보 없음</p>';h+='</div>';
  var t2=T2[l.t2];h+='<div class="m-sec"><h4>국민 취업정보 관점 분류 (Track 2)</h4>';
  if(t2)h+=trkBlock('노동시장 효용 · 효용코드',l.t2,t2[0],t2[2],t2[1]);else h+='<p class="law-m">분류 정보 없음</p>';h+='</div>';
  if(l.lk&&l.lk.length){h+='<div class="m-sec"><h4>조문별 원문 바로가기</h4><div class="artlinks">';
    for(var k=0;k<l.lk.length;k++){h+='<a class="artlink" href="'+escq(l.lk[k].u)+'" target="_blank" rel="noopener">'+escq(l.lk[k].t)+' →</a>';}
    h+='</div></div>';}
  var _mi=monIndex(l.law);
  h+='<div class="m2-acts">';
  if(_mi>=0)h+='<button type="button" class="m2-jump" data-ei="'+ei+'">이 법령의 활용도 분석 보기 →</button>';
  h+='<a class="m2-ext" href="'+escq(lawUrl(l.law))+'" target="_blank" rel="noopener">법제처에서 원문 보기 →</a></div>';
  mb2.innerHTML=h;openM(modal2);}

// ★2026-08-08: 우대 팝업 ↔ 활용도 분석 팝업 — 화면 이동 없이 같은 창의 내용만 교체
function monIndex(name){var t=(name||'').replace(/\s/g,''),bi=-1,bm='';
  for(var i=0;i<MLAWS.length;i++){var o=MLAWS[i];
    if((o.law||'').replace(/\s/g,'')!==t)continue;
    if(bi<0||(o.month||'')>bm){bi=i;bm=o.month||'';}}   // 동일 법령 복수 개정 시 최신 행
  return bi;}
function openUse(ei){var l=RENTRIES[ei];if(!l)return;var i=monIndex(l.law);if(i<0)return;
  mb2.innerHTML='<button type="button" class="m2-back" data-ei="'+ei+'">← 우대 분석으로 돌아가기</button>'
    +'<div class="m2-usetag">활용도 분석 · 일일 모니터링 기준</div>'+monitorHTML(MLAWS[i]);
  openM(modal2);}
mb2.addEventListener('click',function(e){
  var b=e.target.closest('.m2-jump');if(b){openUse(+b.dataset.ei);return;}
  var k=e.target.closest('.m2-back');if(k){openLaw(+k.dataset.ei);return;}});

// ★2026-08-09: 신뢰 카운터 카운트업(첫 진입 1회) — 모션 민감 설정 시 생략
(function(){
 if(window.matchMedia&&window.matchMedia('(prefers-reduced-motion: reduce)').matches)return;
 document.querySelectorAll('.ov-trust b').forEach(function(b){
   var m=(b.textContent||'').match(/^([\d,]+)(.*)$/);if(!m)return;
   var n=parseInt(m[1].replace(/,/g,''),10);if(!n||n<10)return;   // '0건' 배지는 그대로
   var suf=m[2]||'',t0=null,D=900;
   b.textContent='0'+suf;
   requestAnimationFrame(function step(ts){if(t0===null)t0=ts;
     var p=Math.min(1,(ts-t0)/D);p=1-Math.pow(1-p,3);
     b.textContent=Math.round(n*p).toLocaleString('ko-KR')+suf;
     if(p<1)requestAnimationFrame(step);});
 });
})();

gm.addEventListener('click',function(e){var t=e.target.closest('.title-btn,.detail-link');if(!t)return;var c=t.closest('.card');if(c)openMonitor(+c.dataset.i);});
gr.addEventListener('click',function(e){var t=e.target.closest('.title-btn,.detail-link');if(!t)return;var c=t.closest('.card');if(c)openCert(+c.dataset.i);});
mb.addEventListener('click',function(e){var law=e.target.closest('.law');if(law)openLaw(+law.dataset.ei);});
modal.addEventListener('click',function(e){if(e.target.classList.contains('modal-backdrop')||e.target.closest('.modal-close'))closeModal();});
modal2.addEventListener('click',function(e){if(e.target.classList.contains('modal-backdrop')||e.target.closest('.modal-close'))closeModal2();});
document.addEventListener('keydown',function(e){if(e.key==='Escape'){if(modal2.classList.contains('open'))closeModal2();else closeModal();}});

// ── 총괄현황(OV) ──
var PFB={'의무고용':'m','직무권한부여':'j','시험면제':'e','인사우대':'h'};
var PFL={m:'의무고용',j:'직무권한',e:'시험면제',h:'인사우대'};
function ovBadges(b){var h='',k;for(k in PFB){if(b[k])h+='<span class="ov-pb '+PFB[k]+'">'+PFL[PFB[k]]+' '+b[k]+'</span>';}return h||'<span class="ov-dash">—</span>';}
function ovCnt(v,fn){return v?'<button type="button" class="ov-cnt" onclick="'+fn+'">'+v+'건 ▸</button>':'<span class="ov-cnt zero">0건</span>';}
var OV_PAGE=30,ovShown=0;
function ovRow(x,i){
 if(x.f)return '<tr class="ov-failrow"><td data-l="날짜"><span class="ov-dt">'+x.d+'<small>'+x.w+'요일</small></span></td>'+'<td colspan="5" class="ov-failmsg">현재 법제처 접속이 불가하여 당일 법령 제·개정사항 분석에 실패하였습니다.</td></tr>';
 return '<tr><td data-l="날짜"><span class="ov-dt">'+x.d+'<small>'+x.w+'요일</small></span></td>'
 +'<td data-l="총 제·개정법령"><span class="ov-gv'+(x.g?'':' zero')+'">'+x.g+'건</span></td>'
 +'<td data-l="총 검토 법령">'+ovCnt(x.t,"ovOpen1("+i+",'all')")+'</td>'
 +'<td data-l="관계법령">'+ovCnt(x.r,"ovOpen1("+i+",'rel')")+'</td>'
 +'<td data-l="우대법령">'+ovCnt(x.p,"ovOpen1("+i+",'pref')")+'</td>'
 +'<td data-l="우대 내역">'+ovBadges(x.b||{})+'</td></tr>';}
function ovRender(){var tb=document.getElementById('ov-tb');if(!tb)return;ovShown=Math.min(ovShown+OV_PAGE,OVD.length);var h='';for(var i=0;i<ovShown;i++)h+=ovRow(OVD[i],i);tb.innerHTML=h;var mo=document.getElementById('ov-more');if(mo)mo.style.display=ovShown<OVD.length?'block':'none';}
function ovOpen1(i,mode){var x=OVD[i];if(!x||!x.L||x.f)return;
 var list=x.L.filter(function(e){if(mode==='pref')return e.pf;if(mode==='rel')return e.i!=null;return true;});
 var T={all:'총 검토 법령',rel:'관계법령',pref:'우대법령'}[mode];
 var h='<h2 class="m-title">'+x.d+' \u00b7 '+T+' '+list.length+'건</h2><div class="m-meta">법령을 누르면 상세 분석이 열립니다</div>';
 list.forEach(function(e){var gi=x.L.indexOf(e);var nm=e.i!=null?(MLAWS[e.i]?MLAWS[e.i].law:''):e.n;
  var mt;if(e.i!=null){var d0=MLAWS[e.i];mt=d0?escq(d0.meta||''):'';}
  else{mt='<span class="ov-tag '+(e.rl==='연관높음'?'hi':(e.rl==='단순관련'?'md':'dim'))+'">'+escq(e.rl)+'</span>'+escq(e.mj||'');}
  h+='<button type="button" class="ov-lrow" onclick="ovDetail('+i+','+gi+')"><span class="nm">'+escq(nm)+(e.pn?' '+pfBadge(e.pn):'')+'</span><div class="mt">'+mt+'</div></button>';});
 if(!list.length)h+='<p class="ov-nil" style="margin-top:14px">해당 구분의 법령이 없습니다.</p>';
 mb.innerHTML=h;openM(modal);}
function ovDetail(i,gi){var e=OVD[i].L[gi];if(!e)return;var h;
 if(e.i!=null&&MLAWS[e.i]){h=monitorHTML(MLAWS[e.i]);
  if(e.pn)h=h.replace('</div>','</div><div class="m-pfs" style="margin-top:10px">'+pfBadge(e.pn)+'</div>');}
 else{h='<h2 class="m2-law">'+escq(e.n)+'</h2><div class="m2-art">'+OVD[i].d+' 시행 \u00b7 '+escq(e.rl)+'</div>';
  if(e.mj)h+='<div class="m-sec"><h4>주요 제\u00b7개정 내용</h4><p style="margin:0;font-size:14px;line-height:1.7;">'+escq(e.mj)+'</p></div>';
  h+='<div class="m-sec"><h4>판정</h4><p class="m-none">국가기술자격과 직접 관련이 없는 것으로 분석된 법령입니다.</p></div>';
  if(e.ct&&e.ct.length)h+='<div class="m-sec"><h4>검토된 종목(참고)</h4><div class="m-chips">'+e.ct.map(function(c){return '<span class="chip">'+escq(c)+'</span>';}).join('')+'</div></div>';
  h+='<a class="m-ext" href="'+escq(lawUrl(e.n))+'" target="_blank" rel="noopener">법제처에서 원문 보기 \u2192</a>';}
 mb2.innerHTML=h;openM(modal2);}
function ovTopOpen(k){var t=OVTOP[k];if(!t)return;var idxs=t[2]||[];
 var h='<h2 class="m-title">'+escq(t[0])+' \u00b7 최근 30일 관계법령 '+idxs.length+'건</h2><div class="m-meta">이 종목이 등장한 제\u00b7개정 법령 \u00b7 누르면 상세 분석이 열립니다</div>';
 idxs.forEach(function(i){var d=MLAWS[i];if(!d)return;
  h+='<button type="button" class="ov-lrow" onclick="ovLawByIdx('+i+')"><span class="nm">'+escq(d.law)+'</span><div class="mt">'+escq(d.meta||'')+'</div></button>';});
 mb.innerHTML=h;openM(modal);}
function ovLawByIdx(i){var d=MLAWS[i];if(!d)return;mb2.innerHTML=monitorHTML(d);openM(modal2);}
(function(){
 var sp=document.getElementById('ov-spark');if(sp&&OVSPARK.length){var mx=1;OVSPARK.forEach(function(w){if(w[1]>mx)mx=w[1];});
  sp.innerHTML=OVSPARK.map(function(w){return '<div class="b" style="height:calc((100% - 24px)*'+(w[1]/mx).toFixed(3)+' + 8px)" title="'+w[0]+' '+w[1]+'건"><i>'+w[1]+'</i><u>'+w[0]+'</u></div>';}).join('');}
 var tp=document.getElementById('ov-top');
 if(tp){tp.innerHTML=OVTOP.length?OVTOP.map(function(t,k){return '<button type="button" class="ov-chip" data-k="'+k+'" title="누르면 해당 법령 목록이 열립니다">'+escq(t[0])+'<small>\u00d7'+t[1]+'</small></button>';}).join(''):'<span class="ov-nil">최근 30일 데이터 없음</span>';
  [].slice.call(tp.querySelectorAll('.ov-chip')).forEach(function(c){c.addEventListener('click',function(){ovTopOpen(+this.dataset.k);});});}
 var td=document.getElementById('ov-today');if(td&&OVD.length){var x=OVD[0];
  td.innerHTML=(x.g||x.t)?('오늘의 요약 \u2014 <b>'+x.d+'</b> 수집 <b>'+x.g+'건</b> \u00b7 검토 <b>'+x.t+'건</b> 중 관계법령 <b>'+x.r+'건</b> \u00b7 우대법령 <b>'+x.p+'건</b> '+ovBadges(x.b||{})):('최근 일자 <b>'+x.d+'</b> \u2014 개정 법령 없음');}
 ovRender();
 var mo=document.getElementById('ov-more');if(mo)mo.addEventListener('click',ovRender);
 var cv=document.getElementById('ov-csv');if(cv)cv.addEventListener('click',function(){
  var rows=[['날짜','총 제·개정법령','총 검토 법령','관계법령','우대법령','우대 내역']];
  OVD.forEach(function(x){rows.push([x.d,x.g,x.t,x.r,x.p,Object.keys(x.b||{}).map(function(k){return k+' '+x.b[k];}).join(' \u00b7 ')]);});
  var blob=new Blob(['\ufeff'+rows.map(function(r){return r.join(',');}).join('\n')],{type:'text/csv'});
  var a=document.createElement('a');a.href=URL.createObjectURL(blob);a.download='총괄현황.csv';a.click();});
})();
// ── 종목 딥링크 (★2026-09-09 · #/q/{종목코드}) ─────────────────
// Q-Page 「전체 N건 자세히 보기」가 이 주소로 들어온다. 규격 v1.3.1 §2.
// 미지 코드·미부여 종목은 오류 없이 우대사항 화면만 열어준다(폴백).
(function(){
 var RTAB=null; tabs.forEach(function(t){if(t.dataset.view==='radar')RTAB=t;});
 if(!RTAB)return;
 var byCode={}, byName={};
 rcards.forEach(function(c){
   var cd=c.dataset.code||''; if(cd)byCode[cd]=+c.dataset.i;
   var nm=(RCERTS[+c.dataset.i]||{}).cert||'';
   if(nm)byName[nm.replace(/[\s·]/g,'')]=+c.dataset.i;
 });
 function parseHash(){
   var h=(location.hash||'').replace(/^#/,'');
   var m=h.match(/^\/q\/([A-Za-z0-9]+)$/);          // #/q/1150
   if(m)return {code:m[1]};
   m=h.match(/^\/q\?name=(.+)$/);                    // #/q?name=전기기사 (보조 폴백)
   if(m){try{return {name:decodeURIComponent(m[1])};}catch(e){return {name:m[1]};}}
   return null;
 }
 function gotoRadar(){ if(!RTAB.classList.contains('active'))RTAB.click(); }
 function apply(){
   var q=parseHash(); if(!q)return;
   gotoRadar();
   var i=(q.code!=null)?byCode[q.code]:byName[String(q.name||'').replace(/[\s·]/g,'')];
   if(i==null){                                      // 미지 코드 → 목록만 표시(정상 진입)
     if(modal.classList.contains('open')){POPGUARD=true;closeModal();POPGUARD=false;}
     return;
   }
   if(qr&&qr.value){qr.value='';filterR();}          // 검색 필터가 카드를 숨기고 있으면 해제
   var card=rcards[i];
   if(card){try{card.scrollIntoView({block:'center',behavior:'auto'});}catch(e){}}
   openCert(i);
 }
 // 카드로 팝업을 열 때도 주소를 갱신 → 그 상태로 공유·즐겨찾기 가능
 // (replaceState만 사용 — 모바일 뒤로가기=팝업닫기 로직의 히스토리와 충돌 방지)
 window.__qrSyncHash=function(i){
   var c=rcards[i]; if(!c)return; var cd=c.dataset.code||'';
   if(cd&&history.replaceState)history.replaceState(null,'','#/q/'+cd);
 };
 window.__qrClearHash=function(){
   if(location.hash.indexOf('#/q')===0&&history.replaceState)
     history.replaceState(null,'',location.pathname+location.search);
 };
 window.addEventListener('hashchange',apply);
 apply();                                            // 첫 진입·새로고침(F5) 처리
})();
</script>
<script>
  // Q-RADAR 방문자 집계(GoatCounter) — 쿠키·개인식별 없이 화면(해시) 단위 기록 ('26.11.04, Q-PAGE 작업지시서 v1.0)
  window.goatcounter = { path: function(){ var h = location.hash.replace(/^#\/?/, ''); return '/' + (h || ''); } };
  window.addEventListener('hashchange', function(){ if (window.goatcounter.count) window.goatcounter.count(); });
  // 종목 팝업 열기는 replaceState 방식(__qrSyncHash)이라 hashchange가 발생하지 않음 → 래핑으로 보고
  (function(){
    var tries = 0, t = setInterval(function(){
      if (typeof window.__qrSyncHash !== 'function') { if (++tries > 33) clearInterval(t); return; }
      clearInterval(t);
      var orig = window.__qrSyncHash;
      window.__qrSyncHash = function(i){
        var prev = location.hash;                     // ★지시서 대비 추가: 딥링크(#/q/…) 첫 로드 때
        orig(i);                                      //   count.js의 자동 집계와 겹치는 이중 집계 방지
        if (window.goatcounter.count && location.hash.indexOf('#/q') === 0 && location.hash !== prev) window.goatcounter.count();
      };
    }, 300);
  })();
</script>
<script data-goatcounter="https://hrdk-q-radar.goatcounter.com/count" async src="//gc.zgo.at/count.js"></script>
</body></html>
"""

if __name__ == "__main__":
    main()
