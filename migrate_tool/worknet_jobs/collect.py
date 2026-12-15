# -*- coding: utf-8 -*-
"""
종목별 '최근 한 달 채용공고 수' 수집 → Q-Page 연계 파일(worknet_jobs.json)   (2026-12-15 신설)
=====================================================================================
무엇을 하나요?
  고용24 채용정보 API에 종목마다 1번씩(약 541번, 1초 간격, 12~13분) 물어서
  "이 자격을 조건으로 건 최근 한 달 채용공고가 몇 건인지"를 받아 파일 하나로 만듭니다.
  Q-Page 종목별 페이지가 이 파일을 받아 '최근 한 달 채용공고 N건'을 보여 줍니다.

언제 도나요?
  네비게이터 배포(build-navigator.yml, 하루 4번)에 얹혀 있습니다. 매번 조회하지는 않습니다.
    · 일요일 저녁(19시 이후, 한국 시간) 배포 때 1번만 새로 조회합니다.
    · 그 밖의 배포 때는 지금 게시돼 있는 파일을 그대로 다시 싣습니다(조회 0번).
    · 게시된 파일이 없거나 8일 넘게 묵었으면 요일과 상관없이 새로 조회합니다(첫 실행·빠진 주 보충).

어떤 종목을 조회하나요?  (★2026-12-15 2차: 매년 손댈 파일이 없도록 바꿈)
  · 종목 이름  = 분석이 쓰는 연도별 종목 목록(core/hrdk_law_core/data/qnet_certs_{연도}.csv)에서 그해 것을 그대로 가져옵니다.
  · 고용24 코드 = data/work24_certlic.csv(고용24 자격면허 코드표)에서 이름이 같은 것을 찾습니다.
                  새 이름이 고용24 코드표에 아직 없으면 data/name_alias.csv 에 적힌 옛 이름으로 찾습니다.
  · Q-net 종목코드 = 우대법령 자료와 같은 migrate_tool/pref_export/data/qnet_codes.csv 에서 그해 이름으로 찾습니다.
  · 못 맞춘 종목은 빼고, 실행 Summary 에 이름을 적어 알려 줍니다.

조회 조건 (고용24 OpenAPI 채용정보 목록)
  certLic = 자격면허 코드(여러 개면 '|'로 묶음)  ·  regDate = M-1(최근 한 달 등록)
  고용형태는 넣지 않습니다(API 기본값 = 상용직). 낱말(keyword) 검색은 쓰지 않습니다.

안전 장치
  · 고용24를 '읽기만' 합니다. 구글 시트·대장·AI 분석과는 아무 관계가 없습니다.
  · 조회에 실패한 종목은 파일에서 뺍니다(0건과 실패를 섞지 않음).
  · 정상 조회가 90%에 못 미치면 새 파일을 버리고 직전 게시본을 그대로 둡니다.
  · 어떤 경우에도 0으로 끝나서 네비게이터 배포를 막지 않습니다(경고만 남김).
  · 인증키는 화면·파일 어디에도 적지 않습니다.

PC에서 ▶ 로 실행하면?
  local_run/local.env 의 WORKNET_API_KEY 로 한 번 조회해서 이 폴더의 work/ 에 저장만 합니다(게시와 무관).
"""
from __future__ import annotations

import csv
import json
import os
import sys
import time
import urllib.parse
import urllib.request
import xml.etree.ElementTree as ET
from datetime import datetime, timedelta, timezone
from pathlib import Path

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent.parent
WORK24_FILE = HERE / "data" / "work24_certlic.csv"        # 고용24 자격면허 코드표(국가기술자격 부분). 열: 자격면허코드, 자격명
ALIAS_FILE = HERE / "data" / "name_alias.csv"             # 고용24 코드표에 아직 없는 새 이름 → 고용24에 있는 이름. 열: 종목명, 고용24_자격명
CERTS_DIR = ROOT / "core" / "hrdk_law_core" / "data"      # 연도별 종목 목록 qnet_certs_{연도}.csv (분석과 같은 파일)
QNET_CODES_FILE = ROOT / "migrate_tool" / "pref_export" / "data" / "qnet_codes.csv"   # Q-net 종목코드(우대법령 자료와 같은 파일)
ENV_FILE = ROOT / "local_run" / "local.env"
API_URL = "https://www.work24.go.kr/cm/openApi/call/wk/callOpenApiSvcInfo210L01.do"
LIVE_URL = "https://gjtjdwns1008-dev.github.io/hrdk-q-radar/worknet_jobs.json"
DEFAULT_OUT = "dist/worknet_jobs.json"

VERSION = "1.0"
SOURCE = "고용24 OpenAPI 채용정보"
BASIS = "워크넷 인증 공고, 상용직, 최근 한 달 등록"
GAP_SEC = 1.0             # 호출 사이 쉬는 시간(초)
TIMEOUT = 15              # 호출 1번의 대기 한도(초)
MIN_OK_RATIO = 0.90       # 정상 조회가 이 비율 미만이면 새 파일을 쓰지 않는다
MAX_MINUTES = 25          # 전체 조회 시간 한도(분) — 넘으면 멈춤
STOP_AFTER_FAILS = 20     # 연속 실패가 이만큼이면 멈춤(호출 한도·서버 장애로 판단)
STALE_DAYS = 8            # 게시본이 이 일수 이상 묵었으면 요일과 무관하게 새로 조회
COLLECT_WEEKDAY = 6       # 0=월 … 6=일
COLLECT_HOUR = 19         # 이 시각(한국 시간) 이후 배포에서 조회

KST = timezone(timedelta(hours=9))


def now_kst() -> datetime:
    return datetime.now(KST)


# ── 읽기 ─────────────────────────────────────────────────────────────
def _norm(name: str) -> str:
    """이름 맞춤용: 공백·가운뎃점 제거."""
    return (name or "").strip().replace(" ", "").replace("·", "").replace("ㆍ", "").replace("∙", "")


def _read_csv(path: Path) -> list:
    with open(path, encoding="utf-8-sig", newline="") as f:
        return list(csv.DictReader(f))


def certs_file_for(year: int):
    """그 연도 종목 목록 파일. 없으면 그보다 앞선 가장 최근 연도 파일."""
    found = {}
    for p in CERTS_DIR.glob("qnet_certs_*.csv"):
        y = p.stem.rsplit("_", 1)[-1]
        if y.isdigit():
            found[int(y)] = p
    usable = [y for y in found if y <= year] or list(found)
    if not usable:
        raise FileNotFoundError(f"종목 목록 파일이 없음: {CERTS_DIR}/qnet_certs_연도.csv")
    y = max(usable)
    return y, found[y]


def load_codes(year: int | None = None) -> tuple:
    """그 연도 종목 목록에 고용24 자격면허 코드와 Q-net 종목코드를 이름으로 맞춰 붙인다.

    반환: (조회할 행 목록, 맞춤 보고 사전)
      행 = {"종목명", "자격면허코드"('|'로 묶음), "종목코드"('|'로 묶음)}
    매년 손댈 파일이 없도록, 종목 이름은 분석이 쓰는 연도별 종목 목록에서 그대로 가져온다.
    """
    year = year or now_kst().year
    used_year, cert_path = certs_file_for(year)
    names = [r["종목명"].strip() for r in _read_csv(cert_path) if (r.get("종목명") or "").strip()]

    lic_by_name: dict = {}
    for r in _read_csv(WORK24_FILE):
        code, nm = (r.get("자격면허코드") or "").strip(), _norm(r.get("자격명"))
        if code and nm and code not in lic_by_name.setdefault(nm, []):
            lic_by_name[nm].append(code)
    alias = {}
    if ALIAS_FILE.exists():
        alias = {_norm(r.get("종목명")): _norm(r.get("고용24_자격명")) for r in _read_csv(ALIAS_FILE)}

    by_year: dict = {}                                        # {연도: {이름: [종목코드…]}}
    for r in _read_csv(QNET_CODES_FILE):
        code, nm, y = (r.get("종목코드") or "").strip(), _norm(r.get("종목명")), (r.get("연도") or "").strip()
        if not (code and nm and y.isdigit()):
            continue
        if code.isdigit() and len(code) < 4:
            code = code.zfill(4)                              # 엑셀이 지운 앞자리 0 복원
        by_year.setdefault(int(y), {}).setdefault(nm, []).append(code)

    years = sorted((y for y in by_year if y <= used_year), reverse=True)
    codes_in_top = {c for cs in by_year[years[0]].values() for c in cs} if years else set()

    def qnet_codes(nm: str) -> list:
        """그 연도에 그 이름을 가진 코드 + (그 연도 줄이 아예 없는 코드 중) 앞선 연도에 그 이름이던 코드."""
        got = set(by_year[years[0]].get(nm, [])) if years else set()
        for y in years[1:]:
            got |= {c for c in by_year[y].get(nm, []) if c not in codes_in_top}
        return sorted(got, key=lambda c: (not c[0].isdigit(), c))

    rows, no_lic, no_code, via_alias = [], [], [], []
    for name in names:
        nm = _norm(name)
        lic = lic_by_name.get(nm)
        if not lic and alias.get(nm) in lic_by_name:
            lic = lic_by_name[alias[nm]]
            via_alias.append(name)
        codes = qnet_codes(nm)
        if not lic:
            no_lic.append(name)
            continue
        if not codes:
            no_code.append(name)
            continue
        rows.append({"종목명": name, "자격면허코드": "|".join(lic), "종목코드": "|".join(codes)})
    report = {"year": year, "certs_year": used_year, "names": len(names), "rows": len(rows),
              "no_lic": no_lic, "no_code": no_code, "via_alias": via_alias}
    return rows, report


def load_local_key() -> str:
    if not ENV_FILE.exists():
        return ""
    for line in ENV_FILE.read_text(encoding="utf-8").splitlines():
        line = line.strip()
        if line.startswith("WORKNET_API_KEY") and "=" in line:
            return line.split("=", 1)[1].strip().strip('"').strip("'")
    return ""


def fetch_live(url: str = LIVE_URL):
    """지금 게시돼 있는 파일을 받아 온다. 못 받거나 모양이 틀리면 None."""
    try:
        with urllib.request.urlopen(f"{url}?ts={int(time.time())}", timeout=20) as r:
            text = r.read().decode("utf-8")
        return text if not validate_text(text) else None
    except Exception:
        return None


# ── 고용24 조회 1번 ──────────────────────────────────────────────────
def _open(url: str) -> tuple:
    with urllib.request.urlopen(url, timeout=TIMEOUT) as r:
        return r.status, r.read()


def call_count(key: str, lic: str, opener=_open) -> tuple:
    """반환: (건수 또는 None, 상태 글). 조건에 맞는 공고가 없다는 답은 0건으로 본다."""
    params = {"authKey": key, "callTp": "L", "returnType": "XML", "startPage": 1, "display": 1,
              "certLic": lic, "regDate": "M-1"}
    try:
        status, body = opener(API_URL + "?" + urllib.parse.urlencode(params))
    except Exception as e:                                    # 시간 초과·연결 끊김·HTTP 오류
        return None, f"조회실패({type(e).__name__})"            # ※ 주소에 인증키가 있으므로 오류 글은 싣지 않는다
    if status != 200:
        return None, f"서버응답 {status}"
    try:
        root = ET.fromstring(body)
    except ET.ParseError:
        return None, "응답이 XML이 아님"
    total = root.find(".//total")
    if total is not None and (total.text or "").strip().isdigit():
        return int(total.text.strip()), "정상"
    msgs = []
    for tag in ("message", "messageCd", "returnAuthMsg", "errMsg", "error"):
        el = root.find(f".//{tag}")
        if el is not None and (el.text or "").strip():
            msgs.append(f"{tag}={el.text.strip()[:60]}")
    text = " / ".join(msgs) or "total 없음"
    if "존재하지 않습니다" in text:
        return 0, "정상(공고 없음)"
    return None, text


# ── 전체 조회 ────────────────────────────────────────────────────────
def collect(key: str, rows: list, opener=_open, gap: float = GAP_SEC) -> tuple:
    """반환: (items 사전, 통계 사전). items = {Q-net 종목코드: {name, lic, count}}"""
    items: dict = {}
    failed: list = []
    ok = zero = total = fails_in_row = 0
    stopped = ""
    t0 = time.time()

    def one(r) -> bool:
        nonlocal ok, zero, total
        lic_all = r["자격면허코드"].strip()
        n, st = call_count(key, lic_all, opener)
        if n is None:
            return False
        ok += 1
        zero += (n == 0)
        total += n
        rep = lic_all.split("|")[0]                           # 고용24 화면 링크에 쓸 대표 코드
        for code in r["종목코드"].split("|"):
            code = code.strip()
            if code:
                items[code] = {"name": r["종목명"].strip(), "lic": rep, "count": n}
        return True

    for i, r in enumerate(rows, 1):
        if one(r):
            fails_in_row = 0
        else:
            failed.append(r)
            fails_in_row += 1
        if i % 50 == 0:
            print(f"  [{i}/{len(rows)}] 진행 중… (정상 {ok}, 실패 {len(failed)})", flush=True)
        if fails_in_row >= STOP_AFTER_FAILS:
            stopped = f"연속 {STOP_AFTER_FAILS}번 실패로 {i}번째에서 멈춤"
            break
        if (time.time() - t0) / 60 > MAX_MINUTES:
            stopped = f"시간 한도 {MAX_MINUTES}분 초과로 {i}번째에서 멈춤"
            break
        time.sleep(gap)

    retried = 0
    if not stopped and failed:                                # 실패한 종목만 끝에 1번 더
        still = []
        for r in failed:
            time.sleep(gap)
            if one(r):
                retried += 1
            else:
                still.append(r)
        failed = still

    stats = {"rows": len(rows), "ok": ok, "zero": zero, "fail": len(rows) - ok, "retried_ok": retried,
             "failed_names": [r["종목명"] for r in failed][:30], "stopped": stopped,
             "minutes": round((time.time() - t0) / 60, 1),
             "total": total}
    return items, stats


def build_text(items: dict, now: datetime) -> str:
    payload = {"version": VERSION, "asof": now.strftime("%Y-%m-%d"),
               "generated": now.isoformat(timespec="seconds"),
               "source": SOURCE, "basis": BASIS,
               "items": {k: items[k] for k in sorted(items)}}
    return json.dumps(payload, ensure_ascii=False, separators=(",", ":"))


def validate_text(text: str) -> list:
    """파일 모양 검사. 문제 목록을 돌려준다(빈 목록 = 정상)."""
    problems = []
    try:
        d = json.loads(text)
    except Exception as e:
        return [f"JSON이 아님: {e!r}"]
    for k in ("version", "asof", "generated", "source", "basis", "items"):
        if k not in d:
            problems.append(f"'{k}' 칸 없음")
    try:
        datetime.strptime(str(d.get("asof", "")), "%Y-%m-%d")
    except ValueError:
        problems.append("asof 날짜 모양이 틀림")
    items = d.get("items")
    if not isinstance(items, dict) or not items:
        problems.append("items 가 비었음")
        return problems
    for code, v in items.items():
        if not (isinstance(v, dict) and isinstance(v.get("count"), int) and v["count"] >= 0
                and str(v.get("lic", "")).isdigit() and v.get("name")):
            problems.append(f"종목 {code} 값 모양이 틀림")
            break
    return problems


def should_collect(live_text, now: datetime) -> tuple:
    """(새로 조회할지, 이유)"""
    if live_text is None:
        return True, "게시된 파일이 없음(또는 받지 못함)"
    asof = datetime.strptime(json.loads(live_text)["asof"], "%Y-%m-%d").date()
    age = (now.date() - asof).days
    if age >= STALE_DAYS:
        return True, f"게시본이 {age}일 묵음"
    if now.weekday() == COLLECT_WEEKDAY and now.hour >= COLLECT_HOUR and age > 0:
        return True, "일요일 저녁 정기 조회"
    return False, f"게시본 유지(조회일 {asof}, {age}일 전)"


def _summary(md: str) -> None:
    print(md)
    path = os.environ.get("GITHUB_STEP_SUMMARY")
    if path:
        with open(path, "a", encoding="utf-8") as f:
            f.write(md + "\n")


def _stats_md(status: str, why: str, st, rp=None) -> str:
    lines = ["### 종목별 최근 한 달 채용공고 (worknet_jobs.json)", f"- 결과: {status}", f"- 판단: {why}"]
    if rp:
        lines.append(f"- 종목 목록: {rp['certs_year']}년 파일 {rp['names']}종목 → 조회 대상 {rp['rows']}종목")
        if rp["via_alias"]:
            lines.append("- 옛 이름 코드로 조회(고용24 코드표에 새 이름 없음): " + ", ".join(rp["via_alias"]))
        if rp["no_lic"]:
            lines.append("- ⚠️ 고용24 코드표에서 못 찾아 뺀 종목(name_alias.csv에 줄 추가 필요): " + ", ".join(rp["no_lic"]))
        if rp["no_code"]:
            lines.append("- ⚠️ Q-net 종목코드를 못 찾아 뺀 종목(qnet_codes.csv 확인 필요): " + ", ".join(rp["no_code"]))
    if st:
        lines.append(f"- 조회 {st['rows']}종목 / 정상 {st['ok']} (그중 0건 {st['zero']}) / 실패 {st['fail']} "
                     f"/ 다시 물어 성공 {st['retried_ok']} / {st['minutes']}분 / 공고 합계 {st['total']:,}건")
        if st["stopped"]:
            lines.append(f"- 중단: {st['stopped']}")
        if st["failed_names"]:
            lines.append("- 실패 종목: " + ", ".join(st["failed_names"]))
    return "\n".join(lines)


# ── 진입점 ───────────────────────────────────────────────────────────
def run_actions(out_path: str) -> int:
    out = Path(out_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    now = now_kst()
    live = fetch_live()
    st = rp = None
    try:
        go, why = should_collect(live, now)
        new_text = None
        if go:
            key = os.environ.get("WORKNET_API_KEY", "").strip()
            if not key:
                why += " → 인증키(WORKNET_API_KEY)가 주입되지 않아 조회 못 함"
            else:
                rows, rp = load_codes(now.year)
                items, st = collect(key, rows)
                if st["ok"] >= st["rows"] * MIN_OK_RATIO and items:
                    cand = build_text(items, now)
                    if not validate_text(cand):
                        new_text = cand
        if new_text is not None:
            out.write_text(new_text, encoding="utf-8")
            status = "✅ 새로 조회해 게시"
        elif live is not None:
            out.write_text(live, encoding="utf-8")
            status = "🟡 새 조회 실패 — 직전 게시본 유지" if go else "➖ 직전 게시본 그대로 게시(조회 안 함)"
        else:
            status = "🔴 게시 못 함(새 조회 실패 + 직전 게시본 없음) — Q-Page는 카드를 숨김"
    except Exception as e:                                    # 어떤 경우에도 배포는 막지 않는다
        status, why = "🔴 예기치 못한 오류", type(e).__name__
        if live is not None:
            out.write_text(live, encoding="utf-8")
            status += " — 직전 게시본 유지"
    if status[0] in "🟡🔴":
        print(f"::warning::worknet_jobs — {status}")
    _summary(_stats_md(status, why, st, rp))
    return 0


def run_local() -> None:
    print(f"종목별 최근 한 달 채용공고 수집 (PC 확인용) — {now_kst():%Y-%m-%d %H:%M}")
    key = load_local_key()
    if not key:
        print(f"⛔ 인증키를 찾지 못했습니다. {ENV_FILE} 에 WORKNET_API_KEY=인증키 한 줄이 있는지 확인해 주세요.")
        return
    rows, rp = load_codes()
    print(f"{rp['certs_year']}년 종목 목록 {rp['names']}종목 중 조회 대상 {len(rows)}종목 · 1초 간격 · 약 12~13분 걸립니다. (게시와 무관, 이 폴더 work/ 에만 저장)")
    items, st = collect(key, rows)
    work = HERE / "work"
    work.mkdir(exist_ok=True)
    p = work / f"worknet_jobs_{now_kst():%Y%m%d_%H%M}.json"
    p.write_text(build_text(items, now_kst()), encoding="utf-8")
    print(_stats_md("PC 확인용 저장", str(p), st, rp))


if __name__ == "__main__":
    if os.environ.get("GITHUB_ACTIONS") == "true":
        _out = DEFAULT_OUT
        if "--out" in sys.argv and sys.argv.index("--out") + 1 < len(sys.argv):
            _out = sys.argv[sys.argv.index("--out") + 1]
        raise SystemExit(run_actions(_out))
    try:
        run_local()
    except KeyboardInterrupt:
        print("\n중단했습니다.")
    if sys.stdin and sys.stdin.isatty():
        try:
            input("\nEnter 를 누르면 닫힙니다.")
        except EOFError:
            pass
