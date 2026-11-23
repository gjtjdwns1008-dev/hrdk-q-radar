# -*- coding: utf-8 -*-
"""
[4] sync_summary.py — 총괄현황표 현행화  (▶ 버튼 실행 · 미리보기 후 '반영' 입력 시에만 기록)
=======================================================================================
대장(국가기술자격 관련법령)을 시행일자별로 다시 세어, 총괄현황표의 집계 3칸을 현재 대장과 맞춘다.
  · 연관높음  = 그 날짜 대장 행 중 연관도='연관높음'
  · 단순관련  = 연관도='단순관련'
  · 우대건수  = 우대여부='O'                       (pipeline/report_maker.py 165~167행과 같은 산식)
  · 총 검토건수 · 모니터링 상태 는 '그날 실행 기록'이므로 절대 건드리지 않음
    (모니터링 상태의 🟢 는 수집 파이프라인이 '마지막 성공일' 책갈피로 읽는 칸 — 불가침)
  · 바뀐 행의 '실행 로그 및 비고' 끝에  " | 재분석 반영 현행화(YYYY-MM-DD HH:MM)" 도장을 덧붙임
대장에는 있는데 총괄현황표에 그 날짜 행이 없으면(옛 이관분 등) 새 행을 만들지 않고 '누락'으로 보고만 한다.

역사
  · 2026-09-17 1차 재분석(221건) 때 처음 만들어 32개 날짜를 현행화함 — 당시 총괄현황표에 남은
    "재분석 반영 현행화(2026-09-17 …)" 도장이 이 도구의 흔적.
  · 2026-10 도구 재건(scan/run/apply) 때 메뉴에서 빠지며 유실 → 2026-11-23 복원.
    복원하며 apply 7차의 분당 쓰기 한도(429) 방어를 이식: 호출 간 1.1초 + 429 시 65초 쉬고 재시도.

사용
  python sync_summary.py                 # (▶ / start.py [4]) 미리보기 → '반영' 입력 시에만 기록
  python sync_summary.py --commit        # 바로 기록 (백업 탭 자동 생성)
  python sync_summary.py --local 대장.xlsx  # 로컬 xlsx(대장+총괄현황표 탭)로 미리보기만(쓰기 불가)
"""
from __future__ import annotations

import argparse
import json
import os
import sys
from collections import defaultdict
from datetime import datetime
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import common as C          # noqa: E402
from apply import col_letter  # noqa: E402  (열 번호 → 엑셀 열 문자. 한 곳에서만 정의)

SUMMARY_TAB = "총괄현황표"
NOW = datetime.now().strftime("%Y-%m-%d %H:%M")
FILE_NOW = datetime.now().strftime("%Y%m%d_%H%M")
COUNT_COLS = ("연관높음", "단순관련", "우대건수")   # 현행화 대상 3칸 — 이 밖의 칸은 쓰지 않는다
LOG_COL = "실행 로그 및 비고"
STAMP = f"재분석 반영 현행화({NOW})"


def date_display(v: str) -> str:
    d = C.norm_date(v)
    return f"{d[:4]}-{d[4:6]}-{d[6:8]}" if len(d) == 8 else str(v or "").strip()


# ─────────────────────────────────────────────────────────────
# 1) 대장 재집계
# ─────────────────────────────────────────────────────────────
def recount_from_ledger(rows: list[dict]) -> dict[str, dict]:
    """시행일자(YYYYMMDD) → {연관높음, 단순관련, 우대건수, 행수}"""
    agg: dict[str, dict] = defaultdict(lambda: {"연관높음": 0, "단순관련": 0, "우대건수": 0, "행수": 0})
    for r in rows:
        d = C.norm_date(r.get("시행일자", ""))
        if len(d) != 8:
            continue
        a = agg[d]
        a["행수"] += 1
        if r.get("연관도") == "연관높음":
            a["연관높음"] += 1
        elif r.get("연관도") == "단순관련":
            a["단순관련"] += 1
        if str(r.get("우대여부", "")).strip() == "O":
            a["우대건수"] += 1
    return agg


# ─────────────────────────────────────────────────────────────
# 2) 총괄현황표 읽기
# ─────────────────────────────────────────────────────────────
def open_summary_ws():
    import gspread
    from oauth2client.service_account import ServiceAccountCredentials
    creds = ServiceAccountCredentials.from_json_keyfile_dict(
        json.loads(os.environ["GCP_SERVICE_ACCOUNT_JSON"], strict=False),
        ["https://spreadsheets.google.com/feeds", "https://www.googleapis.com/auth/drive"],
    )
    return gspread.authorize(creds).open_by_key(C.sheet_key()).worksheet(SUMMARY_TAB)


def read_summary():
    """(헤더, 전체 값 2차원 목록, 워크시트|None). LOCAL_XLSX 면 로컬 파일에서(ws=None → 쓰기 불가)."""
    lx = os.environ.get("LOCAL_XLSX", "").strip()
    if lx:
        import pandas as pd
        df = pd.read_excel(lx, sheet_name=SUMMARY_TAB, dtype=str).fillna("")
        header = [str(c).strip() for c in df.columns]
        vals = [header] + [[str(v).strip() for v in row] for row in df.values.tolist()]
        print(f"· 총괄현황표 읽기: LOCAL_XLSX {Path(lx).name} · {len(vals) - 1}행")
        return header, vals, None
    ws = open_summary_ws()
    vals = ws.get_all_values()
    header = [str(c).strip() for c in vals[0]] if vals else []
    print(f"· 총괄현황표 읽기: 구글 시트 · {len(vals) - 1}행")
    return header, vals, ws


# ─────────────────────────────────────────────────────────────
# 3) 대조 — 바뀔 행 찾기
# ─────────────────────────────────────────────────────────────
def plan_changes(agg: dict[str, dict], header: list[str], vals: list[list[str]]):
    """(changes, missing, dup_dates). changes 항목:
    {행, 날짜, 로그, 바뀐칸:[(칸, 구, 신)]} — 바뀐 칸만 기록 대상."""
    idx = {h: i for i, h in enumerate(header)}
    date_col = next((c for c in ("시행일자", "수집일자") if c in idx), None)
    need = [c for c in COUNT_COLS + (LOG_COL,) if c not in idx]
    if date_col is None or need:
        print(f"⛔ 총괄현황표 헤더가 예상과 다릅니다. 날짜 칸={date_col}, 없는 칸={need} — 중단.")
        sys.exit(1)

    by_date: dict[str, list[int]] = defaultdict(list)   # YYYYMMDD → [시트 행번호]
    for rn, row in enumerate(vals[1:], start=2):
        d = C.norm_date(row[idx[date_col]] if idx[date_col] < len(row) else "")
        if len(d) == 8:
            by_date[d].append(rn)

    changes, missing, dups = [], [], []
    for d8 in sorted(agg):
        a = agg[d8]
        rns = by_date.get(d8, [])
        if not rns:
            missing.append((date_display(d8), a["행수"], a["연관높음"], a["단순관련"], a["우대건수"]))
            continue
        if len(rns) > 1:
            dups.append((date_display(d8), rns))
            continue
        rn = rns[0]
        row = vals[rn - 1]
        cell = lambda c: str(row[idx[c]]).strip() if idx[c] < len(row) else ""
        diff = [(c, cell(c), a[c]) for c in COUNT_COLS if cell(c) != str(a[c])]
        if diff:
            changes.append({"행": rn, "날짜": date_display(d8), "로그": cell(LOG_COL), "바뀐칸": diff})
    return changes, missing, dups, idx


def write_preview(changes, missing, dups) -> Path:
    import pandas as pd
    out = C.WORK / f"총괄현행화_미리보기_{FILE_NOW}.xlsx"
    rows = [{"시트행": c["행"], "날짜": c["날짜"], "칸": col, "구(총괄)": o, "신(대장 재집계)": n}
            for c in changes for (col, o, n) in c["바뀐칸"]]
    with pd.ExcelWriter(out, engine="openpyxl") as w:
        pd.DataFrame([{"항목": "바뀌는 날짜(행)", "값": len(changes)},
                      {"항목": "바뀌는 칸", "값": sum(len(c["바뀐칸"]) for c in changes)},
                      {"항목": "총괄에 없는 날짜(보고만)", "값": len(missing)},
                      {"항목": "총괄에 중복된 날짜(건너뜀)", "값": len(dups)},
                      {"항목": "도장 문구", "값": STAMP}]).to_excel(w, sheet_name="요약", index=False)
        pd.DataFrame(rows).to_excel(w, sheet_name="바뀌는 칸", index=False)
        pd.DataFrame(missing, columns=["날짜", "대장 행수", "연관높음", "단순관련", "우대건수"]).to_excel(w, sheet_name="누락(새 행 안 만듦)", index=False)
        pd.DataFrame([(d, ", ".join(map(str, r))) for d, r in dups], columns=["날짜", "시트 행번호"]).to_excel(w, sheet_name="중복(건너뜀)", index=False)
    return out


# ─────────────────────────────────────────────────────────────
# 4) 기록 (집계 3칸 중 바뀐 칸 + 로그 도장) — apply 7차와 같은 429 방어
# ─────────────────────────────────────────────────────────────
def do_commit(ws, idx: dict, changes: list[dict], backup: bool) -> tuple[str, list]:
    bk_name = ""
    if backup:
        bk_name = f"백업_{SUMMARY_TAB}_{FILE_NOW}"
        ws.spreadsheet.duplicate_sheet(ws.id, new_sheet_name=bk_name)
        print(f"· 백업 탭 생성: {bk_name}")
    reqs = []
    for c in changes:
        for (col, _o, n) in c["바뀐칸"]:
            reqs.append({"range": f"{col_letter(idx[col] + 1)}{c['행']}", "values": [[n]]})
        log = (c["로그"] + " | " if c["로그"] else "") + STAMP
        reqs.append({"range": f"{col_letter(idx[LOG_COL] + 1)}{c['행']}", "values": [[log]]})
    # ★apply 7차 이식: 분당 쓰기 한도(사용자당 60회/분) — 호출 간 1.1초 + 429 면 65초 쉬고 같은 묶음 재시도
    import time as _t
    total = len(reqs)
    for i in range(0, total, 100):
        chunk = reqs[i:i + 100]
        for attempt in range(6):
            try:
                ws.batch_update(chunk, value_input_option="RAW")
                break
            except Exception as e:
                if "429" in str(e) and attempt < 5:
                    print(f"  ⏳ 구글 시트 분당 쓰기 한도(429) — 65초 쉬었다 이어서 ({i:,}/{total:,}칸 지점)")
                    _t.sleep(65)
                else:
                    raise
        if min(i + 100, total) < total:
            _t.sleep(1.1)
    # 검산: 다시 읽어 숫자 3칸과 도장을 확인
    vals = ws.get_all_values()
    mism = []
    for c in changes:
        row = vals[c["행"] - 1] if c["행"] - 1 < len(vals) else []
        get = lambda col: str(row[idx[col]]).strip() if idx[col] < len(row) else ""
        for (col, _o, n) in c["바뀐칸"]:
            if get(col) != str(n):
                mism.append((c["날짜"], col, n, get(col)))
        if not get(LOG_COL).endswith(STAMP):
            mism.append((c["날짜"], LOG_COL, STAMP, get(LOG_COL)[-30:]))
    return bk_name, mism


# ─────────────────────────────────────────────────────────────
def main():
    ap = argparse.ArgumentParser(description="총괄현황표 집계 3칸을 대장 기준으로 현행화 (기본 미리보기)")
    ap.add_argument("--commit", action="store_true", help="실제로 시트에 쓴다 (없으면 미리보기만)")
    ap.add_argument("--no-backup", action="store_true", help="백업 탭 생략(비권장)")
    ap.add_argument("--local", help="로컬 xlsx(대장+총괄현황표 탭)로 미리보기만")
    args = ap.parse_args()

    C.load_env()
    if args.local:
        os.environ["LOCAL_XLSX"] = args.local
        if args.commit:
            print("⚠️ --local 은 미리보기 전용입니다. --commit 무시."); args.commit = False
    elif not C.require(["GOOGLE_SHEET_URL", "GCP_SERVICE_ACCOUNT_JSON"], "시트 접속"):
        sys.exit(1)

    _, rows = C.read_ledger()
    agg = recount_from_ledger(rows)
    header, vals, ws = read_summary()
    changes, missing, dups, idx = plan_changes(agg, header, vals)

    ncell = sum(len(c["바뀐칸"]) for c in changes)
    print(f"· 대장 날짜 {len(agg)}개 재집계 → 바뀌는 날짜 {len(changes)}행 / {ncell}칸 · 누락 {len(missing)} · 중복 {len(dups)}")
    for c in changes[:6]:
        print(f"   {c['날짜']} (행 {c['행']}): " + ", ".join(f"{col} {o or '빈칸'}→{n}" for col, o, n in c["바뀐칸"]))
    if len(changes) > 6:
        print(f"   … 외 {len(changes) - 6}행 (미리보기 파일 참조)")
    for m in missing[:3]:
        print(f"   - 누락(총괄에 날짜 행 없음 — 새 행 안 만듦): {m[0]} 대장 {m[1]}행")
    for d, rns in dups[:3]:
        print(f"   - 중복(같은 날짜 행 {len(rns)}개 — 건너뜀, 시트에서 정리 필요): {d} 행 {rns}")
    pv = write_preview(changes, missing, dups)
    print(f"· 미리보기 저장: {pv.name}")

    if not changes:
        print("\n✅ 총괄현황표가 이미 대장과 일치합니다. 쓸 것이 없습니다."); return
    if ws is None:
        print("\n※ 로컬 파일 미리보기만 했습니다(시트에 쓰려면 LOCAL_XLSX 없이 실행)."); return
    if not args.commit and len(sys.argv) == 1:
        try:
            ans = input(f"\n위 {len(changes)}행을 총괄현황표에 반영할까요? 반영하려면 '반영' 입력 (그 외·엔터 = 미리보기만): ").strip()
        except EOFError:
            ans = ""
        if ans == "반영":
            args.commit = True
    if not args.commit:
        print("\n※ 미리보기만 했습니다. 실제 반영은 --commit 또는 ▶ 실행 후 '반영' 입력."); return

    bk, mism = do_commit(ws, idx, changes, backup=not args.no_backup)
    print(f"\n✅ 총괄현황표 현행화 완료: {len(changes)}행 / {ncell + len(changes)}칸(도장 포함) · 백업 탭 {bk or '(생략)'} · 검산 불일치 {len(mism)}건")
    for m in mism[:5]:
        print(f"   ⚠️ 검산 불일치 {m[0]} [{m[1]}] 의도={str(m[2])[:20]!r} 실제={str(m[3])[:20]!r}")
    print("· 총 검토건수·모니터링 상태는 건드리지 않았습니다(수집 책갈피 안전).")


if __name__ == "__main__":
    main()
