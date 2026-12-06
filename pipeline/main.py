"""
HRDK LAW-RADAR - main.py (백필 구조판)
--------------------------------------------
🌟 백필(Backfill) 전략:
  법제처 IP 차단으로 며칠 건너뛰어도, 연결되는 날 밀린 날짜를 모두 따라잡습니다.
  - 시작 시 연결 확인 → 안 되면 즉시 종료 (재시도로 시간 낭비 안 함)
  - 마지막 성공일+1 ~ 어제까지 과거→현재 순으로 처리
구조:
  main()           - 1회 초기화(별칭·대장) + 연결확인 + 밀린 날짜 순회
  process_one_day()- 하루치 수집·분석·워크넷·하이브리드·저장·보고
"""

import os
import time
import sys

from config import (
    LAW_API_KEY, WORKNET_API_KEY,
    GCP_SERVICE_ACCOUNT_JSON, GOOGLE_SHEET_URL,
    DB_PATH,
)

from hrdk_law_core.scraper  import get_base_laws, list_law_names, norm_law_name   # ★2026-12-07 (3-6) 이어받기: 목록만 조회·법령명 비교 키
from hrdk_law_core.certs    import get_qnet_certs_text, get_relevant_certs_text, detect_name_change_signal, normalize_cert_string
from hrdk_law_core.worknet  import get_worknet_job_count
from knowledge import QRadarKB  # ★Q-RADAR: core KB + 통합 확장
from hrdk_law_core.backfill import check_law_reachable, pending_dates, mark_done, is_valid_target_date

from brain import run_ai_analysis
from report_maker   import (
    upload_to_google_sheet, create_excel_report, send_webhook_with_file,
    log_run_status, fetch_main_ledger_values,
    export_held_laws_to_sheet, ensure_update_sheet_exists, read_update_instructions,
    mark_update_applied, apply_name_updates_to_ledger, read_all_aliases_for_resolve,
    # ★2026-12-07 (3-6) 이어받기용
    read_progress_rows, append_progress_rows, remove_progress_rows,
    ledger_missing_rows, ledger_rows_for_date, log_day_result,
)


def run_name_updates(kb):
    """
    '자격명칭최신화' 탭의 미적용·발효 지시를 읽어 대장(관련법령 탭)의 종목명을 교체한다.
      · 오직 '명칭 교체'만 (구명칭→신명칭). 자격 폐지/통합이라도 자격은 유효하므로 삭제하지 않음.
      · 교체 후 같은 칸 내 중복은 하나만 남김.
      · SQLite 지식베이스의 종목명도 함께 교체(rename_cert_everywhere)
      · 처리한 지시는 적용여부=완료 로 표시(1회성 실행 보장)
    환경변수 NAME_UPDATE_PREVIEW=1 이면 미리보기만(시트 수정 안 함).
    """
    import os as _os, json as _json, gspread as _gspread
    from oauth2client.service_account import ServiceAccountCredentials as _SAC
    from hrdk_law_core.certs import _normalize_cert as _N
    from hrdk_law_core.certs import register_alias_overrides

    # (A) 분석 변환용: 자격명칭최신화 탭의 모든 발효 별칭(완료 포함)을 core에 주입.
    #     → 이 실행의 새 법령 분석에서 resolve_current_name이 구명칭을 현행명으로 변환.
    try:
        aliases = read_all_aliases_for_resolve()
        if aliases:
            register_alias_overrides(aliases)
            print(f"  🔤 분석 변환용 별칭 {len(aliases)}건 주입")
    except Exception as e:
        print(f"  ⚠️ 별칭 주입 실패: {e}")

    # (B) 대장 소급 수정용: 미적용 + 발효된 명칭변경만
    instrs = read_update_instructions()
    if not instrs:
        return
    preview = _os.environ.get("NAME_UPDATE_PREVIEW", "").strip() in ("1", "true", "True")

    rename_map, row_nums = {}, []
    for row_num, gu, sin in instrs:
        row_nums.append(row_num)
        rename_map[_N(gu)] = sin

    print(f"  🔤 자격명칭최신화: 적용할 명칭변경 {len(instrs)}건"
          + ("  [미리보기]" if preview else ""))

    creds_dict = _json.loads(GCP_SERVICE_ACCOUNT_JSON.strip(), strict=False)
    scope = ["https://spreadsheets.google.com/feeds", "https://www.googleapis.com/auth/drive"]
    creds = _SAC.from_json_keyfile_dict(creds_dict, scope)
    ss = _gspread.authorize(creds).open_by_key(GOOGLE_SHEET_URL)

    n, preview_list = apply_name_updates_to_ledger(
        ss, "국가기술자격 관련법령", "관련 종목", rename_map, preview=preview)
    print(f"    • 관련법령 탭: {n}개 행 변경" + (" (미리보기)" if preview else ""))
    for rn, old, new in preview_list[:8]:
        print(f"        행{rn}: {old[:34]} → {new[:34]}")
    if len(preview_list) > 8:
        print(f"        ... 외 {len(preview_list)-8}행")

    if not preview:
        for row_num, gu, sin in instrs:
            try:
                moved = kb.rename_cert_everywhere(gu, sin)
                if moved:
                    print(f"    • SQLite: {gu} → {sin} ({moved}건)")
            except Exception:
                pass
        mark_update_applied(row_nums)
        print(f"    • 지시 {len(row_nums)}건 '완료' 표시")


# ══════════════════════════════════════════════════════════════════
# ★2026-12-07 (청사진 3-6) 이어받기 — 큰 날을 여러 실행에 나눠 처리
#   배경: 하루치를 '전부 수집 → 전부 분석 → 끝에 한 번 저장'하는 구조라, Actions 상한(150분) 안에 못 끝내는 날은
#         저장 없이 강제 종료되고 다음 실행이 처음부터 다시 돈다(끝나지 않음). 실측 한계 ≈ 360건(건당 약 25초).
#   켜는 법: 환경변수 QRADAR_SOFT_LIMIT_MIN(분). 없으면 이 구역은 전혀 실행되지 않는다 = 종전 동작(되돌리기 스위치).
#     · 그날 법령이 QRADAR_RELAY_MIN_LAWS(기본 100)건 이하 → 종전 경로 그대로
#     · 초과(또는 '처리진행' 탭에 그날 기록이 있음) → QRADAR_RELAY_CHUNK(기본 50)건씩
#         수집 → 분석 → 대장 저장 → 저장 확인(검산) → '처리진행' 탭에 처리한 법령명 기록
#     · 실행 QRADAR_SOFT_LIMIT_MIN 분이 되면 멈추고 총괄현황표에 ⏳ 를 남김 → 다음 실행이 남은 법령부터
#     · 전부 끝나면 대장 기준으로 그날 건수를 세어 🟢 기록 + 엑셀·메일 1회 + '처리진행'의 그날 기록 삭제
#     · AI 최종 실패 법령이 있으면 그날은 🟡, 실패 건만 다음 실행에서 재시도(QRADAR_RELAY_AI_RETRY, 기본 3회)
#   ⚠️ 중간 상태 표기에 '정상 작동'·🟢 를 쓰지 말 것 — read_last_success_date 가 그날을 완료로 오인한다.
# ══════════════════════════════════════════════════════════════════
HANDOFF = "handoff"            # process_one_day 반환값: 이번 실행은 여기까지 — 남은 법령은 다음 실행이 이어받는다
_RUN_T0 = time.time()          # 이 실행(프로세스)이 시작된 시각


def _elapsed_min() -> float:
    return (time.time() - _RUN_T0) / 60.0


def _relay_cfg() -> dict:
    def _int(name, default):
        try:
            return int(str(os.environ.get(name, "")).strip() or default)
        except ValueError:
            return default
    limit = _int("QRADAR_SOFT_LIMIT_MIN", 0)
    return {
        "on": limit > 0,
        "limit_min": limit,
        "min_laws": max(_int("QRADAR_RELAY_MIN_LAWS", 100), 1),
        "chunk": max(_int("QRADAR_RELAY_CHUNK", 50), 1),
        "ai_retry": max(_int("QRADAR_RELAY_AI_RETRY", 3), 0),
    }


def _relay_time_up(cfg: dict) -> bool:
    return bool(cfg.get("on")) and _elapsed_min() >= cfg["limit_min"]


def _relay_purge_stale(first_pending: str) -> None:
    """'처리진행' 탭에서 지나간 날짜의 자동 실행 기록을 지운다(가장 이른 처리 대상일보다 앞선 것 — 다시 쓰일 일이 없음).
    수동 실행 기록은 건드리지 않는다. 실패해도 본 처리에는 영향 없음."""
    if not _relay_cfg()["on"]:
        return
    try:
        n = remove_progress_rows(lambda r: r.get("구분") != "수동" and r.get("시행일자", "") < first_pending)
        if n:
            print(f"  🧹 '처리진행' 탭: 지나간 날짜 기록 {n}행 정리")
    except Exception as e:
        print(f"  ⚠️ '처리진행' 탭 정리 건너뜀(치명 아님): {str(e)[:60]}")


def _relay_route(target_date, kb, qnet_certs_text, run_note, cfg):
    """그날이 '큰 날'(또는 이어받는 중인 날)인지 판단한다.
    반환 None  = 평소 날 → 호출한 쪽(process_one_day)이 종전 경로를 그대로 진행
    반환 그 외 = 구간 처리 결과(True 완료 / False 실패 / HANDOFF 다음 실행이 이어받음)"""
    names = list_law_names(api_key=LAW_API_KEY, target_date=target_date, attempts=2, wait=5)
    try:
        prog_all = read_progress_rows()
    except Exception as e:
        print(f"  ⚠️ '처리진행' 탭 읽기 실패: {str(e)[:60]}")
        prog_all = None
    day_prog = [r for r in (prog_all or []) if r.get("시행일자") == target_date]

    if names is None:
        if day_prog:
            print(f"  ❌ [{target_date}] 이어받는 중인 날짜인데 법령 목록을 받지 못함 — 이번 실행은 건너뛰고 다음 실행이 재시도")
            return False
        return None                      # 평소: 종전 경로가 직접 목록을 다시 받는다(실패 처리도 종전대로)
    if prog_all is None:
        if len(names) > cfg["min_laws"]:
            print(f"  ❌ [{target_date}] 큰 날({len(names)}건)인데 '처리진행' 탭을 읽지 못함 — 이번 실행은 건너뛰고 다음 실행이 재시도")
            return False
        return None
    if len(names) <= cfg["min_laws"] and not day_prog:
        print(f"  ℹ️ [{target_date}] 시행 법령 {len(names)}건 — 기준({cfg['min_laws']}건) 이하라 종전 경로로 처리")
        return None                      # 평소 날 — 종전 경로 그대로
    return _process_big_day(target_date, kb, qnet_certs_text, run_note, names, day_prog, cfg)


def _process_big_day(target_date, kb, qnet_certs_text, run_note, names_all, day_prog, cfg):
    """큰 날 구간 처리: chunk 건씩 '수집 → 분석 → 대장 저장 → 저장 확인 → 처리진행 기록'을 반복한다.
    분석 자체는 process_one_day(구간 모드)가 종전 코드 그대로 수행한다(법령 1건 처리 로직은 한 벌뿐)."""
    from datetime import datetime as _dt, timezone as _tz, timedelta as _td
    _kst = _tz(_td(hours=9))
    kind = "수동" if os.environ.get("MANUAL_DATE", "").strip() else "자동"
    run_stamp = _dt.fromtimestamp(_RUN_T0, _kst).strftime("%m/%d %H:%M")
    total = len(names_all)

    # 1) 지금까지의 처리 기록 → 법령별 최신 결과 / AI실패 횟수 / 몇 번째 실행인지
    latest, fails, runs = {}, {}, set()
    for r in day_prog:
        n = r.get("법령명", "")
        latest[n] = r.get("결과", "")
        if r.get("결과") == "AI실패":
            fails[n] = fails.get(n, 0) + 1
        if r.get("실행"):
            runs.add(r["실행"])
    runs.add(run_stamp)

    # 목록 이상 방어: 기록된 법령의 절반 이상이 오늘 받은 목록에 없으면 목록이 잘못 온 것으로 보고 이번 실행은 보류
    if latest and len(set(latest) & set(names_all)) * 2 < len(latest):
        print(f"  ❌ [{target_date}] 법령 목록 이상(기록 {len(latest)}건 중 {len(set(latest) & set(names_all))}건만 목록에 있음)"
              f" — 이번 실행은 건너뛰고 다음 실행이 재시도")
        return False

    todo_new = [n for n in names_all if n not in latest]
    # AI실패 재시도 대상: 자동 실행은 한도(ai_retry)까지만. 수동 실행은 사람이 직접 요청한 것이므로 한도 없이 다시 시도한다.
    todo_retry = [n for n in names_all if latest.get(n) == "AI실패"
                  and (kind == "수동" or fails.get(n, 0) <= cfg["ai_retry"])]
    todo = todo_new + todo_retry
    print(f"\n🧩 [{target_date}] 큰 날 구간 처리 — 총 {total}건 · 이미 처리 {total - len(todo_new)}건 · 이번 대상 {len(todo)}건"
          f"(새로 {len(todo_new)} / AI실패 재시도 {len(todo_retry)}) · 묶음 {cfg['chunk']}건 · 시간 예산 {cfg['limit_min']}분")

    if not todo:
        if any(latest.get(n) == "AI실패" for n in names_all):
            print("  ℹ️ 남은 것은 재시도 한도까지 실패한 법령뿐 — 추가 처리 없음(그날 상태 🟡 유지)")
            return True
        # 분석은 전부 끝났는데 완료 기록만 못 남긴 경우(완료 단계에서 끊김) → 완료 처리만 다시
        return _finish_big_day(target_date, run_note, total, names_all, latest, True, runs, cfg, fails)

    newly, stop = {}, ""
    size = cfg["chunk"]
    for ci in range(0, len(todo), size):
        if _relay_time_up(cfg):
            stop = "time"
            break
        chunk = todo[ci:ci + size]
        print(f"\n🧩 구간 {ci // size + 1}/{(len(todo) + size - 1) // size} — {len(chunk)}건 수집 (경과 {_elapsed_min():.0f}분)")
        laws = get_base_laws(api_key=LAW_API_KEY, target_date=target_date,
                             only_names={norm_law_name(n) for n in chunk})
        if laws is None:
            stop = "collect"
            break
        got = {str(l.get("법령명", "")) for l in laws}
        ctx = {"cfg": cfg}
        if laws:
            process_one_day(target_date, kb, qnet_certs_text, run_note=run_note, prefetched_laws=laws, _relay=ctx)
        targets = ctx.get("target_laws", [])
        results = ctx.get("all_results", [])

        # 저장 ① 대장(관련 법령만 — 종전과 같은 Upsert 함수). 총괄현황표는 건드리지 않는다.
        if targets:
            upload_to_google_sheet(total, targets, target_date=target_date, write_summary=False)
            missing = ledger_missing_rows(targets)
            if missing is None or missing:
                print(f"  ❌ 대장 저장 확인 실패({'읽기 불가' if missing is None else str(len(missing)) + '건 미확인'})"
                      f" — 이 구간은 '처리됨'으로 적지 않고 멈춤(다음 실행이 이 구간부터 다시)")
                stop = "save"
                break
            for law_info in targets:
                try:
                    kb.upsert_unified(law_info)
                except Exception as e:
                    print(f"  ⚠️ SQLite 저장 실패 ({law_info.get('법령명', '')}): {e}")

        # 저장 ② 처리진행에 적을 내용 준비 — 실제 기록은 대장 저장 확인(①)과 보류목록 반영(③) 뒤 맨 마지막에 한다
        #   (순서가 바뀌면 저장 안 된 법령이 '처리됨'으로 남는다)
        now = _dt.now(_kst).strftime("%Y-%m-%d %H:%M")
        rows = []
        for r in results:
            n = str(r.get("법령명", ""))
            detail = str(r.get("상세 분석결과", ""))
            if "AI 분석 최종 실패" in detail:
                res = "AI실패"
            elif "AI 분석 보류" in detail:
                res = "보류"
            else:
                res = str(r.get("연관도", "") or "해당없음")
            rows.append([target_date, n, res, kind, run_stamp, now])
            newly[n] = res
        # 목록에는 있는데 원문 수집 결과에 없는 법령(드묾: 그사이 목록에서 빠진 경우) — 건너뛰기만 하면 그날이 끝나지 않으므로
        #   '목록없음'으로 적고 보류목록에 남긴다(조용히 버리지 않음).
        for n in chunk:
            if n not in got:
                rows.append([target_date, n, "목록없음", kind, run_stamp, now])
                newly[n] = "목록없음"
                try:
                    kb.add_held_law(law_name=n, enforce_date=target_date, ministry="",
                                    hold_reason="수집 불가 — 목록에는 있었으나 원문 수집 때 목록에서 빠짐(이어받기 구간 처리) · 확인 필요",
                                    law_link=f"https://www.law.go.kr/법령/{n}")
                except Exception as he:
                    print(f"      ⚠️ 보류 로그 기록 실패: {he}")
        # 저장 ③ 보류목록 — '처리됨'으로 적기 전에 반영한다(종전과 같은 함수).
        #   실행 끝에 한 번만 하면, 도중에 강제 종료된 실행의 보류 법령(직제 등)이 보류목록에서 빠진다.
        print("📋 보류목록 시트 반영...")
        export_held_laws_to_sheet(kb)
        if rows:
            append_progress_rows(rows)
        if ctx.get("cut"):
            stop = "time"
            break

    latest.update(newly)
    left = [n for n in names_all if n not in latest]
    if left:
        why = {"time": f"실행 {cfg['limit_min']}분 도달", "collect": "법제처 수집 실패로 중단",
               "save": "시트 저장 확인 실패로 중단"}.get(stop, "중단")
        log = (f"{run_note}이어받기 — 총 {total}건 중 {total - len(left)}건 처리, "
               f"남은 {len(left)}건은 다음 실행이 이어서 처리 ({why})")
        log_run_status("⏳", log, target_date=target_date)
        print(f"\n⏳ [{target_date}] {log}")
        return False if stop in ("collect", "save") else HANDOFF
    if stop in ("collect", "save"):
        print(f"  ❌ [{target_date}] AI실패 재시도 중 {'법제처 수집' if stop == 'collect' else '시트 저장 확인'} 실패 — 다음 실행이 재시도")
        return False
    for n, res in newly.items():
        if res == "AI실패":
            fails[n] = fails.get(n, 0) + 1
    return _finish_big_day(target_date, run_note, total, names_all, latest, bool(todo_new), runs, cfg, fails)


def _finish_big_day(target_date, run_note, total, names_all, latest, send_report, runs, cfg, fails):
    """큰 날 완료 처리: 그날 대장 행을 다시 세어 총괄현황표에 기록 → 엑셀·메일 → '처리진행'의 그날 기록 삭제.
    send_report: 이번 실행에서 새 법령을 처리해 완료에 이른 경우 True. AI실패 재시도만 한 실행은 🟢 가 됐을 때만 보고한다."""
    ai_failed = [n for n in names_all if latest.get(n) == "AI실패"]
    day_rows = ledger_rows_for_date(target_date)
    if day_rows is None:
        log_run_status("⏳", f"{run_note}이어받기 — 분석은 끝났고 완료 집계만 남음(대장 읽기 실패) — 다음 실행이 마무리",
                       target_date=target_date)
        return HANDOFF
    rel = [r for r in day_rows if str(r.get("연관도", "")).strip() in ("연관높음", "단순관련")]
    high = sum(1 for r in rel if str(r.get("연관도", "")).strip() == "연관높음")
    simple = len(rel) - high
    pref = sum(1 for r in rel if str(r.get("우대여부", "")).strip() == "O")
    if ai_failed:
        symbol, counts = "🟡", None      # 건수는 성공(🟢)일 때만 — 종전 원칙 그대로
        shown = ", ".join(ai_failed[:3]) + (f" 외 {len(ai_failed) - 3}건" if len(ai_failed) > 3 else "")
        more = any(fails.get(n, 0) <= cfg["ai_retry"] for n in ai_failed)     # 자동 재시도가 아직 남았는가
        tail = ("실패 건만 다음 실행에서 재시도." if more
                else f"재시도 한도({cfg['ai_retry']}회)까지 실패 — 분석되지 않음, 확인 필요.")
        log = (f"{run_note}총 {total}건 중 {len(rel)}건 매칭. AI실패 {len(ai_failed)}건({shown}) — {tail}"
               f" (큰 날 구간 처리 · 실행 {len(runs)}회째)")
    else:
        symbol, counts = "🟢", [total, high, simple, pref]
        log = f"{run_note}총 {total}건 중 {len(rel)}건 매칭. AI실패 0건. (큰 날 구간 처리 · 실행 {len(runs)}회로 완료)"
    log_day_result(target_date, counts, symbol, log)
    print(f"\n{'✅' if symbol == '🟢' else '🟡'} [{target_date}] 큰 날 처리 {'완료' if symbol == '🟢' else '1차 완료(일부 AI 실패)'} — {log}")

    if send_report or symbol == "🟢":
        print("📊 엑셀 보고서 생성...")
        excel_filename = create_excel_report(rel, target_date=target_date, total_len=total)
        print("🚀 웹훅 전송...")
        send_webhook_with_file(excel_filename, total, high, simple, preferred=pref, target_date=target_date)
    if symbol == "🟢":
        try:
            remove_progress_rows(lambda r: r.get("시행일자") == target_date)
        except Exception as e:
            print(f"  ⚠️ '처리진행' 탭 정리 실패(치명 아님 — 다음 실행이 정리): {str(e)[:60]}")
    return True


def process_one_day(target_date: str, kb, qnet_certs_text: str, run_note: str = "",
                    prefetched_laws: list | None = None, _relay: dict | None = None) -> bool:
    """하루치 수집·분석·저장·보고. 반환: 성공 여부(수집 실패 시 False).
    run_note: 수동 실행 시 로그에 붙일 접두어 (예: '[수동 6/17 실행] ').
    prefetched_laws: 미리 스크랩해둔 법령 리스트. 주어지면 법제처를 재호출하지 않고
                     이것으로 분석함 (스크랩/분석 분리 모드). None이면 직접 수집."""
    print(f"\n{'='*50}\n📅 [{target_date}] 처리 시작\n{'='*50}")

    # 종목 명단 기준 연도 = 이 법령의 시행일자 연도 (B안). 연도별 csv 자동 선택에 사용.
    _cert_year = None
    _digits = "".join(ch for ch in str(target_date or "") if ch.isdigit())
    if len(_digits) >= 4:
        _cert_year = int(_digits[:4])

    # ── ★2026-12-07 (3-6) 이어받기: 큰 날(또는 이어받는 중인 날)만 구간 처리 경로로 보낸다 ──
    #    QRADAR_SOFT_LIMIT_MIN 이 없으면(로컬·되돌림) 이 블록은 아무 일도 하지 않는다 → 종전과 완전히 같다.
    if prefetched_laws is None and _relay is None:
        _cfg = _relay_cfg()
        if _cfg["on"]:
            _routed = _relay_route(target_date, kb, qnet_certs_text, run_note, _cfg)
            if _routed is not None:
                return _routed

    if prefetched_laws is not None:
        laws = prefetched_laws
        print(f"  📂 [{target_date}] 저장된 스크랩 사용 ({len(laws)}건) — 법제처 재호출 안 함")
    else:
        laws = get_base_laws(api_key=LAW_API_KEY, target_date=target_date)

    if laws is None:
        print(f"  ❌ [{target_date}] 법제처 수집 실패 (다음 기회에 재시도)")
        return False

    if not laws:
        print(f"  ℹ️ [{target_date}] 시행 법령 없음 (0건)")
        upload_to_google_sheet(
            total_len=0, target_laws=[], target_date=target_date,
            status="🟢 정상 작동 (공포 법령 없음)",
            log=f"{run_note}새로 시행되는 국가 법령이 없습니다.",
        )
        return True

    target_laws, failed_queue, all_results = [], [], []

    print(f"\n🏎️  총 {len(laws)}건 분석 시작...")
    for idx, law in enumerate(laws):
        # ★(3-6) 구간 모드에서 시간 예산이 다 되면 여기서 멈춘다 — 남은 법령은 기록되지 않으므로 다음 실행이 이어받는다
        if _relay is not None and _relay_time_up(_relay["cfg"]):
            _relay["cut"] = True
            print(f"  ⏳ 실행 {_relay['cfg']['limit_min']}분 도달 — 이 구간의 남은 {len(laws) - idx}건은 다음 실행으로 넘김")
            break
        print(f"  [{idx+1}/{len(laws)}] 🔍 {law['법령명']}")
        t0 = time.time()

        if law.get("스킵여부"):
            hold_reason = law.get("스킵사유", "조직/직제 관련")
            print(f"    ⏩ [보류: {hold_reason}]")
            try:
                kb.add_held_law(
                    law_name=law["법령명"], enforce_date=law.get("시행일자", ""),
                    ministry=law.get("소관부처", ""), hold_reason=hold_reason,
                    law_link=law.get("링크", ""),
                )
            except Exception as he:
                print(f"      ⚠️ 보류 로그 기록 실패: {he}")
            all_results.append({
                "시행일자": law["시행일자"], "법령명": law["법령명"],
                "상세 분석결과": f"AI 분석 보류 ({hold_reason})",
                "연관도": "해당없음", "검토필요": "X",
                "조문별 다이렉트 링크": law["링크"],
            })
            continue

        success, is_related, law_info = run_ai_analysis(law, get_relevant_certs_text(law.get("원본", ""), year=_cert_year))
        elapsed = time.time() - t0

        # 🌟 [B 알림] 자격 명칭 변경 의심 감지
        if detect_name_change_signal(law.get("법령명", ""), law.get("원본", "")):
            print(f"    🔔 [명칭변경 의심] '{law['법령명']}' — 변천사 업데이트 검토 필요")
            try:
                kb.add_held_law(
                    law_name=law["법령명"], enforce_date=law.get("시행일자", ""),
                    ministry=law.get("소관부처", ""),
                    hold_reason="⚠️ 자격명칭 변경 의심 — 변천사 자료 업데이트 검토 필요",
                    law_link=law.get("링크", ""),
                )
            except Exception:
                pass

        if success:
            # 종목 사전 정규화: AI 종목을 541종목 사전의 정식명만 남김(범주형/오타 제외)
            if is_related != "해당없음":
                _std, _dropped = normalize_cert_string(law_info.get("관련 종목", ""), year=_cert_year)
                law_info["관련 종목"] = _std
                if _dropped:
                    _note = f"사전에 없어 제외된 종목 표현: {', '.join(_dropped)}"
                    law_info["검토사유"] = (str(law_info.get("검토사유", "")).strip() + " / " + _note).strip(" /")
                    law_info["검토필요"] = "O"
            if is_related != "해당없음":
                # ★통합 설계: 워크넷·하이브리드는 우대법령(우대여부=O)에만 — 구인건수가 의미 있는 대상
                if str(law_info.get("우대여부", "")).strip() == "O":
                    print(f"    📞 워크넷 수요 조회 중... ({law_info.get('관련 종목')})")
                    job_demand = get_worknet_job_count(law_info.get("관련 종목", ""), api_key=WORKNET_API_KEY)
                    law_info["워크넷 실시간 구인건수"] = job_demand
                    # ★직능연 결별(2026-07-06): 하이브리드 검증 은퇴 — 1,719행 실측 개입 0건.
                    #   기준선은 자체 축적 통합 대장으로 세대교체 (Phase 2 MCP 지식베이스).
                else:
                    job_demand = ""
                    law_info["워크넷 실시간 구인건수"] = ""
                target_laws.append(law_info)
                print(f"    ✅ 관련 법령 ({elapsed:.1f}초) [구인:{job_demand}]")
            else:
                law_info["워크넷 실시간 구인건수"] = "-"
                print(f"    ❌ 해당없음 ({elapsed:.1f}초)")
            all_results.append(law_info)
        else:
            law["error_msg"] = law_info.get("error", "알 수 없음")
            failed_queue.append(law)
            print(f"    ⏩ [분석 실패: {law['error_msg']}] ({elapsed:.1f}초)")

    # 패자부활전
    if _relay is not None and _relay.get("cut"):
        failed_queue = []   # ★(3-6) 시간 예산이 다 됐으면 패자부활전도 다음 실행으로 — 기록되지 않으므로 다음 실행이 다시 분석한다
    if failed_queue:
        print(f"\n🚑 패자부활전 {len(failed_queue)}건... (20초 대기)")
        time.sleep(20)
        for law in failed_queue:
            if _relay is not None and _relay_time_up(_relay["cfg"]):   # ★(3-6) 재시도 도중 시간 예산 도달
                _relay["cut"] = True
                print("  ⏳ 시간 예산 도달 — 남은 재시도는 다음 실행으로 넘김")
                break
            print(f"  [재시도] {law['법령명']}... ", end="", flush=True)
            success, is_related, law_info = run_ai_analysis(law, get_relevant_certs_text(law.get("원본", ""), year=_cert_year), attempt_count=3)
            if success:
                if is_related != "해당없음":
                    _std, _dropped = normalize_cert_string(law_info.get("관련 종목", ""), year=_cert_year)
                    law_info["관련 종목"] = _std
                    if _dropped:
                        _note = f"사전에 없어 제외된 종목 표현: {', '.join(_dropped)}"
                        law_info["검토사유"] = (str(law_info.get("검토사유", "")).strip() + " / " + _note).strip(" /")
                        law_info["검토필요"] = "O"
                    if str(law_info.get("우대여부", "")).strip() == "O":
                        job_demand = get_worknet_job_count(law_info.get("관련 종목", ""), api_key=WORKNET_API_KEY)
                        law_info["워크넷 실시간 구인건수"] = job_demand
                    else:
                        job_demand = ""
                        law_info["워크넷 실시간 구인건수"] = ""
                    target_laws.append(law_info)
                    print(f"✅ (구인:{job_demand})")
                else:
                    law_info["워크넷 실시간 구인건수"] = "-"
                    print("❌ (해당없음)")
                all_results.append(law_info)
            else:
                final_err = law.get("error_msg", "Gemini 크레딧 소진")
                print(f"💀 [최종 실패] {final_err}")
                all_results.append({
                    "시행일자": law["시행일자"], "법령명": law["법령명"],
                    "상세 분석결과": f"AI 분석 최종 실패 (사유: {final_err})",
                    "연관도": "해당없음", "검토필요": "O", "워크넷 실시간 구인건수": "-",
                })

    if _relay is not None:
        # ★(3-6) 구간 모드: 여기까지의 분석 결과만 돌려준다. 저장·보고(대장·총괄현황표·엑셀·메일)는
        #   호출한 쪽(_process_big_day)이 맡는다 — 아래 종전 마무리는 실행하지 않는다.
        _relay["target_laws"] = target_laws
        _relay["all_results"] = all_results
        return True

    # 구글 시트 & 보고서 — ★시트 먼저(MST_ID 발급) → 그다음 SQLite (ID 없는 upsert가 서로 덮어쓰는 버그 방지)
    print("\n📝 구글 시트 적재...")
    ai_fail_count = sum(1 for r in all_results if "AI 분석 최종 실패" in str(r.get("상세 분석결과", "")))
    status_text = "🟡 부분 지연/실패" if ai_fail_count > 0 else "🟢 정상 작동"
    log_text = f"{run_note}총 {len(laws)}건 중 {len(target_laws)}건 매칭. AI실패 {ai_fail_count}건."
    upload_to_google_sheet(len(laws), target_laws, target_date=target_date, status=status_text, log=log_text)

    # SQLite 저장 (upload가 각 law_info에 MST_ID를 부여한 뒤라 안전)
    if target_laws:
        print(f"💾 SQLite 누적 저장... ({len(target_laws)}건)")
        for law_info in target_laws:
            try:
                kb.upsert_unified(law_info)  # ★새 칸 6개까지 SQLite에
            except Exception as e:
                print(f"  ⚠️ SQLite 저장 실패 ({law_info.get('법령명', '')}): {e}")

    print("📊 엑셀 보고서 생성...")
    excel_filename = create_excel_report(target_laws, target_date=target_date, total_len=len(laws))
    print("🚀 웹훅 전송...")
    _high = sum(1 for r in target_laws if r.get("연관도") == "연관높음")
    _simple = sum(1 for r in target_laws if r.get("연관도") == "단순관련")
    _pref = sum(1 for r in target_laws if str(r.get("우대여부", "")).strip() == "O")
    send_webhook_with_file(excel_filename, len(laws), _high, _simple, preferred=_pref)

    print("📋 보류목록 시트 반영...")
    export_held_laws_to_sheet(kb)
    return True


def main():
    print("🚀 [HRDK Q-RADAR] 시작\n" + "=" * 50)
    start_time = time.time()

    # ── ★조기 퇴근 게이트(2026-07-07): 무작동 슬롯의 헛부팅 제거 ──────────
    #    하루 48슬롯 설계상, 그날 목표(실행일-1)가 이미 🟢이면 나머지 ~47회는
    #    지식베이스 재구축(대장 1,719행 리드) 전에 총괄현황표 한 줄만 읽고 퇴근.
    #    · MANUAL_DATE 실행은 게이트 통과(특정일 강제 처리 목적)
    #    · 자격명칭최신화 등 부가작업은 '그날의 성공 런' 1회 수행으로 충분
    if not os.environ.get("MANUAL_DATE", "").strip():
        try:
            from datetime import datetime as _dt, timezone as _tz, timedelta as _td
            from hrdk_law_core.sheets import read_last_success_date as _rlsd
            _tgt = (_dt.now(_tz(_td(hours=9))) - _td(days=1)).strftime("%Y%m%d")
            _ok = _rlsd(GCP_SERVICE_ACCOUNT_JSON, GOOGLE_SHEET_URL)
            if _ok and _ok >= _tgt:
                print(f"ℹ️ {_tgt}까지 이미 처리 완료(마지막 성공일 {_ok}) — 조기 종료(무작동 슬롯).")
                sys.exit(0)
        except Exception as _e:
            print(f"  ⚠️ 조기 게이트 확인 불가({str(_e)[:40]}) — 정상 부팅으로 진행")

    kb = QRadarKB(DB_PATH)
    print(f"📚 지식베이스 로드 완료 ({DB_PATH})")

    # ── ★[Q-RADAR] 시트 → SQLite 재구축 (시트=원본, db=검색 사본) ──
    #    GitHub Actions는 실행마다 초기화되므로, 영속하는 시트에서 daily_analysis를
    #    매번 다시 지어 누적을 지킨다. (aitestbed VM 이전 후엔 '보험' 역할)
    try:
        _vals = fetch_main_ledger_values()
        _n = kb.rebuild_daily_from_sheet_values(_vals)
        print(f"🔁 지식베이스 재구축: 통합 대장 {_n}행 적재")
    except Exception as e:
        print(f"  ⚠️ 지식베이스 재구축 실패(치명 아님): {e}")

    # ── [매 실행] 자격명칭최신화: 자격 명칭변경을 대장에 반영 ────────
    #    · '자격명칭최신화' 탭의 미적용 + 발효(변경시점 지남) 지시만 처리
    #    · 명칭 교체만(구명칭→신명칭). 폐지/통합이어도 자격은 유효하므로 삭제하지 않음
    #    · 교체 후 같은 칸 내 중복 제거. 처리한 지시는 적용여부=완료 표시(1회성)
    ensure_update_sheet_exists()
    try:
        run_name_updates(kb)
    except Exception as e:
        print(f"  ⚠️ 자격명칭최신화 처리 실패: {e}")

    # ── [수동 실행 모드] 특정 일자만 처리 (연결 확인보다 먼저 — 대상 날짜를 알아야 함) ──
    manual_date = os.environ.get("MANUAL_DATE", "").strip()
    if manual_date:
        from datetime import datetime, timezone, timedelta
        run_day = datetime.now(timezone(timedelta(hours=9))).strftime("%Y-%m-%d")
        if not is_valid_target_date(manual_date):
            print(f"❌ 잘못된 날짜: '{manual_date}'. YYYYMMDD 형식의 과거(또는 오늘) 날짜여야 합니다.")
            sys.exit(1)
        print(f"🔧 [수동 실행] {manual_date} 한 날짜만 처리합니다. (자동 백필 상태는 변경하지 않음)")
        # 수동 실행도 연결 확인 — 실패 시 시트를 건드리지 않고 종료(기존 🟢 숫자 0 덮어쓰기 방지)
        if not check_law_reachable(LAW_API_KEY):
            print(f"❌ [수동 실행] 법제처 연결 불가. {manual_date} 처리 실패.")
            print("   → 연결되는 날 다시 실행하세요. 기존 분석 결과는 보존됩니다.")
            # ★상태는 항상 기록, 숫자는 불가침 — 실패도 역사에 남긴다
            log_run_status("🔴", "[수동] 법제처 연결 불가", target_date=manual_date)
            sys.exit(1)
        qnet_certs_text = get_qnet_certs_text()
        ok = process_one_day(manual_date, kb, qnet_certs_text, run_note="[수동 실행] ")
        if ok == HANDOFF:   # ★(3-6) 큰 날짜를 시간 예산까지 처리하고 멈춘 경우 — 실패가 아님
            print(f"\n⏳ [수동 실행] {manual_date} — 시간 예산까지 처리하고 멈췄습니다."
                  f" 같은 날짜로 수동 실행을 한 번 더 누르면 남은 법령부터 이어서 처리합니다.")
            return
        # ⚠️ mark_done 호출하지 않음 — 수동 실행이 자동 백필을 꼬이게 하면 안 됨
        print(f"\n🎉 [수동 실행 종료] {manual_date} 처리 {'성공' if ok else '실패'}")
        if not ok:
            sys.exit(1)
        return

    # ── 1. 오늘이 '되는 날'인지 확인 (자동 실행) ──────────
    # ★새도우 관측 반영(2026-07-05): 단발 프로브 통과율 실측 ~3.7% → 20초 간격 3회 재시도로 보강.
    import time as _probe_time
    _reachable = False
    for _probe_i in range(3):
        if check_law_reachable(LAW_API_KEY):
            _reachable = True
            break
        if _probe_i < 2:
            print(f"  ⏳ 법제처 프로브 실패 ({_probe_i + 1}/3) — 20초 후 재시도")
            _probe_time.sleep(20)
    if not _reachable:
        print("❌ 법제처 연결 불가 (3회 프로브 전부 차단). 재시도 없이 종료합니다.")
        print("   → 밀린 날짜는 연결되는 다음 날 자동으로 따라잡습니다.")
        from datetime import datetime, timezone, timedelta
        # 처리하려던 시행일자(=어제). 자동 실행은 '실행일 −1'.
        target_efyd = (datetime.now(timezone(timedelta(hours=9))) - timedelta(days=1)).strftime("%Y%m%d")
        # ★교훈의 코드화: 건수(숫자)는 절대 안 건드리되, 상태(🔴)는 반드시 기록.
        #    → 실패가 침묵 속에 사라져 '차단이 줄었다' 착시를 만들던 문제의 종결.
        #    → 이 🔴 기록이 곧 aitestbed(국내 IP) 통과율 비교 실험의 대조군 데이터가 됨.
        try:
            from hrdk_law_core.sheets import read_last_success_date
            last_ok = read_last_success_date(GCP_SERVICE_ACCOUNT_JSON, GOOGLE_SHEET_URL)
            if last_ok and last_ok >= target_efyd:
                # ★새도우 종료 방침(2026-07-05): 당일 목표가 이미 🟢이면 차단 계측 🔴를 남기지
                #   않고 조용히 종료. (차단율 실측치는 성공 시 "(N회 차단 후 통과)"로 압축 보존)
                print(f"ℹ️ {target_efyd}는 이미 처리 완료(마지막 성공일 {last_ok}). 기록 없이 종료.")
                sys.exit(0)
        except Exception as e:
            print(f"ℹ️ 마지막 성공일 확인 불가({str(e)[:40]}).")
        log_run_status("🔴", "법제처 연결 불가(자동)", target_date=target_efyd)
        print("   → 밀린 날짜는 연결되는 다음 날 자동으로 따라잡습니다. (상태만 기록, 건수 불변)")
        sys.exit(0)
    print("✅ 법제처 연결 확인됨. 처리 시작.")

    # ── 2. 밀린 날짜 계산 ─────────────────────────────────
    # SQLite는 GitHub Actions에서 휘발되므로, 영구 저장소인 구글시트(총괄현황표)에서
    # 마지막 성공일을 읽어 이미 처리한 날짜를 다시 분석하지 않도록 함.
    last_ok = ""
    try:
        from hrdk_law_core.sheets import read_last_success_date
        last_ok = read_last_success_date(GCP_SERVICE_ACCOUNT_JSON, GOOGLE_SHEET_URL)
        if last_ok:
            print(f"📌 시트 기준 마지막 성공일: {last_ok}")
    except Exception as e:
        print(f"  ⚠️ 시트에서 마지막 성공일 읽기 실패(무시하고 진행): {e}")
    dates = pending_dates(kb, last_success_override=last_ok or None)
    if not dates:
        print("ℹ️ 처리할 밀린 날짜가 없습니다 (이미 최신).")
        return
    print(f"📋 처리 대상 {len(dates)}일: {dates[0]} ~ {dates[-1]}")
    if len(dates) > 10:
        print(f"   ⚠️ 밀린 날짜 {len(dates)}일. 순서대로 모두 처리합니다.")
    _relay_purge_stale(dates[0])   # ★(3-6) '처리진행' 탭의 지나간 날짜 기록 정리(이어받기가 꺼져 있으면 아무 일도 안 함)

    # ── 3. 종목 텍스트는 1회만 로드 후 재사용 ─────────────
    qnet_certs_text = get_qnet_certs_text()

    # ── 4. 과거→현재 순으로 따라잡기 ──────────────────────
    done, failed = 0, 0
    for d in dates:
        try:
            _res = process_one_day(d, kb, qnet_certs_text)
            if _res == HANDOFF:   # ★(3-6) 큰 날을 시간 예산까지 처리하고 멈춤 — 실패가 아니라 '다음 실행이 이어받음'
                print(f"  ⏳ [{d}] 이어받기 — 남은 법령은 다음 실행이 이어서 처리합니다. (뒤 날짜는 그다음에)")
                break
            if _res:
                mark_done(kb, d)
                done += 1
                if _relay_time_up(_relay_cfg()):   # ★(3-6) 시간 예산이 다 됐으면 다음 날짜는 다음 실행에
                    print("  ⏳ 실행 시간 예산 도달 — 남은 날짜는 다음 실행에서 처리합니다.")
                    break
            else:
                failed += 1
                print(f"  ⏸️ [{d}] 수집 실패로 백필 중단. 다음 실행에서 이어서 처리합니다.")
                break
        except Exception as e:
            print(f"  💥 [{d}] 처리 중 오류: {e}")
            failed += 1
            break

    elapsed_total = time.time() - start_time
    print(f"\n🎉 [종료] 완료 {done}일 / 실패 {failed}일 (소요: {elapsed_total/60:.1f}분)")
    if failed and not done:
        sys.exit(1)


def scrape_only():
    """[스크랩 모드] 법제처에서 밀린 날짜를 수집해 디스크에 JSON 저장만 한다.
    AI 분석은 하지 않음. 00~06시에 자주 돌려 '한 번 받으면 안 사라지게' 함."""
    from hrdk_law_core.scrape_store import is_scraped, save_scraped
    print("🛰️ [스크랩 모드] 법제처 수집 → 디스크 저장\n" + "=" * 50)

    kb = QRadarKB(DB_PATH)

    # 분석 대기 중인 날짜 = 백필 대상 (연결 확인보다 먼저 — 실패 시 어느 날짜에 🔴 찍을지 알아야 함)
    dates = pending_dates(kb)

    # 연결 확인 (막혔으면 상태만 기록 후 종료 — 다음 스케줄에 재시도)
    if not check_law_reachable(LAW_API_KEY):
        print("❌ 법제처 연결 불가 (IP 차단일 추정). 다음 스케줄에 재시도.")
        if dates:
            log_run_status("🔴", "법제처 연결 불가(스크랩)", target_date=dates[0])
        sys.exit(0)  # 실패가 아니라 '아직 안 됨' — exit 0
    print("✅ 법제처 연결 확인됨.")
    if not dates:
        print("ℹ️ 스크랩할 밀린 날짜가 없습니다.")
        return

    print(f"📋 스크랩 대상 {len(dates)}일: {dates[0]} ~ {dates[-1]}")
    scraped, skipped, failed = 0, 0, 0
    for d in dates:
        if is_scraped(d):
            print(f"  ⏭️ [{d}] 이미 스크랩됨 (건너뜀)")
            skipped += 1
            continue
        laws = get_base_laws(api_key=LAW_API_KEY, target_date=d)
        if laws is None:
            print(f"  ❌ [{d}] 수집 실패 — 다음 스케줄에 재시도")
            failed += 1
            break  # 연결이 끊긴 것일 수 있으니 중단
        save_scraped(d, laws)
        print(f"  💾 [{d}] 스크랩 저장 완료 ({len(laws)}건)")
        scraped += 1

    print(f"\n🎉 [스크랩 종료] 신규 {scraped}일 / 기존 {skipped}일 / 실패 {failed}일")


def analyze_only():
    """[분석 모드] 디스크에 저장된 스크랩을 읽어 AI 분석·저장. 법제처 재호출 없음.
    06시 이후 1회 실행. 제미나이 재시도 로직(llm_client)이 일시 장애를 흡수함."""
    from hrdk_law_core.scrape_store import load_scraped, is_scraped
    print("🧠 [분석 모드] 저장된 스크랩 → AI 분석\n" + "=" * 50)

    kb = QRadarKB(DB_PATH)
    print(f"📚 지식베이스 로드 완료 ({DB_PATH})")

    # ★[Q-RADAR] 시트 → SQLite 재구축 (main()과 동일 — 분석 모드가 실질 메인)
    try:
        _vals = fetch_main_ledger_values()
        _n = kb.rebuild_daily_from_sheet_values(_vals)
        print(f"🔁 지식베이스 재구축: 통합 대장 {_n}행 적재")
    except Exception as e:
        print(f"  ⚠️ 지식베이스 재구축 실패(치명 아님): {e}")

    # 1회 초기화 (자격명칭최신화·대장) — 분석 모드에서도 필요
    ensure_update_sheet_exists()
    try:
        run_name_updates(kb)
    except Exception as e:
        print(f"  ⚠️ 자격명칭최신화 처리 실패: {e}")
    # 분석할 날짜 = 백필 대상 중 '스크랩이 저장된' 날짜만
    dates = pending_dates(kb)
    if not dates:
        print("ℹ️ 분석할 밀린 날짜가 없습니다.")
        return

    qnet_certs_text = get_qnet_certs_text()
    done, failed, no_data = 0, 0, 0
    for d in dates:
        laws = load_scraped(d)
        if laws is None:
            print(f"  ⏳ [{d}] 스크랩 데이터 없음 — 아직 수집 안 됨 (백필 미완료, 중단)")
            no_data += 1
            break  # 순서대로 처리해야 하므로, 스크랩 안 된 날에서 멈춤
        try:
            if process_one_day(d, kb, qnet_certs_text, prefetched_laws=laws):
                mark_done(kb, d)
                done += 1
            else:
                failed += 1
                print(f"  ⏸️ [{d}] 분석 실패. 다음 실행에서 재시도.")
                break
        except Exception as e:
            print(f"  💥 [{d}] 분석 중 오류: {e}")
            failed += 1
            break

    print(f"\n🎉 [분석 종료] 완료 {done}일 / 실패 {failed}일 / 미수집 {no_data}일")


if __name__ == "__main__":
    run_mode = os.environ.get("RUN_MODE", "").strip().lower()
    if run_mode == "scrape":
        scrape_only()
    elif run_mode == "analyze":
        analyze_only()
    else:
        # 기본: 기존 통합 동작 (수집+분석 한 번에) — 수동 실행·호환용
        main()
