# -*- coding: utf-8 -*-
"""
batch_runner.py
6개 스크리닝 앱 + 시총상위 500 퀀트 모멘텀(TOP100)을 순차 실행하여
하나의 YYYY-MM-DD_Screening.xlsx 파일(Guide + 7개 시트)로 통합 저장하는
오케스트레이터 배치 스크립트 (cron 평일 20:05 KST 및 웹 UI 수동 실행 공용)
"""

import argparse
import json
import os
import subprocess
import sys
import tempfile
import time
from pathlib import Path
from typing import Dict, List, Optional, Tuple
import pandas as pd

from krx_calendar import (
    get_latest_expected_trading_day,
    get_now_kst,
    is_krx_trading_day,
)
from excel_builder import SCREENING_SHEETS, SHEET_ORDER, UNIVERSE_SHEETS, build_screening_excel
from top100_screener import run_top100_and_universes

BASE_DIR = Path(__file__).resolve().parent
TEMPLATE_PATH = BASE_DIR / "templates" / "YYYY-MM-DD_Screening.xlsx"
OUTPUT_DIR = BASE_DIR / "output"
LOCK_FILE = OUTPUT_DIR / ".batch_running.lock"
WORKER_SCRIPT = BASE_DIR / "worker_adapter.py"

# 6개 외부 스크리닝 앱 매핑 (시트명, 서버 폴더명, 로컬 폴더명, 한글 설명, 타임아웃 초)
SCREENING_JOBS = [
    {
        "sheet": "CupWithHandle",
        "server_folder": "21_CupWithHandle2",
        "local_folder": "21 CupWithHandle2",
        "label": "컵앤핸들 (21 CupWithHandle2)",
        "guide_desc": "KOSPI/KOSDAQ 시총 상위 200 · 5,000억 이상 · RS≥85 · Stage2",
        "timeout": 420,
    },
    {
        "sheet": "MarkMinnervini",
        "server_folder": "25_MarkMinerviniMTT2",
        "local_folder": "25 MarkMinerviniMTT2",
        "label": "마크 미너비니 MTT/VCP (25 MarkMinerviniMTT2)",
        "guide_desc": "KOSPI/KOSDAQ 시총 상위 200 · 5,000억 이상 · RS≥85 · VCP",
        "timeout": 420,
    },
    {
        "sheet": "JustDrawtheLine",
        "server_folder": "22_JustDrawtheLine",
        "local_folder": "22 JustDrawtheLine",
        "label": "추세선 돌파 (22 JustDrawtheLine)",
        "guide_desc": "KOSPI/KOSDAQ 시총 상위 200 · 5,000억 이상 · RS≥85 · 45일 추세선",
        "timeout": 420,
    },
    {
        "sheet": "MajorsNetBuy",
        "server_folder": "27_MajorsNetBuy",
        "local_folder": "27 MajorsNetBuy",
        "label": "메이저 수급 집중 (27 MajorsNetBuy)",
        "guide_desc": "전체 · 코스피200/코스닥150 · 5,000억 이상 · 외국인(N=5, ABIM≥0.5%, Z≥1.5)",
        "timeout": 300,
    },
    {
        "sheet": "PullBack",
        "server_folder": "28_TradingStrategy",
        "local_folder": "28 TradingStrategy",
        "label": "눌림목 전략 (28 TradingStrategy)",
        "guide_desc": "전체 · 코스피200/코스닥150 · 5,000억 이상 · 관망/대기 제외(강력매수·매수)",
        "timeout": 420,
    },
    {
        "sheet": "MultiIndicatorEnsemble",
        "server_folder": "29_MultiIndicatorEnsemble",
        "local_folder": "29 MultiIndicatorEnsemble",
        "label": "다중 지표 앙상블 (29 MultiIndicatorEnsemble)",
        "guide_desc": "전체 · 코스피200/코스닥150 · 5,000억 이상",
        "timeout": 420,
    },
]

# 7번째 내장 모듈: 시총상위 500 퀀트 모멘텀 (99 InvestingwithAI 09번 배치 이식)
TOP100_JOB = {
    "sheet": "TOP100",
    "label": "시총상위500 퀀트 모멘텀",
    "guide_desc": "KOSPI/KOSDAQ 시총 상위 500 · EOD 7대 게이트 · 100점 모멘텀 스코어",
}

ALL_JOBS = SCREENING_JOBS + [TOP100_JOB]


def resolve_apps_root() -> Path:
    """서버(/home/ubuntu/apps) 또는 로컬(d:/AI Investing) 앱 루트 자동 탐지"""
    env_root = os.environ.get("SCREENING_APPS_ROOT")
    if env_root and Path(env_root).exists():
        return Path(env_root)

    server_root = Path("/home/ubuntu/apps")
    if server_root.exists():
        return server_root

    # 로컬: d:\AI Investing\50_ScreeningHub -> d:\AI Investing
    for parent in BASE_DIR.parents:
        if (parent / "21 CupWithHandle2").exists() or (parent / "21_CupWithHandle2").exists():
            return parent
    return BASE_DIR.parent


def resolve_app_dir(apps_root: Path, job: dict) -> Optional[Path]:
    for key in ("server_folder", "local_folder"):
        cand = apps_root / job[key]
        if cand.exists():
            return cand
    return None


def resolve_python_executable() -> str:
    server_venv = Path("/home/ubuntu/venv_apps/bin/python3")
    if server_venv.exists():
        return str(server_venv)
    return sys.executable


def is_batch_running() -> Tuple[bool, Optional[dict]]:
    """현재 배치 작업이 실행 중인지 잠금 파일 및 PID 확인"""
    if not LOCK_FILE.exists():
        return False, None
    try:
        info = json.loads(LOCK_FILE.read_text(encoding="utf-8"))
        pid = info.get("pid")
        if pid:
            try:
                os.kill(int(pid), 0)
                return True, info
            except OSError:
                LOCK_FILE.unlink(missing_ok=True)
                return False, None
    except Exception:
        pass
    return False, None


def _load_existing_sheets(excel_path: Path) -> Dict[str, pd.DataFrame]:
    """기존 통합 엑셀 파일이 있을 때 6개 스크리닝 앱 시트 데이터를 보존 로드 (TOP100+유니버스 단독 갱신용)"""
    loaded: Dict[str, pd.DataFrame] = {}
    if not excel_path.exists():
        return loaded
    skip = {"TOP100"} | set(UNIVERSE_SHEETS)
    try:
        xl = pd.ExcelFile(excel_path, engine="openpyxl")
        for sname in SHEET_ORDER:
            if sname in xl.sheet_names and sname not in skip:
                loaded[sname] = pd.read_excel(xl, sheet_name=sname)
    except Exception:
        pass
    return loaded


def run_batch(
    target_date: Optional[str] = None,
    cron_mode: bool = False,
    force_holiday: bool = False,
    only_top100: bool = False,
    **kwargs,
) -> dict:
    """
    6개 스크리닝 앱 + 시총상위500 퀀트(TOP100)를 순차 실행하여
    단일 YYYY-MM-DD_Screening.xlsx (Guide + 7개 시트) 및 메타데이터 JSON을 생성합니다.
    """
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    now_kst = get_now_kst()

    # cron 모드에서는 휴장일(주말/KRX 공휴일) 자동 스킵
    if cron_mode and not force_holiday:
        if not is_krx_trading_day(now_kst.date()):
            msg = f"[SKIP] {now_kst.strftime('%Y-%m-%d')}은 KRX 휴장일(주말/공휴일)이므로 자동 스크리닝을 건너뜁니다."
            print(msg)
            return {"status": "skipped", "reason": msg, "date": now_kst.strftime("%Y-%m-%d")}

    if target_date:
        run_date = target_date[:10]
    else:
        run_date = get_latest_expected_trading_day()

    running, lock_info = is_batch_running()
    if running:
        msg = f"[BUSY] 이미 배치 작업이 실행 중입니다 (PID={lock_info.get('pid')}, 시작={lock_info.get('started_at')})."
        print(msg)
        return {"status": "busy", "reason": msg, "date": run_date}

    started_at = get_now_kst().strftime("%Y-%m-%d %H:%M:%S KST")
    t0 = time.time()
    total_steps = 1 if only_top100 else len(ALL_JOBS)

    def _write_lock(step_label: str, completed_steps: int) -> None:
        LOCK_FILE.write_text(
            json.dumps(
                {
                    "pid": os.getpid(),
                    "date": run_date,
                    "started_at": started_at,
                    "current_step": step_label,
                    "completed_steps": completed_steps,
                    "total_steps": total_steps,
                },
                ensure_ascii=False,
            ),
            encoding="utf-8",
        )

    _write_lock("초기화 중", 0)

    apps_root = resolve_apps_root()
    py_exec = resolve_python_executable()
    output_excel = OUTPUT_DIR / f"{run_date}_Screening.xlsx"
    status_path = OUTPUT_DIR / f"{run_date}_status.json"

    results_by_sheet: Dict[str, pd.DataFrame] = {}
    job_statuses: List[dict] = []

    print("=" * 70)
    print(f"🚀 통합 스크리닝 배치 시작 | 기준일: {run_date} | 모드: {'TOP100 단독' if only_top100 else '전체 7개 모듈'} | 시작시각: {started_at}")
    print(f"   앱 루트: {apps_root} | Python: {py_exec}")
    print("=" * 70)

    try:
        if only_top100:
            # 기존 6개 시트와 상태 메타데이터 보존
            results_by_sheet.update(_load_existing_sheets(output_excel))
            if status_path.exists():
                try:
                    prev_meta = json.loads(status_path.read_text(encoding="utf-8"))
                    job_statuses = [j for j in prev_meta.get("jobs", []) if j.get("sheet") != "TOP100"]
                except Exception:
                    job_statuses = []
        else:
            # 1~6단계: 6개 외부 스크리닝 앱 순차 실행
            for idx, job in enumerate(SCREENING_JOBS, start=1):
                sheet = job["sheet"]
                app_dir = resolve_app_dir(apps_root, job)
                job_t0 = time.time()

                _write_lock(f"[{idx}/{total_steps}] {job['label']}", idx - 1)

                if app_dir is None:
                    err_msg = f"앱 폴더를 찾을 수 없습니다: {job['server_folder']} / {job['local_folder']}"
                    print(f"  [{idx}/{total_steps}] ❌ {sheet}: {err_msg}")
                    job_statuses.append({
                        "sheet": sheet,
                        "label": job["label"],
                        "status": "error",
                        "count": 0,
                        "elapsed_sec": 0.0,
                        "error": err_msg,
                    })
                    results_by_sheet[sheet] = pd.DataFrame()
                    continue

                print(f"  [{idx}/{total_steps}] ⏳ {job['label']} 실행 중...", flush=True)

                with tempfile.NamedTemporaryFile(suffix=f"_{sheet}.json", delete=False) as tf:
                    tmp_json = Path(tf.name)

                try:
                    cmd = [
                        py_exec,
                        str(WORKER_SCRIPT),
                        "--sheet", sheet,
                        "--app-dir", str(app_dir),
                        "--target-date", run_date,
                        "--out-json", str(tmp_json),
                    ]
                    proc = subprocess.run(
                        cmd,
                        capture_output=True,
                        text=True,
                        encoding="utf-8",
                        errors="replace",
                        timeout=job["timeout"],
                    )
                    elapsed = round(time.time() - job_t0, 1)

                    if tmp_json.exists() and tmp_json.stat().st_size > 0:
                        payload = json.loads(tmp_json.read_text(encoding="utf-8"))
                    else:
                        payload = {
                            "status": "error",
                            "error": proc.stderr.strip() or f"Exit code {proc.returncode}",
                        }

                    if payload.get("status") == "ok":
                        cols = payload.get("columns", [])
                        recs = payload.get("records", [])
                        df = pd.DataFrame(recs, columns=cols) if recs else pd.DataFrame(columns=cols)
                        results_by_sheet[sheet] = df
                        cnt = len(df)
                        print(f"  [{idx}/{total_steps}] ✅ {sheet}: {cnt}종목 발굴 ({elapsed}초)", flush=True)
                        job_statuses.append({
                            "sheet": sheet,
                            "label": job["label"],
                            "status": "ok",
                            "count": cnt,
                            "elapsed_sec": elapsed,
                            "error": None,
                        })
                    else:
                        err_msg = payload.get("error") or proc.stderr.strip() or "Unknown error"
                        print(f"  [{idx}/{total_steps}] ❌ {sheet} 실패 ({elapsed}초): {err_msg}", flush=True)
                        results_by_sheet[sheet] = pd.DataFrame()
                        job_statuses.append({
                            "sheet": sheet,
                            "label": job["label"],
                            "status": "error",
                            "count": 0,
                            "elapsed_sec": elapsed,
                            "error": err_msg[:500],
                        })
                except subprocess.TimeoutExpired:
                    elapsed = round(time.time() - job_t0, 1)
                    err_msg = f"실행 시간 초과 ({job['timeout']}초)"
                    print(f"  [{idx}/{total_steps}] ⏱️ {sheet} 타임아웃: {err_msg}", flush=True)
                    results_by_sheet[sheet] = pd.DataFrame()
                    job_statuses.append({
                        "sheet": sheet,
                        "label": job["label"],
                        "status": "timeout",
                        "count": 0,
                        "elapsed_sec": elapsed,
                        "error": err_msg,
                    })
                except Exception as e:
                    elapsed = round(time.time() - job_t0, 1)
                    print(f"  [{idx}/{total_steps}] ❌ {sheet} 예외: {e}", flush=True)
                    results_by_sheet[sheet] = pd.DataFrame()
                    job_statuses.append({
                        "sheet": sheet,
                        "label": job["label"],
                        "status": "error",
                        "count": 0,
                        "elapsed_sec": elapsed,
                        "error": str(e),
                    })
                finally:
                    tmp_json.unlink(missing_ok=True)

        # 마지막 단계: TOP100 + 시장 유니버스 3종(KOSPI200, KOSDAQ150, 시총상위500) 실행
        top100_step = total_steps
        _write_lock(f"[{top100_step}/{total_steps}] {TOP100_JOB['label']} + 유니버스 3종", top100_step - 1)
        print(f"  [{top100_step}/{total_steps}] ⏳ {TOP100_JOB['label']} + 유니버스 3종 실행 중...", flush=True)
        top100_t0 = time.time()
        universe_counts: Dict[str, int] = {}
        try:
            df_top100, universe_dfs, t100_meta = run_top100_and_universes(target_date=run_date)
            results_by_sheet["TOP100"] = df_top100
            for uname, udf in universe_dfs.items():
                results_by_sheet[uname] = udf
                universe_counts[uname] = int(len(udf))
            job_statuses.append({
                "sheet": "TOP100",
                "label": TOP100_JOB["label"],
                "status": "ok",
                "count": int(len(df_top100)),
                "top50_count": int(t100_meta.get("top50_count", min(50, len(df_top100)))),
                "elapsed_sec": t100_meta.get("elapsed_sec", round(time.time() - top100_t0, 1)),
                "error": None,
            })
        except Exception as e:
            elapsed_t100 = round(time.time() - top100_t0, 1)
            print(f"  [{top100_step}/{total_steps}] ❌ TOP100/유니버스 실패 ({elapsed_t100}초): {e}", flush=True)
            results_by_sheet["TOP100"] = pd.DataFrame()
            for uname in UNIVERSE_SHEETS:
                results_by_sheet[uname] = pd.DataFrame()
                universe_counts[uname] = 0
            job_statuses.append({
                "sheet": "TOP100",
                "label": TOP100_JOB["label"],
                "status": "error",
                "count": 0,
                "elapsed_sec": elapsed_t100,
                "error": str(e)[:500],
            })

        # 단일 통합 엑셀 생성 (Guide + 6개 앱 시트 + TOP100 + KOSPI200/KOSDAQ150/시총상위500)
        build_screening_excel(
            results_by_sheet=results_by_sheet,
            template_path=TEMPLATE_PATH,
            output_path=output_excel,
        )

        total_elapsed = round(time.time() - t0, 1)
        finished_at = get_now_kst().strftime("%Y-%m-%d %H:%M:%S KST")
        ok_count = sum(1 for j in job_statuses if j["status"] == "ok")
        total_jobs_cnt = len(job_statuses) if only_top100 else len(ALL_JOBS)
        total_stocks = sum(j["count"] for j in job_statuses)

        summary = {
            "status": "ok" if ok_count == total_jobs_cnt else ("partial" if ok_count > 0 else "failed"),
            "date": run_date,
            "excel_file": output_excel.name,
            "file_size_bytes": output_excel.stat().st_size if output_excel.exists() else 0,
            "started_at": started_at,
            "finished_at": finished_at,
            "total_elapsed_sec": total_elapsed,
            "ok_jobs": ok_count,
            "total_jobs": total_jobs_cnt,
            "total_stocks": total_stocks,
            "universe_counts": universe_counts,
            "trigger": "cron" if cron_mode else ("manual_top100" if only_top100 else "manual"),
            "jobs": job_statuses,
        }

        status_path.write_text(json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8")

        print("=" * 70)
        print(f"🎉 완료: {output_excel.name} | 성공 {ok_count}/{total_jobs_cnt} | 총 {total_stocks}건 | {total_elapsed}초")
        print("=" * 70)
        return summary
    finally:
        LOCK_FILE.unlink(missing_ok=True)


def main():
    parser = argparse.ArgumentParser(description="Daily Unified Screening Batch Runner (6 Apps + TOP100)")
    parser.add_argument("--date", default=None, help="Target date YYYY-MM-DD (default: latest expected KRX trading day)")
    parser.add_argument("--cron", action="store_true", help="Cron mode (auto-skips KRX holidays/weekends)")
    parser.add_argument("--force-holiday", action="store_true", help="Run even on holidays")
    parser.add_argument("--only-top100", action="store_true", help="Run only TOP100 and update the TOP100 sheet in YYYY-MM-DD_Screening.xlsx")
    args = parser.parse_args()

    res = run_batch(
        target_date=args.date,
        cron_mode=args.cron,
        force_holiday=args.force_holiday,
        only_top100=args.only_top100,
    )
    if res.get("status") == "failed":
        sys.exit(1)


if __name__ == "__main__":
    main()
