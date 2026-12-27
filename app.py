# -*- coding: utf-8 -*-
"""
app.py
통합 스크리닝 자동화 허브 (50_ScreeningHub)
- 오라클 서버(168.110.38.90)에서 평일 20:05 KST 자동 실행된 6개 스크리닝 앱 + 시총500 퀀트(TOP100)
  통합 엑셀(YYYY-MM-DD_Screening.xlsx, Guide + 7개 시트)을 조회·미리보기·다운로드하는 전용 웹 앱
- 00 App_AI_Template (가이드 01, 02, 04, 05) 표준 규칙 전면 준수
"""

import sys
import os

# [가이드 05 원칙 9] Python 3.12+ pkg_resources 모듈 임포트 에러 방지용 shim
try:
    import pkg_resources  # noqa: F401
except Exception:
    try:
        import setuptools.command  # noqa: F401
        import pkg_resources  # noqa: F401
    except Exception:
        import types
        pkg_mock = types.ModuleType("pkg_resources")
        pkg_mock.resource_filename = lambda *args, **kwargs: ""
        pkg_mock.resource_string = lambda *args, **kwargs: b""
        pkg_mock.Requirement = type("Requirement", (), {"parse": lambda s: s})
        pkg_mock.get_distribution = lambda *args, **kwargs: type("Dist", (), {"version": "1.0.0"})()
        sys.modules["pkg_resources"] = pkg_mock

import importlib
import json
import subprocess
from datetime import datetime
from pathlib import Path
from typing import Dict, List, Optional, Tuple

import pandas as pd
import streamlit as st

# [가이드 01 & 05 원칙 10] st.set_page_config 제1순위 실행 보장
FAVICON_PATH = Path(__file__).resolve().parent / "favicon.png"
st.set_page_config(
    page_title="통합 스크리닝 자동화 허브",
    page_icon=str(FAVICON_PATH) if FAVICON_PATH.exists() else "📦",
    layout="wide",
    initial_sidebar_state="expanded",
)

# [가이드 05 원칙 6 & 10] 보조 모듈 강제 리로드 + 예외 시 st.stop() 안전 중단 (raise e 금지)
try:
    import krx_calendar
    importlib.reload(krx_calendar)
    from krx_calendar import (
        get_latest_expected_trading_day,
        get_now_kst,
        is_krx_trading_day,
    )

    import excel_builder
    importlib.reload(excel_builder)
    from excel_builder import SCREENING_SHEETS, SHEET_ORDER, UNIVERSE_SHEETS

    import top100_screener
    importlib.reload(top100_screener)

    import batch_runner
    importlib.reload(batch_runner)
    from batch_runner import (
        ALL_JOBS,
        BASE_DIR,
        OUTPUT_DIR,
        is_batch_running,
        resolve_python_executable,
    )
except Exception as e:
    import traceback
    st.error(f"보조 모듈 로드 중 오류가 발생했습니다: {e}")
    st.code(traceback.format_exc())
    st.stop()


# ================================================================================
# 1. 공통 디자인 시스템 & 사이드바 표준 CSS (가이드 01 & 02 엄격 준수)
# ================================================================================
st.markdown(
    """
    <style>
    /* 상단 고정 헤더 배경 투명화 */
    header[data-testid="stHeader"] {
        background: transparent !important;
    }

    /* 화면 상단 패딩 표준화 (2.0rem) */
    .main .block-container,
    [data-testid="stMainBlockContainer"] {
        padding-top: 2.0rem !important;
        padding-bottom: 3.5rem !important;
        max-width: 100% !important;
    }

    /* 사이드바 다크 네이비 테마 & 테두리 */
    section[data-testid="stSidebar"], [data-testid="stSidebar"] {
        background-color: #1e293b !important;
        border-right: 1px solid #334155 !important;
    }

    /* 사이드바 텍스트 Pure White 강제 */
    section[data-testid="stSidebar"] h1,
    section[data-testid="stSidebar"] h2,
    section[data-testid="stSidebar"] h3 {
        color: #f8fafc !important;
        -webkit-text-fill-color: #f8fafc !important;
    }

    /* 사이드바 접기/열기 버튼 시인성 보강 (필수) */
    [data-testid="stSidebarCollapseButton"] button,
    [data-testid="stSidebarCollapsedControl"] button {
        background-color: #1e293b !important;
        border: 1.5px solid #38bdf8 !important;
        border-radius: 8px !important;
        box-shadow: 0 2px 8px rgba(0, 0, 0, 0.4), 0 0 6px rgba(56, 189, 248, 0.2) !important;
    }
    [data-testid="stSidebarCollapseButton"] button *,
    [data-testid="stSidebarCollapsedControl"] button * {
        color: #38bdf8 !important;
        fill: #38bdf8 !important;
    }

    /* 파일 다운로드 버튼 통일 규격 (Slate-700, 높이 38px, 호버 #38bdf8) */
    div[data-testid="stDownloadButton"] > button,
    .stDownloadButton > button {
        background-color: #334155 !important;
        color: #f8fafc !important;
        border: 1px solid #475569 !important;
        border-radius: 6px !important;
        font-size: 0.875rem !important;
        font-weight: 500 !important;
        height: 38px !important;
        padding: 0 16px !important;
        display: inline-flex !important;
        align-items: center !important;
        justify-content: center !important;
        transition: all 0.2s ease-in-out !important;
    }
    div[data-testid="stDownloadButton"] > button:hover,
    .stDownloadButton > button:hover {
        background-color: #475569 !important;
        border-color: #38bdf8 !important;
        color: #ffffff !important;
        box-shadow: 0 0 10px rgba(56, 189, 248, 0.25) !important;
    }

    /* 프라이머리 버튼 표준 (#2563eb) */
    button[kind="primary"] {
        background-color: #2563eb !important;
        border-color: #2563eb !important;
        color: #ffffff !important;
        font-weight: 600 !important;
        border-radius: 6px !important;
    }
    button[kind="primary"]:hover {
        background-color: #1d4ed8 !important;
        border-color: #1d4ed8 !important;
    }

    /* KPI 메트릭 카드 */
    .kpi-card {
        background-color: #1e293b;
        border: 1px solid #334155;
        border-radius: 10px;
        padding: 14px 16px;
        margin-bottom: 10px;
    }
    .kpi-label {
        font-size: 0.80rem;
        color: #94a3b8;
        font-weight: 600;
        margin-bottom: 4px;
    }
    .kpi-value {
        font-size: 1.45rem;
        color: #f8fafc;
        font-weight: 800;
        line-height: 1.2;
    }
    .kpi-sub {
        font-size: 0.76rem;
        color: #94a3b8;
        margin-top: 4px;
    }

    /* 상태 배지 */
    .badge-ok {
        display: inline-block;
        padding: 2px 8px;
        border-radius: 999px;
        font-size: 0.74rem;
        font-weight: 700;
        background-color: rgba(16, 185, 129, 0.18);
        color: #34d399;
        border: 1px solid rgba(16, 185, 129, 0.4);
    }
    .badge-warn {
        display: inline-block;
        padding: 2px 8px;
        border-radius: 999px;
        font-size: 0.74rem;
        font-weight: 700;
        background-color: rgba(245, 158, 11, 0.18);
        color: #fbbf24;
        border: 1px solid rgba(245, 158, 11, 0.4);
    }
    .badge-err {
        display: inline-block;
        padding: 2px 8px;
        border-radius: 999px;
        font-size: 0.74rem;
        font-weight: 700;
        background-color: rgba(239, 68, 68, 0.18);
        color: #f87171;
        border: 1px solid rgba(239, 68, 68, 0.4);
    }
    </style>
    """,
    unsafe_allow_html=True,
)


# ================================================================================
# 2. 데이터 로드 헬퍼 (로컬 파일 우선, Non-blocking, 가이드 04 캐시 키 규칙 준수)
# ================================================================================
def list_available_files() -> List[dict]:
    """output 디렉터리에서 YYYY-MM-DD_Screening.xlsx 목록을 최신순으로 반환"""
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    items = []
    for p in sorted(OUTPUT_DIR.glob("*_Screening.xlsx"), reverse=True):
        if p.name.startswith("YYYY-MM-DD"):
            continue
        date_str = p.name.replace("_Screening.xlsx", "")
        stat = p.stat()
        status_path = OUTPUT_DIR / f"{date_str}_status.json"
        meta = None
        if status_path.exists():
            try:
                meta = json.loads(status_path.read_text(encoding="utf-8"))
            except Exception:
                meta = None
        items.append({
            "date": date_str,
            "filename": p.name,
            "path": p,
            "size_kb": round(stat.st_size / 1024, 1),
            "mtime": datetime.fromtimestamp(stat.st_mtime).strftime("%Y-%m-%d %H:%M:%S"),
            "meta": meta,
        })
    return items


@st.cache_data(ttl=300, show_spinner=False)
def load_excel_sheets(file_path_str: str, file_mtime: float, target_date_key: str, force_refresh: bool = False) -> Tuple[bytes, Dict[str, pd.DataFrame]]:
    """선택된 엑셀 파일의 원본 바이트와 시트별 DataFrame을 로드"""
    p = Path(file_path_str)
    raw_bytes = p.read_bytes()
    sheets: Dict[str, pd.DataFrame] = {}
    xl = pd.ExcelFile(p, engine="openpyxl")
    for sname in xl.sheet_names:
        try:
            df = pd.read_excel(xl, sheet_name=sname, dtype=str)
            sheets[sname] = df
        except Exception:
            sheets[sname] = pd.DataFrame()
    return raw_bytes, sheets


def _fmt_num(val, fmt_fn) -> str:
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return ""
    s = str(val).strip()
    if not s or s.lower() == "nan":
        return ""
    try:
        return fmt_fn(float(s.replace(",", "").replace("%", "")))
    except Exception:
        return s


def format_preview_dataframe(df: pd.DataFrame, sheet_name: str) -> pd.DataFrame:
    """시트 미리보기/CSV에서 비율(%) 및 숫자 컬럼을 읽기 쉽게 포맷 (원본 엑셀 바이트에는 영향 없음)"""
    if df is None or df.empty or sheet_name != "TOP100":
        return df

    out = df.copy()

    # 1. 엑셀에 소수 비율(0.05517...)로 저장된 퍼센트 컬럼 -> ×100 후 소수점 2자리 % 표시
    for col in ("등락률(%)", "5일누적(%)", "BB상단여력(%)"):
        if col in out.columns:
            out[col] = out[col].apply(lambda x: _fmt_num(x, lambda v: f"{v * 100:+.2f}%"))
    if "ATR(14)%" in out.columns:
        out["ATR(14)%"] = out["ATR(14)%"].apply(lambda x: _fmt_num(x, lambda v: f"{v * 100:.2f}%"))

    # 2. 이미 퍼센트포인트(예: 90.5)로 저장된 컬럼 -> 소수점 2자리 % 표시
    if "BB %B(%)" in out.columns:
        out["BB %B(%)"] = out["BB %B(%)"].apply(lambda x: _fmt_num(x, lambda v: f"{v:.2f}%"))

    # 3. 일반 숫자 컬럼 포맷 (정수 천단위 콤마 / 소수점 고정)
    for col in ("시가총액", "현재가(원)", "거래량(주)", "변동성돌파목표가", "5일이평", "20일이평"):
        if col in out.columns:
            out[col] = out[col].apply(lambda x: _fmt_num(x, lambda v: f"{int(round(v)):,}"))
    if "거래대금(억원)" in out.columns:
        out["거래대금(억원)"] = out["거래대금(억원)"].apply(lambda x: _fmt_num(x, lambda v: f"{v:,.1f}"))
    for col in ("RSI(14)", "모멘텀점수"):
        if col in out.columns:
            out[col] = out[col].apply(lambda x: _fmt_num(x, lambda v: f"{v:.1f}"))
    if "노이즈(20일)" in out.columns:
        out["노이즈(20일)"] = out["노이즈(20일)"].apply(lambda x: _fmt_num(x, lambda v: f"{v:.2f}"))

    return out


def trigger_manual_batch(target_date_str: str, only_top100: bool = False) -> Tuple[bool, str]:
    """백그라운드 서브프로세스로 batch_runner.py 즉시 실행"""
    running, lock_info = is_batch_running()
    if running:
        return False, f"이미 배치가 실행 중입니다 ({lock_info.get('current_step', '진행 중')})."

    py_exec = resolve_python_executable()
    log_file = OUTPUT_DIR / "batch_manual.log"
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

    cmd = [py_exec, str(BASE_DIR / "batch_runner.py"), "--date", target_date_str]
    if only_top100:
        cmd.append("--only-top100")

    with open(log_file, "a", encoding="utf-8") as lf:
        subprocess.Popen(
            cmd,
            cwd=str(BASE_DIR),
            stdout=lf,
            stderr=subprocess.STDOUT,
            start_new_session=(os.name != "nt"),
        )
    if only_top100:
        return True, f"{target_date_str} 기준 TOP100 시트 단독 갱신을 백그라운드에서 시작했습니다."
    return True, f"{target_date_str} 기준 7개 모듈(6개 앱 + TOP100) 통합 스크리닝을 백그라운드에서 시작했습니다."


# ================================================================================
# 3. 사이드바 구성 (가이드 02 단일 with st.sidebar 블록 엄격 준수)
# ================================================================================
now_kst = get_now_kst()
expected_trading_day = get_latest_expected_trading_day()
available_files = list_available_files()
batch_running, lock_info = is_batch_running()

with st.sidebar:
    # [1단계] 최상단 표준 헤더 카드
    st.markdown(
        """
        <div style='padding: 2px 0 12px 0;'>
            <div style='font-size: 1.25rem; font-weight: 700; color: #f8fafc; letter-spacing: -0.01em; display: flex; align-items: center; gap: 8px;'>
                <span>⚙️</span> 조회 설정
            </div>
            <div style='font-size: 0.82rem; color: #94a3b8; margin-top: 4px; line-height: 1.4;'>
                평일 20:05 KST 자동 생성된 통합 스크리닝 엑셀(6개 앱 + TOP100)을 한 번에 조회하고 다운로드합니다.
            </div>
        </div>
        <hr style='border: 0; height: 1px; background-color: #334155; margin: 10px 0 16px 0;'>
        """,
        unsafe_allow_html=True,
    )

    # 스케줄 및 현재 시각 안내 카드
    st.markdown(
        f"""
        <div style='background-color: #0f172a; border: 1px solid #334155; border-radius: 6px; padding: 10px 12px; margin-bottom: 14px;'>
            <div style='font-size: 0.78rem; color: #38bdf8; font-weight: 700;'>⏰ 자동 스케줄: 평일 20:05 KST</div>
            <div style='font-size: 0.75rem; color: #cbd5e1; margin-top: 4px;'>현재 시각: {now_kst.strftime('%Y-%m-%d %H:%M KST')}</div>
            <div style='font-size: 0.75rem; color: #94a3b8; margin-top: 2px;'>최신 마감 거래일: <b style='color:#f8fafc;'>{expected_trading_day}</b></div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    # [2단계] 기준일 파일 선택
    st.markdown("<div style='font-size: 0.95rem; font-weight: 700; color: #e2e8f0; margin-bottom: 6px;'>📅 기준일 파일 선택</div>", unsafe_allow_html=True)
    if available_files:
        date_options = [f["date"] for f in available_files]
        selected_date_str = st.selectbox(
            "기준일 선택",
            options=date_options,
            index=0,
            label_visibility="collapsed",
        )
    else:
        selected_date_str = None
        st.info("아직 생성된 엑셀 파일이 없습니다.")

    # 구분선
    st.markdown("<hr style='border: 0; height: 1px; background-color: #334155; margin: 16px 0;'>", unsafe_allow_html=True)

    # [3단계] 미리보기 시트 선택 (CSV 다운로드 대상 연동)
    st.markdown("<div style='font-size: 0.95rem; font-weight: 700; color: #e2e8f0; margin-bottom: 6px;'>📑 미리보기 시트</div>", unsafe_allow_html=True)
    preview_sheet = st.selectbox(
        "미리보기 시트 선택",
        options=SHEET_ORDER + ["Guide"],
        index=SHEET_ORDER.index("TOP100"),  # 기본값: TOP100
        label_visibility="collapsed",
        help="선택한 시트(6개 앱 + TOP100 + KOSPI200/KOSDAQ150/시총상위500 + Guide)를 미리보고 CSV로도 다운로드할 수 있습니다.",
    )

    # 구분선
    st.markdown("<hr style='border: 0; height: 1px; background-color: #334155; margin: 16px 0;'>", unsafe_allow_html=True)

    # [4단계] 수동 배치 실행 컨트롤
    with st.expander("🛠️ 수동 통합 스크리닝 실행", expanded=batch_running):
        manual_date = st.date_input(
            "실행 기준일",
            value=datetime.strptime(expected_trading_day, "%Y-%m-%d").date(),
            max_value=now_kst.date(),
        )
        if batch_running and lock_info:
            st.warning(f"⏳ 실행 중: {lock_info.get('current_step', '진행 중')}")
            st.caption(f"시작 시각: {lock_info.get('started_at', '')}")
        else:
            if st.button("🚀 지금 7개 모듈 일괄 실행", use_container_width=True, help="6개 스크리닝 앱 + TOP100을 순차 실행해 단일 통합 엑셀을 생성합니다 (약 3~6분 소요)."):
                ok, msg = trigger_manual_batch(manual_date.strftime("%Y-%m-%d"), only_top100=False)
                if ok:
                    st.success(msg)
                    st.rerun()
                else:
                    st.warning(msg)
            if st.button("⚡ TOP100 + 유니버스 3종 빠른 갱신", use_container_width=True, help="기존 6개 시트를 유지한 채 TOP100 및 KOSPI200/KOSDAQ150/시총상위500 시트를 빠르게 갱신합니다 (약 35~60초 소요)."):
                ok, msg = trigger_manual_batch(manual_date.strftime("%Y-%m-%d"), only_top100=True)
                if ok:
                    st.success(msg)
                    st.rerun()
                else:
                    st.warning(msg)

    # [5단계] 하단 액션 버튼 (가이드 02 Type A: Update + 조회 2열 가로 배치)
    st.markdown("<hr style='border: 0; height: 1px; background-color: #334155; margin: 16px 0;'>", unsafe_allow_html=True)
    btn_col1, btn_col2 = st.columns(2)
    with btn_col1:
        if st.button("🔄 Update", use_container_width=True, help="캐시를 초기화하고 서버의 최신 파일 목록을 다시 불러옵니다."):
            st.cache_data.clear()
            st.rerun()
    with btn_col2:
        if st.button("🔍 조회", type="primary", use_container_width=True, help="선택한 기준일과 시트로 화면을 갱신합니다."):
            st.rerun()


# ================================================================================
# 4. 메인 타이틀 영역 (가이드 01 H1 2.0rem #8AB4F8 가운데 정렬)
# ================================================================================
st.markdown(
    """
    <div style='text-align: center; padding-top: 1.0rem;'>
        <h1 style='color: #8AB4F8; font-size: 2.0rem; font-weight: 800; margin-bottom: 6px;'>
            통합 스크리닝 자동화 허브 (6-App + TOP100)
        </h1>
        <p style='color: #94a3b8; font-size: 0.95rem; margin-bottom: 16px;'>
            평일 애프터마켓 마감 후(20:05 KST) 6개 스크리닝 앱과 시총500 퀀트(TOP100)를 자동 실행하여 단일 통합 엑셀(<code>YYYY-MM-DD_Screening.xlsx</code>)로 생성·보관합니다.
        </p>
        <hr style='border: 0; height: 1px; background-color: #334155; margin: 16px 0 24px 0;'>
    </div>
    """,
    unsafe_allow_html=True,
)

# 배치 실행 중 배너
if batch_running and lock_info:
    completed = int(lock_info.get("completed_steps", 0))
    total = int(lock_info.get("total_steps", len(ALL_JOBS)))
    st.info(
        f"⏳ **통합 스크리닝 배치가 현재 서버에서 실행 중입니다.** "
        f"진행 단계: `{lock_info.get('current_step', '')}` ({completed}/{total} 완료 · 시작: {lock_info.get('started_at', '')}) — "
        f"좌측 **[🔄 Update]** 버튼을 눌러 완료 여부를 확인하세요."
    )


# ================================================================================
# 5. 선택된 날짜 결과 요약 & 다운로드 영역 (단일 통합 엑셀 + 시트 CSV)
# ================================================================================
selected_item = next((f for f in available_files if f["date"] == selected_date_str), None)

if selected_item is None:
    st.markdown(
        """
        <div style='background-color: #1e293b; border: 1px solid #334155; border-radius: 12px; padding: 36px 24px; text-align: center; margin: 20px 0;'>
            <div style='font-size: 2.2rem; margin-bottom: 10px;'>📭</div>
            <div style='font-size: 1.15rem; font-weight: 700; color: #f8fafc; margin-bottom: 8px;'>
                아직 생성된 통합 스크리닝 엑셀 파일이 없습니다
            </div>
            <div style='font-size: 0.90rem; color: #94a3b8; line-height: 1.6;'>
                평일 <b>20:05 KST</b>에 자동으로 생성되며, 좌측 사이드바의 <b>[🛠️ 수동 통합 스크리닝 실행]</b>에서 지금 바로 첫 파일을 생성할 수도 있습니다.
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )
else:
    excel_bytes, sheets_dict = load_excel_sheets(
        file_path_str=str(selected_item["path"]),
        file_mtime=selected_item["path"].stat().st_mtime,
        target_date_key=expected_trading_day,
        force_refresh=False,
    )
    meta = selected_item.get("meta") or {}

    # 총 발굴 종목 수 및 TOP100 건수 계산 (7개 스크리닝 시트 기준)
    total_stocks = meta.get("total_stocks")
    if total_stocks is None:
        total_stocks = sum(len(sheets_dict.get(s, pd.DataFrame())) for s in SCREENING_SHEETS)

    top100_df = sheets_dict.get("TOP100", pd.DataFrame())
    top100_cnt = len(top100_df)

    ok_jobs = meta.get("ok_jobs", len(ALL_JOBS))
    total_jobs = meta.get("total_jobs", len(ALL_JOBS))
    finished_at = meta.get("finished_at", selected_item["mtime"])
    elapsed_sec = meta.get("total_elapsed_sec")
    elapsed_str = f"소요 시간: {elapsed_sec:.1f}초" if isinstance(elapsed_sec, (int, float)) else f"파일 크기: {selected_item['size_kb']} KB"

    # KPI 카드 4열
    k1, k2, k3, k4 = st.columns(4)
    with k1:
        st.markdown(
            f"""
            <div class='kpi-card'>
                <div class='kpi-label'>📅 선택 기준일</div>
                <div class='kpi-value' style='color: #8AB4F8;'>{selected_item['date']}</div>
                <div class='kpi-sub'>{selected_item['filename']}</div>
            </div>
            """,
            unsafe_allow_html=True,
        )
    with k2:
        st.markdown(
            f"""
            <div class='kpi-card'>
                <div class='kpi-label'>🎯 총 발굴 종목 (7개 시트 합계)</div>
                <div class='kpi-value' style='color: #34d399;'>{total_stocks:,}<span style='font-size:0.95rem; color:#94a3b8;'> 건</span></div>
                <div class='kpi-sub'>6개 앱 + TOP100 ({top100_cnt:,}건) 통합</div>
            </div>
            """,
            unsafe_allow_html=True,
        )
    with k3:
        badge_cls = "badge-ok" if ok_jobs == total_jobs else ("badge-warn" if ok_jobs > 0 else "badge-err")
        st.markdown(
            f"""
            <div class='kpi-card'>
                <div class='kpi-label'>🧩 스크리닝 모듈 완료 상태</div>
                <div class='kpi-value'>{ok_jobs} / {total_jobs} <span class='{badge_cls}'>{'정상 완료' if ok_jobs == total_jobs else '부분 완료'}</span></div>
                <div class='kpi-sub'>실행 방식: {meta.get('trigger', 'batch')}</div>
            </div>
            """,
            unsafe_allow_html=True,
        )
    with k4:
        st.markdown(
            f"""
            <div class='kpi-card'>
                <div class='kpi-label'>🕒 생성 시각 / 용량</div>
                <div class='kpi-value' style='font-size:1.15rem;'>{finished_at}</div>
                <div class='kpi-sub'>{elapsed_str} · {selected_item['size_kb']} KB</div>
            </div>
            """,
            unsafe_allow_html=True,
        )

    # [가이드 01 다운로드 버튼 표준: 좌측 CSV / 우측 단일 통합 엑셀 2열 배치]
    active_df = format_preview_dataframe(sheets_dict.get(preview_sheet, pd.DataFrame()), preview_sheet)
    csv_bytes = active_df.to_csv(index=False, encoding="utf-8-sig").encode("utf-8-sig")
    csv_filename = f"{selected_item['date']}_{preview_sheet}.csv"

    col_dl1, col_dl2 = st.columns(2)
    with col_dl1:
        st.download_button(
            label=f"📥 CSV 파일 다운로드 ({preview_sheet})",
            data=csv_bytes,
            file_name=csv_filename,
            mime="text/csv",
            use_container_width=True,
        )
    with col_dl2:
        st.download_button(
            label=f"📥 엑셀 파일 다운로드 ({selected_item['filename']})",
            data=excel_bytes,
            file_name=selected_item["filename"],
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )

    # ================================================================================
    # 6. 7개 스크리닝 모듈 실행 결과 요약 (Level 2 표준 헤더)
    # ================================================================================
    st.markdown(
        "<div style='font-size: 1.20rem; font-weight: 700; color: #8AB4F8; margin: 20px 0 10px 0; display: flex; align-items: center; gap: 8px;'>"
        "<span>📊</span> 7개 스크리닝 모듈별 실행 현황 (6개 앱 + TOP100)"
        "</div>",
        unsafe_allow_html=True,
    )

    jobs_meta_map = {j["sheet"]: j for j in meta.get("jobs", [])}
    summary_rows = []
    for job in ALL_JOBS:
        sname = job["sheet"]
        jm = jobs_meta_map.get(sname, {})
        df_s = sheets_dict.get(sname, pd.DataFrame())
        cnt = jm.get("count", len(df_s))
        if sname not in sheets_dict and not jm:
            status_label = "⚪ 미포함"
        else:
            st_code = jm.get("status", "ok")
            status_label = "✅ 정상" if st_code == "ok" else ("⏱️ 타임아웃" if st_code == "timeout" else "❌ 오류")
        note = jm.get("error") or (f"Top50: {jm.get('top50_count')}건" if jm.get("top50_count") is not None else "")
        summary_rows.append({
            "시트명": sname,
            "스크리닝 모듈": job["label"],
            "적용 조건 (Guide)": job["guide_desc"],
            "상태": status_label,
            "발굴 종목 수": int(cnt),
            "소요 시간(초)": jm.get("elapsed_sec", "-"),
            "비고/오류": note,
        })

    # 시장 유니버스 3종 시트 현황 추가 (KOSPI200, KOSDAQ150, 시총상위500)
    universe_meta_map = meta.get("universe_counts") or {}
    universe_desc_map = {
        "KOSPI200": "KOSPI 시가총액 상위 200 (스팩 제외)",
        "KOSDAQ150": "KOSDAQ 시가총액 상위 150 (스팩 제외)",
        "시총상위500": "KOSPI+KOSDAQ 시가총액 상위 500 (스팩 제외)",
    }
    for uname in UNIVERSE_SHEETS:
        df_u = sheets_dict.get(uname, pd.DataFrame())
        u_cnt = universe_meta_map.get(uname, len(df_u))
        u_status = "✅ 정상" if (uname in sheets_dict and int(u_cnt) > 0) else "⚪ 미포함"
        summary_rows.append({
            "시트명": uname,
            "스크리닝 모듈": f"시장 유니버스 ({uname})",
            "적용 조건 (Guide)": universe_desc_map.get(uname, ""),
            "상태": u_status,
            "발굴 종목 수": int(u_cnt),
            "소요 시간(초)": "-",
            "비고/오류": "TOP100과 동시 갱신",
        })
    st.dataframe(pd.DataFrame(summary_rows), use_container_width=True, hide_index=True)

    # ================================================================================
    # 7. 시트별 결과 미리보기 (Level 2 표준 헤더)
    # ================================================================================
    st.markdown(
        f"<div style='font-size: 1.20rem; font-weight: 700; color: #8AB4F8; margin: 20px 0 10px 0; display: flex; align-items: center; gap: 8px;'>"
        f"<span>📑</span> 시트 미리보기 — {preview_sheet} ({len(active_df)}건)"
        f"</div>",
        unsafe_allow_html=True,
    )

    if active_df.empty:
        st.info(f"`{preview_sheet}` 시트에 발굴된 종목이 없습니다 (0건).")
    else:
        st.dataframe(active_df, use_container_width=True, hide_index=True, height=440)


# ================================================================================
# 8. 일별 통합 엑셀 보관함 (Level 2 표준 헤더)
# ================================================================================
st.markdown(
    "<div style='font-size: 1.20rem; font-weight: 700; color: #8AB4F8; margin: 24px 0 10px 0; display: flex; align-items: center; gap: 8px;'>"
    "<span>🗂️</span> 일별 통합 엑셀 보관함 (최근 생성 순)"
    "</div>",
    unsafe_allow_html=True,
)

if not available_files:
    st.caption("보관된 파일이 없습니다.")
else:
    for item in available_files[:20]:
        m = item.get("meta") or {}
        c1, c2, c3, c4 = st.columns([2.2, 2.5, 2.3, 2.0])
        with c1:
            st.markdown(f"**📄 {item['filename']}**")
        with c2:
            st.caption(f"생성: {m.get('finished_at', item['mtime'])} · {item['size_kb']} KB")
        with c3:
            tot = m.get("total_stocks", "-")
            okj = m.get("ok_jobs", len(ALL_JOBS))
            totj = m.get("total_jobs", len(ALL_JOBS))
            st.caption(f"발굴: {tot}건 · 모듈 완료: {okj}/{totj}")
        with c4:
            st.download_button(
                label="📥 엑셀 파일 다운로드",
                data=item["path"].read_bytes(),
                file_name=item["filename"],
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key=f"archive_dl_{item['date']}",
                use_container_width=True,
            )


# ================================================================================
# 9. 하단 법적 책임 및 투자 유의사항 고지 푸터 (가이드 01 필수)
# ================================================================================
st.markdown("<hr style='border: 0; height: 1px; background-color: #334155; margin: 30px 0 10px 0;'>", unsafe_allow_html=True)
st.markdown(
    "<div style='text-align: center; color: #64748b; font-size: 0.8rem; margin-top: 8px; margin-bottom: 24px; line-height: 1.6;'>"
    "⚠️ 본 서비스에서 제공하는 모든 정보는 투자 참고용이며, 투자의 최종 결정과 책임은 투자자 본인에게 있습니다."
    "</div>",
    unsafe_allow_html=True,
)
