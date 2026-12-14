# -*- coding: utf-8 -*-
"""
krx_calendar.py
한국 표준시(KST) 및 한국거래소(KRX) 영업일/휴장일 판정 유틸리티
(가이드 04: 타임존 및 거래일 데이터 안전 규칙 준수)
"""

from datetime import date, datetime, timedelta, timezone

KST = timezone(timedelta(hours=9))

# 한국거래소(KRX) 공식 휴장일 (2025~2027년 법정 공휴일, 대체공휴일, 연말 휴장일 포함)
KRX_HOLIDAYS = {
    # 2025
    "2025-01-01", "2025-01-27", "2025-01-28", "2025-01-29", "2025-01-30",
    "2025-03-03", "2025-05-01", "2025-05-05", "2025-05-06", "2025-06-03",
    "2025-06-06", "2025-08-15", "2025-10-03", "2025-10-06", "2025-10-07",
    "2025-10-08", "2025-10-09", "2025-12-25", "2025-12-31",
    # 2026
    "2026-01-01", "2026-02-16", "2026-02-17", "2026-02-18",
    "2026-03-02", "2026-05-01", "2026-05-05", "2026-05-25",
    "2026-06-03", "2026-06-06", "2026-08-17",
    "2026-09-24", "2026-09-25", "2026-09-26",
    "2026-10-05", "2026-10-09", "2026-12-25", "2026-12-31",
    # 2027
    "2027-01-01", "2027-02-06", "2027-02-07", "2027-02-08", "2027-02-09",
    "2027-03-01", "2027-05-01", "2027-05-05", "2027-05-13",
    "2027-06-06", "2027-08-16", "2027-09-14", "2027-09-15", "2027-09-16",
    "2027-10-04", "2027-10-09", "2027-10-11", "2027-12-25", "2027-12-27", "2027-12-31",
}


def get_now_kst() -> datetime:
    """현재 한국 표준시(KST) 반환"""
    return datetime.now(KST)


def _to_date(val) -> date:
    if isinstance(val, datetime):
        return val.date()
    if isinstance(val, date):
        return val
    s = str(val).strip()
    if len(s) == 8 and s.isdigit():
        return datetime.strptime(s, "%Y%m%d").date()
    return datetime.strptime(s[:10], "%Y-%m-%d").date()


def is_krx_trading_day(target_date=None, **kwargs) -> bool:
    """주말 및 KRX 공식 휴장일 여부를 판별하여 거래일이면 True 반환"""
    d = _to_date(target_date) if target_date is not None else get_now_kst().date()
    if d.weekday() >= 5:
        return False
    return d.strftime("%Y-%m-%d") not in KRX_HOLIDAYS


def is_kr_trading_hours(now_kst: datetime = None, **kwargs) -> bool:
    """정규장(평일 09:00~15:30 KST) 여부 판별 (새벽/주말/야간은 False)"""
    now_dt = now_kst if now_kst is not None else get_now_kst()
    if not is_krx_trading_day(now_dt.date()):
        return False
    return (
        (now_dt.hour == 9 and now_dt.minute >= 0)
        or (9 < now_dt.hour < 15)
        or (now_dt.hour == 15 and now_dt.minute <= 30)
    )


def get_latest_expected_trading_day(target_date=None, cutoff_hour: int = 15, cutoff_minute: int = 45, **kwargs) -> str:
    """
    현재 시점(또는 지정일) 기준 확정 완료된 최신 KRX 거래일(YYYY-MM-DD)을 반환합니다.
    - 평일 15:45 KST 이후이고 휴장일이 아니면 오늘 반환
    - 장전(00:00~15:44), 주말, 공휴일에는 직전 실제 개장 거래일로 역추적
    """
    now_kst = get_now_kst()
    if target_date is not None:
        d = _to_date(target_date)
        for _ in range(60):
            if is_krx_trading_day(d):
                return d.strftime("%Y-%m-%d")
            d -= timedelta(days=1)
        return d.strftime("%Y-%m-%d")

    today = now_kst.date()
    if (now_kst.hour > cutoff_hour) or (now_kst.hour == cutoff_hour and now_kst.minute >= cutoff_minute):
        if is_krx_trading_day(today):
            return today.strftime("%Y-%m-%d")

    d = today - timedelta(days=1)
    for _ in range(60):
        if is_krx_trading_day(d):
            return d.strftime("%Y-%m-%d")
        d -= timedelta(days=1)
    return (today - timedelta(days=1)).strftime("%Y-%m-%d")
