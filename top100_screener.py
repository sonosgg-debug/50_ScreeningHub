# -*- coding: utf-8 -*-
"""
top100_screener.py
99 InvestingwithAI의 [09_시총500_스크리닝_A시트_자동반영.bat] 핵심 로직을
50_ScreeningHub에 독립 이식한 시총상위 500 퀀트 모멘텀 스크리너입니다.

- 1단계: KRX 전체 상장 종목 시총 수집 (FinanceDataReader -> GitHub fdr_krx_data_cache 폴백),
         SPAC 제외 후 KOSPI+KOSDAQ 시가총액 상위 500종목 추출
- 2단계: 네이버 금융 일봉(60일+) 수집 + KRX 15:30 정규장 공식 종가 보정
         (stock.naver.com daily-prices/paged 1차 -> 1분봉 09:00~15:30 2차 폴백)
- 3단계: 기술적 지표(SMA 5/20/60, RSI 14, 볼린저밴드 20/2, 노이즈 20일, 동적 K 변동성 돌파선, ATR 14) 산출
- 4단계: T+1 EOD 과열·품질 7대 게이트 검증 + 100점 만점 모멘텀 스코어링 정렬
- 5단계: templates/YYYY-MM-DD_TOP100.xlsx 서식 그대로 YYYY-MM-DD_TOP100.xlsx 생성
"""

from __future__ import annotations

import argparse
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime, time as dt_time, timedelta
import io
import json
from pathlib import Path
import time
from typing import Any, Dict, List, Optional, Tuple
import urllib.request
import xml.etree.ElementTree as ET

import numpy as np
import pandas as pd
import requests

from krx_calendar import get_latest_expected_trading_day, get_now_kst

BASE_DIR = Path(__file__).resolve().parent

# ================================================================================
# 0. 핵심 파라미터 (99 InvestingwithAI config/settings.py EOD 기준 1:1 동기화)
# ================================================================================
TOP100_CONFIG: Dict[str, Any] = {
    "universe_size": 500,
    "min_daily_turnover": 5_000_000_000,           # 마감 거래대금 >= 50억원
    "screening_min_avg20_turnover": 3_000_000_000, # 20일 평균 거래대금 >= 30억원
    "screening_max_5d_return_pct": 12.0,           # 5거래일 누적 수익률 < +12.0%
    "bb_overheat_pct_b": 95.0,                     # BB %B 포화 기준 (>= 95%)
    "bb_overheat_min_headroom_pct": 1.5,           # BB 상단 잔여 여력 하한 (< +1.5%)
    "screening_max_1d_return_pct": 8.0,            # 당일 단일 급등 상한 (<= +8.0%)
    "enable_atr_daily_gain_cap": True,             # ATR 기반 동적 상한 활성화
    "atr_daily_gain_cap_multiplier": 2.0,          # 동적 상한 ATR 배수
    "atr_daily_gain_cap_min_pct": 6.0,             # 동적 상한 최소 하한 (+6.0%)
    "minute_climax_high_drop_pct": 3.0,            # 고가 대비 종가 반락 상한 (< 3.0%)
    "screening_max_noise_ratio": 0.68,             # 20일 평균 노이즈 상한 (<= 0.68)
    "max_workers": 6,                              # 네이버 API 동시 조회 스레드 수
    "http_timeout": 6.0,                           # 개별 요청 타임아웃(초)
}

TOP100_COLUMNS: List[str] = [
    "순번", "종목코드", "종목명", "시장", "시가총액", "1차 선정 사유",
    "현재가(원)", "등락률(%)", "거래대금(억원)", "거래량(주)",
    "변동성돌파목표가", "RSI(14)", "5일이평", "20일이평",
    "모멘텀점수", "선정구분",
    "5일누적(%)", "BB %B(%)", "BB상단여력(%)", "ATR(14)%", "노이즈(20일)",
]

UNIVERSE_COLUMNS: List[str] = ["종목코드", "종목명", "시장", "시가총액(억원)"]


def resolve_top100_template_path() -> Path:
    """templates/YYYY-MM-DD_TOP100.xlsx 우선 탐색 (없으면 루트 폴백)"""
    cand = BASE_DIR / "templates" / "YYYY-MM-DD_TOP100.xlsx"
    if cand.exists():
        return cand
    return BASE_DIR / "YYYY-MM-DD_TOP100.xlsx"


# ================================================================================
# 1. 유니버스 수집 (KRX 전체 -> 스팩 제외 -> KOSPI+KOSDAQ 시가총액 상위 500)
# ================================================================================
def _df_to_universe_df(df_sub: pd.DataFrame) -> pd.DataFrame:
    """KRX 원본 DataFrame을 [종목코드, 종목명, 시장, 시가총액(억원)] 4컬럼 DataFrame으로 변환"""
    rows = []
    for _, row in df_sub.iterrows():
        code_raw = str(row["Code"]).strip()
        if code_raw.endswith(".0"):
            code_raw = code_raw[:-2]
        code = code_raw.zfill(6)
        marcap_eok = int(float(row["Marcap"]) // 100_000_000)
        rows.append({
            "종목코드": code,
            "종목명": str(row["Name"]).strip(),
            "시장": str(row["Market"]).strip(),
            "시가총액(억원)": marcap_eok,
        })
    return pd.DataFrame(rows, columns=UNIVERSE_COLUMNS)


def _fetch_naver_krx_market_list(
    market: str,
    page_size: int = 450,
    timeout: float = 8.0,
) -> List[Dict[str, Any]]:
    """네이버 신형 PC 증권 API에서 KOSPI/KOSDAQ 시총 상위 종목 및 상장주식수(listedStockCnt) 조회"""
    url = (
        "https://stock.naver.com/api/domestic/market/stock/default"
        f"?tradeType=KRX&marketType={market}&orderType=marketSum&startIdx=0&pageSize={page_size}"
    )
    headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36",
        "Referer": "https://stock.naver.com/market/stock/kr/priceTop/marketValue",
    }
    r = requests.get(url, headers=headers, timeout=timeout)
    r.raise_for_status()
    data = r.json()
    if not isinstance(data, list) or not data:
        return []

    rows: List[Dict[str, Any]] = []
    for it in data:
        item_type = str(it.get("type") or "").upper()
        if item_type in ("EF", "EN"):
            continue
        code = str(it.get("itemcode") or "").strip().zfill(6)
        name = str(it.get("itemname") or "").strip()
        if not (len(code) == 6 and code.isalnum()) or not name:
            continue
        if "스팩" in name or "SPAC" in name.upper():
            continue
        try:
            shares = int(float(it.get("listedStockCnt") or 0))
            raw_msum = float(it.get("marketSum") or 0)
        except Exception:
            continue
        if shares <= 0 and raw_msum <= 0:
            continue
        rows.append({
            "Code": code,
            "Name": name,
            "Market": market,
            "Shares": shares,
            "RawMarcap": raw_msum,
        })
    return rows


def _resolve_krx_regular_close_for_date(
    symbol: str,
    target_date: Optional[str],
    timeout: float = 6.0,
) -> Optional[float]:
    """해당 종목의 target_date 이하 최신 KRX 15:30 정규장 공식 종가(regularMarketClosingPrice) 반환"""
    items = _fetch_krx_regular_daily_prices(symbol, size=5, timeout=timeout)
    if not items:
        return None
    cutoff = target_date[:10] if target_date else None
    for it in items:
        d_str = str(it.get("tradingDateKst", "")).strip()
        if cutoff and d_str and d_str > cutoff:
            continue
        raw_c = it.get("regularMarketClosingPrice")
        if raw_c is None or str(raw_c).strip() == "":
            continue
        try:
            val = float(str(raw_c).replace(",", ""))
            if val > 0:
                return val
        except Exception:
            continue
    return None


def _fetch_naver_regular_close_marcap_df(
    target_date: Optional[str] = None,
    max_workers: int = 10,
) -> Tuple[pd.DataFrame, str]:
    """
    [1차 주력] 네이버 신형 PC 증권 API(상장주식수) × KRX 15:30 정규장 공식 종가로
    fdr_krx_data_cache 커밋 지연 없이 당일 장마감 직후에도 100% 확정 시가총액을 직접 산출합니다.
    """
    kospi_rows = _fetch_naver_krx_market_list("KOSPI", page_size=450)
    kosdaq_rows = _fetch_naver_krx_market_list("KOSDAQ", page_size=280)
    pool = kospi_rows + kosdaq_rows
    if len(kospi_rows) < 200 or len(kosdaq_rows) < 150:
        raise RuntimeError(f"네이버 시총 목록 부족 (KOSPI={len(kospi_rows)}, KOSDAQ={len(kosdaq_rows)})")

    timeout = float(TOP100_CONFIG["http_timeout"])
    corrected_cnt = 0

    def _calc_row(row: Dict[str, Any]) -> Tuple[Dict[str, Any], bool]:
        reg_close = _resolve_krx_regular_close_for_date(row["Code"], target_date=target_date, timeout=timeout)
        if reg_close is not None and row["Shares"] > 0:
            marcap = float(row["Shares"]) * reg_close
            return {**row, "Marcap": marcap}, True
        return {**row, "Marcap": row["RawMarcap"]}, False

    enriched: List[Dict[str, Any]] = []
    with ThreadPoolExecutor(max_workers=max_workers) as ex:
        futs = [ex.submit(_calc_row, row) for row in pool]
        for fut in as_completed(futs):
            rec, ok = fut.result()
            if ok:
                corrected_cnt += 1
            enriched.append(rec)

    df = pd.DataFrame(enriched)
    df = df[df["Marcap"].notna() & (df["Marcap"] > 0)].copy()
    date_label = target_date[:10] if target_date else get_latest_expected_trading_day()
    source_desc = f"네이버 KRX 15:30 정규장 확정 시총 ({date_label}, 보정 {corrected_cnt}/{len(pool)}종목)"
    return df, source_desc


def fetch_market_universes(
    universe_size: int = 500,
    target_date: Optional[str] = None,
) -> Tuple[List[Dict[str, Any]], Dict[str, pd.DataFrame], str]:
    """
    KRX 종목 및 시가총액 수집 후 SPAC 제외,
    1) TOP100 스크리닝 대상 시총상위 N개 리스트
    2) KOSPI200 / KOSDAQ150 / 시총상위500 3개 시트용 DataFrame 딕셔너리
    를 한 번의 수집으로 함께 반환합니다.

    수집 우선순위:
      1차: 네이버 KRX 상장주식수 × KRX 15:30 정규장 공식 종가 직접 산출 (지연 0분, 애프터마켓 오염 차단)
      2차: FinanceDataReader StockListing("KRX") 폴백
      3차: GitHub fdr_krx_data_cache 직전 영업일 CSV 폴백
    """
    df = None
    source_desc = ""

    # 1차 시도: 네이버 KRX 15:30 정규장 공식 종가 기반 확정 시총 직접 산출
    try:
        df_naver, naver_desc = _fetch_naver_regular_close_marcap_df(target_date=target_date)
        if df_naver is not None and len(df_naver) >= 500:
            df = df_naver
            source_desc = naver_desc
    except Exception as e:
        print(f"  [TOP100] 네이버 KRX 정규장 시총 수집 경고 -> FDR 폴백: {e}", flush=True)

    # 2차 시도: FinanceDataReader StockListing("KRX")
    if df is None:
        try:
            import FinanceDataReader as fdr

            df_raw = fdr.StockListing("KRX")
            if df_raw is not None and "Marcap" in df_raw.columns:
                valid_cnt = int(df_raw["Marcap"].notna().sum())
                if valid_cnt > 1000:
                    df = df_raw
                    source_desc = f"FDR KRX ({len(df):,}개 종목)"
        except Exception as e:
            print(f"  [TOP100] FDR StockListing('KRX') 경고 -> GitHub 캐시 폴백: {e}", flush=True)

    # 3차 시도: GitHub fdr_krx_data_cache 직전 영업일 CSV 자동 폴백
    if df is None:
        headers = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"}
        now_kst = get_now_kst()
        for days_back in range(0, 12):
            cand_date = (now_kst - timedelta(days=days_back)).strftime("%Y-%m-%d")
            url = (
                "https://raw.githubusercontent.com/FinanceData/fdr_krx_data_cache/"
                f"refs/heads/master/data/listing/krx/{cand_date}.csv"
            )
            try:
                r = requests.get(url, headers=headers, timeout=8)
                if r.status_code == 200:
                    df_cand = pd.read_csv(
                        io.StringIO(r.text),
                        index_col=0,
                        dtype={"Code": str, "Dept": str, "ChangeCode": str, "MarketId": str},
                    )
                    if "Marcap" in df_cand.columns and int(df_cand["Marcap"].notna().sum()) > 1000:
                        df = df_cand
                        source_desc = f"GitHub KRX 캐시 ({cand_date}, {len(df):,}개 종목)"
                        break
            except Exception:
                continue

    if df is None:
        raise RuntimeError("KRX 시가총액 유니버스 데이터를 수집할 수 없습니다.")

    # 스팩(SPAC) 제외 및 KOSDAQ GLOBAL -> KOSDAQ 정규화
    is_spac = df["Name"].astype(str).str.contains("스팩|SPAC", case=False, na=False)
    df_clean = df[~is_spac].copy()
    df_clean["Market"] = df_clean["Market"].astype(str).str.strip().replace({"KOSDAQ GLOBAL": "KOSDAQ"})
    df_clean["Marcap"] = pd.to_numeric(df_clean["Marcap"], errors="coerce")
    df_clean = df_clean[df_clean["Marcap"].notna() & (df_clean["Marcap"] > 0)].copy()

    # 3개 시장 유니버스 시트 생성 (update_watchlist_indices.py와 100% 동일 기준)
    df_kospi200_raw = (
        df_clean[df_clean["Market"] == "KOSPI"]
        .sort_values(by="Marcap", ascending=False)
        .head(200)
        .copy()
    )
    df_kosdaq150_raw = (
        df_clean[df_clean["Market"] == "KOSDAQ"]
        .sort_values(by="Marcap", ascending=False)
        .head(150)
        .copy()
    )
    df_top500_raw = (
        df_clean[df_clean["Market"].isin(["KOSPI", "KOSDAQ"])]
        .sort_values(by="Marcap", ascending=False)
        .head(500)
        .copy()
    )

    universe_dfs: Dict[str, pd.DataFrame] = {
        "KOSPI200": _df_to_universe_df(df_kospi200_raw),
        "KOSDAQ150": _df_to_universe_df(df_kosdaq150_raw),
        "시총상위500": _df_to_universe_df(df_top500_raw),
    }

    # TOP100 스크리닝 대상 리스트
    df_target = df_top500_raw.head(universe_size)
    items: List[Dict[str, Any]] = []
    for _, row in df_target.iterrows():
        code_raw = str(row["Code"]).strip()
        if code_raw.endswith(".0"):
            code_raw = code_raw[:-2]
        code = code_raw.zfill(6)
        marcap_eok = int(float(row["Marcap"]) // 100_000_000)
        items.append({
            "symbol": code,
            "name": str(row["Name"]).strip(),
            "market": str(row["Market"]).strip(),
            "marcap": marcap_eok,
        })

    return items, universe_dfs, source_desc


def fetch_top500_universe(universe_size: int = 500) -> Tuple[List[Dict[str, Any]], str]:
    """하위 호환 래퍼"""
    items, _, source_desc = fetch_market_universes(universe_size=universe_size)
    return items, source_desc


# ================================================================================
# 2. KRX 15:30 정규장 공식 종가 보정 유틸리티 (krx_regular_close.py 이식)
# ================================================================================
def _fetch_krx_regular_daily_prices(symbol: str, size: int = 65, timeout: float = 6.0) -> List[Dict[str, Any]]:
    sym = str(symbol or "").strip()
    if not (len(sym) == 6 and sym.isalnum()):
        return []
    req_size = max(10, min(100, int(size)))
    url = (
        f"https://stock.naver.com/api/stockSecurity/items/v2/domestic/{sym}"
        f"/daily-prices/paged?size={req_size}"
    )
    headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36",
        "Referer": f"https://stock.naver.com/domestic/stock/{sym}/price",
    }
    req = urllib.request.Request(url, headers=headers)
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            raw = resp.read().decode("utf-8", errors="ignore")
        data = json.loads(raw)
        items = data.get("items", []) if isinstance(data, dict) else []
        return items if isinstance(items, list) else []
    except Exception:
        return []


def _fetch_krx_regular_minute_bars(symbol: str, start_dt: str, end_dt: str, timeout: float = 6.0) -> List[Dict[str, Any]]:
    sym = str(symbol or "").strip()
    if not (len(sym) == 6 and sym.isalnum()):
        return []
    url = (
        f"https://api.stock.naver.com/chart/domestic/item/{sym}/minute"
        f"?startDateTime={start_dt}&endDateTime={end_dt}"
    )
    req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            raw = resp.read().decode("utf-8", errors="ignore")
        data = json.loads(raw)
        return data if isinstance(data, list) else []
    except Exception:
        return []


def _correct_via_minute_bars(symbol: str, df: pd.DataFrame, timeout: float = 6.0) -> pd.DataFrame:
    if df is None or len(df) < 2:
        return df
    dates = pd.DatetimeIndex(pd.to_datetime(df["date"]))
    last_date_str = dates[-1].strftime("%Y%m%d")
    prev_date_str = dates[-2].strftime("%Y%m%d")
    bars = _fetch_krx_regular_minute_bars(
        symbol=symbol,
        start_dt=f"{prev_date_str}1500",
        end_dt=f"{last_date_str}1531",
        timeout=timeout,
    )
    if not bars:
        return df

    prev_reg, last_reg = [], []
    for b in bars:
        ldt = str(b.get("localDateTime", "")).strip()
        if len(ldt) < 14:
            continue
        d_part, t_part = ldt[:8], ldt[8:14]
        if not ("090000" <= t_part <= "153000"):
            continue
        if d_part == prev_date_str:
            prev_reg.append(b)
        elif d_part == last_date_str:
            last_reg.append(b)

    if not last_reg and not prev_reg:
        return df

    out = df.copy()
    open_idx = out.columns.get_loc("open")
    high_idx = out.columns.get_loc("high")
    low_idx = out.columns.get_loc("low")
    close_idx = out.columns.get_loc("close")
    vol_idx = out.columns.get_loc("volume")

    if prev_reg:
        prev_c = float(prev_reg[-1].get("currentPrice", 0) or 0)
        if prev_c > 0:
            out.iat[-2, close_idx] = prev_c

    if last_reg:
        reg_open = float(last_reg[0].get("openPrice", 0) or 0)
        reg_high = max(float(b.get("highPrice", 0) or 0) for b in last_reg)
        low_vals = [float(b.get("lowPrice", 0) or 0) for b in last_reg if float(b.get("lowPrice", 0) or 0) > 0]
        reg_low = min(low_vals) if low_vals else 0.0
        reg_close = float(last_reg[-1].get("currentPrice", 0) or 0)
        reg_vol = int(sum(int(b.get("accumulatedTradingVolume", 0) or 0) for b in last_reg))

        if reg_close > 0 and reg_high > 0 and reg_low > 0:
            if reg_open > 0:
                out.iat[-1, open_idx] = reg_open
            out.iat[-1, high_idx] = reg_high
            out.iat[-1, low_idx] = reg_low
            out.iat[-1, close_idx] = reg_close
            if reg_vol > 0:
                out.iat[-1, vol_idx] = reg_vol

    return out


def correct_krx_regular_session_ohlcv(symbol: str, df: pd.DataFrame, timeout: float = 6.0) -> pd.DataFrame:
    """네이버 fchart 일봉의 애프터마켓 종가 혼입을 KRX 15:30 정규장 공식 종가로 보정"""
    if df is None or len(df) < 2:
        return df
    dates = pd.DatetimeIndex(pd.to_datetime(df["date"]))
    items = _fetch_krx_regular_daily_prices(symbol, size=min(100, max(len(df) + 5, 65)), timeout=timeout)

    if items:
        reg_map: Dict[str, Tuple[float, float]] = {}
        for it in items:
            d_str = str(it.get("tradingDateKst", "")).strip()
            if not d_str:
                continue
            try:
                reg_c = float(str(it.get("regularMarketClosingPrice", "") or "0").replace(",", ""))
                tot_c = float(str(it.get("closingPrice", "") or "0").replace(",", ""))
            except Exception:
                continue
            if reg_c > 0:
                reg_map[d_str] = (reg_c, tot_c)

        if reg_map:
            out = df.copy()
            close_idx = out.columns.get_loc("close")
            high_idx = out.columns.get_loc("high")
            low_idx = out.columns.get_loc("low")
            matched = 0
            last_date_matched = False
            last_idx = len(out) - 1

            for i in range(len(out)):
                d_key = dates[i].strftime("%Y-%m-%d")
                if d_key not in reg_map:
                    continue
                reg_c, tot_c = reg_map[d_key]
                ref_tot_c = float(out.iat[i, close_idx])
                if tot_c > 0 and ref_tot_c > 0:
                    adj_factor = ref_tot_c / tot_c
                    adj_reg_c = reg_c if (0.995 <= adj_factor <= 1.005) else round(reg_c * adj_factor, 2)
                else:
                    adj_reg_c = reg_c

                out.iat[i, close_idx] = adj_reg_c
                if float(out.iat[i, high_idx]) < adj_reg_c:
                    out.iat[i, high_idx] = adj_reg_c
                if float(out.iat[i, low_idx]) > adj_reg_c:
                    out.iat[i, low_idx] = adj_reg_c
                matched += 1
                if i == last_idx:
                    last_date_matched = True

            if matched > 0:
                if not last_date_matched:
                    out = _correct_via_minute_bars(symbol, out, timeout=timeout)
                return out

    return _correct_via_minute_bars(symbol, df, timeout=timeout)


def fetch_daily_chart_naver(
    symbol: str,
    days: int = 65,
    target_date: Optional[str] = None,
    timeout: float = 6.0,
) -> pd.DataFrame:
    """네이버 금융 fchart XML 일봉 수집 + 개장전 더미 제거 + KRX 15:30 정규장 공식 종가 보정"""
    url = f"https://fchart.stock.naver.com/sise.nhn?symbol={symbol}&timeframe=day&count={days}&requestType=0"
    req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
    try:
        with urllib.request.urlopen(req, timeout=timeout) as r:
            xml_data = r.read().decode("cp949", errors="ignore")
        root = ET.fromstring(xml_data)
        records = []
        for item in root.findall(".//item"):
            parts = item.attrib.get("data", "").split("|")
            if len(parts) >= 5:
                records.append({
                    "date": pd.to_datetime(parts[0], format="%Y%m%d"),
                    "open": float(parts[1]),
                    "high": float(parts[2]),
                    "low": float(parts[3]),
                    "close": float(parts[4]),
                    "volume": int(parts[5]) if len(parts) > 5 else 0,
                })
        if not records:
            return pd.DataFrame()
        df = pd.DataFrame(records).sort_values(by="date").reset_index(drop=True)

        # target_date가 지정된 경우 해당 일자까지만 슬라이싱
        if target_date:
            cutoff = pd.Timestamp(target_date[:10])
            df = df[df["date"] <= cutoff].reset_index(drop=True)
            if df.empty:
                return df

        # 장 시작 전(09:00 이전) 또는 거래량 0 당일 더미 캔들 제거
        now_kst = get_now_kst()
        if len(df) >= 2:
            last_date = df["date"].iloc[-1]
            last_vol = int(df["volume"].iloc[-1] or 0)
            if last_date.date() >= now_kst.date() and (last_vol == 0 or now_kst.time() < dt_time(9, 0)):
                df = df.iloc[:-1].reset_index(drop=True)

        # 전 구간 KRX 15:30 정규장 공식 종가 보정
        if len(df) >= 2:
            df = correct_krx_regular_session_ohlcv(symbol, df, timeout=timeout)

        return apply_technical_indicators(df)
    except Exception:
        return pd.DataFrame()


# ================================================================================
# 3. 기술적 지표 산출 (core/data/indicators.py 1:1 이식)
# ================================================================================
def apply_technical_indicators(df: pd.DataFrame) -> pd.DataFrame:
    if df is None or df.empty:
        return df
    df = df.copy()

    # SMA 5, 20, 60
    for period in (5, 20, 60):
        df[f"sma_{period}"] = df["close"].rolling(window=period).mean()

    # RSI 14
    delta = df["close"].diff()
    gain = delta.clip(lower=0)
    loss = -1 * delta.clip(upper=0)
    avg_gain = gain.rolling(window=14, min_periods=14).mean()
    avg_loss = loss.rolling(window=14, min_periods=14).mean()
    rs = avg_gain / avg_loss.replace(0, np.nan)
    df["rsi_14"] = (100 - (100 / (1 + rs))).fillna(50.0)

    # Bollinger Bands (20, 2.0)
    bb_mid = df["close"].rolling(window=20).mean()
    bb_std = df["close"].rolling(window=20).std()
    df["bb_middle"] = bb_mid
    df["bb_upper"] = bb_mid + (bb_std * 2.0)
    df["bb_lower"] = bb_mid - (bb_std * 2.0)

    # Noise Ratio & 20-day rolling mean (clamped 0.3~0.7)
    high_low = df["high"] - df["low"]
    body = (df["close"] - df["open"]).abs()
    noise = np.where(high_low > 0, 1.0 - (body / high_low), 0.5)
    df["noise_ratio"] = np.clip(noise, 0.0, 1.0)
    noise_ma = df["noise_ratio"].rolling(window=20, min_periods=1).mean().fillna(0.5)
    df["noise_ma_20"] = np.clip(noise_ma, 0.3, 0.7)

    # Volatility Breakout Target (Dynamic K = prev noise_ma_20)
    df["range"] = df["high"] - df["low"]
    df["prev_range"] = df["range"].shift(1)
    effective_k = df["noise_ma_20"].shift(1).fillna(0.5)
    df["breakout_target"] = df["open"] + (df["prev_range"] * effective_k)

    # ATR 14 & ATR %
    prev_close = df["close"].shift(1)
    tr = pd.concat(
        [
            (df["high"] - df["low"]).abs(),
            (df["high"] - prev_close).abs(),
            (df["low"] - prev_close).abs(),
        ],
        axis=1,
    ).max(axis=1)
    df["atr_14"] = tr.rolling(window=14, min_periods=1).mean()
    df["atr_pct_14"] = np.where(df["close"] > 0, (df["atr_14"] / df["close"]) * 100.0, 0.0)

    return df


# ================================================================================
# 4. EOD 7대 게이트 검증 및 100점 모멘텀 스코어링 (overheat_gate.py + screen_to_watchlist.py 1:1 이식)
# ================================================================================
def extract_eod_metrics(df: pd.DataFrame) -> Dict[str, Any]:
    last_row = df.iloc[-1]
    prev_row = df.iloc[-2] if len(df) >= 2 else last_row

    curr_price = float(last_row.get("close", 0.0) or 0.0)
    high_price = float(last_row.get("high", curr_price) or curr_price)
    eff_vol = int(last_row.get("volume", 0) or 0)
    prev_close = float(prev_row.get("close", curr_price) or curr_price)
    change_rate = ((curr_price - prev_close) / prev_close) * 100.0 if prev_close > 0 and curr_price > 0 else 0.0
    high_drop_pct = ((high_price - curr_price) / high_price) * 100.0 if high_price > 0 and curr_price > 0 else 0.0

    ret_5d_pct: Optional[float] = None
    if len(df) >= 6 and curr_price > 0:
        c_5d = float(df.iloc[-6].get("close", 0.0) or 0.0)
        if c_5d > 0:
            ret_5d_pct = ((curr_price - c_5d) / c_5d) * 100.0

    bb_pct_b: Optional[float] = None
    bb_headroom_pct: Optional[float] = None
    bb_bandwidth_pct: Optional[float] = None
    bb_up_raw = last_row.get("bb_upper")
    bb_lo_raw = last_row.get("bb_lower")
    bb_mid_raw = last_row.get("bb_middle")
    if pd.notna(bb_up_raw) and pd.notna(bb_lo_raw):
        bb_up = float(bb_up_raw)
        bb_lo = float(bb_lo_raw)
        bb_mid = float(bb_mid_raw) if pd.notna(bb_mid_raw) and float(bb_mid_raw) > 0 else ((bb_up + bb_lo) / 2.0)
        if bb_up > bb_lo and bb_up > 0 and curr_price > 0:
            bb_pct_b = ((curr_price - bb_lo) / (bb_up - bb_lo)) * 100.0
            bb_headroom_pct = ((bb_up - curr_price) / curr_price) * 100.0
            if bb_mid > 0:
                bb_bandwidth_pct = ((bb_up - bb_lo) / bb_mid) * 100.0

    atr_raw = last_row.get("atr_pct_14")
    atr_pct_14 = float(atr_raw) if pd.notna(atr_raw) else 0.0
    noise_raw = last_row.get("noise_ma_20")
    noise_ma_20: Optional[float] = float(noise_raw) if pd.notna(noise_raw) else None

    sma_5 = float(last_row.get("sma_5")) if pd.notna(last_row.get("sma_5")) else 0.0
    sma_20 = float(last_row.get("sma_20")) if pd.notna(last_row.get("sma_20")) else 0.0
    sma_60 = float(last_row.get("sma_60")) if pd.notna(last_row.get("sma_60")) else 0.0
    rsi_14 = float(last_row.get("rsi_14")) if pd.notna(last_row.get("rsi_14")) else 50.0
    breakout_target = float(last_row.get("breakout_target")) if pd.notna(last_row.get("breakout_target")) else 0.0

    curr_turnover = curr_price * float(eff_vol)
    tail20 = df.tail(20)
    avg20_turnover = float((tail20["close"].astype(float) * tail20["volume"].astype(float)).mean()) if not tail20.empty else curr_turnover

    return {
        "curr_price": curr_price,
        "prev_close": prev_close,
        "change_rate": change_rate,
        "high_drop_pct": high_drop_pct,
        "ret_5d_pct": ret_5d_pct,
        "bb_pct_b": bb_pct_b,
        "bb_headroom_pct": bb_headroom_pct,
        "bb_bandwidth_pct": bb_bandwidth_pct,
        "atr_pct_14": atr_pct_14,
        "noise_ma_20": noise_ma_20,
        "sma_5": sma_5,
        "sma_20": sma_20,
        "sma_60": sma_60,
        "rsi_14": rsi_14,
        "breakout_target": breakout_target,
        "curr_turnover": curr_turnover,
        "avg20_turnover": avg20_turnover,
        "effective_volume": eff_vol,
    }


def is_bb_overheated_eod(
    bb_pct_b: Optional[float],
    bb_headroom_pct: Optional[float],
    ret_5d_pct: Optional[float],
    bb_bandwidth_pct: Optional[float],
    change_rate: float,
) -> Tuple[bool, str]:
    if bb_pct_b is None or bb_headroom_pct is None:
        return False, ""
    is_saturated = (
        float(bb_pct_b) >= TOP100_CONFIG["bb_overheat_pct_b"]
        or float(bb_headroom_pct) < TOP100_CONFIG["bb_overheat_min_headroom_pct"]
    )
    if not is_saturated:
        return False, ""

    ctx_reasons = []
    if ret_5d_pct is not None and float(ret_5d_pct) >= 8.0:
        ctx_reasons.append(f"5일누적 {float(ret_5d_pct):+.1f}%>=+8%")
    if bb_bandwidth_pct is not None and float(bb_bandwidth_pct) >= 25.0:
        ctx_reasons.append(f"확장밴드폭 {float(bb_bandwidth_pct):.1f}%>=25%")
    if float(change_rate) >= 5.0:
        ctx_reasons.append(f"당일 {float(change_rate):+.1f}%>=+5%")
    if ctx_reasons:
        return True, ", ".join(ctx_reasons)
    return False, ""


def check_eod_eligibility(df: pd.DataFrame) -> Tuple[bool, str, Dict[str, Any]]:
    if df is None or len(df) < 5:
        return False, "차트 데이터 부족", {}
    m = extract_eod_metrics(df)
    if m["curr_price"] <= 0 or m["effective_volume"] <= 0:
        return False, "거래량 전무", m

    curr_price = m["curr_price"]
    change_rate = m["change_rate"]

    # 1. 유동성 (마감 >= 50억 AND 20일 평균 >= 30억)
    if m["curr_turnover"] < TOP100_CONFIG["min_daily_turnover"] or m["avg20_turnover"] < TOP100_CONFIG["screening_min_avg20_turnover"]:
        return False, "거래대금 미달", m

    # 2. 5일 누적 과열 (>= +12%)
    ret_5d_pct = m["ret_5d_pct"]
    if ret_5d_pct is not None and ret_5d_pct >= TOP100_CONFIG["screening_max_5d_return_pct"]:
        return False, "5일 누적 과열", m

    # 3. 볼린저밴드 상단 포화 + 과열/확장 복합 차단
    bb_oh, _ = is_bb_overheated_eod(
        m["bb_pct_b"], m["bb_headroom_pct"], ret_5d_pct, m["bb_bandwidth_pct"], change_rate
    )
    if bb_oh:
        return False, "BB 상단 포화 과열", m

    # 4. 당일 단일 급등 소진 (+8% 초과 또는 ATR 동적 상한 초과)
    max_1d = TOP100_CONFIG["screening_max_1d_return_pct"]
    if change_rate > max_1d:
        return False, "당일 단일 급등 소진", m
    atr_pct_14 = m["atr_pct_14"]
    if TOP100_CONFIG["enable_atr_daily_gain_cap"] and atr_pct_14 > 0:
        dyn_cap = min(max_1d, max(TOP100_CONFIG["atr_daily_gain_cap_min_pct"], TOP100_CONFIG["atr_daily_gain_cap_multiplier"] * atr_pct_14))
        if change_rate > dyn_cap:
            return False, "ATR 변동성 과열", m

    # 5. 고점 피뢰침 윗꼬리 (-3% 이상 반락)
    if m["high_drop_pct"] >= TOP100_CONFIG["minute_climax_high_drop_pct"]:
        return False, "고점 피뢰침 반락", m

    # 6. 20일 평균 노이즈 (> 0.68)
    noise_ma_20 = m["noise_ma_20"]
    if noise_ma_20 is not None and noise_ma_20 > TOP100_CONFIG["screening_max_noise_ratio"]:
        return False, "고노이즈 휩소", m

    # 7. 양봉 및 추세·모멘텀 트리거
    if change_rate <= 0:
        return False, "당일 음봉/하락", m

    sma_5 = m["sma_5"]
    sma_20 = m["sma_20"]
    rsi_14 = m["rsi_14"]
    breakout_target = m["breakout_target"]

    tail_parts = []
    if ret_5d_pct is not None:
        tail_parts.append(f"5일 {ret_5d_pct:+.1f}%")
    if m["bb_headroom_pct"] is not None:
        tail_parts.append(f"BB여력 {m['bb_headroom_pct']:+.1f}%")
    if noise_ma_20 is not None:
        tail_parts.append(f"노이즈 {noise_ma_20:.2f}")
    tail_info = (", " + ", ".join(tail_parts)) if tail_parts else ""

    if breakout_target > 0 and curr_price >= breakout_target:
        return True, f"변동성 돌파 달성 (등락률 {change_rate:+.2f}%, 목표가 {breakout_target:,.0f}원 돌파{tail_info})", m

    if sma_5 > 0 and sma_20 > 0 and sma_5 >= sma_20 and curr_price >= sma_20 and change_rate >= 1.0:
        return True, f"정배열 상승 모멘텀 (등락률 {change_rate:+.2f}%, 5일선 >= 20일선{tail_info})", m

    if rsi_14 <= 35.0 and change_rate >= 1.0:
        return True, f"과매도권 기술적 반등 (RSI {rsi_14:.1f}, 등락률 {change_rate:+.2f}%{tail_info})", m

    if change_rate >= 2.0 and sma_5 > 0 and curr_price >= sma_5:
        return True, f"당일 강세 모멘텀 발생 (등락률 {change_rate:+.2f}%, 5일선 상회{tail_info})", m

    return False, "횡보/비추세 구간", m


def calculate_momentum_score(item: Dict[str, Any]) -> float:
    price = float(item.get("price", 0.0) or 0.0)
    target = float(item.get("breakout_target", 0.0) or 0.0)
    chg = float(item.get("change_rate", 0.0) or 0.0)
    turnover = float(item.get("turnover_eok", 0.0) or 0.0)
    sma_5 = float(item.get("sma_5", 0.0) or 0.0)
    sma_20 = float(item.get("sma_20", 0.0) or 0.0)

    # 1-A. 돌파 점수 (20점)
    if target > 0 and price >= target and chg > 0:
        bo_score = 20.0
    elif target > 0 and chg > 0:
        bo_score = max(4.0, min(16.0, ((price / target) * 20.0) - 4.0))
    else:
        bo_score = 0.0

    # 1-B. 추세 건전도 점수 (15점)
    if sma_5 > 0 and sma_20 > 0 and sma_5 >= sma_20 and price >= sma_20 and chg > 0:
        trend_score = 15.0
    elif sma_20 > 0 and price >= sma_20 and chg > 0:
        trend_score = 9.0
    elif chg > 0:
        trend_score = 4.0
    else:
        trend_score = 0.0

    # 2. 상대 수급 폭발도 RVOL (25점)
    vol_surge_pct = float(item.get("vol_surge_pct", 100.0) or 100.0)
    if vol_surge_pct >= 200.0:
        vol_score = 25.0
    elif vol_surge_pct >= 150.0:
        vol_score = 20.0
    elif vol_surge_pct >= 100.0:
        vol_score = 15.0
    elif vol_surge_pct >= 80.0:
        vol_score = 10.0
    else:
        vol_score = 5.0

    # 3. T+1 잔여 여력 & 저노이즈 품질 (20점)
    ret_5d_pct = item.get("ret_5d_pct")
    bb_pct_b = item.get("bb_pct_b")
    bb_headroom_pct = item.get("bb_headroom_pct")
    bb_bandwidth_pct = item.get("bb_bandwidth_pct")
    noise_ma_20 = item.get("noise_ma_20")

    is_extended_bb_ctx = (
        (ret_5d_pct is not None and float(ret_5d_pct) >= 8.0)
        or (bb_bandwidth_pct is not None and float(bb_bandwidth_pct) >= 25.0)
        or (chg >= 5.0)
    )

    if chg > 0:
        eff_headroom = float(bb_headroom_pct) if bb_headroom_pct is not None else 4.0
        if eff_headroom >= 4.0:
            headroom_score = 12.0
        elif not is_extended_bb_ctx and ((bb_pct_b is not None and float(bb_pct_b) >= 85.0) or eff_headroom < 1.5):
            headroom_score = 10.0
        elif eff_headroom <= 1.5:
            headroom_score = 0.0
        else:
            headroom_score = ((eff_headroom - 1.5) / 2.5) * 12.0

        eff_noise = float(noise_ma_20) if noise_ma_20 is not None else 0.50
        if eff_noise <= 0.50:
            noise_score = 8.0
        elif eff_noise >= 0.68:
            noise_score = 0.0
        else:
            noise_score = ((0.68 - eff_noise) / 0.18) * 8.0
    else:
        headroom_score = 0.0
        noise_score = 0.0

    # 4. 거래대금 유동성 (20점)
    if turnover >= 1000.0:
        to_score = 20.0
    elif turnover >= 500.0:
        to_score = 16.0
    elif turnover >= 200.0:
        to_score = 12.0
    elif turnover >= 100.0:
        to_score = 8.0
    else:
        to_score = 4.0

    # 5. T+1 과열 위험 감점 (최대 -25점)
    penalty = 0.0
    if ret_5d_pct is not None and float(ret_5d_pct) > 8.0:
        penalty += min(10.0, ((float(ret_5d_pct) - 8.0) / 4.0) * 10.0)
    if bb_pct_b is not None and float(bb_pct_b) > 85.0 and is_extended_bb_ctx:
        penalty += min(8.0, ((float(bb_pct_b) - 85.0) / 10.0) * 8.0)
    if chg > 4.5:
        penalty += min(7.0, ((chg - 4.5) / 3.5) * 7.0)

    total = bo_score + trend_score + vol_score + headroom_score + noise_score + to_score - penalty
    return round(max(0.0, min(100.0, total)), 1)


# ================================================================================
# 5. 전체 파이프라인 실행 (시총500 수집 -> 병렬 퀀트 스크리닝 -> TOP100 엑셀 저장)
# ================================================================================
def _evaluate_single_stock(
    s_item: Dict[str, Any],
    target_date: Optional[str],
    timeout: float,
) -> Optional[Dict[str, Any]]:
    symbol = s_item["symbol"]
    df = fetch_daily_chart_naver(symbol, days=65, target_date=target_date, timeout=timeout)
    if df.empty or len(df) < 5:
        return None

    passed, reason, m = check_eod_eligibility(df)
    if not passed:
        return None

    curr_price = m["curr_price"]
    vol = m["effective_volume"]
    turnover_eok = (curr_price * vol) / 100_000_000.0
    vol_5d_avg = float(df["volume"].tail(5).mean()) if len(df) >= 5 else float(vol)
    vol_surge_pct = (vol / vol_5d_avg * 100.0) if vol_5d_avg > 0 else 100.0

    cand = {
        "symbol": symbol,
        "name": s_item["name"],
        "market": s_item["market"],
        "marcap": s_item["marcap"],
        "reason": reason,
        "price": curr_price,
        "change_rate": m["change_rate"],
        "volume": vol,
        "turnover_eok": turnover_eok,
        "vol_surge_pct": vol_surge_pct,
        "rsi": m["rsi_14"],
        "breakout_target": m["breakout_target"],
        "sma_5": m["sma_5"],
        "sma_20": m["sma_20"],
        "ret_5d_pct": m["ret_5d_pct"],
        "bb_pct_b": m["bb_pct_b"],
        "bb_headroom_pct": m["bb_headroom_pct"],
        "bb_bandwidth_pct": m["bb_bandwidth_pct"],
        "atr_pct_14": m["atr_pct_14"],
        "noise_ma_20": m["noise_ma_20"],
    }
    cand["score"] = calculate_momentum_score(cand)
    return cand


def candidates_to_top100_df(candidates: List[Dict[str, Any]]) -> pd.DataFrame:
    """정렬된 후보 리스트를 YYYY-MM-DD_TOP100.xlsx 템플릿 21컬럼 DataFrame으로 변환"""
    rows = []
    for idx, item in enumerate(candidates, start=1):
        ret_5d = item.get("ret_5d_pct")
        bb_pct_b = item.get("bb_pct_b")
        bb_headroom = item.get("bb_headroom_pct")
        atr_pct = item.get("atr_pct_14")
        noise_val = item.get("noise_ma_20")
        marcap_val = item.get("marcap")

        rows.append({
            "순번": idx,
            "종목코드": str(item["symbol"]).zfill(6),
            "종목명": item["name"],
            "시장": item.get("market", ""),
            "시가총액": int(marcap_val) if marcap_val is not None else None,
            "1차 선정 사유": item["reason"],
            "현재가(원)": item["price"],
            "등락률(%)": float(item["change_rate"]) / 100.0,
            "거래대금(억원)": round(float(item.get("turnover_eok", 0.0)), 1),
            "거래량(주)": int(item["volume"]),
            "변동성돌파목표가": round(float(item["breakout_target"]), 0),
            "RSI(14)": round(float(item["rsi"]), 1),
            "5일이평": round(float(item["sma_5"]), 0),
            "20일이평": round(float(item["sma_20"]), 0),
            "모멘텀점수": float(item.get("score", 0.0)),
            "선정구분": "A/AK시트 (Top 50)" if idx <= 50 else "50위 밖 참고",
            "5일누적(%)": (float(ret_5d) / 100.0) if ret_5d is not None else None,
            "BB %B(%)": round(float(bb_pct_b), 1) if bb_pct_b is not None else None,
            "BB상단여력(%)": (float(bb_headroom) / 100.0) if bb_headroom is not None else None,
            "ATR(14)%": (float(atr_pct) / 100.0) if atr_pct is not None and float(atr_pct) > 0 else None,
            "노이즈(20일)": round(float(noise_val), 2) if noise_val is not None else None,
        })
    return pd.DataFrame(rows, columns=TOP100_COLUMNS)


def run_top100_and_universes(
    target_date: Optional[str] = None,
    universe_size: int = TOP100_CONFIG["universe_size"],
    max_workers: int = TOP100_CONFIG["max_workers"],
) -> Tuple[pd.DataFrame, Dict[str, pd.DataFrame], Dict[str, Any]]:
    """
    KRX 시장 유니버스 3종(KOSPI200, KOSDAQ150, 시총상위500)과
    시총상위 500 퀀트 모멘텀(TOP100) 스크리닝을 한 번에 실행해 반환합니다.
    """
    t0 = time.time()
    run_date = target_date[:10] if target_date else get_latest_expected_trading_day()
    started_at = get_now_kst().strftime("%Y-%m-%d %H:%M:%S KST")

    print(f"  [TOP100] 1단계: KRX 유니버스 3종(KOSPI200/KOSDAQ150/시총상위500) 수집 중...", flush=True)
    universe, universe_dfs, source_desc = fetch_market_universes(universe_size=universe_size, target_date=run_date)
    print(
        f"  [TOP100] 유니버스 확보 완료: KOSPI200={len(universe_dfs['KOSPI200'])}, "
        f"KOSDAQ150={len(universe_dfs['KOSDAQ150'])}, 시총상위500={len(universe_dfs['시총상위500'])} ({source_desc})",
        flush=True,
    )

    print(f"  [TOP100] 2단계: {len(universe)}종목 일봉(KRX 15:30 정규장 보정) 및 7대 게이트 스크리닝 중 (workers={max_workers})...", flush=True)
    candidates: List[Dict[str, Any]] = []
    errors = 0
    done_cnt = 0
    timeout = float(TOP100_CONFIG["http_timeout"])

    with ThreadPoolExecutor(max_workers=max_workers) as ex:
        fut_map = {
            ex.submit(_evaluate_single_stock, item, run_date, timeout): item
            for item in universe
        }
        for fut in as_completed(fut_map):
            done_cnt += 1
            try:
                res = fut.result()
                if res is not None:
                    candidates.append(res)
            except Exception:
                errors += 1
            if done_cnt % 100 == 0 or done_cnt == len(universe):
                print(f"  [TOP100] 진행 {done_cnt}/{len(universe)} | 통과 {len(candidates)}종목", flush=True)

    # 모멘텀 점수 내림차순 (동점 시 거래대금 내림차순)
    candidates.sort(key=lambda x: (x.get("score", 0.0), x.get("turnover_eok", 0.0)), reverse=True)
    df_top100 = candidates_to_top100_df(candidates)

    elapsed = round(time.time() - t0, 1)
    finished_at = get_now_kst().strftime("%Y-%m-%d %H:%M:%S KST")
    top50_cnt = min(50, len(candidates))

    meta = {
        "status": "ok",
        "sheet": "TOP100",
        "label": "시총상위500 퀀트 모멘텀",
        "date": run_date,
        "universe_count": len(universe),
        "universe_source": source_desc,
        "universe_counts": {k: int(len(v)) for k, v in universe_dfs.items()},
        "count": len(candidates),
        "top50_count": top50_cnt,
        "errors": errors,
        "started_at": started_at,
        "finished_at": finished_at,
        "elapsed_sec": elapsed,
        "error": None,
    }
    print(f"  [TOP100] ✅ 완료: 통과 {len(candidates)}종목 (Top50 {top50_cnt}건) | {elapsed}초", flush=True)
    return df_top100, universe_dfs, meta


def run_top100_dataframe(
    target_date: Optional[str] = None,
    universe_size: int = TOP100_CONFIG["universe_size"],
    max_workers: int = TOP100_CONFIG["max_workers"],
) -> Tuple[pd.DataFrame, Dict[str, Any]]:
    """하위 호환 래퍼"""
    df_top100, _, meta = run_top100_and_universes(
        target_date=target_date,
        universe_size=universe_size,
        max_workers=max_workers,
    )
    return df_top100, meta


def main():
    parser = argparse.ArgumentParser(description="Top-500 Quant Momentum Screener (TOP100 Sheet)")
    parser.add_argument("--date", default=None, help="Target date YYYY-MM-DD (default: latest expected KRX trading day)")
    parser.add_argument("--universe-size", type=int, default=TOP100_CONFIG["universe_size"], help="Universe size (default: 500)")
    parser.add_argument("--workers", type=int, default=TOP100_CONFIG["max_workers"], help="Thread pool workers (default: 6)")
    args = parser.parse_args()

    df, meta = run_top100_dataframe(
        target_date=args.date,
        universe_size=args.universe_size,
        max_workers=args.workers,
    )
    print(json.dumps(meta, ensure_ascii=False, indent=2))
    if not df.empty:
        print(df[["순번", "종목코드", "종목명", "시장", "모멘텀점수", "선정구분"]].head(10).to_string(index=False))


if __name__ == "__main__":
    main()
