# -*- coding: utf-8 -*-
"""
worker_adapter.py
개별 스크리닝 앱(6개 중 1개)을 독립 서브프로세스로 실행하여
모듈 이름 충돌(screener.py, data_loader.py 등)과 메모리 누수를 원천 차단합니다.
"""

import sys
import os

# Python 3.12+ pkg_resources 호환성 shim (가이드 05 준수)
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

import argparse
import json
import traceback
from pathlib import Path
import pandas as pd


def clean_ticker_code(val) -> str:
    s = str(val).strip()
    if s.endswith(".KS") or s.endswith(".KQ"):
        s = s[:-3]
    if s.endswith(".0") and s[:-2].isdigit():
        s = s[:-2]
    if s.isdigit():
        return s.zfill(6)
    return s


def run_cup_with_handle(app_dir: Path) -> pd.DataFrame:
    from tickers import get_krx_tickers
    from screener import run_screening_task

    params = {
        "min_cup_width": 35,
        "max_cup_width": 220,
        "min_cup_depth": 0.12,
        "max_cup_depth": 0.35,
        "min_handle_width": 5,
        "max_handle_width": 30,
        "max_handle_depth": 0.12,
        "breakout_vol_factor": 1.5,
        "prior_trend_gain": 0.30,
        "breakout_window": 5,
        "apply_stage2": True,
    }

    frames = []
    for market in ["KOSPI", "KOSDAQ"]:
        tickers_df = get_krx_tickers(market, scope="top200", min_marcap_eok=5000)
        if tickers_df is None or tickers_df.empty:
            continue
        df_screened = run_screening_task(
            tickers_df=tickers_df,
            params=params,
            rs_rating_thresh=85,
            max_workers=24,
        )
        if df_screened is None or df_screened.empty:
            continue
        df_final = df_screened.copy()
        if "market" not in df_final.columns and "시장" in tickers_df.columns:
            m_map = dict(zip(tickers_df["ticker"], tickers_df["시장"]))
            df_final["market"] = df_final["symbol"].map(m_map).fillna(market)
        elif "market" not in df_final.columns:
            df_final["market"] = market
        if "marcap" not in df_final.columns and "시가총액_억원" in tickers_df.columns:
            c_map = dict(zip(tickers_df["ticker"], tickers_df["시가총액_억원"]))
            df_final["marcap"] = df_final["symbol"].map(c_map).fillna(0)
        if "price" not in df_final.columns and "breakout_price" in df_final.columns:
            df_final["price"] = df_final["breakout_price"]
        frames.append(df_final)

    excel_cols = [
        "코드/티커", "종목명", "시장", "시가총액(억)", "RS Rating", "현재가",
        "돌파 감지일", "돌파 가격", "컵 깊이(%)", "핸들 깊이(%)",
        "컵 기간(일)", "핸들 기간(일)", "거래량 비율",
        "Peak A 날짜", "Peak A 가격", "Valley B 날짜", "Valley B 가격",
        "Peak C 날짜", "Peak C 가격", "Valley D 날짜", "Valley D 가격",
    ]
    if not frames:
        return pd.DataFrame(columns=excel_cols)

    df_excel = pd.concat(frames, ignore_index=True)
    df_excel["코드/티커"] = df_excel["symbol"].apply(clean_ticker_code)
    df_excel = df_excel.rename(columns={
        "name": "종목명",
        "market": "시장",
        "marcap": "시가총액(억)",
        "rs_rating": "RS Rating",
        "price": "현재가",
        "breakout_date": "돌파 감지일",
        "breakout_price": "돌파 가격",
        "cup_depth_pct": "컵 깊이(%)",
        "handle_depth_pct": "핸들 깊이(%)",
        "cup_width_days": "컵 기간(일)",
        "handle_width_days": "핸들 기간(일)",
        "volume_increase_ratio": "거래량 비율",
        "peak_a_date": "Peak A 날짜",
        "peak_a_price": "Peak A 가격",
        "valley_b_date": "Valley B 날짜",
        "valley_b_price": "Valley B 가격",
        "peak_c_date": "Peak C 날짜",
        "peak_c_price": "Peak C 가격",
        "valley_d_date": "Valley D 날짜",
        "valley_d_price": "Valley D 가격",
    })
    for c in excel_cols:
        if c not in df_excel.columns:
            df_excel[c] = None
    df_excel = df_excel[excel_cols].copy()

    int_cols = [
        "시가총액(억)", "RS Rating", "현재가", "돌파 가격", "컵 기간(일)", "핸들 기간(일)",
        "Peak A 가격", "Valley B 가격", "Peak C 가격", "Valley D 가격",
    ]
    for col in int_cols:
        df_excel[col] = pd.to_numeric(df_excel[col], errors="coerce").round().astype("Int64")
    for col in ["컵 깊이(%)", "핸들 깊이(%)", "거래량 비율"]:
        df_excel[col] = pd.to_numeric(df_excel[col], errors="coerce").round(2)

    return df_excel


def run_mark_minervini(app_dir: Path) -> pd.DataFrame:
    from data_loader import get_stock_list
    from screener import run_screening_task_2pass

    frames = []
    for market_code, market_label in [("KS", "KOSPI"), ("KQ", "KOSDAQ")]:
        stock_df = get_stock_list(market_code, scope="top200", min_marcap_eok=5000)
        if stock_df is None or stock_df.empty:
            continue
        screened_res, _rs_ratings = run_screening_task_2pass(
            stock_list_df=stock_df,
            apply_vcp=True,
            rs_rating_thresh=85,
            vcp_amp_limit=0.10,
            vol_dryup_ratio=0.80,
            breakout_pct=0.95,
            max_workers=24,
        )
        if screened_res is None or screened_res.empty:
            continue
        df_part = screened_res.copy()
        if "market" not in df_part.columns and "market" in stock_df.columns:
            m_map = dict(zip(stock_df["ticker"], stock_df["market"]))
            df_part["market"] = df_part["Ticker"].map(m_map).fillna(market_label)
        elif "market" not in df_part.columns:
            df_part["market"] = market_label
        if "marcap" not in df_part.columns and "marcap" in stock_df.columns:
            c_map = dict(zip(stock_df["ticker"], stock_df["marcap"]))
            df_part["marcap"] = df_part["Ticker"].map(c_map).fillna(0)
        elif "marcap" not in df_part.columns:
            df_part["marcap"] = 0
        frames.append(df_part)

    excel_cols = [
        "코드/티커", "종목명", "시장", "시가총액(억)", "현재가",
        "상대강도(RS)", "마지막진폭(Amp1)", "신고가대비(%)", "신저가대비(%)",
        "50일 이평", "150일 이평", "200일 이평", "52주 최고가", "52주 최저가",
    ]
    if not frames:
        return pd.DataFrame(columns=excel_cols)

    df_excel = pd.concat(frames, ignore_index=True)
    df_excel["코드/티커"] = df_excel["Ticker"].apply(clean_ticker_code)
    df_excel = df_excel.rename(columns={
        "Name": "종목명",
        "market": "시장",
        "marcap": "시가총액(억)",
        "Current_Price": "현재가",
        "RS_Rating": "상대강도(RS)",
        "VCP_Amp1": "마지막진폭(Amp1)",
        "Pct_Below_High": "신고가대비(%)",
        "Pct_Above_Low": "신저가대비(%)",
        "MA_50": "50일 이평",
        "MA_150": "150일 이평",
        "MA_200": "200일 이평",
        "52W_High": "52주 최고가",
        "52W_Low": "52주 최저가",
    })
    for c in excel_cols:
        if c not in df_excel.columns:
            df_excel[c] = None
    df_excel = df_excel[excel_cols].copy()

    int_cols = ["시가총액(억)", "현재가", "50일 이평", "150일 이평", "200일 이평", "52주 최고가", "52주 최저가"]
    for col in int_cols:
        df_excel[col] = pd.to_numeric(df_excel[col], errors="coerce").round().astype("Int64")
    for col in ["신고가대비(%)", "신저가대비(%)", "마지막진폭(Amp1)"]:
        df_excel[col] = pd.to_numeric(df_excel[col], errors="coerce").round(2)

    return df_excel


def run_just_draw_the_line(app_dir: Path) -> pd.DataFrame:
    from tickers import get_krx_tickers
    from screener import run_screening_task

    frames = []
    for market in ["KOSPI", "KOSDAQ"]:
        tickers_df = get_krx_tickers(market, scope="top200", min_marcap_eok=5000)
        if tickers_df is None or tickers_df.empty:
            continue
        df_screened = run_screening_task(
            tickers_df=tickers_df,
            lookback_period=45,
            vol_ratio_thresh=1.5,
            apply_trend_template=True,
            breakout_window=3,
            rs_rating_thresh=85,
            max_workers=24,
        )
        if df_screened is None or df_screened.empty:
            continue
        df_final = df_screened.copy()
        if "market" not in df_final.columns and "시장" in tickers_df.columns:
            m_map = dict(zip(tickers_df["ticker"], tickers_df["시장"]))
            df_final["market"] = df_final["ticker"].map(m_map).fillna(market)
        elif "market" not in df_final.columns:
            df_final["market"] = market
        if "marcap" not in df_final.columns and "시가총액_억원" in tickers_df.columns:
            c_map = dict(zip(tickers_df["ticker"], tickers_df["시가총액_억원"]))
            df_final["marcap"] = df_final["ticker"].map(c_map).fillna(0)
        frames.append(df_final)

    excel_cols = [
        "코드/티커", "종목명", "시장", "시가총액(억)",
        "RS Rating", "현재가", "50일 MA", "150일 MA", "200일 MA",
        "52주 최고가", "52주 최저가", "거래량 비율", "돌파 감지일",
    ]
    if not frames:
        return pd.DataFrame(columns=excel_cols)

    df_excel = pd.concat(frames, ignore_index=True)
    df_excel["코드/티커"] = df_excel["ticker"].apply(clean_ticker_code)
    df_excel = df_excel.rename(columns={
        "name": "종목명",
        "market": "시장",
        "marcap": "시가총액(억)",
        "rs_rating": "RS Rating",
        "price": "현재가",
        "ma50": "50일 MA",
        "ma150": "150일 MA",
        "ma200": "200일 MA",
        "high_52w": "52주 최고가",
        "low_52w": "52주 최저가",
        "vol_ratio": "거래량 비율",
        "breakout_date": "돌파 감지일",
    })
    for c in excel_cols:
        if c not in df_excel.columns:
            df_excel[c] = None
    df_excel = df_excel[excel_cols].copy()

    int_cols = ["시가총액(억)", "RS Rating", "현재가", "50일 MA", "150일 MA", "200일 MA", "52주 최고가", "52주 최저가"]
    for col in int_cols:
        df_excel[col] = pd.to_numeric(df_excel[col], errors="coerce").round().astype("Int64")
    df_excel["거래량 비율"] = pd.to_numeric(df_excel["거래량 비율"], errors="coerce").round(2)

    return df_excel


def run_majors_net_buy(app_dir: Path, target_date_ymd: str) -> pd.DataFrame:
    from data_loader import get_nearest_business_day
    from screener import StockScreener

    target_bday = get_nearest_business_day(target_date_ymd)
    screener = StockScreener(target_date=target_bday, market="ALL")
    df_result = screener.screen(
        scope="코스피 200 / 코스닥 150",
        min_market_cap_krw=5000 * 100_000_000,
        min_turnover_5d_krw=100 * 100_000_000,
        accum_days=5,
        target_investor="외국인",
        min_accum_intensity=0.50,
        min_zscore=1.5,
        zscore_lookback_days=20,
        require_dual_buy=False,
    )

    excel_cols = [
        "ticker", "종목명", "시장", "시가총액(억)", "현재가",
        "5일평균거래대금(억)", "누적순매수대금(억)", "누적수급강도(%)",
        "당일순매수대금(억)", "당일수급지배력(%)", "ZScore",
        "외인순매수(억)", "기관순매수(억)", "양매수여부",
    ]
    if df_result is None or df_result.empty:
        return pd.DataFrame(columns=excel_cols)

    df_res = df_result.copy()
    if "ticker" not in df_res.columns:
        df_res = df_res.reset_index()
        first_col = df_res.columns[0]
        if first_col != "ticker":
            df_res = df_res.rename(columns={first_col: "ticker"})

    df_res["ticker"] = df_res["ticker"].apply(clean_ticker_code)
    if "시장" in df_res.columns:
        df_res["시장"] = df_res["시장"].replace({"코스피": "KOSPI", "코스닥": "KOSDAQ"})
    if "종가" in df_res.columns and "현재가" not in df_res.columns:
        df_res = df_res.rename(columns={"종가": "현재가"})

    for c in excel_cols:
        if c not in df_res.columns:
            df_res[c] = None
    return df_res[excel_cols].copy()


def run_pullback(app_dir: Path, target_date_iso: str) -> pd.DataFrame:
    from strategy_pullback import PULLBACK_PRESETS
    from engine import run_strategy_screening
    from excel_exporter import prepare_export_dataframe, EXPORT_HEADERS

    active_params = dict(PULLBACK_PRESETS["Type A (보수적·안정적 지지 반등)"])
    df_result = run_strategy_screening(
        market="전체 (ALL)",
        scope="코스피 200 / 코스닥 150",
        min_marcap_eok=5000,
        min_trading_val_eok=30,
        target_date_str=target_date_iso,
        params=active_params,
        max_workers=16,
    )
    if df_result is None or df_result.empty:
        return pd.DataFrame(columns=EXPORT_HEADERS)
    if "투자의견" in df_result.columns:
        df_result = df_result[df_result["투자의견"] != "관망/대기"].reset_index(drop=True)
    if df_result.empty:
        return pd.DataFrame(columns=EXPORT_HEADERS)
    return prepare_export_dataframe(df_result)


def run_multi_indicator_ensemble(app_dir: Path) -> pd.DataFrame:
    from engine import run_screening_task
    from excel_exporter import prepare_export_dataframe, EXPORT_HEADERS

    df_screened = run_screening_task(
        market="ALL",
        scope="index",
        min_score=45,
        min_marcap_eok=5000,
        max_workers=16,
    )
    if df_screened is None or df_screened.empty:
        return pd.DataFrame(columns=EXPORT_HEADERS)
    return prepare_export_dataframe(df_screened)


def main():
    parser = argparse.ArgumentParser(description="Isolated screening worker adapter")
    parser.add_argument("--sheet", required=True, help="Target sheet name")
    parser.add_argument("--app-dir", required=True, help="Path to screening app directory")
    parser.add_argument("--target-date", required=True, help="Target trading date YYYY-MM-DD")
    parser.add_argument("--out-json", required=True, help="Path to write result JSON")
    args = parser.parse_args()

    app_dir = Path(args.app_dir).resolve()
    out_json = Path(args.out_json).resolve()
    os.chdir(str(app_dir))
    if str(app_dir) not in sys.path:
        sys.path.insert(0, str(app_dir))

    target_iso = args.target_date[:10]
    target_ymd = target_iso.replace("-", "")

    try:
        if args.sheet == "CupWithHandle":
            df = run_cup_with_handle(app_dir)
        elif args.sheet == "MarkMinnervini":
            df = run_mark_minervini(app_dir)
        elif args.sheet == "JustDrawtheLine":
            df = run_just_draw_the_line(app_dir)
        elif args.sheet == "MajorsNetBuy":
            df = run_majors_net_buy(app_dir, target_ymd)
        elif args.sheet == "PullBack":
            df = run_pullback(app_dir, target_iso)
        elif args.sheet == "MultiIndicatorEnsemble":
            df = run_multi_indicator_ensemble(app_dir)
        else:
            raise ValueError(f"Unknown sheet: {args.sheet}")

        # JSON 직렬화 (NaN -> null, 컬럼 순서 보존)
        payload = {
            "status": "ok",
            "sheet": args.sheet,
            "count": int(len(df)),
            "columns": list(df.columns),
            "records": json.loads(df.to_json(orient="records", force_ascii=False)),
        }
        out_json.write_text(json.dumps(payload, ensure_ascii=False), encoding="utf-8")
        print(f"[OK] {args.sheet}: {len(df)} stocks")
    except Exception as e:
        payload = {
            "status": "error",
            "sheet": args.sheet,
            "count": 0,
            "error": str(e),
            "traceback": traceback.format_exc(),
        }
        out_json.write_text(json.dumps(payload, ensure_ascii=False), encoding="utf-8")
        print(f"[ERROR] {args.sheet}: {e}", file=sys.stderr)
        sys.exit(1)


if __name__ == "__main__":
    main()
