# -*- coding: utf-8 -*-
"""
excel_builder.py
templates/YYYY-MM-DD_Screening.xlsx 서식을 100% 그대로 복제하여
6개 스크리닝 결과 시트를 채워 YYYY-MM-DD_Screening.xlsx 파일을 생성합니다.
"""

from copy import copy
from pathlib import Path
from typing import Dict, List, Optional
import pandas as pd
import openpyxl
from openpyxl.utils import get_column_letter


SCREENING_SHEETS = [
    "CupWithHandle",
    "MarkMinnervini",
    "JustDrawtheLine",
    "MajorsNetBuy",
    "PullBack",
    "MultiIndicatorEnsemble",
    "TOP100",
]

UNIVERSE_SHEETS = [
    "KOSPI200",
    "KOSDAQ150",
    "시총상위500",
]

SHEET_ORDER = SCREENING_SHEETS + UNIVERSE_SHEETS


def _copy_cell_style(src_cell, dst_cell) -> None:
    """원본 셀의 폰트, 채우기, 테두리, 정렬, 표시 형식을 그대로 복사"""
    if src_cell.has_style:
        dst_cell.font = copy(src_cell.font)
        dst_cell.fill = copy(src_cell.fill)
        dst_cell.border = copy(src_cell.border)
        dst_cell.alignment = copy(src_cell.alignment)
        dst_cell.number_format = src_cell.number_format


def _sanitize_value(val, number_format: str):
    """엑셀 셀에 안전하게 기록할 수 있도록 NaN/None 및 텍스트 코드 형식 정제"""
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return None
    if pd.isna(val):
        return None
    if number_format == "@":
        s = str(val).strip()
        if s.endswith(".0") and s[:-2].isdigit():
            s = s[:-2]
        if s.isdigit():
            return s.zfill(6)
        return s
    if hasattr(val, "item"):
        try:
            return val.item()
        except Exception:
            pass
    return val


def build_screening_excel(
    results_by_sheet: Dict[str, pd.DataFrame],
    template_path: Path,
    output_path: Path,
    **kwargs,
) -> Path:
    """
    템플릿 워크북(YYYY-MM-DD_Screening.xlsx)을 열어 Guide 시트와 1행 헤더/스타일/열너비를
    그대로 보존한 채, 6개 시트에 스크리닝 결과 데이터를 기록합니다.
    """
    template_path = Path(template_path)
    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)

    wb = openpyxl.load_workbook(str(template_path))

    for sheet_name in SHEET_ORDER:
        if sheet_name not in wb.sheetnames:
            continue

        ws = wb[sheet_name]
        max_col = ws.max_column

        # 1행 템플릿 헤더 목록과 2행 템플릿 셀 스타일(표시 형식 포함) 백업
        template_headers: List[str] = [
            str(ws.cell(row=1, column=c).value).strip() if ws.cell(row=1, column=c).value is not None else ""
            for c in range(1, max_col + 1)
        ]

        row2_styles = []
        row2_height = ws.row_dimensions[2].height
        for c in range(1, max_col + 1):
            src = ws.cell(row=2, column=c)
            row2_styles.append({
                "font": copy(src.font) if src.has_style else None,
                "fill": copy(src.fill) if src.has_style else None,
                "border": copy(src.border) if src.has_style else None,
                "alignment": copy(src.alignment) if src.has_style else None,
                "number_format": src.number_format if src.has_style else "General",
            })

        # 기존 2행 이후 데이터 전부 제거 (1행 헤더 및 서식은 그대로 유지)
        if ws.max_row >= 2:
            ws.delete_rows(2, ws.max_row - 1)

        df: Optional[pd.DataFrame] = results_by_sheet.get(sheet_name)

        if df is not None and not df.empty:
            for row_offset, (_, row_series) in enumerate(df.iterrows(), start=2):
                if row2_height is not None:
                    ws.row_dimensions[row_offset].height = row2_height

                for col_idx, header in enumerate(template_headers, start=1):
                    style_info = row2_styles[col_idx - 1]
                    raw_val = row_series[header] if header in df.columns else None
                    cell_val = _sanitize_value(raw_val, style_info["number_format"])

                    cell = ws.cell(row=row_offset, column=col_idx, value=cell_val)
                    if style_info["font"] is not None:
                        cell.font = copy(style_info["font"])
                    if style_info["fill"] is not None:
                        cell.fill = copy(style_info["fill"])
                    if style_info["border"] is not None:
                        cell.border = copy(style_info["border"])
                    if style_info["alignment"] is not None:
                        cell.alignment = copy(style_info["alignment"])
                    cell.number_format = style_info["number_format"]

            end_row = 1 + len(df)
        else:
            # 발굴 종목이 0건이어도 템플릿 서식 유지 (헤더만 표시)
            end_row = 1

        # AutoFilter 범위 갱신
        ws.auto_filter.ref = f"A1:{get_column_letter(max_col)}{max(end_row, 1)}"

    # 원자적 저장 (임시 파일에 쓴 뒤 교체하여 불완전 파일 노출 방지)
    tmp_path = output_path.with_suffix(".tmp.xlsx")
    wb.save(str(tmp_path))
    tmp_path.replace(output_path)
    return output_path
