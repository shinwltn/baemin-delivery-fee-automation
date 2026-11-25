# -*- coding: utf-8 -*-
"""월별 누적/전월·당월 조사표를 사용자의 원본 양식으로 변환한다.

이 모듈은 BlueStacks, 조사 자동화 로직에 의존하지 않는다.
사용자 원본 파일은 읽기 전용이며 결과만 별도 파일로 만든다.
"""
import os
import re
import uuid
from copy import copy
from pathlib import Path

from openpyxl import load_workbook

TEMPLATE = Path(__file__).resolve().with_name('survey_template.xlsx')
MONTH_FIELDS = ('store_min', 'store_fee', 'saver_min', 'saver_fee', 'one_min', 'one_fee')


def previous_period(year, month):
    if type(year) is not int or not 2020 <= year <= 2100:
        raise ValueError('조사 연도는 2020~2100 사이의 정수여야 합니다.')
    if type(month) is not int or not 1 <= month <= 12:
        raise ValueError('조사 월은 1~12월이어야 합니다.')
    return (year - 1, 12) if month == 1 else (year, month - 1)


def month_start(sheet, year, month):
    """5행의 정확한 월 제목만 인식. '배달비 변동사항' 머리글은 무시."""
    matches, available = [], []
    for cell in sheet[5]:
        label = str(cell.value or '').strip()
        matched = re.fullmatch(r'(\d{4})\s*[.]\s*(\d{1,2})\s*월', label)
        if matched:
            y, m = map(int, matched.groups())
            if 1 <= m <= 12:
                available.append(f'{y}.{m}월')
                if (y, m) == (year, month):
                    matches.append(cell.column)
    if len(matches) != 1:
        if matches:
            raise ValueError(f'{year}.{month}월 금액 제목이 중복되어 있습니다: {matches}')
        raise ValueError(f'전월 {year}.{month}월 금액 열이 5행에 없습니다. 확인된 월: {", ".join(available) or "없음"}')
    start = matches[0]
    for offset in range(0, 6, 2):
        if ((str(sheet.cell(7, start + offset).value or '').strip() != '최소주문액')
                or (str(sheet.cell(7, start + offset + 1).value or '').strip() != '배달비')):
            raise ValueError(f'{year}.{month}월의 7행에서 최소주문액/배달비 3쌍을 확인할 수 없습니다.')
    return start


def validate_source(source, year, month):
    prev_year, prev_month = previous_period(year, month)
    book = load_workbook(source, read_only=True, data_only=True)
    try:
        if '조사자료(rawdata)' not in book.sheetnames:
            raise ValueError("'조사자료(rawdata)' 시트를 찾지 못했습니다.")
        sheet = book['조사자료(rawdata)']
        start = month_start(sheet, prev_year, prev_month)
        has_values = any(
            any(v is not None and str(v).strip() != '' for v in values)
            for values in sheet.iter_rows(min_row=8, min_col=start,
                                          max_col=start + 5, values_only=True)
        )
        if not has_values:
            raise ValueError(f'전월 {prev_year}.{prev_month}월 값이 모두 비어 있습니다. 완료된 전월 조사표를 넣어 주세요.')
        return prev_year, prev_month, start
    finally:
        book.close()


def validate_output(path, year, month):
    prev_year, prev_month = previous_period(year, month)
    book = load_workbook(path, read_only=True, data_only=True)
    try:
        if '조사자료(rawdata)' not in book.sheetnames:
            raise ValueError('기존 결과에 조사자료(rawdata) 시트가 없습니다.')
        sheet = book['조사자료(rawdata)']
        previous = str(sheet['M5'].value or '').strip()
        current = str(sheet['S5'].value or '').strip()
        if previous != f'{prev_year}.{prev_month}월' or current != f'{year}.{month}월':
            raise ValueError(f'기존 결과의 조사 연월은 {previous} → {current}입니다. 현재 설정 {prev_year}.{prev_month}월 → {year}.{month}월과 다릅니다. 기존 파일은 변경하지 않았습니다.')
    finally:
        book.close()


def create_monthly_file(source, output, year, month):
    """사용자 템플릿의 A:L, M:R(전월), S:X(당월), Y:AD(결과)를 보존."""
    source, output = Path(source), Path(output)
    prev_year, prev_month, start = validate_source(source, year, month)
    if not TEMPLATE.is_file():
        raise FileNotFoundError(f'프로젝트 폴더에 survey_template.xlsx가 없습니다: {TEMPLATE}')
    if source.resolve() == output.resolve():
        raise ValueError('원본과 결과 파일은 서로 다른 경로여야 합니다.')
    if output.exists():
        raise FileExistsError(f'기존 결과 파일을 덮어쓰지 않았습니다: {output}')
    if not output.parent.is_dir():
        raise FileNotFoundError(f'결과 저장 폴더가 없습니다: {output.parent}')
    original = load_workbook(source, read_only=True, data_only=True)
    result = load_workbook(TEMPLATE)
    temporary = output.with_name(f'{output.stem}.{uuid.uuid4().hex}.writing.xlsx')
    try:
        src = original['조사자료(rawdata)']
        dst = result['조사자료(rawdata)']
        # 새 조사표 제목은 Streamlit에서 선택한 조사 연월로 설정한다.
        dst['B2'] = f'{year}년 {month}월 외식배달비 조사'
        dst['M5'] = f'{prev_year}.{prev_month}월'
        dst['S5'] = f'{year}.{month}월'
        dst['Y5'] = f'{year}.{month}월 배달비 변동사항'
        source_rows = src.iter_rows(min_row=8, max_col=max(12, start + 5), values_only=True)
        template_last = dst.max_row
        for row in range(8, max(src.max_row, template_last) + 1):
            # read_only Excel은 cell()을 여러 번 조회하면 파일을 반복 탐색하므로 한 행씩 읽는다.
            values = next(source_rows) if row <= src.max_row else ()
            for col in range(1, 13):
                dst.cell(row, col).value = values[col - 1] if col <= len(values) else None
            for offset in range(6):
                index = start + offset - 1
                dst.cell(row, 13 + offset).value = values[index] if index < len(values) else None
                target = dst.cell(row, 19 + offset)
                target.value = None
                font = copy(target.font)
                font.color = 'FF000000'
                target.font = font
            for col in range(25, 31):
                dst.cell(row, col).value = None
        # 전월 템플릿의 배짱할인 목록만 초기화한다. AE19 제목과 AF열/서식은 유지.
        # 이어하기에는 create_monthly_file을 재호출하지 않으므로 기존 결과가 지워지지 않는다.
        for row in range(20, dst.max_row + 1):
            for col in range(31,34):
                dst.cell(row, col).value = None  # AE열~AG열 초기화
        for name in ('조사로그', '자동조사진행'):
            if name in result.sheetnames:
                sheet = result[name]
                if sheet.max_row > 1:
                    sheet.delete_rows(2, sheet.max_row - 1)
        result.save(temporary)
        # 생성 결과는 기존 파일이 존재하지 않을 때만 원자적으로 교체.
        if output.exists():
            raise FileExistsError(f'저장 중 다른 작업이 만든 결과가 있습니다: {output}')
        os.replace(temporary, output)
    finally:
        original.close()
        result.close()
        temporary.unlink(missing_ok=True)
    return output


def monthly_cols(start):
    from openpyxl.utils import get_column_letter
    return {key: get_column_letter(start + i) for i, key in enumerate(MONTH_FIELDS)}


def result_cols():
    return {'change': 'Y', 'store_status': 'Z', 'saver_status': 'AA',
            'one_status': 'AB', 'notes': 'AC'}
