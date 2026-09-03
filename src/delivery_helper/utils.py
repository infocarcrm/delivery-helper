"""마켓 파일을 다룰 때 반복적으로 쓰이는 값 정규화 유틸."""

import io
import re

import pandas as pd


def clean_phone(phone):
    """전화번호에서 숫자만 남긴다. (010-1234-5678 -> 01012345678)"""
    if pd.isna(phone):
        return ""
    return re.sub(r'[^0-9]', '', str(phone))


def normalize_excel_id(value):
    """엑셀에서 숫자로 읽힌 주문번호/송장번호를 원래 문자열로 되돌린다.

    엑셀은 긴 숫자를 float으로 읽어 '2026060826358591.0' 같은 값을 만들기 때문에
    매칭 키로 쓰기 전에 반드시 이 함수를 거쳐야 한다.
    """
    if pd.isna(value):
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    text = str(value).strip()
    if re.fullmatch(r'\d+\.0', text):
        return text[:-2]
    return text


def get_message(row, cols):
    """후보 컬럼들을 순서대로 확인해 첫 번째로 값이 있는 배송메시지를 반환한다."""
    for col in cols:
        if col in row and pd.notna(row[col]) and str(row[col]).strip() != "":
            return str(row[col]).strip()
    return ""


def pick_first_col(columns, candidates):
    """마켓마다 이름이 다른 컬럼(결제일/주문일 등) 중 실제 존재하는 첫 컬럼명을 고른다."""
    for col in candidates:
        if col in columns:
            return col
    return None


def format_date(value):
    """날짜 값을 'YYYY.MM.DD' 문자열로 변환한다."""
    if pd.isna(value):
        return ""
    try:
        return pd.to_datetime(value).strftime('%Y.%m.%d')
    except Exception:
        return str(value)


def read_tabular_file(file_content, file_name, skiprows=0):
    """확장자에 따라 CSV/엑셀을 구분해 DataFrame으로 읽는다."""
    name = str(file_name).lower()
    if name.endswith('.csv'):
        return pd.read_csv(io.BytesIO(file_content), skiprows=skiprows)
    return pd.read_excel(io.BytesIO(file_content), skiprows=skiprows)
