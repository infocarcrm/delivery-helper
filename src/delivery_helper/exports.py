"""마켓에 다시 업로드할 발송 파일(네이버/쿠팡)을 만드는 모듈.

각 마켓은 '자기가 내려준 양식 그대로' 올려야 인식하므로,
새 파일을 만들기보다 원본 서식/양식을 최대한 보존한다.
"""

import io
from copy import copy

import openpyxl
import pandas as pd

from .config import (
    NAVER_DELIVERY_COLUMN_ALIASES,
    NAVER_DELIVERY_COLUMNS,
    NAVER_DELIVERY_COMPANY,
    NAVER_DELIVERY_METHOD,
    NAVER_DELIVERY_XLS_MIME,
    NAVER_DELIVERY_XLSX_MIME,
)
from .excel import read_header, set_text_format_for_columns
from .markets import read_naver_order_df
from .utils import normalize_excel_id, pick_first_col

try:
    import xlwt
except ImportError:  # xls 저장이 불가능한 환경에서는 xlsx로 대체한다
    xlwt = None


# ==========================================
# 네이버 엑셀발송 파일
# ==========================================
def create_naver_delivery_file(file_content, file_name, invoice_map,
                               template_content=None, template_name=None):
    """네이버 주문 파일 + 송장번호 -> 네이버 '엑셀 일괄발송' 업로드 파일.

    상품주문번호 단위로 배송방법/택배사/송장번호를 채운다.
    네이버 공식 양식이 .xls이므로 xlwt가 있으면 .xls로, 없으면 .xlsx로 만든다.

    Returns:
        {'data': bytes, 'extension': 'xls'|'xlsx', 'mime': str} 또는 None.
    """
    df = read_naver_order_df(file_content, file_name)
    if df is None or df.empty:
        return None

    order_col = pick_first_col(df.columns, ['주문번호', '고객주문번호'])

    rows = []
    for _, row in df.iterrows():
        product_order_no = normalize_excel_id(row.get('상품주문번호'))
        if not product_order_no or product_order_no.lower() == 'nan':
            continue

        # 송장번호는 상품주문번호 -> 주문번호 순으로 매칭한다
        order_no = normalize_excel_id(row.get(order_col)) if order_col else ""
        invoice = invoice_map.get(product_order_no) or invoice_map.get(order_no, "")
        rows.append({
            '상품주문번호': product_order_no,
            '배송방법': NAVER_DELIVERY_METHOD,
            '택배사': NAVER_DELIVERY_COMPANY,
            '송장번호': invoice,
        })

    if not rows:
        return None

    xls_output = _write_naver_delivery_xls(rows)
    if xls_output:
        return {'data': xls_output, 'extension': 'xls', 'mime': NAVER_DELIVERY_XLS_MIME}

    xlsx_output = _write_naver_delivery_xlsx(
        rows, template_content=template_content, template_name=template_name)
    return {'data': xlsx_output, 'extension': 'xlsx', 'mime': NAVER_DELIVERY_XLSX_MIME}


def _write_naver_delivery_xls(rows):
    """네이버 공식 규격(.xls)으로 저장한다. xlwt가 없으면 None."""
    if xlwt is None:
        return None

    wb = xlwt.Workbook(encoding='utf-8')
    ws = wb.add_sheet('발송처리')
    text_style = xlwt.easyxf(num_format_str='@')

    for col_idx, col_name in enumerate(NAVER_DELIVERY_COLUMNS):
        ws.write(0, col_idx, col_name)

    for row_idx, row_data in enumerate(rows, start=1):
        for col_idx, col_name in enumerate(NAVER_DELIVERY_COLUMNS):
            ws.write(row_idx, col_idx, str(row_data.get(col_name, "")), text_style)

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return output.getvalue()


def _write_naver_delivery_xlsx(rows, template_content=None, template_name=None):
    """양식 파일이 있으면 그 서식을 살려서, 없으면 기본 컬럼으로 .xlsx를 만든다."""
    template_is_xlsx = bool(
        template_content and template_name and template_name.lower().endswith('.xlsx'))

    if template_is_xlsx:
        wb = openpyxl.load_workbook(io.BytesIO(template_content))
        ws = wb.active
        header_row_idx, header = _find_header_row(ws, '상품주문번호')
        header = _ensure_naver_delivery_columns(ws, header_row_idx, header)
    else:
        wb = openpyxl.Workbook()
        ws = wb.active
        header_row_idx = 1
        header = _read_template_header(template_content, template_name) or list(NAVER_DELIVERY_COLUMNS)
        header = _ensure_naver_delivery_columns(ws, header_row_idx, header)
        for col_idx, col_name in enumerate(header, start=1):
            ws.cell(row=header_row_idx, column=col_idx, value=col_name)

    # 양식의 첫 데이터 행 스타일을 복사해 두었다가 새 행에 그대로 입힌다
    style_row_idx = header_row_idx + 1 if ws.max_row > header_row_idx else None
    style_by_col = {}
    if style_row_idx:
        for col_idx in range(1, len(header) + 1):
            style_by_col[col_idx] = copy(ws.cell(row=style_row_idx, column=col_idx)._style)

    if ws.max_row > header_row_idx:
        ws.delete_rows(header_row_idx + 1, ws.max_row - header_row_idx)

    column_indexes = {
        col_name: header.index(_find_naver_delivery_header(header, col_name)) + 1
        for col_name in NAVER_DELIVERY_COLUMNS
    }
    for row_offset, row_data in enumerate(rows, start=1):
        row_idx = header_row_idx + row_offset
        for col_name in NAVER_DELIVERY_COLUMNS:
            col_idx = column_indexes[col_name]
            cell = ws.cell(row=row_idx, column=col_idx, value=row_data[col_name])
            if col_idx in style_by_col:
                cell._style = copy(style_by_col[col_idx])
            if col_name in ('상품주문번호', '송장번호'):
                cell.number_format = '@'

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return output.getvalue()


def _find_header_row(ws, required_header):
    """양식 상단에 안내 행이 있을 수 있어 헤더 행 위치를 찾아 준다."""
    for row_idx in range(1, min(ws.max_row, 20) + 1):
        values = [cell.value for cell in ws[row_idx]]
        if required_header in values:
            return row_idx, values
    return 1, read_header(ws)


def _find_naver_delivery_header(header, canonical_name):
    """양식마다 조금씩 다른 컬럼명(별칭) 중 실제 사용된 이름을 찾는다."""
    for alias in NAVER_DELIVERY_COLUMN_ALIASES[canonical_name]:
        if alias in header:
            return alias
    return None


def _ensure_naver_delivery_columns(ws, header_row_idx, header):
    """필수 컬럼이 없으면 헤더 끝에 추가한다."""
    header = list(header)
    for col_name in NAVER_DELIVERY_COLUMNS:
        if _find_naver_delivery_header(header, col_name) is None:
            header.append(col_name)
            ws.cell(row=header_row_idx, column=len(header), value=col_name)
    return header


def _read_template_header(template_content, template_name):
    """.xls 양식에서 헤더 행만 읽어 컬럼 구성을 가져온다."""
    if not template_content or not template_name:
        return None
    try:
        preview = pd.read_excel(io.BytesIO(template_content), header=None, nrows=20)
        for _, row in preview.iterrows():
            values = [str(value).strip() if pd.notna(value) else None for value in row.tolist()]
            if '상품주문번호' in values:
                while values and values[-1] is None:
                    values.pop()
                return values
    except Exception:
        return None
    return None


# ==========================================
# 쿠팡 발송 파일
# ==========================================
def add_invoice_to_coupang(file_content, file_name, invoice_map):
    """쿠팡 원본 파일에 운송장번호를 채워 넣는다 (원본 서식 유지).

    Returns:
        bytes 또는 None(주문번호 컬럼을 찾지 못한 경우).

    Raises:
        Exception: 파일을 열거나 저장하지 못한 경우 (호출부에서 경고 처리).
    """
    wb = openpyxl.load_workbook(io.BytesIO(file_content))
    ws = wb.active
    header = read_header(ws)

    if '주문번호' not in header:
        return None
    order_col_idx = header.index('주문번호') + 1

    # 운송장번호 컬럼이 없으면 맨 끝에 새로 만든다
    if '운송장번호' in header:
        invoice_col_idx = header.index('운송장번호') + 1
    else:
        invoice_col_idx = len(header) + 1
        ws.cell(row=1, column=invoice_col_idx, value='운송장번호')

    for row_idx in range(2, ws.max_row + 1):
        order_no = normalize_excel_id(ws.cell(row=row_idx, column=order_col_idx).value)
        invoice = invoice_map.get(order_no, '')

        cell = ws.cell(row=row_idx, column=invoice_col_idx)
        cell.value = invoice
        if invoice:
            cell.number_format = '@'  # 숫자를 텍스트로 저장해 E 표기 방지

    set_text_format_for_columns(ws, header, keyword_cols=['전화', '연락처', '휴대폰'])

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return output.getvalue()
