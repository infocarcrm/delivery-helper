"""엑셀 파일의 서식을 유지한 채 정렬/텍스트 서식을 다루는 헬퍼.

마켓 발송 파일은 원본 서식을 그대로 유지해야 업로드가 거부되지 않기 때문에
pandas로 다시 쓰지 않고 openpyxl로 셀 단위 편집을 한다.
"""

import io

import openpyxl

from .config import PHONE_COLUMN_KEYWORDS


def read_header(ws):
    """첫 행을 헤더로 읽는다."""
    return [cell.value for cell in ws[1]]


def sort_xlsx_preserving_format(file_content, target_col_name):
    """원본 서식을 유지한 채 지정 컬럼 기준으로 데이터 행을 정렬한다.

    셀 값과 스타일(_style)을 함께 옮겨 담아 정렬 후에도 색/테두리가 유지된다.
    대상 컬럼이 없거나 파일을 열 수 없으면 None을 반환한다.
    """
    try:
        wb = openpyxl.load_workbook(io.BytesIO(file_content))
        ws = wb.active
        header = read_header(ws)

        if target_col_name not in header:
            return None
        col_idx = header.index(target_col_name)

        rows = list(ws.iter_rows(min_row=2, values_only=False))
        rows.sort(key=lambda x: str(x[col_idx].value) if x[col_idx].value is not None else "")

        data_styles = [[(cell.value, cell._style) for cell in row] for row in rows]

        ws.delete_rows(2, ws.max_row)
        for r_idx, row_data in enumerate(data_styles, start=2):
            for c_idx, (val, style) in enumerate(row_data, start=1):
                cell = ws.cell(row=r_idx, column=c_idx, value=val)
                if style:
                    cell._style = style

        return _workbook_to_bytes(wb)
    except Exception:
        return None


def set_text_format_for_columns(ws, header, target_cols=None, keyword_cols=None):
    """지정 컬럼을 텍스트 서식('@')으로 바꿔 전화번호가 지수 표기되는 것을 막는다.

    target_cols는 정확한 컬럼명, keyword_cols는 컬럼명에 포함되는 키워드로 찾는다.
    """
    target_cols = target_cols or []
    keyword_cols = keyword_cols or []
    col_indexes = set()

    for col_name in target_cols:
        if col_name in header:
            col_indexes.add(header.index(col_name) + 1)

    for idx, name in enumerate(header, start=1):
        name_str = str(name) if name is not None else ""
        if any(keyword in name_str for keyword in keyword_cols):
            col_indexes.add(idx)

    if not col_indexes:
        return

    for col_idx in col_indexes:
        for row_idx in range(2, ws.max_row + 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            if cell.value is not None:
                cell.value = str(cell.value)
            cell.number_format = '@'


def apply_text_format_to_excel_bytes(file_bytes, target_cols=None, keyword_cols=None):
    """엑셀 바이트에 텍스트 서식을 적용해 새 바이트를 반환한다. 실패 시 원본 유지."""
    try:
        wb = openpyxl.load_workbook(io.BytesIO(file_bytes))
        ws = wb.active
        header = read_header(ws)
        set_text_format_for_columns(ws, header, target_cols=target_cols, keyword_cols=keyword_cols)
        return _workbook_to_bytes(wb)
    except Exception:
        return file_bytes


def protect_phone_columns(file_bytes, target_cols=None):
    """전화/연락처/휴대폰 계열 컬럼을 텍스트 서식으로 고정한다."""
    return apply_text_format_to_excel_bytes(
        file_bytes,
        target_cols=target_cols,
        keyword_cols=PHONE_COLUMN_KEYWORDS,
    )


def dataframe_to_excel_bytes(df, columns=None):
    """DataFrame을 엑셀 바이트로 변환한다."""
    output = io.BytesIO()
    if columns:
        df.to_excel(output, index=False, columns=columns)
    else:
        df.to_excel(output, index=False)
    output.seek(0)
    return output.getvalue()


def _workbook_to_bytes(wb):
    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return output.getvalue()
