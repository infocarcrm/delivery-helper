"""여러 마켓 파일 -> 최종 산출물까지의 전체 흐름을 담당하는 모듈.

UI(app.py)는 이 모듈의 두 함수만 호출하면 되도록 설계했다.

  build_order_files()      : 마켓 주문 파일 -> CJ택배 발주 파일
  build_management_sheet() : CJ 송장 파일 + 마켓 주문 파일 -> 주문관리시트/발송 파일
"""

from dataclasses import dataclass, field
from datetime import datetime
from zoneinfo import ZoneInfo

import pandas as pd

from .config import (
    CHANNEL_SORT_ORDER,
    CJ_ORDER_COLUMNS,
    FILENAME_TIME_FORMAT,
    TIMEZONE,
)
from .excel import (
    apply_text_format_to_excel_bytes,
    dataframe_to_excel_bytes,
    protect_phone_columns,
    sort_xlsx_preserving_format,
)
from .exports import add_invoice_to_coupang, create_naver_delivery_file
from .markets import (
    MarketFileError,
    consolidate,
    extract_management_rows,
    process_data,
)
from .products import format_item_counts, product_sort_key
from .utils import normalize_excel_id, read_tabular_file

COUPANG_FILE_KEYWORD = 'DeliveryList'


def now_kst():
    return datetime.now(ZoneInfo(TIMEZONE))


def timestamp(now=None):
    """파일명에 쓰는 시각 문자열 (예: 0205_15)."""
    return (now or now_kst()).strftime(FILENAME_TIME_FORMAT)


@dataclass
class OrderFileResult:
    """발주 파일 생성 결과."""
    order_file: bytes
    order_filename: str
    order_count: int
    preview: pd.DataFrame
    coupang_file: bytes = None
    coupang_filename: str = None
    errors: list = field(default_factory=list)


@dataclass
class ManagementResult:
    """주문관리시트 생성 결과."""
    management_file: bytes
    management_filename: str
    preview: pd.DataFrame
    raw_rows: list
    total_count: int
    matched_count: int
    merged_filled_count: int = 0
    coupang_delivery: bytes = None
    naver_delivery: dict = None
    errors: list = field(default_factory=list)


# ==========================================
# 1) 발주 파일 생성
# ==========================================
def build_order_files(files, now=None):
    """마켓 주문 파일들을 병합해 CJ택배 발주 파일을 만든다.

    Args:
        files: [(파일명, bytes)] 목록

    Returns:
        OrderFileResult. 처리 가능한 주문이 하나도 없으면 None.
    """
    stamp = timestamp(now)
    combined = []
    coupang_sorted = None
    errors = []

    for file_name, content in files:
        # 쿠팡은 창고에서 쓰는 정렬본(업체상품코드 순)을 따로 만들어 준다
        if COUPANG_FILE_KEYWORD in file_name:
            sorted_bytes = sort_xlsx_preserving_format(content, '업체상품코드')
            if sorted_bytes:
                coupang_sorted = protect_phone_columns(sorted_bytes)

        try:
            df = process_data(file_name, content)
        except MarketFileError as e:
            errors.append(str(e))
            continue

        if not df.empty:
            combined.append(df)

    if not combined:
        return None

    full_df = pd.concat(combined, ignore_index=True)

    # 같은 배송지(성명+전화+주소)로 가는 주문은 한 건으로 합친다
    groups = full_df.groupby(['받는분성명', '받는분전화번호', '받는분주소'], sort=False)
    final_df = pd.DataFrame([consolidate(group) for _, group in groups])
    final_df = final_df.sort_values(by=['마켓순서', '최종정렬키'])

    order_bytes = dataframe_to_excel_bytes(
        final_df.rename(columns={
            '받는분주소': '받는분주소(전체, 분할)',
            '배송메세지': '배송메세지1',
        }),
        columns=CJ_ORDER_COLUMNS,
    )
    order_bytes = protect_phone_columns(order_bytes, target_cols=['받는분전화번호'])

    return OrderFileResult(
        order_file=order_bytes,
        order_filename=f"{stamp}.xlsx",
        order_count=len(final_df),
        preview=final_df[['고객주문번호', '받는분성명', '품목명', '기타1']],
        coupang_file=coupang_sorted,
        coupang_filename=f"{stamp}_쿠팡_원본정렬.xlsx" if coupang_sorted else None,
        errors=errors,
    )


# ==========================================
# 2) 주문관리시트 생성
# ==========================================
def read_cj_frames(cj_files):
    """CJ택배 출력 파일들을 DataFrame으로 읽는다."""
    frames = []
    for file_name, content in cj_files:
        df = read_tabular_file(content, file_name)
        df.columns = df.columns.astype(str).str.strip()
        frames.append(df)
    return frames


def build_invoice_map(cj_frames):
    """CJ택배 출력 파일에서 {고객주문번호: 운송장번호} 매핑을 만든다."""
    invoice_map = {}
    if not cj_frames:
        return invoice_map

    cj_df = pd.concat(cj_frames, ignore_index=True)
    if '운송장번호' not in cj_df.columns or '고객주문번호' not in cj_df.columns:
        return invoice_map

    for _, row in cj_df.iterrows():
        order_no = normalize_excel_id(row['고객주문번호'])
        invoice = normalize_excel_id(row['운송장번호'])
        if order_no and invoice and invoice != 'nan':
            invoice_map[order_no] = invoice
    return invoice_map


def fill_invoices_for_merged_orders(files, invoice_map):
    """한 택배로 합쳐진 주문 전부에 같은 운송장번호를 넣는다.

    발주 파일은 같은 배송지(성명+전화+주소)의 주문을 한 줄로 합치고 첫 주문번호만
    CJ에 보낸다. 그래서 CJ 송장 파일에는 첫 주문번호만 있고, 나머지 주문은 송장번호를
    찾지 못한다. 마켓 주문 파일로 같은 묶음을 다시 만들어, 묶음 안에서 송장번호를
    찾은 주문이 있으면 나머지 주문에도 같은 번호를 채운다.

    묶음 안에서 서로 다른 송장번호가 나오면 판단하지 않고 그대로 둔다.

    Returns:
        (새 invoice_map, 채운 주문 수)
    """
    frames = []
    for file_name, content in files:
        try:
            df = process_data(file_name, content)
        except Exception:
            continue
        if not df.empty:
            frames.append(df)
    if not frames:
        return dict(invoice_map), 0

    filled = dict(invoice_map)
    added = 0
    full_df = pd.concat(frames, ignore_index=True)
    groups = full_df.groupby(['받는분성명', '받는분전화번호', '받는분주소'], sort=False)
    for _, group in groups:
        order_nos = [normalize_excel_id(no) for no in group['고객주문번호']]
        found = {filled[no] for no in order_nos if no in filled}
        if len(found) != 1:
            continue
        invoice = found.pop()
        for no in order_nos:
            if no and no not in filled:
                filled[no] = invoice
                added += 1
    return filled, added


def build_management_sheet(cj_files, files, naver_template=None, now=None):
    """CJ 송장 파일과 마켓 주문 파일을 매칭해 주문관리시트와 발송 파일을 만든다.

    Args:
        cj_files: [(파일명, bytes)] CJ택배 출력 파일
        files: [(파일명, bytes)] 마켓 주문 파일
        naver_template: (양식 bytes, 양식 파일명) 또는 None

    Returns:
        ManagementResult. 처리 가능한 주문이 없으면 None.
    """
    now = now or now_kst()
    invoice_map = build_invoice_map(read_cj_frames(cj_files))
    invoice_map, filled_count = fill_invoices_for_merged_orders(files, invoice_map)
    today_str = now.strftime('%Y.%m.%d')

    errors = []
    all_rows = []
    for file_name, content in files:
        try:
            all_rows.extend(extract_management_rows(file_name, content, invoice_map, today_str))
        except Exception as e:
            errors.append(f"{file_name} 처리 실패: {e}")

    if not all_rows:
        return None

    consolidated = _consolidate_management_rows(pd.DataFrame(all_rows))

    management_bytes = apply_text_format_to_excel_bytes(
        dataframe_to_excel_bytes(consolidated),
        target_cols=['전화번호'],
        keyword_cols=['전화', '연락처', '휴대폰'],
    )

    return ManagementResult(
        management_file=management_bytes,
        management_filename=f"주문관리_{timestamp(now)}.xlsx",
        preview=consolidated,
        raw_rows=all_rows,
        total_count=len(consolidated),
        matched_count=int((consolidated['송장번호'] != '').sum()),
        merged_filled_count=filled_count,
        coupang_delivery=_build_coupang_delivery(files, invoice_map, errors),
        naver_delivery=_build_naver_delivery(files, invoice_map, naver_template),
        errors=errors,
    )


def _consolidate_management_rows(mgmt_df):
    """같은 채널+주문번호의 여러 상품 행을 한 줄로 합치고 발주 파일과 같은 순서로 정렬한다."""
    consolidated_list = []

    for (channel, order_no), group in mgmt_df.groupby(['채널', '주문번호']):
        prod_counts = {}
        for _, row in group.iterrows():
            prod_counts[row['상품명']] = prod_counts.get(row['상품명'], 0) + row['수량']

        item_text, ordered = format_item_counts(prod_counts)
        first_prod = ordered[0][0] if ordered else ''

        consolidated_list.append({
            '날짜': group.iloc[0]['날짜'],
            '채널': channel,
            '주문번호': order_no,
            '상품명': item_text,
            '수량': int(group['수량'].sum()),
            '주문인': group.iloc[0]['주문인'],
            '수취인': group.iloc[0]['수취인'],
            '전화번호': group.iloc[0]['전화번호'],
            '주소': group.iloc[0]['주소'],
            '비고': group.iloc[0]['비고'],
            '송장번호': group.iloc[0]['송장번호'],
            '마켓순서': CHANNEL_SORT_ORDER.get(channel, 99),
            '상품순서': product_sort_key(first_prod)[0],
        })

    consolidated = pd.DataFrame(consolidated_list)
    consolidated = consolidated.sort_values(by=['마켓순서', '상품순서'])
    return consolidated.drop(columns=['마켓순서', '상품순서'])


def _build_coupang_delivery(files, invoice_map, errors):
    """쿠팡 원본 파일에 운송장번호를 채운 발송 파일을 만든다."""
    for file_name, content in files:
        if COUPANG_FILE_KEYWORD not in file_name:
            continue
        try:
            delivery = add_invoice_to_coupang(content, file_name, invoice_map)
        except Exception as e:
            errors.append(f"쿠팡 발송 파일 생성 실패: {e}")
            return None
        if delivery:
            return protect_phone_columns(delivery)
        return None
    return None


def _build_naver_delivery(files, invoice_map, naver_template=None):
    """네이버 엑셀발송 파일을 만든다. 네이버 주문 파일이 없으면 None."""
    template_content, template_name = naver_template or (None, None)

    for file_name, content in files:
        delivery = create_naver_delivery_file(
            content, file_name, invoice_map,
            template_content=template_content,
            template_name=template_name,
        )
        if delivery:
            return delivery
    return None
