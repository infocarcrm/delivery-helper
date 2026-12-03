"""업로드 -> 최종 엑셀 산출물까지의 전체 흐름 테스트."""

import io

import openpyxl
import pandas as pd

from delivery_helper.config import CJ_ORDER_COLUMNS
from delivery_helper.pipeline import (
    build_invoice_map,
    build_management_sheet,
    build_order_files,
    read_cj_frames,
)


def read_excel(data):
    return pd.read_excel(io.BytesIO(data))


def cell(data, row, column):
    """엑셀 셀의 실제 값과 표시 서식을 확인한다 (pandas는 읽으면서 숫자로 바꿔버린다)."""
    ws = openpyxl.load_workbook(io.BytesIO(data)).active
    target = ws.cell(row=row, column=column)
    return target.value, target.number_format


def test_build_order_files_merges_markets(naver_file, coupang_file):
    result = build_order_files([naver_file, coupang_file])

    assert result is not None
    assert result.errors == []
    assert result.order_filename.endswith('.xlsx')

    df = read_excel(result.order_file)
    assert list(df.columns) == CJ_ORDER_COLUMNS
    # 네이버 2건은 같은 배송지라 1줄로 합쳐지고, 쿠팡 1건이 더해져 총 2줄
    assert len(df) == 2
    assert result.order_count == 2

    # 마켓 순서: 네이버(1) -> 쿠팡(2)
    assert list(df['받는분성명']) == ['김수취', '박수취']
    assert df.iloc[0]['품목명'] == 'OH 2개, PH_Re'
    # 전화번호는 텍스트 서식으로 저장되어 앞자리 0이 살아있어야 한다
    phone_col = CJ_ORDER_COLUMNS.index('받는분전화번호') + 1
    assert cell(result.order_file, 2, phone_col) == ('01011112222', '@')


def test_build_order_files_creates_coupang_sorted_copy(coupang_file):
    result = build_order_files([coupang_file])
    assert result.coupang_file is not None
    assert result.coupang_filename.endswith('_쿠팡_원본정렬.xlsx')


def test_build_order_files_returns_none_without_known_market():
    _, content = ('DeliveryList.xlsx', b'')
    assert build_order_files([('메모.txt', b'not-an-excel')]) is None


def test_build_invoice_map_normalizes_ids(cj_file):
    invoice_map = build_invoice_map(read_cj_frames([cj_file]))
    # 엑셀이 숫자로 읽어도 '123456789012.0'이 아닌 문자열 키/값이어야 한다
    assert invoice_map['2026060812345678'] == '123456789012'
    assert invoice_map['30001112223'] == '987654321098'


def test_build_management_sheet_matches_invoices(naver_file, coupang_file, cj_file):
    result = build_management_sheet([cj_file], [naver_file, coupang_file])

    assert result is not None
    assert result.total_count == 3          # 네이버 주문 2건 + 쿠팡 1건
    # CJ 파일에는 2건만 있지만, 네이버 두 번째 주문은 첫 주문과 한 택배로 합쳐졌으므로
    # 같은 송장번호가 채워져 3건 모두 매칭된다
    assert result.matched_count == 3
    assert result.merged_filled_count == 1

    df = read_excel(result.management_file)
    assert list(df.columns) == [
        '날짜', '채널', '주문번호', '상품명', '수량',
        '주문인', '수취인', '전화번호', '주소', '비고', '송장번호',
    ]
    assert list(df['채널']) == ['네이버', '네이버', '쿠팡']


def test_build_management_sheet_creates_delivery_files(naver_file, coupang_file, cj_file):
    result = build_management_sheet([cj_file], [naver_file, coupang_file])

    # 쿠팡 발송 파일: 원본 컬럼 + 운송장번호
    coupang_df = read_excel(result.coupang_delivery)
    assert '운송장번호' in coupang_df.columns
    assert str(coupang_df.iloc[0]['운송장번호']) == '987654321098'

    # 네이버 발송 파일: 공식 업로드 규격 4개 컬럼
    assert result.naver_delivery['extension'] in ('xls', 'xlsx')
    naver_df = read_excel(result.naver_delivery['data'])
    assert list(naver_df.columns) == ['상품주문번호', '배송방법', '택배사', '송장번호']
    assert set(naver_df['택배사']) == {'CJ대한통운'}


def test_build_management_sheet_returns_none_without_orders(cj_file):
    assert build_management_sheet([cj_file], [('메모.txt', b'not-an-excel')]) is None


def test_merged_orders_share_invoice(naver_file, coupang_file, cj_file):
    """한 택배로 합쳐진 주문은 주문관리 파일과 네이버 발송 파일에 같은 송장번호가 들어가야 한다."""
    result = build_management_sheet([cj_file], [naver_file, coupang_file])

    df = read_excel(result.management_file)
    df['주문번호'] = df['주문번호'].astype(str)
    df['송장번호'] = df['송장번호'].astype(str)
    naver = df[df['채널'] == '네이버'].set_index('주문번호')['송장번호']
    assert naver['2026060812345678'] == '123456789012'
    assert naver['2026060812345679'] == '123456789012'

    naver_df = read_excel(result.naver_delivery['data'])
    assert set(naver_df['송장번호'].astype(str)) == {'123456789012'}
    assert len(naver_df) == 2


def test_fill_invoices_skips_conflicting_group(naver_file):
    """묶음 안에서 송장번호가 서로 다르면 손대지 않는다."""
    from delivery_helper.pipeline import fill_invoices_for_merged_orders

    conflicting = {'2026060812345678': '111', '2026060812345679': '222'}
    filled, added = fill_invoices_for_merged_orders([naver_file], conflicting)
    assert filled == conflicting
    assert added == 0
