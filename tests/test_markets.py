"""마켓 식별 및 공통 스키마 변환 테스트."""

import pandas as pd

from delivery_helper.markets import (
    consolidate,
    detect_market_by_columns,
    extract_management_rows,
    process_data,
    resolve_market,
)


def test_detect_market_by_columns_wadiz():
    df = pd.DataFrame(columns=['주문 번호', '주문 상품', '주문 수량', '받는 분'])
    assert detect_market_by_columns(df) == 'wadiz'


def test_detect_market_by_columns_11st():
    df = pd.DataFrame(columns=['주문번호', '주소', '상품명', '수량', '수취인', '휴대폰번호'])
    assert detect_market_by_columns(df) == '11st_manual'


def test_detect_market_by_columns_unknown():
    assert detect_market_by_columns(pd.DataFrame(columns=['a', 'b'])) is None


def test_resolve_market_by_filename(coupang_file):
    file_name, content = coupang_file
    market_key, config = resolve_market(file_name, content)
    assert market_key == 'coupang'
    assert config['order'] == 2


def test_process_data_maps_naver_columns(naver_file):
    file_name, content = naver_file
    df = process_data(file_name, content)

    assert list(df.columns) == [
        '고객주문번호', '받는분성명', '받는분전화번호', '받는분주소',
        '배송메세지', '품목', '수량', '내부정렬키', '마켓순서',
    ]
    assert df.iloc[0]['받는분전화번호'] == '01011112222'   # 하이픈 제거
    assert df.iloc[0]['품목'] == 'PH_Re'                 # 판매자 상품코드 우선
    assert set(df['마켓순서']) == {1}


def test_process_data_returns_empty_for_unknown_file(coupang_file):
    _, content = coupang_file
    assert process_data('알수없는파일.xlsx', content).empty


def test_consolidate_merges_same_receiver(naver_file):
    file_name, content = naver_file
    df = process_data(file_name, content)

    group = df.groupby(['받는분성명', '받는분전화번호', '받는분주소'], sort=False)
    merged = [consolidate(g) for _, g in group]

    assert len(merged) == 1
    assert merged[0]['품목명'] == 'OH 2개, PH_Re'   # 신품 -> 리퍼 순서
    assert merged[0]['기타1'] == 3
    assert merged[0]['배송메세지'] == '문앞에 두세요'   # 비어있지 않은 메시지 채택


def test_extract_management_rows_matches_invoice(naver_file):
    file_name, content = naver_file
    rows = extract_management_rows(
        file_name, content, {'2026060812345678': '123456789012'}, '2026.06.08')

    assert len(rows) == 2
    assert rows[0]['채널'] == '네이버'
    assert rows[0]['송장번호'] == '123456789012'
    assert rows[1]['송장번호'] == ''        # 매칭되는 송장이 없는 주문
    assert rows[0]['상품명_원문'].startswith('인포카')


def test_process_data_maps_dongban_columns(dongban_file):
    file_name, content = dongban_file
    df = process_data(file_name, content)

    row = df.iloc[0]
    assert row['고객주문번호'] == 'B20260921173132412668'
    assert row['받는분성명'] == '권수취'
    assert row['받는분전화번호'] == '01055556666'
    assert row['받는분주소'] == '경기 고양시 일산서구 1 503동 208호'   # 주소 + 상세주소
    assert row['배송메세지'] == '경비실'
    assert row['품목'] == 'PH'
    assert row['마켓순서'] == 7


def test_resolve_dongban_by_columns_without_keyword(dongban_file):
    _, content = dongban_file
    market_key, config = resolve_market('다운로드.xlsx', content)
    assert market_key == 'dongban'
    assert config['skip'] == 1


def test_extract_management_rows_dongban(dongban_file):
    file_name, content = dongban_file
    rows = extract_management_rows(
        file_name, content, {'B20260921173132412668': '123456789012'}, '2026.09.28')

    assert len(rows) == 1
    assert rows[0]['채널'] == '동반성장몰'
    assert rows[0]['주문인'] == '권주문'
    assert rows[0]['송장번호'] == '123456789012'
