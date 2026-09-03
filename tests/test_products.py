"""품목 분류/집계 로직 테스트."""

import pandas as pd
import pytest

from delivery_helper.products import (
    code_to_item,
    format_item_counts,
    identify_product,
    parse_pasted_sales,
    sort_item_summary,
)


@pytest.mark.parametrize("name, expected", [
    ('인포카 자동차 스캐너 [ IO180-PH ]', 'PH'),
    ('[인포카 4세대] I리퍼제품I 스캐너 [ IO180-SH ]', 'SH_Re'),
    ('스캐너 OH_Re 상품', 'OH_Re'),
    ('OBD 케이블s', '케이블s'),
    ('스위치 케이블', '케이블s'),
    ('연장 케이블', '케이블(일반)'),
    ('휴대폰 거치대', '휴대폰거치대'),
    ('차량번호판 가리개', '차량번호판'),
    ('도막측정기', '도막측정기'),
])
def test_identify_product(name, expected):
    assert identify_product(name) == expected


def test_identify_product_keeps_unknown_name():
    assert identify_product('정체불명 상품') == '정체불명 상품'


@pytest.mark.parametrize("raw, expected", [
    ('PH', 'PH'),
    ('SH_Re', 'SH_Re'),
    ('ph_re', 'PH_Re'),
    ('PH-Re', 'PH_Re'),
    ('OH Re', 'OH_Re'),
    ('IH_Re', 'IH_Re'),
    ('', None),
    (None, None),
    ('알 수 없는 코드', None),
])
def test_code_to_item(raw, expected):
    assert code_to_item(raw) == expected


def test_format_item_counts_orders_and_labels():
    text, ordered = format_item_counts({'PH': 1, 'OH': 2})
    assert text == 'OH 2개, PH'              # 수량이 1이면 개수 표기를 생략
    assert [item for item, _ in ordered] == ['OH', 'PH']


def test_parse_pasted_sales_with_header():
    summary, total = parse_pasted_sales("상품명\t수량\nIO180-OH\t2\nIO180-PH\t1")
    assert total == 3
    assert dict(zip(summary['상품명'], summary['수량'])) == {'OH': 2, 'PH': 1}


def test_parse_pasted_sales_without_header_and_comma_split():
    # 한 줄에 여러 상품이 묶인 경우 수량을 균등 분배한다
    summary, total = parse_pasted_sales("IO180-OH\t1\n\"IO180-OH, IO180-PH\"\t2")
    assert total == 3
    assert dict(zip(summary['상품명'], summary['수량']))['OH'] == 2


def test_parse_pasted_sales_ignores_empty_and_zero():
    summary, total = parse_pasted_sales("\n  \nIO180-PH\t0\n")
    assert summary.empty and total == 0


def test_sort_item_summary_follows_display_order():
    df = pd.DataFrame({'품목': ['케이블s', 'PH', 'OH'], '판매 수량': [1, 2, 3]})
    assert list(sort_item_summary(df, '품목')['품목']) == ['OH', 'PH', '케이블s']
