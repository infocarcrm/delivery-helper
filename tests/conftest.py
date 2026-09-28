"""테스트용 인메모리 마켓 주문 파일 생성 헬퍼."""

import io

import pandas as pd
import pytest


def excel_bytes(df, startrow=0):
    """DataFrame을 엑셀 바이트로 만든다. startrow로 상단 안내 행을 흉내 낸다."""
    buf = io.BytesIO()
    df.to_excel(buf, index=False, startrow=startrow)
    buf.seek(0)
    return buf.getvalue()


@pytest.fixture
def naver_file():
    """네이버 스마트스토어 주문 파일 (상단 안내 행 1줄 = MARKET_CONFIG skip)."""
    df = pd.DataFrame([
        {
            '주문번호': '2026060812345678', '상품주문번호': '2026060812345678_1',
            '구매자명': '김구매', '수취인명': '김수취', '수취인연락처1': '010-1111-2222',
            '통합배송지': '서울시 강남구 1', '배송메세지': '문앞에 두세요',
            '판매자 상품코드': 'PH_Re', '상품명': '인포카 I리퍼제품I 스캐너 IO180-PH', '수량': 1,
        },
        {
            # 같은 수취인의 두 번째 주문 -> 발주 파일에서 한 줄로 합쳐져야 한다
            '주문번호': '2026060812345679', '상품주문번호': '2026060812345679_1',
            '구매자명': '김구매', '수취인명': '김수취', '수취인연락처1': '010-1111-2222',
            '통합배송지': '서울시 강남구 1', '배송메세지': '',
            '판매자 상품코드': 'OH', '상품명': '인포카 스캐너 IO180-OH', '수량': 2,
        },
    ])
    return '스마트스토어_주문내역.xlsx', excel_bytes(df, startrow=1)


@pytest.fixture
def coupang_file():
    """쿠팡 DeliveryList 파일."""
    df = pd.DataFrame([
        {
            '주문번호': '30001112223', '수취인이름': '박수취', '수취인전화번호': '010-3333-4444',
            '수취인 주소': '부산시 해운대구 2', '배송메세지': '',
            '업체상품코드': 'SH', '등록상품명': '인포카 자동차 스캐너 [ IO180-SH ]',
            '구매수(수량)': 1,
        },
    ])
    return 'DeliveryList_20260608.xlsx', excel_bytes(df)


@pytest.fixture
def dongban_file():
    """동반성장몰 주문 파일 (1행 영문 헤더 + 2행 한글 헤더)."""
    rows = [
        {
            '주문아이디': 'B20260921173132412668', '주문자': '권주문', '상품명': '인포카 4세대 자동차 스캐너 IO180-PH',
            '수량': 1, '받으시는분': '권수취', '주소': '경기 고양시 일산서구 1', '상세주소': '503동 208호',
            '전화번호': None, '휴대폰': '010-5555-6666', '배송 메세지': '경비실',
        },
    ]
    english = ['orderId', 'buyerName', 'productName', 'quantity', 'receiver',
               'address', 'detailedAddress', 'phone', 'cellPhone', 'deliveryMessage']
    df = pd.DataFrame(rows)
    raw = pd.DataFrame([list(df.columns)] + df.values.tolist(), columns=english)
    return 'orderProduct_20260928152436.xlsx', excel_bytes(raw)


@pytest.fixture
def cj_file():
    """CJ택배 배송 실적 출력 파일 (고객주문번호 <-> 운송장번호)."""
    df = pd.DataFrame([
        {'고객주문번호': '2026060812345678', '운송장번호': 123456789012},
        {'고객주문번호': '30001112223', '운송장번호': 987654321098},
    ])
    return 'CJ배송실적.xlsx', excel_bytes(df)
