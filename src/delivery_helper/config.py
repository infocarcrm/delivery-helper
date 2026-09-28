"""마켓별 파일 규격과 출력 파일 상수를 한곳에 모아둔 설정 모듈."""

from pathlib import Path

# ==========================================
# 마켓 식별 설정
# ==========================================
# key   : 파일명에 포함되면 해당 마켓으로 판단하는 키워드
# skip  : 데이터 헤더 앞에 붙는 안내 행 수 (pandas skiprows)
# order : 발주 파일에서의 마켓 정렬 순서
MARKET_CONFIG = {
    'naver':       {'key': '스마트스토어',      'skip': 1, 'order': 1},
    'coupang':     {'key': 'DeliveryList',    'skip': 0, 'order': 2},
    'own':         {'key': 'orders',          'skip': 0, 'order': 3},
    'esm':         {'key': '신규주문',          'skip': 0, 'order': 4},
    '11st':        {'key': 'allList',         'skip': 2, 'order': 5},
    '11st_manual': {'key': '11번가',           'skip': 0, 'order': 5},
    'wadiz':       {'key': '발송 처리용 주문',   'skip': 0, 'order': 6},
    # 동반성장몰: 1행 영문 헤더, 2행 한글 헤더 -> 한글 헤더 기준으로 읽는다
    'dongban':     {'key': 'orderProduct',    'skip': 1, 'order': 7},
}

# 주문관리시트에 표기할 채널명
CHANNEL_NAMES = {
    'naver': '네이버',
    'coupang': '쿠팡',
    'own': '자사몰',
    'esm': '지마켓',
    '11st': '11번가',
    '11st_manual': '11번가',
    'wadiz': '와디즈',
    'dongban': '동반성장몰',
}

# 주문관리시트 정렬용 채널 순서 (발주 파일과 동일한 흐름 유지)
CHANNEL_SORT_ORDER = {
    '네이버': 1,
    '쿠팡': 2,
    '자사몰': 3,
    '옥션': 4,
    '지마켓': 4,
    '11번가': 5,
    '와디즈': 6,
    '동반성장몰': 7,
}

# 11번가 주문시트를 컬럼으로 식별할 때 필요한 최소 컬럼
REQUIRED_11ST_COLUMNS = {'주문번호', '주소', '상품명', '수량'}
REQUIRED_WADIZ_COLUMNS = {'주문 번호', '주문 상품', '주문 수량', '받는 분'}
REQUIRED_DONGBAN_COLUMNS = {'주문아이디', '상품명', '수량', '받으시는분', '휴대폰'}

# ==========================================
# 품목 정렬 순서
# ==========================================
# 발주/주문관리 시트에서 품목 나열 순서 (신품 → 리퍼 순으로 짝지어 배치)
PRODUCT_SORT_ORDER = {
    'IH_RE': 0,
    'OH': 1, 'OH_RE': 2,
    'PH': 3, 'PH_RE': 4,
    'SH': 5, 'SH_RE': 6,
}

# 품목별 집계표 표시 순서
ITEM_DISPLAY_ORDER = {
    'IH_Re': 0,
    'OH': 1, 'OH_Re': 2,
    'PH': 3, 'PH_Re': 4,
    'SH': 5, 'SH_Re': 6,
    '케이블(일반)': 7,
    '케이블s': 8,
    '휴대폰거치대': 9,
    '차량번호판': 10,
    '차량용망치': 11,
    '도막측정기': 12,
}

# ==========================================
# 출력 파일 규격
# ==========================================
# CJ택배 업로드용 발주 파일 컬럼 (순서 고정)
CJ_ORDER_COLUMNS = [
    '고객주문번호', '받는분성명', '받는분전화번호',
    '받는분주소(전체, 분할)', '배송메세지1', '품목명', '기타1',
]

# 전화번호처럼 텍스트로 보존해야 하는 컬럼 탐색 키워드
PHONE_COLUMN_KEYWORDS = ['전화', '연락처', '휴대폰']

# 네이버 엑셀발송 양식
NAVER_DELIVERY_TEMPLATE_NAME = "excelUploadSample.xls"
NAVER_DELIVERY_TEMPLATE_DIRS = [
    Path("assets") / "templates",
    Path("sample_data"),
    Path("."),
]
NAVER_DELIVERY_COLUMNS = ['상품주문번호', '배송방법', '택배사', '송장번호']
NAVER_DELIVERY_COLUMN_ALIASES = {
    '상품주문번호': ['상품주문번호'],
    '배송방법': ['배송방법', '배송 방법'],
    '택배사': ['택배사', '택배사명'],
    '송장번호': ['송장번호', '운송장번호'],
}
NAVER_DELIVERY_METHOD = "택배,등기,소포"
NAVER_DELIVERY_COMPANY = "CJ대한통운"
NAVER_DELIVERY_XLS_MIME = "application/vnd.ms-excel"
NAVER_DELIVERY_XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
XLSX_MIME = NAVER_DELIVERY_XLSX_MIME

# 파일명에 붙는 시각 표기 (예: 0205_15 = 2월 5일 15시)
FILENAME_TIME_FORMAT = '%m%d_%H'
TIMEZONE = "Asia/Seoul"


def find_naver_delivery_template():
    """리포지토리에 포함된 네이버 엑셀발송 양식 경로를 찾는다. 없으면 None."""
    for directory in NAVER_DELIVERY_TEMPLATE_DIRS:
        path = directory / NAVER_DELIVERY_TEMPLATE_NAME
        if path.exists():
            return path
    return None
