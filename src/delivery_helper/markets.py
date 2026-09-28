"""마켓 파일을 식별하고, 마켓마다 다른 컬럼을 공통 스키마로 변환하는 모듈.

마켓별 엑셀은 컬럼명/헤더 위치/상품 표기가 모두 달라서, 이 모듈이
'어떤 마켓인지 판별 -> 공통 컬럼으로 매핑'까지를 책임진다.
아래 두 가지 공통 스키마를 만든다.

  1) 발주용   : process_data()          -> CJ택배 발주 파일의 원본이 되는 행
  2) 주문관리 : extract_management_rows() -> 주문관리시트 한 줄
"""

import pandas as pd

from .config import (
    CHANNEL_NAMES,
    MARKET_CONFIG,
    REQUIRED_11ST_COLUMNS,
    REQUIRED_DONGBAN_COLUMNS,
    REQUIRED_WADIZ_COLUMNS,
)
from .products import code_to_item, format_item_counts, identify_product
from .utils import clean_phone, get_message, normalize_excel_id, pick_first_col, read_tabular_file


class MarketFileError(Exception):
    """마켓 파일을 읽거나 매핑하는 데 실패했을 때 발생."""


def detect_market_by_columns(df):
    """파일명으로 마켓을 알 수 없을 때 컬럼 구성으로 마켓을 추정한다."""
    cols = set(df.columns.astype(str))

    # 와디즈 감지 (고유 컬럼)
    if REQUIRED_WADIZ_COLUMNS.issubset(cols):
        return 'wadiz'

    # 동반성장몰 감지 (한글 헤더 기준)
    if REQUIRED_DONGBAN_COLUMNS.issubset(cols):
        return 'dongban'

    # 11번가 수기 주문시트 (수취인/연락처 컬럼명이 유동적)
    name_cols_11st = {'수취인', '받는분'}
    phone_cols_11st = {'휴대폰번호', '수취인연락처'}
    if (REQUIRED_11ST_COLUMNS.issubset(cols)
            and cols.intersection(name_cols_11st)
            and cols.intersection(phone_cols_11st)):
        return '11st_manual'

    return None


def resolve_market(file_name, content):
    """파일명 -> 컬럼 순으로 마켓을 판별한다.

    Returns:
        (market_key, config). 판별 실패 시 ('unknown', {}).
    """
    for key, config in MARKET_CONFIG.items():
        if config['key'] in file_name:
            return key, config

    # 파일명으로 매칭되지 않으면 컬럼 기반 탐지 (11번가 수기 시트 등)
    try:
        detected = detect_market_by_columns(read_tabular_file(content, file_name))
        if detected:
            return detected, MARKET_CONFIG[detected]

        # 상단에 안내 행이 있는 경우를 위한 추가 시도 (동반성장몰 1줄, 11번가 2줄)
        for skiprows in (1, 2):
            detected = detect_market_by_columns(
                read_tabular_file(content, file_name, skiprows=skiprows))
            if detected:
                config = dict(MARKET_CONFIG[detected])
                config['skip'] = skiprows
                return detected, config
    except Exception:
        pass

    return 'unknown', {}


def read_market_df(content, file_name, config, market_key, strip_columns=False):
    """마켓 설정에 맞춰 파일을 읽는다. 11번가는 헤더 위치가 달라 재시도한다."""
    df = read_tabular_file(content, file_name, skiprows=config.get('skip', 0))
    if strip_columns:
        df.columns = df.columns.astype(str).str.strip()

    # 11번가 주문시트는 파일명 매칭이 되더라도 헤더 위치가 다를 수 있어 재시도
    if market_key in ('11st', '11st_manual'):
        if not REQUIRED_11ST_COLUMNS.issubset(set(df.columns.astype(str))):
            df_retry = read_tabular_file(content, file_name, skiprows=2)
            if strip_columns:
                df_retry.columns = df_retry.columns.astype(str).str.strip()
            if REQUIRED_11ST_COLUMNS.issubset(set(df_retry.columns.astype(str))):
                df = df_retry

    return df


def read_naver_order_df(file_content, file_name):
    """네이버 주문 파일을 상품주문번호 컬럼이 잡힐 때까지 헤더 위치를 바꿔가며 읽는다."""
    for skiprows in (MARKET_CONFIG['naver']['skip'], 0):
        try:
            df = read_tabular_file(file_content, file_name, skiprows=skiprows)
            df.columns = df.columns.astype(str).str.strip()
            if '상품주문번호' in df.columns:
                return df
        except Exception:
            continue
    return None


# ==========================================
# 1) 발주 파일용 공통 스키마
# ==========================================
def process_data(file_name, content):
    """마켓 주문 파일을 발주 파일용 공통 컬럼으로 변환한다.

    Returns:
        공통 컬럼 DataFrame. 지원하지 않는 파일이면 빈 DataFrame.

    Raises:
        MarketFileError: 파일을 읽거나 컬럼을 매핑하지 못한 경우.
    """
    market_key, config = resolve_market(file_name, content)
    if market_key == 'unknown':
        return pd.DataFrame()

    try:
        df = read_market_df(content, file_name, config, market_key)
        mapper = _ORDER_MAPPERS.get(market_key)
        if mapper is None:
            return pd.DataFrame()

        mapped = mapper(df)
        mapped['마켓순서'] = config['order']
        return mapped
    except Exception as e:
        raise MarketFileError(f"{file_name} 처리 실패: {e}") from e


def _map_naver_order(df):
    return pd.DataFrame({
        '고객주문번호': df['주문번호'].astype(str),
        '받는분성명': df['수취인명'],
        '받는분전화번호': df['수취인연락처1'].apply(clean_phone),
        '받는분주소': df['통합배송지'],
        '배송메세지': df.apply(lambda r: get_message(r, ['배송메세지', '비고']), axis=1),
        # 판매자 상품코드가 있으면 상품명보다 정확하므로 우선 사용
        '품목': df.apply(
            lambda r: code_to_item(r.get('판매자 상품코드')) or identify_product(r.get('상품명', '')),
            axis=1,
        ),
        '수량': df['수량'],
        '내부정렬키': df['상품명'].astype(str),
    })


def _map_coupang_order(df):
    return pd.DataFrame({
        '고객주문번호': df['주문번호'].astype(str),
        '받는분성명': df['수취인이름'],
        '받는분전화번호': df['수취인전화번호'].apply(clean_phone),
        '받는분주소': df['수취인 주소'],
        '배송메세지': df.apply(lambda r: get_message(r, ['배송메세지', '비고']), axis=1),
        '품목': df.apply(
            lambda r: code_to_item(r.get('업체상품코드')) or identify_product(r.get('등록상품명', '')),
            axis=1,
        ),
        '수량': df['구매수(수량)'],
        '내부정렬키': df['업체상품코드'].astype(str),
    })


def _map_esm_order(df):
    return pd.DataFrame({
        '고객주문번호': df['주문번호'].astype(str),
        '받는분성명': df['수령인명'],
        '받는분전화번호': df['수령인 휴대폰'].apply(clean_phone),
        '받는분주소': df['주소'],
        '배송메세지': df.apply(
            lambda r: get_message(r, ['배송시 요구사항', '배송메세지', '비고']), axis=1),
        '품목': df['상품명'].apply(identify_product),
        '수량': df['수량'],
        '내부정렬키': df['상품명'].astype(str),
    })


def _map_11st_order(df):
    name_col = '수취인' if '수취인' in df.columns else '받는분'
    phone_col = '휴대폰번호' if '휴대폰번호' in df.columns else (
        '수취인연락처' if '수취인연락처' in df.columns else '전화번호'
    )
    return pd.DataFrame({
        '고객주문번호': df['주문번호'].astype(str),
        '받는분성명': df[name_col],
        '받는분전화번호': df[phone_col].apply(clean_phone),
        '받는분주소': df['주소'],
        '배송메세지': df.apply(
            lambda r: get_message(r, ['배송메시지', '배송메세지', '비고']), axis=1),
        '품목': df['상품명'].apply(identify_product),
        '수량': df['수량'],
        '내부정렬키': df['상품명'].astype(str),
    })


def _map_wadiz_order(df):
    return pd.DataFrame({
        '고객주문번호': df['주문 번호'].astype(str),
        '받는분성명': df['받는 분'],
        '받는분전화번호': df['받는 분 연락처'].apply(clean_phone),
        '받는분주소': df['배송지 주소'],
        '배송메세지': df.apply(
            lambda r: get_message(r, ['배송 요청 사항', '주문 요청 사항']), axis=1),
        '품목': df['주문 상품'].apply(identify_product),
        '수량': df['주문 수량'],
        '내부정렬키': df['주문 상품'].astype(str),
    })


def _map_own_order(df):
    return pd.DataFrame({
        '고객주문번호': df['주문번호'].astype(str),
        '받는분성명': df['수령인'],
        '받는분전화번호': df['핸드폰'].apply(clean_phone),
        '받는분주소': df['주소'],
        '배송메세지': df.apply(lambda r: get_message(r, ['비고', '배송메세지']), axis=1),
        '품목': df['주문상품명'].apply(identify_product),
        '수량': df['수량'],
        '내부정렬키': df['주문상품명'].astype(str),
    })


def _dongban_address(row):
    """동반성장몰은 주소와 상세주소가 나뉘어 있어 한 줄로 합친다."""
    parts = [row.get('주소'), row.get('상세주소')]
    return ' '.join(str(p).strip() for p in parts if pd.notna(p) and str(p).strip())


def _dongban_phone(row):
    """휴대폰을 우선 쓰고, 비어 있으면 전화번호로 대체한다."""
    return clean_phone(row.get('휴대폰')) or clean_phone(row.get('전화번호'))


def _map_dongban_order(df):
    return pd.DataFrame({
        '고객주문번호': df['주문아이디'].astype(str),
        '받는분성명': df['받으시는분'],
        '받는분전화번호': df.apply(_dongban_phone, axis=1),
        '받는분주소': df.apply(_dongban_address, axis=1),
        '배송메세지': df.apply(lambda r: get_message(r, ['배송 메세지']), axis=1),
        '품목': df['상품명'].apply(identify_product),
        '수량': df['수량'],
        '내부정렬키': df['상품명'].astype(str),
    })


_ORDER_MAPPERS = {
    'naver': _map_naver_order,
    'coupang': _map_coupang_order,
    'esm': _map_esm_order,
    '11st': _map_11st_order,
    '11st_manual': _map_11st_order,
    'wadiz': _map_wadiz_order,
    'own': _map_own_order,
    'dongban': _map_dongban_order,
}


def consolidate(group):
    """같은 수령인(성명+전화+주소)의 주문을 한 줄로 합친다.

    여러 상품이 한 배송지로 갈 때 'OH 2개, PH 1개'처럼 묶어 택배 한 건으로 만든다.
    """
    prod_counts = group.groupby('품목')['수량'].sum()
    item_text, _ = format_item_counts(prod_counts.to_dict())

    non_empty_msgs = group['배송메세지'][group['배송메세지'] != ""].unique()
    final_msg = non_empty_msgs[0] if len(non_empty_msgs) > 0 else ""

    return {
        '고객주문번호': group.iloc[0]['고객주문번호'],
        '받는분성명': group.iloc[0]['받는분성명'],
        '받는분전화번호': group.iloc[0]['받는분전화번호'],
        '받는분주소': group.iloc[0]['받는분주소'],
        '배송메세지': final_msg,
        '품목명': item_text,
        '기타1': group['수량'].sum(),
        '마켓순서': group.iloc[0]['마켓순서'],
        '최종정렬키': group['내부정렬키'].min(),
    }


# ==========================================
# 2) 주문관리시트용 공통 스키마
# ==========================================
def extract_management_rows(file_name, content, invoice_map, today_str):
    """마켓 주문 파일을 주문관리시트 행 목록으로 변환한다.

    Args:
        invoice_map: {고객주문번호: 송장번호} (CJ택배 출력 파일에서 생성)
        today_str: 시트에 기록할 날짜 문자열

    Returns:
        list[dict]. 지원하지 않는 파일이면 빈 리스트.
    """
    market_key, config = resolve_market(file_name, content)
    if market_key == 'unknown':
        return []

    df = read_market_df(content, file_name, config, market_key, strip_columns=True)
    channel_name = CHANNEL_NAMES.get(market_key, '기타')
    extractor = _MANAGEMENT_EXTRACTORS.get(market_key)
    if extractor is None:
        return []

    return extractor(df, channel_name, invoice_map, today_str)


def _management_row(today_str, channel, order_no, item, raw_name, qty,
                    buyer, receiver, phone, address, memo, invoice_map):
    return {
        '날짜': today_str,
        '채널': channel,
        '주문번호': order_no,
        '상품명': item,
        '상품명_원문': str(raw_name).strip(),
        '수량': qty,
        '주문인': buyer,
        '수취인': receiver,
        '전화번호': phone,
        '주소': address,
        '비고': memo,
        '송장번호': invoice_map.get(order_no, ''),
    }


def _extract_naver_rows(df, channel, invoice_map, today_str):
    buyer_col = pick_first_col(df.columns, ['구매자명', '주문자명', '구매자', '주문자'])
    df['final_msg'] = df.apply(lambda r: get_message(r, ['배송메세지', '비고']), axis=1)

    rows = []
    for _, row in df.iterrows():
        order_no = normalize_excel_id(row['주문번호'])
        rows.append(_management_row(
            today_str, channel, order_no,
            code_to_item(row.get('판매자 상품코드')) or identify_product(row.get('상품명', '')),
            row.get('상품명', ''), row.get('수량', ''),
            row.get(buyer_col, '') if buyer_col else '',
            row.get('수취인명', ''), clean_phone(row.get('수취인연락처1', '')),
            row.get('통합배송지', ''), row.get('final_msg', ''), invoice_map,
        ))
    return rows


def _extract_coupang_rows(df, channel, invoice_map, today_str):
    buyer_col = pick_first_col(df.columns, ['주문자명', '구매자', '주문자', '구매자명'])
    df['final_msg'] = df.apply(lambda r: get_message(r, ['배송메세지', '비고']), axis=1)

    rows = []
    for _, row in df.iterrows():
        order_no = normalize_excel_id(row['주문번호'])
        rows.append(_management_row(
            today_str, channel, order_no,
            code_to_item(row.get('업체상품코드')) or identify_product(row.get('등록상품명', '')),
            row.get('등록상품명', ''), row.get('구매수(수량)', ''),
            row.get(buyer_col, '') if buyer_col else '',
            row.get('수취인이름', ''), clean_phone(row.get('수취인전화번호', '')),
            row.get('수취인 주소', ''), row.get('final_msg', ''), invoice_map,
        ))
    return rows


def _esm_channel(order_no, default_channel):
    """ESM은 옥션/지마켓 주문이 한 파일에 섞여 있어 주문번호 패턴으로 구분한다."""
    if len(order_no) == 10:
        if order_no.startswith('2'):
            return '옥션'
        if order_no.startswith('4'):
            return '지마켓'
    return default_channel


def _extract_esm_rows(df, channel, invoice_map, today_str):
    buyer_col = pick_first_col(df.columns, ['주문자명', '구매자명', '주문자', '구매자'])
    df['final_msg'] = df.apply(
        lambda r: get_message(r, ['배송시 요구사항', '배송메세지', '비고']), axis=1)

    rows = []
    for _, row in df.iterrows():
        order_no = normalize_excel_id(row['주문번호'])
        rows.append(_management_row(
            today_str, _esm_channel(order_no, channel), order_no,
            identify_product(row.get('상품명', '')),
            row.get('상품명', ''), row.get('수량', ''),
            row.get(buyer_col, '') if buyer_col else '',
            row.get('수령인명', ''), clean_phone(row.get('수령인 휴대폰', '')),
            row.get('주소', ''), row.get('final_msg', ''), invoice_map,
        ))
    return rows


def _extract_11st_rows(df, channel, invoice_map, today_str):
    buyer_col = pick_first_col(df.columns, ['구매자', '주문자', '구매자명', '주문자명'])
    name_col = pick_first_col(df.columns, ['수취인', '받는분'])
    phone_col = pick_first_col(df.columns, ['휴대폰번호', '수취인연락처', '전화번호'])
    df['final_msg'] = df.apply(
        lambda r: get_message(r, ['배송메시지', '배송메세지', '비고']), axis=1)

    rows = []
    for _, row in df.iterrows():
        order_no = normalize_excel_id(row['주문번호'])
        rows.append(_management_row(
            today_str, channel, order_no,
            identify_product(row.get('상품명', '')),
            row.get('상품명', ''), row.get('수량', ''),
            row.get(buyer_col, '') if buyer_col else '',
            row.get(name_col, '') if name_col else '',
            clean_phone(row.get(phone_col, '')) if phone_col else '',
            row.get('주소', ''), row.get('final_msg', ''), invoice_map,
        ))
    return rows


def _extract_own_rows(df, channel, invoice_map, today_str):
    buyer_col = pick_first_col(df.columns, ['주문자', '구매자', '주문자명', '구매자명'])
    df['final_msg'] = df.apply(lambda r: get_message(r, ['비고', '배송메세지']), axis=1)

    rows = []
    for _, row in df.iterrows():
        order_no = normalize_excel_id(row['주문번호'])
        rows.append(_management_row(
            today_str, channel, order_no,
            identify_product(row.get('주문상품명', '')),
            row.get('주문상품명', ''), row.get('수량', ''),
            row.get(buyer_col, '') if buyer_col else '',
            row.get('수령인', ''), clean_phone(row.get('핸드폰', '')),
            row.get('주소', ''), row.get('final_msg', ''), invoice_map,
        ))
    return rows


def _extract_wadiz_rows(df, channel, invoice_map, today_str):
    buyer_col = pick_first_col(df.columns, ['서포터 이름', '주문자', '구매자', '주문자명', '구매자명'])
    df['final_msg'] = df.apply(
        lambda r: get_message(r, ['배송 요청 사항', '주문 요청 사항']), axis=1)

    rows = []
    for _, row in df.iterrows():
        order_no = normalize_excel_id(row.get('주문 번호', ''))
        rows.append(_management_row(
            today_str, channel, order_no,
            identify_product(row.get('주문 상품', '')),
            row.get('주문 상품', ''), row.get('주문 수량', ''),
            row.get(buyer_col, '') if buyer_col else '',
            row.get('받는 분', ''), clean_phone(row.get('받는 분 연락처', '')),
            row.get('배송지 주소', ''), row.get('final_msg', ''), invoice_map,
        ))
    return rows


def _extract_dongban_rows(df, channel, invoice_map, today_str):
    df['final_msg'] = df.apply(lambda r: get_message(r, ['배송 메세지']), axis=1)

    rows = []
    for _, row in df.iterrows():
        order_no = normalize_excel_id(row.get('주문아이디', ''))
        rows.append(_management_row(
            today_str, channel, order_no,
            identify_product(row.get('상품명', '')),
            row.get('상품명', ''), row.get('수량', ''),
            row.get('주문자', ''),
            row.get('받으시는분', ''), _dongban_phone(row),
            _dongban_address(row), row.get('final_msg', ''), invoice_map,
        ))
    return rows


_MANAGEMENT_EXTRACTORS = {
    'naver': _extract_naver_rows,
    'coupang': _extract_coupang_rows,
    'esm': _extract_esm_rows,
    '11st': _extract_11st_rows,
    '11st_manual': _extract_11st_rows,
    'own': _extract_own_rows,
    'wadiz': _extract_wadiz_rows,
    'dongban': _extract_dongban_rows,
}
