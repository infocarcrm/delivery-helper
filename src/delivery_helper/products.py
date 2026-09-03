"""상품명/상품코드를 표준 품목으로 분류하고 판매 수량을 집계하는 모듈."""

import re

import pandas as pd

from .config import ITEM_DISPLAY_ORDER, PRODUCT_SORT_ORDER

# 판매자/업체 상품코드 형식 (예: 'PH', 'SH_Re', 'oh re')
_CODE_RE = re.compile(r'^(IH|OH|PH|SH)(?:[ _\-]?(RE))?$')


def identify_product(name):
    """자유 형식 상품명을 표준 품목명으로 분류한다.

    스캐너 4종(IH/OH/PH/SH)은 리퍼 여부를 함께 판정해 '_Re' 접미사를 붙이고,
    부속 상품은 키워드로 매핑한다. 어디에도 걸리지 않으면 원본 상품명을 그대로 둔다.
    """
    name_str = str(name)
    name_upper = name_str.upper()
    name_lower = name_str.lower()

    # 리퍼 제품 여부 확인 (_Re 표기 또는 한글 '리퍼'/'리퍼제품')
    is_refurb = '_RE' in name_upper or '리퍼' in name_str

    # IH, OH, PH, SH 코드 우선 확인 (리퍼면 _Re 접미사 부착)
    for code in ('IH', 'OH', 'PH', 'SH'):
        if code in name_upper:
            return f"{code}_Re" if is_refurb else code

    # 기타 제품 매핑
    if '케이블s' in name_lower:
        return '케이블s'
    if '케이블' in name_str:
        return '케이블s' if '스위치' in name_str else '케이블(일반)'
    if '거치대' in name_str or '휴대폰' in name_str:
        return '휴대폰거치대'
    if '번호판' in name_str or '차량번호' in name_str:
        return '차량번호판'
    if '망치' in name_str or '차량용망치' in name_str:
        return '차량용망치'
    if '도막' in name_str or '측정기' in name_str:
        return '도막측정기'

    return name


def code_to_item(raw):
    """판매자/업체 상품코드를 표준 품목명으로 정규화한다.

    네이버 '판매자 상품코드', 쿠팡 '업체상품코드'처럼 코드가 명시된 컬럼은
    상품명보다 정확하므로 우선 신뢰한다. 코드 형식이 아니면 None을 돌려주어
    호출부가 identify_product()로 넘어가게 한다.
    """
    if raw is None or (isinstance(raw, float) and pd.isna(raw)):
        return None
    s = str(raw).strip()
    if not s:
        return None
    m = _CODE_RE.match(s.upper())
    if not m:
        return None
    return f"{m.group(1)}_Re" if m.group(2) else m.group(1)


def product_sort_key(item):
    """품목 나열 순서(IH_Re -> OH -> ... -> 기타)를 정하는 정렬 키."""
    return (PRODUCT_SORT_ORDER.get(str(item).strip().upper(), 7), str(item))


def format_item_counts(counts):
    """품목별 수량 dict를 'OH 2개, PH 1개' 형태의 품목명 문자열로 만든다.

    Returns:
        (표시 문자열, 정렬된 (품목, 수량) 리스트)
    """
    ordered = sorted(counts.items(), key=lambda kv: product_sort_key(kv[0]))
    parts = [f"{item} {int(qty)}개" if qty > 1 else str(item) for item, qty in ordered]
    return ", ".join(parts), ordered


def sort_item_summary(summary_df, item_col):
    """집계표를 품목 표시 순서대로 정렬한다."""
    df = summary_df.copy()
    df['순서'] = df[item_col].map(lambda x: ITEM_DISPLAY_ORDER.get(x, 99))
    df = df.sort_values(by=['순서', item_col]).drop(columns=['순서'])
    return df


def _split_paste_line(line):
    """탭 -> 콤마 순으로 구분자를 추정해 한 줄을 컬럼 리스트로 나눈다."""
    if '\t' in line:
        return [c.strip() for c in line.split('\t')]
    if ',' in line:
        return [c.strip() for c in line.split(',')]
    return [line.strip()]


def parse_pasted_sales(text, normalize=True):
    """시트에서 복사한 '상품명/수량' 텍스트를 파싱해 품목별 집계를 만든다.

    헤더 행 유무, 탭/콤마 구분, '상품명 수량' 한 줄 표기를 모두 허용한다.
    한 줄에 여러 상품이 콤마로 묶인 경우는 총 수량을 균등 분배한다.

    Returns:
        (집계 DataFrame(상품명, 수량), 총 수량)
    """
    lines = [l.strip() for l in text.splitlines() if l.strip()]
    if not lines:
        return pd.DataFrame(columns=['상품명', '수량']), 0

    name_idx = None
    qty_idx = None
    start_idx = 0

    # 첫 줄이 헤더인지 확인 (상품/품목 + 수량 컬럼이 모두 있으면 헤더로 간주)
    header_cols = _split_paste_line(lines[0])
    for idx, col in enumerate(header_cols):
        col_str = str(col)
        if any(k in col_str for k in ['상품', '품목']):
            name_idx = idx
        if '수량' in col_str:
            qty_idx = idx
    if name_idx is not None and qty_idx is not None:
        start_idx = 1

    parsed = []
    for line in lines[start_idx:]:
        cols = _split_paste_line(line)

        name = ""
        qty_str = ""

        if name_idx is not None and qty_idx is not None and len(cols) > max(name_idx, qty_idx):
            name = cols[name_idx]
            qty_str = cols[qty_idx]
        elif len(cols) >= 2:
            name = cols[0]
            for c in cols[1:]:
                if re.search(r'\d', c):
                    qty_str = c
                    break
        else:
            match = re.search(r'(\d+)\s*$', line)
            if match:
                qty_str = match.group(1)
                name = line[:match.start()].strip()

        if not name:
            continue

        qty_val = int(re.sub(r'[^0-9]', '', str(qty_str)) or 0)
        if qty_val <= 0:
            continue

        raw_name = str(name).strip()
        name_parts = [n.strip() for n in raw_name.split(',') if n.strip()]
        if not name_parts:
            continue

        if len(name_parts) == 1:
            final_name = identify_product(name_parts[0]) if normalize else name_parts[0]
            parsed.append({'상품명': final_name, '수량': qty_val})
        else:
            # 한 줄에 묶인 여러 상품은 총 수량을 나눠 배분 (4개 상품 / 수량 4 -> 각 1개)
            base_qty = qty_val // len(name_parts)
            remainder = qty_val % len(name_parts)
            for idx, part in enumerate(name_parts):
                part_qty = base_qty + (1 if idx < remainder else 0)
                if part_qty <= 0:
                    continue
                final_name = identify_product(part) if normalize else part
                parsed.append({'상품명': final_name, '수량': part_qty})

    if not parsed:
        return pd.DataFrame(columns=['상품명', '수량']), 0

    df = pd.DataFrame(parsed)
    summary = df.groupby('상품명')['수량'].sum().reset_index()
    total_qty = int(summary['수량'].sum())
    return summary, total_qty
