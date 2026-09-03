"""자동 발주 파일 생성기 코어 로직.

Streamlit UI(app.py)와 분리된 순수 데이터 처리 계층으로,
UI 없이도 그대로 호출하거나 테스트할 수 있다.

    from delivery_helper import build_order_files
    result = build_order_files([(파일명, 파일바이트), ...])
"""

from .config import MARKET_CONFIG, find_naver_delivery_template
from .markets import (
    MarketFileError,
    consolidate,
    detect_market_by_columns,
    extract_management_rows,
    process_data,
)
from .pipeline import (
    ManagementResult,
    OrderFileResult,
    build_invoice_map,
    build_management_sheet,
    build_order_files,
    now_kst,
    timestamp,
)
from .products import code_to_item, identify_product, parse_pasted_sales, sort_item_summary

__version__ = "1.6.0"

__all__ = [
    "MARKET_CONFIG",
    "MarketFileError",
    "ManagementResult",
    "OrderFileResult",
    "build_invoice_map",
    "build_management_sheet",
    "build_order_files",
    "code_to_item",
    "consolidate",
    "detect_market_by_columns",
    "extract_management_rows",
    "find_naver_delivery_template",
    "identify_product",
    "now_kst",
    "parse_pasted_sales",
    "process_data",
    "sort_item_summary",
    "timestamp",
]
