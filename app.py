"""자동 발주 파일 생성기 — Streamlit UI.

실제 데이터 처리는 모두 src/delivery_helper 패키지가 담당하고,
이 파일은 업로드/버튼/다운로드 등 화면 구성만 맡는다.
"""

import sys
from pathlib import Path

import pandas as pd
import streamlit as st

# src 레이아웃 패키지를 import 경로에 추가 (streamlit run app.py로 바로 실행하기 위함)
sys.path.insert(0, str(Path(__file__).parent / "src"))

from delivery_helper import (  # noqa: E402
    build_management_sheet,
    build_order_files,
    find_naver_delivery_template,
    now_kst,
    parse_pasted_sales,
    sort_item_summary,
    timestamp,
)
from delivery_helper.config import (  # noqa: E402
    NAVER_DELIVERY_TEMPLATE_NAME,
    NAVER_DELIVERY_XLS_MIME,
    XLSX_MIME,
)

st.set_page_config(
    page_title="자동 발주 파일 생성기",
    page_icon="📦",
    layout="wide",
)

USAGE_GUIDE = """
### 📦 발주 파일 생성
**파일 준비**
- **네이버 파일**: 암호가 있는 경우 먼저 제거해주세요
  - 엑셀 파일 열기 → F12 → 도구 → 일반 옵션 → 비밀번호 삭제 → 저장

**사용 순서**
1. 아래 "📂 파일 업로드"에서 각 마켓의 발주 파일을 업로드하세요 (여러 개 동시 선택 가능)
2. **발주 파일 생성** 버튼을 클릭하세요
3. 생성된 파일을 다운로드하세요 (여러 번 가능)
   - `MMDD_HH.xlsx`: CJ택배 업로드용 통합 발주 파일
   - `MMDD_HH_쿠팡_원본정렬.xlsx`: 쿠팡 파일 정렬본 (쿠팡 파일이 있는 경우)
4. 새로운 파일을 처리하려면 **초기화** 버튼을 누르고 다시 시작하세요

---

### 📋 주문관리 시트 생성
**파일 준비**
- **CJ택배 파일**: CJ 배송 실적 출력 파일 (운송장번호와 고객주문번호 포함, 여러 파일 가능)
- **마켓 주문 파일**: 각 마켓의 주문 내역 파일 (위에서 업로드한 파일 재사용 가능)

**사용 순서**
1. "📋 주문관리시트 생성" 섹션으로 이동하세요
2. CJ택배 파일을 업로드하세요
3. 마켓 주문 파일을 업로드하세요
   - 위에서 이미 업로드했다면 "위에서 업로드한 파일 사용하기" 체크박스 선택
4. **주문관리시트 생성** 버튼을 클릭하세요
5. 생성된 파일을 다운로드하세요
   - `주문관리_MMDD_HH.xlsx`: 송장번호 매칭된 통합 주문 관리 시트
   - `쿠팡발송_MMDD_HH.xlsx`: 쿠팡 발송용 파일 (원본 서식 유지 + 운송장번호)
   - `네이버발송_MMDD_HH.xls`: 네이버 엑셀발송용 파일 (상품주문번호 + CJ 송장번호)
6. 데이터 미리보기와 품목별 판매 집계를 확인하세요

**자동 기능**
- ✅ 같은 주문번호의 제품 자동 통합 (예: OH 2개, PH 1개 → 한 줄로 표시)
- ✅ CJ 고객주문번호와 매칭되는 송장번호 자동 입력
- ✅ 발주파일과 동일한 순서로 자동 정렬 (마켓별 → 제품별)
- ✅ 옥션/지마켓 자동 구분 (주문번호 패턴 분석)
- ✅ 제품명 자동 분류 (IH_Re, OH, OH_Re, PH, PH_Re, SH, SH_Re, 케이블, 거치대, 번호판 등)
- ✅ 쿠팡 발송 파일 자동 생성 (원본 서식 유지, 운송장번호 추가)
- ✅ 네이버 엑셀발송 파일 자동 생성 (배송방법: 택배,등기,소포 / 택배사: CJ대한통운)

---

### 📊 품목별 판매 집계
1. 상품명/수량을 복사해서 붙여넣기
   - 탭/콤마 구분 자동 인식
2. 집계 옵션 선택
   - 상품명 자동 분류 적용: OH/PH/SH, 케이블(일반), 케이블s 등으로 분류
   - 붙여넣기 즉시 자동 집계: 해제 시 "집계하기" 버튼으로 실행

---

### 📌 지원 마켓
- 네이버 스마트스토어 / 쿠팡(DeliveryList) / 와디즈(발송 처리용 주문)
- 자사몰(orders) / ESM(지마켓·옥션 - 신규주문) / 11번가(allList)
- 동반성장몰(orderProduct)

### 📦 지원 상품
- 기존 제품과 `_Re` 리퍼 제품을 각각 별도 품목으로 처리

### 💡 참고사항
- 파일명 시간 형식: MMDD_HH (예: 0206_15 = 2월 6일 오후 3시)
- 동일한 배송지로 여러 상품 주문 시 자동 통합
- 정렬 순서: 네이버→쿠팡→자사몰→ESM→11번가→와디즈→동반성장몰 / IH_Re→OH→OH_Re→PH→PH_Re→SH→SH_Re→기타
"""

SESSION_DEFAULTS = {
    # 발주 파일
    'order_result': None,
    'uploaded_market_files': None,
    # 주문관리시트
    'management_result': None,
    # 복붙 집계
    'paste_summary_ready': False,
}


def init_session_state():
    for key, value in SESSION_DEFAULTS.items():
        st.session_state.setdefault(key, value)


def read_uploads(uploaded_files):
    """Streamlit 업로드 객체를 (파일명, bytes) 목록으로 바꾼다."""
    return [(f.name, f.read()) for f in uploaded_files]


def download_button(label, data, file_name, mime=XLSX_MIME, **kwargs):
    st.download_button(
        label=label,
        data=data,
        file_name=file_name,
        mime=mime,
        use_container_width=True,
        **kwargs,
    )


# ==========================================
# 1) 발주 파일 생성
# ==========================================
def render_order_section():
    st.markdown("### 📂 파일 업로드")

    result = st.session_state.order_result

    if result and st.button("🔄 초기화 (새로운 파일 처리)", type="secondary"):
        st.session_state.order_result = None
        st.rerun()

    uploaded_files = st.file_uploader(
        "발주 파일을 선택하세요 (여러 파일 선택 가능)",
        type=['csv', 'xlsx', 'xls'],
        accept_multiple_files=True,
        help="네이버, 쿠팡, 자사몰, ESM, 11번가 등의 발주 파일을 모두 선택하세요",
        disabled=result is not None,
    )

    if uploaded_files and not result:
        st.success(f"✅ {len(uploaded_files)}개 파일 업로드됨")
        # 주문관리시트에서 재사용할 수 있도록 세션에 보관
        st.session_state.uploaded_market_files = read_uploads(uploaded_files)

        with st.expander("업로드된 파일 목록"):
            for file in uploaded_files:
                st.write(f"- {file.name}")

    if st.button("🚀 발주 파일 생성", type="primary",
                 disabled=not uploaded_files or result is not None):
        with st.spinner("파일 처리 중..."):
            order_result = build_order_files(st.session_state.uploaded_market_files or [])

        if order_result is None:
            st.error("❌ 처리할 수 있는 파일이 없습니다. 파일 형식을 확인해주세요.")
        else:
            for message in order_result.errors:
                st.warning(f"⚠️ {message}")
            st.session_state.order_result = order_result
            st.success("✅ 발주 파일 생성 완료!")
            st.rerun()

    if st.session_state.order_result:
        render_order_downloads(st.session_state.order_result)


def render_order_downloads(result):
    st.markdown("---")
    st.markdown("### 📥 파일 다운로드")
    st.info("💡 아래 버튼을 원하는 만큼 클릭하여 파일을 다운로드하세요. 다운로드 후에도 파일은 유지됩니다.")

    col1, col2 = st.columns(2)
    with col1:
        download_button("📄 발주 파일 다운로드", result.order_file, result.order_filename)

    if result.coupang_file:
        with col2:
            download_button("📄 쿠팡 정렬 파일 다운로드",
                            result.coupang_file, result.coupang_filename)

    with st.expander("📊 데이터 미리보기", expanded=True):
        st.dataframe(result.preview, use_container_width=True)
        st.info(f"총 주문 건수: {result.order_count}건")


# ==========================================
# 2) 주문관리시트 생성
# ==========================================
def render_management_section():
    st.markdown("---")
    st.markdown("## 📋 주문관리시트 생성 (송장번호 매칭)")
    st.markdown("발주 후 CJ택배에서 받은 송장번호 파일과 마켓 주문시트를 매칭하여 주문관리시트를 생성합니다.")

    col_a, col_b = st.columns(2)

    with col_a:
        cj_files = st.file_uploader(
            "CJ택배 출력 파일 업로드",
            type=['xlsx', 'xls', 'csv'],
            key="cj_upload",
            help="운송장번호와 고객주문번호가 포함된 CJ택배 출력 파일",
            accept_multiple_files=True,
        )

    with col_b:
        market_files = st.file_uploader(
            "마켓 주문시트 업로드",
            type=['xlsx', 'xls', 'csv'],
            accept_multiple_files=True,
            key="market_upload",
            help="네이버, 쿠팡, 11번가 등 마켓 주문시트",
        )

        use_existing = st.checkbox(
            "위에서 업로드한 파일 사용하기",
            value=False,
            disabled=not st.session_state.uploaded_market_files,
            help="발주 파일 생성에서 업로드한 마켓 주문시트를 재사용합니다",
        )

        if use_existing and st.session_state.uploaded_market_files:
            st.info(f"✅ {len(st.session_state.uploaded_market_files)}개의 업로드된 파일 사용")
            with st.expander("사용할 파일 목록"):
                for file_name, _ in st.session_state.uploaded_market_files:
                    st.write(f"- {file_name}")
            market_files = None

    naver_template_file = st.file_uploader(
        "네이버 엑셀발송 양식 업로드 (선택)",
        type=['xlsx', 'xls'],
        key="naver_template_upload",
        help=f"업로드하지 않으면 assets/templates/{NAVER_DELIVERY_TEMPLATE_NAME} 공식 샘플 규격을 자동으로 사용합니다.",
    )

    if st.button("🔗 주문관리시트 생성", type="primary", key="gen_order_mgmt"):
        if not cj_files:
            st.error("CJ택배 파일을 업로드해주세요")
        elif not use_existing and not market_files:
            st.error("마켓 주문시트를 업로드하거나 위의 파일을 사용하도록 체크해주세요")
        else:
            files = (st.session_state.uploaded_market_files
                     if use_existing else read_uploads(market_files))
            generate_management_sheet(read_uploads(cj_files), files, naver_template_file)

    if st.session_state.management_result:
        render_management_downloads(st.session_state.management_result)


def resolve_naver_template(uploaded_template):
    """업로드된 양식이 있으면 그것을, 없으면 리포지토리에 포함된 공식 양식을 쓴다."""
    if uploaded_template:
        return uploaded_template.read(), uploaded_template.name

    local_template = find_naver_delivery_template()
    if local_template:
        return local_template.read_bytes(), local_template.name
    return None


def generate_management_sheet(cj_files, market_files, naver_template_file):
    with st.spinner("주문관리시트 생성 중..."):
        try:
            result = build_management_sheet(
                cj_files, market_files,
                naver_template=resolve_naver_template(naver_template_file),
            )
        except Exception as e:
            st.error(f"❌ 오류 발생: {e}")
            return

    if result is None:
        st.error("❌ 처리할 수 있는 주문 데이터가 없습니다.")
        return

    for message in result.errors:
        st.warning(f"⚠️ {message}")
    st.session_state.management_result = result
    st.success("✅ 주문관리시트 생성 완료!")
    st.rerun()


def render_management_downloads(result):
    st.markdown("### 📥 주문관리시트 다운로드")
    stamp = timestamp(now_kst())

    col1, col2, col3 = st.columns(3)
    with col1:
        download_button("📋 주문관리시트 다운로드",
                        result.management_file, result.management_filename)

    if result.coupang_delivery:
        with col2:
            download_button("📦 쿠팡 발송 파일 다운로드",
                            result.coupang_delivery, f"쿠팡발송_{stamp}.xlsx")

    if result.naver_delivery:
        with col3:
            naver = result.naver_delivery
            download_button(
                "📦 네이버 발송 파일 다운로드",
                naver['data'],
                f"네이버발송_{stamp}.{naver.get('extension', 'xls')}",
                mime=naver.get('mime', NAVER_DELIVERY_XLS_MIME),
            )

    st.info(f"총 {result.total_count}건 | 송장번호 매칭 {result.matched_count}건")
    if result.merged_filled_count:
        st.caption(
            f"한 택배로 합쳐진 주문 {result.merged_filled_count}건에 "
            "같은 송장번호를 채웠습니다. 발송 처리 전에 확인해 주세요."
        )

    with st.expander("📊 데이터 미리보기", expanded=True):
        st.dataframe(result.preview, use_container_width=True)

    if result.raw_rows:
        render_management_summary(result.raw_rows)

    if st.button("🔄 새 주문관리시트 생성", key="reset_mgmt"):
        st.session_state.management_result = None
        st.rerun()


def render_management_summary(raw_rows):
    """주문관리시트 원본 행으로 품목별 판매 수량을 집계해 보여준다."""
    with st.expander("📈 품목별 판매 집계", expanded=False):
        raw_df = pd.DataFrame(raw_rows)
        use_normalized = st.checkbox(
            "상품명 자동 분류 적용 (OH/PH/SH 등)",
            value=False,
            key="mgmt_summary_normalize",
            help="체크하면 상품명을 OH/PH/SH, 케이블 등으로 자동 분류해 집계합니다",
        )

        summary_col = '상품명' if use_normalized else '상품명_원문'
        if summary_col not in raw_df.columns:
            summary_col = '상품명'

        summary = raw_df.groupby(summary_col)['수량'].sum().reset_index()
        summary.columns = ['품목', '판매 수량']
        summary = sort_item_summary(summary, '품목')

        st.dataframe(summary, use_container_width=True, hide_index=True)
        st.info(f"총 품목 수: {len(summary)}개")


# ==========================================
# 3) 품목별 판매 집계 (복붙 입력)
# ==========================================
def render_paste_summary_section():
    st.markdown("---")
    st.markdown("## 📊 품목별 판매 집계 (복붙 입력)")
    st.markdown("오전/오후 발주 후 시트에서 상품명과 수량을 복사해 붙여넣으면 품목별/하루 총 판매량을 집계합니다.")

    toggle_col1, toggle_col2, _ = st.columns([1, 1, 2])
    with toggle_col1:
        normalize_names = st.checkbox(
            "상품명 자동 분류 적용 (OH/PH/SH 등)",
            value=True,
            help="상품명을 OH/PH/SH, 케이블, 거치대 등으로 자동 분류합니다",
        )
    with toggle_col2:
        auto_calc = st.checkbox(
            "붙여넣기 즉시 자동 집계",
            value=True,
            help="체크 해제 시 '집계하기' 버튼을 눌러야 집계됩니다",
        )

    def mark_paste_ready():
        st.session_state.paste_summary_ready = True

    pasted_text = st.text_area(
        "상품명과 수량을 붙여넣기",
        placeholder="예)\n상품명\t수량\nOH\t2\nPH\t1\n케이블\t3",
        height=160,
        on_change=mark_paste_ready if auto_calc else None,
        key="paste_input",
    )

    col_calc, _ = st.columns([1, 3])
    with col_calc:
        if st.button("집계하기", type="primary"):
            st.session_state.paste_summary_ready = True

    if not (st.session_state.paste_summary_ready and pasted_text.strip()):
        return

    summary_df, total_qty = parse_pasted_sales(pasted_text, normalize=normalize_names)
    if summary_df.empty:
        st.warning("집계할 데이터가 없습니다. 붙여넣은 내용을 확인해주세요.")
        return

    summary_df = sort_item_summary(summary_df, '상품명')
    summary_df.columns = ['품목', '판매 수량']
    st.dataframe(summary_df, use_container_width=True, hide_index=True)
    st.info(f"하루 총 판매 수량: {total_qty}개")


def main():
    init_session_state()

    st.title("📦 자동 발주 파일 생성기")
    st.markdown("---")

    with st.expander("📖 사용법", expanded=False):
        st.markdown(USAGE_GUIDE)

    render_order_section()
    render_management_section()
    render_paste_summary_section()

    st.markdown("---")
    st.markdown(
        """
        <div style='text-align: center; color: gray;'>
        자동 발주 파일 생성기 | Made by 🦖 DandiHaza
        </div>
        """,
        unsafe_allow_html=True,
    )


main()
