# 📦 자동 발주 파일 생성기 (Delivery Helper)

> 7개 온라인 마켓의 주문 파일을 하나의 CJ택배 발주 파일로 자동 변환하고,
> 발급된 송장번호를 다시 각 마켓 발송 양식으로 되돌려주는 실무용 웹 애플리케이션입니다.

[![Streamlit](https://img.shields.io/badge/Streamlit-1.31+-FF4B4B?logo=streamlit&logoColor=white)](https://streamlit.io)
[![Python](https://img.shields.io/badge/Python-3.9+-3776AB?logo=python&logoColor=white)](https://www.python.org)
[![Tests](https://img.shields.io/badge/tests-44%20passed-brightgreen)](tests/)

**🚀 배포된 서비스: https://delivery-doumi.streamlit.app/** (로그인 없이 바로 사용 가능)

> **운영 저장소 안내**
> 회사 운영과 수정은 [`infocarcrm/delivery-helper`](https://github.com/infocarcrm/delivery-helper)에서 합니다.
> 이 저장소는 원본 [`DandiHaza/delivery-helper`](https://github.com/DandiHaza/delivery-helper)의 포크입니다.
> 검토 요청(PR)을 만들 때는 받는 곳(base repository)이 `infocarcrm/delivery-helper`인지 꼭 확인하세요. 포크는 기본값이 원본으로 잡혀 있습니다.

---

## 📌 왜 만들었나

전자기기(자동차 스캐너)를 7개 마켓에 판매하면서, 하루 두 번(오전·오후) 아래 작업을 사람이 손으로 하고 있었습니다.

| 기존 수작업 | 문제 |
| --- | --- |
| 마켓 7곳에서 주문 파일을 각각 내려받아 엑셀에 복사·붙여넣기 | 마켓마다 컬럼명·헤더 위치·상품 표기가 전부 다름 |
| 같은 사람이 여러 상품을 시킨 주문을 눈으로 찾아 합치기 | 누락 시 택배가 2건으로 나가 배송비 손실 |
| CJ택배에서 받은 송장번호를 마켓별 양식에 다시 옮겨 적기 | 마켓마다 업로드 양식이 다르고, 전화번호 앞 `0`이 사라짐 |
| 오늘 몇 개 팔렸는지 상품별로 세기 | 리퍼(`_Re`) 제품과 신품이 섞여 집계 오류 |

**약 40분이 걸리던 작업을 파일 업로드 → 버튼 클릭 → 다운로드, 1분 내로 줄이는 것**이 이 프로젝트의 목표입니다.

---

## ⚙️ 동작 흐름

```mermaid
flowchart TD
    A["마켓 주문 파일<br/>(네이버·쿠팡·자사몰·ESM·11번가·와디즈·동반성장몰)"] --> B["마켓 자동 인식<br/>파일명 → 컬럼 시그니처"]
    B --> C["공통 스키마 변환<br/>수취인 · 주소 · 품목 · 수량"]
    C --> D["배송지 기준 주문 통합<br/>OH 2개, PH 1개"]
    D --> E["📄 CJ택배 발주 파일<br/>MMDD_HH.xlsx"]

    E --> F["CJ택배 접수"]
    F --> G["송장번호 파일"]
    G --> H["주문번호 ↔ 송장번호 매칭"]
    C --> H
    H --> I["📋 주문관리시트"]
    H --> J["📦 쿠팡 발송 파일<br/>원본 서식 + 운송장번호"]
    H --> K["📦 네이버 엑셀발송 파일<br/>공식 업로드 규격"]
```

---

## ✨ 주요 기능

### 1. 발주 파일 생성
- 마켓 파일 여러 개를 한 번에 업로드 → **CJ택배 업로드용 통합 발주 파일** 생성
- 같은 배송지(성명+전화+주소)로 가는 주문을 자동 병합 → `OH 2개, PH 1개` 형태로 표기
- 마켓 순서(네이버 → 쿠팡 → 자사몰 → ESM → 11번가 → 와디즈 → 동반성장몰) → 품목 순서로 정렬
- 쿠팡은 창고 피킹용 **업체상품코드 정렬본**을 서식 그대로 별도 생성

### 2. 주문관리시트 생성 (송장번호 매칭)
- CJ택배 출력 파일의 `고객주문번호 ↔ 운송장번호`를 마켓 주문에 자동 매칭
- 채널·주문번호 단위로 상품을 합쳐 **주문관리시트** 생성
- **쿠팡 발송 파일**(원본 서식 유지 + 운송장번호)과 **네이버 엑셀발송 파일**(공식 업로드 규격) 자동 생성

### 3. 품목별 판매 집계
- 시트에서 복사한 `상품명 / 수량`을 붙여넣으면 즉시 품목별·하루 총 판매량 집계
- 탭/콤마 구분 자동 인식, 한 줄에 여러 상품이 묶인 경우 수량 균등 분배
- 원문 상품명 기준 집계 ↔ 자동 분류 기준 집계 토글

---

## 🗂 프로젝트 구조

```
Delivery-Helper/
├── app.py                      # Streamlit UI (화면 구성만 담당, 433줄)
├── src/delivery_helper/        # 코어 로직 (UI 없이 단독 실행·테스트 가능)
│   ├── config.py               # 마켓 규격·정렬 순서·출력 파일 상수
│   ├── utils.py                # 전화번호/주문번호 정규화 등 공통 유틸
│   ├── products.py             # 상품명·상품코드 → 표준 품목 분류, 판매 집계
│   ├── markets.py              # 마켓 자동 인식 + 마켓별 컬럼 → 공통 스키마 변환
│   ├── excel.py                # 서식을 유지한 채 정렬·텍스트 서식 적용
│   ├── exports.py              # 네이버/쿠팡 발송 파일 생성
│   └── pipeline.py             # 업로드 → 최종 산출물까지 전체 흐름
├── tests/                      # pytest 42개 (인메모리 엑셀로 전 구간 검증)
├── assets/templates/           # 마켓 공식 업로드 양식 (개인정보 없음)
├── sample_data/                # 실제 주문 파일 보관 (개인정보 → git 제외)
├── notebooks/                  # 최초 Colab 프로토타입
├── docs/CHANGELOG.md           # 버전별 변경 이력
└── .devcontainer/              # Codespaces / Dev Container 설정
```

**UI ↔ 로직 분리**가 이 구조의 핵심입니다. `app.py`는 `build_order_files()`와 `build_management_sheet()` 두 함수만 호출하며, 파일 파싱·병합·엑셀 생성은 전부 패키지 안에서 끝납니다. 덕분에 Streamlit을 띄우지 않고도 전체 로직을 테스트할 수 있습니다.

```python
from delivery_helper import build_order_files

result = build_order_files([("스마트스토어_0608.xlsx", data), ("DeliveryList_0608.xlsx", data2)])
result.order_file      # CJ택배 발주 파일 (bytes)
result.order_count     # 최종 주문 건수
```

---

## 🧩 설계 포인트

| 문제 | 해결 방법 |
| --- | --- |
| 마켓마다 파일명·헤더 위치가 다름 | **2단계 판별** — ① 파일명 키워드 매칭 ② 실패 시 컬럼 구성(시그니처)으로 추정, 안내 행이 있는 경우 `skiprows`를 바꿔 재시도 |
| 마켓별 컬럼 매핑이 if 분기로 비대해짐 | 마켓 키 → 매퍼 함수 **테이블**(`_ORDER_MAPPERS`, `_MANAGEMENT_EXTRACTORS`)로 전환. 마켓 추가 = 매퍼 1개 + 설정 1줄 |
| 상품명만으로는 리퍼(`_Re`) 구분이 불안정 | 네이버 '판매자 상품코드', 쿠팡 '업체상품코드'를 **우선 신뢰**하고, 코드가 없을 때만 상품명 키워드 분류로 폴백 |
| 엑셀에서 전화번호 앞 `0`이 사라지고 송장번호가 `1.23E+11`로 표기 | 모든 산출물의 전화·연락처·송장 컬럼에 **텍스트 서식(`@`)** 적용 후 저장 |
| 마켓 발송 파일은 원본 서식이 깨지면 업로드 거부 | pandas로 다시 쓰지 않고 **openpyxl로 셀 값·스타일(`_style`)을 그대로 옮겨** 정렬/컬럼 추가 |
| ESM 파일에 옥션·지마켓 주문이 섞여 있음 | 주문번호 패턴으로 자동 분리 (10자리 기준 `2…` → 옥션, `4…` → 지마켓) |
| 네이버는 `.xls` 규격만 허용 | `xlwt`로 공식 규격 `.xls` 생성, 라이브러리가 없는 환경에서는 양식 서식을 복사한 `.xlsx`로 폴백 |

---

## 🚀 실행 방법

```bash
# 1) 의존성 설치
pip install -r requirements.txt

# 2) 실행 (http://localhost:8501 자동 오픈)
streamlit run app.py
```

Dev Container / GitHub Codespaces를 사용하면 `.devcontainer/` 설정으로 의존성 설치와 실행까지 자동 처리됩니다.

### 테스트

```bash
pip install -r requirements-dev.txt
pytest            # 42 passed
```

테스트는 인메모리 엑셀 파일을 만들어 **마켓 인식 → 품목 분류 → 주문 통합 → 엑셀 산출물**까지 전 구간을 검증합니다.
전화번호 앞자리 `0` 보존, 송장 매칭 건수, 네이버 발송 파일 컬럼 규격도 포함됩니다.

---

## 📥 입력 / 📤 출력

### 지원 마켓

| 마켓 | 파일 인식 키워드 | 비고 |
| --- | --- | --- |
| 네이버 스마트스토어 | `스마트스토어` | 상단 안내 행 1줄 자동 처리, 암호 걸린 파일은 미리 해제 필요 |
| 쿠팡 | `DeliveryList` | 정렬본·발송 파일 추가 생성 |
| 자사몰 | `orders` | |
| ESM (지마켓·옥션) | `신규주문` | 주문번호 패턴으로 옥션/지마켓 자동 구분 |
| 11번가 | `allList`, `11번가` | 헤더 위치가 달라도 자동 탐색 |
| 와디즈 | `발송 처리용 주문` | 컬럼 구성으로도 자동 인식 |
| 동반성장몰 | `orderProduct` | 영문·한글 2줄 헤더 자동 처리, 주소+상세주소 합침, 컬럼 구성으로도 자동 인식 |

### 생성 파일

| 파일명 | 설명 |
| --- | --- |
| `MMDD_HH.xlsx` | CJ택배 업로드용 통합 발주 파일 |
| `MMDD_HH_쿠팡_원본정렬.xlsx` | 쿠팡 원본을 업체상품코드 순으로 정렬한 피킹용 파일 |
| `주문관리_MMDD_HH.xlsx` | 채널·주문번호·송장번호가 매칭된 통합 관리 시트 |
| `쿠팡발송_MMDD_HH.xlsx` | 쿠팡 원본 서식 + 운송장번호 |
| `네이버발송_MMDD_HH.xls` | 네이버 엑셀 일괄발송 규격 (배송방법 `택배,등기,소포` / 택배사 `CJ대한통운`) |

> 파일명의 `MMDD_HH`는 생성 시각입니다. 예) `0205_15` = 2월 5일 15시 (Asia/Seoul 기준)

### 품목 분류 규칙

- 스캐너 4종: `IH` · `OH` · `PH` · `SH` — 상품명에 `리퍼`/`_Re`가 있으면 `OH_Re`처럼 **별도 품목**으로 집계
- 부속 상품: `케이블(일반)`, `케이블s`, `휴대폰거치대`, `차량번호판`, `차량용망치`, `도막측정기`
- 어느 규칙에도 걸리지 않으면 원본 상품명을 그대로 유지 (누락 방지)

---

## 🛠 기술 스택

| 구분 | 사용 기술 |
| --- | --- |
| 언어 | Python 3.9+ |
| 웹 UI | Streamlit (Streamlit Community Cloud 배포) |
| 데이터 처리 | pandas |
| 엑셀 | openpyxl (.xlsx 서식 보존), xlrd / xlwt (.xls 입출력) |
| 테스트 | pytest |

---

## 📈 개발 히스토리

최초에는 Google Colab 노트북([notebooks/colab_prototype.ipynb](notebooks/colab_prototype.ipynb))으로 시작해,
실제 운영에 쓰면서 요구사항이 늘어나 웹 애플리케이션으로 발전시켰습니다.

| 버전 | 내용 |
| --- | --- |
| v1.0 | Colab 노트북 → Streamlit 웹앱 전환 |
| v1.2 | 주문관리시트, 쿠팡 발송 파일, 옥션/지마켓 자동 구분 |
| v1.3 | 와디즈 마켓 추가, 전화번호 텍스트 서식 적용 |
| v1.4 | 복붙 기반 품목별 판매 집계 |
| v1.5 | 리퍼(`_Re`) 제품 구분, 네이버 엑셀발송 파일 생성 |
| v1.6 | UI/로직 분리 리팩터링, 테스트 39개 도입 |
| v1.7 | 동반성장몰 마켓 추가 |

전체 변경 이력은 [docs/CHANGELOG.md](docs/CHANGELOG.md)를 참고하세요.

---

<div align="center">
자동 발주 파일 생성기 | Made by 🦖 DandiHaza
</div>
