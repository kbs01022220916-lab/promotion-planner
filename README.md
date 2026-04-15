# Promotion Planner (기획전 자동 기획)

이커머스 주간 기획전을 자동으로 기획하는 파이프라인입니다.

매 실행 시 **2개 기획전**을 동시 생성합니다:
1. **계절성 기획전** — 12개월 시즌 캘린더 기반
2. **트렌드 기획전** — 네이버 데이터랩 주간 급상승 키워드 기반

## 파이프라인

```
이력 로드 → 네이버 데이터랩 트렌드 조사 → 시즌 캘린더 매칭
→ 컨셉 도출 → Gemini 상품 전략 자문 → 상품 선정 → 산출물 생성 → 이력 저장
```

## 설치

```bash
git clone https://github.com/YOUR_USERNAME/promotion-planner.git
cd promotion-planner
pip install -r requirements.txt
```

## 설정

`.env.example`을 복사하여 `.env`를 만들고 값을 채웁니다:

```bash
cp .env.example .env
```

| 변수 | 설명 |
|------|------|
| `NAVER_CLIENT_ID` | 네이버 데이터랩 API Client ID |
| `NAVER_CLIENT_SECRET` | 네이버 데이터랩 API Client Secret |
| `GEMINI_API_KEY` | Google Gemini API Key |
| `PRODUCT_FILE` | 상품목록 엑셀 파일 경로 |
| `PRODUCT_SHEET` | 상품목록 시트명 (기본: `25%폐쇄몰`) |
| `HISTORY_FILE` | 기획전 이력 엑셀 파일 경로 |
| `OUTPUT_BASE_DIR` | 산출물 저장 기본 디렉토리 |

## 실행

```bash
# 전체 실행 (계절성 + 트렌드 2개)
python -X utf8 scripts/run_planning.py

# 트렌드 기획전만
python -X utf8 scripts/run_trend_only.py

# 계절성 기획전만
python -X utf8 scripts/run_seasonal_only.py
```

## 산출물

회차별 폴더(`{OUTPUT_BASE_DIR}/{N월N째주 요일}/`)에 생성:
- `기획서.docx` — 계절성+트렌드 합본 기획서
- `상품정보.xlsx` — 시트별 상품 목록

## 구조

```
promotion-planner/
├── .env.example        # 환경변수 템플릿
├── requirements.txt    # Python 패키지
├── data/
│   └── seasonal_themes.json   # 12개월 시즌 캘린더
└── scripts/
    ├── config.py              # 설정 관리 (.env 로드)
    ├── run_planning.py        # 메인 파이프라인
    ├── run_trend_only.py      # 트렌드 전용 실행
    ├── run_seasonal_only.py   # 계절성 전용 실행
    ├── trend_research.py      # 네이버 데이터랩 API
    ├── gemini_advisor.py      # Gemini 상품전략 자문
    ├── product_selector.py    # 상품 선정 (카테고리 분산)
    ├── history_manager.py     # 이력 관리
    └── doc_generator.py       # 워드/엑셀 산출물 생성
```

## 핵심 규칙

- **카테고리 분산** — 같은 카테고리 최대 3개
- **소비자 관점** — "기획전 보고 들어온 고객이 장바구니에 담을 상품"
- **이력 중복 방지** — 최근 4주 테마, 2주 상품 자동 감점
- **Gemini 자문** — 실제 상품명 기반 추천 키워드 생성
