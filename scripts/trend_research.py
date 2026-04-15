"""
네이버 데이터랩 API를 활용한 트렌드 조사 모듈
- 검색어 트렌드 API
- 쇼핑인사이트 카테고리 트렌드 API
- 쇼핑 카테고리 키워드 트렌드 API
"""
import requests
import json
import os
import sys
from datetime import datetime, timedelta

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, SCRIPT_DIR)
from config import NAVER_CLIENT_ID, NAVER_CLIENT_SECRET, DATA_DIR

HEADERS = {
    "X-Naver-Client-Id": NAVER_CLIENT_ID,
    "X-Naver-Client-Secret": NAVER_CLIENT_SECRET,
    "Content-Type": "application/json"
}

# 주요 쇼핑 카테고리 ID (네이버 데이터랩 기준)
SHOPPING_CATEGORIES = {
    "패션의류": "50000000",
    "패션잡화": "50000001",
    "화장품/미용": "50000002",
    "디지털/가전": "50000003",
    "가구/인테리어": "50000004",
    "출산/육아": "50000005",
    "식품": "50000006",
    "스포츠/레저": "50000007",
    "생활/건강": "50000008",
    "여가/생활편의": "50000009",
    "면세점": "50000010",
}

# 세부 카테고리 (자주 쓰는 것)
SUB_CATEGORIES = {
    "건강식품": "50000571",
    "캠핑": "50000808",
    "완구": "50000645",
    "주방용품": "50000458",
    "수납/정리": "50000469",
    "침구": "50000475",
    "조명": "50000487",
    "커튼/블라인드": "50000491",
    "생활잡화": "50000536",
    "욕실용품": "50000512",
}


def search_trend(keywords_groups, start_date=None, end_date=None, time_unit="week"):
    """
    네이버 검색어 트렌드 API
    keywords_groups: [{"groupName": "키워드그룹명", "keywords": ["키워드1", "키워드2"]}]
    """
    if not end_date:
        end_date = datetime.now().strftime("%Y-%m-%d")
    if not start_date:
        start_date = (datetime.now() - timedelta(days=30)).strftime("%Y-%m-%d")

    body = {
        "startDate": start_date,
        "endDate": end_date,
        "timeUnit": time_unit,
        "keywordGroups": keywords_groups
    }

    try:
        resp = requests.post(
            "https://openapi.naver.com/v1/datalab/search",
            headers=HEADERS,
            json=body,
            timeout=10
        )
        resp.raise_for_status()
        return resp.json()
    except Exception as e:
        print(f"[검색어 트렌드 API 오류] {e}")
        return None


def shopping_category_trend(category_id, start_date=None, end_date=None, time_unit="week", device="", gender="", ages=[]):
    """
    네이버 쇼핑인사이트 카테고리별 트렌드 API
    """
    if not end_date:
        end_date = datetime.now().strftime("%Y-%m-%d")
    if not start_date:
        start_date = (datetime.now() - timedelta(days=30)).strftime("%Y-%m-%d")

    body = {
        "startDate": start_date,
        "endDate": end_date,
        "timeUnit": time_unit,
        "category": [{"name": "조회카테고리", "param": [category_id]}]
    }
    if device:
        body["device"] = device
    if gender:
        body["gender"] = gender
    if ages:
        body["ages"] = ages

    try:
        resp = requests.post(
            "https://openapi.naver.com/v1/datalab/shopping/categories",
            headers=HEADERS,
            json=body,
            timeout=10
        )
        resp.raise_for_status()
        return resp.json()
    except Exception as e:
        print(f"[쇼핑 카테고리 트렌드 API 오류] {e}")
        return None


def shopping_keyword_trend(category_id, keywords, start_date=None, end_date=None, time_unit="week"):
    """
    네이버 쇼핑인사이트 카테고리 내 키워드 트렌드 API
    keywords: [{"name": "키워드명", "param": ["키워드1", "키워드2"]}]
    """
    if not end_date:
        end_date = datetime.now().strftime("%Y-%m-%d")
    if not start_date:
        start_date = (datetime.now() - timedelta(days=30)).strftime("%Y-%m-%d")

    body = {
        "startDate": start_date,
        "endDate": end_date,
        "timeUnit": time_unit,
        "category": category_id,
        "keyword": keywords
    }

    try:
        resp = requests.post(
            "https://openapi.naver.com/v1/datalab/shopping/category/keywords",
            headers=HEADERS,
            json=body,
            timeout=10
        )
        resp.raise_for_status()
        return resp.json()
    except Exception as e:
        print(f"[쇼핑 키워드 트렌드 API 오류] {e}")
        return None


def get_trending_categories(top_n=5):
    """
    주요 카테고리별 최근 트렌드 변화율을 계산하여 상승 중인 카테고리 반환
    """
    results = []
    end_date = datetime.now().strftime("%Y-%m-%d")
    start_date = (datetime.now() - timedelta(days=60)).strftime("%Y-%m-%d")

    for cat_name, cat_id in SHOPPING_CATEGORIES.items():
        data = shopping_category_trend(cat_id, start_date, end_date, "week")
        if data and "results" in data and data["results"]:
            periods = data["results"][0].get("data", [])
            if len(periods) >= 2:
                recent = periods[-1].get("ratio", 0)
                prev = periods[-2].get("ratio", 0)
                if prev > 0:
                    change_rate = ((recent - prev) / prev) * 100
                else:
                    change_rate = 0
                results.append({
                    "category": cat_name,
                    "category_id": cat_id,
                    "recent_ratio": recent,
                    "prev_ratio": prev,
                    "change_rate": round(change_rate, 1)
                })

    results.sort(key=lambda x: x["change_rate"], reverse=True)
    return results[:top_n]


def get_keyword_trends(keywords_list):
    """
    키워드 목록의 검색 트렌드를 조회하여 상승/하락 판단
    keywords_list: ["키워드1", "키워드2", ...]  (최대 5개 그룹)
    """
    groups = []
    for kw in keywords_list[:5]:
        groups.append({"groupName": kw, "keywords": [kw]})

    end_date = datetime.now().strftime("%Y-%m-%d")
    start_date = (datetime.now() - timedelta(days=30)).strftime("%Y-%m-%d")

    data = search_trend(groups, start_date, end_date, "week")
    results = []

    if data and "results" in data:
        for item in data["results"]:
            periods = item.get("data", [])
            if len(periods) >= 2:
                recent = periods[-1].get("ratio", 0)
                prev = periods[-2].get("ratio", 0)
                if prev > 0:
                    change = ((recent - prev) / prev) * 100
                else:
                    change = 100 if recent > 0 else 0
                results.append({
                    "keyword": item["title"],
                    "recent_ratio": recent,
                    "prev_ratio": prev,
                    "change_rate": round(change, 1),
                    "trend": "상승" if change > 5 else ("하락" if change < -5 else "유지")
                })

    results.sort(key=lambda x: x["change_rate"], reverse=True)
    return results


def get_weekly_top_keywords(top_n=10):
    """
    주요 카테고리별 주간 인기 키워드를 수집하여 급상승 키워드 추출
    쇼핑인사이트 카테고리 키워드 API를 카테고리별로 호출,
    최근 1주 vs 전주 비교하여 급상승 키워드를 찾는다.
    """
    # 우리 상품과 연관 높은 카테고리 위주로 조사
    target_categories = {
        "생활/건강": "50000008",
        "식품": "50000006",
        "화장품/미용": "50000002",
        "디지털/가전": "50000003",
        "가구/인테리어": "50000004",
        "스포츠/레저": "50000007",
    }

    # 각 카테고리에서 조사할 후보 키워드들
    # (네이버 쇼핑 키워드 API는 키워드를 지정해서 비교해야 함)
    candidate_keywords = {
        "생활/건강": ["텀블러", "물티슈", "칫솔", "세제", "제습기", "다이어트", "비타민", "유산균", "프로틴", "영양제"],
        "식품": ["닭가슴살", "프로틴", "단백질", "견과류", "밀키트", "도시락", "샐러드", "간편식", "건강즙", "차"],
        "화장품/미용": ["선크림", "자외선차단", "톤업", "앰플", "세럼", "클렌징", "마스크팩", "탈모샴푸", "향수", "립"],
        "디지털/가전": ["무선이어폰", "보조배터리", "공기청정기", "선풍기", "로봇청소기", "스마트워치", "에어컨", "블루투스스피커", "충전기", "태블릿"],
        "가구/인테리어": ["수납", "선반", "커튼", "조명", "화분", "러그", "거울", "인테리어소품", "시계", "쿠션"],
        "스포츠/레저": ["캠핑", "러닝화", "요가매트", "등산", "자전거", "골프", "낚시", "텐트", "돗자리", "아이스박스"],
    }

    end_date = datetime.now().strftime("%Y-%m-%d")
    start_date = (datetime.now() - timedelta(days=30)).strftime("%Y-%m-%d")

    all_rising = []

    for cat_name, cat_id in target_categories.items():
        keywords_to_check = candidate_keywords.get(cat_name, [])
        if not keywords_to_check:
            continue

        # API는 한번에 최대 5개 키워드 비교 가능 → 2번 호출
        for batch in [keywords_to_check[:5], keywords_to_check[5:10]]:
            if not batch:
                continue

            kw_params = [{"name": kw, "param": [kw]} for kw in batch]
            data = shopping_keyword_trend(cat_id, kw_params, start_date, end_date, "week")

            if data and "results" in data:
                for item in data["results"]:
                    periods = item.get("data", [])
                    if len(periods) >= 2:
                        recent = periods[-1].get("ratio", 0)
                        prev = periods[-2].get("ratio", 0)
                        if prev > 0:
                            change = ((recent - prev) / prev) * 100
                        else:
                            change = 100 if recent > 0 else 0

                        all_rising.append({
                            "keyword": item["title"],
                            "category": cat_name,
                            "category_id": cat_id,
                            "recent_ratio": recent,
                            "prev_ratio": prev,
                            "change_rate": round(change, 1),
                            "trend": "급상승" if change > 30 else ("상승" if change > 5 else ("하락" if change < -5 else "유지"))
                        })

    # 급상승/상승 키워드만 필터 → 변화율 순 정렬
    rising = [k for k in all_rising if k["change_rate"] > 5]
    rising.sort(key=lambda x: x["change_rate"], reverse=True)
    return rising[:top_n]


def comprehensive_trend_report():
    """
    종합 트렌드 리포트 생성
    1. 카테고리 트렌드 TOP 5
    2. 시즌 키워드 트렌드
    3. ★ 주간 상위 급상승 키워드 (핵심!)
    """
    report = {
        "date": datetime.now().strftime("%Y-%m-%d"),
        "trending_categories": [],
        "keyword_trends": [],
        "weekly_top_keywords": [],
        "summary": ""
    }

    # 1. 카테고리 트렌드
    print("[1/3] 카테고리 트렌드 조사 중...")
    trending_cats = get_trending_categories(5)
    report["trending_categories"] = trending_cats

    # 2. 시즌 키워드 트렌드
    print("[2/3] 시즌 키워드 트렌드 조사 중...")
    seasonal_path = DATA_DIR / "seasonal_themes.json"
    with open(seasonal_path, "r", encoding="utf-8") as f:
        seasonal = json.load(f)

    current_month = str(datetime.now().month)
    if current_month in seasonal:
        season_keywords = []
        for event in seasonal[current_month]["events"]:
            season_keywords.extend(event["keywords"][:2])
        season_keywords = list(set(season_keywords))[:5]
        kw_trends = get_keyword_trends(season_keywords)
        report["keyword_trends"] = kw_trends

    # 3. ★ 주간 상위 급상승 키워드
    print("[3/3] 주간 상위 급상승 키워드 수집 중...")
    weekly_top = get_weekly_top_keywords(10)
    report["weekly_top_keywords"] = weekly_top

    # 요약
    rising_cats = [c["category"] for c in trending_cats if c["change_rate"] > 0]
    rising_kws = [k["keyword"] for k in report["keyword_trends"] if k.get("trend") == "상승"]
    top_weekly = [f"{k['keyword']}({k['category']}, {k['change_rate']:+.0f}%)" for k in weekly_top[:5]]
    report["summary"] = (
        f"상승 카테고리: {', '.join(rising_cats) if rising_cats else '없음'}\n"
        f"  시즌 상승: {', '.join(rising_kws) if rising_kws else '없음'}\n"
        f"  주간 급상승: {', '.join(top_weekly) if top_weekly else '없음'}"
    )

    return report


if __name__ == "__main__":
    print("=" * 60)
    print("네이버 데이터랩 종합 트렌드 리포트")
    print("=" * 60)
    report = comprehensive_trend_report()
    print(json.dumps(report, ensure_ascii=False, indent=2))
