"""
기획전 자동 기획 메인 실행 스크립트
전체 파이프라인: 이력로드 → 트렌드조사 → 계절성분석 → 컨셉도출 → 상품선정 → 산출물생성 → 이력저장
"""
import sys
import os
import json
from datetime import datetime

# 스크립트 디렉토리를 path에 추가
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, SCRIPT_DIR)

from trend_research import comprehensive_trend_report, get_keyword_trends
from history_manager import (
    get_recent_themes, get_recent_products, get_recent_categories,
    save_history, get_history_summary, load_history
)
from product_selector import select_products, load_products
from doc_generator import create_output_dir, get_round_name, generate_combined_docx, generate_combined_xlsx
from gemini_advisor import ask_product_strategy, name_trend_concept
from config import DATA_DIR

# 실제 상품 카테고리 매핑 (시즌 키워드 → 상품목록 대분류)
# 상품목록 대분류: 주방용품(216), 건강식품(196), 뷰티(145), 식품(115), 가전제품(90), 패션(42)
CATEGORY_MAP = {
    "건강식품": ["건강식품"],
    "인삼": ["건강식품"],
    "한방": ["건강식품"],
    "보양식": ["식품", "건강식품"],
    "식품": ["식품"],
    "과일": ["식품"],
    "간식": ["식품"],
    "디저트": ["식품"],
    "초콜릿": ["식품"],
    "삼계탕": ["식품"],
    "한과": ["식품"],
    "선물세트": ["식품", "건강식품"],
    "전통식품": ["식품"],
    "과자": ["식품"],
    "주방용품": ["주방용품"],
    "쿨러": ["주방용품"],
    "아이스박스": ["주방용품"],
    "가전": ["가전제품"],
    "가전제품": ["가전제품"],
    "여름가전": ["가전제품"],
    "난방가전": ["가전제품"],
    "에어컨": ["가전제품"],
    "선풍기": ["가전제품"],
    "제습기": ["가전제품"],
    "전기장판": ["가전제품"],
    "뷰티": ["뷰티"],
    "화장품": ["뷰티"],
    "선크림": ["뷰티"],
    "향수": ["뷰티"],
    "패션": ["패션", "패션의류"],
    "의류": ["패션의류"],
    "봄옷": ["패션의류"],
    "여름의류": ["패션의류"],
    "겨울의류": ["패션의류"],
    "생활용품": ["생활용품"],
    "청소용품": ["생활용품"],
    "수납": ["생활용품"],
}


def load_seasonal_data():
    """시즈널 캘린더 로드"""
    data_path = DATA_DIR / "seasonal_themes.json"
    with open(data_path, "r", encoding="utf-8") as f:
        return json.load(f)


def get_current_season_events():
    """현재 시점의 시즌 이벤트 추출"""
    seasonal = load_seasonal_data()
    now = datetime.now()
    current_month = str(now.month)
    current_day = now.day

    events = []
    if current_month in seasonal:
        for event in seasonal[current_month]["events"]:
            # period 파싱 (MM-DD~MM-DD)
            try:
                period_parts = event["period"].split("~")
                start_md = period_parts[0].split("-")
                end_md = period_parts[1].split("-")
                start_day = int(start_md[1])
                end_day = int(end_md[1])

                # ±7일 여유
                if start_day - 7 <= current_day <= end_day + 7:
                    events.append(event)
            except (ValueError, IndexError):
                events.append(event)  # 파싱 실패 시 포함

    # 다음달 이벤트도 확인 (준비 기간)
    next_month = str(now.month % 12 + 1)
    if next_month in seasonal:
        for event in seasonal[next_month]["events"]:
            try:
                period_parts = event["period"].split("~")
                start_md = period_parts[0].split("-")
                start_day = int(start_md[1])
                # 다음달 초반 이벤트는 이번달 말에 준비
                if start_day <= 15 and current_day >= 20:
                    events.append(event)
            except (ValueError, IndexError):
                pass

    return events


def generate_concepts(trend_report, season_events, recent_themes, recent_categories, available_categories=None):
    """
    기획전 컨셉을 2종류로 분리 생성:
    1) 계절성 기획전 — 시즌 캘린더 기반 (정기적)
    2) 트렌드 기획전 — 네이버 데이터랩 급상승 기반 (실시간)
    available_categories: 보유 상품 카테고리 목록 (없으면 체크 안 함)
    Returns: (seasonal_concepts, trend_concepts)
    """
    # 보유 카테고리 소문자 셋 (매칭용)
    avail_cats_lower = set(c.lower() for c in available_categories) if available_categories else None
    seasonal_concepts = []
    trend_concepts = []

    # ===== 1. 계절성 기획전 컨셉 =====
    for event in season_events:
        event_keywords = set(event.get("keywords", []))
        overlap = event_keywords & recent_themes
        if len(overlap) == len(event_keywords):
            continue

        fresh_keywords = list(event_keywords - recent_themes)
        all_keywords = fresh_keywords + list(overlap)[:2]

        score = 50
        trending_cats = [c["category"] for c in trend_report.get("trending_categories", [])]
        for cat in event.get("categories", []):
            if any(tc in cat or cat in tc for tc in trending_cats):
                score += 20

        rising_kws = [k["keyword"] for k in trend_report.get("keyword_trends", []) if k.get("trend") == "상승"]
        for kw in all_keywords:
            if kw in rising_kws:
                score += 15

        for cat in event.get("categories", []):
            if cat in recent_categories:
                score -= 10

        mapped_cats = set()
        for cat in event.get("categories", []):
            if cat in CATEGORY_MAP:
                mapped_cats.update(CATEGORY_MAP[cat])
            else:
                mapped_cats.add(cat)

        seasonal_concepts.append({
            "title": f"{event['name']} 특가전",
            "keywords": all_keywords[:5],
            "categories": list(mapped_cats)[:5],
            "theme": event["name"],
            "score": score,
            "type": "계절성",
            "reason": f"[계절성] 시즌이벤트 '{event['name']}'"
        })

    # ===== 2. 트렌드 기획전 컨셉 — 주간 급상승 키워드 기반 =====
    weekly_top = trend_report.get("weekly_top_keywords", [])

    # 급상승 키워드를 카테고리별로 그룹핑 → 가장 핫한 카테고리의 키워드 묶음으로 기획전
    cat_keyword_groups = {}
    for kw_data in weekly_top:
        kw = kw_data["keyword"]
        cat = kw_data.get("category", "기타")
        change = kw_data.get("change_rate", 0)
        if kw.lower() in recent_themes:
            continue
        if cat not in cat_keyword_groups:
            cat_keyword_groups[cat] = {"keywords": [], "total_change": 0, "top_change": 0}
        cat_keyword_groups[cat]["keywords"].append(kw)
        cat_keyword_groups[cat]["total_change"] += change
        cat_keyword_groups[cat]["top_change"] = max(cat_keyword_groups[cat]["top_change"], change)

    # 카테고리별 급상승 점수 → 기획전 컨셉 생성
    for cat, group in sorted(cat_keyword_groups.items(), key=lambda x: x[1]["total_change"], reverse=True):
        kws = group["keywords"][:5]
        top_change = group["top_change"]
        total_change = group["total_change"]

        # 실제 상품 카테고리로 매핑
        mapped = set()
        for key, vals in CATEGORY_MAP.items():
            if cat in key or key in cat:
                mapped.update(vals)
        # 키워드 자체로도 매핑 시도
        for kw in kws:
            for key, vals in CATEGORY_MAP.items():
                if kw in key or key in kw:
                    mapped.update(vals)
        if not mapped:
            mapped.add(cat)

        # Gemini로 키워드 묶음 → 기획전 테마명 생성
        changes = [kw_data.get("change_rate", 0) for kw_data in weekly_top if kw_data["keyword"] in kws]
        title, theme = name_trend_concept(kws, changes[:len(kws)])
        if not title:
            title = f"이번주 급상승 트렌드 기획전"
            theme = kws[0]

        # ★ 보유 상품 카테고리 매칭 보정
        concept_score = 50 + int(top_change / 5)
        if avail_cats_lower:
            matched_cats = [m for m in mapped if m.lower() in avail_cats_lower]
            if matched_cats:
                concept_score += 30  # 보유 카테고리 매칭 보너스
            else:
                concept_score -= 60  # 보유 카테고리 없으면 대폭 감점

        trend_concepts.append({
            "title": title,
            "keywords": kws,
            "categories": list(mapped)[:5],
            "theme": theme,
            "score": concept_score,
            "type": "트렌드",
            "reason": f"[트렌드] 주간 급상승 키워드: {', '.join(kws[:3])} ({cat}, 최대 {top_change:+.0f}%)"
        })

    # 주간 키워드가 없을 경우 카테고리 급상승으로 폴백
    if not trend_concepts:
        for cat_data in trend_report.get("trending_categories", [])[:3]:
            cat = cat_data["category"]
            change = cat_data.get("change_rate", 0)
            mapped = set()
            for key, vals in CATEGORY_MAP.items():
                if cat in key or key in cat:
                    mapped.update(vals)
            if not mapped:
                mapped.add(cat)
            trend_concepts.append({
                "title": f"{cat} 트렌드 기획전",
                "keywords": [cat],
                "categories": list(mapped)[:5],
                "theme": f"{cat} 트렌드",
                "score": 40 + int(change),
                "type": "트렌드",
                "reason": f"[트렌드] '{cat}' 카테고리 검색량 {change:+.1f}% 상승 (폴백)"
            })

    seasonal_concepts.sort(key=lambda x: x["score"], reverse=True)
    trend_concepts.sort(key=lambda x: x["score"], reverse=True)

    return seasonal_concepts, trend_concepts


def _build_plan_data(concept, selected, trend_report, season_events):
    """
    단일 기획전 plan_data 구성
    계절성 → 시즌/이벤트 논리에만 집중
    트렌드 → 급상승 키워드 데이터에만 집중
    """
    plan_type = concept.get("type", "")

    if plan_type == "계절성":
        # 계절성: 시즌 이벤트 근거만
        events_text = ", ".join(e["name"] for e in season_events) if season_events else "없음"
        keywords_text = ", ".join(concept.get("keywords", []))
        categories_text = ", ".join(concept.get("categories", []))
        background = {
            "제목": "시즌/이벤트 분석",
            "내용": f"현재 시즌 이벤트: {events_text}\n"
                   f"핵심 키워드: {keywords_text}\n"
                   f"타겟 카테고리: {categories_text}\n"
                   f"선정 근거: {concept.get('reason', '')}"
        }
        sub_copy = f"시즌 맞춤 엄선 상품 {len(selected)}선"

    else:
        # 트렌드: 급상승 키워드 데이터만
        weekly_top = trend_report.get("weekly_top_keywords", [])
        top_text = "\n".join(
            f"  - {k['keyword']} ({k['category']}) : 주간 {k['change_rate']:+.0f}%"
            for k in weekly_top[:5]
        ) if weekly_top else "데이터 없음"
        keywords_text = ", ".join(concept.get("keywords", []))
        background = {
            "제목": "네이버 데이터랩 주간 급상승 분석",
            "내용": f"이번주 급상승 키워드 TOP5:\n{top_text}\n\n"
                   f"선정 키워드: {keywords_text}\n"
                   f"선정 근거: {concept.get('reason', '')}"
        }
        sub_copy = f"지금 뜨는 상품 {len(selected)}선"

    return {
        "기획전명": concept["title"],
        "실행일": datetime.now().strftime("%Y-%m-%d"),
        "테마": concept["theme"],
        "유형": plan_type,
        "타겟": "전 연령 온라인 쇼핑 고객",
        "기획배경": background,
        "컨셉": {
            "메인카피": concept["title"],
            "서브카피": sub_copy,
        },
        "선정상품": selected,
    }


def run_planning(product_file=None, top_products=15):
    """
    기획전 기획 메인 파이프라인
    매번 2개 기획전 동시 생성:
      1) 계절성 기획전 — 시즌 캘린더 기반 (정기적)
      2) 트렌드 기획전 — 네이버 데이터랩 급상승 (실시간)
    """
    print("=" * 60)
    print(f"  기획전 자동 기획 시작 ({datetime.now().strftime('%Y-%m-%d %H:%M')})")
    print(f"  ※ 계절성 1개 + 트렌드 1개 = 총 2개 기획전 생성")
    print("=" * 60)

    # ===== 1. 이력 로드 =====
    print("\n[STEP 1/7] 기획전 이력 로드...")
    history_summary = get_history_summary()
    print(f"  {history_summary}")
    recent_themes = get_recent_themes(4)
    recent_products = get_recent_products(2)
    recent_categories = get_recent_categories(4)
    print(f"  최근 테마: {recent_themes if recent_themes else '없음'}")
    print(f"  최근 사용 상품: {len(recent_products)}건")

    # ===== 2. 트렌드 조사 =====
    print("\n[STEP 2/7] 네이버 데이터랩 트렌드 조사...")
    trend_report = comprehensive_trend_report()
    print(f"  {trend_report.get('summary', '')}")

    # ===== 3. 계절성 분석 =====
    print("\n[STEP 3/7] 계절성/특별성 분석...")
    season_events = get_current_season_events()
    print(f"  현재 시즌 이벤트: {[e['name'] for e in season_events]}")

    # ===== 4. 컨셉 도출 (2종 분리) =====
    print("\n[STEP 4/7] 기획전 컨셉 도출 (계절성 + 트렌드)...")
    # 보유 상품 카테고리를 미리 로드하여 컨셉 점수에 반영
    all_products = load_products(product_file)
    NUM_CAT_MAP = {
        "1": "주방/생활용품", "2": "가구/인테리어", "3": "가구",
        "6": "패션", "8": "패션", "9": "패션", "10": "패션", "12": "패션", "25": "패션",
    }
    for p in all_products:
        if p["카테고리"] in NUM_CAT_MAP:
            p["카테고리"] = NUM_CAT_MAP[p["카테고리"]]
    available_categories = sorted(set(p["카테고리"] for p in all_products if p["카테고리"]))

    seasonal_concepts, trend_concepts = generate_concepts(
        trend_report, season_events, recent_themes, recent_categories, available_categories
    )

    # 계절성 1위 선정
    if seasonal_concepts:
        best_seasonal = seasonal_concepts[0]
    else:
        best_seasonal = {
            "title": "이번주 시즌 특가전",
            "keywords": ["추천", "특가"],
            "categories": ["건강식품", "식품"],
            "theme": "시즌특가",
            "score": 10,
            "type": "계절성",
            "reason": "[계절성] 기본 시즌 컨셉"
        }

    # 트렌드 1위 선정 — 계절성 이벤트 전체와 겹치는 테마/키워드 제외!
    # 선정된 계절성뿐 아니라, 시즌 캘린더의 현재 이벤트 키워드 전부를 블랙리스트에
    seasonal_keywords = set(k.lower() for k in best_seasonal.get("keywords", []))
    seasonal_theme = best_seasonal.get("theme", "").lower()
    seasonal_cats = set(c.lower() for c in best_seasonal.get("categories", []))
    # 현재 시즌 이벤트 키워드 전체를 블랙리스트에 추가
    for ev in season_events:
        for kw in ev.get("keywords", []):
            seasonal_keywords.add(kw.lower())
        seasonal_keywords.add(ev.get("name", "").lower())

    best_trend = None
    for tc in trend_concepts:
        tc_theme = tc.get("theme", "").lower()
        tc_keywords = set(k.lower() for k in tc.get("keywords", []))
        tc_cats = set(c.lower() for c in tc.get("categories", []))

        # 테마가 계절성 테마에 포함되면 스킵
        if tc_theme in seasonal_theme or seasonal_theme in tc_theme:
            continue
        # 키워드가 전부 겹치면 스킵
        if tc_keywords and tc_keywords.issubset(seasonal_keywords):
            continue
        # 카테고리+키워드 모두 겹치면 스킵
        if tc_keywords & seasonal_keywords and tc_cats == seasonal_cats:
            continue

        best_trend = tc
        break

    if not best_trend:
        best_trend = {
            "title": "인기 급상승 기획전",
            "keywords": ["인기", "급상승"],
            "categories": ["뷰티", "가전제품"],
            "theme": "급상승",
            "score": 10,
            "type": "트렌드",
            "reason": "[트렌드] 기본 트렌드 컨셉 (계절성과 중복 회피)"
        }

    print("\n  [계절성 컨셉 후보]")
    for i, c in enumerate(seasonal_concepts[:3], 1):
        print(f"    {i}. {c['title']} (점수: {c['score']}) - {c['reason']}")
    print(f"  ▶ 계절성 선정: {best_seasonal['title']}")

    print("\n  [트렌드 컨셉 후보]")
    for i, c in enumerate(trend_concepts[:3], 1):
        print(f"    {i}. {c['title']} (점수: {c['score']}) - {c['reason']}")
    print(f"  ▶ 트렌드 선정: {best_trend['title']}")

    results = []

    # 보유 상품 카테고리 목록 (이미 위에서 로드됨)
    print(f"\n  보유 상품 카테고리: {', '.join(available_categories)}")

    # ===== 5: 각 기획전별 Gemini 자문 → 상품 선정 =====
    for idx, (label, concept) in enumerate([("계절성", best_seasonal), ("트렌드", best_trend)], 1):
        print(f"\n{'─' * 60}")
        print(f"  [{idx}/2] {label} 기획전: {concept['title']}")
        print(f"{'─' * 60}")

        # ★ STEP 4.5: Gemini 상품 전략 자문 (실제 상품명 샘플 포함)
        print(f"\n  [STEP 4.5] Gemini 상품 전략 자문 중...")
        # 카테고리별 상품명 샘플 구성
        # 미분류는 1500개 이상이라 다양하게 골라서 보냄
        import random
        cat_samples = {}
        cat_all = {}
        for p in all_products:
            c = p["카테고리"]
            if c not in cat_all:
                cat_all[c] = []
            cat_all[c].append(p["상품명"][:50])
        for c, names in cat_all.items():
            if c == "미분류" and len(names) > 50:
                # 미분류는 랜덤 50개 샘플 (다양한 상품 노출)
                cat_samples[c] = random.sample(names, min(50, len(names)))
            else:
                cat_samples[c] = names[:20]
        gemini_advice = ask_product_strategy(concept, available_categories, label, cat_samples)
        print(f"    추천 카테고리: {gemini_advice.get('추천카테고리', [])}")
        print(f"    추천 키워드: {gemini_advice.get('추천키워드', [])}")
        print(f"    제외 카테고리: {gemini_advice.get('제외카테고리', [])}")
        print(f"    선정 기준: {gemini_advice.get('상품선정기준', '')}")

        print(f"\n  [STEP 5] 상품 선정 (상위 {top_products}개, Gemini 추천 반영)...")
        selected = select_products(concept, recent_products, top_products, product_file, gemini_advice)
        if not selected:
            expanded = {**concept, "keywords": concept["keywords"] + gemini_advice.get("추천키워드", [])[:3]}
            selected = select_products(expanded, recent_products, top_products, product_file, gemini_advice)

        print(f"  선정 상품 {len(selected)}개:")
        for i, s in enumerate(selected[:5], 1):
            print(f"    {i}. {s['상품명'][:30]} ({s['카테고리']}) - {s['선정사유']}")
        if len(selected) > 5:
            print(f"    ... 외 {len(selected) - 5}개")

        plan_data = _build_plan_data(concept, selected, trend_report, season_events)

        # 선정된 상품을 recent에 추가 (두 번째 기획전에서 중복 방지)
        for s in selected:
            recent_products[str(s["row_num"])] = recent_products.get(str(s["row_num"]), 0) + 1

        results.append({
            "type": label,
            "plan_data": plan_data,
            "concept": concept,
            "selected_products": selected,
        })

    # ===== 6: 통합 산출물 생성 (1폴더 / 기획서1개 / 엑셀1개) =====
    print(f"\n{'─' * 60}")
    print(f"  [STEP 6] 통합 산출물 생성...")
    print(f"{'─' * 60}")

    output_dir, round_name = create_output_dir()
    print(f"  회차: {round_name}")

    docx_path = generate_combined_docx(results, output_dir, round_name)
    xlsx_path = generate_combined_xlsx(results, output_dir, round_name)

    # ===== 7: 이력 저장 (2건) =====
    print(f"\n  [STEP 7] 이력 저장...")
    for r in results:
        concept = r["concept"]
        selected = r["selected_products"]
        label = r["type"]
        product_nums = ",".join(str(s.get("row_num", "")) for s in selected)
        save_history({
            "날짜": datetime.now().strftime("%Y-%m-%d"),
            "기획전명": f"[{label}] {concept['title']}",
            "테마키워드": ",".join(concept["keywords"]),
            "카테고리": ",".join(concept["categories"]),
            "선정상품수": len(selected),
            "상품번호목록": product_nums,
            "비고": f"{round_name} / {concept['reason']}"
        })

    # ===== 완료 =====
    print("\n" + "=" * 60)
    print(f"  기획전 기획 완료! ({round_name})")
    print("=" * 60)
    for r in results:
        print(f"  [{r['type']}] {r['plan_data']['기획전명']} — {len(r['selected_products'])}개 상품")
    print(f"\n  폴더: {output_dir}")
    print(f"  기획서: {docx_path}")
    print(f"  상품정보: {xlsx_path}")

    return {
        "results": results,
        "round_name": round_name,
        "output_dir": output_dir,
        "docx_path": docx_path,
        "xlsx_path": xlsx_path,
        "trend_report": trend_report
    }


if __name__ == "__main__":
    product_file = sys.argv[1] if len(sys.argv) > 1 else None
    top_n = int(sys.argv[2]) if len(sys.argv) > 2 else 15
    result = run_planning(product_file, top_n)
