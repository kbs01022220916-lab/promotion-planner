"""
계절성 기획전만 단독 실행하는 래퍼 스크립트
트렌드 기획전은 금요일에 별도 실행
"""
import sys
import os
import json
import random
from datetime import datetime

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, SCRIPT_DIR)

from trend_research import comprehensive_trend_report
from history_manager import (
    get_recent_themes, get_recent_products, get_recent_categories,
    save_history, get_history_summary
)
from product_selector import select_products, load_products
from doc_generator import create_output_dir, get_round_name, generate_combined_docx, generate_combined_xlsx
from gemini_advisor import ask_product_strategy
from run_planning import get_current_season_events, generate_concepts, _build_plan_data, CATEGORY_MAP


def run_seasonal_only(product_file=None, top_products=15):
    print("=" * 60)
    print(f"  계절성 기획전 단독 기획 ({datetime.now().strftime('%Y-%m-%d %H:%M')})")
    print(f"  ※ 계절성 1개만 생성 (트렌드는 금요일)")
    print("=" * 60)

    # 1. 이력 로드
    print("\n[STEP 1/7] 기획전 이력 로드...")
    history_summary = get_history_summary()
    print(f"  {history_summary}")
    recent_themes = get_recent_themes(4)
    recent_products = get_recent_products(2)
    recent_categories = get_recent_categories(4)
    print(f"  최근 테마: {recent_themes if recent_themes else '없음'}")
    print(f"  최근 사용 상품: {len(recent_products)}건")

    # 2. 트렌드 조사 (컨셉 점수 산정에 필요)
    print("\n[STEP 2/7] 네이버 데이터랩 트렌드 조사...")
    trend_report = comprehensive_trend_report()
    print(f"  {trend_report.get('summary', '')}")

    # 3. 계절성 분석
    print("\n[STEP 3/7] 계절성/시즌 분석...")
    season_events = get_current_season_events()
    print(f"  현재 시즌 이벤트: {[e['name'] for e in season_events]}")

    # 4. 컨셉 도출 (계절성만)
    print("\n[STEP 4/7] 계절성 기획전 컨셉 도출...")
    all_products = load_products(product_file)
    NUM_CAT_MAP = {
        "1": "주방/생활용품", "2": "가구/인테리어", "3": "가구",
        "6": "패션", "8": "패션", "9": "패션", "10": "패션", "12": "패션", "25": "패션",
    }
    for p in all_products:
        if p["카테고리"] in NUM_CAT_MAP:
            p["카테고리"] = NUM_CAT_MAP[p["카테고리"]]
    available_categories = sorted(set(p["카테고리"] for p in all_products if p["카테고리"]))

    seasonal_concepts, _ = generate_concepts(
        trend_report, season_events, recent_themes, recent_categories, available_categories
    )

    if seasonal_concepts:
        best = seasonal_concepts[0]
    else:
        best = {
            "title": "이번주 시즌 특가전",
            "keywords": ["추천", "특가"],
            "categories": ["건강식품", "식품"],
            "theme": "시즌특가",
            "score": 10,
            "type": "계절성",
            "reason": "[계절성] 기본 시즌 컨셉"
        }

    print("\n  [계절성 컨셉 후보]")
    for i, c in enumerate(seasonal_concepts[:3], 1):
        print(f"    {i}. {c['title']} (점수: {c['score']}) - {c['reason']}")
    print(f"  ▶ 선정: {best['title']}")
    print(f"  보유 상품 카테고리: {', '.join(available_categories)}")

    # 5. Gemini 상품 전략 자문
    print(f"\n[STEP 5/7] Gemini 상품 전략 자문 중...")
    cat_samples = {}
    cat_all = {}
    for p in all_products:
        c = p["카테고리"]
        if c not in cat_all:
            cat_all[c] = []
        cat_all[c].append(p["상품명"][:50])
    for c, names in cat_all.items():
        if c == "미분류" and len(names) > 50:
            cat_samples[c] = random.sample(names, min(50, len(names)))
        else:
            cat_samples[c] = names[:20]

    gemini_advice = ask_product_strategy(best, available_categories, "계절성", cat_samples)
    print(f"    추천 카테고리: {gemini_advice.get('추천카테고리', [])}")
    print(f"    추천 키워드: {gemini_advice.get('추천키워드', [])}")
    print(f"    제외 카테고리: {gemini_advice.get('제외카테고리', [])}")
    print(f"    선정 기준: {gemini_advice.get('상품선정기준', '')}")

    # 6. 상품 선정
    print(f"\n[STEP 6/7] 상품 선정 (상위 {top_products}개, Gemini 추천 반영)...")
    selected = select_products(best, recent_products, top_products, product_file, gemini_advice)
    if not selected:
        expanded = {**best, "keywords": best["keywords"] + gemini_advice.get("추천키워드", [])[:3]}
        selected = select_products(expanded, recent_products, top_products, product_file, gemini_advice)

    print(f"  선정 상품 {len(selected)}개:")
    for i, s in enumerate(selected, 1):
        print(f"    {i}. {s['상품명'][:40]} ({s['카테고리']}) - {s['선정사유']}")

    plan_data = _build_plan_data(best, selected, trend_report, season_events)

    results = [{
        "type": "계절성",
        "plan_data": plan_data,
        "concept": best,
        "selected_products": selected,
    }]

    # 7. 산출물 생성
    print(f"\n[STEP 7/7] 산출물 생성...")
    output_dir, round_name = create_output_dir()
    print(f"  회차: {round_name}")

    docx_path = generate_combined_docx(results, output_dir, round_name)
    xlsx_path = generate_combined_xlsx(results, output_dir, round_name)

    # 이력 저장
    product_nums = ",".join(str(s.get("row_num", "")) for s in selected)
    save_history({
        "날짜": datetime.now().strftime("%Y-%m-%d"),
        "기획전명": f"[계절성] {best['title']}",
        "테마키워드": ",".join(best["keywords"]),
        "카테고리": ",".join(best["categories"]),
        "선정상품수": len(selected),
        "상품번호목록": product_nums,
        "비고": f"{round_name} / {best['reason']}"
    })

    print("\n" + "=" * 60)
    print(f"  계절성 기획전 완료! ({round_name})")
    print("=" * 60)
    print(f"  [계절성] {plan_data['기획전명']} — {len(selected)}개 상품")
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
    run_seasonal_only(product_file, top_n)
