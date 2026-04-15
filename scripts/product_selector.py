"""
상품 선정 모듈 — 전체상품정보 시트 기준
컬럼: E(4)=대분류, F(5)=중분류, G(6)=소분류, J(9)=소싱처, K(10)=상품명, L(11)=옵션
      O(14)=공급가합계, Q(16)=총원가(택배포함)
"""
import re
import os
import sys
from openpyxl import load_workbook
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, SCRIPT_DIR)
from config import PRODUCT_FILE, PRODUCT_SHEET



def load_products(file_path=None, sheet_name=None):
    """
    25%폐쇄몰 시트 컬럼:
      A(0)=카테고리, B(1)=특이사항, C(2)=소싱처, D(3)=상품명, E(4)=옵션
      T(19)=판매가(배송료포함), V(21)=폐쇄몰 공급가, X(23)=유통가능여부
    """
    path = file_path or PRODUCT_FILE
    sheet = sheet_name or PRODUCT_SHEET
    wb = load_workbook(path, read_only=True, data_only=True)
    ws = wb[sheet]

    # 숫자 카테고리 매핑
    NUM_CAT = {"1": "주방/생활용품", "2": "가구/인테리어", "3": "가구",
               "6": "패션", "8": "패션", "9": "패션", "10": "패션", "12": "패션", "25": "패션"}

    products = []
    for row_idx, row in enumerate(ws.iter_rows(min_row=3, values_only=True)):
        vals = list(row)
        name = str(vals[3] or "").strip() if len(vals) > 3 and vals[3] else ""
        if not name or name == "None":
            continue

        category = str(vals[0] or "") if vals[0] and str(vals[0]) != "None" else ""
        if category in NUM_CAT:
            category = NUM_CAT[category]
        if not category:
            category = "미분류"

        # V열(21) = 폐쇄몰 공급가
        supply_price = 0
        try:
            supply_price = int(float(vals[21])) if len(vals) > 21 and vals[21] else 0
        except (ValueError, TypeError):
            pass

        # T열(19) = 판매가 (배송료 포함)
        sell_price = 0
        try:
            sell_price = int(float(vals[19])) if len(vals) > 19 and vals[19] else 0
        except (ValueError, TypeError):
            pass

        products.append({
            "row_num": row_idx + 3,
            "카테고리": category,
            "소싱처": str(vals[2] or "") if len(vals) > 2 else "",
            "상품명": name,
            "옵션": str(vals[4] or "") if len(vals) > 4 and vals[4] and str(vals[4]) != "None" else "",
            "공급가": supply_price,
            "판매가": sell_price,
        })

    wb.close()
    return products


def score_product(product, concept, recent_product_freq=None, gemini_advice=None):
    score = 0
    product_name = product["상품명"].lower()
    product_cat = product["카테고리"].lower()
    cat_mid = product.get("중분류", "").lower()
    cat_sub = product.get("소분류", "").lower()
    all_text = f"{product_name} {product_cat} {cat_mid} {cat_sub}"

    # 1. 컨셉 키워드 매칭
    for kw in concept.get("keywords", []):
        if kw.lower() in product_name:
            score += 20
        if kw.lower() in all_text:
            score += 10

    # 2. 카테고리 매칭
    for cat in concept.get("categories", []):
        if cat.lower() in all_text:
            score += 30

    # 3. 테마 매칭
    theme = concept.get("theme", "")
    if theme:
        for word in theme.lower().split():
            if len(word) > 1 and word in product_name:
                score += 8

    # 4. ★ Gemini 추천 (가장 중요)
    if gemini_advice:
        rec_cats = [c.lower() for c in gemini_advice.get("추천카테고리", [])]
        for rc in rec_cats:
            if rc in product_cat or product_cat in rc:
                score += 40
                break

        rec_kws = [k.lower() for k in gemini_advice.get("추천키워드", [])]
        for rk in rec_kws:
            if rk in product_name:
                score += 25
            if rk in all_text:
                score += 10

        exc_cats = [c.lower() for c in gemini_advice.get("제외카테고리", [])]
        for ec in exc_cats:
            if ec in product_cat or product_cat in ec:
                score -= 50
                break

    # 5. 이력 감점
    if recent_product_freq:
        freq = recent_product_freq.get(str(product["row_num"]), 0)
        if freq >= 3:
            score -= 20
        elif freq >= 1:
            score -= 5

    return max(score, 0)


def select_products(concept, recent_product_freq=None, top_n=15, file_path=None, gemini_advice=None):
    products = load_products(file_path)
    print(f"[상품선정] 전체 {len(products)}개 상품에서 선정 중...")

    scored = []
    for p in products:
        s = score_product(p, concept, recent_product_freq, gemini_advice)
        if s > 0:
            reasons = []
            if gemini_advice:
                for rk in gemini_advice.get("추천키워드", []):
                    if rk.lower() in p["상품명"].lower():
                        reasons.append(f"'{rk}' 매칭")
                        break
                for rc in gemini_advice.get("추천카테고리", []):
                    if rc.lower() in p["카테고리"].lower():
                        reasons.append(f"카테고리'{rc}'")
                        break
            if not reasons:
                for kw in concept.get("keywords", []):
                    if kw.lower() in p["상품명"].lower():
                        reasons.append(f"키워드'{kw}'")
                        break
            if not reasons:
                reasons.append("테마 연관")

            scored.append({**p, "score": s, "선정사유": ", ".join(reasons)})

    scored.sort(key=lambda x: x["score"], reverse=True)

    # ★ 카테고리별 분산 선정 (같은 카테고리 최대 3개)
    MAX_PER_CAT = 3
    cat_count = {}
    seen_names = set()
    unique = []

    for item in scored:
        base = re.sub(r'\s+', '', item["상품명"])[:20]
        if base in seen_names:
            continue
        cat = item["카테고리"]
        if cat_count.get(cat, 0) >= MAX_PER_CAT:
            continue
        seen_names.add(base)
        cat_count[cat] = cat_count.get(cat, 0) + 1
        unique.append(item)
        if len(unique) >= top_n:
            break

    # 부족하면 제한 풀고 추가
    if len(unique) < top_n:
        for item in scored:
            base = re.sub(r'\s+', '', item["상품명"])[:20]
            if base in seen_names:
                continue
            seen_names.add(base)
            unique.append(item)
            if len(unique) >= top_n:
                break

    print(f"[상품선정] {len(unique)}개 상품 선정 (카테고리 {len(cat_count)}종 분산)")
    return unique
