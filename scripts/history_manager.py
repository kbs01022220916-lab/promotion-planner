"""
기획전 이력 관리 모듈
- 기획전_이력.xlsx 파일로 이력 누적 저장
- 중복 방지를 위한 최근 이력 조회
"""
import os
import sys
from datetime import datetime, timedelta
from openpyxl import Workbook, load_workbook
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, SCRIPT_DIR)
from config import HISTORY_FILE

HISTORY_COLUMNS = ["날짜", "기획전명", "테마키워드", "카테고리", "선정상품수", "상품번호목록", "비고"]


def ensure_history_file():
    """이력 파일이 없으면 새로 생성"""
    if not os.path.exists(HISTORY_FILE):
        wb = Workbook()
        ws = wb.active
        ws.title = "기획전이력"
        ws.append(HISTORY_COLUMNS)
        # 열 너비 설정
        widths = [12, 30, 40, 20, 10, 50, 20]
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[chr(64 + i)].width = w
        wb.save(HISTORY_FILE)
        print(f"[이력] 새 이력 파일 생성: {HISTORY_FILE}")
    return HISTORY_FILE


def load_history():
    """전체 이력 로드"""
    ensure_history_file()
    wb = load_workbook(HISTORY_FILE)
    ws = wb.active
    records = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[0]:
            records.append({
                "날짜": str(row[0]),
                "기획전명": row[1] or "",
                "테마키워드": row[2] or "",
                "카테고리": row[3] or "",
                "선정상품수": row[4] or 0,
                "상품번호목록": row[5] or "",
                "비고": row[6] or ""
            })
    wb.close()
    return records


def get_recent_themes(weeks=4):
    """최근 N주(기본 4주=8회) 이내 사용된 테마키워드 추출"""
    records = load_history()
    cutoff = (datetime.now() - timedelta(weeks=weeks)).strftime("%Y-%m-%d")
    recent_keywords = set()
    for r in records:
        if r["날짜"] >= cutoff:
            keywords = [k.strip() for k in r["테마키워드"].split(",") if k.strip()]
            recent_keywords.update(keywords)
    return recent_keywords


def get_recent_products(weeks=2):
    """최근 N주(기본 2주=4회) 이내 사용된 상품번호 추출 (빈도 포함)"""
    records = load_history()
    cutoff = (datetime.now() - timedelta(weeks=weeks)).strftime("%Y-%m-%d")
    product_freq = {}
    for r in records:
        if r["날짜"] >= cutoff:
            products = [p.strip() for p in str(r["상품번호목록"]).split(",") if p.strip()]
            for p in products:
                product_freq[p] = product_freq.get(p, 0) + 1
    return product_freq


def get_recent_categories(weeks=4):
    """최근 N주 이내 사용된 카테고리 추출"""
    records = load_history()
    cutoff = (datetime.now() - timedelta(weeks=weeks)).strftime("%Y-%m-%d")
    recent_cats = set()
    for r in records:
        if r["날짜"] >= cutoff:
            cats = [c.strip() for c in r["카테고리"].split(",") if c.strip()]
            recent_cats.update(cats)
    return recent_cats


def save_history(plan_data):
    """
    기획전 이력 저장
    plan_data: {
        "날짜": "2026-04-06",
        "기획전명": "봄나들이 특가전",
        "테마키워드": "벚꽃,피크닉,봄나들이",
        "카테고리": "아웃도어,피크닉용품",
        "선정상품수": 15,
        "상품번호목록": "1,5,12,23,...",
        "비고": ""
    }
    """
    ensure_history_file()
    wb = load_workbook(HISTORY_FILE)
    ws = wb.active
    ws.append([
        plan_data.get("날짜", datetime.now().strftime("%Y-%m-%d")),
        plan_data.get("기획전명", ""),
        plan_data.get("테마키워드", ""),
        plan_data.get("카테고리", ""),
        plan_data.get("선정상품수", 0),
        plan_data.get("상품번호목록", ""),
        plan_data.get("비고", "")
    ])
    wb.save(HISTORY_FILE)
    print(f"[이력] 저장 완료: {plan_data.get('기획전명', '')}")


def get_history_summary():
    """이력 요약 정보"""
    records = load_history()
    if not records:
        return "기획전 이력 없음 (첫 실행)"

    total = len(records)
    recent_themes = get_recent_themes(4)
    recent_products = get_recent_products(2)

    summary = f"총 {total}회 기획전 실행\n"
    summary += f"최근 4주 사용 테마: {', '.join(recent_themes) if recent_themes else '없음'}\n"
    summary += f"최근 2주 사용 상품 수: {len(recent_products)}개"
    return summary


if __name__ == "__main__":
    print("=" * 40)
    print("기획전 이력 요약")
    print("=" * 40)
    print(get_history_summary())
