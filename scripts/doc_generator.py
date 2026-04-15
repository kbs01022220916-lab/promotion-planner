"""
산출물 생성 모듈
- 회차별 통합 워드 기획서 (.docx) — 계절성 + 트렌드 2개 기획전 합본
- 회차별 통합 엑셀 상품정보 (.xlsx) — 시트 2개 (계절성 / 트렌드)
"""
import os
import sys
import math
import calendar
from datetime import datetime
from docx import Document
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, SCRIPT_DIR)
from config import OUTPUT_BASE_DIR


DAY_NAMES = {0: "월요일", 1: "화요일", 2: "수요일", 3: "목요일", 4: "금요일", 5: "토요일", 6: "일요일"}


def get_round_name(dt=None):
    """
    회차명 생성: '4월2째주 월요일'
    """
    if dt is None:
        dt = datetime.now()
    month = dt.month
    # 몇째주: 해당 월의 첫 번째 월요일 기준 캘린더 주차
    import calendar
    first_day_weekday = calendar.monthrange(dt.year, dt.month)[0]  # 0=월 ~ 6=일
    # 첫째주: 1일이 포함된 주, 월요일 시작 기준
    week_num = (dt.day + first_day_weekday - 1) // 7 + 1
    day_name = DAY_NAMES.get(dt.weekday(), "")
    return f"{month}월{week_num}째주 {day_name}"


def create_output_dir(dt=None):
    """회차명 기반 산출물 폴더 생성"""
    if dt is None:
        dt = datetime.now()
    round_name = get_round_name(dt)
    output_dir = os.path.join(OUTPUT_BASE_DIR, round_name)
    os.makedirs(output_dir, exist_ok=True)
    return output_dir, round_name


def _add_plan_section(doc, plan_data, section_num):
    """워드 기획서에 기획전 1개 섹션 추가"""
    plan_type = plan_data.get("유형", "")
    type_label = f"[{plan_type}]" if plan_type else ""

    # 섹션 헤더
    h = doc.add_heading('', level=1)
    run = h.add_run(f"기획전 {section_num}. {type_label} {plan_data.get('기획전명', '')}")
    run.font.size = Pt(16)
    run.font.color.rgb = RGBColor(0, 51, 102) if section_num == 1 else RGBColor(153, 51, 0)

    # 기본 정보 테이블
    info_table = doc.add_table(rows=5, cols=2)
    info_table.style = 'Light Grid Accent 1'
    info_data = [
        ("유형", plan_type),
        ("실행일", plan_data.get("실행일", "")),
        ("테마", plan_data.get("테마", "")),
        ("타겟 고객", plan_data.get("타겟", "")),
        ("선정 상품 수", f"{len(plan_data.get('선정상품', []))}개"),
    ]
    for i, (key, val) in enumerate(info_data):
        info_table.rows[i].cells[0].text = key
        info_table.rows[i].cells[1].text = val

    doc.add_paragraph("")

    # 기획 배경 (유형별로 다른 내용)
    bg = plan_data.get("기획배경", {})
    doc.add_heading(bg.get("제목", "기획 배경"), level=2)
    for line in bg.get("내용", "").split("\n"):
        if line.strip():
            doc.add_paragraph(line.strip())

    # 컨셉
    doc.add_heading('컨셉', level=2)
    concept = plan_data.get("컨셉", {})
    p = doc.add_paragraph()
    run = p.add_run("메인 카피: ")
    run.bold = True
    p.add_run(concept.get("메인카피", ""))
    p = doc.add_paragraph()
    run = p.add_run("서브 카피: ")
    run.bold = True
    p.add_run(concept.get("서브카피", ""))

    # 선정 상품 목록
    doc.add_heading('선정 상품 목록', level=2)
    products = plan_data.get("선정상품", [])
    if products:
        categories = {}
        for p_item in products:
            cat = p_item.get("카테고리", "기타")
            categories[cat] = categories.get(cat, 0) + 1
        doc.add_paragraph(f"총 {len(products)}개 / 카테고리: " + ", ".join(f"{k}({v})" for k, v in categories.items()))

        table = doc.add_table(rows=1, cols=6)
        table.style = 'Light Grid Accent 1'
        for i, h_text in enumerate(["순번", "상품명", "카테고리", "공급가", "판매가", "선정사유"]):
            table.rows[0].cells[i].text = h_text
        for idx, prod in enumerate(products, 1):
            row = table.add_row()
            row.cells[0].text = str(idx)
            row.cells[1].text = prod.get("상품명", "")[:40]
            row.cells[2].text = prod.get("카테고리", "")
            row.cells[3].text = f"{prod.get('공급가', 0):,.0f}" if prod.get('공급가') else ""
            row.cells[4].text = f"{prod.get('판매가', 0):,.0f}" if prod.get('판매가') else ""
            row.cells[5].text = prod.get("선정사유", "")

    # (기대효과 삭제됨)


def generate_combined_docx(plan_list, output_dir, round_name):
    """
    통합 워드 기획서 생성 (계절성 + 트렌드 합본)
    plan_list: [{"type": "계절성", "plan_data": {...}}, {"type": "트렌드", "plan_data": {...}}]
    """
    doc = Document()

    style = doc.styles['Normal']
    style.font.name = '맑은 고딕'
    style.font.size = Pt(10)

    # 표지
    title = doc.add_heading('', level=0)
    run = title.add_run("기획전 기획서")
    run.font.size = Pt(28)
    run.font.color.rgb = RGBColor(0, 51, 102)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER

    subtitle = doc.add_heading('', level=1)
    run = subtitle.add_run(round_name)
    run.font.size = Pt(20)
    run.font.color.rgb = RGBColor(100, 100, 100)
    subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER

    doc.add_paragraph("")
    total_products = sum(len(p["plan_data"].get("선정상품", [])) for p in plan_list)
    summary = doc.add_paragraph()
    summary.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = summary.add_run(f"기획전 {len(plan_list)}건 / 총 선정상품 {total_products}개")
    run.font.size = Pt(12)

    doc.add_paragraph("")
    for p in plan_list:
        t = p.get("type", "")
        name = p["plan_data"].get("기획전명", "")
        line = doc.add_paragraph()
        line.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = line.add_run(f"[{t}] {name}")
        run.font.size = Pt(13)
        run.bold = True

    # 각 기획전 섹션
    for idx, p in enumerate(plan_list, 1):
        doc.add_page_break()
        _add_plan_section(doc, p["plan_data"], idx)

    docx_path = os.path.join(output_dir, "기획서.docx")
    doc.save(docx_path)
    print(f"[산출물] 통합 기획서 저장: {docx_path}")
    return docx_path


def generate_combined_xlsx(plan_list, output_dir, round_name):
    """
    통합 엑셀 상품정보 생성 (시트 2개: 계절성 / 트렌드)
    """
    wb = Workbook()
    wb.remove(wb.active)  # 기본 시트 제거

    header_font = Font(name='맑은 고딕', size=11, bold=True, color='FFFFFF')
    header_align = Alignment(horizontal='center', vertical='center')
    thin_border = Border(
        left=Side(style='thin'), right=Side(style='thin'),
        top=Side(style='thin'), bottom=Side(style='thin')
    )
    fills = {
        "계절성": PatternFill(start_color='003366', end_color='003366', fill_type='solid'),
        "트렌드": PatternFill(start_color='993300', end_color='993300', fill_type='solid'),
    }
    headers = ["순번", "상품명", "옵션", "카테고리", "공급가(V열)", "제안판매가(T열)", "선정사유", "트렌드점수"]
    widths = [6, 40, 15, 15, 12, 12, 30, 12]

    for p in plan_list:
        plan_type = p.get("type", "기타")
        products = p.get("selected_products", [])
        plan_name = p["plan_data"].get("기획전명", plan_type)

        # 시트명: "①계절성" / "②트렌드"
        sheet_idx = plan_list.index(p) + 1
        sheet_name = f"{sheet_idx}_{plan_type}"
        ws = wb.create_sheet(title=sheet_name)

        fill = fills.get(plan_type, fills["트렌드"])

        # 헤더
        for col, h in enumerate(headers, 1):
            cell = ws.cell(row=1, column=col, value=h)
            cell.font = header_font
            cell.fill = fill
            cell.alignment = header_align
            cell.border = thin_border

        # 데이터
        for idx, prod in enumerate(products, 1):
            row = idx + 1
            ws.cell(row=row, column=1, value=idx).border = thin_border
            ws.cell(row=row, column=2, value=prod.get("상품명", "")).border = thin_border
            ws.cell(row=row, column=3, value=prod.get("옵션", "")).border = thin_border
            ws.cell(row=row, column=4, value=prod.get("카테고리", "")).border = thin_border
            ws.cell(row=row, column=5, value=prod.get("공급가", 0)).border = thin_border
            ws.cell(row=row, column=6, value=prod.get("판매가", 0)).border = thin_border
            ws.cell(row=row, column=7, value=prod.get("선정사유", "")).border = thin_border
            ws.cell(row=row, column=8, value=prod.get("score", 0)).border = thin_border

        for i, w in enumerate(widths, 1):
            ws.column_dimensions[chr(64 + i)].width = w

    xlsx_path = os.path.join(output_dir, "상품정보.xlsx")
    wb.save(xlsx_path)
    print(f"[산출물] 통합 상품정보 저장: {xlsx_path}")
    return xlsx_path
