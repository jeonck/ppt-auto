import pandas as pd
from pptx import Presentation
from pptx.util import Inches, Pt, Mm
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.dml.color import RGBColor
from pptx.oxml.xmlchemy import OxmlElement

# 1. 파일 및 데이터 로드
target_filename = 'output.pptx'
prs = Presentation(target_filename)
df = pd.read_excel('input-data.xlsx', nrows=38)

# 2. '홍길동' 슬라이드 찾기 (강화된 검색 로직)
target_index = -2
search_keyword = "홍길동"

print("슬라이드 검색 중...")
for i, slide in enumerate(prs.slides):
    is_found = False
    for shape in slide.shapes:
        if shape.has_text_frame:
            if search_keyword in shape.text.replace(" ", "").replace("\n", ""):
                is_found = True
        if not is_found and shape.has_table:
            for row in shape.table.rows:
                for cell in row.cells:
                    if search_keyword in cell.text.replace(" ", "").replace("\n", ""):
                        is_found = True
                        break
                if is_found: break
        if is_found:
            print(f"-> {i+1}번 슬라이드에서 '{search_keyword}' 섹션을 찾았습니다.")
            target_index = i
            break
    if is_found: break

# 3. 대상 슬라이드 지정 (다음 페이지)
if target_index != -1:
    if target_index + 1 < len(prs.slides):
        target_slide = prs.slides[target_index + 1]
        print(f"-> {target_index + 2}번 슬라이드에 데이터를 붙여넣습니다.")
    else:
        target_slide = prs.slides.add_slide(prs.slide_layouts[6])
        print("-> 새 슬라이드를 생성했습니다.")
else:
    print(f"!! '{search_keyword}'를 찾지 못했습니다. 첫 페이지에 작업합니다.")
    target_slide = prs.slides[0]

# 4. 표 생성 및 컬럼 사이즈 반영
left, top = Mm(10), Mm(40)
rows, cols = df.shape
table = target_slide.shapes.add_table(rows + 1, cols, left, top, Mm(190), Mm(10)).table

# [Col Size 반영]
col_widths = [Mm(10), Mm(15), Mm(50), Mm(30), Mm(10), Mm(25), Mm(15), Mm(15)]
for i, width in enumerate(col_widths):
    if i < cols:
        table.columns[i].width = width

# 테두리 설정 함수
def set_cell_border(cell, border_color="000000", border_width='12700'):
    """
    셀의 모든 테두리(상하좌우)를 설정
    border_width: EMU 단위 (12700 = 1pt)
    """
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    
    # 테두리 방향: lnL(left), lnR(right), lnT(top), lnB(bottom)
    for border_position in ['lnL', 'lnR', 'lnT', 'lnB']:
        ln = OxmlElement('a:' + border_position)
        ln.set('w', border_width)  # 1pt = 12700 EMU
        ln.set('cap', 'flat')
        ln.set('cmpd', 'sng')
        ln.set('algn', 'ctr')
        
        solidFill = OxmlElement('a:solidFill')
        srgbClr = OxmlElement('a:srgbClr')
        srgbClr.set('val', border_color)
        solidFill.append(srgbClr)
        ln.append(solidFill)
        
        prstDash = OxmlElement('a:prstDash')
        prstDash.set('val', 'solid')
        ln.append(prstDash)
        
        tcPr.append(ln)

# 정중앙 정렬 및 여백 제거 함수
def apply_center_style(cell, text, is_header=False):
    cell.text = "" if pd.isna(text) else str(text)
    
    # 세로 정중앙
    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
    
    # [공간 극대화] 셀 내 좌우 여백 0, 상하 여백 최소화
    cell.margin_left = Mm(0)
    cell.margin_right = Mm(0)
    cell.margin_top = Mm(0.5)
    cell.margin_bottom = Mm(0.5)
    
    if not cell.text_frame.paragraphs:
        cell.text_frame.add_paragraph()
    
    paragraph = cell.text_frame.paragraphs[0]
    # 가로 정중앙
    paragraph.alignment = PP_ALIGN.CENTER
    
    # 텍스트 자동 줄바꿈 활성화
    cell.text_frame.word_wrap = True
    
    run = paragraph.runs[0] if paragraph.runs else paragraph.add_run()
    run.font.name = 'KoPubWorld돋움체'
    run.font.size = Pt(9)
    if is_header:
        run.font.bold = True

# 5. 헤더 입력
for c, col_name in enumerate(df.columns):
    apply_center_style(table.cell(0, c), col_name, is_header=True)
    set_cell_border(table.cell(0, c))  # 테두리 추가

# 6. 데이터 입력 및 '무오류' 세로 병합 로직
for c in range(cols):
    # 각 열별로 병합을 시작할 행 인덱스를 추적 (1행은 헤더이므로 데이터 시작은 1부터)
    anchor_row = 1 
    
    for r in range(rows):
        curr_row = r + 1
        val = df.iloc[r, c]
        
        # 데이터 입력
        apply_center_style(table.cell(curr_row, c), val)
        set_cell_border(table.cell(curr_row, c))  # 테두리 추가
        
        # 병합 판단:
        # 1. 새로운 값이 나타났을 때 -> 그 전까지의 빈칸들을 anchor_row에 병합
        if not pd.isna(val):
            if curr_row > anchor_row:
                # anchor_row부터 현재 행 바로 전까지 병합
                table.cell(anchor_row, c).merge(table.cell(curr_row - 1, c))
            anchor_row = curr_row # 기준점을 현재 행으로 업데이트
            
        # 2. 마지막 행인데 빈칸인 경우 -> anchor_row부터 끝까지 병합
        elif curr_row == rows:
            if curr_row > anchor_row:
                table.cell(anchor_row, c).merge(table.cell(curr_row, c))

# 7. 저장
prs.save(target_filename)
print("성공적으로 완성되었습니다.")