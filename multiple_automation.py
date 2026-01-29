import pandas as pd
from pptx import Presentation
from pptx.util import Inches, Pt, Mm
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.dml.color import RGBColor
from pptx.oxml.xmlchemy import OxmlElement
from dataclasses import dataclass, field
from typing import List, Optional


@dataclass
class TableConfig:
    """테이블 설정을 담는 데이터 클래스"""
    left: float = 10          # mm 단위
    top: float = 40           # mm 단위
    width: float = 190        # mm 단위
    height: float = 10        # mm 단위
    col_widths: List[float] = field(default_factory=lambda: [10, 15, 50, 30, 10, 25, 15, 15])
    font_name: str = 'KoPubWorld돋움체'
    font_size: int = 9
    border_color: str = "000000"
    border_width: str = "12700"


@dataclass
class PersonConfig:
    """인력별 설정을 담는 데이터 클래스"""
    name: str                          # 검색할 이름 (예: "홍길동")
    excel_path: str                    # 해당 인력의 데이터가 담긴 Excel 파일 경로
    sheet_name: Optional[str] = None   # 시트명 (None이면 첫 번째 시트)
    nrows: Optional[int] = None        # 읽을 행 수 (None이면 전체)


class PPTXTableGenerator:
    """PowerPoint 테이블 생성기 클래스"""
    
    def __init__(self, pptx_path: str, table_config: Optional[TableConfig] = None):
        """
        Args:
            pptx_path: 대상 PowerPoint 파일 경로
            table_config: 테이블 설정 (None이면 기본값 사용)
        """
        self.pptx_path = pptx_path
        self.prs = Presentation(pptx_path)
        self.config = table_config or TableConfig()
    
    def _set_cell_border(self, cell, border_color: str = None, border_width: str = None):
        """셀의 모든 테두리(상하좌우) 설정"""
        border_color = border_color or self.config.border_color
        border_width = border_width or self.config.border_width
        
        tc = cell._tc
        tcPr = tc.get_or_add_tcPr()
        
        for border_position in ['lnL', 'lnR', 'lnT', 'lnB']:
            ln = OxmlElement('a:' + border_position)
            ln.set('w', border_width)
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
    
    def _apply_center_style(self, cell, text, is_header: bool = False):
        """정중앙 정렬 및 스타일 적용"""
        cell.text = "" if pd.isna(text) else str(text)
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        
        cell.margin_left = Mm(0)
        cell.margin_right = Mm(0)
        cell.margin_top = Mm(0.5)
        cell.margin_bottom = Mm(0.5)
        
        if not cell.text_frame.paragraphs:
            cell.text_frame.add_paragraph()
        
        paragraph = cell.text_frame.paragraphs[0]
        paragraph.alignment = PP_ALIGN.CENTER
        cell.text_frame.word_wrap = True
        
        run = paragraph.runs[0] if paragraph.runs else paragraph.add_run()
        run.font.name = self.config.font_name
        run.font.size = Pt(self.config.font_size)
        if is_header:
            run.font.bold = True
    
    def _find_slide_by_keyword(self, keyword: str) -> int:
        """키워드가 포함된 슬라이드 인덱스 반환 (-1: 못 찾음)"""
        normalized_keyword = keyword.replace(" ", "").replace("\n", "")
        
        for i, slide in enumerate(self.prs.slides):
            for shape in slide.shapes:
                # 텍스트 프레임 검색
                if shape.has_text_frame:
                    normalized_text = shape.text.replace(" ", "").replace("\n", "")
                    if normalized_keyword in normalized_text:
                        return i
                
                # 테이블 검색
                if shape.has_table:
                    for row in shape.table.rows:
                        for cell in row.cells:
                            normalized_text = cell.text.replace(" ", "").replace("\n", "")
                            if normalized_keyword in normalized_text:
                                return i
        return -1
    
    def _get_target_slide(self, keyword_slide_index: int):
        """대상 슬라이드 반환 (키워드 슬라이드 다음 페이지)"""
        if keyword_slide_index == -1:
            print(f"  ⚠️ 키워드를 찾지 못했습니다. 첫 페이지에 작업합니다.")
            return self.prs.slides[0]
        
        next_index = keyword_slide_index + 1
        if next_index < len(self.prs.slides):
            return self.prs.slides[next_index]
        else:
            new_slide = self.prs.slides.add_slide(self.prs.slide_layouts[6])
            print(f"  ➕ 새 슬라이드를 생성했습니다.")
            return new_slide
    
    def _create_table(self, slide, df: pd.DataFrame):
        """슬라이드에 테이블 생성 및 데이터 입력"""
        rows, cols = df.shape
        
        # 테이블 생성
        table = slide.shapes.add_table(
            rows + 1, cols,
            Mm(self.config.left), Mm(self.config.top),
            Mm(self.config.width), Mm(self.config.height)
        ).table
        
        # 컬럼 너비 설정
        for i, width in enumerate(self.config.col_widths):
            if i < cols:
                table.columns[i].width = Mm(width)
        
        # 헤더 입력
        for c, col_name in enumerate(df.columns):
            self._apply_center_style(table.cell(0, c), col_name, is_header=True)
            self._set_cell_border(table.cell(0, c))
        
        # 데이터 입력 및 세로 병합
        for c in range(cols):
            anchor_row = 1
            
            for r in range(rows):
                curr_row = r + 1
                val = df.iloc[r, c]
                
                self._apply_center_style(table.cell(curr_row, c), val)
                self._set_cell_border(table.cell(curr_row, c))
                
                if not pd.isna(val):
                    if curr_row > anchor_row:
                        table.cell(anchor_row, c).merge(table.cell(curr_row - 1, c))
                    anchor_row = curr_row
                elif curr_row == rows:
                    if curr_row > anchor_row:
                        table.cell(anchor_row, c).merge(table.cell(curr_row, c))
        
        return table
    
    def process_person(self, person: PersonConfig) -> bool:
        """단일 인력 처리"""
        print(f"\n{'='*50}")
        print(f"📋 [{person.name}] 처리 시작")
        print(f"{'='*50}")
        
        # 1. Excel 데이터 로드
        try:
            read_params = {'io': person.excel_path}
            if person.sheet_name:
                read_params['sheet_name'] = person.sheet_name
            if person.nrows:
                read_params['nrows'] = person.nrows
            
            df = pd.read_excel(**read_params)
            print(f"  ✅ 데이터 로드 완료: {len(df)}행 × {len(df.columns)}열")
        except Exception as e:
            print(f"  ❌ 데이터 로드 실패: {e}")
            return False
        
        # 2. 슬라이드 검색
        slide_index = self._find_slide_by_keyword(person.name)
        if slide_index != -1:
            print(f"  🔍 {slide_index + 1}번 슬라이드에서 '{person.name}' 발견")
        
        # 3. 대상 슬라이드 지정
        target_slide = self._get_target_slide(slide_index)
        target_index = list(self.prs.slides).index(target_slide) + 1
        print(f"  📄 {target_index}번 슬라이드에 테이블 생성")
        
        # 4. 테이블 생성
        self._create_table(target_slide, df)
        print(f"  ✅ [{person.name}] 테이블 생성 완료")
        
        return True
    
    def process_multiple(self, persons: List[PersonConfig]) -> dict:
        """다수의 인력 일괄 처리"""
        results = {'success': [], 'failed': []}
        
        print(f"\n{'#'*60}")
        print(f"# 총 {len(persons)}명의 인력 데이터 처리를 시작합니다.")
        print(f"{'#'*60}")
        
        for person in persons:
            success = self.process_person(person)
            if success:
                results['success'].append(person.name)
            else:
                results['failed'].append(person.name)
        
        # 결과 요약
        print(f"\n{'#'*60}")
        print(f"# 처리 완료")
        print(f"# 성공: {len(results['success'])}명 - {', '.join(results['success']) or '없음'}")
        print(f"# 실패: {len(results['failed'])}명 - {', '.join(results['failed']) or '없음'}")
        print(f"{'#'*60}")
        
        return results
    
    def save(self, output_path: Optional[str] = None):
        """결과 저장"""
        save_path = output_path or self.pptx_path
        self.prs.save(save_path)
        print(f"\n💾 저장 완료: {save_path}")


# ============================================================
# 사용 예시
# ============================================================
if __name__ == "__main__":
    
    # --------------------------------------------------------
    # 방법 1: 단일 인력 처리
    # --------------------------------------------------------
    # generator = PPTXTableGenerator('output.pptx')
    # person = PersonConfig(
    #     name="홍길동",
    #     excel_path="input-data.xlsx",
    #     nrows=38  # 38행만 읽기
    # )
    # generator.process_person(person)
    # generator.save()
    
    
    # --------------------------------------------------------
    # 방법 2: 다수 인력 - 같은 Excel, 다른 시트, 각기 다른 row 수
    # --------------------------------------------------------
    # generator = PPTXTableGenerator('output.pptx')
    # persons = [
    #     PersonConfig(name="홍길동", excel_path="input-data.xlsx", sheet_name="홍길동", nrows=38),
    #     PersonConfig(name="김철수", excel_path="input-data.xlsx", sheet_name="김철수", nrows=42),
    #     PersonConfig(name="이영희", excel_path="input-data.xlsx", sheet_name="이영희", nrows=25),
    # ]
    # generator.process_multiple(persons)
    # generator.save()
    
    
    # --------------------------------------------------------
    # 방법 3: 다수 인력 - 각각 다른 Excel, 각기 다른 row 수
    # --------------------------------------------------------
    # generator = PPTXTableGenerator('output.pptx')
    # persons = [
    #     PersonConfig(name="홍길동", excel_path="홍길동_data.xlsx", nrows=38),
    #     PersonConfig(name="김철수", excel_path="김철수_data.xlsx", nrows=42),
    #     PersonConfig(name="이영희", excel_path="이영희_data.xlsx", nrows=None),  # 전체 행 읽기
    # ]
    # generator.process_multiple(persons)
    # generator.save()
    
    
    # --------------------------------------------------------
    # 방법 4: 테이블 설정 커스터마이징
    # --------------------------------------------------------
    # custom_config = TableConfig(
    #     left=15,
    #     top=50,
    #     col_widths=[12, 18, 60, 35, 12, 30, 18, 18],
    #     font_name='맑은 고딕',
    #     font_size=10
    # )
    # generator = PPTXTableGenerator('output.pptx', table_config=custom_config)
    # ...
    
    
    # ============================================================
    # 실제 실행 - 아래 persons 리스트를 수정하여 사용
    # ============================================================
    generator = PPTXTableGenerator('output.pptx')
    
    # 각 인력별로 nrows를 다르게 설정
    persons = [
        PersonConfig(name="홍길동", excel_path="input-data.xlsx", nrows=38),   # 38행
        # PersonConfig(name="김철수", excel_path="input-data.xlsx", sheet_name="김철수", nrows=42),  # 42행
        # PersonConfig(name="이영희", excel_path="이영희_data.xlsx", nrows=25),  # 25행
        # PersonConfig(name="박민수", excel_path="박민수_data.xlsx", nrows=None), # 전체 행
    ]
    
    generator.process_multiple(persons)
    generator.save()