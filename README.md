# PPT-Auto

Excel 데이터를 PowerPoint 슬라이드 테이블로 자동 변환하는 Python 도구입니다.

## 기능

- Excel 파일에서 데이터를 읽어 PowerPoint 테이블로 자동 생성
- 키워드(이름) 기반 슬라이드 검색 및 해당 위치에 테이블 삽입
- 셀 테두리, 정렬, 폰트 등 스타일 자동 적용
- 빈 셀 자동 세로 병합
- 다수 인력 데이터 일괄 처리 지원

## 설치

```bash
# 가상환경 생성 (권장)
python -m venv .venv
source .venv/bin/activate  # Windows: .venv\Scripts\activate

# 의존성 설치
pip install -r requirements.txt
```

## 사용법

### 단일 인력 처리 (auto-ppt.py)

```python
python auto-ppt.py
```

`auto-ppt.py` 파일 내에서 다음 변수를 수정하여 사용:
- `target_filename`: 대상 PowerPoint 파일 경로
- `search_keyword`: 검색할 키워드 (예: 이름)
- Excel 파일 경로 및 읽을 행 수

### 다수 인력 일괄 처리 (multiple_automation.py)

```python
from multiple_automation import PPTXTableGenerator, PersonConfig, TableConfig

# 기본 사용
generator = PPTXTableGenerator('output.pptx')

persons = [
    PersonConfig(name="홍길동", excel_path="input-data.xlsx", nrows=38),
    PersonConfig(name="김철수", excel_path="input-data.xlsx", sheet_name="김철수", nrows=42),
    PersonConfig(name="이영희", excel_path="이영희_data.xlsx", nrows=25),
]

generator.process_multiple(persons)
generator.save()
```

### 테이블 설정 커스터마이징

```python
custom_config = TableConfig(
    left=15,           # 왼쪽 여백 (mm)
    top=50,            # 상단 여백 (mm)
    col_widths=[12, 18, 60, 35, 12, 30, 18, 18],  # 열 너비
    font_name='맑은 고딕',
    font_size=10
)

generator = PPTXTableGenerator('output.pptx', table_config=custom_config)
```

## 파일 구조

```
ppt-auto/
├── auto-ppt.py              # 단일 처리 스크립트
├── multiple_automation.py   # 다수 인력 일괄 처리 모듈
├── input-data.xlsx          # 입력 데이터 예시
├── output.pptx              # 출력 PowerPoint 예시
└── requirements.txt         # 의존성 패키지
```

## 요구사항

- Python 3.8+
- pandas
- python-pptx
- openpyxl

## 라이선스

MIT License
