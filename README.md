# PPT Generator — Claude Code MCP Plugin

Excel / Word / PDF 파일을 입력받아 **회사 템플릿 디자인을 엄격하게 유지**하면서 PPT를 자동 생성하는 Claude Code MCP 플러그인입니다.

## 특징

- 색상·폰트·레이아웃·로고 위치 **1픽셀도 변경 없음**
- Excel (`.xlsx`), Word (`.docx`), PDF (`.pdf`) 입력 지원
- Claude API 기반 에이전트 팀이 콘텐츠를 분석해 최적 슬라이드 배치 결정
- Claude Code에서 자연어로 바로 호출 가능

## 에이전트 팀 구조

```
사용자 요청
    │
    ▼
Orchestrator          ← 전체 파이프라인 지휘 (Claude API agentic loop)
    ├── ContentAnalyst    ← 입력 파일 파싱 (Excel/Word/PDF)
    ├── SlideArchitect    ← 슬라이드 배치 계획 수립 (Claude API)
    └── PPTBuilderAgent   ← 템플릿 XML 복제 + 콘텐츠 주입
```

## 설치

### 1. 의존성 설치

```bash
pip install -r plugin/requirements.txt
```

### 2. 환경 변수 설정

```bash
# Windows
set ANTHROPIC_API_KEY=sk-ant-...

# macOS / Linux
export ANTHROPIC_API_KEY=sk-ant-...
```

### 3. 템플릿 파일 배치

`기본1.pptx` 파일을 프로젝트 루트(`C:\study\pptx\`)에 위치시킵니다.

### 4. Claude Code에 MCP 서버 등록

프로젝트 루트의 `.mcp.json`이 자동으로 인식됩니다.  
Claude Code를 이 폴더에서 열면 `ppt-generator` 서버가 자동 연결됩니다.

## 사용법

### Claude Code에서 자연어로 호출

```
sales_data.xlsx 읽어서 회사 템플릿으로 PPT 만들어줘 → output/report.pptx
```

### MCP 도구 직접 호출

| 도구 | 설명 |
|------|------|
| `generate_presentation` | 메인 생성 도구 |
| `list_slide_layouts` | 템플릿 레이아웃 목록 조회 |
| `analyze_input_file` | 입력 파일 구조 미리보기 |

#### `generate_presentation` 파라미터

| 파라미터 | 필수 | 설명 |
|----------|------|------|
| `input_file` | ✅ | 입력 파일 경로 (xlsx/docx/pdf) |
| `output_path` | ✅ | 출력 PPTX 경로 |
| `title` | | 프레젠테이션 제목 (생략 시 파일에서 추출) |
| `instructions` | | 추가 지시사항 (예: "표지에 날짜 포함") |

## 프로젝트 구조

```
.
├── .mcp.json                  # Claude Code MCP 서버 설정
├── .gitignore
├── README.md
├── classify_slides.py         # 템플릿 슬라이드 분류 유틸
└── plugin/
    ├── server.py              # MCP 서버 진입점 (FastMCP)
    ├── requirements.txt
    ├── agents/
    │   ├── orchestrator.py    # 오케스트레이터 에이전트
    │   ├── content_analyst.py # 파일 파싱 에이전트
    │   ├── slide_architect.py # 슬라이드 설계 에이전트
    │   └── ppt_builder_agent.py
    ├── core/
    │   ├── template_analyzer.py  # 템플릿 스펙 추출
    │   ├── builder.py            # PPT 빌더 (디자인 보존 핵심)
    │   └── parsers/
    │       ├── excel_parser.py
    │       ├── word_parser.py
    │       └── pdf_parser.py
    └── tests/
        ├── create_sample.py
        └── test_pipeline.py
```

## 슬라이드 유형

| 유형 | 설명 |
|------|------|
| `cover` | 표지 (제목 + 부제목) |
| `content` | 일반 텍스트 슬라이드 |
| `table` | 표 슬라이드 |
| `image` | 이미지 위주 슬라이드 |
| `chart` | 차트/그래프 슬라이드 |
| `closing` | 마지막 슬라이드 (감사합니다/Q&A) |

## 라이선스

MIT
