# kordoc 비교 실험

실험일: 2026-12-07

기존 `benchmarks/` 평가(기능 20개, 읽기 순서 11개, 300장 처리 속도)에 kordoc을
비교 대상으로 추가해 같은 조건으로 다시 실행한 결과입니다. 이번 실험에서 모든
도구를 같은 환경에서 새로 실행했습니다. 기존 결과 파일(`benchmarks/results/results.*`)은
그대로 두었습니다.

| 파일 | 내용 |
| --- | --- |
| [results.md](results.md), [results.json](results.json) | 기능 20개와 처리 속도. 버전, 실행 옵션, 실험 환경 포함 |
| [reading_order.md](reading_order.md), [reading_order.json](reading_order.json) | 읽기 순서 11개. 사례별 제약과 위반 내용 포함 |
| [analysis.json](analysis.json) | kordoc 실패 원인 분석(분류, 원인, 소스 근거), 점수 요약 |
| [kordoc_xml_order.json](kordoc_xml_order.json) | kordoc 출력 순서와 슬라이드 XML 저장 순서 비교 |
| `raw/features/`, `raw/reading_order/` | 모든 도구의 원본 출력(`CASE.도구.md`), kordoc의 전체 결과(`CASE.kordoc*.raw.json`). 입력 deck(`.pptx`)은 저장소에 넣지 않고 같은 명령으로 다시 만듦 |

## 1. 비교 대상

| 도구 | 버전 | 호출 방식과 옵션 |
| --- | --- | --- |
| pptx2markdown | 0.2.0 (commit `7643042`) | `parse(path).render_markdown(asset_url=...)`, 기본값 |
| markitdown | 0.1.10 | `MarkItDown().convert(path).text_content`, 기본값 |
| firecrawl-anydoc | 0.2.5 | `anydoc.to_markdown(path)`, 기본값 |
| **kordoc** | **4.25.52** | `parse(bytes, {})`, 기본값 (주 비교) |
| kordoc-rag | 4.25.52 | `parse(bytes, {charts: true, tableFormat: "gfm"})`, 보조 비교 |

**kordoc 버전 선정**
- 실험일 기준 GitHub 최신 릴리스이자 npm `latest` 태그인 v4.25.52를 썼습니다. pre-release 태그는 배포되지 않습니다.
- npm 배포본의 `gitHead`가 태그 커밋 `1b17bc61e53d6d96bb8c9726af65a553d2798544`와 같으므로, 분석한 소스와 실행한 코드가 일치합니다.
- `benchmarks/kordoc/package.json`이 버전을 고정하고, `package-lock.json`에 무결성 해시가 기록돼 있습니다.

**kordoc-rag 구성**
- kordoc 문서가 RAG 용도로 안내하는 옵션입니다: 차트 값을 표로(`charts`), 모든 표를 GFM 파이프 표로(`tableFormat: "gfm"`).
- 다른 도구는 모두 기본값으로 실행했으므로, 점수 비교의 기준은 기본값 kordoc입니다.

**실행 방식** ([kordoc_adapter.py](../../kordoc_adapter.py), [worker.mjs](../../kordoc/worker.mjs))
- kordoc은 Node.js 라이브러리라서, 상주하는 Node 워커 하나가 deck 경로를 받아 공개 API `parse()`를 호출합니다.
- Python 변환기의 import 시간을 재지 않는 것처럼, Node 시작과 모듈 로드 시간은 측정에서 빠집니다.
- 워커는 Markdown과 함께 kordoc의 전체 `ParseResult`(blocks, pages, warnings, metadata)를 돌려주고, 이를 `raw.json`으로 저장합니다. 이미지 바이트는 크기로 바꿔 저장합니다.

## 2. 실험 환경

| 항목 | 값 |
| --- | --- |
| 기기 | Apple M4 (10코어), 메모리 24 GB |
| OS | macOS 26.5.2 (arm64) |
| Python | 3.12.13 (`uv venv`, 패키지: python-pptx 1.0.2, lxml 6.2.1) |
| Node.js | v24.13.1 |
| kordoc 설치 | `npm ci --omit=optional --omit=peer` |

kordoc의 선택 의존성(sharp, zxing-wasm, pdfium, onnxruntime-node, tokenizers)과 peer 의존성은 설치하지 않았습니다. 모두 OCR, 이미지 형식 변환, PDF 렌더링, QR 인식용이고, 기본 옵션의 PPTX 파싱 경로([src/pptx/parser.ts](https://github.com/chrisryugj/kordoc/blob/v4.25.52/src/pptx/parser.ts))는 이를 쓰지 않습니다.

## 3. 재현 방법

저장소 루트에서 실행합니다.

```bash
uv venv -p 3.12 .bench
uv pip install -p .bench/bin/python -r benchmarks/requirements.txt
```

```bash
(cd benchmarks/kordoc && npm ci --omit=optional --omit=peer)
```

```bash
.bench/bin/python benchmarks/run.py --large 300 --repeat 5 --keep benchmarks/results/kordoc-comparison/raw/features --out benchmarks/results/kordoc-comparison
```

```bash
.bench/bin/python benchmarks/reading_order.py --keep benchmarks/results/kordoc-comparison/raw/reading_order --out benchmarks/results/kordoc-comparison --verbose
```

```bash
.bench/bin/python benchmarks/kordoc_xml_order.py benchmarks/results/kordoc-comparison/raw/reading_order --out benchmarks/results/kordoc-comparison/kordoc_xml_order.json
```

## 4. 결과

### 4.1 기능 평가 (20개)

| 도구 | 통과 (공식) | 통과 (형식 관용, 보조) |
| --- | ---: | ---: |
| pptx2markdown 0.2.0 | 20/20 | 20/20 |
| markitdown 0.1.10 | 8/20 | 8/20 |
| anydoc 0.2.5 | 13/20 | 13/20 |
| **kordoc 4.25.52** | **10/20** | **11/20** |
| kordoc-rag 4.25.52 | 12/20 | 12/20 |

기능별 결과는 [results.md](results.md)에 있습니다. 형식 관용 점수는 5장에서 설명합니다.

### 4.2 읽기 순서 평가 (11개)

| 도구 | 통과 |
| --- | ---: |
| pptx2markdown | 9/11 |
| markitdown | 3/11 |
| anydoc | 1/11 |
| **kordoc** | **1/11** |
| kordoc-rag | 1/11 |

### 4.3 처리 속도 (300장 deck: 슬라이드마다 제목, 텍스트, 3×3 표)

| 도구 | 1회 측정 (기존 방식) | 5회 중앙값 | 5회 최소~최대 |
| --- | ---: | ---: | ---: |
| pptx2markdown | 0.361 s | 0.344 s | 0.336~0.376 s |
| markitdown | 0.319 s | 0.327 s | 0.320~0.339 s |
| anydoc | 0.013 s | 0.012 s | 0.012~0.013 s |
| **kordoc** | **0.109 s** | **0.081 s** | **0.078~0.087 s** |
| kordoc-rag | 0.099 s | 0.082 s | 0.080~0.090 s |

- "1회 측정"은 기존 `run.py`와 같은 방식입니다. 기능 평가를 마친 뒤(모든 도구가 한 번 이상 실행된 상태) 한 번 잰 값입니다.
- 5회 반복 값은 별도 필드(`repeated_timings`)에 따로 기록했습니다.
- kordoc 시간에는 파이프로 경로와 결과 JSON을 주고받는 시간이 포함됩니다. Node 안에서 `parse()`만 잰 중앙값은 kordoc 0.077 s, kordoc-rag 0.077 s로, 통신 비용은 약 4 ms입니다.

## 5. 평가 로직 검토

kordoc의 출력 형식 때문에 실제로 보존된 정보가 오답으로 판정되는 경우가 있는지 확인했습니다.
- 기존 체크(`decks.py`)와 읽기 순서 제약(`reading_order.py`의 `check()`), 테스트 deck은 바꾸지 않았습니다.
- 대신 모든 출력을 하나씩 대조해, 체크가 이미 받아들이는 표기와 놓치는 표기를 구분했습니다.

**이미 표기 차이를 허용하는 체크**
- 굵게: `**`와 `__`를 모두 인정합니다.
- 수식: 공백과 중괄호를 지운 뒤 비교합니다.
- 슬라이드 구분: `[Page_N]`, `<!-- Slide number: N -->`, `# Slide N` 중 하나면 인정합니다.
- 표의 `|`: 이스케이프된 `\|`도 인정합니다.

kordoc의 `\# not a heading`, `\<script>` 같은 이스케이프는 현재 체크에서 통과로 판정됩니다.

**체크가 놓치던 형식: HTML 표**
- kordoc은 병합 셀이 있는 표를 기본으로 HTML `<table>`로 씁니다.
- 체크는 파이프 표만 읽기 때문에, `rowspan="2"`로 Seoul이 두 행에 걸친다는 정보를 담은 출력도 오답이 됩니다.
- 그래서 HTML 표를 같은 격자의 파이프 표로 펼친(병합된 칸마다 원래 값 반복) 뒤 같은 체크를 다시 적용하는 형식 관용 점수([normalize.py](../../normalize.py))를 모든 도구에 똑같이 적용했습니다.
- 이 점수는 공식 점수와 따로 기록했습니다(`tolerant_results`).
- 결과가 바뀐 것은 기본값 kordoc의 병합 셀 항목 하나뿐입니다(10 → 11). 다른 도구는 HTML 표를 내지 않아 점수가 그대로입니다.

**보정하지 않은 형식: 슬라이드 구분**
- kordoc은 Markdown 본문에 슬라이드 구분을 넣지 않습니다.
- 슬라이드 정보는 각 블록의 `pageNumber`와 슬라이드별 Markdown 필드 `ParseResult.pages`에 있습니다.
- 이 벤치마크는 각 도구가 반환한 Markdown을 평가하고, 별도 필드에서 표지를 만들어 붙이는 것은 kordoc이 Markdown으로 내는 출력이 아니므로 보정하지 않았습니다.
- 6장에서 "다른 형태로 보존"으로 분류해 두었습니다.

## 6. kordoc 실패 원인 분석

소스는 v4.25.52 태그 기준이고, 출력은 `raw/features/CASE.kordoc.md`입니다.

**분류**
- **미지원**: kordoc이 PPTX에서 그 정보를 읽지 않습니다. Markdown뿐 아니라 전체 결과에도 없습니다.
- **의도적 제외**: 읽지만 경고와 함께 일부러 뺍니다.
- **옵션**: 지원하지만 기본으로 꺼져 있습니다.
- **다른 형태로 보존**: 정보는 kordoc 결과에 있지만, 체크가 읽는 형태가 아닙니다.

| 기능 | kordoc 출력 | 분류 | 원인과 근거 |
| --- | --- | --- | --- |
| 슬라이드 구분 | `Topic alpha` / `Topic beta` / `Topic gamma` (구분 없음) | 다른 형태로 보존 | 문서 전체를 `blocksToMarkdown(blocks)`로 한 번에 만들어 쪽 구분이 없음 ([parser.ts L459-461](https://github.com/chrisryugj/kordoc/blob/v4.25.52/src/pptx/parser.ts#L459-L461)). 쪽 정보는 `pages` 필드에 따로 있음 ([index.ts L101-109](https://github.com/chrisryugj/kordoc/blob/v4.25.52/src/index.ts#L101-L109)) |
| 글꼴 크기로 정하는 제목 | `Market Overview` (일반 문단) | 미지원 | 제목은 title/ctrTitle placeholder에서만 만들고, 글꼴 크기는 읽지 않음 ([parser.ts L345-349](https://github.com/chrisryugj/kordoc/blob/v4.25.52/src/pptx/parser.ts#L345-L349)) |
| 2단 읽기 순서 | `Right first`, `Left second`, `Left first`, `Right second` | 미지원 | 도형을 XML 저장 순서대로 읽고 위치(`a:xfrm`)는 읽지 않음 ([parser.ts L326-329](https://github.com/chrisryugj/kordoc/blob/v4.25.52/src/pptx/parser.ts#L326-L329)) |
| 굵게 | `Revenue grew 12 percent` | 미지원 | run 속성 중 첨자(`baseline`)와 링크(`hlinkClick`)만 읽고 `b`는 무시 ([parser.ts L164-176](https://github.com/chrisryugj/kordoc/blob/v4.25.52/src/pptx/parser.ts#L164-L176)) |
| 병합 셀 | `<td rowspan="2">Seoul</td>` 형태의 HTML 표 | 다른 형태로 보존 (기본값만 실패) | 병합 셀이 있으면 HTML 표로 씀 ([builder.ts L981-993](https://github.com/chrisryugj/kordoc/blob/v4.25.52/src/table/builder.ts#L981-L993)). `tableFormat: "gfm"`이면 덮인 행에 값을 반복해 통과(kordoc-rag) |
| 수식 | `Energy` (수식 없음) | 미지원 | 문단의 자식 중 `a:r`, `a:fld`, `a:br`만 읽어, OMML이 든 `a14:m`을 건너뜀 ([parser.ts L164-179](https://github.com/chrisryugj/kordoc/blob/v4.25.52/src/pptx/parser.ts#L164-L179)) |
| 숨김 슬라이드 | `Shown slide` (숨김 슬라이드 내용 없음) | 의도적 제외 | `show="0"` 슬라이드는 `HIDDEN_TEXT_FILTERED` 경고와 함께 건너뜀 ([parser.ts L418-422](https://github.com/chrisryugj/kordoc/blob/v4.25.52/src/pptx/parser.ts#L418-L422)) |
| 이미지 대체 텍스트 | `![image](image_001.png)` | 미지원 | 그림 블록의 텍스트는 생성한 파일명이고, `cNvPr descr`은 읽지 않음 ([parser.ts L276-303](https://github.com/chrisryugj/kordoc/blob/v4.25.52/src/pptx/parser.ts#L276-L303)) |
| 차트 데이터 | (빈 출력, `UNSUPPORTED_ELEMENT` 경고) | 옵션 (기본값만 실패) | `charts` 옵션이 켜져 있을 때만 변환 ([parser.ts L306-309](https://github.com/chrisryugj/kordoc/blob/v4.25.52/src/pptx/parser.ts#L306-L309), [L362-365](https://github.com/chrisryugj/kordoc/blob/v4.25.52/src/pptx/parser.ts#L362-L365)). 켜면 North 14, South 23 표로 통과 |
| 한 글자씩 줄바꿈한 머리글 | `구 분` | 미지원 (글자는 보존, 단어는 분리) | 줄바꿈 `a:br`을 모두 공백으로 바꿈 ([parser.ts L176-178](https://github.com/chrisryugj/kordoc/blob/v4.25.52/src/pptx/parser.ts#L176-L178)) |

**통과 항목 중 참고할 점**
- Strict Open XML도 통과합니다. 요소를 namespace가 아닌 local name으로 찾기 때문입니다.
- 발표자 노트는 `> 발표자 노트: ...` 인용문으로 들어갑니다.

### 6.1 읽기 순서 실패 원인

**원인**
- kordoc은 슬라이드 도형을 XML에 저장된 순서대로 읽습니다. 그룹은 그 자리에서 펼칩니다.
- 도형의 위치는 쓰지 않습니다 ([parser.ts L326-376](https://github.com/chrisryugj/kordoc/blob/v4.25.52/src/pptx/parser.ts#L326-L376)).
- 이 평가는 실제 deck처럼 최상위 도형을 섞은 순서로 저장하므로, XML 순서를 따르는 도구는 대부분 실패합니다.

**검증**
- [kordoc_xml_order.py](../../kordoc_xml_order.py)로 11개 사례 모두에서 kordoc 출력 블록 순서와 슬라이드 XML 문단 순서를 비교했습니다.
- 11/11 사례에서 완전히 같았습니다([kordoc_xml_order.json](kordoc_xml_order.json)).
- 같은 방식인 anydoc도 1/11입니다.

**유일한 통과(`nested-groups`)**
- 섞는 대상은 최상위 도형뿐이라 그룹 안 순서는 그대로 남습니다.
- 섞인 최상위 순서(사이드바 그룹, 제목, 본문 그룹)가 우연히 이 사례의 제약을 만족했습니다.
- 위치를 읽어서 맞힌 것이 아닙니다.

## 7. 해석 시 유의점

- **기능 선정의 편향**: 20개 기능은 슬라이드 경계, 제목, 읽기 순서, 표, 수식처럼 pptx2markdown이 목표로 하는 기능입니다. kordoc은 HWP/HWPX 등 한국 공문서를 주 대상으로 하는 범용 도구라서, 이 선정은 kordoc에 불리할 수 있습니다.
- **합성 deck**: 각 체크는 작은 합성 deck의 성질 하나만 봅니다. 실제 deck에서의 출력 품질이 아니라 기능 지원 여부를 측정합니다.
- **속도 측정 조건**: 기기 한 대, 한 번의 실행에서 잰 값입니다.
  - kordoc은 Node 프로세스이고, 다른 도구는 같은 Python 프로세스 안에서 실행됩니다.
  - kordoc 값에는 약 4 ms의 프로세스 간 통신이 포함됩니다.
  - 같은 날 두 번 실행해 보니 pptx2markdown의 중앙값이 0.315 s와 0.344 s로 약 9% 달랐습니다(첫 실행은 설치 확인용이라 결과 파일을 남기지 않았습니다). 비슷한 수준의 차이(예: pptx2markdown과 markitdown)는 해석에 주의가 필요합니다.
- **보조 점수의 성격**: kordoc-rag와 형식 관용 점수는 보조 지표입니다. 다른 도구에는 같은 성격의 옵션 탐색을 하지 않았습니다.
