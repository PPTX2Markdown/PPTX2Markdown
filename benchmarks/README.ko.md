# PPTX 변환기 벤치마크

[English](README.md)

PowerPoint 덱에서 각 변환기가 무엇을 보존하는지 기능별로 확인합니다.

`decks.py`는 python-pptx로 기능마다 작은 덱을 하나씩 만들고(바이너리를 저장하지
않으므로 언제든 다시 만들어 PowerPoint로 열어 볼 수 있음), 변환기가 돌려준
Markdown을 검사하는 함수와 짝지습니다. `run.py`는 설치된 모든 변환기를 모든 덱에
실행하고 `results/results.md`와 `results/results.json`을 씁니다.

```bash
python3.12 -m venv .bench && . .bench/bin/activate
pip install -r benchmarks/requirements.txt   # 저장소 루트에서 실행
python benchmarks/run.py --large 300 --keep /tmp/bench   # 덱과 출력 보관
```

`reading_order.py`는 객체가 겹치거나 중첩되거나 배경 위에 놓인 슬라이드의 읽기
순서를 검사합니다(실제 덱처럼 도형 저장 순서는 섞어 둡니다).

```bash
python benchmarks/reading_order.py --keep /tmp/reading-order --verbose
```

케이스와 그 결과는 [읽기 순서 설계 문서](../docs/reading_order_design.ko.md)를
참고하세요. `--out DIR`을 주면 `reading_order.json`과 `reading_order.md`도 씁니다.

### kordoc

[kordoc](https://github.com/chrisryugj/kordoc)은 Node.js 라이브러리라 따로
설치합니다(Node.js 20 이상). `benchmarks/kordoc/package.json`이 버전을 고정합니다.

```bash
(cd benchmarks/kordoc && npm ci --omit=optional --omit=peer)
```

설치되어 있으면 두 스크립트가 `kordoc`(기본값)과 `kordoc-rag`(`charts`,
`tableFormat: "gfm"`)를 함께 실행합니다. 상주 Node 워커(`kordoc/worker.mjs`)가
`parse()`를 호출하므로 Node 시작 시간은 측정에 들어가지 않으며, kordoc의 전체
결과는 `--keep` 디렉터리에 `CASE.kordoc.raw.json`으로 남습니다.

`run.py`는 기존 점수 외에 다음을 함께 기록합니다(기존 판정과 점수는 바뀌지 않음).

- `tolerant_results`: HTML 표를 같은 격자의 파이프 표로 펼친 뒤 같은 검사를 다시
  적용한 보조 점수(`normalize.py`)
- `repeated_timings`: `--repeat N`으로 같은 덱을 N번 더 잰 중앙값·최솟값·최댓값
- `options`, `environment`: 각 변환기의 호출 방식과 실험 환경

kordoc 비교 실험과 실패 원인 분석은
[results/kordoc-comparison](results/kordoc-comparison/README.md)에 있습니다.

## 병합 셀 평탄화 실험

`flattening/`은 위 벤치마크와 분리된 실험입니다. 병합 셀 정책(`blank`, `header`, `fill`)과
실험용 Scoped Context·HTML 표현의 토큰 비용과 구조 보존을 비교합니다.
[README](flattening/README.ko.md) · [보고서](flattening/REPORT.ko.md)

## 결과

최신 실행 결과는 [results/results.md](results/results.md)에 있습니다(버전, Python,
플랫폼은 `results.json`에 기록됨).

표의 각 항목은 [results/cases](results/cases/README.md) 아래 상세 페이지로 연결됩니다.
페이지마다 무엇을 왜 검사하는지, 슬라이드 그림과 파일 안의 도형 구성, 통과 조건,
그리고 변환기별 실제 Markdown 출력과 실패 이유가 있습니다. `run.py`가 실행할 때마다
이 페이지를 다시 쓰고, `--images`를 주면 슬라이드 그림도 다시 렌더링합니다
(LibreOffice `soffice`, `pdftoppm`, Pillow 필요).

## 결과를 읽는 법

- 기능 항목은 발표 자료를 이해하는 검색(RAG)에 필요한 것으로 골랐습니다. 인용을
  위한 슬라이드 경계, 제목, 읽기 순서, 표와 병합 셀, 수식, 노트, 숨김 슬라이드,
  이미지 설명입니다. pptx2markdown이 중점을 두는 기능이라 항목 선정이 이 도구에
  유리합니다. 범용 변환기는 다른 균형을 택합니다.
- anydoc은 14개 포맷을 다루는 Rust 라이브러리이며 약 20배 빠릅니다. 슬라이드
  구조보다 여러 포맷의 처리 속도가 중요하다면 실제로 큰 장점입니다.
- 각 검사는 작은 합성 덱의 성질 하나만 봅니다. 실제 덱은 모든 요소가 섞여
  있으므로, 이 결과는 기능 지원 여부이지 실제 코퍼스에서의 출력 품질이 아닙니다.
- 검사는 올바른 결과의 여러 표기를 인정합니다(`**x**`와 `__x__`, `mc^{2}`와
  `m{c}^{2}`, 슬라이드 표시 방식 등). 변환기가 정보를 보존했는데 검사가 놓친다면
  검사의 버그이니 알려 주세요.
