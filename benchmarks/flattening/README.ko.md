# 병합 셀 평탄화 전략 비교 실험

[English](README.md) · [실험 보고서](REPORT.ko.md) · [실험 F: 의미 역할 대조](REPORT_semantic.ko.md)

복합 표(병합 셀)를 Markdown으로 평탄화하는 정책(`blank`, `header`, `fill`)과
실험용 Scoped Context 렌더러, HTML(rowspan/colspan)을 같은 Canonical Document에서
비교합니다. 프로덕션 코드(`src/`)와 공개 API는 변경하지 않으며, 실험용 렌더러는
이 디렉터리 안에만 있습니다.

| 파일 | 내용 |
| --- | --- |
| `flatten.py` | 정책별 렌더러. 기존 정책은 `rows_markdown`을 그대로 호출, `scoped_*`·`html`은 실험용 |
| `synth.py` | 실험 B 합성 데이터셋(구조 유형 11종 + 길이×범위 스윕) 생성과 Ground Truth |
| `metrics.py` | 출력 역해석(decode) 기반 구조·관계 지표 |
| `common.py` | 한 번 파싱(`decide="keep"`)한 표에 모든 정책 적용, Recipe 경로 동일성 검사 |
| `run_synthetic.py` | 실험 B·C·D (합성) |
| `run_corpus.py` | 실험 A·D (실제 코퍼스). 익명화 결과만 `results/`, 원문은 `private/` |
| `analyze.py` | 요약 통계(`results/summary.json`)와 그림(`results/figures/`) |
| `reproduce.py` | 실제 표 구조를 합성 텍스트로 재현(논문용 익명 그림) |
| `env.py` | 토크나이저, Git 커밋·라이브러리 버전 기록 |
| `semantic.py` | 실험 F: 같은 구조·다른 의미 역할 대조 데이터셋(15개 변형 × 16 = 240개 표), 특징, 사전 등록 규칙(`cfa9176`), 셀별 결정 렌더러 |
| `run_semantic.py` | 실험 F 실행(PPTX 생성 → 파싱 → 결정 방식 15종 평가, Recipe 재적용 검사) |
| `semantic_corpus.py` | 실험 F 규칙을 실제 코퍼스 병합에 적용(익명 id·플래그만 출력) |
| `plot_semantic.py` | 실험 F 그림 f1~f3 |
| `fetch_tokenizers.py` | tiktoken 다운로드 호스트가 막힌 환경용 어휘 파일 준비(SHA-256 검증) |

## 재현

```bash
python3.12 -m venv .bench && . .bench/bin/activate
pip install -e . -r benchmarks/flattening/requirements.txt
# tiktoken이 openaipublic.blob.core.windows.net에 접근할 수 없을 때만:
python benchmarks/flattening/fetch_tokenizers.py /tmp/tiktoken && export FLATTEN_TIKTOKEN_DIR=/tmp/tiktoken

python benchmarks/flattening/run_synthetic.py                       # 실험 B·C·D (합성)
python benchmarks/flattening/run_corpus.py ~/pptx-test               # 실험 A·D (실제 문서, 경로는 각자)
python benchmarks/flattening/run_corpus.py ~/pptx-test --header extend   # 민감도 분석(선택)
python benchmarks/flattening/run_corpus.py ~/workspace/PPTX2Markdown/.pptx2markdown/corpus/files \
    --name corpus_oss --group oss_test                                # 보조 코퍼스(오픈소스 시험 파일)
python benchmarks/flattening/analyze.py --private benchmarks/flattening/private

python benchmarks/flattening/run_semantic.py                        # 실험 F (의미 역할 대조, 합성)
python benchmarks/flattening/semantic_corpus.py --private benchmarks/flattening/private   # 실험 F 실제 코퍼스 점검
python benchmarks/flattening/plot_semantic.py
```

- 모든 파싱은 `decide="keep"`, `answers` 없음, LLM 없음입니다. 파싱 직후 Recipe가
  비어 있음을 확인합니다.
- 합성 데이터는 Ground Truth의 헤더·캡션 행 수를, 실제 문서는 파서가 정한 값을
  모든 정책에 똑같이 적용합니다. 기존 정책은 `Rule(target=표 id, header_rows,
  caption_rows, merged_cells)`로 Recipe를 적용한 결과가 렌더러 직접 호출 결과와
  같은지 표마다 검사합니다(`results/synthetic/checks.json`).
- 그림의 한글 글꼴은 NanumGothic(없으면 Noto Sans CJK KR 등)을 씁니다. 표 원본
  이미지는 LibreOffice(`soffice`)와 `pdftoppm`이 있을 때만 생성됩니다.
- `private/`는 git이 무시합니다. 실제 문서의 파일명, 셀 텍스트, 슬라이드 이미지는
  여기에만 있으며 외부에 공개하지 않습니다.
