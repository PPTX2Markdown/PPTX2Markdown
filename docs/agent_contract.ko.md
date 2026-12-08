# 변환기–에이전트 계약

[English](agent_contract.md)

상태: 0.2.0부터 적용 (review 스키마 버전 1).

## 역할

pptx2markdown은 확신이 없는 곳을 스스로 알려 주는 결정적 PPTX 변환기입니다.
파싱 중에는 모델을 부르지 않습니다. 판단하는 쪽(사람, UI, 로컬 모델, Claude,
다른 곳에서 만든 멀티포맷 에이전트)은 그 위에 놓이고, 세 가지 순수 데이터
인터페이스로만 대화합니다.

| 인터페이스 | 방향 | 내용 |
| --- | --- | --- |
| 문서 | 변환기 → 에이전트 | 블록 id가 붙은 Markdown(`<!-- s3.b2 table -->`)과 정규 JSON |
| 결정 지점(`review()`) | 변환기 → 에이전트 | 변환기가 확신 없이 고른 곳과, 바로 쓸 수 있는 대안 |
| 레시피 | 에이전트 → 변환기 | 답을 규칙으로 표현한 것. 결정적으로 재현되고 원본은 건드리지 않음 |

`audit()`는 네 번째 읽기 전용 신호로, 슬라이드에 입력된 텍스트 중 문서에 없는
것을 알려 줍니다. 레시피로 되살릴 수 없으므로 에이전트는 답하지 말고 보고합니다.

이렇게 나누면 양쪽을 각각 교체할 수 있습니다. 변환기는 에이전트 코드 변경 없이
새 결정 주제를 늘릴 수 있고, 모든 변환기가 같은 형태로 결정을 보고하면 하나의
에이전트가 여러 포맷을 다룰 수 있습니다.

## 결정 지점

```json
{
  "id": "table-header-rows@s3.b2",
  "topic": "table-header-rows",
  "target": "s3.b2",
  "page": 3,
  "question": "The header has merged groups; is the next row part of the header?",
  "reasons": ["grouped-header"],
  "look": "text",
  "impact": "high",
  "options": [
    {"id": "keep", "label": "One header row", "rule": null},
    {"id": "two-rows", "label": "Two header rows",
     "rule": {"target": "s3.b2", "header_rows": 2, "reason": "grouped two-row header"}}
  ],
  "suggested": "two-rows",
  "free_text": null,
  "asset_id": null,
  "evidence": {"header": ["Item", "2024", "2024"], "next_row": ["Item", "H1", "H2"], "header_spans_rows": true}
}
```

| 필드 | 의미 |
| --- | --- |
| `id` | `<topic>@<target>`. 같은 덱·같은 변환기 버전에서 고정 |
| `topic` | 결정의 종류(아래 표) |
| `target` | 옵션 규칙이 적용될 레시피 선택자 |
| `page` | 확인할 슬라이드 |
| `reasons` | 왜 묻는지에 대한 기계 판독용 코드 |
| `look` | 판단에 필요한 것: `text`(슬라이드 Markdown으로 충분), `slide`(렌더링), `image`(그림 자체, `asset_id`) |
| `impact` | `high`: 틀리면 검색용 내용이 망가짐, `low`: 서식 |
| `options` | 고정 id를 가진 답. 첫 번째는 항상 `keep`(규칙 `null`, 변환기 결정 유지) |
| `suggested` | 판단 근거가 없을 때 택할 옵션 |
| `free_text` | 설정된 경우, 자유 텍스트 답이 이 규칙 필드를 채움 |
| `evidence` | 변환기가 사용한 주제별 근거 |

항목을 감싸는 보고서(`--review`, MCP `review_presentation`)에는 `schema_version`과
전체 항목에 대한 주제·look·impact별 `counts`가 있습니다. MCP 도구는 `topics`, `looks`,
`impact`, `pages`로 목록만 좁히고 counts는 그대로 두며, `convert_presentation`도
`pages`를 받으므로 큰 덱에서도 에이전트는 지금 판단할 것만 가져옵니다.

`look`과 `impact`로 에이전트가 비용을 계획할 수 있습니다. `text` 항목은 Markdown만
보고 한 번에 답하고, `slide` 항목의 페이지만 렌더링하고, `image` 항목의 그림만
가져오며, 시간·비용이 부족하면 `low` 항목은 건너뜁니다.

### 주제

| 주제 | 대상 | 사유 | look | impact | 옵션 |
| --- | --- | --- | --- | --- | --- |
| `reading-order` | `slide[N]` | `two-way-cut`, `no-cut`, `overlapping-boxes`, `fragile-gap`, `container-across-content` | slide | high, 파일 저장 순서나 그림 위치만 다르면 low | `keep`, `rows-first`, `columns-allowing-overlap`, `as-stored-in-the-file` (다른 순서만) |
| `table-header-rows` | 블록 (제목 행을 빼고 2행 이상인 모든 표) | `grouped-header`, `header-cell-spans-rows`, `numeric-first-row`, `default-one-row` | text | high, `default-one-row`이면 low | `keep`(1행), `no-header`, `two-rows`, `three-rows` (표에 행이 충분한 것만) |
| `image-description` | 블록, 같은 그림이 여러 번 나오면 `asset[ID]` | `no-alt-text`, `default-picture-name`, `repeated-on-slides`, `tiny-image` | image | high, 장식으로 제안하면 low | `keep`, `decorative`; 자유 텍스트 → `description` |
| `table-caption` | 블록 | `merged-first-row` | text | low | `keep`, `header` |
| `heading` | 블록 | `font-size-only`; `parallel-numbered-lines` (한 슬라이드에 같은 레벨의 번호 제목이 2개 이상) | text, 번호 줄은 slide | low | `keep`, `text` |
| `subheading` | 블록 | `bold-line-introduces-block` | text | low | `keep`, `heading` |
| `table-images` | 표 블록 | `picture-over-table` | slide | low | `keep`, `after-table` |
| `template-text` | `template[KEY]` | `layout-text` / `master-text`, `repeated-on-slides` | slide | low | `keep`, `drop` (3장 이상이면 제안) |
| `duplicate-heading` | 보관된 블록 | `same-text-as-heading` | text | low | `keep`, `restore` |

덱에서 반복되는 그림은 한 번만 묻습니다. evidence의 `blocks`와 `pages`에 모든
위치가 있고, 답은 그 전부에 적용됩니다. 3장 이상의 슬라이드에 나오는 그림
(`repeated-on-slides`)이나 2KB 미만인 그림(`tiny-image`)은 `decorative`를
제안합니다. 파일 경로나 파일 이름뿐인 설명(PowerPoint가 그림의 원본 파일을
저장하는 경우)은 설명이 없는 것으로 봅니다.

읽기 순서 evidence에는 옵션 id별로 그 순서대로 놓인 각 블록의 첫 단어들이 들어
있습니다.

변환기는 표 헤더를 추론하지 않고 항상 1행으로 둡니다. 그래서 모든 표를 묻고,
근거는 제안값만 정합니다(`default-one-row`는 `keep` 제안). 슬라이드 레이아웃이나
마스터가 매 슬라이드에 그리는 텍스트는 도형과 텍스트별로 한 번 묻고, 대상이
`template[KEY]`라서 답 하나가 모든 슬라이드에 적용됩니다.

### 보관된 블록 (set_aside)

일부 자동 규칙은 블록을 추측해서 지우는 대신 읽기 순서에서 빼서 보관합니다.
슬라이드 아래 띠에 손으로 친 쪽번호(`page-number`), 옆 번호 배지에 붙인 제목
(`badge-title`), 같은 슬라이드에서 반복된 제목(`duplicate-heading`), 표 위에 놓여
아래 셀에 들어간 그림(`table-cell-image`)입니다. 블록은 슬라이드의 `set_aside`에
id, 앞 블록(`after`), 받아들인 블록(`into`), 거기에 더한 텍스트(`joined`)와 함께
남습니다. `audit`가 이를 나열하고, `{"target": "<id>", "exclude": false}` 규칙으로
되돌립니다(배지 제목은 제목에서 다시 떨어지고, 그림은 셀에서 나옵니다). 표에
`cell_images: false`를 주면 셀에 들어간 그림을 모두 되돌립니다. Review에는 반복
제목과 셀 속 그림만 나오고, 쪽번호와 배지 제목은 규칙이 좁아 묻지 않지만
되돌릴 수 있습니다.

## 답하기

`recipe_from_answers(items, {항목 id: 옵션 id 또는 자유 텍스트})`가 레시피를
만들고, MCP 도구 `answers_to_recipe`도 같은 일을 합니다. 답하지 않은 항목은
변환기 결정을 유지하거나, `unanswered="suggested"`이면 `suggested`를 따릅니다.
모르는 항목 id나 옵션은 모든 문제를 나열한 하나의 오류로 알려 줍니다.

항목을 정하는 곳은 `decide(items, context=..., answers=..., unanswered=...)` 하나입니다.
답을 먼저 적용하고, 나머지는 `"keep"`, `"suggested"` 또는 함수가 정합니다.
`parse`/`convert`/`convert_many(answers=..., decide=...)`, CLI(`--answers`,
`--decide keep|suggested|ask`), `answers_to_recipe`가 모두 이 함수를 거칩니다.
기본값은 내용을 지우지 않으며, `suggested`는 장식으로 추천된 그림과 3장 이상 반복되는 레이아웃 텍스트를 빼므로 직접
켜야 합니다. 저장된 번들은 적용된 레시피를 `bundle-recipe.json`으로 남기므로 모든
내용 판단이 다시 재생할 수 있는 레시피로 남습니다.

모델 없는 판단 루프가 요청을 만들고 답을 모읍니다. 어떤 함수든 넘길 수 있습니다.

- `describe_images_with(presentation, describe)`: 그림 바이트, alt 텍스트,
  슬라이드 Markdown을 넘기고 설명 또는 "장식"을 받습니다.
- `choose_reading_orders_with(presentation, judge)`: 플래그된 슬라이드마다 한 쪽
  PDF(LibreOffice), 사유, 후보를 넘기고 후보 이름을 받습니다.

`pptx2markdown.snapshot.slide_pdf` / `slide_png`는 다른 판단자를 위해 슬라이드 한 장을
렌더링하고, MCP 도구 `presentation_slides`는 `look: "slide"` 항목의 슬라이드를 호스트
모델에게 보여 주므로 별도 API 키 없이도 답할 수 있습니다.

패키지는 어떤 모델 SDK도 import하지 않습니다(테스트로 강제). Claude든 다른 모델이든
모델을 부르는 에이전트는 별도 프로젝트에 두고 이 루프나 MCP 도구에 연결합니다.

## 버전

`--review` 출력과 MCP 도구 결과의 `schema_version`은 필드의 의미가 바뀌거나
사라질 때 올립니다. 새 주제·사유·옵션·필드는 버전을 유지하므로, 에이전트는 모르는
것을 무시해야 하며 언제든 `suggested`로 물러설 수 있습니다. 레시피는 자체 JSON
Schema(`--recipe-schema`)로 버전이 관리됩니다.
