---
name: design-system-skill
description: 홍길동 발표 디자인 시스템으로 편집 가능한 PowerPoint(.pptx) 덱을 계획, 생성, 검사한다. 수업 발표, 구현 실습, 논문 리뷰, 공모전 발표 슬라이드, PPT, presentation, slide deck을 만들거나 고칠 때 사용한다. 표지(제목 + 목차)와 THANK YOU 마무리, 슬라이드 마스터, 텍스트 배치는 고정 스크립트가 만들고, 차트·도식은 native 객체로 만든다.
---

# 발표 디자인 시스템 skill

고정 요소는 스크립트가, 판단은 모델이 맡는다. scripts/build_frame.py가 master, 레이아웃, 표지, 본문 텍스트 배치, 쪽번호, 마무리를 tokens/tokens.json 값으로 만든다. 모델은 내용, 배치 원형 선택, 시각 블록(표, native 차트, native 도형, 코드, 외부 그림)을 맡는다. scripts/qa_check.py가 계산 가능한 규칙을 검사하고 실패 항목만 출력한다. 스크립트 내용을 읽을 필요는 없다. 사용법은 이 문서에 있고, 실행 결과만 읽는다.

모든 명령은 이 skill 폴더를 기준으로 실행하고, 덱 파일은 절대 경로로 다룬다. 출력 형식은 PPTX 하나이다.

## 고정 규칙

| 항목 | 규칙 |
|---|---|
| 첫 장 | 표지: 장 번호, 제목, 목차, 날짜, 이름, 소속. 이미지와 로고를 넣지 않는다 |
| 마지막 장 | THANK / YOU 마무리 |
| 본문 | 사용자가 정한 목표 장수 N. 쪽번호 "n / N"은 본문만 센다 |
| 목차 슬라이드 | 사용자가 지시할 때만 `toc_slide`로 만든다. 장수가 많아도 임의로 추가하지 않는다 |
| 그림 파일 | 외부 이미지에만 쓰고 이름을 `ext:<출처>`로 둔다. 차트와 도식은 native 객체 |
| 띠, 패널, 사이드바 배경 | 레이아웃에 있으므로 슬라이드 위에 그리지 않는다 |

## 1단계: 사전 질문

계획보다 먼저, 요청에 답이 없는 항목만 한 번에 묻는다. 질문 도구(AskUserQuestion)가 있으면 그것으로 묻고, 이미 답한 항목은 다시 묻지 않는다.

| 질문 | 결정되는 것 |
|---|---|
| 테마: purple, brown, crimson, tan, navy, autumn 중 선택 또는 원하는 색 | band, accent (DESIGN.md 테마 선택) |
| 발표 유형: 개념 설명, 구현 실습, 논문 리뷰, 공모전 | 덱 구성 순서, 기본 배치 원형, 공모전형 레이아웃 |
| 본문 장수 N | 덱 길이 (기본 20장 이내) |
| 발표 목적과 장소 | 글 스타일, 로고 사용 여부 |
| 원천 자료: 교재 장, 논문 파일, 코드, 데이터 | 수치, 표, 외부 그림 |
| 로고: 넣을지, 흰색 단색 원본 파일 | 본문 하단 띠 왼쪽(x 18) 또는 공모전형 사이드바 하단. 표지는 제외 |

사용자가 질문에 답하지 않고 진행을 원하면 purple, 요청 내용으로 판단한 발표 유형, N = 20 이하, 로고 없음으로 가정하고 계획 첫 줄에 그 가정을 적는다.

## 2단계: 계획

사용자가 제작을 명시적으로 지시하기 전("만들어", "제작해", "pptx로 뽑아")에는 pptx를 만들지 않고 계획만 보여준다. 계획을 고치라는 요청에는 계획을 고쳐 다시 보여준다.

| 계획 항목 | 내용 |
|---|---|
| 발표 유형과 테마 | 사전 질문의 답과 판단 근거 |
| 분량 | 본문 장수 N |
| 표지 목차 | 5개 이하로 묶은 항목과 항목별 슬라이드 번호. 절 제목 번호는 목차 번호를 따름 |
| 덱 구성 | 절 제목과 소제목 흐름 (references/structure.md의 유형별 순서) |
| 글 스타일 | references/style.md에서 고른 원칙 번호와 이유 |
| 슬라이드 계획 | 장마다 소제목, 배치 원형(R1 ~ R7), 핵심 수치와 기준선, 시각 블록(표, 차트, 도식, 코드, 외부 그림, manim 영상) |
| 원천 자료 목록 | 논문이면 원문의 모든 그림·표 번호와 실을 슬라이드 번호 |
| 미확인 사항 | 자료가 없어 비워 둘 수치, 받아야 할 파일 |

글은 references/writing.md와 references/prohibitions.md를 따른다. 문장을 쓰기 전에 두 문서를 읽는다.

## 3단계: 도구 탐지

references/environment.md의 명령 한 줄로 python-pptx, soffice, pdftoppm, 나눔스퀘어를 확인한다. 결과에 따라 쓸 경로를 정하고, 없는 도구는 대체 경로로 넘어간다.

## 4단계: 틀 생성

계획을 deck.json으로 옮긴다. 형식은 schemas/deck.schema.json, 예시는 examples/deck.json이다.

| 필드 | 내용 |
|---|---|
| `theme`, `target_body_slides` | 테마 id, 본문 장수 N |
| `cover` | chapter, title, toc[], date, name, lab |
| `toc_slide` | 지시가 있을 때만: [[절 번호, 절 이름, 주요 내용, 쪽 범위], ...] |
| `slides[]` | 본문 한 장마다 하나. `layout` content 또는 contest |
| `archetype` | R1 ~ R7 (references/layout.md) |
| `section` | 절 제목 "n. 개념 이름" |
| `blocks[]` | `subheading`(❖ 없이), `paragraphs`[{text, level 1 ~ 3, start_at}], `reserve_h`(이 블록 아래 시각 블록 높이, R5), `width`(R4 본문 폭 494 ~ 645) |
| 강조 | 문장 안 `[[구절]]` → accent 글자색 |
| `footnotes`, `ref` | 각주 목록, 출처 한 줄 |
| contest 전용 | `menu`, `current`, `title`, `logo_text` |

```bash
python3 scripts/build_frame.py /abs/deck.json --out /abs/frame.pptx --report /abs/frame_report.json
```

출력의 `warnings`가 비어 있어야 다음 단계로 간다. 넘침 경고가 나오면 문장을 압축하거나 슬라이드를 나눠 deck.json을 고치고 다시 실행한다. 글자 크기를 줄여 해결하지 않는다. 장마다 출력되는 visual area가 시각 블록을 둘 영역이다.

## 5단계: 시각 블록 추가

python-pptx로 frame.pptx를 열어 visual area 안에 시각 블록만 추가하고 다른 이름으로 저장한다. 틀의 `ds:` 개체는 옮기거나 고치지 않는다. 텍스트를 바꿔야 하면 deck.json을 고쳐 4단계부터 다시 한다.

| 블록 | 기준 문서 |
|---|---|
| 표 | references/components/DataTable.md |
| 차트 | references/components/ChartStyle.md, Legend.md |
| 도식, 블록도 | references/shapes.md, references/components/BlockDiagram.md |
| 코드와 출력 | references/components/CodeBlock.md |
| 외부 그림과 캡션 | references/components/FigureCaption.md |
| 수식 | references/elements.md 수식 |

구현 방법(한글 글꼴 설정, 여백 0, 그림자 제거, 화살촉, 차트 글자 크기, 개체 이름 접두어)은 references/shapes.md의 python-pptx 구현 메모에 있다. 필요한 블록의 문서만 읽는다.

## 6단계: 검사와 렌더링 검토

```bash
python3 scripts/qa_check.py /abs/deck.pptx --render /abs/render
```

qa_check는 경계(x 942, 하단 띠 511.2), 블록 겹침, 블록 간격 20, 최소 글자 크기, 굵기, 본문 크기 단일성, 대비 4.5:1, 강조 문단 35%, 표지 그림, 외부 표시 없는 그림, 금지 표현, 마침표, 잔여 문구, 차트 글자 크기·제목·3D, 전환·애니메이션·하이퍼링크·노트를 검사한다. 실패 항목이 0이 될 때까지 deck.json 또는 시각 블록 코드를 고쳐 다시 만든다.

그다음 render 폴더의 slide-N.png를 직접 보고 references/qa.md의 렌더링 검사 중 계산할 수 없는 항목(초점, 빈 영역 불균형, 정렬, 선의 글자 관통, 그림 안 라벨 판독)을 확인한다. 렌더링 PNG는 검토용이며 덱에 넣지 않는다. 나눔스퀘어가 없는 환경의 줄바꿈과 넘침은 참고용이다. 수정과 재검사를 최소 한 번 거친 뒤 완료로 판정하고, 수치는 references/qa.md 사실 검증의 점검표로 원문과 대조한다.

## 7단계: 보고

결과 pptx를 전달하고 계획과 달라진 점, 비워 둔 수치, 생략한 검사(도구가 없어 못 한 렌더링 등)를 보고한다.

## 문서 색인

| 문서 | 읽는 시점 |
|---|---|
| DESIGN.md | 테마, 공통 규칙, 덱 구조 확인 |
| references/writing.md, prohibitions.md | 문장 작성 전 |
| references/structure.md | 계획의 덱 구성 |
| references/layout.md | 배치 원형 선택 |
| references/elements.md | 표·그림·차트·코드·수식 규칙 |
| references/shapes.md | 도식과 python-pptx 구현 |
| references/qa.md | 검증 기준과 렌더링 검사 |
| references/style.md | 글 스타일 원칙 선택 (선택) |
| references/environment.md | 도구 탐지 |
| references/reserved.md | 미정 항목 |
| references/components/*.md | 해당 블록을 만들 때 |
