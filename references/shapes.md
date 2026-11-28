# native 도형과 시각 블록 구현

## 원칙

직접 만드는 시각 요소는 PowerPoint native 객체로 만든다. 도식은 도형과 connector, 차트는 native 차트, 표는 native 표, 수식은 OMML이다. 그림 파일(PNG, JPG)은 외부 이미지에만 쓰고 개체 이름을 `ext:<출처>`로 둔다. 표지에는 어떤 그림도 넣지 않는다. native 객체는 사용자가 PowerPoint에서 바로 고칠 수 있고 테마 색이 그대로 유지되기 때문이다.

## 도형 어휘

| 용도 | 도형 | 규칙 |
|---|---|---|
| 블록, 단계, 모듈 | RECTANGLE | 모서리 없음, 그림자 없음, 테두리 1pt `fig-line` 또는 없음 |
| 연결 | connector STRAIGHT 또는 ELBOW | 직교 꺾은선만, 끝에 triangle 화살촉, 1pt 검정. 곡선 화살표와 색 화살표 금지 |
| 합산 ⊕, 번호 마커 | OVAL | 번호 마커 지름 17, x 23.2, 11pt (references/components/CodeBlock.md) |
| 경로 영역 | RECTANGLE + 점선 테두리 | `fig-region-a`, `fig-region-b` 채움, 회색 점선 |
| 현재 위치 포인터 | 삼각형 | 공모전형 사이드바에서만 (build_frame.py가 그림) |

장식 도형, 장식 아이콘, 카드 격자, 좌측 색 강조선은 references/prohibitions.md에서 금지한다. 아이콘이 필요하다고 판단되면 그 정보를 본문 텍스트로 쓴다.

## 배치

시각 블록은 build_frame.py가 보고한 visual area 안에 둔다. 도식은 열 간격이 같은 격자로 배치하고, 한 도식의 노드는 12개 이하로 한다. 12개를 넘으면 도식을 두 장으로 나누거나 하위 단계를 한 블록으로 묶는다.

| 항목 | 값 |
|---|---|
| 블록 높이 | 라벨 1줄 40 ~ 50, 2줄 60 ~ 70 |
| 블록 간 가로 간격 | 블록 폭의 25 ~ 50% (`gap-panel-max` 50% 이하) |
| 라벨 | 블록도는 `figure-label` Times New Roman 10pt (9pt 이상), 일반 흐름도는 `body` 14pt. 가운데 정렬 |
| 차원 표기 | 블록 오른쪽 아래, `fig-frame` 기울임 |
| 캡션 | 도식 묶음 아래 6.4, 묶음 중심에 가운데, 폭 249, `caption` 10pt |

## python-pptx 구현 메모

python-pptx의 `font.name`은 latin 글꼴만 바꾸므로 한글이 대체 글꼴로 바뀐다. 아래처럼 ea, cs도 함께 설정한다.

```python
from pptx.oxml.ns import qn

def set_font(run, face, size_pt, hex_color="000000"):
    run.font.size = Pt(size_pt)
    run.font.bold = False
    run.font.color.rgb = RGBColor.from_string(hex_color)
    run.font.name = face
    rpr = run._r.get_or_add_rPr()
    for tag in ("a:ea", "a:cs"):
        el = rpr.find(qn(tag))
        if el is None:
            el = rpr.makeelement(qn(tag), {})
            rpr.append(el)
        el.set("typeface", face)
```

| 대상 | 처리 |
|---|---|
| 텍스트 상자 | `word_wrap = True`, 상하좌우 여백 0 (기준 좌표가 여백 0 기준) |
| 도형 채움과 선 | `fill.solid()` 또는 `fill.background()`, 선은 `line.fill.background()`로 명시. 테마 기본 선에 기대지 않는다 |
| 그림자 | `shape.shadow.inherit = False` |
| 화살촉 | `line._get_or_add_ln()`에 `<a:tailEnd type="triangle"/>` 추가 |
| 차트 글자 | `chart.font.size = Pt(10)`, `chart.font.name = "나눔스퀘어 Light"`. python-pptx 기본값 18pt는 qa_check에서 실패 |
| 차트 제목 | `chart.has_title = False`, 제목은 아래 caption으로 |
| 차트 색 | 단일 시리즈 비교는 점마다 `chart-focus`(accent)와 `chart-neutral-light`, 다중 시리즈는 `chart-1` ~ `chart-4` 순서 |
| 표 | `add_table` 후 머리행 `table-head`, 초점 열·행 `band-tint`, 셀 가운데 정렬, 셀 여백 좌우 7.2 상하 3.6. 바깥 좌우 세로선 제거 |
| 외부 그림 | `add_picture` 후 `shape.name = "ext:<출처>"`, 원본 비율 유지 |
| 개체 이름 | 추가하는 개체는 용도 접두어를 붙인다: `table-`, `chart-`, `code-`, `fig-`, `caption-`, `ext:`. `ds:` 접두어는 build_frame.py 전용 |

캡션 상자 이름은 `caption-`으로 시작해야 qa_check의 간격 검사에서 그림 바로 아래 6.4 간격이 예외로 처리된다.
