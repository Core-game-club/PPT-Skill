# 도구 탐지

skill은 외부 라이브러리를 고정하거나 설치 스크립트를 두지 않는다. 작업 환경에 이미 있는 도구를 탐지해 쓰고, 탐지는 작업당 한 번, 명령 한 줄로 끝낸다.

```bash
python3 -c "import pptx; print('python-pptx', pptx.__version__)"; which soffice libreoffice pdftoppm; fc-list | grep -ci nanum
```

| 기능 | 1순위 | 2순위 | 모두 없을 때 |
|---|---|---|---|
| 틀 생성 (build_frame.py) | python3 표준 라이브러리 | 없음 (항상 가능) | python3가 없으면 작업 불가를 알림 |
| 시각 블록 추가 | python-pptx | `pip install python-pptx` (환경이 막으면 `--break-system-packages`) 한 번 시도 | 시각 블록 없이 틀만 전달하고 빠진 블록 목록을 보고 |
| 검사 (qa_check.py) | python3 표준 라이브러리 | 없음 | 없음 |
| 렌더링 검토 | soffice + pdftoppm (`qa_check.py --render`) | soffice만 있으면 PDF 페이지를 읽음 | 렌더링 검토를 생략했다고 보고하고 PowerPoint에서 확인하도록 안내 |
| 글꼴 | 나눔스퀘어 설치됨 | 미설치: 렌더링은 대체 글꼴, 줄바꿈·넘침은 참고용 | 같음 |

설치 시도는 한 번만 한다. 설치가 네트워크 제한으로 실패하면 같은 설치를 다른 명령으로 반복하지 않고 다음 순위로 넘어간다. pptxgenjs, Node, matplotlib, Mermaid, 이미지 생성 API는 쓰지 않는다. 차트와 도식을 native 객체로 만들기 때문에 필요하지 않다.
