# 한국어 과학 보고서 키트

주제로 시작해 원고를 작성하는 방법은 [SKILL.md](SKILL.md)를 참고한다. `render.py`는 이미 작성된 JSON을 A4 DOCX로 바꾸는 독립 실행 도구다. 주제를 생성하거나 출처의 정확성을 자동 검증하지 않는다. 인터넷 접속이나 Word 설치 없이 변환할 수 있다(최초 패키지 설치 제외).

## 사용

Python 3.9 이상 환경에서 키트 폴더를 작업 디렉터리로 사용한다.

```sh
python -m pip install -r requirements.txt
python render.py examples/chemistry/manuscript.json examples/chemistry/report.docx
```

[화학 예시 원고](examples/chemistry/manuscript.json)와 [완성 보고서](examples/chemistry/report.docx)를 비교하면 원고와 결과물의 대응을 볼 수 있다. 다른 주제도 `python render.py INPUT.json OUTPUT.docx`로 동일하게 변환한다. 공백이 있는 경로는 따옴표로 감싼다. 출력 폴더는 자동 생성하며 기존 출력 파일은 덮어쓴다. 기존 문서를 보존하려면 다른 파일명을 지정한다.

## 원고 규약

UTF-8 JSON 객체 하나를 입력한다. 아래 표에 없는 키는 허용하지 않는다. 모든 문자열과 배열은 비어 있지 않아야 하며 선택 필드는 값이 없으면 생략한다(`null` 아님).

| 위치 | 필수 필드 | 선택 필드 |
| --- | --- | --- |
| 최상위 | `title` 제목, `summary` 핵심 요약, `sections` 절 객체 배열, `references` 참고문헌 객체 배열 | `subtitle` 부제, `author` 저자, `date` 날짜 표기 문자열 |
| 절 객체 | `heading` 소제목, `paragraphs` 본문 문단 문자열 배열 | `table` 표 객체 한 개 |
| 표 객체 | `caption` 설명, `headers` 열 제목 문자열 배열, `rows` 행 배열 | 없음 |
| 참고문헌 객체 | `label` 출처 표시명, `url` 절대 HTTP(S) 주소 | 없음 |

`rows`의 각 항목은 `headers`와 길이가 같은 문자열 배열이다. 숫자도 `"3.0"`처럼 표기 문자열로 입력한다. 요약·본문·표 안에서 `[1]`은 `references`의 첫 번째 항목, `[2]`는 두 번째 항목으로 연결된다. 여러 출처는 `[1][2]`처럼 쓴다. 링크 문구는 실제 출처 제목과 기관 등으로 독자가 식별할 수 있게 적는다.

## 문서 읽기와 수정

제목, 요약, 번호가 붙은 절, 표, 참고문헌이 원고 순서대로 배치된다. Word의 탐색 창에서 절을 이동하고 참고문헌 또는 인용 번호로 원문을 열 수 있다(Word 설정에 따라 Ctrl+클릭). 바닥글의 쪽 번호는 문서 편집기의 `PAGE` 필드다. 미리보기에서 보이지 않으면 Word 또는 LibreOffice의 인쇄 레이아웃으로 연다. 기본 글꼴은 맑은 고딕이므로 설치되지 않은 환경에서는 편집기가 대체 글꼴을 쓸 수 있다. 수정할 때는 JSON을 편집한 뒤 같은 명령을 다시 실행한다.
