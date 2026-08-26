# hwp-text-tools

한글(.hwp)과 Word(.docx) 문서에서 본문을 추출하고, 한글 문서에 일괄 치환을 적용하는 스크립트 모음.

긴 한글 서식 문서(신청서, 계획서, 보고서)를 다른 문서와 대조하고 수정 사항을 반영할 때 쓰려고 만들었다. 추출은 한컴오피스 없이 되고, 치환은 한컴오피스 COM을 통해 이루어져 서식·표·필드가 그대로 보존된다.

## 구성

| 파일 | 하는 일 | 한컴오피스 |
|---|---|---|
| `hwp_text.py` | .hwp → 텍스트 | 필요 없음 |
| `docx_text.py` | .docx → 텍스트 (본문 + 표) | 필요 없음 |
| `hwp_replace.ps1` | .hwp 일괄 치환 / 문단 교체 | 필요 |

## 설치

```bash
pip install olefile python-docx
```

`hwp_replace.ps1`은 Windows + 한컴오피스가 설치된 환경에서만 동작한다.

## 사용법

### 텍스트 추출

```bash
python hwp_text.py 문서.hwp -o 문서.txt
python docx_text.py 원고.docx -o 원고.txt
```

두 문서를 텍스트로 뽑아 놓으면 `diff`나 grep으로 바로 대조할 수 있다.

```bash
python hwp_text.py 계획서.hwp --no-section-header -o a.txt
python docx_text.py 원고.docx --no-tables -o b.txt
diff a.txt b.txt
```

### 일괄 치환

규칙을 JSON에 적고 스크립트에 넘긴다. `examples/rules.example.json` 참고.

```powershell
.\hwp_replace.ps1 -Config .\rules.json -Log .\run.log
```

원본은 건드리지 않는다. `source`를 `target`으로 복사한 뒤 사본에만 적용한다.

**`rules`** — 문서 전체에 적용되는 찾기/바꾸기. `[태그, 찾을 문자열, 바꿀 문자열]` 형태이고 태그는 로그에만 쓰인다.

**`walks`** — 제목을 기준으로 특정 문단 전체를 교체한다. `anchor`로 제목을 찾고 `skip`만큼 아래 문단으로 내려가 내용을 갈아끼운다. 같은 제목이 목차에도 있으면 `occurrence: 2`를 줘서 본문 쪽을 잡는다.

작업 후에는 추출기로 다시 뽑아 검증하는 걸 권한다.

```bash
python hwp_text.py 문서_수정본.hwp -o after.txt
grep -c "옛 표현" after.txt   # 0이어야 한다
```

## 알아둘 것

**en dash를 하이픈과 구별해야 한다.** `2007–2009`(U+2013)와 `2007-2009`(U+002D)는 다른 문자다. 한글 찾기는 이 둘을 구분하므로 규칙에 정확한 문자를 넣어야 한다. 더 성가신 건 한컴 COM의 `GetTextFile`이 en dash를 하이픈으로 정규화해서 돌려준다는 점이다. 치환 전에 이 결과로 히트 수를 세어 걸러내면 en dash가 든 규칙이 "없음"으로 잡혀 통째로 건너뛰어진다. 그래서 이 스크립트는 사전 검사 없이 모든 규칙을 실행한다.

**바꿀 문자열 안에 찾을 문자열이 들어가면 안 된다.** 문장 끝에 뭔가 덧붙이려고 `A` → `A + 추가문장` 식으로 쓰면 치환 결과가 다시 매칭되어 여러 번 붙는다. 찾을 문자열이 소비되도록 규칙을 다시 쓰면 된다. 스크립트가 이런 규칙을 감지해 건너뛰고 로그에 `SKIPPED`로 남긴다.

**PowerShell 5.1은 .ps1을 시스템 ANSI 코드페이지로 읽는다.** UTF-8로 저장한 스크립트에 한글 문자열을 직접 넣으면 실행 전에 깨져 파싱 오류가 난다. 그래서 한글은 전부 JSON에 두고, JSON은 `-Encoding UTF8`로 읽는다. 스크립트 본문은 ASCII만 쓴다.

**목차 항목이 본문보다 먼저 잡힌다.** 문서에 목차가 있으면 같은 제목이 두 번 나온다. `occurrence`를 지정하지 않으면 목차 쪽을 고쳐 목차가 깨진다.

**문단 교체 후 커서 위치는 신뢰할 수 없다.** `walks`를 여러 개 쓸 때는 각각 `MoveDocBegin`부터 다시 앵커를 찾는다. 앞선 교체가 끝난 지점에서 이어서 내려가는 방식은 문단을 한 칸씩 어긋나게 잡는다.

**표 셀 편집과 문단 신설은 지원하지 않는다.** 둘 다 한글에서 직접 하는 편이 빠르다.

## 라이선스

MIT
