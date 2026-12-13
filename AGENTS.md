# 사군자 티오방 스코어 대시보드 — AI Agent 작업 가이드

> 이 파일은 Claude Code와 OpenAI Codex가 함께 읽는 작업 지침이다(`CLAUDE.md`는 이 파일을 불러오기만 함).
> 설치·실행은 [README.md](README.md), 현재 진행 상황·남은 일은 [HANDOFF.md](HANDOFF.md).
> 전담 역할 "티오" 지침: `.claude/agents/tio.md` (Codex에서는 `$tio` 스킬로 불러옴).

## 프로젝트 개요

사군자 골프 모임의 대회 스코어와 티어를 관리하는 대시보드.
- **Google Sheets** (`SPREADSHEET_ID = 16Ay7f7lhccjdfKhb-Fe1U6DVicAVq0dqS3kEzusgXg4`) 가 데이터 원본
- **server.py** 가 Sheets에서 실시간 CSV를 읽어 `/api/data` 로 제공
- **dashboard.html** 이 프론트엔드 (정적 파일)
- **Render** 에 배포 (git push → 자동 배포)

---

## 매달 대회 후 작업 순서

### 0단계 — 시작 전 체크리스트 (2026-09-12 6차 반영 때 겪은 오류 재발 방지)

1. **git 상태부터**: `git status` + `git pull`. 미커밋 변경이 있으면 내용을 보고 커밋하거나 되돌린 뒤 시작한다. (7/30에 이 파일이 일반 템플릿으로 덮인 채 방치돼 pull이 꼬일 뻔했음)
2. **회차 열 확인**: 아래 '대회 히스토리' 표에서 다음 빈 회차를 확인한다. **대회 없는 재배분도 회차 열 하나를 소비**한다(예: 8/4 재배분 = 9회). `update_scores.py`는 이미 채워진 회차 열에 다른 날짜로 쓰려 하면 스스로 중단한다.
3. **열 번호 하드코딩 금지**: 대회 열이 삽입되면 누적평균·기준스코어·현재 티어 등 통계 열이 매번 한 칸씩 밀린다. 모든 스크립트는 헤더 2행에서 **이름으로** 열을 찾는다(`tier_calc.py`·`audit_scores.py`가 그렇게 돼 있음). 새 스크립트도 같은 방식으로만 작성한다.
4. **검증 순서 고정**: 스코어 입력 → `tier_calc.py` 변동 확인 → TIER_MAP 교체 → 2차 실행 → `tier_calc.py` 변동 0 → `audit_scores.py` 불일치 0 → 대시보드 '최근 대회 티어 변동' 패널과 공지안 대조. 이 순서를 다 마친 뒤에만 공지안을 낸다.
5. **공지안에는 대시보드 링크 포함**: https://to-score.onrender.com (시트를 실시간으로 읽으므로 코드 push 없이도 반영됨).

### 1단계 — 스코어 이미지 확인

대회 종료 후 사용자가 `캡쳐/YYMMDD/` 폴더에 이미지를 넣어준다.  
예: `캡쳐/260612/KakaoTalk_20260612_133934177.jpg`

이미지에서 읽어야 할 것: **스트로크(타수) 점수** (신페리오 점수 아님, 핸디 미적용 실타수)

- 대회 결과 이미지에 "스트로크" 컬럼이 따로 표시된다
- 이미지 하단에 전체 순위가 없으면 두 장에 걸쳐 있을 수 있다
- **비회원/게스트 제외**: TIER_MAP에 없고 모임 정식 멤버가 아닌 사람은 스코어에서 뺀다 (예: 최지훈 같은 경우)
- 이미지가 흐려서 못 읽겠으면 사용자에게 텍스트로 요청한다

### 2단계 — update_scores.py 수정

`update_scores.py` 상단 변수 4곳을 수정한다.

#### 2-1. 스코어 딕셔너리 교체

변수 이름도 대회에 맞게 변경 (예: `JUN_2026_SCORES`, `JUL_2026_SCORES`).  
주석에 대회 날짜와 참가 인원 수 기재.

```python
# 26년 7월 XX일 대회 스코어 (N명)
JUL_2026_SCORES = {
    "이름": 타수,
    ...
}
```

딕셔너리 참조 부분(2곳)도 함께 수정:
- `if name in JUL_2026_SCORES:` (score_updates)
- `score_missing = [n for n in JUL_2026_SCORES ...]`

#### 2-2. 이벤트 메타 변수

```python
EVENT_COL_NAME = "26' 5차 대회"   # 대회 회차 증가
EVENT_DATE     = "7/XX/2026"      # 실제 날짜
TIER_ROUND_COL = "8회"            # 7회 다음
TIER_ROUND_DATE = "7/XX/2026"
```

**회차 규칙**: 대회 회차(N차)와 티어 히스토리 회차(N회)는 별개.  
현재 기준: 7차 대회 = 11회 티어 기록(9회는 8/4 탈퇴자 정리 재배분, 대회 없음). 다음 대회는 `TIER_ROUND_COL = "12회"`.

#### 2-3. TIER_MAP 업데이트 (아래 3단계 참고)

---

### 3단계 — 티어 자동 조정 (기준스코어 절대배분 — `tier_calc.py`가 구현)

> 예전 문서에 있던 "대회 참가자끼리 상대비교" 방식은 **폐기됨**. 사용자 확정 규칙은 아래이며, 코드는 `tier_calc.py`가 정답이다.

- **규칙 A (최우선) — T0 고정**: `config.py`의 `PRO_PLAYERS`는 무조건 T0. T0으로 고정하고 싶은 비PRO도 여기에 추가해 관리.
- **규칙 B — 기준스코어** = 누적평균×0.5 + 26년평균×0.5. 시트 `기준스코어` 열을 직접 읽는다(update_scores.py 실행 후 자동 갱신). 26년평균이 없으면 누적평균만. 기준스코어 없는 멤버는 현 티어 유지.
- **규칙 C — 동점자**: 티어 경계에 걸린 동점자는 전원 상위 티어.
- **규칙 D — 인원 배분**: T1~T5 각 7명(35명 기준). R = N − 35 만큼 T5부터 ±1씩 조정. 규칙 C로 생긴 초과 인원은 아래 티어가 흡수.
- **규칙 E — 신규 멤버**: 기준스코어가 생기기 전까지 티어 미배정(TIER_MAP에 넣지 않음).
- **규칙 F — 탈퇴 멤버**: `config.RETIRED_PLAYERS`에 넣으면 시트 행·과거 스코어는 둔 채 계산·랭킹에서만 빠짐.
- 이동 단계 제한 없음(T5→T3 가능). 대회 미참가자도 기준스코어가 바뀌면 재배정.

```powershell
python tier_calc.py            # 계산 + 현재 티어와 비교만 (쓰기 없음)
python tier_calc.py --emit     # update_scores.py에 붙일 TIER_MAP 블록 출력
python tier_calc.py --write    # 시트 '현재 티어' 열만 갱신
```
확신이 없으면 사용자에게 변동안을 보여주고 확인받은 뒤 반영한다.

---

### 4단계 — 스크립트 실행

```powershell
python update_scores.py
```

정상 출력 확인:
- `[OK] 스코어 입력: N명` — 참가자 수와 일치하는지 확인
- `[OK] 티어 업데이트: 41명` — 전체 멤버 티어 갱신
- `[!!] 스코어 미입력` — 이름 불일치 시 출력. 시트 이름과 다르면 수정

---

### 5단계 — 커밋 & Render 배포

```powershell
git add update_scores.py
git commit -m "feat: 26' N차 대회(M/DD) 스코어 및 티어 업데이트

상승: 이름(T2→T1), ...
하락: 이름(T1→T2), ..."

git push origin main
```

push 하면 Render 자동 배포. 대시보드는 서버가 Sheets 데이터를 실시간으로 읽으므로 별도 빌드 불필요.

---

## 모바일에서 끝까지 진행하기 (claude.ai/code 클라우드 세션)

클라우드 세션은 **git에 있는 파일만** 받는다. 구글 시트 키 파일은 gitignore라 없으므로, 아래 1회 설정 없이는
시트에 쓰는 스크립트(update_scores.py / tier_calc.py / audit_scores.py)가 `[ERR] 구글 시트 키를 찾을 수 없습니다`로 멈춘다.

**1회 설정 (2026-09-13 완료 — 클라우드 환경 이름 `TO-Score`)**
1. claude.ai/code → 메시지 입력창 위의 구름 아이콘(환경 이름) 클릭 → 환경 추가 또는 기존 환경 톱니바퀴
2. 환경 변수 칸은 `.env` 형식(한 줄에 `KEY=value` 하나). JSON 원문은 따옴표 때문에 값이 잘린다(2026-09-13 테스트: 73자만 주입됨).
   그래서 **base64 한 줄**로 넣는다. PC PowerShell, 저장소 루트에서:
   ```powershell
   "GOOGLE_SA_JSON_B64=" + [Convert]::ToBase64String([IO.File]::ReadAllBytes("kinetic-horizon-492311-s5-55bd3f137a39.json")) | Set-Clipboard
   ```
   클립보드의 `GOOGLE_SA_JSON_B64=...`(영숫자와 `+/=`만, 약 3,000자) 한 줄을 환경 변수 칸에 붙여넣는다. 기존 `GOOGLE_SA_JSON=` 줄은 지운다.
3. 네트워크 액세스는 기본 **신뢰됨(Trusted)** 유지 — 허용 목록에 `*.googleapis.com`이 있어 시트 API가 된다.
4. 저장. `sheets_auth.py`가 `GOOGLE_SA_JSON_B64` → `GOOGLE_SA_JSON` → `GOOGLE_SA_JSON_FILE` → 로컬 키 파일 순으로 읽는다. 모바일에서 새 세션을 만들 때 환경을 `TO-Score`로 고른다.
5. 새 세션에서 확인: `python -c "import os;print(len(os.environ.get('GOOGLE_SA_JSON_B64','')))"` → 3,000 안팎이면 정상, 0이면 미주입(환경 잘못 고름 또는 저장 안 됨).

**세션 시작 시 (에이전트가 자동으로)**
```
python3 -m pip install -r requirements.txt   # `pip`이 다른 파이썬을 가리킬 수 있어 -m 형태로
git pull
```
그다음 0단계 체크리스트 → 워크플로우 그대로. 저장소 `.claude/agents/tio.md`가 같이 커밋돼 있어 "티오야 스코어 업데이트하자"로 부를 수 있다.

**스코어 업데이트**: 스코어카드 사진을 채팅에 첨부 → 세션이 알려주는 첨부 경로의 파일을 `캡쳐/YYMMDD/`로 복사 → 1~4단계 → `git push` (Render 자동 배포. 시트 값은 push 없이도 대시보드에 즉시 반영).

**회비 정산**: 카카오뱅크 거래내역 xlsx를 첨부 → `python finance/src/apply_bank.py <첨부경로> --pw <비밀번호>` → 검증 후 `--apply` → 커밋·push.
비밀번호는 명령줄에 들어가므로 세션 기록에 남는다. 통장 파일 자체는 커밋하지 않는다(finance/in, out은 ignore).

**클라우드 세션 제약 (2026-09-12 확인)**
- `docs.google.com`은 차단 → `server.py` 로컬 실행·CSV 내보내기 읽기는 불가. `sheets.googleapis.com`·`oauth2.googleapis.com`은 허용 → gspread 기반 스크립트(update_scores/tier_calc/audit_scores)는 정상.
- 컨테이너 기본 `cryptography`가 `_cffi_backend` 없이 깨져 있어 google-auth import가 실패 → requirements.txt의 `cffi`가 해결. 반드시 `pip install -r requirements.txt` 먼저.
- 환경변수(secret)는 세션 컨테이너 시작 시 주입되므로, 설정 후엔 **새 세션**을 열어야 반영된다. 확인: `python -c "import os;print(len(os.environ.get('GOOGLE_SA_JSON_B64','')))"`

**막히면**: 키 오류면 1회 설정 미완료. 첨부가 안 되면 PC에서 `캡쳐/`에 넣고 push한 뒤 모바일에서 pull.

## 파일 구조

```
TO-Score/
├── AGENTS.md              # 이 파일 (AI agent 가이드, Claude·Codex 공용)
├── CLAUDE.md              # AGENTS.md를 불러오는 연결 파일
├── README.md / HANDOFF.md # 설치·실행법 / 현재 상황·다음 작업
├── .env.example           # 필요한 환경변수 목록 (값은 비움)
├── tier_calc.py           # 기준스코어 기반 티어 계산
├── audit_scores.py        # 시트 값 검산
├── sheets_auth.py         # 구글 키 읽기 (환경변수 → 로컬 키 파일 순)
├── finance/               # 티오 회비 대시보드 (별도 Render 서비스)
├── .claude/agents/tio.md  # 전담 역할 "티오" 지침
├── .agents/skills/tio/    # Codex용 연결 스킬 (tio.md를 읽게 함)
├── update_scores.py       # 매달 수정 & 실행하는 메인 스크립트
├── config.py              # PRO_PLAYERS 목록 (변경 시 여기만 수정)
├── server.py              # 대시보드 서버 (Render에서 실행)
├── dashboard.html         # 대시보드 프론트엔드
├── render.yaml            # Render 배포 설정
├── kinetic-horizon-492311-s5-55bd3f137a39.json  # Google Sheets 서비스 계정 키 (로컬 PC에만 있음, 커밋 금지)
└── 캡쳐/
    └── YYMMDD/            # 대회 날짜별 스코어카드 이미지
```

---

## OpenAI Codex (Cloud) 에서 작업할 때

- 환경 설정·비밀값 등록 방법은 README.md 'Codex Cloud' 절. 핵심: 환경변수 `GOOGLE_SA_JSON_B64` 등록, 셋업 스크립트에서 `pip install -r requirements.txt -r finance/requirements.txt`, 에이전트 인터넷 접근에 `sheets.googleapis.com`·`oauth2.googleapis.com` 허용.
- Codex Cloud는 작업 결과를 **PR로** 낸다. `main`에 머지돼야 Render가 배포한다(직접 push 아님).
- 위 '모바일에서 끝까지 진행하기'의 Claude 클라우드 설명은 Codex Cloud에도 같은 원리로 적용된다(키 파일은 저장소에 없음 → 환경변수로 주입).

## 현재 티어 현황 (4차 대회 6/12/2026 기준 — 오래된 표. 최신은 시트·대시보드 확인)

| 티어 | 인원 | 멤버 |
|------|------|------|
| T0 | 8명 | 김산★, 이형석★, 이현우★, 윤석원★, 임승언★, 오지호, 나한영, 홍경택 |
| T1 | 11명 | 김수민, 이정승, 박계홍, 박병우, 이은광, 박세환, 신태범, 노용현, 김대우, 최창환, 김성환 |
| T2 | 13명 | 이민재, 권기표, 권한해, 윤준원, 류성준, 윤현호, 황인호, 손원우, 고영승, 임익준, 강현수, 조현민, 김성환(92) |
| T3 | 11명 | 최성호, 이준범, 황호연, 박준상, 한상윤, 최정훈, 손정모, 이건희, 백근호, 박헌우, 조성태 |
| T4 | 11명 | 김현섭, 김지수, 최원재, 박상용, 김서래, 박문석, 최창규, 노민일, 이호준, 강충현, 김준기 |
| T5 | 10명 | 신재민, 옥지엽, 서정권, 김진호, 강승원, 이종화, 박승현, 강명신, 주홍석, 이도영 |

★ = PRO (항상 T0 고정)

---

## 대회 히스토리

| 대회 | 날짜 | 티어 회차 |
|------|------|-----------|
| 26' 1차 대회 | — | 4회 |
| 26' 2차 대회 | 4/26/2026 | 5회 |
| 26' 3차 대회 | 5/17/2026 | 6회 |
| 26' 4차 대회 | 6/12/2026 | 7회 |
| 26' 5차 대회 | 7/19/2026 | 8회 |
| (재배분, 대회 없음) | 8/4/2026 탈퇴 5명 제외 | 9회 (날짜 칸 비움) |
| 26' 6차 대회 | 9/11/2026 | 10회 |
| 26' 7차 대회 | 10/18/2026 (포웰CC 안성) | 11회 |
| **26' 8차 대회** | **다음 대회** | **12회** |

---

## 신규 멤버 추가 시

1. `TIER_MAP`에 이름과 초기 티어 추가
2. `NEW_MEMBERS = ["이름"]` 에 추가 (시트에 행이 없는 경우 수동 추가 후 진행)
3. `config.py`의 `PRO_PLAYERS`에 추가 (프로인 경우)

---

## 주의사항

- `kinetic-horizon-492311-s5-55bd3f137a39.json` 은 서비스 계정 키 파일. gitignore 대상이며 커밋 금지, 외부 노출 주의.
- `update_scores.py` 실행 시 **이미 존재하는 컬럼은 스킵**하므로 중복 실행 안전.
- 이름이 시트와 다를 경우 (`[!!] 스코어 미입력`) 시트에서 실제 이름을 확인해서 딕셔너리 키를 맞춰야 한다.
- `audit_scores.py`의 누적평균 비교는 시트와 같은 half-up 반올림을 쓴다(82.25→82.3). 파이썬 기본 `round`는 짝수 반올림이라 오탐이 났었음.
- 모바일 세션에서 스코어를 미리 전사해 올린 경우, PC 세션은 **원본 이미지와 재대조**하고 '확인 필요'로 남긴 항목(동명이인·표기 차이)은 사용자에게 한 번에 묻는다.

## 안전 규칙
- 무엇이든 삭제하기 전에 먼저 물어볼 것
- 파일을 덮어쓰기 전에 원본을 따로 남길 것
- 비용 발생이나 외부 전송(push 포함)은 실행 전에 확인받을 것
- 계정·비밀번호·API 키는 파일에 적지 말 것
- 확실하지 않으면 지어내지 말고 모른다고 답할 것
