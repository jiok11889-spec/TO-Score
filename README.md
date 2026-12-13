# TO-Score — 사군자 티오방 골프 스코어·회비 대시보드

골프 모임 "티오방"의 대회 스코어·티어를 관리하는 대시보드와, 모임 회비 대시보드를 한 저장소에 담고 있다.

| 서비스 | 주소 | 실행 파일 | 데이터 |
|---|---|---|---|
| 스코어·티어 대시보드 | https://to-score.onrender.com | `server.py` + `dashboard.html` | 구글 시트 (실시간 읽기) |
| 회비 대시보드 | https://to-score-finance.onrender.com | `finance/src/dashboard.py` | `finance/data/TO Score.xlsx` |

`main` 브랜치에 push(또는 PR 머지)하면 Render가 두 서비스를 모두 자동 재배포한다.
AI 작업 지침은 [AGENTS.md](AGENTS.md), 현재 상황·다음 작업은 [HANDOFF.md](HANDOFF.md).

## 준비

- Python 3.11 이상
- 의존성:
  ```bash
  python -m pip install -r requirements.txt            # 스코어 작업 스크립트용 (gspread, google-auth, cffi)
  python -m pip install -r finance/requirements.txt    # 회비 대시보드용 (pandas, openpyxl, Pillow, msoffcrypto-tool)
  ```
  `server.py`(스코어 대시보드 서버)는 표준 라이브러리만 쓰므로 설치 없이도 실행된다.
- 구글 시트 키: 시트에 **쓰는** 스크립트(`update_scores.py`, `tier_calc.py`, `audit_scores.py`)에만 필요.
  로컬 PC에는 키 파일(`kinetic-horizon-…json`, gitignore)이 있고, 클라우드에서는 환경변수 `GOOGLE_SA_JSON_B64`로 넣는다. 목록은 [.env.example](.env.example).

## 실행

```bash
python server.py                       # 스코어 대시보드 로컬 실행 → http://localhost:8000
python finance/src/dashboard.py        # 회비 대시보드 로컬 실행

python tier_calc.py                    # 티어 재계산 결과 비교만 (쓰기 없음)
python tier_calc.py --emit             # update_scores.py에 붙일 TIER_MAP 출력
python update_scores.py                # 대회 스코어·티어를 시트에 반영 (상단 변수를 먼저 수정)
python audit_scores.py                 # 시트 값 검산 (불일치 0이어야 함)

python finance/src/apply_bank.py <카카오뱅크_거래내역.xlsx> --pw <비밀번호>          # 회비: 검증만
python finance/src/apply_bank.py <파일> --pw <비밀번호> --apply                       # 회비: 반영
python finance/src/kakao.py            # 회비 카톡 공지 문구·이미지 생성 (playwright/크로미움 필요)
```

월간 작업 순서(대회 반영·티어 조정·회비 정산)는 AGENTS.md와 `.claude/agents/tio.md`에 단계별로 있다.

## OpenAI Codex Cloud에서 이어서 개발하기

1. **저장소 연결**: chatgpt.com/codex → 환경(Environment) 만들기 → GitHub 저장소 `TO-Score` 선택.
2. **셋업 스크립트**(Setup script) 칸:
   ```bash
   python -m pip install -r requirements.txt -r finance/requirements.txt
   ```
3. **비밀값(Secrets)**: `GOOGLE_SA_JSON_B64` = 키 JSON을 base64 한 줄로 만든 값 (.env.example에 만드는 법).
   비밀값은 셋업 단계에서만 보이는 경우가 있으므로, 시트 작업이 키 오류로 멈추면 셋업 스크립트에
   `echo "export GOOGLE_SA_JSON_B64=$GOOGLE_SA_JSON_B64" >> ~/.bashrc` 를 추가하거나 환경변수(Environment variables) 칸에 넣는다.
4. **인터넷 접근**: 에이전트 인터넷 접근을 켜고 허용 도메인에 `sheets.googleapis.com`, `oauth2.googleapis.com`, `www.googleapis.com` 추가.
   (`docs.google.com`은 `server.py`의 CSV 읽기에만 쓰이며, 클라우드에서 막혀 있으면 로컬 대시보드 미리보기만 안 된다.)
5. Codex는 작업 결과를 **PR로** 만든다. PR을 `main`에 머지하면 Render가 배포한다.
6. 역할 "티오"는 Codex에서 `$tio` 로 부르거나 "티오야 …" 라고 말하면 `.agents/skills/tio` 스킬이 `.claude/agents/tio.md`를 읽어 따른다.

## 보안 주의

- **이 저장소에는 멤버 실명·스코어·회비 납부 내역(`finance/data/TO Score.xlsx`, `members.json`, `캡쳐/`)이 있다. 저장소는 private이어야 한다.**
- 키 파일·통장 원본(`finance/in/`)·출력물(`finance/out/`)·`.env`는 커밋 금지(gitignore 됨).
- 비밀번호·API 키는 코드나 문서에 적지 않고 환경변수로만 넣는다.
