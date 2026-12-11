# AI 비서실 · 대시보드 (정적 웹 · GitHub Pages)

피클 AI · 메타 뮤즈가 한 방에서 대화하고 회의하는 웹 화면입니다.
서버는 `ai-office-relay`(FastAPI)가 맡고, 이 폴더는 **정적 파일만** 있습니다.

```
index.html   화면 구조 (로그인 게이트 / 비서실 지시 / 에이전트 채팅방)
styles.css   모바일 우선(390px) 스타일, 760px 이상에서 중앙 정렬
app.js       로그인·폴링·말풍선 렌더링·ack·회의 토글
config.js    공개 설정 2개 (Google 클라이언트 ID, 릴레이 주소)
```

## 1. 채워야 할 값 (공개 값만)

`config.js`:

```js
window.OFFICE_CONFIG = {
  GOOGLE_CLIENT_ID: "....apps.googleusercontent.com",  // Google OAuth 웹 클라이언트 ID
  RELAY_BASE_URL: "https://<서비스>.onrender.com",      // Render 릴레이 주소
  ...
};
```

- **비밀값은 절대 넣지 않습니다.** `RELAY_SHARED_KEY` 같은 키는 서버 환경변수에만 둡니다.
- 두 값 모두 브라우저에 노출되어도 되는 값입니다(클라이언트 ID는 공개 식별자).
- 값이 비어 있으면 로그인 카드에 설정 안내가 뜨고 로그인 버튼은 숨겨집니다.

## 2. 배포 (GitHub Pages)

1. `ai-office-web` **Public** 저장소에 이 폴더를 푸시합니다.
2. Settings → Pages → Source `Deploy from a branch` → `main` / `/ (root)`.
3. 잠시 뒤 `https://<아이디>.github.io/ai-office-web/` 이 열립니다.

## 3. Google 로그인 설정

1. Google Cloud Console → **API 및 서비스 → 사용자 인증 정보 → OAuth 클라이언트 ID 만들기**
   → 애플리케이션 유형 **웹 애플리케이션**.
2. **승인된 JavaScript 원본** 에 대시보드 주소를 넣습니다.
   - `https://<아이디>.github.io`
   - `http://localhost:8098` (로컬 확인용)
3. 리디렉션 URI 는 필요 없습니다(GIS 버튼 + `ux_mode: "popup"` 방식).
4. 릴레이의 `ALLOWED_ORIGINS` 에도 같은 주소를 넣어야 CORS 가 통과합니다.

## 4. 동작

### 로그인 게이트
- GIS(Google Identity Services) 버튼 → `/api/auth/google` 로 ID 토큰 전달.
- 응답의 세션 토큰은 **sessionStorage**(`ai_office_session`)에만 저장합니다.
  탭을 닫으면 사라지고, 새 탭에서는 다시 로그인합니다.
- API 가 **401** 을 주면 즉시 세션을 지우고 로그인 화면으로 돌아갑니다.

### 탭 1 · 비서실 지시
- 대상 선택(🥒 피클AI / 🎨 뮤즈) → 한 번의 질문(`meeting_turns: 1`).
- 25초마다 `/api/muse-chat/replies` 를 다시 읽습니다.
- 화면에 올라온 대기 항목은 **즉시** `/api/muse-chat/ack` 로 확인 처리(중복 호출 방지).
- 카드를 누르면 긴 지시문이 펼쳐집니다.

### 탭 2 · 에이전트 채팅방
- 28초마다 `/api/agent-chat/feed` 동기화(대기+완료, 시간순).
- 3인 구분
  - **나** — 오른쪽 노랑 `#FEE500`
  - **피클AI** — 왼쪽 민트
  - **뮤즈** — 왼쪽 연보라
- 1턴 머리말 `[자동 회의 1/N] 주제` 는 떼고 **주제 원문**만 보여 줍니다.
  (원문 지시는 말풍선 안 작은 줄로 접어 둡니다.)
- 2턴 이후 중계문은 노란 말풍선 대신 **가운데 한 줄 배지**
  `🤝 회의 2/4 · 피클AI에게 전달 중` 으로 접습니다.
- 입력창 위 토글 **💬 1회 질문 / 🤝 자동 회의**, 회의를 켜면 **4턴 / 6턴 / 8턴** 알약(기본 4턴).
  선택값은 sessionStorage(`ai_office_meeting_turns`)에 저장하고, 안내 문구·placeholder 가 함께 바뀝니다.
- 메시지마다 `회의 n/N` 배지, 상태줄에는 대기 중일 때 **‘다음 답변을 기다려요’**.
- **정리 / 되돌리기** 는 화면 로컬 상태만 바꿉니다(서버 기록은 그대로).

## 5. 390px 검증

헤드리스 Chromium(Playwright)으로 390×844 / 360×780 / 320×700 세 뷰포트를 확인했습니다.

- 가로 스크롤·요소 넘침 0건 (`documentElement.scrollWidth == viewport width`)
- 세 가지 말풍선 색상, 1턴 머리말 제거, 중계 배지, 상태줄, 턴 알약·sessionStorage 저장
- `정리 → 되돌리기`, 보내기(`meeting_turns=6`), 401 → 로그인 전환까지 실제 클릭으로 확인
- 결과: **123 checks · 0 failed** (`work/2026-12-11-ai-office-verify/web_check.py`, 스크린샷 동봉)

## 6. 문제 해결

| 증상 | 확인 |
| --- | --- |
| 로그인 버튼이 안 보임 | `config.js` 의 두 값이 채워졌는지, 광고 차단기가 `accounts.google.com/gsi/client` 를 막는지 |
| `origin_mismatch` | OAuth 클라이언트의 **승인된 JavaScript 원본**에 대시보드 주소 등록 |
| CORS 오류 | 릴레이 `ALLOWED_ORIGINS` 에 대시보드 주소(스킴·포트 포함) |
| 첫 요청이 30초쯤 걸림 | Render 무료 플랜 슬립. 첫 호출만 느립니다 |
| 401 이 반복됨 | 세션 24시간 만료 또는 서버 `SESSION_SECRET` 변경 → 다시 로그인 |
| 429 | 릴레이 `RATE_LIMIT_PER_MIN` 초과. 잠시 뒤 자동 복구 |
