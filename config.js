/* ─────────────────────────────────────────────────────────────
   AI 비서실 · 공개 설정만 (비밀값 금지)
   GOOGLE_CLIENT_ID 와 RELAY_BASE_URL 은 공개되어도 되는 값입니다.
   RELAY_SHARED_KEY 같은 비밀 키는 절대 이 파일에 넣지 마세요.
   ───────────────────────────────────────────────────────────── */
window.OFFICE_CONFIG = {
  APP_NAME: "AI 비서실",
  // Google Cloud → OAuth 클라이언트(웹) 의 클라이언트 ID
  GOOGLE_CLIENT_ID: "65945709177-051smmgkoeb9dhi5oi6karkb8h3g37np.apps.googleusercontent.com",
  // Render 에 배포한 릴레이 주소 (끝에 / 없이)
  RELAY_BASE_URL: "https://ai-office-relay-b14y.onrender.com",
  // 회의 턴 선택지와 기본값
  MEETING_TURN_OPTIONS: [4, 6, 8],
  DEFAULT_MEETING_TURNS: 4,
  // 폴링 주기
  POLL_BRIEF_MS: 25000,
  POLL_FEED_MS: 28000
};
