// 팀 공용 저장소 설정
// Google Apps Script를 배포한 뒤 받은 웹 앱 URL(https://script.google.com/macros/s/.../exec)을 넣으세요.
// 비워 두면 각자의 브라우저에만 저장됩니다(혼자 써 보는 용도).
// 팀 암호와 API 키는 이 파일에 적지 마세요. 누구나 볼 수 있는 파일입니다.
window.LIBRARY_CONFIG = {
  API_URL: "https://script.google.com/macros/s/AKfycbyRebz8cOmZCqJHtJJcam36MegpvVxwSBJ0Q2cHT48gk6ig36HDxLOclaNxDGYxPojc/exec",
  REFRESH_SECONDS: 20,
  // AI 제안에 쓸 모델. 각자 넣은 Anthropic API 키로 호출합니다.
  AI_MODEL: "claude-sonnet-5-6"
};
