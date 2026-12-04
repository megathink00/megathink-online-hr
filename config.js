// Megathink Online HR — 真實設定（部署第 3 步用）。
// OAUTH_CLIENT_ID 係公開識別碼，唔係秘密；Secret 絕對唔可以放喺呢度。
// APPS_SCRIPT_URL 同 OAUTH_CLIENT_ID 都唔係秘密，後端靠 Google 電郵 allow-list＋App 密碼把關。
window.MEGATHINK_CONFIG = {
  // Web App URL（第 2 步部署完成，第 3 版，2026-12-04 18:39；雲端瀏覽器已驗證可用，doGet 回傳 status ok）
  APPS_SCRIPT_URL: 'https://script.google.com/macros/s/AKfycbyFFizsCj4zBrJT4GlyHIDSpoT4Qc38OKTQSRHCPCueaMWBdQr8XLMKGpMgAWfEXJGB/exec',
  // Google OAuth 用戶端 ID（2026-12-04 17:25 建立，「Megathink Online HR Web」）
  OAUTH_CLIENT_ID: '1031213721506-g28i2295unkrb3qchf9plobqo5gb0pv4.apps.googleusercontent.com',
  // 指定 Drive 資料夾（數據庫）— 就係呢個，唔好用第二個
  DRIVE_FOLDER_ID: '1obVQeayqGcehZLrSW7-qnnztw_436esH',
  DRIVE_FOLDER_URL: 'https://drive.google.com/drive/folders/1obVQeayqGcehZLrSW7-qnnztw_436esH?usp=sharing',
  DRIVE_FOLDER_NAME: 'AI 糧單& APP',
  DRIVE_FOLDER_OWNER: 'megathink00@gmail.com',
  APP_NAME: 'Megathink Online HR',
  SCHOOL: 'Think.Math Group Limited',
  SCHOOL_PHONE: '31089955',
};
