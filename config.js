/*
 * 信件追蹤：設定檔
 *
 * clientId：在 Microsoft Entra 註冊的應用程式「應用程式 (用戶端) 識別碼」。
 * 用來啟用「打開面板時自動檢查追蹤中的信有沒有新回覆」（透過 Microsoft Graph 讀取信件標頭）。
 * 留空 = 不啟用自動檢查，其他功能照常可用。
 */
window.MAILTRACKER_CONFIG = {
  clientId: ""
};
