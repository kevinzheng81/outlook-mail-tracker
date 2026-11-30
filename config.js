/*
 * 信件追蹤：設定檔
 *
 * 用來啟用「打開面板時自動檢查追蹤中的信有沒有新回覆」（透過 Microsoft Graph 讀取信件標頭）。
 * 填的是 Microsoft Entra「應用程式註冊」中的「應用程式 (用戶端) 識別碼」。
 *
 * clientId          ：公司（Microsoft 365 工作／學校）帳號用
 * personalClientId  ：個人帳號（outlook.com / hotmail.com / live.com / msn.com）用
 * 兩個都留空 = 不啟用自動檢查，其他功能照常可用。
 */
window.MAILTRACKER_CONFIG = {
  clientId: "35cadb7e-5232-483b-b08e-2c7f6cc25236",
  personalClientId: "a91979f8-bb64-4b45-ac07-44bb745730b0"
};
