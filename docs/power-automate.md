# 用 Power Automate 在背景提醒「對方已回覆」

增益集只有在面板打開時才會執行，所以「新回覆一寄到就提醒我」要交給 Power Automate 處理。
建好之後**不用開面板、也不用釘選**：對方一回覆，原本那封信的分類就會自動從「追蹤:等待回覆」變成「追蹤:對方已回覆」（也可以選擇順便推播或寄信提醒）。

> 適用：**公司／學校 Microsoft 365 帳號**（Power Automate 通常已包含在授權內）。
> 個人 outlook.com／hotmail 帳號沒有這個流程需要的「傳送 HTTP 要求」動作，無法使用。

## 運作方式

```
你在增益集按「加入追蹤」
   └─ 增益集幫這封信加上分類「追蹤:等待回覆」（橘色）

有新信寄到收件匣
   └─ Power Automate 查：同一個對話串裡，有沒有信帶著「追蹤:等待回覆」分類？
        ├─ 沒有 → 什麼都不做
        └─ 有   → 把那封信的分類改成「追蹤:對方已回覆」（綠色）
                  （選用）推播或寄信提醒你

之後你在面板中打開那封信 → 追蹤清單的狀態自動同步成「對方已回覆」
```

在 Outlook 信件清單裡也能直接看到分類顏色：橘色＝等待回覆、綠色＝對方已回覆、灰色＝已完成。

---

## 事前準備

1. **重新安裝 manifest.xml（v1.6 起需要）**：增益集要有「修改信件分類」的權限。
   到 https://aka.ms/olksideload →「我的增益集」→ 移除舊的「信件追蹤」→「從檔案新增」安裝新的 manifest.xml。追蹤清單不會不見。
2. **讓舊的追蹤信件補上分類**：v1.6 之前加入追蹤的信還沒有分類。在面板開著的情況下點一下那些信，增益集就會自動補上「追蹤:等待回覆」分類。
3. （選用）想收到手機推播的話，手機安裝 **Power Automate App** 並用公司帳號登入。

---

## 建立流程（約 15 分鐘）

> 下面的名稱以繁體中文介面為準；英文介面的對應名稱寫在括號裡。
> 有幾個步驟要**重新命名**動作，請照著改，後面的運算式才會對得上。

> 💡 **「插入運算式」怎麼做：** 點欄位 → 點旁邊的 **fx** 圖示（或輸入 `/` 選「插入運算式」）→ 在跳出的框貼上運算式 → 按 **新增／Update**。
> 成功的話，欄位裡會出現一個**紫色小方塊**（例如 `fx body(...)`）。如果看到的是一般文字，就代表被當成文字了，請刪掉重新用 fx 插入。

### 步驟 1：建立流程與觸發程序

1. 打開 https://make.powerautomate.com ，用公司帳號登入。
2. 左邊「**建立**」→「**自動化雲端流程**」(Automated cloud flow)。
3. 流程名稱：`信件追蹤 - 回覆提醒`。
4. 觸發程序搜尋並選擇：**當新的電子郵件送達時 (V3)**（When a new email arrives (V3)，Office 365 Outlook）→「建立」。
5. 觸發程序的「資料夾」選 **Inbox（收件匣）**，其他保持預設。

### 步驟 2：查詢同一個對話串的信

1. 按「＋」新增動作，搜尋 **傳送 HTTP 要求**（Send an HTTP request），選 **Office 365 Outlook** 底下的那一個。
2. 點動作標題旁的「…」→ **重新命名**，改成：`GetConversation`
3. 填寫：
   - **URI**：先貼上下面這段文字：
     ```
     https://graph.microsoft.com/v1.0/me/messages?$select=id,subject,categories&$top=50&$filter=conversationId eq ''
     ```
     然後把游標放在最後兩個單引號 `''` **中間**，按「插入運算式」(fx)，貼上下面的運算式後按「新增」：
     ```
     encodeUriComponent(triggerOutputs()?['body/conversationId'])
     ```
   - **方法** (Method)：`GET`

### 步驟 3：篩選出「追蹤中」的信

1. 新增動作 **篩選陣列**（Filter array，「資料作業」Data Operation）。
2. 重新命名為：`Tracked`
3. **來源** (From)：插入運算式
   ```
   body('GetConversation')?['value']
   ```
4. 篩選條件（**請用進階模式**，比較不會出錯）：
   - 點 **在進階模式中編輯**（Edit in advanced mode）。
   - 把框裡原本的內容全部刪掉，貼上下面**整行**（包含開頭的 `@`）：
     ```
     @or(contains(item()?['categories'], '追蹤:等待回覆'), contains(item()?['categories'], '追蹤:對方已回覆'))
     ```
     （同時找「等待回覆」和「對方已回覆」的信，這樣對方回第二、第三封時，最新回覆的連結也會跟著更新。）
   - ⚠️ 如果在一般模式的左欄**直接打字**輸入 `item()?['categories']`，它會被當成普通文字，儲存時就會出現「作業 'Tracked' 的輸入參數含有無效的運算式」。

### 步驟 4：對每封追蹤中的信改分類

> 不需要「條件」(Condition) 動作：如果 `Tracked` 是空的，下面的「套用至每一個」自然什麼都不會做。

1. 在 `Tracked` 下面新增動作 **套用至每一個**（Apply to each，「控制項」Control）。
2. 重新命名為：`EachTracked`
3. 「從先前的步驟選取輸出」：用 **fx** 插入運算式 `body('Tracked')`
4. 在 `EachTracked` **裡面**新增 **傳送 HTTP 要求**（Office 365 Outlook）：
   - 重新命名為：`UpdateCategory`
   - **URI**：先貼上 `https://graph.microsoft.com/v1.0/me/messages/`，再在最後面用 **fx** 插入運算式：
     ```
     items('EachTracked')?['id']
     ```
   - **方法**：`PATCH`
   - **本文** (Body)：欄位裡**不要打任何字**，直接用 **fx** 插入下面**整段**運算式（它會把分類改成「對方已回覆」，並把最新回覆的位置寫回原信，讓面板的標題連結能開到最新回覆）：
     ```
     json(concat('{"categories":', replace(string(items('EachTracked')?['categories']), '追蹤:等待回覆', '追蹤:對方已回覆'), ',"singleValueExtendedProperties":[{"id":"String {00020329-0000-0000-C000-000000000046} Name cecp-5db5d2a9-f5a5-4e6c-877e-31c8da3f5517","value":"{\"lastReplyId\":\"', triggerOutputs()?['body/id'], '\",\"lastReplyAt\":\"', triggerOutputs()?['body/receivedDateTime'], '\"}"}]}'))
     ```
     > `cecp-5db5d2a9-…` 是這個增益集的 ID（在 manifest.xml 的 `<Id>`），不要改。
   - **內容類型** (Content-Type)：`application/json`

### 步驟 5（選用）：提醒通知

只想自動切換狀態的話，**這步可以跳過**。
想要提醒的話，在 `EachTracked` 裡面、`UpdateCategory` 下面新增 **傳送行動通知給我**（Send me a mobile notification）或 **傳送電子郵件 (V2)** 寄給自己，內容用 **fx** 插入 `items('EachTracked')?['subject']` 當主旨。

> 如果你之前照舊版說明加了「條件」(Condition) 動作，而且執行時出現
> `The template language function 'greater' expects two parameter of matching types`：
> 點開條件 → **在進階模式中編輯** → 換成整行 `@greater(length(body('Tracked')), 0)` 後儲存即可。
> （原因是左邊的 `length(...)` 被當成文字輸入了。）

### 步驟 6：儲存並測試

1. 按右上角「**儲存**」，再按「**測試**」→「手動」。
2. 找一封你**寄出**的信，在增益集按「加入追蹤」（信會出現橘色分類）。
3. 用另一個信箱（或請同事）**回覆**那封信。
4. 1～3 分鐘內，原本那封信的分類會變成綠色「追蹤:對方已回覆」（有做步驟 5 的話也會收到通知）。
5. 在面板中打開那封信，追蹤清單會顯示「Power Automate 已偵測到回覆」並改成「對方已回覆」。

---

## 已經建好流程的人：v1.8 要改兩個地方

想讓面板的標題連結自動指到最新那封回覆，請打開流程「編輯」：
1. **`Tracked`（篩選陣列）**：進階模式內容換成步驟 3 的新運算式（`@or(...)` 那一行）。
2. **`UpdateCategory` 的本文 (Body)**：把欄位內容全部刪掉，改用 **fx** 插入步驟 4 的新運算式（`json(concat(...))` 那一段）。
3. 儲存。之後對方回覆，原信會記住最新回覆；你在面板中點到原信時，標題連結就會更新。

## 疑難排解

| 狀況 | 可能原因／處理方式 |
|---|---|
| 儲存時出現「輸入參數含有無效的運算式」 | 運算式被當成一般文字打進去了。請用 fx 插入（會出現紫色小方塊），`Tracked` 步驟請改用進階模式（見步驟 3）。 |
| 流程執行紀錄顯示 `GetConversation` 失敗（400） | conversationId 編碼問題：把 URI 裡的 `encodeUriComponent(...)` 改成 `triggerOutputs()?['body/conversationId']` 再試一次。 |
| 流程有執行，但 `Tracked` 是空的 | 原本的信沒有「追蹤:等待回覆」分類：在面板開著時點一下那封信讓它補上分類，或重新按「加入追蹤」。 |
| 加入追蹤時面板顯示「無法設定信件分類」 | 還沒重新安裝 v1.6 的 manifest.xml（需要新權限）。 |
| 找不到「傳送 HTTP 要求」 | 公司可能停用了這個動作，或你用的是個人帳號；請洽 IT。 |
| 執行紀錄 `UpdateCategory` 顯示 400，訊息提到 singleValueExtendedProperties 或 JSON | 本文的運算式沒有完整貼上（常見是少了結尾的 `'))`），請刪掉重新整段用 fx 插入。 |
| 同一封信被提醒很多次 | 流程第一次偵測到回覆後就把分類改成「對方已回覆」，之後不會再提醒。若你按了「再次等待」，分類會改回等待回覆，流程會重新開始監看。 |
