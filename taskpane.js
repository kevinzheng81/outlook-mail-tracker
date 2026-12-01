/*
 * 信件追蹤 Outlook 增益集  v1.0
 * 適用：新版 Outlook（Windows/Mac）、Outlook 網頁版、傳統版 Outlook
 *
 * 資料存在 Office.context.roamingSettings（跟著信箱帳號走）。
 * 每筆追蹤資料：
 *   id    信件 itemId（用來開啟信件）
 *   cid   conversationId（用來判斷之後來的信是不是回覆）
 *   subj  主旨       who  對象（寄件人或收件人）
 *   dir   'in' 收到的信 / 'out' 我寄出的信
 *   start 開始追蹤的時間（毫秒）
 *   st    狀態 'w' 等待回覆 / 'r' 對方已回覆 / 'd' 已完成
 *   rAt   對方回覆時間    dAt  完成時間
 *   note  自己輸入的備註（最多 200 字）
 *   lid   最新一封回覆的 itemId（點標題會開這封）  lAt  最新回覆的時間
 *   ord   自訂排序用的順序號碼（只在「自訂順序」模式使用）
 *   rm    提醒設定：沒有 = 用預設天數；0 = 不提醒；數字 N = 開始追蹤後 N 天；"2026-12-31" = 指定日期
 *
 * v1.1：面板會直接顯示錯誤訊息，方便排查。
 * v1.2：每個追蹤項目可以輸入備註。
 * v1.3：每封信可以自訂提醒（不提醒／N 天後／指定日期）。
 * v1.4：支援手機版 Outlook（iOS / Android）。手機上不支援的功能（開啟其他信件、加到行事曆）會自動隱藏。
 * v1.5：（已在 v1.7 移除）透過 Microsoft Graph 自動檢查回覆。
 * v1.6：追蹤中的信會加上 Outlook 分類（追蹤:等待回覆／追蹤:對方已回覆／追蹤:已完成），
 *       搭配 Power Automate 流程可在背景偵測回覆並推播提醒；流程改了分類，面板打開該信時會同步狀態。
 * v1.7：移除 Microsoft Graph 自動檢查（需要額外授權），改由 Power Automate 負責背景偵測。
 * v1.9：「等待回覆」可選排序：依提醒日（近的在前、不提醒在最後）或自訂順序（▲▼、置頂、拖曳）。
 * v1.8：偵測到回覆時記住最新那封回覆（lid / lAt），清單標題改開最新回覆，另有「原信」按鈕。
 *       Power Automate 流程可把最新回覆的 id 寫進原信的增益集自訂屬性（lastReplyId），打開原信時同步。
 */
(function () {
  "use strict";

  var KEY_LIST = "trackList";
  var KEY_DAYS = "remindDays";
  var KEY_SORT = "sortMode"; // "auto" 依提醒日 / "manual" 自訂順序
  var DEFAULT_DAYS = 3;
  var MAX_BYTES = 30000; // roamingSettings 上限約 32KB，保留一點空間
  var DAY_MS = 86400000;
  var NOTICE_KEY = "mailTracker";
  var NOTE_MAX = 200; // 備註字數上限（清單總容量有限）

  var state = { list: [], days: DEFAULT_DAYS, tab: "w", cur: null };
  var IS_MOBILE = false; // 手機版 Outlook（iOS / Android）

  // ---------- 小工具 ----------
  function $(id) { return document.getElementById(id); }
  function esc(s) {
    return String(s == null ? "" : s).replace(/[&<>"']/g, function (c) {
      return { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c];
    });
  }
  function cut(s, n) { s = String(s || ""); return s.length > n ? s.slice(0, n - 1) + "…" : s; }
  function dayStart(t) { var d = new Date(t); d.setHours(0, 0, 0, 0); return d.getTime(); }
  /** 從 a 到 b 經過幾天（以日曆日計算，今天開始追蹤 = 第 0 天） */
  function daysBetween(a, b) { return Math.round((dayStart(b) - dayStart(a)) / DAY_MS); }
  function fmtDate(t) {
    var d = new Date(t);
    return d.getFullYear() + "/" + (d.getMonth() + 1) + "/" + d.getDate();
  }
  function ok(r) { return r && r.status === Office.AsyncResultStatus.Succeeded; }

  // ---------- 儲存 ----------
  function rs() { return Office.context.roamingSettings; }
  function loadData() {
    var v = rs().get(KEY_LIST);
    state.list = Array.isArray(v) ? v : [];
    var d = parseInt(rs().get(KEY_DAYS), 10);
    state.days = d > 0 ? d : DEFAULT_DAYS;
    state.sort = rs().get(KEY_SORT) === "manual" ? "manual" : "auto";
  }
  function saveData() {
    var size = JSON.stringify(state.list).length * 2; // 粗估（中文字可能占較多位元組）
    if (size > MAX_BYTES * 2) {
      toast("追蹤清單太大了，請先到「已完成」按「清除已完成」再新增。");
      return Promise.reject(new Error("too big"));
    }
    rs().set(KEY_LIST, state.list);
    rs().set(KEY_DAYS, state.days);
    rs().set(KEY_SORT, state.sort);
    return new Promise(function (resolve, reject) {
      rs().saveAsync(function (r) {
        if (ok(r)) resolve();
        else { toast("儲存失敗：" + (r.error && r.error.message)); reject(r.error); }
      });
    });
  }
  function findById(id) {
    for (var i = 0; i < state.list.length; i++) if (state.list[i].id === id) return state.list[i];
    return null;
  }

  // ---------- 讀取目前選取的信 ----------
  function myAddress() {
    var p = Office.context.mailbox.userProfile;
    return ((p && p.emailAddress) || "").toLowerCase();
  }
  function readCurrent() {
    var it = Office.context.mailbox.item;
    if (!it || it.itemType !== Office.MailboxEnums.ItemType.Message || !it.itemId) return null;
    var fromAddr = it.from && it.from.emailAddress ? it.from.emailAddress.toLowerCase() : "";
    var out = fromAddr !== "" && fromAddr === myAddress();
    var who;
    if (out) {
      who = (it.to || []).map(function (r) { return r.displayName || r.emailAddress; }).join(", ");
    } else {
      who = it.from ? (it.from.displayName || it.from.emailAddress) : "";
    }
    var created = it.dateTimeCreated ? new Date(it.dateTimeCreated).getTime() : Date.now();
    return {
      id: it.itemId,
      cid: it.conversationId || "",
      subj: it.subject || "（無主旨）",
      who: who,
      dir: out ? "out" : "in",
      created: created
    };
  }

  // ---------- 對方回覆自動偵測 ----------
  // 打開（或在釘選的面板中切換到）一封「別人寄來」的信時，
  // 若它和某封「等待回覆」的信屬於同一個對話串，而且是在開始追蹤之後才來的，
  // 就把那封追蹤中的信自動改成「對方已回覆」。
  function detectReply(cur) {
    if (!cur || cur.dir !== "in" || !cur.cid) return null;
    var hit = null, changed = false;
    state.list.forEach(function (e) {
      if ((e.st === "w" || e.st === "r") && e.cid === cur.cid && e.id !== cur.id && cur.created > e.start) {
        if (!e.lAt || cur.created > e.lAt) { e.lid = cur.id; e.lAt = cur.created; changed = true; }
        if (e.st === "w") { e.st = "r"; e.rAt = cur.created; hit = e; }
      }
    });
    if (changed && !hit) saveData().then(renderList).catch(function () {}); // 只更新了最新回覆連結
    return hit;
  }

  // ---------- 信件上方的資訊列 ----------
  function showItemNotice(text) {
    var it = Office.context.mailbox.item;
    if (!it || !it.notificationMessages) return;
    try {
      if (!text) { it.notificationMessages.removeAsync(NOTICE_KEY); return; }
      it.notificationMessages.replaceAsync(NOTICE_KEY, {
        type: Office.MailboxEnums.ItemNotificationMessageType.InformationalMessage,
        message: cut(text, 150),
        icon: "Icon.16x16",
        persistent: false
      });
    } catch (e) { /* 部分版本不支援，忽略 */ }
  }

  function toast(msg) {
    var t = $("toast");
    t.textContent = msg;
    t.hidden = !msg;
    clearTimeout(toast._timer);
    if (msg) toast._timer = setTimeout(function () { t.hidden = true; }, 8000);
  }

  // ---------- 提醒日計算 ----------
  /** 回傳提醒日（毫秒，當天 0 點）；不提醒則回傳 null */
  function dueAt(e) {
    if (e.rm === 0) return null;
    if (typeof e.rm === "string") {
      var p = e.rm.split("-");
      return new Date(+p[0], +p[1] - 1, +p[2]).getTime();
    }
    var n = typeof e.rm === "number" && e.rm > 0 ? e.rm : state.days;
    var d = new Date(dayStart(e.start));
    d.setDate(d.getDate() + n);
    return d.getTime();
  }
  function isOverdue(e, now) {
    var d = dueAt(e);
    return e.st === "w" && d !== null && dayStart(now || Date.now()) >= dayStart(d);
  }
  function remindText(e) {
    var d = dueAt(e);
    if (d === null) return "不提醒";
    var left = daysBetween(Date.now(), d);
    var src = (e.rm === undefined) ? "（預設 " + state.days + " 天）" : "";
    if (left > 0) return "提醒日 " + fmtDate(d) + "，還有 " + left + " 天" + src;
    if (left === 0) return "今天是提醒日 " + fmtDate(d) + src;
    return "已過提醒日 " + fmtDate(d) + "（" + (-left) + " 天前）";
  }
  function toISODate(t) {
    var d = new Date(t);
    return d.getFullYear() + "-" + ("0" + (d.getMonth() + 1)).slice(-2) + "-" + ("0" + d.getDate()).slice(-2);
  }

  // ---------- 動作 ----------
  /** rm 省略 = 用預設天數；0 = 不提醒 */
  function track(cur, rm) {
    var e = findById(cur.id);
    if (!e) {
      e = { id: cur.id, cid: cur.cid, subj: cut(cur.subj, 80), who: cut(cur.who, 40), dir: cur.dir };
      state.list.push(e);
    }
    e.st = "w"; e.start = Date.now(); delete e.rAt; delete e.dAt;
    if (rm === undefined) delete e.rm; else e.rm = rm;
    return saveData().then(function () {
      toast(rm === 0 ? "已加入追蹤（不提醒）。"
        : "已加入追蹤，" + remindText(e) + "。要改日期請按「⏰ 改提醒」。");
    });
  }
  function setStatus(id, st) {
    var e = findById(id);
    if (!e) return Promise.resolve();
    if (st === "w") {
      e.start = Date.now(); delete e.rAt; delete e.dAt;
      if (typeof e.rm === "string" && dayStart(dueAt(e)) < dayStart(Date.now())) delete e.rm; // 舊的指定日期已過，改回預設
    }
    if (st === "r") e.rAt = Date.now();
    if (st === "d") e.dAt = Date.now();
    e.st = st;
    return saveData();
  }
  function removeItem(id) {
    state.list = state.list.filter(function (e) { return e.id !== id; });
    return saveData();
  }
  function setNote(id, text) {
    var e = findById(id);
    if (!e) return Promise.resolve();
    text = String(text || "").trim().slice(0, NOTE_MAX);
    if (text) e.note = text; else delete e.note;
    return saveData();
  }
  function setReminder(id, rm) {
    var e = findById(id);
    if (!e) return Promise.resolve();
    if (rm === undefined) delete e.rm; else e.rm = rm;
    return saveData();
  }
  function clearDone() {
    state.list = state.list.filter(function (e) { return e.st !== "d"; });
    return saveData();
  }
  function openMail(id) {
    try { Office.context.mailbox.displayMessageForm(id); }
    catch (e) { toast("找不到這封信（可能已刪除或移到封存）。"); }
  }
  /** 開一個新的行事曆約會表單，時間 = 開始追蹤 + N 天 早上 9 點；按「儲存」後 Outlook 會準時跳提醒 */
  function addCalendarReminder(e) {
    var due = dueAt(e);
    if (due === null) { toast("這封信設定為不提醒。"); return; }
    var d = new Date(due);
    d.setHours(9, 0, 0, 0);
    if (d.getTime() < Date.now()) { d = new Date(Date.now() + 15 * 60000); }
    try {
      Office.context.mailbox.displayNewAppointmentForm({
        requiredAttendees: [],
        start: d,
        end: new Date(d.getTime() + 15 * 60000),
        subject: "提醒：追蹤回覆「" + e.subj + "」",
        body: "這封信從 " + fmtDate(e.start) + " 開始追蹤，請確認對方是否已回覆。\n對象：" + e.who
      });
    } catch (err) { toast("無法開啟行事曆表單：" + err.message); }
  }

  // ---------- 畫面 ----------
  function statusText(e) {
    var now = Date.now();
    if (e.st === "w") return "等待回覆中，已經過 " + daysBetween(e.start, now) + " 天 · ⏰ " + remindText(e);
    if (e.st === "r") return "對方已回覆（等了 " + daysBetween(e.start, e.rAt || now) + " 天）";
    return "已完成（" + fmtDate(e.dAt || now) + "）";
  }

  function renderCurrent() {
    var cur = state.cur, acts = $("curActions");
    acts.innerHTML = "";
    var curHost = $("curEditor");
    curHost.innerHTML = "";
    var oldNote = $("currentCard").querySelector(".note");
    if (oldNote) oldNote.remove();
    if (!cur) {
      $("curSubject").textContent = "請在信件清單中選取一封信";
      $("curWho").textContent = "";
      $("curStatus").textContent = "";
      return;
    }
    $("curSubject").textContent = cur.subj;
    $("curWho").textContent = (cur.dir === "out" ? "寄給：" : "來自：") + cur.who;
    var e = findById(cur.id);
    if (!e) {
      $("curStatus").textContent = "尚未追蹤";
      acts.appendChild(btn("＋ 加入追蹤（" + state.days + " 天後提醒）", "primary", function () { track(cur).then(renderAll).catch(function () {}); }));
      acts.appendChild(btn("只追蹤，不提醒", "", function () { track(cur, 0).then(renderAll).catch(function () {}); }));
      showItemNotice("");
      syncItemCategory(null);
      return;
    }
    $("curStatus").textContent = statusText(e);
    $("curStatus").classList.toggle("overdue", isOverdue(e));
    showItemNotice("信件追蹤：" + statusText(e));
    if (e.st === "w") acts.appendChild(btn("⏰ 改提醒", "", function () { reminderEditor(e, curHost); }));
    if (e.st !== "r") acts.appendChild(btn("對方已回覆", "", function () { setStatus(e.id, "r").then(renderAll); }));
    if (e.st !== "d") acts.appendChild(btn("✓ 完成", "", function () { setStatus(e.id, "d").then(renderAll); }));
    if (e.st !== "w") acts.appendChild(btn("重新等待回覆", "", function () { setStatus(e.id, "w").then(renderAll); }));
    acts.appendChild(btn("取消追蹤", "", function () { removeItem(e.id).then(renderAll); }));
    acts.parentNode.insertBefore(noteBlock(e), acts.nextSibling);
    syncItemCategory(e);
  }

  // ---------- Outlook 分類（給 Power Automate 用） ----------
  // 追蹤狀態會同步成這封信的 Outlook 分類，Power Automate 流程靠「追蹤:等待回覆」分類找出要監看的對話串，
  // 收到回覆時流程把分類改成「追蹤:對方已回覆」並推播通知；之後在面板中打開這封信，狀態就會跟著更新。
  var CAT = { w: "追蹤:等待回覆", r: "追蹤:對方已回覆", d: "追蹤:已完成" };
  var ALL_CATS = [CAT.w, CAT.r, CAT.d];
  var catState = { ready: null, itemId: null, cats: null };

  function catsSupported() {
    try {
      var mb = Office.context.mailbox;
      return Office.context.requirements.isSetSupported("Mailbox", "1.8") &&
        !!(mb.item && mb.item.categories && mb.masterCategories);
    } catch (e) { return false; }
  }
  function asyncP(fn) {
    return new Promise(function (resolve, reject) {
      fn(function (r) { if (ok(r)) resolve(r.value); else reject(r.error || new Error("Office error")); });
    });
  }
  function ensureMasterCategories() {
    if (!catState.ready) {
      var mc = Office.context.mailbox.masterCategories, C = Office.MailboxEnums.CategoryColor;
      var colors = {};
      colors[CAT.w] = C.Preset1;  // 橘色
      colors[CAT.r] = C.Preset4;  // 綠色
      colors[CAT.d] = C.Preset12; // 灰色
      catState.ready = asyncP(function (cb) { mc.getAsync(cb); }).then(function (list) {
        var have = (list || []).map(function (c) { return c.displayName; });
        var add = ALL_CATS.filter(function (n) { return have.indexOf(n) < 0; })
          .map(function (n) { return { displayName: n, color: colors[n] }; });
        if (add.length) return asyncP(function (cb) { mc.addAsync(add, cb); });
      }).catch(function (err) { catState.ready = null; throw err; });
    }
    return catState.ready;
  }
  function readItemCategories() {
    var it = Office.context.mailbox.item;
    return asyncP(function (cb) { it.categories.getAsync(cb); }).then(function (list) {
      return (list || []).map(function (c) { return c.displayName; });
    });
  }
  /** 讓目前這封信的分類符合追蹤狀態（e 為 null 表示沒有追蹤 → 移除追蹤分類） */
  function syncItemCategory(e) {
    if (!catsSupported() || !state.cur || catState.itemId !== state.cur.id || !catState.cats) return;
    var want = e ? CAT[e.st] : null;
    var have = catState.cats.filter(function (n) { return ALL_CATS.indexOf(n) >= 0; });
    if (want ? (have.length === 1 && have[0] === want) : have.length === 0) return;
    var it = Office.context.mailbox.item;
    var p = ensureMasterCategories();
    if (have.length) p = p.then(function () { return asyncP(function (cb) { it.categories.removeAsync(have, cb); }); });
    if (want) p = p.then(function () { return asyncP(function (cb) { it.categories.addAsync([want], cb); }); });
    catState.cats = catState.cats.filter(function (n) { return ALL_CATS.indexOf(n) < 0; }).concat(want ? [want] : []);
    p.catch(function (err) {
      catState.cats = null;
      try { console.error("[信件追蹤] 設定分類失敗", err); } catch (x) { /* 忽略 */ }
      toast("無法設定信件分類：" + ((err && err.message) || err));
    });
  }
  /** 打開一封信時讀取它的分類；若 Power Automate 已標成「對方已回覆」，就同步更新追蹤狀態 */
  function loadItemCategories(cur) {
    catState.itemId = cur ? cur.id : null;
    catState.cats = null;
    if (!cur || !catsSupported()) return Promise.resolve(null);
    return readItemCategories().then(function (cats) {
      if (!state.cur || state.cur.id !== cur.id) return null; // 已切換到別封信
      catState.cats = cats;
      var e = findById(cur.id);
      return readLastReplyFromFlow(e).then(function (linkChanged) {
        if (e && e.st === "w" && cats.indexOf(CAT.r) >= 0) {
          e.st = "r";
          e.rAt = e.lAt || Date.now();
          return saveData().then(function () { return e; });
        }
        if (linkChanged) return saveData().then(function () { return null; });
        return null;
      });
    }).catch(function (err) {
      try { console.error("[信件追蹤] 讀取分類失敗", err); } catch (x) { /* 忽略 */ }
      return null;
    });
  }

  /**
   * 讀取 Power Automate 寫進原信的「最新回覆」資訊（增益集自訂屬性 lastReplyId / lastReplyAt）。
   * 流程拿到的是 REST 格式的 id，這裡轉成 Outlook 用的 EWS 格式。有更新回傳 true。
   */
  function readLastReplyFromFlow(e) {
    var it = Office.context.mailbox.item;
    if (!e || !it || !it.loadCustomPropertiesAsync) return Promise.resolve(false);
    return asyncP(function (cb) { it.loadCustomPropertiesAsync(cb); }).then(function (props) {
      var rid = props && props.get("lastReplyId");
      if (!rid) return false;
      var at = Date.parse(props.get("lastReplyAt") || "") || Date.now();
      if (e.lAt && at <= e.lAt) return false;
      var ewsId = rid;
      try {
        ewsId = Office.context.mailbox.convertToEwsId(rid, Office.MailboxEnums.RestVersion.v2_0);
      } catch (x) { /* 已經是 EWS 格式或不支援轉換，直接使用 */ }
      e.lid = ewsId;
      e.lAt = at;
      return true;
    }).catch(function () { return false; });
  }

  /** 提醒設定編輯器：顯示在 host 裡 */
  function reminderEditor(e, host) {
    host.innerHTML = "";
    var box = document.createElement("div");
    box.className = "remind-editor";
    var mode = e.rm === 0 ? "none" : typeof e.rm === "string" ? "date" : typeof e.rm === "number" ? "days" : "default";
    var due = dueAt(e);
    box.innerHTML =
      '<div class="small muted">這封信的提醒：</div>' +
      '<label><input type="radio" name="rm" value="default"> 用預設（開始追蹤後 ' + state.days + ' 天）</label>' +
      '<label><input type="radio" name="rm" value="days"> 開始追蹤後 <input class="js-days" type="number" min="1" max="365" step="1"> 天</label>' +
      '<label><input type="radio" name="rm" value="date"> 指定日期 <input class="js-date" type="date"></label>' +
      '<label><input type="radio" name="rm" value="none"> 不提醒（只追蹤）</label>';
    box.querySelector('input[value="' + mode + '"]').checked = true;
    var inDays = box.querySelector(".js-days"), inDate = box.querySelector(".js-date");
    inDays.value = typeof e.rm === "number" && e.rm > 0 ? e.rm : state.days;
    inDate.value = toISODate(due !== null ? due : Date.now() + state.days * DAY_MS);
    inDate.min = toISODate(Date.now());
    inDays.addEventListener("focus", function () { box.querySelector('input[value="days"]').checked = true; });
    inDate.addEventListener("focus", function () { box.querySelector('input[value="date"]').checked = true; });
    var row = document.createElement("div");
    row.className = "actions";
    row.appendChild(btn("儲存", "mini primary", function () {
      var m = box.querySelector('input[name="rm"]:checked').value, rm;
      if (m === "none") rm = 0;
      else if (m === "days") {
        rm = parseInt(inDays.value, 10);
        if (!(rm > 0 && rm <= 365)) { toast("天數請填 1～365。"); return; }
      } else if (m === "date") {
        rm = inDate.value;
        if (!/^\d{4}-\d{2}-\d{2}$/.test(rm)) { toast("請選一個日期。"); return; }
      }
      setReminder(e.id, rm).then(renderAll).catch(function () {});
    }));
    row.appendChild(btn("取消", "mini", function () { host.innerHTML = ""; }));
    box.appendChild(row);
    host.appendChild(box);
  }

  /** 備註區塊：平常顯示備註文字，按「備註」按鈕可以編輯 */
  function noteBlock(e) {
    var wrap = document.createElement("div");
    wrap.className = "note";
    function view() {
      wrap.innerHTML = "";
      if (e.note) {
        var p = document.createElement("div");
        p.className = "note-text";
        p.textContent = e.note;
        p.title = "點一下修改備註";
        p.addEventListener("click", edit);
        wrap.appendChild(p);
      } else {
        wrap.appendChild(btn("＋ 新增備註", "mini ghost", edit));
      }
    }
    function edit() {
      wrap.innerHTML = "";
      var ta = document.createElement("textarea");
      ta.rows = 3;
      ta.maxLength = NOTE_MAX;
      ta.value = e.note || "";
      ta.placeholder = "例如：12/2 已電話催過、等對方主管簽核…";
      var cnt = document.createElement("span");
      cnt.className = "muted small";
      function upd() { cnt.textContent = ta.value.length + " / " + NOTE_MAX; }
      function save() { setNote(e.id, ta.value).then(renderAll).catch(function () {}); }
      ta.addEventListener("input", upd);
      ta.addEventListener("keydown", function (ev) {
        if (ev.key === "Enter" && (ev.ctrlKey || ev.metaKey)) { ev.preventDefault(); save(); }
        if (ev.key === "Escape") view();
      });
      upd();
      var row = document.createElement("div");
      row.className = "actions";
      row.appendChild(btn("儲存", "mini primary", save));
      row.appendChild(btn("取消", "mini", view));
      if (e.note) row.appendChild(btn("刪除備註", "mini", function () { ta.value = ""; save(); }));
      row.appendChild(cnt);
      wrap.appendChild(ta);
      wrap.appendChild(row);
      ta.focus();
    }
    view();
    return wrap;
  }

  function btn(text, cls, onClick) {
    var b = document.createElement("button");
    b.textContent = text;
    if (cls) b.className = cls;
    b.addEventListener("click", onClick);
    return b;
  }

  // ---------- 等待回覆的排序 ----------
  /** 依提醒日：提醒日越近（含已過）越前面，不提醒的放最後；同一天依開始追蹤時間 */
  function autoCompare(a, b) {
    var da = dueAt(a), db = dueAt(b);
    da = da === null ? Infinity : dayStart(da); db = db === null ? Infinity : dayStart(db);
    return (da - db) || (a.start - b.start);
  }
  function waitingItems() { return state.list.filter(function (e) { return e.st === "w"; }); }
  /** 自訂模式下，沒有順序號碼的（例如新加入的）依提醒日規則插在最後面 */
  function ensureOrd() {
    var items = waitingItems(), max = 0;
    items.forEach(function (e) { if (typeof e.ord === "number" && e.ord > max) max = e.ord; });
    items.filter(function (e) { return typeof e.ord !== "number"; }).sort(autoCompare)
      .forEach(function (e) { e.ord = ++max; });
  }
  function sortWaiting(items) {
    if (state.sort !== "manual") return items.sort(autoCompare);
    ensureOrd();
    return items.sort(function (a, b) { return (a.ord - b.ord) || autoCompare(a, b); });
  }
  /** 依目前畫面上的順序重新編號 1..n */
  function renumber(ordered) { ordered.forEach(function (e, i) { e.ord = i + 1; }); }
  function setSortMode(mode) {
    if (mode === "manual" && state.sort !== "manual") renumber(waitingItems().sort(autoCompare)); // 從目前依提醒日的順序開始調整
    state.sort = mode;
    return saveData().then(renderList).catch(function () {});
  }
  function resetManualOrder() {
    renumber(waitingItems().sort(autoCompare));
    return saveData().then(renderList).catch(function () {});
  }
  /** 把 e 移到 index 位置（以目前畫面順序計算） */
  function moveTo(e, index) {
    var ordered = sortWaiting(waitingItems());
    var from = ordered.indexOf(e);
    if (from < 0) return;
    index = Math.max(0, Math.min(ordered.length - 1, index));
    if (index === from) return;
    ordered.splice(from, 1);
    ordered.splice(index, 0, e);
    renumber(ordered);
    saveData().then(renderList).catch(function () {});
  }
  function renderSortBar() {
    var bar = $("sortBar");
    bar.innerHTML = "";
    bar.hidden = state.tab !== "w";
    if (bar.hidden) return;
    var label = document.createElement("span");
    label.className = "muted small";
    label.textContent = "排序：";
    bar.appendChild(label);
    bar.appendChild(btn("⏰ 依提醒日", "mini seg" + (state.sort === "auto" ? " on" : ""), function () { setSortMode("auto"); }));
    bar.appendChild(btn("✋ 自訂順序", "mini seg" + (state.sort === "manual" ? " on" : ""), function () { setSortMode("manual"); }));
    if (state.sort === "manual") {
      bar.appendChild(btn("依提醒日重排", "mini ghost", resetManualOrder));
      var tip = document.createElement("div");
      tip.className = "muted small sort-tip";
      tip.textContent = IS_MOBILE ? "用 ▲▼ 調整順序，⤒ 移到最上面。" : "用 ▲▼ 調整順序、⤒ 移到最上面，也可以直接拖曳。新加入的信會排在最後。";
      bar.appendChild(tip);
    }
  }

  function renderList() {
    renderSortBar();
    var now = Date.now(), tab = state.tab;
    ["w", "r", "d"].forEach(function (s) {
      $("cnt-" + s).textContent = state.list.filter(function (e) { return e.st === s; }).length;
    });
    var items = state.list.filter(function (e) { return e.st === tab; });
    if (tab === "w") items = sortWaiting(items);
    else if (tab === "r") items.sort(function (a, b) { return (b.rAt || 0) - (a.rAt || 0); });
    else items.sort(function (a, b) { return (b.dAt || 0) - (a.dAt || 0); });

    var ul = $("list");
    ul.innerHTML = "";
    items.forEach(function (e) {
      var li = document.createElement("li");
      var days, cls = "";
      if (e.st === "w") {
        var n = daysBetween(e.start, now);
        days = n + " 天";
        cls = isOverdue(e, now) ? "overdue" : "";
      } else if (e.st === "r") {
        days = "等了 " + daysBetween(e.start, e.rAt || now) + " 天";
        cls = "ok";
      } else {
        days = fmtDate(e.dAt || now);
      }
      li.innerHTML =
        '<div class="row-top"><button class="link js-open"></button>' +
        '<span class="days ' + cls + '">' + esc(days) + "</span></div>" +
        '<div class="row-meta">' + (e.dir === "out" ? "寄給 " : "來自 ") + esc(e.who) +
        " · " + fmtDate(e.start) + " 開始追蹤" +
        (e.lid ? " · 最新回覆 " + fmtDate(e.lAt) : "") +
        (e.st === "w" ? '<br><span class="remind' + (isOverdue(e, now) ? " overdue" : "") + '">⏰ ' + esc(remindText(e)) + "</span>" : "") +
        "</div>" +
        '<div class="editor-host"></div>' +
        '<div class="actions"></div>';
      var openBtn = li.querySelector(".js-open");
      openBtn.textContent = e.subj;
      if (IS_MOBILE) openBtn.disabled = true; // 手機版不支援從面板開啟其他信件
      else {
        // 有回覆時，標題直接開最新那封回覆
        openBtn.title = e.lid ? "開啟最新回覆" : "開啟這封信";
        openBtn.addEventListener("click", function () { openMail(e.lid || e.id); });
      }
      var acts = li.querySelector(".actions");
      if (e.lid && !IS_MOBILE) acts.appendChild(btn("📨 原信", "mini", function () { openMail(e.id); }));
      if (e.st === "w") {
        acts.appendChild(btn("對方已回覆", "mini", function () { setStatus(e.id, "r").then(renderAll); }));
        acts.appendChild(btn("⏰ 改提醒", "mini", function () { reminderEditor(e, li.querySelector(".editor-host")); }));
        if (dueAt(e) !== null && !IS_MOBILE) acts.appendChild(btn("📅 加到行事曆", "mini", function () { addCalendarReminder(e); }));
      }
      if (e.st === "r") acts.appendChild(btn("再次等待", "mini", function () { setStatus(e.id, "w").then(renderAll); }));
      if (e.st !== "d") acts.appendChild(btn("✓ 完成", "mini", function () { setStatus(e.id, "d").then(renderAll); }));
      acts.appendChild(btn("刪除", "mini", function () { removeItem(e.id).then(renderAll); }));
      if (tab === "w" && state.sort === "manual") {
        var idx = items.indexOf(e);
        var mv = document.createElement("span");
        mv.className = "move";
        var up = btn("▲", "mini", function () { moveTo(e, idx - 1); }); up.title = "往上移"; up.disabled = idx === 0;
        var down = btn("▼", "mini", function () { moveTo(e, idx + 1); }); down.title = "往下移"; down.disabled = idx === items.length - 1;
        var top = btn("⤒", "mini", function () { moveTo(e, 0); }); top.title = "移到最上面"; top.disabled = idx === 0;
        mv.appendChild(up); mv.appendChild(down); mv.appendChild(top);
        acts.insertBefore(mv, acts.firstChild);
        if (!IS_MOBILE) {
          li.draggable = true;
          li.classList.add("draggable");
          li.addEventListener("dragstart", function (ev) { ev.dataTransfer.setData("text/plain", e.id); li.classList.add("dragging"); });
          li.addEventListener("dragend", function () { li.classList.remove("dragging"); });
          li.addEventListener("dragover", function (ev) { ev.preventDefault(); li.classList.add("drop-target"); });
          li.addEventListener("dragleave", function () { li.classList.remove("drop-target"); });
          li.addEventListener("drop", function (ev) {
            ev.preventDefault();
            li.classList.remove("drop-target");
            var dragged = findById(ev.dataTransfer.getData("text/plain"));
            if (dragged && dragged !== e) moveTo(dragged, idx);
          });
        }
      }
      li.insertBefore(noteBlock(e), acts);
      ul.appendChild(li);
    });

    var empty = $("empty");
    empty.hidden = items.length > 0;
    empty.textContent = tab === "w" ? "沒有等待回覆的信。選一封信後按「加入追蹤」。"
      : tab === "r" ? "還沒有對方已回覆的信。" : "還沒有完成的追蹤。";

    var foot = $("listFooter");
    foot.innerHTML = "";
    if (tab === "d" && items.length) foot.appendChild(btn("清除已完成", "mini", function () { clearDone().then(renderAll); }));
  }

  function renderBanner() {
    var now = Date.now();
    var over = state.list.filter(function (e) { return isOverdue(e, now); });
    var b = $("overdueBanner");
    if (!over.length) { b.hidden = true; return; }
    b.hidden = false;
    b.innerHTML = "⏰ 有 <b>" + over.length + "</b> 封信已到提醒日還沒回覆：" +
      over.slice(0, 3).map(function (e) { return "「" + esc(cut(e.subj, 20)) + "」"; }).join("、") +
      (over.length > 3 ? " 等" : "");
  }

  function renderAll() { renderBanner(); renderCurrent(); renderList(); }

  // ---------- 切換信件（面板釘選時） ----------
  function onItemChanged() {
    state.cur = readCurrent();
    var cur = state.cur;
    loadItemCategories(cur).then(function (e) {
      if (e) toast("Power Automate 已偵測到回覆：「" + e.subj + "」已改為「對方已回覆」。");
      if (state.cur === cur) renderAll();
    });
    var hit = detectReply(state.cur);
    if (hit) {
      saveData().then(function () {
        toast("偵測到回覆：「" + hit.subj + "」已自動改為「對方已回覆」（等了 " +
          daysBetween(hit.start, hit.rAt) + " 天）。");
        renderAll();
        showItemNotice("信件追蹤：這封是「" + hit.subj + "」的回覆，已標記為對方已回覆。");
      }).catch(renderAll);
    } else {
      renderAll();
    }
  }

  // ---------- 錯誤顯示（方便排查問題） ----------
  function showFatal(msg) {
    var l = document.getElementById("loading");
    if (l) { l.hidden = false; l.className = "banner warn"; l.textContent = "信件追蹤發生錯誤：" + msg; }
  }
  window.addEventListener("error", function (ev) { showFatal(ev.message || String(ev.error)); });
  window.addEventListener("unhandledrejection", function (ev) {
    showFatal((ev.reason && ev.reason.message) || String(ev.reason));
  });
  var readyTimer = setTimeout(function () {
    showFatal("Office 環境沒有在 10 秒內載入。請關掉面板重開；若還是一樣，請確認網路可以連到 appsforoffice.microsoft.com。");
  }, 10000);

  // ---------- 啟動 ----------
  Office.onReady(function (info) {
    clearTimeout(readyTimer);
    if (!Office.context || !Office.context.mailbox) {
      showFatal("這個頁面要在 Outlook 裡面開啟（目前不是在 Outlook 中）。");
      return;
    }
    try { startApp(); } catch (e) { showFatal(e.message); }
  });

  function detectMobile() {
    var p = "";
    try { p = (Office.context.diagnostics && Office.context.diagnostics.platform) || Office.context.platform || ""; }
    catch (e) { /* 忽略 */ }
    p = String(p).toLowerCase();
    return p === "ios" || p === "android";
  }

  function startApp() {
    IS_MOBILE = detectMobile();
    document.body.classList.toggle("mobile", IS_MOBILE);
    loadData();
    document.querySelectorAll(".tab").forEach(function (t) {
      t.addEventListener("click", function () {
        state.tab = t.getAttribute("data-tab");
        document.querySelectorAll(".tab").forEach(function (x) { x.classList.toggle("active", x === t); });
        renderList();
      });
    });
    var inp = $("remindDays");
    inp.value = state.days;
    inp.addEventListener("change", function () {
      var v = parseInt(inp.value, 10);
      if (v > 0 && v <= 60) { state.days = v; saveData().then(renderAll); }
      else inp.value = state.days;
    });
    try {
      Office.context.mailbox.addHandlerAsync(Office.EventType.ItemChanged, onItemChanged);
    } catch (e) { /* 舊版本不支援釘選，忽略 */ }

    $("loading").hidden = true;
    $("app").hidden = false;
    onItemChanged();
  }

  // 給測試用
  if (typeof window !== "undefined") window.__mailTracker = { state: state, daysBetween: daysBetween };
})();
