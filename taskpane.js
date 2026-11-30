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
 *
 * v1.1：面板會直接顯示錯誤訊息，方便排查。
 * v1.2：每個追蹤項目可以輸入備註。
 */
(function () {
  "use strict";

  var KEY_LIST = "trackList";
  var KEY_DAYS = "remindDays";
  var DEFAULT_DAYS = 3;
  var MAX_BYTES = 30000; // roamingSettings 上限約 32KB，保留一點空間
  var DAY_MS = 86400000;
  var NOTICE_KEY = "mailTracker";
  var NOTE_MAX = 200; // 備註字數上限（清單總容量有限）

  var state = { list: [], days: DEFAULT_DAYS, tab: "w", cur: null };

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
  }
  function saveData() {
    var size = JSON.stringify(state.list).length * 2; // 粗估（中文字可能占較多位元組）
    if (size > MAX_BYTES * 2) {
      toast("追蹤清單太大了，請先到「已完成」按「清除已完成」再新增。");
      return Promise.reject(new Error("too big"));
    }
    rs().set(KEY_LIST, state.list);
    rs().set(KEY_DAYS, state.days);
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
    var hit = null;
    state.list.forEach(function (e) {
      if (e.st === "w" && e.cid === cur.cid && e.id !== cur.id && cur.created > e.start) {
        e.st = "r";
        e.rAt = cur.created;
        hit = e;
      }
    });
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

  // ---------- 動作 ----------
  function track(cur) {
    var e = findById(cur.id);
    if (e) { e.st = "w"; e.start = Date.now(); delete e.rAt; delete e.dAt; }
    else {
      state.list.push({
        id: cur.id, cid: cur.cid, subj: cut(cur.subj, 80), who: cut(cur.who, 40),
        dir: cur.dir, start: Date.now(), st: "w"
      });
    }
    return saveData().then(function () {
      toast("已加入追蹤。超過 " + state.days + " 天沒回覆，打開這個面板時會提醒你。");
    });
  }
  function setStatus(id, st) {
    var e = findById(id);
    if (!e) return Promise.resolve();
    if (st === "w") { e.start = Date.now(); delete e.rAt; delete e.dAt; }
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
    var d = new Date(dayStart(e.start) + state.days * DAY_MS);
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
    if (e.st === "w") return "等待回覆中，已經過 " + daysBetween(e.start, now) + " 天";
    if (e.st === "r") return "對方已回覆（等了 " + daysBetween(e.start, e.rAt || now) + " 天）";
    return "已完成（" + fmtDate(e.dAt || now) + "）";
  }

  function renderCurrent() {
    var cur = state.cur, acts = $("curActions");
    acts.innerHTML = "";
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
      acts.appendChild(btn("＋ 加入追蹤（等待回覆）", "primary", function () { track(cur).then(renderAll); }));
      showItemNotice("");
      return;
    }
    $("curStatus").textContent = statusText(e);
    showItemNotice("信件追蹤：" + statusText(e));
    if (e.st !== "r") acts.appendChild(btn("對方已回覆", "", function () { setStatus(e.id, "r").then(renderAll); }));
    if (e.st !== "d") acts.appendChild(btn("✓ 完成", "", function () { setStatus(e.id, "d").then(renderAll); }));
    if (e.st !== "w") acts.appendChild(btn("重新等待回覆", "", function () { setStatus(e.id, "w").then(renderAll); }));
    acts.appendChild(btn("取消追蹤", "", function () { removeItem(e.id).then(renderAll); }));
    acts.parentNode.insertBefore(noteBlock(e), acts.nextSibling);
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

  function renderList() {
    var now = Date.now(), tab = state.tab;
    ["w", "r", "d"].forEach(function (s) {
      $("cnt-" + s).textContent = state.list.filter(function (e) { return e.st === s; }).length;
    });
    var items = state.list.filter(function (e) { return e.st === tab; });
    if (tab === "w") items.sort(function (a, b) { return a.start - b.start; });           // 等最久的在最上面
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
        cls = n >= state.days ? "overdue" : "";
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
        " · " + fmtDate(e.start) + " 開始追蹤</div>" +
        '<div class="actions"></div>';
      li.querySelector(".js-open").textContent = e.subj;
      li.querySelector(".js-open").addEventListener("click", function () { openMail(e.id); });
      var acts = li.querySelector(".actions");
      if (e.st === "w") {
        acts.appendChild(btn("對方已回覆", "mini", function () { setStatus(e.id, "r").then(renderAll); }));
        acts.appendChild(btn("📅 設行事曆提醒", "mini", function () { addCalendarReminder(e); }));
      }
      if (e.st === "r") acts.appendChild(btn("再次等待", "mini", function () { setStatus(e.id, "w").then(renderAll); }));
      if (e.st !== "d") acts.appendChild(btn("✓ 完成", "mini", function () { setStatus(e.id, "d").then(renderAll); }));
      acts.appendChild(btn("刪除", "mini", function () { removeItem(e.id).then(renderAll); }));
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
    var over = state.list.filter(function (e) { return e.st === "w" && daysBetween(e.start, now) >= state.days; });
    var b = $("overdueBanner");
    if (!over.length) { b.hidden = true; return; }
    b.hidden = false;
    b.innerHTML = "⏰ 有 <b>" + over.length + "</b> 封信已等待回覆超過 " + state.days + " 天：" +
      over.slice(0, 3).map(function (e) { return "「" + esc(cut(e.subj, 20)) + "」"; }).join("、") +
      (over.length > 3 ? " 等" : "");
  }

  function renderAll() { renderBanner(); renderCurrent(); renderList(); }

  // ---------- 切換信件（面板釘選時） ----------
  function onItemChanged() {
    state.cur = readCurrent();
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

  function startApp() {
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
