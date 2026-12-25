/* チェック画面。メールの内容は commands.js から受け取る。 */
Office.onReady(function () {
  "use strict";
  var core = window.SendCheckCore;
  var RECIPIENT_LIMIT = 1000; // Outlookが一度に返す宛先の上限

  var mail = null;      // 表示中のメール
  var manual = {};      // 利用者が自分で付け外ししたチェック
  var defaults = {};    // 登録ドメインによる最初の状態
  var pending = [];     // 表示中のチェック項目のキー
  var sending = false;
  var saving = null;    // 設定の保存待ち

  function $(id) { return document.getElementById(id); }
  function el(tag, cls, text) {
    var e = document.createElement(tag);
    if (cls) e.className = cls;
    if (text != null) e.textContent = text;
    return e;
  }
  function tell(message) { Office.context.ui.messageParent(JSON.stringify(message)); }
  function isChecked(key) { return key in manual ? manual[key] : !!defaults[key]; }

  function checkRow(key, byDefault, content) {
    defaults[key] = byDefault;
    pending.push(key);
    var label = el("label", "check");
    var box = el("input");
    box.type = "checkbox";
    box.checked = isChecked(key);
    box.addEventListener("change", function () { manual[key] = box.checked; updateCounts(); });
    var text = el("span", "text");
    content(text);
    label.append(box, text);
    return label;
  }

  function heading(title, keys) {
    var h = el("h2", null, title);
    var c = el("span", "count");
    c.dataset.keys = JSON.stringify(keys);
    h.append(c);
    return h;
  }

  function keyed(prefix, list, idOf) {
    var seen = {};
    return list.map(function (x) {
      var id = idOf(x);
      seen[id] = (seen[id] || 0) + 1;
      return { x: x, key: prefix + "|" + id + "|" + seen[id] };
    });
  }

  function renderRecipients() {
    var domains = mail.commonDomains.concat(mail.ownDomains);
    var root = $("recipients");
    root.replaceChildren();
    [["to", "TO"], ["cc", "CC"], ["bcc", "BCC"]].forEach(function (f) {
      var rows = keyed(f[0], mail[f[0]], function (r) { return (r.emailAddress || r.displayName || "").toLowerCase(); });
      rows.forEach(function (o) { o.reg = core.isRegistered(o.x.emailAddress, domains); });
      // 自分で確認が必要な宛先を上に出す
      rows = rows.filter(function (o) { return !o.reg; }).concat(rows.filter(function (o) { return o.reg; }));
      var sec = el("section");
      sec.append(heading(f[1], rows.map(function (o) { return o.key; })));
      if (!rows.length) {
        sec.append(el("p", "empty", "宛先なし"));
      } else {
        var ul = el("ul", "list");
        rows.forEach(function (o) {
          var li = el("li", o.reg ? "" : "unregistered");
          li.append(checkRow(o.key, o.reg, function (t) {
            var addr = o.x.emailAddress || "", name = o.x.displayName || "";
            if (name && name.toLowerCase() !== addr.toLowerCase()) t.append(el("span", "name", name));
            var a = el("span", "addr"), at = addr.lastIndexOf("@");
            if (at > 0) a.append(addr.slice(0, at + 1), el("b", null, addr.slice(at + 1)));
            else a.textContent = addr || "メールアドレスを取得できません";
            t.append(a);
            if (o.x.recipientType === "distributionList") {
              t.append(el("span", "note", "配布リストです。含まれる宛先はここに表示されません。"));
            }
          }));
          ul.append(li);
        });
        sec.append(ul);
      }
      root.append(sec);
    });
  }

  function renderAttachments() {
    var root = $("attachments");
    var rows = keyed("att", mail.attachments, function (a) { return a.name + "|" + (a.size || 0); });
    root.replaceChildren(heading("添付ファイル", rows.map(function (o) { return o.key; })));
    if (!rows.length) { root.append(el("p", "empty", "添付ファイルなし")); return; }
    var ul = el("ul", "list");
    rows.forEach(function (o) {
      var li = el("li");
      li.append(checkRow(o.key, false, function (t) {
        t.append(el("span", "name", o.x.name));
        var info = o.x.attachmentType === "cloud" ? "クラウド上のファイル(リンク)" : core.formatSize(o.x.size);
        if (info) t.append(el("span", "addr", info));
      }));
      ul.append(li);
    });
    root.append(ul);
  }

  function warning(title, detail, key, ack) {
    var w = el("div", "warning"), d = el("div");
    d.append(el("strong", null, title), detail);
    w.append(d, checkRow(key, false, function (t) { t.textContent = ack; }));
    return w;
  }

  function renderWarnings() {
    var root = $("warnings");
    root.replaceChildren();
    if (mail.mention) {
      var p = el("p");
      p.append(el("q", null, mail.mention), " と書かれていますが、ファイルが添付されていません。");
      root.append(warning("添付を忘れていませんか", p, "noatt|" + mail.mention, "添付なしで問題ありません"));
    }
    ["to", "cc", "bcc"].forEach(function (f) {
      if (mail[f].length >= RECIPIENT_LIMIT) {
        var F = f.toUpperCase();
        root.append(warning("宛先が多すぎて全部は表示できません",
          el("p", null, F + "は" + RECIPIENT_LIMIT + "件までしか表示されません。残りはメールの画面で確認してください。"),
          "limit|" + f, F + "の残りの宛先も確認しました"));
      }
    });
  }

  function renderMail() {
    var f = mail.from;
    $("m-from").textContent = !f ? "" : f.displayName && f.displayName !== f.emailAddress
      ? f.displayName + " <" + f.emailAddress + ">" : f.emailAddress;
    $("m-subject").textContent = mail.subject || "件名がありません";
    $("m-subject").classList.toggle("missing", !mail.subject);
    $("m-type").textContent = mail.mailType;
    $("m-body").textContent = !mail.body.trim() ? "本文がありません"
      : mail.body.trim() + (mail.bodyCut ? "\n\n(長いため、続きはメールの画面で確認してください)" : "");
  }

  function remainingOf(keys) { return keys.filter(function (k) { return !isChecked(k); }).length; }

  function updateCounts() {
    document.querySelectorAll("#pane .count").forEach(function (c) {
      var keys = JSON.parse(c.dataset.keys), left = remainingOf(keys);
      c.textContent = !keys.length ? "" : left ? "未確認 " + left + "件" : keys.length + "件 確認済み";
      c.classList.toggle("todo", left > 0);
    });
    var total = remainingOf(pending);
    var none = mail && !(mail.to.length + mail.cc.length + mail.bcc.length);
    $("send").disabled = sending || !mail || total > 0 || none;
    $("remaining").textContent = !mail ? "メールを読み込んでいます" : sending ? "送信しています" :
      none ? "宛先がありません。キャンセルして宛先を入力してください。" :
      total ? "あと" + total + "件チェックすると送信できます。" : "すべて確認しました。";
  }

  function render() {
    pending = [];
    defaults = {};
    renderWarnings();
    renderRecipients();
    renderAttachments();
    renderMail();
    updateCounts();
  }

  function show(view) {
    $("view-check").hidden = view !== "check";
    $("view-settings").hidden = view !== "settings";
  }

  function onParentMessage(arg) {
    var msg = JSON.parse(arg.message);
    if (msg.type === "mail") {
      mail = msg;
      sending = false;
      $("open-settings").disabled = false;
      $("notice").hidden = !msg.changed;
      $("notice").textContent = msg.changed
        ? "確認中にメールが変更されました(" + msg.changed.join("、") + ")。内容を見て、もう一度「送信する」を押してください。" : "";
      render();
    } else if (msg.type === "saved" && saving) {
      var s = saving;
      saving = null;
      mail.ownDomains = msg.domains;
      if (msg.ok) s.resolve(); else s.reject();
    }
  }

  $("send").addEventListener("click", function () {
    sending = true;
    updateCounts();
    tell({ type: "send" });
  });
  $("cancel").addEventListener("click", function () { tell({ type: "cancel" }); });
  $("open-settings").addEventListener("click", function () {
    SendCheckSettings($("settings"), mail.commonDomains, mail.ownDomains, function (domains) {
      return new Promise(function (resolve, reject) {
        saving = { resolve: resolve, reject: reject };
        tell({ type: "saveDomains", domains: domains });
      });
    });
    show("settings");
  });
  $("close-settings").addEventListener("click", function () { show("check"); render(); });

  updateCounts();
  Office.context.ui.addHandlerAsync(Office.EventType.DialogParentMessageReceived, onParentMessage, function () {
    tell({ type: "ready" });
  });
});
