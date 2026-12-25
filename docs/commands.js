/* 「送信」を押したときに動く処理。チェック画面を開き、結果に応じて送信を通すか止める。
   チェック画面はメールを直接読めないため、ここで読み取って渡す。 */
var SEND_CHECK_SETTING_KEY = "registeredDomains";

function onItemSend(event) {
  var core = window.SendCheckCore;
  var config = window.SEND_CHECK_CONFIG;
  var ctx = Office.context;
  var item = ctx.mailbox.item;
  var dialog = null, shown = null, finished = false;
  // 開くまでにかかった時間。設定画面に出す(メールの内容は含めない)
  var pressed = performance.now(), times = { load: pressed };

  // 会議の招待と、OutlookOkanが動くclassic Outlookは対象外
  var classic = ctx.mailbox.diagnostics.hostName === "Outlook" && ctx.platform === Office.PlatformType.PC;
  if (item.itemType !== Office.MailboxEnums.ItemType.Message || classic) {
    event.completed({ allowEvent: true });
    return;
  }

  // 必ずダイアログを閉じてから結果を返す
  function finish(allow, message) {
    if (finished) return;
    finished = true;
    if (dialog) { try { dialog.close(); } catch (e) { /* すでに閉じている */ } }
    if (!allow && message) {
      item.notificationMessages.replaceAsync("sendCheck", { type: "errorMessage", message: message }, function () {
        event.completed({ allowEvent: false });
      });
    } else {
      event.completed({ allowEvent: allow });
    }
  }

  // 全員共通のドメイン。config.js のほか、manifest.xml のURL(?domains=…)でも指定できる
  function commonDomains() {
    var fromManifest = new URLSearchParams(location.search).get("domains") || "";
    return core.parseDomains((config.commonDomains || []).concat(fromManifest).join("\n")).ok;
  }

  function ownDomains() {
    var v = ctx.roamingSettings.get(SEND_CHECK_SETTING_KEY);
    return Array.isArray(v) ? v : [];
  }

  // 種別: 「HTML形式(返信)」のように表示する
  function readType() {
    var kinds = { newMail: "新規", reply: "返信", forward: "転送" };
    return Promise.all([
      core.call(item.body, "getTypeAsync").catch(function () { return ""; }),
      core.call(item, "getComposeTypeAsync").catch(function () { return {}; })
    ]).then(function (v) {
      var format = v[0] === "html" ? "HTML形式" : v[0] === "text" ? "テキスト形式" : "不明";
      var kind = kinds[(v[1] || {}).composeType];
      return kind ? format + "(" + kind + ")" : format;
    });
  }

  function read() {
    return Promise.all([core.readMail(item), readType()]).then(function (v) {
      return core.fingerprint(v[0]).then(function (fp) { return { mail: v[0], type: v[1], fp: fp }; });
    });
  }

  function post(message) { dialog.messageChild(JSON.stringify(message)); }

  function postMail(r, changed) {
    var m = r.mail;
    shown = r.fp;
    post({
      type: "mail",
      changed: changed,
      mailType: r.type,
      from: m.from, to: m.to, cc: m.cc, bcc: m.bcc, subject: m.subject,
      attachments: m.attachments.map(function (a) { return { name: a.name, size: a.size, attachmentType: a.attachmentType }; }),
      mention: m.attachments.length ? null : core.findAttachmentMention(m.subject, m.body, config.attachmentWords, config.documentWords),
      missingFiles: m.attachments.length ? core.findMissingFiles(m.subject, m.body, m.attachments.map(function (a) { return a.name; })) : [],
      body: m.body.slice(0, 50000),
      bodyCut: m.body.length > 50000,
      domains: commonDomains().concat(ownDomains())
    });
  }

  function failedToRead(e) {
    console.error(e);
    finish(false, "メールの内容を読み取れず、送信を止めました。もう一度「送信」を押してください。");
  }

  function onMessage(arg) {
    var msg;
    try { msg = JSON.parse(arg.message); } catch (e) { return; }
    if (msg.type === "ready") {
      times.page = performance.now() - pressed;
      // 先に読んでおいた内容を使う。失敗していたら、もう一度だけ読む
      first.catch(read).then(function (r) { postMail(r, null); saveTimes(); }).catch(failedToRead);
    } else if (msg.type === "send") {
      // 確認中にメールが変わっていたら、送らずにもう一度見てもらう
      read().then(function (r) {
        var changed = core.changedParts(shown, r.fp);
        if (changed.length) postMail(r, changed);
        else finish(true);
      }).catch(failedToRead);
    } else if (msg.type === "cancel") {
      finish(false);
    }
  }

  function saveTimes() {
    times.total = performance.now() - pressed;
    try { localStorage.setItem("sendCheckTimes", JSON.stringify(times)); } catch (e) { /* 記録できなくても送信には影響しない */ }
  }

  function open(retry) {
    var url = new URL("check.html?v=5", location.href).href;
    ctx.ui.displayDialogAsync(url, { height: 85, width: 60, displayInIframe: true }, function (r) {
      if (r.status !== Office.AsyncResultStatus.Succeeded) {
        console.error(r.error);
        if (retry) setTimeout(function () { open(false); }, 500);
        else finish(false, "チェック画面を開けず、送信を止めました。もう一度「送信」を押してください。");
        return;
      }
      dialog = r.value;
      times.frame = performance.now() - pressed;
      dialog.addEventHandler(Office.EventType.DialogMessageReceived, onMessage);
      // 右上の×で閉じたときもキャンセルとして扱う
      dialog.addEventHandler(Office.EventType.DialogEventReceived, function () { dialog = null; finish(false); });
    });
  }

  if (!core || !config) { finish(false, "M-Amaを読み込めず、送信を止めました。もう一度「送信」を押してください。"); return; }
  // メールの読み取りと画面の準備を同時に進める。送信前にもう一度読んで照合するので、古い内容のまま送ることはない
  var first = read();
  first.then(function () { times.mail = performance.now() - pressed; }, function () {});
  open(true);
}
