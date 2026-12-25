/* 「送信」を押したときに動く処理。チェック画面を開き、結果に応じて送信を通すか止める。
   チェック画面はメールを直接読めないため、ここで読み取って渡す。 */

const DIALOG_CLOSED_BY_USER = 12006;
const BODY_LIMIT = 50000;
const RETRY = "もう一度「送信」を押してください。";
const MESSAGES = {
  load: `M-Amaを読み込めず、送信を止めました。${RETRY}`,
  open: `チェック画面を開けず、送信を止めました。${RETRY}`,
  read: `メールの内容を読み取れず、送信を止めました。${RETRY}`,
};

// 会議の招待と、OutlookOkanが動くclassic Outlookは対象外
function isTarget(item) {
  const { mailbox, platform } = Office.context;
  const isClassic = mailbox.diagnostics.hostName === "Outlook" && platform === Office.PlatformType.PC;
  return item.itemType === Office.MailboxEnums.ItemType.Message && !isClassic;
}

// 種別: 「HTML形式(返信)」のように表示する。読み取れなくても確認は続ける
async function readMailType(item) {
  const { callAsync } = SendCheckCore;
  const [format, compose] = await Promise.allSettled([
    callAsync(item.body, "getTypeAsync"),
    callAsync(item, "getComposeTypeAsync"),
  ]);
  const formatName = { html: "HTML形式", text: "テキスト形式" }[format.value] ?? "不明";
  const kind = { newMail: "新規", reply: "返信", forward: "転送" }[compose.value?.composeType];
  return kind ? `${formatName}(${kind})` : formatName;
}

async function readAll(item) {
  const [mail, mailType] = await Promise.all([SendCheckCore.readMail(item), readMailType(item)]);
  return { mail, mailType, snapshot: SendCheckCore.snapshot(mail) };
}

// 失敗したら null。先読みのときに使う
async function tryReadAll(item) {
  try {
    return await readAll(item);
  } catch (error) {
    console.error(error);
    return null;
  }
}

// チェック画面に渡す内容
function buildMessage({ mail, mailType }, changed) {
  const { commonDomains, findAttachmentMention, findMissingFiles, SETTING_KEY } = SendCheckCore;
  const { attachmentWords, documentWords } = SEND_CHECK_CONFIG;
  const { subject, body, attachments } = mail;
  const own = Office.context.roamingSettings.get(SETTING_KEY);
  const names = attachments.map((a) => a.name);
  return {
    ...mail,
    type: "mail",
    changed,
    mailType,
    attachments: attachments.map(({ name, size, attachmentType }) => ({ name, size, attachmentType })),
    mention: names.length ? null : findAttachmentMention(subject, body, attachmentWords, documentWords),
    missingFiles: names.length ? findMissingFiles(subject, body, names) : [],
    body: body.slice(0, BODY_LIMIT),
    bodyCut: body.length > BODY_LIMIT,
    domains: [...commonDomains(SEND_CHECK_CONFIG, location.search), ...(Array.isArray(own) ? own : [])],
  };
}

// 開けなかったときは、1回だけやり直す
async function openDialog() {
  const url = new URL("check.html?v=6", location.href).href;
  const options = { height: 85, width: 60, displayInIframe: true };
  const open = () => SendCheckCore.callAsync(Office.context.ui, "displayDialogAsync", url, options);
  try {
    return await open();
  } catch (error) {
    console.error(error);
    await new Promise((resolve) => setTimeout(resolve, 500));
    return open();
  }
}

// 開くまでにかかった時間。設定画面に出す(メールの内容は含めない)
function saveTimes(times) {
  try {
    localStorage.setItem("sendCheckTimes", JSON.stringify(times));
  } catch {
    // 記録できなくても送信には影響しない
  }
}

// manifest.xml から名前で呼ばれる
async function onItemSend(event) {
  const { item } = Office.context.mailbox;
  const startedAt = performance.now();
  const elapsed = () => performance.now() - startedAt;
  const times = { load: startedAt };
  let dialog = null;
  let shown = null; // チェック画面に出している内容
  let finished = false;

  // 必ずダイアログを閉じてから結果を返す
  function finish(allowEvent, message) {
    if (finished) return;
    finished = true;
    try {
      dialog?.close();
    } catch {
      // すでに閉じている
    }
    if (!message) {
      event.completed({ allowEvent });
      return;
    }
    const notice = { type: "errorMessage", message };
    item.notificationMessages.replaceAsync("sendCheck", notice, () => event.completed({ allowEvent }));
  }

  function show(current, changed) {
    if (finished) return;
    shown = current.snapshot;
    dialog.messageChild(JSON.stringify(buildMessage(current, changed)));
  }

  async function onReady(firstRead) {
    times.page = elapsed();
    show((await firstRead) ?? (await readAll(item)), null);
    saveTimes({ ...times, total: elapsed() });
  }

  // 確認中にメールが変わっていたら、送らずにもう一度見てもらう
  async function onSend() {
    const current = await readAll(item);
    const changed = SendCheckCore.changedParts(shown, current.snapshot);
    if (changed.length) show(current, changed);
    else finish(true);
  }

  async function readFirst() {
    const result = await tryReadAll(item);
    times.mail = elapsed();
    return result;
  }

  if (!isTarget(item)) {
    finish(true);
    return;
  }
  if (!globalThis.SendCheckCore || !globalThis.SEND_CHECK_CONFIG) {
    finish(false, MESSAGES.load);
    return;
  }

  // メールの読み取りと画面の準備を同時に進める。送信前にもう一度読んで照合するので、古い内容のまま送ることはない
  const firstRead = readFirst();
  try {
    dialog = await openDialog();
  } catch (error) {
    console.error(error);
    finish(false, MESSAGES.open);
    return;
  }
  times.frame = elapsed();

  dialog.addEventHandler(Office.EventType.DialogMessageReceived, async ({ message }) => {
    try {
      const { type } = JSON.parse(message);
      if (type === "ready") await onReady(firstRead);
      else if (type === "send") await onSend();
      else if (type === "cancel") finish(false);
    } catch (error) {
      console.error(error);
      finish(false, MESSAGES.read);
    }
  });
  // 右上の×はキャンセルとして扱う。ほかは、画面を読み込めなかったときなど
  dialog.addEventHandler(Office.EventType.DialogEventReceived, ({ error }) => {
    dialog = null;
    finish(false, error === DIALOG_CLOSED_BY_USER ? undefined : MESSAGES.open);
  });
}
