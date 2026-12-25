/* チェック画面。メールの内容は commands.js から受け取る。 */
Office.onReady(() => {
  "use strict";
  const { isRegistered, formatSize } = SendCheckCore;
  const { ui } = Office.context;
  const RECIPIENT_LIMIT = 1000; // Outlookが一度に返す宛先の上限
  const FIELDS = { to: "TO", cc: "CC", bcc: "BCC" };

  let mail = null; // 表示中のメール
  let sending = false;
  const manual = new Map(); // 利用者が自分で付け外ししたチェック
  const defaults = new Map(); // 表示中の項目と、その最初の状態

  const $ = (id) => document.getElementById(id);
  const el = (tag, className, ...children) => {
    const node = document.createElement(tag);
    if (className) node.className = className;
    node.append(...children);
    return node;
  };
  const tell = (type) => ui.messageParent(JSON.stringify({ type }));
  const isChecked = (key) => manual.get(key) ?? defaults.get(key);
  const countUnchecked = (keys) => keys.filter((key) => !isChecked(key)).length;

  // ---- 部品 ----
  function checkRow(key, checkedByDefault, ...content) {
    defaults.set(key, checkedByDefault);
    const box = el("input");
    box.type = "checkbox";
    box.checked = isChecked(key);
    box.addEventListener("change", () => {
      manual.set(key, box.checked);
      updateCounts();
    });
    return el("label", "check", box, el("span", "text", ...content));
  }

  function heading(title, keys) {
    const count = el("span", "count");
    count.dataset.keys = JSON.stringify(keys);
    return el("h2", "", title, count);
  }

  function warning(key, title, detail, confirmText) {
    return el(
      "div",
      "warning",
      el("div", "", el("strong", "", title), detail),
      checkRow(key, false, confirmText),
    );
  }

  // 同じ宛先や同じ名前のファイルが複数あっても、別々に確認できるようにする
  function withKeys(prefix, list, idOf) {
    const seen = new Map();
    return list.map((value) => {
      const id = idOf(value);
      const count = (seen.get(id) ?? 0) + 1;
      seen.set(id, count);
      return { value, key: `${prefix}|${id}|${count}` };
    });
  }

  function listSection(title, rows, emptyText, toItem) {
    const content = rows.length ? el("ul", "list", ...rows.map(toItem)) : el("p", "empty", emptyText);
    return [
      heading(
        title,
        rows.map((row) => row.key),
      ),
      content,
    ];
  }

  // ---- 宛先 ----
  function addressText(address) {
    const at = address.lastIndexOf("@");
    if (at <= 0) return el("span", "addr", address || "メールアドレスを取得できません");
    return el("span", "addr", address.slice(0, at + 1), el("b", "", address.slice(at + 1)));
  }

  function recipientItem({ value, key, registered }) {
    const { emailAddress = "", displayName = "", recipientType } = value;
    const content = [addressText(emailAddress)];
    if (displayName && displayName.toLowerCase() !== emailAddress.toLowerCase()) {
      content.unshift(el("span", "name", displayName));
    }
    if (recipientType === "distributionList") {
      content.push(el("span", "note", "配布リストです。含まれる宛先はここに表示されません。"));
    }
    return el("li", registered ? "" : "unregistered", checkRow(key, registered, ...content));
  }

  function recipientSection([field, title]) {
    const rows = withKeys(field, mail[field], (r) => (r.emailAddress || r.displayName || "").toLowerCase())
      .map((row) => ({ ...row, registered: isRegistered(row.value.emailAddress, mail.domains) }))
      // 自分で確認が必要な宛先を上に出す
      .sort((a, b) => a.registered - b.registered);
    return el("section", "", ...listSection(title, rows, "宛先なし", recipientItem));
  }

  // ---- 添付ファイル ----
  function attachmentItem({ value: { name, size, attachmentType }, key }) {
    const info = attachmentType === "cloud" ? "クラウド上のファイル(リンク)" : formatSize(size);
    const content = [el("span", "name", name)];
    if (info) content.push(el("span", "addr", info));
    return el("li", "", checkRow(key, false, ...content));
  }

  // ---- 警告 ----
  function buildWarnings() {
    const { mention, missingFiles = [] } = mail;
    const warnings = [];
    if (mention) {
      const detail = el("p", "", el("q", "", mention), " と書かれていますが、ファイルが添付されていません。");
      warnings.push(
        warning(`noatt|${mention}`, "添付を忘れていませんか", detail, "添付なしで問題ありません"),
      );
    }
    if (missingFiles.length) {
      const detail = el(
        "p",
        "",
        `本文か件名に書かれていますが、添付にありません: ${missingFiles.join("、")}`,
      );
      const key = `missing|${missingFiles.join("|")}`;
      warnings.push(warning(key, "添付されていないファイルがあります", detail, "このままで問題ありません"));
    }
    for (const [field, title] of Object.entries(FIELDS)) {
      if (mail[field].length < RECIPIENT_LIMIT) continue;
      const detail = el(
        "p",
        "",
        `${title}は${RECIPIENT_LIMIT}件までしか表示されません。残りはメールの画面で確認してください。`,
      );
      warnings.push(
        warning(
          `limit|${field}`,
          "宛先が多すぎて全部は表示できません",
          detail,
          `${title}の残りの宛先も確認しました`,
        ),
      );
    }
    return warnings;
  }

  // ---- 表示 ----
  function renderMailInfo() {
    const { displayName, emailAddress = "" } = mail.from ?? {};
    const body = mail.body.trim();
    $("m-from").textContent =
      displayName && displayName !== emailAddress ? `${displayName} <${emailAddress}>` : emailAddress;
    $("m-subject").textContent = mail.subject || "件名がありません";
    $("m-subject").classList.toggle("missing", !mail.subject);
    $("m-type").textContent = mail.mailType;
    $("m-body").textContent = body || "本文がありません";
    if (mail.bodyCut) $("m-body").append("\n\n(長いため、続きはメールの画面で確認してください)");
  }

  function statusText(unchecked, hasRecipient) {
    if (sending) return "送信しています";
    if (!hasRecipient) return "宛先がありません。キャンセルして宛先を入力してください。";
    return unchecked ? `あと${unchecked}件チェックすると送信できます。` : "すべて確認しました。";
  }

  function updateCounts() {
    for (const count of document.querySelectorAll("#pane .count")) {
      const keys = JSON.parse(count.dataset.keys);
      const unchecked = countUnchecked(keys);
      count.textContent = unchecked
        ? `未確認 ${unchecked}件`
        : keys.length
          ? `${keys.length}件 確認済み`
          : "";
      count.classList.toggle("todo", unchecked > 0);
    }
    const unchecked = countUnchecked([...defaults.keys()]);
    const hasRecipient = Object.keys(FIELDS).some((field) => mail[field].length);
    $("send").disabled = sending || unchecked > 0 || !hasRecipient;
    $("remaining").textContent = statusText(unchecked, hasRecipient);
  }

  function render() {
    defaults.clear();
    const attachments = withKeys("att", mail.attachments, (a) => `${a.name}|${a.size ?? 0}`);
    $("warnings").replaceChildren(...buildWarnings());
    $("recipients").replaceChildren(...Object.entries(FIELDS).map(recipientSection));
    $("attachments").replaceChildren(
      ...listSection("添付ファイル", attachments, "添付ファイルなし", attachmentItem),
    );
    renderMailInfo();
    updateCounts();
  }

  function onParentMessage({ message }) {
    const received = JSON.parse(message);
    if (received.type !== "mail") return;
    mail = received;
    sending = false;
    $("notice").hidden = !mail.changed;
    $("notice").textContent = mail.changed
      ? `確認中にメールが変更されました(${mail.changed.join("、")})。内容を見て、もう一度「送信する」を押してください。`
      : "";
    render();
  }

  $("send").addEventListener("click", () => {
    sending = true;
    updateCounts();
    tell("send");
  });
  $("cancel").addEventListener("click", () => tell("cancel"));

  ui.addHandlerAsync(Office.EventType.DialogParentMessageReceived, onParentMessage, () => tell("ready"));
});
