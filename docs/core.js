/* 判定ロジック。送信時の処理(commands.js)と各画面から使う。 */
globalThis.SendCheckCore = (() => {
  "use strict";

  const SETTING_KEY = "registeredDomains";
  const PART_LABELS = {
    from: "差出人",
    to: "TO",
    cc: "CC",
    bcc: "BCC",
    subject: "件名",
    attachments: "添付ファイル",
    body: "本文",
  };

  const nfkc = (text) => String(text ?? "").normalize("NFKC");
  const clip = (text) => {
    const s = text.trim();
    return s.length > 60 ? `${s.slice(0, 60)}…` : s;
  };

  // ---- ドメイン ----
  const DOMAIN = /^(\*\.)?([\p{L}\p{N}]([\p{L}\p{N}-]*[\p{L}\p{N}])?\.)+[\p{L}\p{N}-]{2,}$/u;

  function normalizeDomain(input) {
    const s = nfkc(input).trim().toLowerCase().split("@").at(-1).replace(/\.$/, "");
    return DOMAIN.test(s) ? s : null;
  }

  function parseDomains(text) {
    const ok = new Set();
    const bad = [];
    for (const token of String(text ?? "")
      .split(/[\s,;、，；]+/)
      .filter(Boolean)) {
      const domain = normalizeDomain(token);
      if (domain) ok.add(domain);
      else bad.push(token);
    }
    return { ok: [...ok], bad };
  }

  // 全員共通のドメイン。config.js のほか、manifest.xml のURL(?domains=…)でも指定できる
  function commonDomains(config, search) {
    const fromManifest = new URLSearchParams(search).get("domains") ?? "";
    return parseDomains([...(config.commonDomains ?? []), fromManifest].join("\n")).ok;
  }

  function domainOf(address) {
    const s = String(address ?? "")
      .trim()
      .toLowerCase();
    const at = s.lastIndexOf("@");
    return at > 0 ? s.slice(at + 1) : "";
  }

  // "example.jp" は完全一致。"*.example.jp" はサブドメインだけに一致。
  function isRegistered(address, domains) {
    const domain = domainOf(address);
    if (!domain) return false;
    return (domains ?? []).some((d) =>
      d.startsWith("*.") ? domain.length >= d.length && domain.endsWith(d.slice(1)) : domain === d,
    );
  }

  // ---- 添付忘れ ----
  // 返信・転送で引用された過去のメールは対象外にする。
  const QUOTE_LINE = /^-{3,}\s*(Original Message|元のメッセージ|Forwarded message|転送メッセージ)\s*-{3,}$/i;
  const QUOTE_FROM = /^[*]*(From|差出人|送信元)[*]*\s*[:：]/i;
  const QUOTE_DATE = /^\s*[*]*(Sent|Date|送信日時|日付|日時)[*]*\s*[:：]/im;

  function ownText(body) {
    const lines = String(body ?? "")
      .replace(/\r\n?/g, "\n")
      .split("\n");
    const quoted = lines.findIndex((line, i) => {
      const s = line.trim();
      return (
        QUOTE_LINE.test(s) || (QUOTE_FROM.test(s) && QUOTE_DATE.test(lines.slice(i + 1, i + 8).join("\n")))
      );
    });
    return lines
      .slice(0, quoted < 0 ? lines.length : quoted)
      .filter((line) => !/^\s*[>＞]/.test(line))
      .join("\n");
  }

  // 「送ります」など、このメールで渡すことを表す言い方。相手への依頼(お送りください、お送りいただけますか)は含めない
  const SEND =
    "(?:お送り|送付|送信|提出|共有|返送|転送|お届け|お渡し)を?(?:いた(?!だ)|致|しま|させ|申し)|送ります|送らせ|(?:お送り|送付)の(?:件|ご案内)";
  const LOOK =
    "ご?査収|ご(?:確認|覧|参照|一読)(?:を|の(?:ほど|程))?、?(?:よろしく|宜しく)?(?:お?願|くだ|下さ|いただ|頂)|確認を?(?:お願|くだ|下さ)";
  // あとで送る・紙で渡すという文と、すでに受け渡し済みの資料の話は対象外
  const LATER = /後日|後ほど|のちほど|別途|別便|郵送|郵便|持参|手渡|fax|ファックス/i;
  const PAST =
    /(?:送り|送付|送信|共有|提出|配布|お渡し|添付)(?:いた|致)?し?た|(?:いただ|頂)いた|(?:先日|先ほど|先程|以前).*(?:した|ました)/;

  // 「資料」+「お送りします」のように、書類を表す言葉と渡す言葉がそろった文を返す
  function findSendPhrase(text, documentWords) {
    const words = (documentWords ?? [])
      .filter(Boolean)
      .map((w) => nfkc(w).replace(/[.*+?^${}()|[\]\\]/g, "\\$&"));
    if (!words.length) return null;
    const phrase = new RegExp(`(?:${words.join("|")}|[一-龠]{2}書)([^。]{0,20}?)(${SEND}|(${LOOK}))`, "i");
    // 文の途中の改行はつなげて見る。空行と箇条書きでは区切る
    const sentences = nfkc(text).split(/[。!?]|\n\s*\n|\n(?=\s*[・●○■□◆◇※*-])/);
    for (const sentence of sentences) {
      const s = sentence.replace(/[ \t]*\n[ \t]*/g, "");
      // 「パスワード」の「ワード」などを書類と数えない
      const masked = s.replace(/(?:パス|キー)ワード|password|keyword/gi, (w) => "〓".repeat(w.length));
      const m = phrase.exec(masked);
      if (!m) continue;
      const context = s.slice(Math.max(0, m.index - 20), m.index) + m[0];
      if (LATER.test(context) || (m[3] && PAST.test(context))) continue;
      const from = s.length > 60 ? Math.max(0, m.index - 20) : 0;
      return (from ? "…" : "") + clip(s.slice(from));
    }
    return null;
  }

  // 文字数の上限({1,120}など)は、改行や空白のない長い本文で処理が終わらなくなるのを防ぐため
  const LINKED_NAME = /(?<!\S)\S{0,200}\s?<https?:[^>]{0,2000}>/gi;
  const FILE_NAME =
    /(?<![^\s<>"'「」『』【】\[\]、。,:;/\\|?*])([^\s<>"'「」『』【】\[\]、。,:;/\\|?*]{1,200}\.(?:xls[xmb]?|csv|doc[xm]?|ppt[xm]?|pdf|zip|jtdc?|jpe?g|png|tiff?|txt))(?![a-z0-9.@])/gi;
  const RECEIVED = /^.{0,12}(?:受け取|受領|拝受|拝見|確認(?:いた|致)?しま|ありがとう)/;

  // 本文と件名に書かれたファイル名のうち、添付にないものを返す
  function findMissingFiles(subject, body, attachedNames) {
    const keyOf = (name) =>
      nfkc(name)
        .toLowerCase()
        .replace(/\s|\(\d+\)(?=\.)/g, "");
    const attached = attachedNames.map(keyOf);
    // リンク付きのファイル名(OneDriveの共有など)とURLは除く
    const text = nfkc(`${subject ?? ""}\n${ownText(body)}`)
      .replace(LINKED_NAME, " ")
      .replace(/https?:\S+/gi, " ");
    const missing = new Set();
    for (const m of text.matchAll(FILE_NAME)) {
      if (RECEIVED.test(text.slice(m.index + m[0].length, m.index + m[0].length + 40))) continue;
      // 「(名簿.xlsx)」の始めのかっこは外し、「計画書(案).docx」のかっこは残す
      const name = m[1].includes(")") ? m[1].replace(/^\((?=[^)]*$)/, "") : m[1].replace(/^.*\(/, "");
      const key = keyOf(name);
      if (!attached.some((a) => key.endsWith(a) || a.endsWith(key))) missing.add(name);
    }
    return [...missing];
  }

  const SHARE_LINK =
    /https?:\/\/[^\s>]{0,200}(?:sharepoint\.com|onedrive\.|1drv\.ms|drive\.google\.com|box\.com|dropbox\.com)/i;

  // 添付がないメールで、添付に触れている一文を返す。なければ null。
  function findAttachmentMention(subject, body, attachmentWords, documentWords) {
    const text = `${subject ?? ""}\n\n${ownText(body)}`;
    const words = (attachmentWords ?? []).filter(Boolean).map((w) => nfkc(w).toLowerCase());
    const direct = text.split(/[\n。]/).find((s) => {
      const low = nfkc(s).toLowerCase();
      return words.some((w) => low.includes(w));
    });
    if (direct) return clip(direct);
    // クラウドの共有リンクで渡しているメールは、ここから先は見ない
    if (SHARE_LINK.test(text)) return null;
    return findSendPhrase(text, documentWords) ?? findMissingFiles(subject, body, [])[0] ?? null;
  }

  // ---- メールの読み取り ----
  // office.js のOutlook用の関数は、結果をコールバックで返す。await で待てるように包む
  function callAsync(target, method, ...args) {
    return new Promise((resolve, reject) => {
      target[method](...args, (result) => {
        if (result.status === Office.AsyncResultStatus.Succeeded) resolve(result.value);
        else reject(new Error(`${method}: ${result.error?.message}`));
      });
    });
  }

  async function readMail(item) {
    const [from, to, cc, bcc, subject, attachments, body] = await Promise.all([
      callAsync(item.from, "getAsync"),
      callAsync(item.to, "getAsync"),
      callAsync(item.cc, "getAsync"),
      callAsync(item.bcc, "getAsync"),
      callAsync(item.subject, "getAsync"),
      callAsync(item, "getAttachmentsAsync"),
      callAsync(item.body, "getAsync", "text"),
    ]);
    return {
      from,
      to: to ?? [],
      cc: cc ?? [],
      bcc: bcc ?? [],
      subject: subject ?? "",
      // 署名の画像など、本文に埋め込まれたものは除く
      attachments: (attachments ?? []).filter((a) => !a.isInline),
      body: body ?? "",
    };
  }

  // ---- 確認後に内容が変わっていないかの照合 ----
  // 項目ごとに、比べるための文字列を作る
  function snapshot(mail) {
    const addresses = (list) =>
      JSON.stringify(list.map((r) => (r.emailAddress || r.displayName || "").trim().toLowerCase()).sort());
    return {
      from: addresses(mail.from ? [mail.from] : []),
      to: addresses(mail.to),
      cc: addresses(mail.cc),
      bcc: addresses(mail.bcc),
      subject: mail.subject.trim(),
      attachments: JSON.stringify(mail.attachments.map((a) => JSON.stringify([a.name, a.size ?? 0])).sort()),
      // Outlookが自動で変える空白や改行の違いは無視する
      body: mail.body.replace(/[\s\u00a0\u200b\ufeff]+/g, ""),
    };
  }

  function changedParts(before, after) {
    return Object.keys(PART_LABELS)
      .filter((key) => before?.[key] !== after[key])
      .map((key) => PART_LABELS[key]);
  }

  function formatSize(bytes) {
    if (!bytes) return "";
    if (bytes < 1024) return `${bytes} B`;
    if (bytes < 1024 ** 2) return `${Math.round(bytes / 1024)} KB`;
    return `${(bytes / 1024 ** 2).toFixed(1)} MB`;
  }

  return {
    SETTING_KEY,
    normalizeDomain,
    parseDomains,
    commonDomains,
    isRegistered,
    findAttachmentMention,
    findMissingFiles,
    callAsync,
    readMail,
    snapshot,
    changedParts,
    formatSize,
  };
})();

// Node.jsの自動テストから読み込むとき
if (typeof module !== "undefined") module.exports = globalThis.SendCheckCore;
