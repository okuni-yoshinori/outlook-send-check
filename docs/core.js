/* 判定ロジック。画面と送信イベントの両方から使います。 */
(function (root, factory) {
  var api = factory();
  if (typeof module === "object" && module.exports) module.exports = api;
  else root.SendCheckCore = api;
})(typeof self !== "undefined" ? self : this, function () {
  "use strict";

  var PART_LABELS = {
    from: "差出人", to: "TO", cc: "CC", bcc: "BCC",
    subject: "件名", attachments: "添付ファイル", body: "本文"
  };

  // ---- ドメイン ----
  function normalizeDomain(input) {
    var s = String(input || "").normalize("NFKC").trim().toLowerCase();
    if (s.indexOf("@") >= 0) s = s.slice(s.lastIndexOf("@") + 1);
    s = s.replace(/\.$/, "");
    return /^(\*\.)?([\p{L}\p{N}]([\p{L}\p{N}-]*[\p{L}\p{N}])?\.)+[\p{L}\p{N}-]{2,}$/u.test(s) ? s : null;
  }

  function parseDomains(text) {
    var ok = [], bad = [];
    String(text || "").split(/[\s,;、，；]+/).filter(Boolean).forEach(function (t) {
      var d = normalizeDomain(t);
      if (!d) bad.push(t);
      else if (ok.indexOf(d) < 0) ok.push(d);
    });
    return { ok: ok, bad: bad };
  }

  function domainOf(address) {
    var a = String(address || "").trim().toLowerCase();
    var i = a.lastIndexOf("@");
    return i > 0 ? a.slice(i + 1) : "";
  }

  // "example.jp" は完全一致。"*.example.jp" はサブドメインだけに一致。
  function isRegistered(address, domains) {
    var d = domainOf(address);
    if (!d) return false;
    return (domains || []).some(function (p) {
      return p.indexOf("*.") === 0 ? d.length > p.length - 1 && d.endsWith(p.slice(1)) : d === p;
    });
  }

  // ---- 添付忘れ ----
  // 返信・転送で引用された過去のメールは対象外にする。
  function ownText(body) {
    var lines = String(body || "").replace(/\r\n?/g, "\n").split("\n");
    var end = lines.length;
    for (var i = 0; i < lines.length; i++) {
      var l = lines[i].trim();
      if (/^-{3,}\s*(Original Message|元のメッセージ|Forwarded message|転送メッセージ)\s*-{3,}$/i.test(l)) { end = i; break; }
      if (/^[*]*(From|差出人|送信元)[*]*\s*[:：]/i.test(l)) {
        var next = lines.slice(i + 1, i + 8).join("\n");
        if (/^\s*[*]*(Sent|Date|送信日時|日付|日時)[*]*\s*[:：]/im.test(next)) { end = i; break; }
      }
    }
    return lines.slice(0, end).filter(function (l) { return !/^\s*[>＞]/.test(l); }).join("\n");
  }

  function nfkc(s) { return String(s || "").normalize("NFKC"); }
  function clip(s) { s = s.trim(); return s.length > 60 ? s.slice(0, 60) + "…" : s; }

  // 「送ります」など、このメールで渡すことを表す言い方。相手への依頼(お送りください、お送りいただけますか)は含めない
  var SEND = "(?:お送り|送付|送信|提出|共有|返送|転送|お届け|お渡し)を?(?:いた(?!だ)|致|しま|させ|申し)|送ります|送らせ|(?:お送り|送付)の(?:件|ご案内)";
  var LOOK = "ご?査収|ご(?:確認|覧|参照|一読)(?:を|の(?:ほど|程))?、?(?:よろしく|宜しく)?(?:お?願|くだ|下さ|いただ|頂)|確認を?(?:お願|くだ|下さ)";
  // あとで送る・紙で渡すという文と、すでに受け渡し済みの資料の話は対象外
  var LATER = /後日|後ほど|のちほど|別途|別便|郵送|郵便|持参|手渡|fax|ファックス/i;
  var PAST = /(?:送り|送付|送信|共有|提出|配布|お渡し|添付)(?:いた|致)?し?た|(?:いただ|頂)いた|(?:先日|先ほど|先程|以前).*(?:した|ました)/;

  // 「資料」+「お送りします」のように、書類を表す言葉と渡す言葉がそろった文を返す
  function findSendPhrase(text, docWords) {
    var words = (docWords || []).filter(Boolean).map(function (w) { return nfkc(w).replace(/[.*+?^${}()|[\]\\]/g, "\\$&"); });
    if (!words.length) return null;
    var re = new RegExp("(?:" + words.join("|") + "|[一-龠]{2}書)([^。]{0,20}?)(" + SEND + "|(" + LOOK + "))", "i");
    // 文の途中の改行はつなげて見る。空行と箇条書きでは区切る
    var parts = nfkc(text).split(/[。!?]|\n\s*\n|\n(?=\s*[・●○■□◆◇※*-])/);
    for (var i = 0; i < parts.length; i++) {
      var s = parts[i].replace(/[ \t]*\n[ \t]*/g, "");
      var m = re.exec(s.replace(/(?:パス|キー)ワード|password|keyword/gi, function (w) { return "〓".repeat(w.length); }));
      if (!m) continue;
      var before = s.slice(Math.max(0, m.index - 20), m.index);
      if (LATER.test(before + m[0])) continue;
      if (m[3] && PAST.test(before + m[0])) continue;
      var from = s.length > 60 ? Math.max(0, m.index - 20) : 0;
      return (from ? "…" : "") + clip(s.slice(from));
    }
    return null;
  }

  // 本文と件名に書かれたファイル名のうち、添付にないものを返す
  function findMissingFiles(subject, body, names) {
    function key(n) { return nfkc(n).toLowerCase().replace(/\s|\(\d+\)(?=\.)/g, ""); }
    // リンク付きのファイル名(OneDriveの共有など)とURLは除く
    var text = nfkc(subject + "\n" + ownText(body)).replace(/[^\s]*\s?<https?:[^>]*>/gi, " ").replace(/https?:\S+/gi, " ");
    var re = /([^\s<>"'「」『』【】\[\]、。,:;\/\\|?*]+\.(?:xls[xmb]?|csv|doc[xm]?|ppt[xm]?|pdf|zip|jtdc?|jpe?g|png|tiff?|txt))(?![a-z0-9.@])/gi;
    var have = names.map(key), out = [], m;
    while ((m = re.exec(text))) {
      if (/^.{0,12}(?:受け取|受領|拝受|拝見|確認(?:いた|致)?しま|ありがとう)/.test(text.slice(re.lastIndex))) continue;
      var name = m[1].indexOf(")") < 0 ? m[1].replace(/^.*\(/, "") : m[1].replace(/^\((?=[^)]*$)/, "");
      var k = key(name);
      if (!have.some(function (h) { return h === k || k.endsWith(h) || h.endsWith(k); }) && out.indexOf(name) < 0) out.push(name);
    }
    return out;
  }

  // 添付がないメールで、添付に触れている一文を返す。なければ null。
  function findAttachmentMention(subject, body, words, docWords) {
    var text = String(subject || "") + "\n\n" + ownText(body);
    var parts = text.split(/[\n。]/);
    for (var i = 0; i < parts.length; i++) {
      var low = nfkc(parts[i]).toLowerCase();
      var hit = (words || []).some(function (w) { return w && low.indexOf(nfkc(w).toLowerCase()) >= 0; });
      if (hit) return clip(parts[i]);
    }
    // クラウドの共有リンクで渡しているメールは、ここから先は見ない
    if (/https?:\/\/[^\s>]*(?:sharepoint\.com|onedrive\.|1drv\.ms|drive\.google\.com|box\.com|dropbox\.com)/i.test(text)) return null;
    return findSendPhrase(text, docWords) || findMissingFiles(subject || "", body, [])[0] || null;
  }

  // ---- メールの読み取り ----
  function call(target, method, args) {
    return new Promise(function (resolve, reject) {
      target[method].apply(target, (args || []).concat(function (r) {
        if (r.status === Office.AsyncResultStatus.Succeeded) resolve(r.value);
        else reject(new Error(method + ": " + (r.error && r.error.message)));
      }));
    });
  }

  function readMail(item) {
    return Promise.all([
      call(item.from, "getAsync"),
      call(item.to, "getAsync"),
      call(item.cc, "getAsync"),
      call(item.bcc, "getAsync"),
      call(item.subject, "getAsync"),
      call(item, "getAttachmentsAsync"),
      call(item.body, "getAsync", ["text"])
    ]).then(function (v) {
      return {
        from: v[0], to: v[1] || [], cc: v[2] || [], bcc: v[3] || [], subject: v[4] || "",
        // 署名の画像など、本文に埋め込まれたものは除く
        attachments: (v[5] || []).filter(function (a) { return !a.isInline; }),
        body: v[6] || ""
      };
    });
  }

  // ---- 確認後に内容が変わっていないかの照合 ----
  function sha256(text) {
    return crypto.subtle.digest("SHA-256", new TextEncoder().encode(text)).then(function (buf) {
      return Array.from(new Uint8Array(buf)).map(function (b) {
        return b.toString(16).padStart(2, "0");
      }).join("");
    });
  }

  function fingerprint(mail) {
    function addrs(list) {
      return list.map(function (r) {
        return (r.emailAddress || r.displayName || "").trim().toLowerCase();
      }).sort();
    }
    var parts = {
      from: addrs(mail.from ? [mail.from] : []),
      to: addrs(mail.to), cc: addrs(mail.cc), bcc: addrs(mail.bcc),
      subject: mail.subject.trim(),
      attachments: mail.attachments.map(function (a) { return [a.name, a.size || 0]; })
        .sort(function (a, b) { return JSON.stringify(a) < JSON.stringify(b) ? -1 : 1; }),
      // Outlookが自動で変える空白や改行の違いは無視する
      body: mail.body.replace(/[\s\u00a0\u200b\ufeff]+/g, "")
    };
    var keys = Object.keys(parts);
    return Promise.all(keys.map(function (k) { return sha256(JSON.stringify(parts[k])); }))
      .then(function (hashes) {
        var out = {};
        keys.forEach(function (k, i) { out[k] = hashes[i]; });
        return out;
      });
  }

  function changedParts(before, after) {
    return Object.keys(PART_LABELS).filter(function (k) { return !before || before[k] !== after[k]; })
      .map(function (k) { return PART_LABELS[k]; });
  }

  function formatSize(n) {
    if (!n) return "";
    if (n < 1024) return n + " B";
    if (n < 1048576) return Math.round(n / 1024) + " KB";
    return (n / 1048576).toFixed(1) + " MB";
  }

  return {
    normalizeDomain: normalizeDomain, parseDomains: parseDomains,
    domainOf: domainOf, isRegistered: isRegistered, ownText: ownText,
    findAttachmentMention: findAttachmentMention, findMissingFiles: findMissingFiles, call: call, readMail: readMail,
    fingerprint: fingerprint, changedParts: changedParts, formatSize: formatSize
  };
});
