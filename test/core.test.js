const test = require("node:test"), assert = require("node:assert");
const c = require("../docs/core.js");
const W = ["添付", "別添", "別紙", "同封", "attach", "enclosed"];
test("ドメインの正規化", () => {
  assert.equal(c.normalizeDomain(" @Town.Example.LG.jp "), "town.example.lg.jp");
  assert.equal(c.normalizeDomain("ｔｏｗｎ．ｌｇ．ｊｐ"), "town.lg.jp");
  assert.equal(c.normalizeDomain("a@x.jp"), "x.jp");
  assert.equal(c.normalizeDomain("*.lg.jp"), "*.lg.jp");
  for (const b of ["", "jp", "*", "*.jp.", "a b.jp", "-a.jp", "*.*"]) if (b !== "*.jp.") assert.equal(c.normalizeDomain(b), null, b);
  assert.deepEqual(c.parseDomains("a.jp, b.jp、a.jp\n@@"), { ok: ["a.jp", "b.jp"], bad: ["@@"] });
});
test("登録ドメインの判定は似たドメインを通さない", () => {
  const d = ["example.lg.jp", "*.pref.lg.jp"];
  assert.ok(c.isRegistered("A@Example.LG.JP", d));
  for (const a of ["a@evil-example.lg.jp", "a@example.lg.jp.evil.com", "a@sub.example.lg.jp", "a@pref.lg.jp", "a@xpref.lg.jp", "", null, "example.lg.jp", "\"a@example.lg.jp\"@evil.com"])
    assert.ok(!c.isRegistered(a, d), String(a));
  assert.ok(c.isRegistered("a@x.pref.lg.jp", d));
});
test("添付忘れの検出", () => {
  assert.equal(c.findAttachmentMention("", "お世話になります。\n資料を添付します。よろしく", W), "資料を添付します");
  assert.ok(c.findAttachmentMention("別添資料の送付", "", W));
  assert.ok(c.findAttachmentMention("", "Please see ATTACHED", W));
  assert.equal(c.findAttachmentMention("会議", "明日お願いします", W), null);
});
test("引用された過去のメールは見ない", () => {
  assert.equal(c.findAttachmentMention("Re: 件", "承知しました。\n\n差出人: 山田\n送信日時: 2026年\n宛先: 私\n件名: 件\n\n資料を添付します", W), null);
  assert.equal(c.findAttachmentMention("Re: 件", "了解\n-----Original Message-----\n添付します", W), null);
  assert.equal(c.findAttachmentMention("Re: 件", "了解\n> 添付します", W), null);
  assert.ok(c.findAttachmentMention("", "From: 役場より\n資料を添付します", W));
});
const mail = () => ({ from: { emailAddress: "me@a.jp" }, to: [{ emailAddress: "X@a.jp" }, { emailAddress: "y@a.jp" }], cc: [], bcc: [], subject: "件", attachments: [{ name: "a.pdf", size: 3 }], body: "本文\r\nです" });
test("照合: 変更を項目名で示し、空白や順番の違いは無視する", async () => {
  const base = await c.fingerprint(mail());
  let m = mail(); m.to.reverse(); m.body = "本文 \nです\n";
  assert.deepEqual(c.changedParts(base, await c.fingerprint(m)), []);
  m = mail(); m.bcc.push({ emailAddress: "z@b.jp" }); m.body += "追記";
  assert.deepEqual(c.changedParts(base, await c.fingerprint(m)), ["BCC", "本文"]);
  m = mail(); m.attachments[0].name = "b.pdf";
  assert.deepEqual(c.changedParts(base, await c.fingerprint(m)), ["添付ファイル"]);
});
test("マニフェストに配信場所が入る", () => {
  const x = require("../docs/manifest-template.js")("https://h.example/app/", "A&B");
  assert.ok(x.includes('https://h.example/app/commands.html') && x.includes("<AppDomain>https://h.example</AppDomain>") && x.includes("A&#38;B") && !x.includes("@@"));
});
