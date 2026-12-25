const test = require("node:test"),
  assert = require("node:assert");
const c = require("../docs/core.js");
const W = ["添付", "別添", "別紙", "同封", "attach", "enclosed"];
test("ドメインの正規化", () => {
  assert.equal(c.normalizeDomain(" @Town.Example.LG.jp "), "town.example.lg.jp");
  assert.equal(c.normalizeDomain("ｔｏｗｎ．ｌｇ．ｊｐ"), "town.lg.jp");
  assert.equal(c.normalizeDomain("a@x.jp"), "x.jp");
  assert.equal(c.normalizeDomain("*.lg.jp"), "*.lg.jp");
  for (const b of ["", "jp", "*", "*.jp.", "a b.jp", "-a.jp", "*.*"])
    if (b !== "*.jp.") assert.equal(c.normalizeDomain(b), null, b);
  assert.deepEqual(c.parseDomains("a.jp, b.jp、a.jp\n@@"), { ok: ["a.jp", "b.jp"], bad: ["@@"] });
});
test("登録ドメインの判定は似たドメインを通さない", () => {
  const d = ["example.lg.jp", "*.pref.lg.jp"];
  assert.ok(c.isRegistered("A@Example.LG.JP", d));
  for (const a of [
    "a@evil-example.lg.jp",
    "a@example.lg.jp.evil.com",
    "a@sub.example.lg.jp",
    "a@pref.lg.jp",
    "a@xpref.lg.jp",
    "",
    null,
    "example.lg.jp",
    '"a@example.lg.jp"@evil.com',
  ])
    assert.ok(!c.isRegistered(a, d), String(a));
  assert.ok(c.isRegistered("a@x.pref.lg.jp", d));
});
test("添付忘れの検出", () => {
  assert.equal(
    c.findAttachmentMention("", "お世話になります。\n資料を添付します。よろしく", W),
    "資料を添付します",
  );
  assert.ok(c.findAttachmentMention("別添資料の送付", "", W));
  assert.ok(c.findAttachmentMention("", "Please see ATTACHED", W));
  assert.equal(c.findAttachmentMention("会議", "明日お願いします", W), null);
});
require("../docs/config.js");
const cfg = globalThis.SEND_CHECK_CONFIG;
const D = (b) => c.findAttachmentMention("", b, cfg.attachmentWords, cfg.documentWords);
test("添付という言葉がなくても、書類を渡す文を拾う", () => {
  for (const b of [
    "会議の資料をお送りします",
    "Excelを送付いたします。",
    "エクセルファイルを送ります",
    "先日の会議の資料をお送りします",
    "申請書を提出します",
    "作成した資料をお送りします",
    "ご依頼いただいた資料をお送りいたします",
    "資料をご確認ください",
    "議事録（案）を共有しますので、ご覧ください",
    "見積書をご査収ください",
    "打合せの資料を\r\nお送りします",
    "名簿の確認をお願いします",
    "計画書.docx を直しました",
  ])
    assert.ok(D(b), b);
});
test("書類の言葉だけ・依頼・あとで送る・受け取り済みでは警告しない", () => {
  for (const b of [
    "資料は明日の会議で配ります",
    "Excelで作成してください",
    "資料をお送りください",
    "資料をお送りいただけますか",
    "資料をお送りいただきありがとうございます",
    "書類は後日お送りします",
    "申請書は別途郵送いたします",
    "先ほどお送りした資料をご確認ください",
    "パスワードをお送りします",
    "資料.pdfを受け取りました",
    "資料を共有します\nhttps://x.sharepoint.com/a",
    "承知しました。\n> 資料をお送りします",
    "明日の件、ご確認ください",
  ])
    assert.equal(D(b), null, b);
});
test("本文のファイル名と添付を照合する", () => {
  const f = (b, n) => c.findMissingFiles("", b, n);
  assert.deepEqual(f("計画書.docx と、名簿.xlsx をお送りします", ["計画書.docx"]), ["名簿.xlsx"]);
  assert.deepEqual(f("本日の計画書.docxと（名簿.xlsx）", ["計画書.docx", "名簿 (1).xlsx"]), []);
  assert.deepEqual(f("計画書(案).DOCX", ["計画書（案）.docx"]), []);
  assert.deepEqual(f("https://a.jp/x.pdf 資料.pdf<https://b.jp/s>", ["y.pdf"]), []);
});
test("引用された過去のメールは見ない", () => {
  assert.equal(
    c.findAttachmentMention(
      "Re: 件",
      "承知しました。\n\n差出人: 山田\n送信日時: 2026年\n宛先: 私\n件名: 件\n\n資料を添付します",
      W,
    ),
    null,
  );
  assert.equal(c.findAttachmentMention("Re: 件", "了解\n-----Original Message-----\n添付します", W), null);
  assert.equal(c.findAttachmentMention("Re: 件", "了解\n> 添付します", W), null);
  assert.ok(c.findAttachmentMention("", "From: 役場より\n資料を添付します", W));
});
const mail = () => ({
  from: { emailAddress: "me@a.jp" },
  to: [{ emailAddress: "X@a.jp" }, { emailAddress: "y@a.jp" }],
  cc: [],
  bcc: [],
  subject: "件",
  attachments: [{ name: "a.pdf", size: 3 }],
  body: "本文\r\nです",
});
test("照合: 変更を項目名で示し、空白や順番の違いは無視する", () => {
  const base = c.snapshot(mail());
  let m = mail();
  m.to.reverse();
  m.body = "本文 \nです\n";
  assert.deepEqual(c.changedParts(base, c.snapshot(m)), []);
  m = mail();
  m.bcc.push({ emailAddress: "z@b.jp" });
  m.body += "追記";
  assert.deepEqual(c.changedParts(base, c.snapshot(m)), ["BCC", "本文"]);
  m = mail();
  m.attachments[0].name = "b.pdf";
  assert.deepEqual(c.changedParts(base, c.snapshot(m)), ["添付ファイル"]);
});
test("マニフェストに配信場所が入る", () => {
  const x = require("../docs/manifest-template.js")("https://h.example/app/", "A&B");
  assert.ok(
    x.includes("https://h.example/app/commands.html") &&
      x.includes("<AppDomain>https://h.example</AppDomain>") &&
      x.includes("A&#38;B") &&
      !x.includes("@@"),
  );
});

test("空白や改行のない長い本文でも、判定がすぐ終わる", () => {
  for (const body of [
    "あ".repeat(100000),
    "a".repeat(100000),
    "(".repeat(100000),
    "https://a.jp/".repeat(8000),
    "資料".repeat(50000),
  ]) {
    const start = performance.now();
    c.findMissingFiles("", body, ["a.pdf"]);
    c.findAttachmentMention("", body, cfg.attachmentWords, cfg.documentWords);
    const ms = performance.now() - start;
    assert.ok(ms < 500, `${body.slice(0, 8)}…: ${Math.round(ms)}ms`);
  }
});
test("参照の版番号(?v=)がすべて同じ", () => {
  const fs = require("fs"),
    dir = __dirname + "/../docs/",
    found = new Set();
  for (const f of fs.readdirSync(dir).filter((n) => /\.(html|js)$/.test(n))) {
    const text = fs.readFileSync(dir + f, "utf8");
    for (const m of text.matchAll(/\?v=(\d+)/g)) found.add(m[1]);
    assert.doesNotMatch(text, /(?:src|href)="[\w-]+\.(?:js|css)"/, f);
  }
  assert.equal(found.size, 1, [...found].join());
});
