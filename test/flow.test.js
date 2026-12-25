// 実際の画面と送信処理を、Outlookを模した環境(demo.html)で動かして確かめる
const test = require("node:test"), assert = require("node:assert"), path = require("path");
const { chromium } = require("playwright");
let b;
test.before(async () => { b = await chromium.launch(); });
test.after(() => b.close());
async function open(size) {
  const p = await b.newPage({ viewport: size || { width: 1200, height: 800 } });
  p.errors = []; p.on("pageerror", e => p.errors.push(e.message)); p.setDefaultTimeout(5000);
  await p.goto("file://" + path.join(__dirname, "../demo.html"));
  return p;
}
async function press(p) { await p.click("#outlook-send"); await p.waitForSelector("#recipients section"); }
async function checkAll(p) { for (const c of await p.$$("#view-check input[type=checkbox]")) if (!(await c.isChecked())) await c.check(); }
const results = p => p.evaluate(() => Demo.results);
const waitResult = (p, n) => p.waitForFunction(n => Demo.results.length === n, n);

test("送信を押すと直接チェック画面が出て、全部チェックすると送信される", async () => {
  const p = await open(); await press(p);
  const rows = await p.$$eval("#recipients .check", l => l.map(x => [x.textContent, x.querySelector("input").checked]));
  assert.deepEqual(rows.map(r => r[1]), [false, true, true]); assert.match(rows[0][0], /aozora/);
  assert.match(await p.textContent("#warnings"), /添付を忘れていませんか/);
  assert.ok(await p.isDisabled("#send")); assert.match(await p.textContent("#remaining"), /あと2件/);
  assert.equal(await p.textContent("#m-type"), "HTML形式(新規)"); assert.match(await p.textContent("#m-from"), /tanaka@/);
  assert.deepEqual(await results(p), []);
  await checkAll(p); await p.click("#send"); await waitResult(p, 1);
  assert.deepEqual(await results(p), [true]); assert.ok(await p.isHidden("#modal")); assert.deepEqual(p.errors, []);
});
test("キャンセルと×は送信せず、次に押すと最初から確認になる", async () => {
  const p = await open(); await press(p); await checkAll(p); await p.click("#cancel"); await waitResult(p, 1);
  await press(p); assert.match(await p.textContent("#remaining"), /あと2件/);
  await p.evaluate(() => Demo.closeByX()); await waitResult(p, 2); assert.deepEqual(await results(p), [false, false]);
});
test("添付ファイルは1つずつ未チェックで並び、埋め込み画像は出ない", async () => {
  const p = await open(); await p.check("#f-att1"); await p.check("#f-att2"); await press(p);
  assert.equal(await p.locator("#attachments .check").count(), 2); assert.equal(await p.locator("#warnings .warning").count(), 0);
  assert.ok(!(await p.textContent("#attachments")).includes("logo.png"));
});
test("確認中にメールが変わったら送らず、足された宛先だけ未チェックで出す", async () => {
  const p = await open(); await press(p); await checkAll(p);
  await p.evaluate(() => { document.getElementById("f-bcc").value = "x@other.example.net"; });
  await p.click("#send"); await p.waitForSelector("#notice:not([hidden])");
  assert.match(await p.textContent("#notice"), /BCC/); assert.match(await p.textContent("#remaining"), /あと1件/);
  assert.deepEqual(await results(p), []);
  await checkAll(p); await p.click("#send"); await waitResult(p, 1); assert.deepEqual(await results(p), [true]);
});
test("設定で足したドメインは最初からチェック済みになり、手で外したものは外れたまま", async () => {
  const p = await open(); await press(p); await p.locator("#recipients .check", { hasText: "sato@" }).locator("input").uncheck();
  await p.click("#open-settings"); await p.fill("#domain-input", "だめ"); await p.click("#settings form button");
  assert.match(await p.textContent(".settings-msg"), /読み取れません/);
  await p.fill("#domain-input", "info@aozora.example.com"); await p.click("#settings form button");
  await p.waitForSelector(".domains li:nth-child(2)"); await p.click("#close-settings");
  assert.ok(await p.locator("#recipients .check", { hasText: "aozora" }).locator("input").isChecked());
  assert.ok(!(await p.locator("#recipients .check", { hasText: "sato@" }).locator("input").isChecked()));
  await p.click("#cancel"); await waitResult(p, 1); await press(p);
  assert.ok(await p.locator("#recipients .check", { hasText: "aozora" }).locator("input").isChecked());
  await p.evaluate(() => Demo.failSave(true)); await p.click("#open-settings"); await p.locator(".domains button").first().click();
  await p.waitForSelector(".settings-msg.error"); assert.equal(await p.locator(".domains li").count(), 2);
});
test("読み取りや画面表示に失敗したら、理由を出して送信しない", async () => {
  let p = await open(); await p.evaluate(() => Demo.failBody(true)); await p.click("#outlook-send"); await waitResult(p, 1);
  assert.deepEqual(await results(p), [false]); assert.match((await p.evaluate(() => Demo.notes))[0], /読み取れず/);
  p = await open(); await p.evaluate(() => Demo.failOpen(2)); await p.click("#outlook-send"); await waitResult(p, 1);
  assert.deepEqual(await results(p), [false]); assert.match((await p.evaluate(() => Demo.notes))[0], /開けず/);
  p = await open(); await p.evaluate(() => Demo.failOpen(1)); await press(p);
});
test("会議の招待とclassic Outlookは素通しする", async () => {
  let p = await open(); await p.evaluate(() => { Demo.item.itemType = "appointment"; }); await p.click("#outlook-send"); await waitResult(p, 1);
  assert.deepEqual(await results(p), [true]);
  p = await open(); await p.evaluate(() => { Office.context.platform = "PC"; Office.context.mailbox.diagnostics.hostName = "Outlook"; });
  await p.click("#outlook-send"); await waitResult(p, 1); assert.deepEqual(await results(p), [true]);
  p = await open(); await p.evaluate(() => { Office.context.platform = "PC"; }); await press(p);
});
test("宛先がないと送信できない・HTMLは文字として表示する・狭い幅でも横にはみ出さない", async () => {
  const p = await open({ width: 360, height: 700 });
  await p.fill("#f-to", ""); await p.fill("#f-cc", ""); await p.fill("#f-subject", "<b>x</b>"); await press(p);
  assert.ok(await p.isDisabled("#send")); assert.match(await p.textContent("#remaining"), /宛先がありません/); await p.click("#cancel");
  await p.fill("#f-cc", "<img src=x onerror=window.hacked=1> <a@b.example>"); await press(p);
  assert.equal(await p.textContent("#m-subject"), "<b>x</b>"); assert.equal(await p.evaluate(() => window.hacked), undefined);
  assert.ok(await p.evaluate(() => document.documentElement.scrollWidth <= innerWidth && document.querySelector("#pane main").scrollWidth <= innerWidth));
});
