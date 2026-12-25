// 実際の画面と送信処理を、Outlookを模した環境(demo.html)で動かして確かめる
const test = require("node:test"),
  assert = require("node:assert"),
  path = require("path");
const { chromium } = require("playwright");
let b;
test.before(async () => {
  b = await chromium.launch();
});
test.after(() => b.close());
async function open(size, query) {
  const p = await b.newPage({ viewport: size || { width: 1200, height: 800 } });
  p.errors = [];
  p.on("pageerror", (e) => p.errors.push(e.message));
  p.setDefaultTimeout(5000);
  await p.goto("file://" + path.join(__dirname, "../demo.html") + (query || ""));
  return p;
}
async function press(p) {
  await p.click("#outlook-send");
  await p.waitForSelector("#recipients section");
}
async function checkAll(p) {
  for (const c of await p.$$("#view-check input[type=checkbox]")) if (!(await c.isChecked())) await c.check();
}
const results = (p) => p.evaluate(() => Demo.results);
const waitResult = (p, n) => p.waitForFunction((n) => Demo.results.length === n, n);

test("送信を押すと直接チェック画面が出て、全部チェックすると送信される", async () => {
  const p = await open();
  await press(p);
  const rows = await p.$$eval("#recipients .check", (l) =>
    l.map((x) => [x.textContent, x.querySelector("input").checked]),
  );
  assert.deepEqual(
    rows.map((r) => r[1]),
    [false, true, true],
  );
  assert.match(rows[0][0], /aozora/);
  assert.match(await p.textContent("#warnings"), /添付を忘れていませんか/);
  assert.ok(await p.isDisabled("#send"));
  assert.match(await p.textContent("#remaining"), /あと2件/);
  assert.equal(await p.textContent("#m-type"), "HTML形式(新規)");
  assert.match(await p.textContent("#m-from"), /tanaka@/);
  assert.deepEqual(await results(p), []);
  await checkAll(p);
  await p.click("#send");
  await waitResult(p, 1);
  assert.deepEqual(await results(p), [true]);
  assert.ok(await p.isHidden("#modal"));
  assert.deepEqual(p.errors, []);
});
test("キャンセルと×は送信せず、次に押すと最初から確認になる", async () => {
  const p = await open();
  await press(p);
  await checkAll(p);
  await p.click("#cancel");
  await waitResult(p, 1);
  await press(p);
  assert.match(await p.textContent("#remaining"), /あと2件/);
  await p.evaluate(() => Demo.endDialog(12006));
  await waitResult(p, 2);
  assert.deepEqual(await results(p), [false, false]);
});
test("添付ファイルは1つずつ未チェックで並び、埋め込み画像は出ない", async () => {
  const p = await open();
  await p.check("#f-att1");
  await p.check("#f-att2");
  await press(p);
  assert.equal(await p.locator("#attachments .check").count(), 2);
  assert.equal(await p.locator("#warnings .warning").count(), 0);
  assert.ok(!(await p.textContent("#attachments")).includes("logo.png"));
});
test("確認中にメールが変わったら送らず、足された宛先だけ未チェックで出す", async () => {
  const p = await open();
  await press(p);
  await checkAll(p);
  await p.evaluate(() => {
    document.getElementById("f-bcc").value = "x@other.example.net";
  });
  await p.click("#send");
  await p.waitForSelector("#notice:not([hidden])");
  assert.match(await p.textContent("#notice"), /BCC/);
  assert.match(await p.textContent("#remaining"), /あと1件/);
  assert.deepEqual(await results(p), []);
  await checkAll(p);
  await p.click("#send");
  await waitResult(p, 1);
  assert.deepEqual(await results(p), [true]);
});
test("チェック画面に設定の入口はなく、リボンの設定で足したドメインが次の送信から効く", async () => {
  const p = await open();
  await press(p);
  assert.ok(!(await p.textContent("#modal")).includes("設定"));
  await p.click("#cancel");
  await waitResult(p, 1);
  await p.click("#ribbon-settings");
  await p.fill("#domain-input", "だめ");
  await p.click("#settings form button");
  assert.match(await p.textContent(".settings-msg"), /読み取れません/);
  await p.fill("#domain-input", "info@aozora.example.com");
  await p.click("#settings form button");
  await p.waitForSelector(".domains li:nth-child(2)");
  await p.evaluate(() => (Demo.fail.save = true));
  await p.locator(".domains button").first().click();
  await p.waitForSelector(".settings-msg.error");
  assert.equal(await p.locator(".domains li").count(), 2);
  await p.click("#side-close");
  await press(p);
  assert.ok(await p.locator("#recipients .check", { hasText: "aozora" }).locator("input").isChecked());
  assert.match(await p.textContent("#remaining"), /あと1件/);
  assert.deepEqual(p.errors, []);
});
test("読み取りや画面表示に失敗したら、理由を出して送信しない", async () => {
  let p = await open();
  await p.evaluate(() => (Demo.fail.body = true));
  await p.click("#outlook-send");
  await waitResult(p, 1);
  assert.deepEqual(await results(p), [false]);
  assert.match((await p.evaluate(() => Demo.notes))[0], /読み取れず/);
  p = await open();
  await p.evaluate(() => (Demo.fail.open = 2));
  await p.click("#outlook-send");
  await waitResult(p, 1);
  assert.deepEqual(await results(p), [false]);
  assert.match((await p.evaluate(() => Demo.notes))[0], /開けず/);
  p = await open();
  await p.evaluate(() => (Demo.fail.open = 1));
  await press(p);
});
test("会議の招待とclassic Outlookは素通しする", async () => {
  let p = await open();
  await p.evaluate(() => {
    Demo.item.itemType = "appointment";
  });
  await p.click("#outlook-send");
  await waitResult(p, 1);
  assert.deepEqual(await results(p), [true]);
  p = await open();
  await p.evaluate(() => {
    Office.context.platform = "PC";
    Office.context.mailbox.diagnostics.hostName = "Outlook";
  });
  await p.click("#outlook-send");
  await waitResult(p, 1);
  assert.deepEqual(await results(p), [true]);
  p = await open();
  await p.evaluate(() => {
    Office.context.platform = "PC";
  });
  await press(p);
});
test("宛先がないと送信できない・HTMLは文字として表示する・狭い幅でも横にはみ出さない", async () => {
  const p = await open({ width: 360, height: 700 });
  await p.fill("#f-to", "");
  await p.fill("#f-cc", "");
  await p.fill("#f-subject", "<b>x</b>");
  await press(p);
  assert.ok(await p.isDisabled("#send"));
  assert.match(await p.textContent("#remaining"), /宛先がありません/);
  await p.click("#cancel");
  await p.fill("#f-cc", "<img src=x onerror=window.hacked=1> <a@b.example>");
  await press(p);
  assert.equal(await p.textContent("#m-subject"), "<b>x</b>");
  assert.equal(await p.evaluate(() => window.hacked), undefined);
  assert.ok(
    await p.evaluate(
      () =>
        document.documentElement.scrollWidth <= innerWidth &&
        document.querySelector("#pane main").scrollWidth <= innerWidth,
    ),
  );
});

test("manifestのURLに書いた共通ドメインが、チェック画面で最初からチェック済みになる", async () => {
  const p = await open(null, "?domains=aozora.example.com,*.pref.example.lg.jp&_host_Info=Outlook$Web");
  await press(p);
  assert.ok(await p.locator("#recipients .check", { hasText: "aozora" }).locator("input").isChecked());
  assert.match(await p.textContent("#remaining"), /あと1件/);
});
// 配信場所を模して、実際のページを開く
async function site(url) {
  const p = await b.newPage();
  p.setDefaultTimeout(5000);
  await p.route("**/*", (r) => {
    const u = new URL(r.request().url());
    if (u.hostname === "appsforoffice.microsoft.com")
      return r.fulfill({
        contentType: "text/javascript",
        body: `
      window.Office = { AsyncResultStatus: { Succeeded: "s" }, onReady: f => document.readyState === "loading" ? addEventListener("DOMContentLoaded", f) : f(),
        context: { roamingSettings: { d: { registeredDomains: ["own.example.jp"] }, get(k) { return this.d[k]; }, set(k, v) { this.d[k] = v; }, saveAsync(c) { c({ status: "s" }); } } } };`,
      });
    return r.fulfill({ path: path.join(__dirname, "../docs", u.pathname.replace("/app/", "")) });
  });
  await p.goto("https://h.example/app/" + url);
  return p;
}
test("導入ページで入れたドメインがmanifestに入り、誤りは作成前に止まる", async () => {
  const p = await site("setup.html"),
    fs = require("fs");
  await p.fill("#domains", "town");
  await p.click("#make");
  assert.match(await p.textContent("#domain-err"), /読み取れません: town/);
  await p.fill("#domains", "Town.example.lg.jp、*.pref.example.lg.jp");
  const [d] = await Promise.all([p.waitForEvent("download"), p.click("#make")]);
  const x = fs.readFileSync(await d.path(), "utf8");
  assert.equal(
    (x.match(/\/(commands|settings)\.html\?domains=town\.example\.lg\.jp,\*\.pref\.example\.lg\.jp"/g) || [])
      .length,
    4,
  );
  assert.match(x, /<Version>1\.2\.\d+\.\d+</);
});
test("設定画面は、共通ドメインを消せない形で表示する", async () => {
  let p = await site("settings.html?domains=town.example.lg.jp");
  assert.deepEqual(await p.$$eval(".domains li", (l) => l.map((x) => x.textContent)), [
    "town.example.lg.jp全員共通",
    "own.example.jp削除",
  ]);
  p = await site("settings.html");
  assert.equal(await p.locator(".domains li").count(), 1);
});

test("一部のファイルだけ添付し忘れたら警告する", async () => {
  const p = await open();
  await p.check("#f-att1");
  await p.fill("#f-body", "打合せ資料.pdf と 住民名簿.xlsx です");
  await press(p);
  assert.match(await p.textContent("#warnings"), /添付にありません: 住民名簿\.xlsx/);
  assert.ok(await p.isDisabled("#send"));
});
test("メールの読み取りは画面の準備を待たずに始め、開くまでの時間を記録する", async () => {
  const p = await open();
  await p.evaluate(() => {
    Demo.setDelay(300);
    window.t0 = performance.now();
  });
  await press(p);
  const t = await p.evaluate(() => JSON.parse(localStorage.getItem("sendCheckTimes")));
  assert.ok(t.mail < t.page && t.total - t.page < 150, JSON.stringify(t));
  assert.deepEqual(Object.keys(t).sort(), ["frame", "load", "mail", "page", "total"]);
});
test("先読みが失敗しても、読み直して開く", async () => {
  const p = await open();
  await p.evaluate(() => {
    Demo.setDelay(200);
    Demo.fail.body = true;
  });
  await p.click("#outlook-send");
  await p.waitForTimeout(250);
  await p.evaluate(() => (Demo.fail.body = false));
  await p.waitForSelector("#recipients section");
});

test("チェック画面の中にアプリ名を重ねて出さない", async () => {
  const p = await open();
  await press(p);
  assert.ok(!(await p.textContent("#frame")).includes("M-Ama"));
});
test("チェック画面を読み込めなかったときは、理由を出して送信しない", async () => {
  const p = await open();
  await press(p);
  await p.evaluate(() => Demo.endDialog(12002));
  await waitResult(p, 1);
  assert.deepEqual(await results(p), [false]);
  assert.match((await p.evaluate(() => Demo.notes))[0], /開けず/);
});
test("Outlookの関数が例外を投げても、送信を待たせたままにしない", async () => {
  const p = await open();
  await p.evaluate(() => {
    Demo.item.from = undefined;
  });
  await p.click("#outlook-send");
  await waitResult(p, 1);
  assert.deepEqual(await results(p), [false]);
  assert.match((await p.evaluate(() => Demo.notes))[0], /読み取れず/);
});

// 配信する実際のページ(commands.html と check.html)を、Outlook役の最小限の部品でつないで動かす
const OUTLOOK_STUB = `
  const ok = (value) => ({ status: "s", value });
  const get = (value) => ({ getAsync: (...args) => args.at(-1)(ok(value)), getTypeAsync: (cb) => cb(ok("html")) });
  const inDialog = window !== parent;
  globalThis.Office = {
    AsyncResultStatus: { Succeeded: "s" },
    EventType: { DialogMessageReceived: "m", DialogEventReceived: "e", DialogParentMessageReceived: "p" },
    PlatformType: { PC: "PC" },
    MailboxEnums: { ItemType: { Message: "message" } },
    onReady: (callback) => callback && addEventListener("DOMContentLoaded", callback),
    context: {
      platform: "OfficeOnline",
      roamingSettings: { get: () => ["own.example.jp"] },
      mailbox: {
        diagnostics: { hostName: "newOutlookWindows" },
        item: {
          itemType: "message", from: get({ emailAddress: "me@own.example.jp" }), subject: get("件名"), body: get("本文"),
          to: get([{ emailAddress: "a@own.example.jp" }, { emailAddress: "b@town.example.lg.jp" }]), cc: get([]), bcc: get([]),
          getAttachmentsAsync: (cb) => cb(ok([])), getComposeTypeAsync: (cb) => cb(ok({ composeType: "reply" })),
        },
      },
      ui: {
        displayDialogAsync(url, options, callback) {
          const frame = Object.assign(document.createElement("iframe"), { src: url, width: 900, height: 700 });
          const handlers = {};
          globalThis.fromDialog = (message) => handlers.m({ message });
          document.body.append(frame);
          callback(ok({
            addEventHandler: (type, handler) => (handlers[type] = handler),
            messageChild: (message) => frame.contentWindow.fromParent({ message }),
            close: () => frame.remove(),
          }));
        },
        messageParent: (message) => parent.fromDialog(message),
        addHandlerAsync(type, handler, callback) { globalThis.fromParent = handler; callback(ok()); },
      },
    },
  };`;
test("配信する実際のページどうしで、送信まで通る", async () => {
  const p = await b.newPage();
  p.setDefaultTimeout(5000);
  const errors = [];
  p.on("pageerror", (e) => errors.push(e.message));
  const requested = new Set();
  await p.route("**/*", (r) => {
    const u = new URL(r.request().url());
    requested.add(u.hostname);
    if (u.hostname === "appsforoffice.microsoft.com")
      return r.fulfill({ contentType: "text/javascript", body: OUTLOOK_STUB });
    return r.fulfill({ path: path.join(__dirname, "../docs", u.pathname.replace("/app/", "")) });
  });
  await p.goto("https://h.example/app/commands.html?domains=town.example.lg.jp");
  await p.evaluate(() => {
    window.result = new Promise((completed) => window.onItemSend({ completed }));
  });
  const frame = p.frameLocator("iframe");
  await frame.locator("#send:not([disabled])").click();
  assert.deepEqual(await p.evaluate(() => window.result), { allowEvent: true });
  assert.deepEqual(errors, []);
  // 通信先は、配信場所とMicrosoftの共通部品だけ
  assert.deepEqual([...requested].sort(), ["appsforoffice.microsoft.com", "h.example"]);
});
