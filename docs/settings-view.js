/* ドメイン設定の画面。リボンの設定ボタンから開く。
   save(一覧) は、保存できなければ例外を投げること。 */
globalThis.SendCheckSettings = (root, common, initial, save) => {
  "use strict";
  const { parseDomains } = SendCheckCore;
  let own = initial;

  const el = (tag, props = {}, ...children) => {
    const node = Object.assign(document.createElement(tag), props);
    node.append(...children);
    return node;
  };

  const input = el("input", {
    id: "domain-input",
    type: "text",
    placeholder: "town.example.lg.jp",
    autocomplete: "off",
    spellcheck: false,
  });
  const message = el("p", { className: "settings-msg" });
  message.setAttribute("role", "status");
  const list = el("ul", { className: "domains" });
  const form = el(
    "form",
    {},
    el("label", { htmlFor: input.id }, "追加するドメイン"),
    el("div", { className: "row" }, input, el("button", {}, "追加")),
    el(
      "p",
      { className: "help" },
      "サブドメインをまとめて登録するときは、*.example.lg.jp のように入力します。",
    ),
    message,
  );

  const say = (text, isError = false) => {
    message.textContent = text;
    message.classList.toggle("error", isError);
  };

  function ownRow(domain) {
    const remove = el("button", { type: "button" }, "削除");
    remove.setAttribute("aria-label", `${domain} を削除`);
    remove.addEventListener("click", () =>
      update(
        own.filter((d) => d !== domain),
        `${domain} を削除しました。`,
      ),
    );
    return el("li", {}, domain, remove);
  }

  function draw() {
    const rows = [
      ...common.map((d) => el("li", {}, d, el("span", { className: "common" }, "全員共通"))),
      ...own.map(ownRow),
    ];
    list.replaceChildren(
      ...(rows.length ? rows : [el("li", { className: "empty" }, "登録されたドメインはありません。")]),
    );
  }

  async function update(next, done) {
    try {
      await save(next);
    } catch (error) {
      console.error(error);
      say("保存できませんでした。もう一度お試しください。", true);
      return;
    }
    own = next;
    say(done);
    draw();
  }

  form.addEventListener("submit", async (event) => {
    event.preventDefault();
    const { ok, bad } = parseDomains(input.value);
    if (bad.length || !ok.length) {
      say(
        bad.length ? `ドメインとして読み取れません: ${bad.join("、")}` : "ドメインを入力してください。",
        true,
      );
      return;
    }
    const added = ok.filter((d) => !common.includes(d) && !own.includes(d));
    input.value = "";
    if (!added.length) say("すでに登録されています。");
    else await update([...own, ...added], `${added.join("、")} を追加しました。`);
  });

  root.replaceChildren(
    el("h2", {}, "最初からチェックを付けるドメイン"),
    el(
      "p",
      { className: "help" },
      "ここに登録したドメイン宛ての宛先は、最初からチェックが付いた状態になります。変更は、次に作るメールから反映されます。",
    ),
    form,
    list,
  );
  draw();
};
