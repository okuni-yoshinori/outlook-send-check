/* ドメイン設定の画面。リボンの設定ボタンから開く。
   save(一覧) は、保存できたら成功するPromiseを返すこと。 */
function SendCheckSettings(root, common, own, save) {
  "use strict";
  var core = window.SendCheckCore;
  function el(tag, cls, text) {
    var e = document.createElement(tag);
    if (cls) e.className = cls;
    if (text != null) e.textContent = text;
    return e;
  }
  root.replaceChildren();
  var form = el("form");
  var label = el("label", null, "追加するドメイン");
  label.htmlFor = "domain-input";
  var input = el("input");
  input.id = "domain-input";
  input.type = "text";
  input.placeholder = "town.example.lg.jp";
  input.autocomplete = "off";
  input.spellcheck = false;
  var row = el("div", "row");
  var add = el("button", null, "追加");
  row.append(input, add);
  var msg = el("p", "settings-msg");
  msg.setAttribute("role", "status");
  var list = el("ul", "domains");
  form.append(label, row, el("p", "help", "サブドメインをまとめて登録するときは、*.example.lg.jp のように入力します。"), msg);
  root.append(
    el("h2", null, "最初からチェックを付けるドメイン"),
    el("p", "help", "ここに登録したドメイン宛ての宛先は、最初からチェックが付いた状態になります。変更は、次に作るメールから反映されます。"),
    form, list
  );

  function say(text, isError) {
    msg.textContent = text;
    msg.classList.toggle("error", !!isError);
  }
  function draw() {
    list.replaceChildren();
    common.forEach(function (d) {
      var li = el("li", null, d);
      li.append(el("span", "common", "全員共通"));
      list.append(li);
    });
    own.forEach(function (d) {
      var li = el("li", null, d);
      var b = el("button", null, "削除");
      b.type = "button";
      b.setAttribute("aria-label", d + " を削除");
      b.addEventListener("click", function () {
        update(own.filter(function (x) { return x !== d; }), d + " を削除しました。");
      });
      li.append(b);
      list.append(li);
    });
    if (!list.children.length) list.append(el("li", "empty", "登録されたドメインはありません。"));
  }
  function update(next, message) {
    save(next).then(function () { own = next; say(message); draw(); },
      function () { say("保存できませんでした。もう一度お試しください。", true); });
  }
  form.addEventListener("submit", function (e) {
    e.preventDefault();
    var r = core.parseDomains(input.value);
    if (r.bad.length || !r.ok.length) {
      say(r.bad.length ? "ドメインとして読み取れません: " + r.bad.join("、") : "ドメインを入力してください。", true);
      return;
    }
    var fresh = r.ok.filter(function (d) { return common.concat(own).indexOf(d) < 0; });
    input.value = "";
    if (!fresh.length) { say("すでに登録されています。"); return; }
    update(own.concat(fresh), fresh.join("、") + " を追加しました。");
  });
  draw();
}
