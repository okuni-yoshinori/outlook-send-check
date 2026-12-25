/* 導入ページ。入力した内容で manifest.xml を作り、ダウンロードさせる。 */
(() => {
  "use strict";
  const DAY = 24 * 60 * 60 * 1000;
  const $ = (id) => document.getElementById(id);
  const baseUrl = new URL("./", location.href).href.replace(/\/$/, "");
  const isHttps = location.protocol === "https:";

  // 作り直すたびに新しい版と分かるよう、日時から版番号を付ける
  function versionOf(date) {
    const days = Math.floor((date - new Date(2026, 0, 1)) / DAY);
    return `1.2.${days}.${date.getHours() * 60 + date.getMinutes()}`;
  }

  function download(name, content) {
    const link = document.createElement("a");
    link.href = URL.createObjectURL(new Blob([content], { type: "application/xml" }));
    link.download = name;
    link.click();
  }

  $("base").textContent = baseUrl;
  $("err").hidden = isHttps;
  $("make").disabled = !isHttps;
  $("make").addEventListener("click", () => {
    const provider = $("provider").value.trim() || "情報担当";
    const { ok, bad } = SendCheckCore.parseDomains($("domains").value);
    $("domain-err").textContent = bad.length ? `ドメインとして読み取れません: ${bad.join("、")}` : "";
    if (!bad.length) download("manifest.xml", buildManifest(baseUrl, provider, ok, versionOf(new Date())));
  });
})();
