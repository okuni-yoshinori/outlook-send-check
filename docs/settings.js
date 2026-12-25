/* 設定画面の準備。登録したドメインは、本人のメールボックスに保存する。 */
Office.onReady(() => {
  "use strict";
  const { SETTING_KEY, commonDomains, callAsync } = SendCheckCore;
  const store = Office.context.roamingSettings;
  const own = store.get(SETTING_KEY);

  async function save(domains) {
    const before = store.get(SETTING_KEY);
    store.set(SETTING_KEY, domains);
    try {
      await callAsync(store, "saveAsync");
    } catch (error) {
      store.set(SETTING_KEY, before);
      throw error;
    }
  }

  // 送信を押してからの遅さが、どこで起きているかを見るための記録
  function describeTimes() {
    try {
      const times = JSON.parse(localStorage.getItem("sendCheckTimes"));
      if (!times) return "";
      const [load, total, frame, page, mail] = ["load", "total", "frame", "page", "mail"].map(
        (key) => `${(times[key] / 1000).toFixed(1)}秒`,
      );
      return `前回チェック画面が開くまで: アドインの起動 ${load}、画面の表示 ${total}(枠 ${frame}、中身の準備 ${page}、メールの読み取り ${mail})`;
    } catch {
      return ""; // 記録がなくても設定は使える
    }
  }

  SendCheckSettings(
    document.getElementById("settings"),
    commonDomains(SEND_CHECK_CONFIG, location.search),
    Array.isArray(own) ? own : [],
    save,
  );
  document.getElementById("times").textContent = describeTimes();
});
