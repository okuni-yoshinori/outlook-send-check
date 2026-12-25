// 体験版(demo.html)を、docs/ の実物のファイルから組み立てる
const fs = require("node:fs");
const path = require("node:path");

const root = path.join(__dirname, "..");
const read = (file) => fs.readFileSync(path.join(root, file), "utf8");

const pane = read("docs/check.html").split("<!-- PANE -->")[1].split("<!-- /PANE -->")[0];
const parts = {
  "/*PANE_CSS*/": read("docs/style.css"),
  "<!--PANE_HTML-->": pane,
  "/*CONFIG_JS*/": read("docs/config.js"),
  "/*CORE_JS*/": read("docs/core.js"),
  "/*COMMANDS_JS*/": read("docs/commands.js"),
  "/*SETTINGS_JS*/": read("docs/settings-view.js"),
  "/*CHECK_JS*/": read("docs/check.js"),
};

let html = read("tools/demo-template.html");
for (const [mark, content] of Object.entries(parts)) html = html.replace(mark, () => content);
fs.writeFileSync(path.join(root, "demo.html"), html);
