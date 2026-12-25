const fs=require("fs"),path=require("path"),r=f=>fs.readFileSync(path.join(__dirname,"..",f),"utf8");
const pane=r("docs/check.html").split("<!-- PANE -->")[1].split("<!-- /PANE -->")[0];
let t=r("tools/demo-template.html");
for(const [k,v] of [["/*PANE_CSS*/",r("docs/style.css")],["<!--PANE_HTML-->",pane],["/*CONFIG_JS*/",r("docs/config.js")],["/*CORE_JS*/",r("docs/core.js")],["/*COMMANDS_JS*/",r("docs/commands.js")],["/*SETTINGS_JS*/",r("docs/settings-view.js")],["/*CHECK_JS*/",r("docs/check.js")]]) t=t.replace(k,()=>v);
fs.writeFileSync(path.join(__dirname,"..","demo.html"),t);
