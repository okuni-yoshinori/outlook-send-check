const {chromium}=require('playwright');(async()=>{const b=await chromium.launch();
for(const s of [16,32,64,80,128]){const p=await b.newPage({viewport:{width:s,height:s}});
await p.setContent(`<style>*{margin:0}</style><svg width="${s}" height="${s}" viewBox="0 0 32 32"><rect x="1" y="5" width="30" height="22" rx="3" fill="#14548c"/><path d="M4 9l12 9 12-9" fill="none" stroke="#fff" stroke-width="2.4" stroke-linecap="round" stroke-linejoin="round"/><circle cx="24" cy="23" r="8" fill="#fff"/><circle cx="24" cy="23" r="6.6" fill="#1d7a46"/><path d="M20.8 23.2l2.3 2.3 4.2-4.6" fill="none" stroke="#fff" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"/></svg>`);
await p.screenshot({path:`docs/assets/icon-${s}.png`,omitBackground:true});await p.close()}await b.close()})()
