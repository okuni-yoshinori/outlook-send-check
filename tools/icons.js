// アイコン(docs/assets/icon-*.png)を作る
const path = require("node:path");
const { chromium } = require("playwright");

const svg = (size) => `<style>*{margin:0}</style>
<svg width="${size}" height="${size}" viewBox="0 0 32 32">
  <rect x="1" y="5" width="30" height="22" rx="3" fill="#14548c"/>
  <path d="M4 9l12 9 12-9" fill="none" stroke="#fff" stroke-width="2.4" stroke-linecap="round" stroke-linejoin="round"/>
  <circle cx="24" cy="23" r="8" fill="#fff"/>
  <circle cx="24" cy="23" r="6.6" fill="#1d7a46"/>
  <path d="M20.8 23.2l2.3 2.3 4.2-4.6" fill="none" stroke="#fff" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"/>
</svg>`;

async function main() {
  const browser = await chromium.launch();
  for (const size of [16, 32, 64, 80, 128]) {
    const page = await browser.newPage({ viewport: { width: size, height: size } });
    await page.setContent(svg(size));
    await page.screenshot({
      path: path.join(__dirname, `../docs/assets/icon-${size}.png`),
      omitBackground: true,
    });
    await page.close();
  }
  await browser.close();
}

main();
