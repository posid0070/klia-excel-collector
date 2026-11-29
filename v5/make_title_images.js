/*
  뉴스레터 상단 제목 이미지 생성 (1월~12월)
  - 글꼴: HSHwalgongGulim (Bold/Medium) — 메일 프로그램은 웹폰트를 표시하지 않으므로 이미지로 만든다.
  - 실행: node v5/make_title_images.js  → v5/assets/title_01.png ~ title_12.png
*/
const { chromium } = require('playwright');
const path = require('path');

const fs = require('fs');

const fontDir = path.join(__dirname, 'assets', 'fonts');
/* about:blank 페이지에서는 file:// 글꼴이 차단되므로 base64로 직접 넣는다 */
const fontUrl = f => 'data:font/otf;base64,' + fs.readFileSync(path.join(fontDir, f)).toString('base64');

const html = month => `<!DOCTYPE html><html><head><meta charset="utf-8"><style>
@font-face { font-family: 'HSB'; src: url('${fontUrl('HSHwalgongGulim-Bold.otf')}'); }
@font-face { font-family: 'HSM'; src: url('${fontUrl('HSHwalgongGulim-Medium.otf')}'); }
html, body { margin: 0; background: #26303B; }
#t { width: 760px; box-sizing: border-box; padding: 28px 24px 24px 24px; background: #26303B; }
.l { font-family: 'HSB'; font-size: 12px; letter-spacing: 2px; color: #FFEEB3; }
.h { font-family: 'HSB'; font-size: 28px; line-height: 1.35; color: #ffffff; margin-top: 9px; }
.s { font-family: 'HSM'; font-size: 13.5px; color: #C9D3DD; margin-top: 7px; }
</style></head><body><div id="t">
<div class="l">MONTHLY REPORT</div>
<div class="h">${month}월 민영 생명보험사 신상품 동향</div>
<div class="s">생명보험협회 상품공시 · 배타적 사용권 · 보험신보 기사 기반 월간 브리프</div>
</div></body></html>`;

(async () => {
  const b = await chromium.launch();
  const p = await b.newPage({ deviceScaleFactor: 2 });
  for (let m = 1; m <= 12; m++) {
    await p.setContent(html(m), { waitUntil: 'load' });
    await p.evaluate(() => document.fonts.ready);
    const out = path.join(__dirname, 'assets', `title_${String(m).padStart(2, '0')}.png`);
    await p.locator('#t').screenshot({ path: out });
    console.log('saved', path.basename(out));
  }
  await b.close();
})();
