// Captioned Microsoft Marketplace screenshots (1366 × 768) from the local preview with the sample organisation.
//   npm run preview && node tools/screenshots/capture.cjs   →   sharepoint/images/screenshot-1..5.png
// Each picture: a headline and one line of explanation (tools/screenshots/captions.json) above the app, shown in a
// framed window, in the app's fonts and colours. Edit captions.json to change the wording.
const fs = require('fs');
const http = require('http');
const path = require('path');
const { chromium } = require('playwright');

const root = path.resolve(__dirname, '..', '..');
const dist = path.join(root, 'preview-dist');
const out = path.join(root, 'sharepoint', 'images');
const captions = require('./captions.json');
const fontsTs = fs.readFileSync(path.join(root, 'src/webparts/timeOffManager/assets/fontData.ts'), 'utf8');
const font = (name) => new RegExp(`${name}\\s*=\\s*'([^']+)'`).exec(fontsTs)[1];
const logo = fs.readFileSync(path.join(root, 'sharepoint/images/app-icon.png')).toString('base64');
const TYPES = { '.html': 'text/html', '.js': 'application/javascript', '.woff': 'font/woff' };

/** How each screen is reached in the preview. */
const SCREENS = {
  home: { hash: 'home' },
  request: {
    hash: 'home',
    // A half-day request two weeks ahead (no notice warning in the picture).
    act: async (p) => {
      await p.click('.to-nav-cta button');
      await p.waitForSelector('.ms-Panel .to-request-form');
      await p.click('.ms-Panel label:has-text("Half day")');
      const d = new Date();
      d.setDate(d.getDate() + 14);
      while (d.getDay() === 0 || d.getDay() === 6) d.setDate(d.getDate() + 1);
      const iso = `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
      const input = p.locator('.ms-Panel .ms-DatePicker', { has: p.locator('label:text-is("Date")') }).locator('input');
      await input.click();
      await input.fill(iso);
      await input.press('Enter');
      await p.keyboard.press('Escape');
      await p.locator('.ms-Panel .ms-Dropdown-container', { has: p.locator('label:text-is("Which half")') }).locator('.ms-Dropdown').click();
      await p.click('.ms-Dropdown-item:has-text("Afternoon")');
      await p.fill('.ms-Panel textarea', 'School sports day');
    }
  },
  calendar: { hash: 'calendar', act: (p) => p.click('.ms-Dropdown[aria-label="Whose time off"]').then(() => p.click('.ms-Dropdown-item:has-text("Everyone")')) },
  approvals: { hash: 'approvals', act: (p) => p.click('.to-table tbody tr').then(() => p.waitForSelector('.ms-Panel')) },
  reports: { hash: 'reports' }
};

const esc = (s) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;');

function frame(caption, shotB64) {
  return `<!doctype html><html><head><meta charset="utf-8"><style>
@font-face{font-family:'Manrope';font-weight:500 800;src:url(data:font/woff2;base64,${font('MANROPE_WOFF2')}) format('woff2')}
@font-face{font-family:'DM Sans';font-weight:400 700;src:url(data:font/woff2;base64,${font('DM_SANS_WOFF2')}) format('woff2')}
html,body{margin:0;width:1366px;height:768px;overflow:hidden}
body{background:radial-gradient(ellipse at 85% 0%,#e3f3c8 0,transparent 45%),linear-gradient(180deg,#ffffff 0%,#eef3ef 100%);font-family:'DM Sans',sans-serif;color:#17232e}
.cap{position:absolute;left:0;right:0;top:38px;text-align:center}
.brand{display:inline-flex;align-items:center;gap:9px;font:700 14px 'DM Sans';letter-spacing:.3px;color:#3f6b4a;margin-bottom:12px}
.brand img{width:24px;height:24px;border-radius:6px}
h1{margin:0;font:800 40px/1.1 'Manrope',sans-serif;letter-spacing:-1.4px}
p{margin:10px auto 0;max-width:900px;font-size:18px;color:#4b5862}
.win{position:absolute;left:50%;top:196px;transform:translateX(-50%);width:1010px;border-radius:12px;overflow:hidden;
  box-shadow:0 24px 60px rgba(23,35,46,.18),0 0 0 1px #d6dfdc;background:#fff}
.bar{height:26px;background:#f3f5f4;border-bottom:1px solid #e1e7e5;display:flex;align-items:center;gap:6px;padding-left:12px}
.bar i{width:9px;height:9px;border-radius:50%;background:#d4dbd8;display:block}
.win img{display:block;width:1010px}
</style></head><body>
<div class="cap"><div class="brand"><img src="data:image/png;base64,${logo}">Brillienta Time Off Manager</div>
<h1>${esc(caption.title)}</h1><p>${esc(caption.subtitle)}</p></div>
<div class="win"><div class="bar"><i></i><i></i><i></i></div><img src="data:image/png;base64,${shotB64}"></div>
</body></html>`;
}

const server = http.createServer((req, res) => {
  const rel = decodeURIComponent(req.url.split('?')[0]);
  const file = path.join(dist, rel === '/' ? 'index.html' : rel);
  if (file.indexOf(dist) !== 0 || !fs.existsSync(file)) {
    res.writeHead(404);
    return res.end();
  }
  res.writeHead(200, { 'Content-Type': TYPES[path.extname(file)] || 'application/octet-stream' });
  res.end(fs.readFileSync(file));
});

server.listen(0, async () => {
  const base = `http://localhost:${server.address().port}/`;
  const browser = await chromium.launch();
  for (const c of captions) {
    const s = SCREENS[c.screen];
    // The app at 1366 × 768, shown at 74 % in the window (sharp: captured at 2× pixel density).
    const page = await browser.newPage({ viewport: { width: 1366, height: 768 }, deviceScaleFactor: 2 });
    await page.goto(`${base}?role=admin#/${s.hash}`);
    await page.addStyleTag({ content: 'body{padding:0!important;background:#fff!important} .to-app{border:0!important;border-radius:0!important;box-shadow:none!important;min-height:768px!important}' });
    await page.waitForSelector('.to-app');
    await page.evaluate(() => document.fonts.ready);
    await page.waitForTimeout(1200);
    if (s.act) await s.act(page);
    await page.mouse.move(1, 760); // no hover tooltips in the picture
    await page.waitForTimeout(700);
    const shot = (await page.screenshot()).toString('base64');
    await page.close();
    const pic = await browser.newPage({ viewport: { width: 1366, height: 768 } });
    await pic.setContent(frame(c, shot));
    await pic.evaluate(() => document.fonts.ready);
    await pic.waitForTimeout(300);
    await pic.screenshot({ path: path.join(out, c.file) });
    await pic.close();
    console.log(`wrote sharepoint/images/${c.file}: ${c.title}`);
  }
  await browser.close();
  server.close();
});
