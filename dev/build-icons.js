/**
 * Renders the launcher icons in docs/icons/ (black tile, white "P", gold dot) with Chromium (Playwright).
 *   npm i playwright @fontsource/plus-jakarta-sans   (once)
 *   node dev/build-icons.js
 *
 * - icon-192 / icon-512 ("any"): rounded tile.
 * - icon-maskable-512: full-bleed square, the mark inside Android's safe zone (center 60%).
 * - apple-touch-icon (180): full-bleed square (iOS rounds the corners itself).
 * - favicon-32.
 */
const fs = require('fs');
const path = require('path');
const { chromium } = require('playwright');

const OUT = path.join(__dirname, '..', 'docs', 'icons');
const FONT = require.resolve('@fontsource/plus-jakarta-sans/files/plus-jakarta-sans-latin-800-normal.woff2');
const FONT_URL = 'data:font/woff2;base64,' + fs.readFileSync(FONT).toString('base64');

(async () => {
  const browser = await chromium.launch();
  const page = await browser.newPage();
  await page.setContent('<canvas id="c"></canvas>');
  await page.evaluate(async url => {
    const f = new FontFace('PJS', 'url(' + url + ')', { weight: '800' });
    await f.load();
    document.fonts.add(f);
  }, FONT_URL);
  const draw = (size, opts) => page.evaluate(([size, opts]) => {
    const c = document.getElementById('c');
    c.width = c.height = size;
    const g = c.getContext('2d');
    g.clearRect(0, 0, size, size);
    if (opts.radius) { g.beginPath(); g.roundRect(0, 0, size, size, size * opts.radius); g.clip(); }
    // background: near-black with a very soft gold glow in the corner
    g.fillStyle = '#0a0a0a'; g.fillRect(0, 0, size, size);
    const glow = g.createRadialGradient(size * 0.95, size * 1.0, 0, size * 0.95, size * 1.0, size * 0.75);
    glow.addColorStop(0, 'rgba(201,165,75,0.22)'); glow.addColorStop(1, 'rgba(201,165,75,0)');
    g.fillStyle = glow; g.fillRect(0, 0, size, size);
    // "P" + gold dot, centred as one mark
    const fs = size * opts.scale;
    g.font = '800 ' + fs + 'px PJS';
    g.textBaseline = 'alphabetic';
    const w = g.measureText('P').width, dot = fs * 0.11, gap = fs * 0.06;
    const total = w + gap + dot * 2;
    const x = (size - total) / 2, base = size / 2 + fs * 0.36;
    g.fillStyle = '#ffffff'; g.fillText('P', x, base);
    g.fillStyle = '#c9a54b'; g.beginPath(); g.arc(x + w + gap + dot, base - dot, dot, 0, Math.PI * 2); g.fill();
    return c.toDataURL('image/png');
  }, [size, opts]);
  const write = async (file, size, opts) => {
    const url = await draw(size, opts);
    fs.writeFileSync(path.join(OUT, file), Buffer.from(url.split(',')[1], 'base64'));
    console.log('wrote', file);
  };
  await write('icon-192.png', 192, { radius: 0.22, scale: 0.62 });
  await write('icon-512.png', 512, { radius: 0.22, scale: 0.62 });
  await write('icon-maskable-512.png', 512, { radius: 0, scale: 0.46 });
  await write('apple-touch-icon.png', 180, { radius: 0, scale: 0.56 });
  await write('favicon-32.png', 32, { radius: 0.2, scale: 0.7 });
  await browser.close();
})();
