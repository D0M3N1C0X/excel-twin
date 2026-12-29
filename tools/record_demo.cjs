// Records site-assets/demo.mp4, demo.gif and demo-poster.jpg: the browser demo on the sales plan, frame by frame, so the
// video is the same on every machine and never shows a stutter.
//   node tools/record_demo.cjs CABIN.woff2      needs Playwright, ffmpeg and web/examples/sales_plan.xlsx (recalculated)
const { chromium } = require("playwright"), http = require("http"), fs = require("fs"), path = require("path");
const { spawn, execFileSync } = require("child_process");
const ROOT = path.resolve(__dirname, ".."), WEB = path.join(ROOT, "web"), OUT = path.join(ROOT, "site-assets");
const FPS = 30, W = 960, H = 540, BAR = 60;
const TYPES = { ".js": "text/javascript", ".html": "text/html", ".css": "text/css", ".json": "application/json", ".svg": "image/svg+xml" };
const font = fs.readFileSync(process.argv[2]).toString("base64");
const ease = (t) => (t < 0.5 ? 4 * t ** 3 : 1 - (-2 * t + 2) ** 3 / 2);

const server = http.createServer((q, r) => {
  const file = path.join(WEB, decodeURIComponent(q.url.split("?")[0]).replace(/\/$/, "/index.html"));
  fs.readFile(file, (e, d) => { r.writeHead(e ? 404 : 200, { "content-type": TYPES[path.extname(file)] || "application/octet-stream" }); r.end(d); });
}).listen(8125);

(async () => {
  const browser = await chromium.launch(), context = await browser.newContext({ viewport: { width: W, height: H }, deviceScaleFactor: 2, locale: "en-GB", acceptDownloads: true, permissions: ["clipboard-write"] });
  const ff = spawn("ffmpeg", ["-v", "error", "-y", "-f", "image2pipe", "-c:v", "mjpeg", "-r", String(FPS), "-i", "-", "-c:v", "libx264", "-crf", "20", "-preset", "slow", "-pix_fmt", "yuv420p", "-movflags", "+faststart", path.join(OUT, "demo.mp4")], { stdio: ["pipe", "inherit", "inherit"] });
  let page, x = 480, y = 300, frames = 0;
  // the caption bar and the pointer, over the page
  const dress = async (p) => {
    page = p;
    await p.evaluate(([font, bar]) => {
      const s = document.createElement("style");
      s.textContent = `@font-face{font-family:CabinRec;src:url(data:font/woff2;base64,${font}) format("woff2");font-weight:400 700}
        html{scroll-behavior:auto!important;scrollbar-width:none} body{padding-bottom:${bar + 200}px!important}
        #rec-bar{position:fixed;inset:auto 0 0 0;height:${bar}px;background:#14181d;color:#fff;z-index:9998;display:flex;align-items:center;justify-content:center;font:600 23px CabinRec}
        #rec-bar i{font-style:normal;color:#FF7A70} #rec-bar small{position:absolute;left:24px;font:600 14px CabinRec;color:#8b97a5}
        #rec-dot{position:fixed;left:0;top:0;z-index:9999;pointer-events:none;width:22px;height:22px;filter:drop-shadow(0 1px 2px #0006)}`;
      document.head.append(s);
      const b = document.createElement("div"); b.id = "rec-bar"; b.innerHTML = "<small>excel-twin</small><span></span>"; document.body.append(b);
      document.body.insertAdjacentHTML("beforeend", '<svg id="rec-dot" viewBox="0 0 22 22"><path d="M3 2v16l4.4-4 2.8 6 2.6-1.2-2.8-5.9H16z" fill="#14181d" stroke="#fff" stroke-width="1.5"/></svg>');
      return document.fonts.load("600 23px CabinRec");
    }, [font, BAR]);
  };
  const caption = (html) => page.evaluate((h) => { document.querySelector("#rec-bar span").innerHTML = h; }, html);
  const shot = async () => {
    await page.evaluate(([x, y]) => { const d = document.querySelector("#rec-dot"); if (d) d.style.transform = `translate(${x - 3}px,${y - 2}px)`; }, [x, y]);
    const jpg = await page.screenshot({ type: "jpeg", quality: 95 });
    frames += 1;
    if (!ff.stdin.write(jpg)) await new Promise((r) => ff.stdin.once("drain", r));
  };
  const hold = async (s) => { for (let i = 0; i < s * FPS; i++) await shot(); };
  // moves the pointer, the page, or both, in `s` seconds
  const glide = async (s, { to, scroll } = {}) => {
    const n = Math.round(s * FPS), x0 = x, y0 = y, top = await page.evaluate(() => scrollY);
    for (let i = 1; i <= n; i++) {
      const k = ease(i / n);
      if (scroll !== undefined) await page.evaluate((v) => scrollTo(0, v), top + (scroll - top) * k);
      if (to) { x = x0 + (to[0] - x0) * k; y = y0 + (to[1] - y0) * k; await page.mouse.move(x, y); }
      await shot();
    }
  };
  const top = (sel, gap = 24) => page.evaluate(([s, g]) => document.querySelector(s).getBoundingClientRect().top + scrollY - g, [sel, gap]);
  const middle = async (sel, after = 0) => { const b = await page.locator(sel).first().boundingBox(); return [b.x + b.width / 2, b.y + b.height / 2 - after]; };

  const demo = await context.newPage();
  await demo.goto("http://localhost:8125/index.html?lang=en"); await demo.waitForTimeout(500);
  await dress(demo);
  await caption("Drop <i>any</i> Excel file. It never leaves your browser."); await hold(1.2);
  const open = await top("#drop", 170), now = await page.evaluate(() => scrollY);
  await glide(1.1, { scroll: open, to: await middle("#drop", open - now) }); await hold(0.4);
  await demo.setInputFiles("#file", path.join(WEB, "examples", "sales_plan.xlsx"));
  await demo.waitForFunction(() => !document.querySelector("#guide-jump").hidden);
  await demo.waitForTimeout(500);

  await caption("Every cell that <i>breaks the pattern</i> of its block");
  await demo.evaluate(() => scrollTo(0, document.querySelector("#kpis").getBoundingClientRect().top + scrollY - 110));
  await hold(2.2);
  await caption("…and the formula it <i>should probably hold</i>");
  const list = await top("#lint-card"), here = await page.evaluate(() => scrollY), copy = "#lint-card table button";
  await glide(0.9, { scroll: list, to: await middle(copy, list - here) });
  await demo.locator(copy).first().click(); await hold(1.7);

  await caption("A map of every sheet: <i>mistakes in red</i>");
  await glide(1.0, { scroll: await top("#map-card"), to: [247, 346] }); await hold(1.6);

  await caption("What the file does, <i>in plain words</i>");
  await demo.evaluate(() => { const at = scrollY; document.querySelector("#guide-more").click(); scrollTo(0, at); });
  await glide(1.1, { scroll: await top("#guide-card"), to: [900, 250] }); await hold(1.4);
  await glide(1.3, { scroll: await page.evaluate(() => [...document.querySelectorAll("#guide h3, #guide h2, #guide h4")].find((h) => /calculations/i.test(h.textContent)).getBoundingClientRect().top + scrollY - 24) });
  await hold(3.0);

  const [file] = await Promise.all([demo.waitForEvent("download"), demo.locator("#lint-report").click()]);
  const saved = path.join(require("os").tmpdir(), "excel-twin-report.html"); await file.saveAs(saved);
  const report = await context.newPage(); await report.goto(`file://${saved}`); await report.waitForTimeout(400); await dress(report);
  await caption("One <i>report to send</i>, readable offline");
  x = 480; y = 250; await hold(1.5); await glide(1.0, { scroll: 210 }); await hold(0.8);

  const card = await context.newPage(); page = card;
  await card.setContent(`<style>@font-face{font-family:C;src:url(data:font/woff2;base64,${font}) format("woff2");font-weight:400 700}body{margin:0;height:100vh;background:#14181d;color:#fff;font:400 19px C;display:grid;place-content:center;text-align:center}h1{font:700 60px C;margin:0;letter-spacing:-.02em}p{margin:12px 0 0;color:#c3ccd6}b{color:#FF7A70;font-size:22px;font-weight:600}</style><h1>excel-twin</h1><p>Free and open source, in your browser, Python, CI and git</p><p><b>d0m3n1c0x.github.io/excel-twin</b></p>`);
  await card.evaluate(() => document.fonts.ready); await hold(2.6);
  ff.stdin.end(); await new Promise((r) => ff.on("close", r)); await browser.close(); server.close();

  const mp4 = path.join(OUT, "demo.mp4");
  execFileSync("ffmpeg", ["-v", "error", "-y", "-ss", "5", "-i", mp4, "-frames:v", "1", "-q:v", "3", path.join(OUT, "demo-poster.jpg")]);
  execFileSync("ffmpeg", ["-v", "error", "-y", "-i", mp4, "-vf", "fps=8,scale=860:-1:flags=lanczos,split[a][b];[a]palettegen=max_colors=96:stats_mode=diff[p];[b][p]paletteuse=dither=none:diff_mode=rectangle", path.join(OUT, "demo.gif")]);
  console.log(`${(frames / FPS).toFixed(1)} seconds`);
})().catch((e) => { console.error(e); process.exit(1); });
