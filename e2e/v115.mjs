// 1.1.5: hàng tự giãn theo chữ xuống dòng (mở tệp, gõ), hỏi lưu khi đóng sổ chưa lưu, dán vào nhiều vùng chọn, xóa trang đang xem
import { createRequire } from 'node:module';
import { spawn } from 'node:child_process';
import { mkdirSync, readFileSync, existsSync } from 'node:fs';
// tệp thật của người dùng chỉ để ở máy kiểm thử (không đưa vào kho mã): thiếu thì bỏ qua phép thử
if (!existsSync(new URL('./fixtures/tu-dieu-khien.xlsx', import.meta.url)) || !existsSync(new URL('./fixtures/tu-dieu-khien-3.xlsx', import.meta.url))) { console.log('v115: thiếu tệp mẫu tu-dieu-khien*.xlsx (chỉ có ở máy kiểm thử) — bỏ qua'); process.exit(0); }
const { chromium } = createRequire(import.meta.url)('playwright');
const PORT = 4186, URL0 = `http://localhost:${PORT}/`;
const OUT = new URL('./shots/', import.meta.url).pathname;
mkdirSync(OUT, { recursive: true });
const srv = spawn('npx', ['vite', 'preview', '--port', String(PORT), '--strictPort'], { stdio: 'pipe', detached: true });
await new Promise((r) => { srv.stdout.on('data', (d) => { if (String(d).includes('Local')) r(); }); setTimeout(r, 6000); });
const browser = await chromium.launch();
const ctx = await browser.newContext({ viewport: { width: 1440, height: 860 } });
const page = await ctx.newPage();
const errors = [];
page.on('pageerror', (e) => { errors.push(e.message); console.log('PAGEERR', e.message); });
page.on('dialog', (d) => d.accept());
await page.goto(URL0);
await page.waitForFunction(() => window.__xl && window.__xl.grid);
const X = (f, a) => page.evaluate(f, a);
const wait = (ms = 80) => page.waitForTimeout(ms);
let pass = 0, fail = 0;
const ok = (c, m) => { if (c) pass++; else { fail++; console.log('✗', m); } };

// 1) mở tệp anh gửi: hàng có chữ xuống dòng bị che → tự giãn; hàng có chiều cao tự đặt (customHeight) giữ nguyên
const b64 = readFileSync(new URL('./fixtures/tu-dieu-khien.xlsx', import.meta.url)).toString('base64');
await X((b64) => { const bin = Uint8Array.from(atob(b64), (c) => c.charCodeAt(0)); window.__xl.openPicked({ file: new File([bin], 'tu.xlsx') }); }, b64);
await page.waitForFunction(() => window.__xl && window.__xl.fileName === 'tu.xlsx', null, { timeout: 20000 });
await wait(1200);
const fit = await X(() => {
  const x = window.__xl, g = x.grid, wb = x.wb, out = [];
  for (const s of wb.sheetIds()) {
    const m = wb.meta(s), u = wb.used(s); let wrapped = 0, clipped = 0, grown = 0;
    g.setSheet(s);
    for (let r = 0; r < u.rows; r++) {
      let w = false; for (let c = 0; c < u.cols && !w; c++) w = !!wb.style(s, r, c)?.wr && String(wb.display(s, r, c).text).length > 0;
      if (!w) continue; wrapped++;
      const need = g.neededHeight(r), cur = m.rowH.get(r);
      if (need > cur + 10) clipped++;
      if (cur > 20) grown++;
    }
    out.push({ s: wb.sheetName(s), wrapped, clipped, grown, r2: m.rowH.get(1) });
  }
  g.setSheet(wb.sheetIds()[0]);
  return out;
});
console.log(JSON.stringify(fit));
ok(fit.every((f) => f.clipped === 0), 'không còn hàng nào bị che chữ sau khi mở');
ok(fit.some((f) => f.grown > 0), 'có hàng được giãn');
await page.screenshot({ path: OUT + 'v115-fit-open.png' });

// 2) gõ chữ dài vào ô xuống dòng → hàng giãn; Ctrl+Z một lần trả cả chữ và chiều cao
const typ = await X(() => {
  const x = window.__xl, g = x.grid, wb = x.wb, s = g.sheet;
  wb.setStyle(s, { r1: 40, c1: 1, r2: 40, c2: 1 }, { wr: true });
  const h0 = wb.meta(s).rowH.get(40);
  x.writeInput(40, 1, 'Tủ điều khiển chiếu sáng loại 1 dùng cho tuyến đường có chiều dài lớn, lắp đặt ngoài trời, vỏ inox 304, sơn tĩnh điện, kèm bộ điều khiển thông minh và module 4G');
  const h1 = wb.meta(s).rowH.get(40);
  x.undo();
  return { h0, h1, h2: wb.meta(s).rowH.get(40), t: wb.rawText(s, 40, 1) };
});
ok(typ.h1 > typ.h0 + 10 && typ.h2 === typ.h0 && typ.t === '', 'gõ chữ dài → hàng giãn, Hoàn tác một lần: ' + JSON.stringify(typ));

// 3) dán vào nhiều vùng (Ctrl+chọn): sao chép 1 ô rồi dán vào 2 vùng
const fresh = async () => { await Promise.all([page.waitForNavigation({ timeout: 15000 }).catch(() => {}), X(() => { window.__xl.newBook(); })]); await page.waitForFunction(() => window.__xl && window.__xl.grid && !window.__xl.fileName); await wait(400); };
await fresh();
await X(() => { const x = window.__xl, s = x.grid.sheet; x.wb.setInput(s, 0, 0, '5'); x.wb.setInput(s, 0, 1, '=A1*2'); });
await page.click('#grid canvas, .grid-wrap canvas, canvas', { position: { x: 200, y: 200 } }).catch(() => {});
await X(() => { const g = window.__xl.grid; g.select(0, 1); });
await page.keyboard.press('Control+c');
await wait(100);
const multi = await X(() => {
  const x = window.__xl, g = x.grid;
  g.setAreas([{ r1: 2, c1: 1, r2: 4, c2: 1 }, { r1: 6, c1: 3, r2: 6, c2: 3 }]);
  return g.ranges().length;
});
await page.keyboard.press('Control+v');
await wait(200);
const pv = await X(() => { const x = window.__xl, s = x.grid.sheet, wb = x.wb; return [2, 3, 4].map((r) => wb.rawText(s, r, 1)).concat([wb.rawText(s, 6, 3)]); });
ok(multi === 2 && pv.join('|') === '=A3*2|=A4*2|=A5*2|=C7*2', 'dán 1 ô vào 2 vùng chọn: ' + multi + ' ' + pv.join('|'));

// 4) xóa trang đang xem (trang đầu) → không lỗi, sang trang kế; Hoàn tác trả đúng vị trí
const del = await X(async () => {
  const x = window.__xl, wb = x.wb, errs = [];
  const t0 = x.toast.bind(x); x.toast = (m, k, ...a) => { if (k === 'err') errs.push(m); return t0(m, k, ...a); };
  x.addSheet ? x.addSheet() : wb.addSheet('Sheet2');
  x.renderSheets?.();
  const ids = wb.sheetIds();
  x.grid.setSheet(ids[0]);
  x.removeSheet(ids[0]);
  await new Promise((r) => setTimeout(r, 200));
  const after = wb.sheetIds(), cur = x.grid.sheet;
  x.undo(); await new Promise((r) => setTimeout(r, 200));
  wb.addSheet('S3'); x.renderSheets?.();
  const all = wb.sheetIds(); x.grid.setSheet(all[1]); x.removeSheet(all[1]);
  await new Promise((r) => setTimeout(r, 200));
  const midCur = x.grid.sheet === all[2]; x.undo();
  x.toast = t0;
  return { midCur, ids, after, cur, und: wb.sheetIds().slice(0, ids.length), errs, tabs: [...document.querySelectorAll('#sheets [data-sheet]')].length };
});
ok(del.midCur && del.errs.length === 0 && del.after.length === del.ids.length - 1 && del.cur === del.after[0] && del.und.join() === del.ids.join(), 'xóa trang đang xem: ' + JSON.stringify(del));

// 5) đóng sổ mới có dữ liệu mà chưa từng lưu → hỏi lưu
const close = await X(async () => {
  const x = window.__xl; x.fileDirty = true;
  x.closeBook();
  await new Promise((r) => setTimeout(r, 200));
  const dlg = [...document.querySelectorAll('[role=dialog], .dlg, .dialog')].pop();
  const txt = dlg?.textContent ?? '';
  [...(dlg?.querySelectorAll('button') ?? [])].find((b) => b.textContent.trim() === 'Hủy')?.click();
  return { need: x.needSavePrompt(), txt };
});
ok(/Lưu .*thành tệp \.xlsx\?/.test(close.txt) && /Lưu thành…/.test(close.txt), 'đóng sổ chưa từng lưu → hỏi Lưu thành…: ' + close.txt.slice(0, 120));
await fresh();
const blank = await X(() => { const x = window.__xl; x.fileDirty = true; return x.needSavePrompt(); });
ok(blank === false, 'sổ trống mới → không hỏi');

// 6) Tệp ▸ In ▸ Hiện Lề: kéo đường lề trái/trên trong bản xem trước → đổi lề của trang tính
const b3 = readFileSync(new URL('./fixtures/tu-dieu-khien-3.xlsx', import.meta.url)).toString('base64');
await X((b64) => { const bin = Uint8Array.from(atob(b64), (c) => c.charCodeAt(0)); window.__xl.openPicked({ file: new File([bin], 'tu3.xlsx') }); }, b3);
await page.waitForFunction(() => window.__xl && window.__xl.fileName === 'tu3.xlsx', null, { timeout: 20000 });
await wait(800);
const mg0 = await X(() => { const x = window.__xl; x.backstage.open('print'); return x.wb.meta(x.grid.sheet).print?.mg ?? null; });
await page.waitForSelector('#backstage .bs-preview iframe');
await wait(900);
await page.click('#pv-margins');
await wait(400);
const fr = page.frameLocator('#backstage .bs-preview iframe');
const drag = async (k, dx, dy) => {
  const box = await fr.locator(`.page.cur .mg i[data-k="${k}"]`).boundingBox();
  const x = box.x + box.width / 2, y = box.y + box.height / 2;
  await page.mouse.move(x, y); await page.mouse.down();
  await page.mouse.move(x + dx / 2, y + dy / 2, { steps: 4 }); await page.mouse.move(x + dx, y + dy, { steps: 4 });
  await page.mouse.up(); await wait(500);
};
await drag('l', 40, 0);
await drag('t', 0, 30);
const mg1 = await X(() => { const x = window.__xl, p = x.wb.meta(x.grid.sheet).print; return { mg: p?.mg, margins: p?.margins }; });
console.log('lề trước', JSON.stringify(mg0), 'sau', JSON.stringify(mg1));
const l0 = mg0?.l ?? 0.7, t0 = mg0?.t ?? 0.75;
ok(mg1.mg && mg1.mg.l > l0 + 0.1 && mg1.mg.t > t0 + 0.1 && mg1.margins === 'custom', 'kéo lề trái + trên trong Xem trước khi in');
await page.screenshot({ path: OUT + 'v115-margins.png' });
await X(() => { window.__xl.undo(); });
const mgU = await X(() => { const x = window.__xl; return x.wb.meta(x.grid.sheet).print?.mg?.t; });
ok(Math.abs(mgU - (mg0?.t ?? 0.75)) < 1e-6 || mgU === undefined, 'Hoàn tác kéo lề: ' + mgU);
await page.keyboard.press('Escape');

// 6b) hiệu năng tự giãn hàng: 5.000 hàng × 5 cột chữ xuống dòng — đo theo lô, mỗi lô không treo giao diện lâu
const perf = await X(async () => {
  const x = window.__xl, wb = x.wb, s = x.grid.sheet;
  const txt = 'Tủ điều khiển chiếu sáng thông minh loại 1 lắp ngoài trời vỏ inox kèm module 4G và bộ đo điện năng';
  const rows = Array.from({ length: 5000 }, (_, r) => Array.from({ length: 5 }, (_, c) => (r % 3 ? 'ngắn ' + r : txt + ' ' + r + c)));
  wb.hf.setCellContents({ sheet: s, row: 100, col: 10 }, rows);
  wb.setStyle(s, { r1: 100, c1: 10, r2: 5099, c2: 14 }, { wr: true });
  let maxGap = 0, last = performance.now(), on = true;
  const tick = () => { const t = performance.now(); maxGap = Math.max(maxGap, t - last); last = t; if (on) setTimeout(tick, 0); };
  setTimeout(tick, 0);
  const t0 = performance.now();
  const n = await x.grid.fitRowsOnOpen(s, new Set());
  on = false;
  return { n, ms: Math.round(performance.now() - t0), maxGap: Math.round(maxGap) };
});
console.log('tự giãn 5.000 hàng', JSON.stringify(perf));
ok(perf.n >= 1600 && perf.ms < 5000 && perf.maxGap < 600, 'tự giãn hàng tệp lớn nhanh, không treo: ' + JSON.stringify(perf));

// 7) nút EN/VI trên thanh tiêu đề: đổi giao diện tiếng Anh và trở lại
ok((await page.textContent('#btn-lang')).trim() === 'EN', 'nút EN trên thanh tiêu đề');
await Promise.all([page.waitForEvent('load'), page.click('#btn-lang')]);
await page.waitForFunction(() => window.__xl && window.__xl.grid); await wait(600);
const en = await X(() => ({ b: document.getElementById('btn-lang').textContent.trim(), tabs: [...document.querySelectorAll('#tabs [role=tab]')].map((t) => t.textContent.trim()).join(','), lang: document.documentElement.lang }));
ok(en.b === 'VI' && /Home/.test(en.tabs) && /Insert/.test(en.tabs), 'giao diện English: ' + JSON.stringify(en));
await page.screenshot({ path: OUT + 'v115-english.png' });
await Promise.all([page.waitForEvent('load'), page.click('#btn-lang')]);
await page.waitForFunction(() => window.__xl && window.__xl.grid); await wait(400);
ok((await page.textContent('#btn-lang')).trim() === 'EN' && /Trang đầu/.test(await page.textContent('#tabs')), 'trở lại Tiếng Việt');

ok(errors.length === 0, 'không có lỗi trang: ' + errors.join('; '));
console.log(`v115: ${pass} đạt, ${fail} lỗi`);
await browser.close(); process.kill(-srv.pid);
process.exit(fail ? 1 : 0);
