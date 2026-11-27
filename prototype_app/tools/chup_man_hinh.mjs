// Tự động điền từng trang của app khai báo và chụp lại giao diện.
//
// Chạy (từ thư mục prototype_app, cần Node 22+, Python 3 và Microsoft Edge/Chrome):
//   node tools/chup_man_hinh.mjs                 -> chụp bản máy tính bảng + điện thoại vào screen-app/
//   node tools/chup_man_hinh.mjs --only tablet   -> chỉ máy tính bảng (hoặc: --only phone)
//   node tools/chup_man_hinh.mjs --out D:\anh    -> lưu vào thư mục khác
//
// Script tự mở một server riêng với file dữ liệu TẠM, nên KHÔNG ghi vào data/khai_bao.json.
// Dữ liệu điền là dữ liệu giả lập (CCCD, họ tên, địa chỉ giả).
import { spawn } from 'node:child_process';
import fs from 'node:fs';
import net from 'node:net';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const HERE = path.dirname(fileURLToPath(import.meta.url));
const APP = path.resolve(HERE, '..');
const arg = (name, def) => { const i = process.argv.indexOf(name); return i > 0 ? process.argv[i + 1] : def; };
const OUT = path.resolve(arg('--out', path.join(APP, 'screen-app')));
const ONLY = arg('--only', '');
const PYTHON = process.env.PYTHON || 'python';
const BROWSER = [process.env.BROWSER,
  'C:/Program Files (x86)/Microsoft/Edge/Application/msedge.exe', 'C:/Program Files/Microsoft/Edge/Application/msedge.exe',
  'C:/Program Files/Google/Chrome/Application/chrome.exe', 'C:/Program Files (x86)/Google/Chrome/Application/chrome.exe']
  .find((p) => p && fs.existsSync(p));
if (!BROWSER) { console.error('Không tìm thấy Edge/Chrome. Đặt biến môi trường BROWSER=<đường dẫn>.'); process.exit(2); }

const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
const freePort = () => new Promise((res) => { const s = net.createServer().listen(0, '127.0.0.1', () => { const p = s.address().port; s.close(() => res(p)); }); });

const SIZES = {
  tablet: { suffix: 'tablet', width: 834, height: 1194, dpr: 1, mobile: false },
  phone: { suffix: 'dien-thoai', width: 390, height: 844, dpr: 2, mobile: true },
};

// ---------------------------------------------------------------- dữ liệu mẫu (giả lập)
const MAU = {
  ho_ten: 'Nguyễn Văn An', ngay_sinh: ['12', '05', '1975'], sdt: '0912345678', cong_ty: 'Vinfast',
  cccd: '001075012345', ngay_cap: ['15', '08', '2021'], noi_cap: 'Cục Cảnh sát quản lý hành chính về trật tự xã hội',
  tinh: 'Thành phố Hà Nội', tinh_tim: 'ha noi', xa_tim: 'ba dinh', so_nha: 'Số 12 đường Mẫu',
  dan_toc: 'Kinh', dan_toc_tim: 'kinh', nghe: 'Công nhân cơ khí',
  hien_tai: { tinh_tim: 'ho chi minh', xa_tim: 'an hoi tay', so_nha: 'Số 8, ngõ 15 đường Ví Dụ' },
  gia_dinh: ['Đái tháo đường', 'Tim mạch'], gia_dinh_khac: 'viêm khớp',
  co: new Set([3, 7, 22]), benh_khac: 'viêm khớp',
};
const NHOM = [[1, 6], [7, 12], [13, 17], [18, 22]];

// ---------------------------------------------------------------- điều khiển trình duyệt (CDP)
let ws, id = 0; const pend = new Map(); const logs = [];
const send = (method, params = {}) => new Promise((res) => { const i = ++id; pend.set(i, res); ws.send(JSON.stringify({ id: i, method, params })); });
async function ev(expr) {
  const r = await send('Runtime.evaluate', { expression: expr, awaitPromise: true, returnByValue: true });
  if (r.result.exceptionDetails) throw new Error('Lỗi script trang: ' + (r.result.exceptionDetails.exception?.description || r.result.exceptionDetails.text) + '\n' + expr);
  return r.result.result.value;
}
const click = (sel) => ev(`(()=>{const e=document.querySelector(${JSON.stringify(sel)});if(!e)throw new Error('Không thấy phần tử: '+${JSON.stringify(sel)});e.click();return true})()`);
const clickText = (sel, text) => ev(`(()=>{const e=[...document.querySelectorAll(${JSON.stringify(sel)})].find(x=>x.textContent.trim().startsWith(${JSON.stringify(text)}));if(!e)throw new Error('Không thấy nút: '+${JSON.stringify(text)});e.click();return true})()`);
async function type(sel, text) {
  await ev(`(()=>{const e=document.querySelector(${JSON.stringify(sel)});if(!e)throw new Error('Không thấy ô: '+${JSON.stringify(sel)});e.focus();e.select&&e.select()})()`);
  await send('Input.dispatchKeyEvent', { type: 'keyDown', key: 'Backspace', code: 'Backspace', windowsVirtualKeyCode: 8 });
  await send('Input.dispatchKeyEvent', { type: 'keyUp', key: 'Backspace', code: 'Backspace', windowsVirtualKeyCode: 8 });
  if (text) await send('Input.insertText', { text });
}
async function pickFromSheet(openSel, search, expectText) {
  await click(openSel); await sleep(500);
  if (search) { await type('.dlg .search input', search); await sleep(250); }
  await ev(`(()=>{const o=[...document.querySelectorAll('.dlg .opt')];const e=${expectText ? `o.find(x=>x.textContent.trim()===${JSON.stringify(expectText)})` : 'o[0]'};if(!e)throw new Error('Không thấy lựa chọn');e.click()})()`);
  await sleep(300);
}
const fillDate = async (p, [d, m, y]) => { await type(`[data-k="${p}.d"]`, d); await type(`[data-k="${p}.m"]`, m); await type(`[data-k="${p}.y"]`, y); };
const prog = () => ev(`document.querySelector('.prog-row b')?.textContent||''`);
const h1 = () => ev(`document.querySelector('h1')?.textContent||''`);

let size, count = 0;
async function setViewport(height) {
  await send('Emulation.setDeviceMetricsOverride', { width: size.width, height, deviceScaleFactor: size.dpr, mobile: size.mobile });
}
// Chụp toàn bộ chiều dài trang (kéo cao khung nhìn để thanh trên/dưới dính đúng chỗ như bản thiết kế).
async function chup(ten, { full = true } = {}) {
  await ev(`document.activeElement&&document.activeElement.blur&&document.activeElement.blur();window.scrollTo(0,0)`);
  if (full) {
    const h = await ev(`Math.max(document.documentElement.scrollHeight, ${size.height})`);
    await setViewport(h); await sleep(250);
  }
  const r = await send('Page.captureScreenshot', { format: 'png' });
  const file = path.join(OUT, `${ten}_${size.suffix}.png`);
  fs.writeFileSync(file, Buffer.from(r.result.data, 'base64'));
  if (full) await setViewport(size.height);
  count++;
  console.log('  đã lưu', path.basename(file));
}
// Trang điền xong: không còn ô lỗi → chụp → bấm Tiếp tục và xác nhận app chấp nhận (sang bước mới).
async function xongTrang(ten, expected) {
  const loi = await ev(`[...document.querySelectorAll('[aria-invalid="true"],[data-err]')].length`);
  if (loi) throw new Error(`Trang "${ten}" đang có ${loi} ô lỗi sau khi điền`);
  await chup(ten);
  await clickText('button', 'Tiếp tục'); await sleep(450);
  const p = await prog();
  if (p !== expected) throw new Error(`Trang "${ten}": app không chấp nhận dữ liệu (đang ở "${p}", mong đợi "${expected}")`);
}

async function chayMotKichThuoc(port, key) {
  size = SIZES[key];
  console.log(`\n== ${key === 'tablet' ? 'Máy tính bảng' : 'Điện thoại'} ${size.width}px ==`);
  await send('Emulation.setDeviceMetricsOverride', { width: size.width, height: size.height, deviceScaleFactor: size.dpr, mobile: size.mobile });
  await send('Page.navigate', { url: `http://127.0.0.1:${port}/` });
  await sleep(1500);
  await ev(`localStorage.clear()`);
  await send('Page.reload'); await sleep(1500);

  // 1. Thông tin cá nhân
  await type('[data-k="ho_ten"]', MAU.ho_ten);
  await click('[data-k="gioi_tinh:Nam"]'); await sleep(150);
  await fillDate('ns', MAU.ngay_sinh);
  await type('[data-k="sdt"]', MAU.sdt);
  await pickFromSheet('[data-k="cong_ty"]', null, MAU.cong_ty);
  await xongTrang('01_thong-tin-ca-nhan', 'Bước 2/6');

  // 2. Giấy tờ và địa chỉ
  await type('[data-k="cccd"]', MAU.cccd);
  await fillDate('nc', MAU.ngay_cap);
  await click(`[data-k="noi_cap=${MAU.noi_cap}"]`); await sleep(200);
  await pickFromSheet('[data-k="tt.tinh"]', MAU.tinh_tim);
  await pickFromSheet('[data-k="tt.xa"]', MAU.xa_tim);
  await type('[data-k="tt.so"]', MAU.so_nha);
  await xongTrang('02_giay-to-va-dia-chi', 'Bước 3/6');

  // 3. Thông tin bổ sung (chọn "Không" để chụp luôn phần địa chỉ nơi ở hiện tại)
  await pickFromSheet('[data-k="dan_toc"]', MAU.dan_toc_tim);
  await type('[data-k="nghe"]', MAU.nghe);
  await click('[data-k="giong:Không"]'); await sleep(300);
  await pickFromSheet('[data-k="nh.tinh"]', MAU.hien_tai.tinh_tim);
  await pickFromSheet('[data-k="nh.xa"]', MAU.hien_tai.xa_tim);
  await type('[data-k="nh.so"]', MAU.hien_tai.so_nha);
  await xongTrang('03_thong-tin-bo-sung', 'Bước 4/6');

  // 4. Tiền sử gia đình
  for (const b of MAU.gia_dinh) await click(`[data-k="gd:${b}"]`);
  await click('[data-k="gd:khac"]'); await sleep(250);
  await type('[data-k="gd.khac"]', MAU.gia_dinh_khac);
  await xongTrang('04_tien-su-gia-dinh', 'Bước 5/6');

  // 5. Tiền sử bản thân — 4 phần
  for (let g = 0; g < NHOM.length; g++) {
    for (let n = NHOM[g][0]; n <= NHOM[g][1]; n++) await click(`[data-k="q${n}:${MAU.co.has(n) ? 'co' : 'khong'}"]`);
    await sleep(200);
    if (g === NHOM.length - 1) await type('[data-k="benh_khac"]', MAU.benh_khac);
    await xongTrang(`05${'abcd'[g]}_tien-su-ban-than_phan-${g + 1}`, g === NHOM.length - 1 ? 'Bước 6/6' : 'Bước 5/6');
  }

  // 6. Xem lại và gửi
  if ((await h1()) !== 'Xem lại và gửi') throw new Error('Không tới được màn Xem lại');
  await chup('06_xem-lai-va-gui');

  // 7. Hộp cam kết (chụp đúng khung nhìn vì là hộp nổi)
  await clickText('button', 'Gửi thông tin'); await sleep(400);
  await click('.dlg [data-k="dong_y"]'); await sleep(200);
  await chup('07_dong-y-su-dung-thong-tin', { full: false });

  // 8. Gửi và hoàn tất
  await clickText('.dlg button', 'Đồng ý và gửi'); await sleep(1200);
  if ((await h1()) !== 'Đã gửi thông tin thành công') throw new Error('Gửi không thành công');
  await chup('08_hoan-tat');
}

// ---------------------------------------------------------------- chạy
const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'ksk-chup-'));
let server, edge, code = 0;
try {
  fs.mkdirSync(OUT, { recursive: true });
  const port = await freePort();
  server = spawn(PYTHON, ['-I', path.join(APP, 'server.py'), '--port', String(port), '--db', path.join(tmp, 'khai_bao_tam.json')], { stdio: 'ignore' });
  for (let i = 0; ; i++) {
    try { if ((await fetch(`http://127.0.0.1:${port}/api/cau-hinh`)).ok) break; } catch { /* chờ */ }
    if (i > 50) throw new Error('Server không khởi động được (kiểm tra Python: biến môi trường PYTHON)');
    await sleep(200);
  }
  const dport = await freePort();
  edge = spawn(BROWSER, ['--headless=new', `--remote-debugging-port=${dport}`, `--user-data-dir=${path.join(tmp, 'profile')}`, '--no-first-run', '--disable-gpu', 'about:blank'], { stdio: 'ignore' });
  for (let i = 0; ; i++) {
    try {
      const t = await (await fetch(`http://127.0.0.1:${dport}/json`)).json();
      const pg = t.find((x) => x.type === 'page');
      if (pg) { ws = new WebSocket(pg.webSocketDebuggerUrl); break; }
    } catch { /* chờ */ }
    if (i > 50) throw new Error('Không mở được trình duyệt');
    await sleep(200);
  }
  await new Promise((r) => (ws.onopen = r));
  ws.onmessage = (m) => {
    const j = JSON.parse(m.data);
    if (j.id && pend.has(j.id)) { pend.get(j.id)(j); pend.delete(j.id); }
    else if (j.method === 'Runtime.exceptionThrown') logs.push('Lỗi JS: ' + (j.params.exceptionDetails.exception?.description || j.params.exceptionDetails.text));
  };
  await send('Runtime.enable'); await send('Page.enable');
  for (const key of Object.keys(SIZES)) if (!ONLY || ONLY === key) await chayMotKichThuoc(port, key);
  console.log(`\nXong: ${count} ảnh trong ${OUT}`);
  if (logs.length) { console.log('Cảnh báo — trình duyệt báo lỗi JS:', logs); code = 1; }
} catch (e) {
  console.error('\nLỖI:', e.message);
  code = 1;
} finally {
  try { await send('Browser.close'); } catch { /* bỏ qua */ }
  if (edge) edge.kill();
  if (server) server.kill();
  await sleep(500);
  fs.rmSync(tmp, { recursive: true, force: true });
  process.exit(code);
}
