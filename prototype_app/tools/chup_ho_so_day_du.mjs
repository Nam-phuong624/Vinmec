// Tự chạy trọn vẹn cho MỘT khách hàng giả lập: gửi khai báo đầy đủ → "Tạo danh sách" vào OH (OH cấp PID)
// → in phiếu khám (đủ thông tin, tiền sử bệnh, PID) → chụp lại.
//
// Chạy (từ thư mục prototype_app; cần Node 22+, Microsoft Edge/Chrome, Microsoft Word, và Python có
// python-docx, openpyxl, pywinauto, pywin32, Pillow, PyMuPDF):
//   node tools/chup_ho_so_day_du.mjs                 -> lưu ảnh 16_… đến 21_… và file phiếu .docx vào screen-app/
//   node tools/chup_ho_so_day_du.mjs --out D:\anh    -> lưu vào thư mục khác
// Đặt biến môi trường PYTHON=<đường dẫn python.exe> nếu "python" mặc định thiếu thư viện.
//
// Dùng server riêng với dữ liệu tạm (không đọc/ghi data/khai_bao.json) và một cửa sổ OHDemo RIÊNG mở ngoài màn hình
// (không đụng cửa sổ OH đang mở).
import { spawn, execFileSync } from 'node:child_process';
import crypto from 'node:crypto';
import fs from 'node:fs';
import net from 'node:net';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const HERE = path.dirname(fileURLToPath(import.meta.url));
const APP = path.resolve(HERE, '..');
const arg = (name, def) => { const i = process.argv.indexOf(name); return i > 0 ? process.argv[i + 1] : def; };
const OUT = path.resolve(arg('--out', path.join(APP, 'screen-app')));
const PYTHON = process.env.PYTHON || 'python';
const BROWSER = [process.env.BROWSER,
  'C:/Program Files (x86)/Microsoft/Edge/Application/msedge.exe', 'C:/Program Files/Microsoft/Edge/Application/msedge.exe',
  'C:/Program Files/Google/Chrome/Application/chrome.exe', 'C:/Program Files (x86)/Google/Chrome/Application/chrome.exe']
  .find((p) => p && fs.existsSync(p));
if (!BROWSER) { console.error('Không tìm thấy Edge/Chrome. Đặt biến môi trường BROWSER=<đường dẫn>.'); process.exit(2); }
try {
  execFileSync(PYTHON, ['-I', '-c', 'import docx, openpyxl, pywinauto, win32ui, win32com.client, PIL, fitz'], { stdio: 'pipe' });
} catch (e) {
  console.error(`Python "${PYTHON}" thiếu thư viện (đặt biến môi trường PYTHON):\n${String(e.stderr || e.message).trim().split('\n').pop()}`);
  process.exit(2);
}

const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
const freePort = () => new Promise((res) => { const s = net.createServer().listen(0, '127.0.0.1', () => { const p = s.address().port; s.close(() => res(p)); }); });
async function doi(dieuKien, moTa, lan = 200) {
  for (let i = 0; i < lan; i++) { if (await dieuKien()) return; await sleep(150); }
  throw new Error('Chờ quá lâu: ' + moTa);
}
const py = (...a) => execFileSync(PYTHON, ['-B', '-I', ...a], { encoding: 'utf8', timeout: 180000, stdio: ['pipe', 'pipe', 'pipe'] }).trim();

// Khách hàng giả lập, khai đủ mọi mục (cùng dữ liệu với ảnh 01–08)
const CO = new Set([3, 7, 22]);
const MAU = {
  dong_y: true, cong_ty_ma: 'VINFAST',
  ca_nhan: { ho_ten: 'Nguyễn Văn An', gioi_tinh: 'Nam', ngay_sinh: '1975-05-12', so_dien_thoai: '0912345678' },
  giay_to: { cccd: '001075012345', ngay_cap: '2021-08-15', noi_cap: 'Cục Cảnh sát quản lý hành chính về trật tự xã hội',
    thuong_tru: { tinh: 'Thành phố Hà Nội', phuong_xa: 'Phường Ba Đình', so_nha_duong: 'Số 12 đường Mẫu' } },
  bo_sung: { dan_toc: 'Kinh', nghe_nghiep: 'Công nhân cơ khí', noi_o_giong_thuong_tru: false,
    noi_o_hien_tai: { tinh: 'Thành phố Hồ Chí Minh', phuong_xa: 'Phường An Hội Tây', so_nha_duong: 'Số 8, ngõ 15 đường Ví Dụ' } },
  gia_dinh: { khong: false, benh: ['Đái tháo đường', 'Tim mạch'], benh_khac: 'viêm khớp' },
  ban_than: { tra_loi: Object.fromEntries(Array.from({ length: 22 }, (_, i) => [String(i + 1), CO.has(i + 1) ? 'co' : 'khong'])), benh_khac: 'viêm khớp' },
};

// ---------------------------------------------------------------- trình duyệt (CDP)
async function moTrinhDuyet(thuMuc) {
  const cong = await freePort();
  const tienTrinh = spawn(BROWSER, ['--headless=new', `--remote-debugging-port=${cong}`, `--user-data-dir=${thuMuc}`, '--no-first-run', '--disable-gpu', 'about:blank'], { stdio: 'ignore' });
  let ws;
  for (let i = 0; i < 60 && !ws; i++) {
    try {
      const t = (await (await fetch(`http://127.0.0.1:${cong}/json`)).json()).find((x) => x.type === 'page');
      if (t) { ws = new WebSocket(t.webSocketDebuggerUrl); break; }
    } catch { /* chờ */ }
    await sleep(200);
  }
  if (!ws) throw new Error('Không mở được trình duyệt');
  await new Promise((r) => (ws.onopen = r));
  let id = 0; const cho = new Map(); const loi = [];
  ws.onmessage = (m) => {
    const j = JSON.parse(m.data);
    if (j.id && cho.has(j.id)) { cho.get(j.id)(j); cho.delete(j.id); return; }
    if (j.method === 'Runtime.exceptionThrown') loi.push(j.params.exceptionDetails.exception?.description || j.params.exceptionDetails.text);
  };
  const send = (method, params = {}) => new Promise((res) => { const i = ++id; cho.set(i, res); ws.send(JSON.stringify({ id: i, method, params })); });
  const ev = async (expr) => {
    const r = await send('Runtime.evaluate', { expression: expr, awaitPromise: true, returnByValue: true });
    if (r.result.exceptionDetails) throw new Error('Lỗi script trang: ' + (r.result.exceptionDetails.exception?.description || r.result.exceptionDetails.text) + '\n' + expr);
    return r.result.result.value;
  };
  await send('Runtime.enable'); await send('Page.enable');
  return {
    send, ev, loi,
    bam: (idv) => ev(`(()=>{const e=document.getElementById(${JSON.stringify(idv)});if(!e)throw new Error('Không thấy #${idv}');e.focus();e.click();return true})()`),
    chup: async (ten) => {
      const r = await send('Page.captureScreenshot', { format: 'png' });
      fs.writeFileSync(path.join(OUT, ten + '.png'), Buffer.from(r.result.data, 'base64'));
      console.log('  đã lưu', ten + '.png');
    },
    dong: async () => { await Promise.race([send('Browser.close'), sleep(1000)]); tienTrinh.kill(); },
  };
}

// ---------------------------------------------------------------- chạy
const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'ksk-hoso-'));
let server, may, ohPid, code = 0;
try {
  fs.mkdirSync(OUT, { recursive: true });
  const goc = `http://127.0.0.1:${await freePort()}`;
  const matKhau = crypto.randomBytes(12).toString('base64url');
  const taiKhoan = path.join(tmp, 'tai_khoan.json');
  execFileSync(PYTHON, ['-I', '-c', 'import importlib.util,sys;from pathlib import Path\n'
    + 's=importlib.util.spec_from_file_location("sv",sys.argv[1]);sv=importlib.util.module_from_spec(s);s.loader.exec_module(sv)\n'
    + 'sv.TAI_KHOAN_FILE=Path(sys.argv[2]);sv.dat_tai_khoan("benhvien.thu",None,sys.stdin.read(),vai_tro="benh_vien")',
    path.join(APP, 'server.py'), taiKhoan], { input: matKhau });
  ohPid = py(path.join(HERE, 'oh_chup.py'), 'mo').split(/\s+/).pop();
  server = spawn(PYTHON, ['-B', '-I', path.join(APP, 'server.py'), '--port', goc.split(':').pop(), '--db', path.join(tmp, 'khai_bao_tam.json'), '--tai-khoan', taiKhoan,
    '--web-bung', path.join(tmp, 'web bung'), '--khong-mo-word'], { stdio: 'ignore', env: { ...process.env, RPA_OH_PID: ohPid, RPA_RUNTIME: path.join(tmp, 'rpa'), PYTHONDONTWRITEBYTECODE: '1' } });
  await doi(async () => { try { return (await fetch(goc + '/api/cau-hinh')).ok; } catch { return false; } }, 'server khởi động');

  console.log('1. Khách gửi khai báo đầy đủ (dữ liệu giả lập)');
  const gui = await fetch(goc + '/api/khai-bao', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(MAU) });
  const kq = await gui.json();
  if (!kq.ma) throw new Error('Không gửi được khai báo mẫu: ' + JSON.stringify(kq));

  console.log('2. Bệnh viện bấm “Tạo danh sách” → RPA tạo hồ sơ trên OH');
  may = await moTrinhDuyet(path.join(tmp, 'may-tinh'));
  await may.send('Emulation.setDeviceMetricsOverride', { width: 1440, height: 900, deviceScaleFactor: 1, mobile: false });
  await may.send('Page.navigate', { url: goc + '/quan-ly' });
  await doi(() => may.ev(`!!document.getElementById('tendn')`), 'màn đăng nhập');
  await may.ev(`document.getElementById('tendn').value='benhvien.thu';document.getElementById('matkhau').value=${JSON.stringify(matKhau)};document.querySelector('form button[type=submit]').click();0`);
  await doi(() => may.ev(`!!S.bv.data && !!document.getElementById('bv-tao') && !document.getElementById('bv-tao').disabled`), 'trang bệnh viện');
  await may.bam('bv-tao');
  await may.bam('oh-do');
  await doi(() => may.ev(`!!S.bv.oh && (S.bv.oh.trang_thai === 'xong' || S.bv.oh.trang_thai === 'loi')`), 'RPA chạy xong', 600);
  const dong = await may.ev(`S.bv.oh.dong[0]`);
  const pid = /PID (\w+)/.exec(dong.chi_tiet)?.[1];
  if (dong.loai !== 'tao' || !pid) throw new Error('RPA không tạo được hồ sơ: ' + dong.chi_tiet);
  console.log(`   ${kq.ma} → PID ${pid}`);
  await sleep(500);
  await may.ev(`document.getElementById('bv-oh').scrollIntoView({ block: 'center' }); 0`);
  await sleep(400);
  await may.chup('16_tao-danh-sach_ma-pid');
  process.stdout.write(py(path.join(HERE, 'oh_chup.py'), 'chup', ohPid, pid, path.join(OUT, '17_oh_ho-so-vua-tao.png')).replace(/^/gm, '  ') + '\n');

  console.log('3. In phiếu khám');
  await may.ev(`window.scrollTo(0, 0); 0`);
  await may.ev(`bvIn(${JSON.stringify(kq.ma)}, 'coban'); 0`);
  await doi(() => may.ev(`!!document.getElementById('bv-tb')`), 'tạo phiếu');
  const ngay = fs.readdirSync(path.join(tmp, 'web bung')).find((d) => fs.existsSync(path.join(tmp, 'web bung', d, 'phieu_in')));
  const thuMuc = path.join(tmp, 'web bung', ngay, 'phieu_in');
  const phieu = path.join(thuMuc, fs.readdirSync(thuMuc).find((f) => f.endsWith('.docx')));
  const banLuu = path.join(OUT, `phieu-kham_mau-gia-lap_${pid}.docx`);
  fs.copyFileSync(phieu, banLuu);
  console.log('  đã lưu', path.basename(banLuu));

  console.log('4. Chụp các trang phiếu đã điền');
  console.log(py(path.join(HERE, 'phieu_ra_anh.py'), phieu, OUT, '18', '--day-du'));

  if (may.loi.length) { console.log('Cảnh báo — trình duyệt báo lỗi JS:', may.loi); code = 1; }
  else console.log(`\nXong: lưu trong ${OUT}`);
} catch (e) {
  console.error('\nLỖI:', e.message, e.stderr ? '\n' + e.stderr : '');
  code = 1;
} finally {
  if (may) { try { await may.dong(); } catch { /* bỏ qua */ } }
  if (server) server.kill();
  if (ohPid) { try { py(path.join(HERE, 'oh_chup.py'), 'dong', ohPid); } catch { /* đã đóng */ } }
  await sleep(1200);
  try { fs.rmSync(tmp, { recursive: true, force: true, maxRetries: 5, retryDelay: 400 }); } catch { console.log('Chưa xóa được thư mục tạm:', tmp); }
  process.exit(code);
}
