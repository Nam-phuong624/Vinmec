// Tự chạy luồng "điện thoại quét mã vạch → máy tính tìm khách → in phiếu khám" và chụp lại giao diện.
//
// Chạy (từ thư mục prototype_app; cần Node 22+, Microsoft Edge/Chrome, Microsoft Word, và Python có
// python-docx, openpyxl, cryptography, zxing-cpp, Pillow, PyMuPDF, pywin32):
//   node tools/chup_quet_in_phieu.mjs                 -> lưu ảnh 09_… đến 15_… vào screen-app/
//   node tools/chup_quet_in_phieu.mjs --out D:\anh    -> lưu vào thư mục khác
// Đặt biến môi trường PYTHON=<đường dẫn python.exe> nếu "python" mặc định thiếu thư viện.
//
// Dùng server riêng với dữ liệu GIẢ LẬP trong thư mục tạm (không đọc/ghi data/khai_bao.json); cổng điện thoại chỉ
// nghe 127.0.0.1. Điện thoại là một trình duyệt cỡ điện thoại, camera giả đang soi màn hình "gửi thành công" của khách.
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
  execFileSync(PYTHON, ['-I', '-c', 'import docx, openpyxl, cryptography, zxingcpp, PIL, fitz, win32com.client'], { stdio: 'pipe' });
} catch (e) {
  console.error(`Python "${PYTHON}" thiếu thư viện (đặt biến môi trường PYTHON):\n${String(e.stderr || e.message).trim().split('\n').pop()}`);
  process.exit(2);
}

const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
const freePort = () => new Promise((res) => { const s = net.createServer().listen(0, '127.0.0.1', () => { const p = s.address().port; s.close(() => res(p)); }); });
async function doi(dieuKien, moTa, lan = 100) {
  for (let i = 0; i < lan; i++) { if (await dieuKien()) return; await sleep(150); }
  throw new Error('Chờ quá lâu: ' + moTa);
}

// Dữ liệu giả lập của một người đăng ký
const MAU = {
  dong_y: true, cong_ty_ma: 'VINFAST',
  ca_nhan: { ho_ten: 'Nguyễn Văn An', gioi_tinh: 'Nam', ngay_sinh: '1975-05-12', so_dien_thoai: '0912345678' },
  giay_to: { cccd: '001075012345', ngay_cap: '2021-08-15', noi_cap: 'Cục Cảnh sát quản lý hành chính về trật tự xã hội',
    thuong_tru: { tinh: 'Thành phố Hà Nội', phuong_xa: 'Phường Ba Đình', so_nha_duong: 'Số 12 đường Mẫu' } },
  bo_sung: { dan_toc: 'Kinh', nghe_nghiep: 'Công nhân cơ khí', noi_o_giong_thuong_tru: true },
  gia_dinh: { khong: true }, ban_than: { tra_loi: Object.fromEntries(Array.from({ length: 22 }, (_, i) => [String(i + 1), 'khong'])) },
};

// ---------------------------------------------------------------- trình duyệt (CDP)
const dangMo = [];
async function moTrinhDuyet(thuMuc, them = []) {
  const cong = await freePort();
  const tienTrinh = spawn(BROWSER, ['--headless=new', `--remote-debugging-port=${cong}`, `--user-data-dir=${thuMuc}`, '--no-first-run', '--disable-gpu', ...them, 'about:blank'], { stdio: 'ignore' });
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
  let id = 0; const cho = new Map(); const nghe = {}; const loi = [];
  ws.onmessage = (m) => {
    const j = JSON.parse(m.data);
    if (j.id && cho.has(j.id)) { cho.get(j.id)(j); cho.delete(j.id); return; }
    if (j.method === 'Runtime.exceptionThrown') loi.push(j.params.exceptionDetails.exception?.description || j.params.exceptionDetails.text);
    if (nghe[j.method]) nghe[j.method](j.params);
  };
  const send = (method, params = {}) => new Promise((res) => { const i = ++id; cho.set(i, res); ws.send(JSON.stringify({ id: i, method, params })); });
  const ev = async (expr) => {
    const r = await send('Runtime.evaluate', { expression: expr, awaitPromise: true, returnByValue: true });
    if (r.result.exceptionDetails) throw new Error('Lỗi script trang: ' + (r.result.exceptionDetails.exception?.description || r.result.exceptionDetails.text) + '\n' + expr);
    return r.result.result.value;
  };
  await send('Runtime.enable'); await send('Page.enable');
  const b = {
    send, ev, loi, khi: (ten, ham) => { nghe[ten] = ham; },
    co: (rong, cao, ti_le = 1, mobile = false) => send('Emulation.setDeviceMetricsOverride', { width: rong, height: cao, deviceScaleFactor: ti_le, mobile }),
    mo: (url) => send('Page.navigate', { url }),
    bam: (idv) => ev(`(()=>{const e=document.getElementById(${JSON.stringify(idv)});if(!e)throw new Error('Không thấy #${idv}');e.focus();e.click();return true})()`),
    chup: async (ten) => {
      const r = await send('Page.captureScreenshot', { format: 'png' });
      fs.writeFileSync(path.join(OUT, ten + '.png'), Buffer.from(r.result.data, 'base64'));
      console.log('  đã lưu', ten + '.png');
    },
    dong: async () => { await Promise.race([send('Browser.close'), sleep(1000)]); tienTrinh.kill(); },
  };
  dangMo.push(b);
  return b;
}

// Camera giả: video y4m chứa đúng khung mã vạch trên màn hình điện thoại của khách
async function taoVideo(trinhDuyet, goc, ma, tep) {
  await trinhDuyet.co(390, 844, 2, true);
  await trinhDuyet.mo(goc + '/');
  await doi(() => trinhDuyet.ev(`typeof S !== 'undefined' && !!document.querySelector('h1')`), 'trang khai báo');
  await trinhDuyet.ev(`S.ref=${JSON.stringify(ma)};go('hoan_tat');0`);
  await doi(() => trinhDuyet.ev(`!!document.querySelector('.mavach svg')`), 'mã vạch của khách');
  await sleep(400);
  const o = await trinhDuyet.ev(`(()=>{const r=document.querySelector('.mavach').getBoundingClientRect();return {x:r.x,y:r.y,width:r.width,height:r.height}})()`);
  const anh = (await trinhDuyet.send('Page.captureScreenshot', { format: 'png', clip: { ...o, scale: 1 } })).result.data;
  const xam = await trinhDuyet.ev(`(async()=>{const i=new Image();i.src='data:image/png;base64,${anh}';await i.decode();
    const c=document.createElement('canvas');c.width=640;c.height=480;const g=c.getContext('2d');g.fillStyle='#dfe8e6';g.fillRect(0,0,640,480);
    const w=590,h=i.height*w/i.width;g.drawImage(i,(640-w)/2,(480-h)/2,w,h);
    const d=g.getImageData(0,0,640,480).data;let s='';for(let p=0;p<d.length;p+=4)s+=String.fromCharCode(Math.round(.299*d[p]+.587*d[p+1]+.114*d[p+2]));return btoa(s)})()`);
  const khung = Buffer.concat([Buffer.from('FRAME\n'), Buffer.from(xam, 'base64'), Buffer.alloc(320 * 240 * 2, 128)]);
  fs.writeFileSync(tep, Buffer.concat([Buffer.from('YUV4MPEG2 W640 H480 F10:1 Ip A1:1 C420jpeg\n'), ...Array(10).fill(khung)]));
}

// ---------------------------------------------------------------- chạy
const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'ksk-quet-'));
let server, code = 0;
try {
  fs.mkdirSync(OUT, { recursive: true });
  const [http, https] = [await freePort(), await freePort()];
  const goc = `http://127.0.0.1:${http}`;
  const matKhau = crypto.randomBytes(12).toString('base64url');
  const taiKhoan = path.join(tmp, 'tai_khoan.json');
  execFileSync(PYTHON, ['-I', '-c', 'import importlib.util,sys;from pathlib import Path\n'
    + 's=importlib.util.spec_from_file_location("sv",sys.argv[1]);sv=importlib.util.module_from_spec(s);s.loader.exec_module(sv)\n'
    + 'sv.TAI_KHOAN_FILE=Path(sys.argv[2]);sv.dat_tai_khoan("benhvien.thu",None,sys.stdin.read(),vai_tro="benh_vien")',
    path.join(APP, 'server.py'), taiKhoan], { input: matKhau });
  server = spawn(PYTHON, ['-I', path.join(APP, 'server.py'), '--port', String(http), '--db', path.join(tmp, 'khai_bao_tam.json'), '--tai-khoan', taiKhoan,
    '--web-bung', path.join(tmp, 'web bung'), '--khong-mo-word', '--dien-thoai', '--cong-https', String(https), '--host-dien-thoai', '127.0.0.1'], { stdio: 'ignore' });
  await doi(async () => { try { return (await fetch(goc + '/api/cau-hinh')).ok; } catch { return false; } }, 'server khởi động');

  console.log('1. Khách gửi khai báo (dữ liệu giả lập)');
  const gui = await fetch(goc + '/api/khai-bao', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(MAU) });
  const { ma, loi } = await gui.json();
  if (!ma) throw new Error('Không gửi được khai báo mẫu: ' + (loi || gui.status));

  const may = await moTrinhDuyet(path.join(tmp, 'may-tinh'));
  await taoVideo(may, goc, ma, path.join(tmp, 'camera.y4m'));

  console.log('2. Nhân viên mở trang bệnh viện trên máy tính');
  await may.co(1440, 900);
  await may.mo(goc + '/quan-ly');
  await doi(() => may.ev(`!!document.getElementById('tendn')`), 'màn đăng nhập');
  await may.ev(`document.getElementById('tendn').value='benhvien.thu';document.getElementById('matkhau').value=${JSON.stringify(matKhau)};document.querySelector('form button[type=submit]').click();0`);
  await doi(() => may.ev(`!!document.getElementById('bv-ma') && !!S.bv.data && S.bv.quetSeq >= 0`), 'trang bệnh viện sẵn sàng nhận mã quét');
  await doi(() => may.ev(`[...document.images].every((i) => i.complete && i.naturalWidth)`), 'logo');
  await may.chup('09_quet-ma_may-tinh-cho-quet');
  const duongDan = (await may.ev(`api('bv/ghep-dien-thoai').then((g) => g.url_quet)`)).replace(/\/\/[^/:]+:/, '//127.0.0.1:');

  console.log('3. Điện thoại mở trang quét, camera soi mã vạch của khách');
  const dt = await moTrinhDuyet(path.join(tmp, 'dien-thoai'), ['--ignore-certificate-errors', '--use-fake-device-for-media-stream', '--use-fake-ui-for-media-stream',
    `--use-file-for-fake-video-capture=${path.join(tmp, 'camera.y4m')}`]);
  await dt.co(390, 844, 2, true);
  let giu = null;                                      // giữ lần gửi ảnh đầu tiên để kịp chụp màn đang quét
  dt.khi('Fetch.requestPaused', (p) => { if (!giu) giu = p.requestId; else dt.send('Fetch.continueRequest', { requestId: p.requestId }); });
  await dt.send('Fetch.enable', { patterns: [{ urlPattern: '*/api/quet-anh' }] });
  await dt.mo(duongDan);
  await doi(() => !!giu, 'điện thoại bắt đầu quét');
  await sleep(700);
  await dt.chup('10_quet-ma_dien-thoai-dang-quet');
  await dt.send('Fetch.continueRequest', { requestId: giu });
  await dt.send('Fetch.disable');
  await doi(() => dt.ev(`document.getElementById('bao').textContent.includes(${JSON.stringify('Đã gửi ' + ma)})`), 'điện thoại báo đã gửi mã');
  await sleep(400);
  await dt.chup('11_quet-ma_dien-thoai-da-gui');

  console.log('4. Máy tính tự điền mã và tìm đến khách hàng');
  await doi(() => may.ev(`document.getElementById('bv-ma').value===${JSON.stringify(ma)} && !!document.getElementById('bv-tim-kq') && !document.querySelector('.dlg')`), 'máy tính nhận mã');
  await sleep(500);
  await may.chup('12_quet-ma_may-tinh-tim-thay-khach');

  console.log('5. In phiếu khám');
  await may.bam('bv-kq-in');
  await doi(() => may.ev(`!!document.getElementById('bv-goi-coban')`), 'hộp chọn gói');
  await sleep(300);
  await may.chup('13_in-phieu_chon-goi-kham');
  await may.bam('bv-goi-coban');
  await doi(() => may.ev(`!!document.getElementById('bv-tb')`), 'tạo phiếu');
  const homNay = fs.readdirSync(path.join(tmp, 'web bung'))[0];
  const thuMucPhieu = path.join(tmp, 'web bung', homNay, 'phieu_in');
  const phieu = path.join(thuMucPhieu, fs.readdirSync(thuMucPhieu).find((f) => f.endsWith('.docx')));

  console.log('6. Chụp phần thông tin cá nhân trên phiếu Word');
  process.stdout.write(execFileSync(PYTHON, ['-I', path.join(HERE, 'phieu_ra_anh.py'), phieu, OUT, '14'], { encoding: 'utf8', timeout: 180000 }));

  const loiJs = dangMo.flatMap((b) => b.loi);
  if (loiJs.length) { console.log('Cảnh báo — trình duyệt báo lỗi JS:', loiJs); code = 1; }
  else console.log(`\nXong: ảnh lưu trong ${OUT}`);
} catch (e) {
  console.error('\nLỖI:', e.message);
  code = 1;
} finally {
  for (const b of dangMo) { try { await b.dong(); } catch { /* bỏ qua */ } }
  if (server) server.kill();
  await sleep(1200);
  try { fs.rmSync(tmp, { recursive: true, force: true, maxRetries: 5, retryDelay: 400 }); } catch { console.log('Chưa xóa được thư mục tạm:', tmp); }
  process.exit(code);
}
