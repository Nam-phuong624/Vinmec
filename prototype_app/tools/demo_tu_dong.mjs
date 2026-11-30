// Chạy DEMO tự động toàn bộ app trên màn hình thật để quay video: 1 công ty thêm danh sách khám (dán từ Excel), gửi mã khám
// qua Zalo (giả lập) → 2 nhân viên mở tin Zalo, khai báo (thông tin cơ bản điền sẵn) → 3 công ty xác nhận danh sách, lên gói
// khám → 4 bệnh viện (tìm mã, sửa thông tin, Tạo danh sách đưa vào OH bằng RPA, in phiếu, tải Excel) → 5 khách tự in phiếu
// ở quầy (/user, camera điện thoại GIẢ LẬP: tools/demo_camera_gia.py). Chạy:
//
//   node tools/demo_tu_dong.mjs                   (từ thư mục prototype_app; cần Node 22+, Microsoft Edge, Microsoft Word)
//   node tools/demo_tu_dong.mjs --cham 1.5        thao tác chậm hơn 1,5 lần (mặc định 1)
//   node tools/demo_tu_dong.mjs --phan 4,5        chỉ chạy các phần chọn; phần bị bỏ được làm sẵn qua API
//   node tools/demo_tu_dong.mjs --quay            tự quay video bằng OBS Studio (bắt đầu ở màn mở đầu, dừng ở màn kết)
//   node tools/demo_tu_dong.mjs --cho-bam         trước mỗi phần chờ bấm Enter ở cửa sổ lệnh (khi --quay: tạm dừng quay lúc chờ)
//   node tools/demo_tu_dong.mjs --khong-mo-word   in phiếu / tải danh sách lỗi nhưng không mở Word, Excel
//   node tools/demo_tu_dong.mjs --giu-oh          để nguyên cửa sổ OH khi xong (mặc định đóng)
//   node tools/demo_tu_dong.mjs --moc <file.jsonl> ghi mốc thời gian từng chú thích / màn tiêu đề (giây kể từ lúc bắt đầu quay)
//                                                 để viết kịch bản lồng tiếng khớp video
// Đặt biến môi trường PYTHON=<python.exe> nếu "python" mặc định thiếu thư viện (pywinauto, pywin32, python-docx, openpyxl...).
//
// Dữ liệu GIẢ LẬP trên server tạm (cổng riêng, thư mục tạm; không đọc/ghi data/khai_bao.json, không dùng tài khoản thật).
// OH: mở một cửa sổ OHDemo RIÊNG (OHDemo giữ dữ liệu trong bộ nhớ, đóng là mất), RPA chỉ điều khiển cửa sổ đó.
// Phần 4 không cần điện thoại: script tự tạo hình camera (điện thoại của khách hiện mã vạch đưa vào khung) và gửi lên máy chủ
// như trang camera thật; máy chủ đọc mã vạch trong hình. Trong lúc chạy: không dùng chuột, bàn phím.
import { spawn, execFileSync } from 'node:child_process';
import crypto from 'node:crypto';
import fs from 'node:fs';
import net from 'node:net';
import os from 'node:os';
import path from 'node:path';
import readline from 'node:readline';
import { fileURLToPath } from 'node:url';
import { batDauQuay } from './obs_quay.mjs';

const HERE = path.dirname(fileURLToPath(import.meta.url));
const APP = path.resolve(HERE, '..');
const arg = (ten, mac) => { const i = process.argv.indexOf(ten); return i > 0 ? process.argv[i + 1] : mac; };
const co = (ten) => process.argv.includes(ten);
const KIEM_THU = co('--kiem-thu');                // chạy ẩn để kiểm tra kịch bản (trình duyệt headless, OH ngoài màn hình, không mở Word)
const PHAN = new Set(String(arg('--phan', '1,2,3,4,5')).split(',').map((x) => Number(x.trim())).filter((x) => x >= 1 && x <= 5));
const CHAM = KIEM_THU ? 0.3 : Math.min(4, Math.max(0.3, Number(arg('--cham', '1')) || 1));
const BROWSER = [process.env.BROWSER,
  'C:/Program Files (x86)/Microsoft/Edge/Application/msedge.exe', 'C:/Program Files/Microsoft/Edge/Application/msedge.exe',
  'C:/Program Files/Google/Chrome/Application/chrome.exe', 'C:/Program Files (x86)/Google/Chrome/Application/chrome.exe']
  .find((p) => p && fs.existsSync(p));
if (!BROWSER) { console.error('Không tìm thấy Edge/Chrome. Đặt biến môi trường BROWSER=<đường dẫn>.'); process.exit(2); }
const CAN = 'import docx, openpyxl, pywinauto, win32gui, win32com.client';
const PYTHON = [process.env.PYTHON, 'python', path.join(os.homedir(), 'miniconda3', 'envs', 'vinmec', 'python.exe')].find((p) => {
  if (!p) return false;
  try { execFileSync(p, ['-I', '-c', CAN], { stdio: 'pipe' }); return true; } catch { return false; }
});
if (!PYTHON) { console.error(`Không thấy Python có đủ thư viện (${CAN}). Đặt biến môi trường PYTHON=<python.exe>.`); process.exit(2); }

const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
const nghi = (ms) => sleep(ms * CHAM);
const freePort = () => new Promise((res) => { const s = net.createServer().listen(0, '127.0.0.1', () => { const p = s.address().port; s.close(() => res(p)); }); });
async function doi(dieuKien, moTa, giay = 45) {
  for (let i = 0; i < giay * 6; i++) { if (await dieuKien()) return; await sleep(166); }
  throw new Error('Chờ quá lâu: ' + moTa);
}
const cuaSo = (...a) => KIEM_THU && ['truoc', 'trai'].includes(a[0]) ? (a[0] === 'trai' ? '768' : '') : execFileSync(PYTHON, ['-B', '-I', path.join(HERE, 'demo_cua_so.py'), ...a], { encoding: 'utf8', timeout: 30000, stdio: ['pipe', 'pipe', 'pipe'] }).trim();
let quay = null;                                     // OBS đang quay (--quay)
// --moc: mốc thời gian chú thích (t = giây kể từ lúc bắt đầu quay; chưa quay thì tính từ lúc chạy) để lồng tiếng khớp video
const MOC = arg('--moc', '');
let T0 = Date.now(), tamDungTu = 0, daTamDung = 0;
if (MOC) fs.writeFileSync(MOC, '');
function ghiMoc(loai, tieu, chu) {
  if (!MOC) return;
  const t = (Date.now() - T0 - daTamDung) / 1000;
  fs.appendFileSync(MOC, JSON.stringify({ t: Math.round(t * 100) / 100, loai, tieu, chu }) + '\n');
}
async function choBam(phan) {
  if (!co('--cho-bam')) return;
  if (quay) { await quay.tamDung(); tamDungTu = Date.now(); }
  const rl = readline.createInterface({ input: process.stdin, output: process.stdout });
  await new Promise((r) => rl.question(`\n>> Bấm Enter để chạy phần: ${phan} `, r));
  rl.close();
  if (quay) { await sleep(300); await quay.tiepTuc(); daTamDung += Date.now() - tamDungTu; }
}
async function dungQuay() {
  if (!quay) return;
  const q = quay; quay = null;
  const tep = await q.dung();
  console.log(tep ? `\nVideo đã quay: ${tep}` : '\nĐã dừng quay (xem file trong thư mục Recording của OBS).');
}

// ---------------------------------------------------------------- lớp phủ: chú thích từng bước + vòng tròn chỗ bấm
const LOP_PHU = `(()=>{if(document.getElementById('demo-css'))return;const st=document.createElement('style');st.id='demo-css';st.textContent=\`
#demo-cap{position:fixed;left:50%;bottom:16px;transform:translateX(-50%);width:max-content;max-width:min(94vw,1000px);background:rgba(7,44,41,.93);color:#fff;
 font:600 18px/1.45 'Be Vietnam Pro',system-ui,sans-serif;padding:10px 22px;border-radius:12px;z-index:2147483647;pointer-events:none;box-shadow:0 8px 26px rgba(0,0,0,.28);text-align:center;transition:opacity .25s}
#demo-cap small{display:block;font-weight:500;font-size:14px;color:#F6D77A;letter-spacing:.2px}
.demo-vong{position:fixed;width:46px;height:46px;margin:-23px 0 0 -23px;border:4px solid #F2B705;border-radius:50%;z-index:2147483647;pointer-events:none;animation:demoV .8s ease-out forwards}
@keyframes demoV{0%{transform:scale(.35);opacity:1}100%{transform:scale(1.6);opacity:0}}
.demo-nhan{outline:3px solid #F2B705!important;outline-offset:3px;border-radius:6px}\`;document.documentElement.appendChild(st)})();0`;

const dangMo = [];
async function moTrinhDuyet(ten, tmp, { x = 0, y = 0, w = 1536, h = 824 } = {}) {
  const cong = await freePort();
  // hồ sơ trình duyệt riêng: tắt hỏi lưu mật khẩu, tự điền, dịch trang, bảng tải xuống (không che màn hình khi quay)
  const hoSo = path.join(tmp, 'edge-' + ten);
  fs.mkdirSync(path.join(hoSo, 'Default'), { recursive: true });
  fs.writeFileSync(path.join(hoSo, 'Default', 'Preferences'), JSON.stringify({
    credentials_enable_service: false, profile: { password_manager_enabled: false }, autofill: { profile_enabled: false, credit_card_enabled: false },
    translate: { enabled: false }, translate_blocked_languages: ['vi'],
    download: { prompt_for_download: false }, browser: { show_hub_popup_on_download_start: false } }));
  const tt = spawn(BROWSER, [...(KIEM_THU ? ['--headless=new'] : []), `--remote-debugging-port=${cong}`, `--user-data-dir=${hoSo}`, '--no-first-run', '--no-default-browser-check',
    '--disable-features=Translate,msEdgeTranslate,msEdgeSidebarV2,msUndersideButton', '--hide-crash-restore-bubble', `--window-position=${x},${y}`, `--window-size=${w},${h}`,
    '--app=data:text/html,<title>Demo</title>'], { stdio: 'ignore' });     // mở thẳng chế độ ứng dụng: không tab, không thanh địa chỉ
  let ws;
  for (let i = 0; i < 80 && !ws; i++) {
    try {
      const t = (await (await fetch(`http://127.0.0.1:${cong}/json`)).json()).find((p) => p.type === 'page');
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
    if (r.result.exceptionDetails) throw new Error('Lỗi script trang: ' + (r.result.exceptionDetails.exception?.description || r.result.exceptionDetails.text) + '\n' + expr.slice(0, 200));
    return r.result.result.value;
  };
  await send('Runtime.enable'); await send('Page.enable');
  const tim = (sel) => `(()=>{const e=document.querySelector(${JSON.stringify(sel)});if(!e)throw new Error('Không thấy '+${JSON.stringify(sel)});return e})()`;
  const b = {
    ev, send, loi, pid: tt.pid,
    mo: async (url) => { await send('Page.navigate', { url }); await sleep(900); await ev(LOP_PHU); },
    // chú thích dưới màn hình: tieu = phần đang làm (chữ vàng nhỏ), chu = việc đang làm
    noi: async (tieu, chu) => {
      ghiMoc('chu_thich', tieu, chu);
      await ev(LOP_PHU);
      await ev(`(()=>{let c=document.getElementById('demo-cap');if(!c){c=document.createElement('div');c.id='demo-cap';document.documentElement.appendChild(c)}
        c.replaceChildren();const s=document.createElement('small');s.textContent=${JSON.stringify(tieu)};c.append(s,${JSON.stringify(chu)})})()`);
    },
    // đánh dấu vùng đang nói tới (viền vàng) trong vài giây
    chi: async (sel, giay = 2.5) => {
      await ev(`(()=>{const ds=[...document.querySelectorAll(${JSON.stringify(sel)})];if(!ds.length)return;ds[0].scrollIntoView({block:'center',behavior:'smooth'});
        ds.forEach(e=>e.classList.add('demo-nhan'));setTimeout(()=>ds.forEach(e=>e.classList.remove('demo-nhan')),${Math.round(giay * 1000 * CHAM)})})()`);
      await nghi(giay * 1000);
    },
    bam: async (sel, { cho: truoc = 450 } = {}) => {
      await ev(LOP_PHU);
      await ev(`(()=>{const e=${tim(sel)};e.scrollIntoView({block:'nearest',behavior:'smooth'})})()`);
      await nghi(truoc);
      await ev(`(()=>{const e=${tim(sel)};let r=e.getBoundingClientRect();if(r.width<14||r.height<14){const l=e.closest('label');if(l)r=l.getBoundingClientRect()}
        const v=document.createElement('div');v.className='demo-vong';v.style.left=(r.left+r.width/2)+'px';v.style.top=(r.top+r.height/2)+'px';document.documentElement.appendChild(v);
        setTimeout(()=>v.remove(),900);e.focus&&e.focus({preventScroll:true});e.click()})()`);
      await nghi(650);
    },
    bamChu: async (sel, chu) => {
      const id = 'demo-' + crypto.randomBytes(3).toString('hex');
      await ev(`(()=>{const e=[...document.querySelectorAll(${JSON.stringify(sel)})].find(x=>x.textContent.trim().startsWith(${JSON.stringify(chu)}));if(!e)throw new Error('Không thấy nút: '+${JSON.stringify(chu)});e.dataset.demo=${JSON.stringify(id)}})()`);
      await b.bam(`[data-demo="${id}"]`);
    },
    // gõ từng ký tự như người thật
    go: async (sel, chu, { xoa = true } = {}) => {
      await ev(`(()=>{const e=${tim(sel)};e.scrollIntoView({block:'nearest',behavior:'smooth'});e.focus();if(${xoa}&&e.select)e.select()})()`);
      await nghi(250);
      if (xoa) {
        await send('Input.dispatchKeyEvent', { type: 'keyDown', key: 'Backspace', code: 'Backspace', windowsVirtualKeyCode: 8 });
        await send('Input.dispatchKeyEvent', { type: 'keyUp', key: 'Backspace', code: 'Backspace', windowsVirtualKeyCode: 8 });
      }
      for (const kt of chu) { await send('Input.insertText', { text: kt }); await sleep((35 + Math.random() * 45) * CHAM); }
      await nghi(300);
    },
    dat: (sel, v) => ev(`(()=>{const e=${tim(sel)};e.classList.add('demo-nhan');setTimeout(()=>e.classList.remove('demo-nhan'),1500);e.value=${JSON.stringify(v)};
      e.dispatchEvent(new Event('input',{bubbles:true}));e.dispatchEvent(new Event('change',{bubbles:true}))})()`),
    cuon: (sel) => ev(`(()=>{const e=document.querySelector(${JSON.stringify(sel)});if(e)e.scrollIntoView({block:'start',behavior:'smooth'})})()`),
    truoc: (kieu = 'thuong') => { try { cuaSo('truoc', String(tt.pid), kieu); } catch { /* vẫn chạy tiếp */ } },
    // đặt vị trí, cỡ cửa sổ trình duyệt (điểm ảnh CSS); không truyền gì = toàn vùng làm việc của màn hình
    khung: async (vt) => {
      const id = (await send('Browser.getWindowForTarget')).result?.windowId;
      if (!id) return;
      const [x, y, w, h] = await ev(`[screen.availLeft||0, screen.availTop||0, screen.availWidth, screen.availHeight]`);
      await send('Browser.setWindowBounds', { windowId: id, bounds: { windowState: 'normal' } });
      await send('Browser.setWindowBounds', { windowId: id, bounds: vt ? { top: y, height: h, ...vt } : { left: x, top: y, width: w, height: h } });
      await sleep(400);
    },
    dong: async () => { await Promise.race([send('Browser.close'), sleep(1500)]); try { tt.kill(); } catch { /* đã đóng */ } },
  };
  dangMo.push(b);
  return b;
}

// ---------------------------------------------------------------- dữ liệu giả lập (ngày sinh, CCCD, số điện thoại ngẫu nhiên mỗi lần chạy)
const ngauNhien = (a, b) => a + crypto.randomInt(b - a + 1);
const so = (n) => Array.from({ length: n }, () => crypto.randomInt(10)).join('');
const hai = (n) => String(n).padStart(2, '0');
function nguoi(ten, gt, cty) {
  const nam = ngauNhien(1972, 1999), thang = ngauNhien(1, 12), ngay = ngauNhien(1, 28);
  return { ten, gt, cty, ns: `${nam}-${hai(thang)}-${hai(ngay)}`, ns3: [hai(ngay), hai(thang), String(nam)],
    cccd: '001' + (gt === 'Nam' ? '0' : '1') + String(nam).slice(2) + so(6), sdt: '091' + so(7) };
}
const KHACH = { ...nguoi('Nguyễn Văn An', 'Nam', 'VINFAST'), cong_ty: 'Vinfast', ngay_cap: ['15', '08', '2021'],
  noi_cap: 'Cục Cảnh sát quản lý hành chính về trật tự xã hội', tinh_tim: 'ha noi', xa_tim: 'ba dinh', so_nha: 'Số 12 đường Mẫu',
  dan_toc_tim: 'kinh', nghe: 'Công nhân cơ khí', hien_tai: { tinh_tim: 'ho chi minh', xa_tim: 'an hoi tay', so_nha: 'Số 8, ngõ 15 đường Ví Dụ' },
  gia_dinh: ['Đái tháo đường', 'Tim mạch'], gia_dinh_khac: 'viêm khớp', co_benh: new Set([3, 7, 22]), benh_khac: 'viêm khớp' };
const NGUOI_KHAC = [nguoi('Trần Thị Bình', 'Nữ', 'VINFAST'), nguoi('Lê Văn Cường', 'Nam', 'VINFAST'), nguoi('Phạm Thị Dung', 'Nữ', 'VINCOM')];
// người công ty thêm cùng khách ở phần 1 (chưa khai báo; một số giả lập chưa dùng Zalo)
const NGUOI_MOI = [nguoi('Đỗ Văn Hùng', 'Nam', 'VINFAST'), { ...nguoi('Vũ Thị Giang', 'Nữ', 'VINFAST'), sdt: '0900' + so(6) }];
const vnNgay = (iso) => iso.split('-').reverse().join('/');
const NHOM = [[1, 6], [7, 12], [13, 17], [18, 22]];
const banKhai = (p, i) => ({
  dong_y: true, cong_ty_ma: p.cty,
  ca_nhan: { ho_ten: p.ten, gioi_tinh: p.gt, ngay_sinh: p.ns, so_dien_thoai: p.sdt },
  giay_to: { cccd: p.cccd, ngay_cap: '2022-01-10', noi_cap: 'Bộ Công an',
    thuong_tru: { tinh: 'Thành phố Hà Nội', phuong_xa: 'Phường Ba Đình', so_nha_duong: `Số ${10 + i} phố Thử` } },
  bo_sung: { dan_toc: 'Kinh', nghe_nghiep: 'Nhân viên văn phòng', noi_o_giong_thuong_tru: true },
  gia_dinh: { khong: true }, ban_than: { tra_loi: Object.fromEntries(Array.from({ length: 22 }, (_, k) => [String(k + 1), 'khong'])) },
});

// ---------------------------------------------------------------- màn mở đầu / chuyển phần (cửa sổ chính)
let GOC = '';                                         // địa chỉ server demo (để màn tiêu đề lấy logo)
const NEN_TRANG = `body{margin:0;height:100vh;background:#fff;color:#16302E;font-family:'Segoe UI',system-ui,sans-serif}
  .logo{height:64px;width:auto}.s{font-size:20px;color:#0B7A73;font-weight:700;letter-spacing:1.5px}`;
async function manTieuDe(b, so_, tieu, dong) {
  ghiMoc('tieu_de', so_, [tieu, ...dong].join(' · '));
  const html = `<!doctype html><meta charset="utf-8"><title>Demo</title><style>${NEN_TRANG}
    body{display:grid;place-items:center}.k{text-align:center;max-width:900px;padding:24px}
    h1{font-size:46px;margin:12px 0 22px;color:#075E58}ul{list-style:none;padding:0;margin:0;font-size:22px;line-height:1.8;color:#3D5654}</style>
    <div class="k"><img class="logo" src="${GOC}/logo-vinmec.png" alt=""><div class="s">${so_}</div><h1>${tieu}</h1><ul>${dong.map((x) => `<li>${x}</li>`).join('')}</ul></div>`;
  await b.mo('data:text/html;charset=utf-8,' + encodeURIComponent(html));
  b.truoc();
  await nghi(3500);
}

// Màn mở đầu: sơ đồ luồng các bước (mỗi khối: ai làm, nghiệp vụ ngắn gọn); chỉ hiện các phần đang chạy (--phan)
const KHOI = {
  1: ['Công ty', 'Lên danh sách khám', 'Dán danh sách nhân viên từ Excel; mỗi người một mã khám, gửi qua Zalo'],
  2: ['Nhân viên', 'Khai báo trên điện thoại', 'Mở tin Zalo, kiểm tra thông tin điền sẵn, khai tiền sử; nhận mã vạch'],
  3: ['Công ty', 'Xác nhận danh sách', 'Chọn người đi khám và gói khám; bệnh viện thấy gói ngay'],
  4: ['Bệnh viện', 'Tiếp nhận, đưa vào OH', 'Kiểm tra, sửa thông tin; RPA tự tạo hồ sơ trên OH; in phiếu khám'],
  5: ['Khách hàng', 'Tự in phiếu tại quầy', 'Quét mã vạch ở kiosk, xem lại thông tin, tự in phiếu khám'],
};
const MUC_TIEU = ['Chuẩn hóa danh sách khám đầu vào', 'Tự động hóa quy trình nhập liệu cho nhân viên',
  'Tự động hóa việc ghi nhận thông tin trên phiếu khám cho bệnh nhân'];
async function manSoDo(b, cac) {
  ghiMoc('tieu_de', 'DEMO', 'Đăng ký khám sức khỏe định kỳ · ' + cac.map((n) => `${n} · ${KHOI[n][1]}`).join(' · '));
  const khoi = cac.map((n, i) => `${i ? '<div class="mui" aria-hidden="true">➜</div>' : ''}<div class="khoi"><div class="so">${n}</div>
    <div class="ai">${KHOI[n][0]}</div><h2>${KHOI[n][1]}</h2><p>${KHOI[n][2]}</p></div>`).join('');
  const html = `<!doctype html><meta charset="utf-8"><title>Demo</title><style>${NEN_TRANG}
    body{display:grid;place-items:center}.k{text-align:center;width:min(96vw,1460px);padding:16px}
    h1{font-size:40px;margin:8px 0 30px;color:#075E58}
    .luong{display:flex;align-items:stretch;justify-content:center;gap:10px}
    .khoi{flex:1 1 0;max-width:250px;border:2px solid #0B7A73;border-radius:16px;padding:20px 16px 18px;background:#F3FAF9;text-align:left;box-shadow:0 6px 18px rgba(7,94,88,.08)}
    .so{width:40px;height:40px;border-radius:50%;background:#0B7A73;color:#fff;display:grid;place-items:center;font-weight:700;font-size:20px}
    .ai{margin-top:12px;font-size:14px;font-weight:700;letter-spacing:1px;text-transform:uppercase;color:#B4570D}
    .khoi h2{font-size:22px;line-height:1.25;margin:4px 0 10px;color:#075E58}
    .khoi p{font-size:16.5px;line-height:1.5;margin:0;color:#3D5654}
    .mui{align-self:center;font-size:34px;color:#E8590C;flex:none}
    .muc-tieu{margin:30px auto 0;display:inline-block;text-align:left}
    .muc-tieu h3{margin:0 0 10px;font-size:16px;letter-spacing:1.5px;color:#0B7A73;text-transform:uppercase}
    .muc-tieu ol{margin:0;padding:0;list-style:none;counter-reset:m}
    .muc-tieu li{counter-increment:m;display:flex;align-items:center;gap:12px;font-size:21px;line-height:1.35;color:#16302E;padding:5px 0}
    .muc-tieu li::before{content:counter(m);flex:none;width:30px;height:30px;border-radius:8px;background:#FFF1E7;color:#B4570D;font-weight:700;font-size:17px;display:grid;place-items:center;border:1.5px solid #F2B98E}</style>
    <div class="k"><img class="logo" src="${GOC}/logo-vinmec.png" alt=""><div class="s">DEMO</div><h1>Đăng ký khám sức khỏe định kỳ</h1>
    <div class="luong">${khoi}</div>
    <div class="muc-tieu"><h3>Mục tiêu</h3><ol>${MUC_TIEU.map((x) => `<li>${x}</li>`).join('')}</ol></div></div>`;
  await b.mo('data:text/html;charset=utf-8,' + encodeURIComponent(html));
  b.truoc();
  await nghi(9000);                                   // sơ đồ + mục tiêu nhiều chữ: để lâu hơn màn tiêu đề thường
}

// ---------------------------------------------------------------- 1. khách hàng khai báo (cửa sổ cỡ điện thoại)
// Cửa sổ chính làm nền: bên trái là chú thích việc đang làm, bên phải là các bước; điện thoại nằm giữa (x 510–1026).
const BUOC_KHACH = ['Nhận tin Zalo, bấm “Khai báo ngay”', 'Kiểm tra thông tin điền sẵn', 'Giấy tờ và địa chỉ thường trú', 'Thông tin bổ sung', 'Tiền sử gia đình',
  'Tiền sử bản thân (22 câu)', 'Xem lại', 'Đồng ý và gửi', 'Nhận mã vạch'];
async function manNenKhach(b) {
  const html = `<!doctype html><meta charset="utf-8"><title>Demo</title><style>${NEN_TRANG}
    .trai{position:fixed;left:0;top:0;width:500px;height:100vh;box-sizing:border-box;padding:56px 40px}
    .phai{position:fixed;left:1040px;right:0;top:0;height:100vh;box-sizing:border-box;padding:120px 36px 40px}
    h1{font-size:30px;line-height:1.3;margin:10px 0 34px;color:#075E58}
    #buoc{font-size:18px;font-weight:700;color:#0B7A73;margin:0 0 10px;min-height:24px}
    #chu{font-size:27px;line-height:1.45;font-weight:600;margin:0;transition:opacity .25s}
    ol{list-style:none;padding:0;margin:0;counter-reset:b}li{counter-increment:b;display:flex;align-items:center;gap:14px;font-size:19px;color:#8AA19E;padding:9px 0}
    li::before{content:counter(b);flex:none;width:34px;height:34px;border-radius:50%;display:grid;place-items:center;border:2px solid #C9D8D5;font-weight:700}
    li.xong{color:#3D5654}li.xong::before{content:'✓';background:#E3F2EF;border-color:#0B7A73;color:#0B7A73}
    li.dang{color:#075E58;font-weight:700}li.dang::before{background:#0B7A73;border-color:#0B7A73;color:#fff}
    .phai h2{font-size:16px;color:#0B7A73;letter-spacing:1px;margin:0 0 14px}</style>
    <div class="trai"><img class="logo" src="${GOC}/logo-vinmec.png" alt=""><div class="s">PHẦN 2</div><h1>Nhân viên khai báo<br>trên điện thoại</h1>
      <p id="buoc"></p><p id="chu"></p></div>
    <div class="phai"><h2>CÁC BƯỚC</h2><ol>${BUOC_KHACH.map((x) => `<li>${x}</li>`).join('')}</ol></div>`;
  await b.mo('data:text/html;charset=utf-8,' + encodeURIComponent(html));
  let hienTai = 0;
  return async (chu, buoc) => {
    ghiMoc('chu_thich', '2 · Nhân viên khai báo', chu);
    const m = /^Bước (\d)\/6/.exec(chu);
    hienTai = buoc || (m ? Number(m[1]) + 1 : hienTai) || 1;        // bước 1 của mẫu khai báo = mục 2 trong danh sách
    await b.ev(`(()=>{const c=document.getElementById('chu');c.style.opacity=0;setTimeout(()=>{c.textContent=${JSON.stringify(chu.replace(/^Bước \d\/6 · /, ''))};c.style.opacity=1},200);
      document.getElementById('buoc').textContent=${JSON.stringify(hienTai >= 2 && hienTai <= 7 ? `Bước ${hienTai - 1}/6` : '')};
      document.querySelectorAll('li').forEach((l,i)=>{l.className=i+1<${hienTai}?'xong':i+1===${hienTai}?'dang':''})})()`);
  };
}

async function khachKhaiBao(k, goc, noiK, anhTep) {
  await k.mo(goc + '/zalo?sdt=' + KHACH.sdt);                     // điện thoại của nhân viên: tin Zalo (giả lập) có đường dẫn riêng
  await k.ev(`localStorage.clear();0`); await k.mo(goc + '/zalo?sdt=' + KHACH.sdt);
  const prog = () => k.ev(`document.querySelector('.prog-row b')?.textContent||''`);
  const tiep = async (mongDoi) => {
    await k.bamChu('button', 'Tiếp tục'); await nghi(500);
    if ((await prog()) !== mongDoi) throw new Error(`App không sang ${mongDoi} (đang ở ${await prog()})`);
  };
  const chon = async (moSel, timChu, dung) => {
    await k.bam(moSel); await nghi(400);
    if (timChu) await k.go('.dlg .search input', timChu);
    const id = 'demo-' + crypto.randomBytes(3).toString('hex');
    await k.ev(`(()=>{const o=[...document.querySelectorAll('.dlg .opt')];const e=${dung ? `o.find(x=>x.textContent.trim()===${JSON.stringify(dung)})` : 'o[0]'};if(!e)throw new Error('Không thấy lựa chọn');e.dataset.demo=${JSON.stringify(id)}})()`);
    await k.bam(`[data-demo="${id}"]`); await nghi(300);
  };
  const ngay = async (p, [d, m, y]) => { await k.go(`[data-k="${p}.d"]`, d); await k.go(`[data-k="${p}.m"]`, m); await k.go(`[data-k="${p}.y"]`, y); };

  await doi(() => k.ev(`!!document.querySelector('.the a')`), 'tin Zalo');
  await noiK('Nhân viên nhận tin Zalo của bệnh viện: mã khám riêng và nút “Khai báo ngay”', 1); await nghi(2500);
  await k.bam('.the a');
  await doi(() => k.ev(`!!document.getElementById('dien-san')`), 'mẫu khai báo điền sẵn');
  await noiK('Bước 1/6 · Họ tên, giới tính, ngày sinh, số điện thoại, công ty đã được điền sẵn từ danh sách của công ty: kiểm tra, đúng thì bấm Tiếp tục'); await nghi(1200);
  await k.chi('#dien-san', 2); await k.chi('[data-k="ho_ten"]', 1.5); await k.chi('[data-k="cong_ty"]', 1.5);
  await nghi(600); await tiep('Bước 2/6');

  await noiK('Bước 2/6 · Giấy tờ và địa chỉ thường trú');
  await k.go('[data-k="cccd"]', KHACH.cccd);
  await ngay('nc', KHACH.ngay_cap);
  await k.bam(`[data-k="noi_cap=${KHACH.noi_cap}"]`);
  await noiK('Chọn tỉnh, phường/xã mới (gõ không dấu để tìm nhanh)');
  await chon('[data-k="tt.tinh"]', KHACH.tinh_tim); await chon('[data-k="tt.xa"]', KHACH.xa_tim);
  await k.go('[data-k="tt.so"]', KHACH.so_nha);
  await nghi(800); await tiep('Bước 3/6');

  await noiK('Bước 3/6 · Thông tin bổ sung: dân tộc, nghề nghiệp, nơi ở hiện tại');
  await chon('[data-k="dan_toc"]', KHACH.dan_toc_tim);
  await k.go('[data-k="nghe"]', KHACH.nghe);
  await k.bam('[data-k="giong:Không"]'); await nghi(300);
  await chon('[data-k="nh.tinh"]', KHACH.hien_tai.tinh_tim); await chon('[data-k="nh.xa"]', KHACH.hien_tai.xa_tim);
  await k.go('[data-k="nh.so"]', KHACH.hien_tai.so_nha);
  await nghi(800); await tiep('Bước 4/6');

  await noiK('Bước 4/6 · Tiền sử gia đình: tích từng bệnh');
  for (const x of KHACH.gia_dinh) await k.bam(`[data-k="gd:${x}"]`);
  await k.bam('[data-k="gd:khac"]'); await nghi(250);
  await k.go('[data-k="gd.khac"]', KHACH.gia_dinh_khac);
  await nghi(800); await tiep('Bước 5/6');

  for (let g = 0; g < NHOM.length; g++) {
    await noiK(`Bước 5/6 · Tiền sử bản thân, phần ${g + 1}/4 (câu ${NHOM[g][0]}–${NHOM[g][1]}): chọn Có / Không`);
    for (let n = NHOM[g][0]; n <= NHOM[g][1]; n++) await k.bam(`[data-k="q${n}:${KHACH.co_benh.has(n) ? 'co' : 'khong'}"]`, { cho: 200 });
    if (g === NHOM.length - 1) await k.go('[data-k="benh_khac"]', KHACH.benh_khac);
    await nghi(600); await tiep(g === NHOM.length - 1 ? 'Bước 6/6' : 'Bước 5/6');
  }

  await noiK('Bước 6/6 · Xem lại toàn bộ thông tin trước khi gửi');
  await k.ev(`window.scrollTo({top:0});0`); await nghi(1200);
  await k.ev(`window.scrollTo({top:document.documentElement.scrollHeight,behavior:'smooth'});0`); await nghi(3000);
  await k.bamChu('button', 'Gửi thông tin'); await nghi(600);
  await noiK('Đồng ý cho phép sử dụng thông tin rồi gửi', 8);
  await k.bam('.dlg [data-k="dong_y"]');
  await k.bamChu('.dlg button', 'Đồng ý và gửi');
  await doi(() => k.ev(`!!document.querySelector('.mavach svg')`), 'màn hình gửi thành công');
  const ma = (await k.ev(`document.querySelector('.mavach svg').getAttribute('aria-label')`)).replace('Mã vạch ', '');
  await noiK(`Gửi thành công · mã vạch của mã đăng ký ${ma}: đưa nhân viên bệnh viện hoặc quét ở quầy tự in phiếu`, 9);
  await nghi(4500);
  // chụp màn hình điện thoại (có mã vạch) để phần 4 làm hình "camera" quét
  const tl = await k.ev('devicePixelRatio');
  const r = await k.ev(`(()=>{const e=document.querySelector('.mavach svg');const b=e.getBoundingClientRect();return [b.x,b.y,b.width,b.height]})()`);
  const shot = await k.send('Page.captureScreenshot', { format: 'png' });
  fs.writeFileSync(anhTep, Buffer.from(shot.result.data, 'base64'));
  return { ma, anh: { tep: anhTep, vung: r.map((v) => (v * tl).toFixed(1)).join(',') } };
}

async function dangNhap(m, goc, T, ten, matKhau) {
  await m.mo(goc + '/quan-ly');
  await doi(() => m.ev(`!!document.getElementById('tendn')`), 'màn đăng nhập');
  await m.noi(T, 'Đăng nhập bằng tài khoản được cấp'); await nghi(1200);
  await m.go('#tendn', ten); await m.go('#matkhau', matKhau);
  await m.bam('form button[type=submit]');
}

// ---------------------------------------------------------------- 1. công ty thêm danh sách khám, gửi mã khám qua Zalo
async function congTyDanhSach(m, goc, matKhau) {
  const T = '1 · Công ty lên danh sách khám (Vinfast)';
  await dangNhap(m, goc, T, 'quanly.vinfast', matKhau);
  await doi(() => m.ev(`!!document.getElementById('b-them')`), 'trang công ty');
  await m.noi(T, 'Danh sách khám hiện có: ai đã đăng ký, ai chưa');
  await m.chi('main table', 3);
  await m.noi(T, 'Bấm “Thêm danh sách”: bảng nhập giống Excel (họ tên, ngày sinh, giới tính, số điện thoại)');
  await m.bam('#b-them'); await nghi(2000);
  const ds = [KHACH, ...NGUOI_MOI];
  const bang = 'STT\tHọ và tên\tPhòng ban\tNgày sinh\tGiới tính\tSố điện thoại\n'
    + ds.map((p, i) => [i + 1, p.ten, 'Sản xuất', vnNgay(p.ns), p.gt, p.sdt.replace(/^0/, '')].join('\t')).join('\n');   // Excel làm mất số 0 đầu
  await m.noi(T, 'Copy danh sách từ file Excel của công ty rồi dán (Ctrl+V): các cột tự xếp đúng chỗ, cột thừa bị bỏ qua, số 0 đầu tự thêm');
  await m.bam('#g-0-0');
  await m.ev(`(()=>{const e=document.getElementById('g-0-0');const dt=new DataTransfer();dt.setData('text/plain',${JSON.stringify(bang)});
    e.dispatchEvent(new ClipboardEvent('paste',{clipboardData:dt,bubbles:true,cancelable:true}));return 0})()`);
  await nghi(1500); await m.chi('.ds-t tbody', 3.5);
  await m.noi(T, 'Lưu: mỗi người được cấp một mã khám riêng và nhận ngay tin Zalo mời khai báo (mô phỏng: chưa kết nối Zalo OA)');
  await m.chi('.chon-zalo', 2.5);
  await m.bam('#ds-luu');
  await doi(() => m.ev(`!document.querySelector('.dlg') && document.querySelectorAll('table.ct tbody tr').length >= 5 && document.querySelectorAll('.zalo-ok').length > 0`), 'lưu danh sách và gửi Zalo');   // lưu xong: hộp đóng, bảng có thêm người, đã gửi Zalo
  await nghi(1000); await m.chi('table.ct td.mk', 3);
  await m.noi(T, 'Cột Zalo: đã gửi / lỗi gửi (số chưa dùng Zalo); người chưa đăng ký có nút “Gửi lại” để gửi lại hoặc nhắc');
  await m.chi('table.ct', 4);
  await m.bam('#b-out'); await nghi(1200);
}

// ---------------------------------------------------------------- 3. công ty xác nhận danh sách, lên gói khám
async function quanLyCongTy(m, goc, matKhau, ma) {
  const T = '3 · Công ty xác nhận danh sách khám (Vinfast)';
  await dangNhap(m, goc, T, 'quanly.vinfast', matKhau);
  await doi(() => m.ev(`document.querySelectorAll('table tbody tr').length > 0`), 'danh sách công ty');
  await m.noi(T, 'Nhân viên vừa khai báo đã chuyển sang “Đã đăng ký”; người chưa khai vẫn “Chưa đăng ký”');
  await m.chi('main table', 3.5);
  await m.noi(T, 'Lọc nhanh: người chưa đăng ký (để nhắc)');
  await m.bam('#nhom-chua'); await nghi(2200); await m.bam('#nhom-tat_ca'); await nghi(800);
  await m.noi(T, 'Tìm theo họ tên (gõ không cần dấu)');
  await m.go('#timkiem', 'nguyen van'); await nghi(2200);
  await m.go('#timkiem', ''); await nghi(600);
  await m.noi(T, 'Lọc theo khoảng ngày gửi');
  const homNay = await m.ev(`todayISO()`);
  await m.dat('#tungay', homNay); await nghi(700); await m.dat('#denngay', homNay); await nghi(1800);
  await m.noi(T, 'Bấm tên để xem chi tiết người đăng ký');
  await m.bam('#mo-' + ma); await nghi(3500);
  await m.bam('#b-close');
  // xác nhận danh sách khám + gói khám (bệnh viện chỉ thấy gói, đưa vào OH, in phiếu cho người đã xác nhận)
  await m.noi(T, 'Xác nhận danh sách khám: người mới khai báo đang “Chờ xác nhận”, bệnh viện chưa thấy gói khám');
  await m.chi('#nhom-cho', 2.5);
  await m.bam('#b-xac-nhan'); await nghi(2200);
  await m.noi(T, 'Chọn gói khám chung cho cả danh sách');
  await m.bam('#xn-goi-coban'); await nghi(1500);
  const capCao = await m.ev(`(S.rows.find((r) => r.ho_ten.startsWith('TRẦN')) || {}).id`);
  const loai = await m.ev(`(S.rows.find((r) => r.ho_ten.startsWith('LÊ')) || {}).id`);
  if (capCao) {
    await m.noi(T, 'Nâng gói tiêu chuẩn cho nhân viên cấp cao');
    await m.bam('#xn-g-' + capCao); await m.dat('#xn-g-' + capCao, 'tieuchuan'); await nghi(1800);
  }
  if (loai) {
    await m.noi(T, 'Bỏ tích người không thuộc danh sách khám → loại khỏi danh sách');
    await m.bam('#xn-chon-' + loai); await nghi(1800);
  }
  await m.chi('.xn-tom', 2.5);
  await m.noi(T, 'Bấm “Xác nhận”: bệnh viện thấy gói khám ngay');
  await m.bam('#xn-luu');
  await doi(() => m.ev(`!document.querySelector('.dlg')`), 'xác nhận danh sách');                  // xác nhận xong: hộp đóng
  await m.chi('table.ct', 3.5);
  await m.noi(T, 'Xuất Excel: mã khám, trạng thái đăng ký, gói khám, đường dẫn khai báo');
  await m.bam('#b-export'); await nghi(2500);
  await m.bam('#b-download');
  await doi(() => m.ev(`!document.querySelector('.dlg')`), 'tải file');                            // tải xong: hộp xuất đóng
  await nghi(2500);
  await m.noi(T, 'Bấm tên tài khoản để đăng xuất');
  await m.bam('#b-out'); await nghi(1500);
}

// Bỏ phần 3: công ty xác nhận cả danh sách Vinfast (gói cơ bản) qua API để phần 4, 5 chạy được
async function xacNhanApi(goc, matKhau) {
  const r = await fetch(goc + '/api/quan-ly/dang-nhap', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ ten_dang_nhap: 'quanly.vinfast', mat_khau: matKhau }) });
  const ck = (r.headers.get('set-cookie') || '').split(';')[0];
  const ds = await (await fetch(goc + '/api/quan-ly/danh-sach', { headers: { Cookie: ck } })).json();
  const x = await fetch(goc + '/api/quan-ly/xac-nhan', { method: 'POST', headers: { 'Content-Type': 'application/json', Cookie: ck },
    body: JSON.stringify({ muc: ds.ban_ghi.map((b) => ({ ma: b.id, trang_thai: 'xac_nhan', goi: 'coban' })) }) });
  if (!x.ok) throw new Error('Không xác nhận được danh sách mẫu: ' + JSON.stringify(await x.json()));
}

// ---------------------------------------------------------------- 3. bệnh viện
async function benhVien(m, goc, matKhau, ma, ohPid) {
  const T = '4 · Quản lý bệnh viện';
  await dangNhap(m, goc, T, 'benhvien.admin', matKhau);
  await doi(() => m.ev(`!!(typeof S!=='undefined'&&S.bv&&S.bv.data) && document.querySelectorAll('table.bv tbody tr').length > 0`), 'trang bệnh viện');
  await m.noi(T, 'Danh sách đăng ký khám trong ngày · gói khám do công ty xác nhận; người công ty chưa xác nhận chưa có gói, chưa in phiếu, chưa đưa vào OH');
  await m.chi('table.bv', 3.5);

  await m.noi(T, `Ô tìm mã: gõ (hoặc quét) mã ${ma} → danh sách lọc ngay`);
  await m.go('#bv-ma', ma); await nghi(2500);

  await m.noi(T, 'Bấm tên khách để xem và sửa thông tin cơ bản');
  await m.bam('#bv-sua-' + ma);
  await doi(() => m.ev(`!!document.getElementById('sua-nghe_nghiep')`), 'biểu mẫu sửa');
  await nghi(1500);
  await m.noi(T, 'Sửa nghề nghiệp và số nhà rồi Lưu thay đổi → bảng cập nhật ngay');
  await m.go('#sua-nghe_nghiep', 'Kỹ sư cơ khí');
  await m.go('[id="sua-thuong_tru.so_nha_duong"]', 'Số 21 đường Mẫu');
  await m.bam('#sua-luu');
  await doi(() => m.ev(`!!document.getElementById('bv-tb')`), 'lưu thay đổi');
  await nghi(3000);
  await m.go('#bv-ma', ''); await nghi(1000);

  await m.noi(T, 'Tạo danh sách: RPA đưa tất cả người đăng ký trong ngày vào OH (không cần mở RPA_OHDemo.exe)');
  await m.bam('#bv-tao'); await nghi(2500);
  // chia đôi màn hình: OH bên trái, trang quản lý bên phải (OH không thu nhỏ được dưới cỡ tối thiểu nên có thể rộng hơn một nửa)
  let mep = 768;
  try { mep = Number(cuaSo('trai', String(ohPid))) || 768; } catch { /* vẫn chạy */ }
  await m.khung({ left: mep, width: (await m.ev('screen.availWidth')) - mep });
  m.truoc();
  await m.noi(T, 'Bên trái: OH · Bên phải: trang quản lý. Bấm “Đưa vào OH”'); await nghi(2000);
  await m.bam('#oh-do');
  await doi(() => m.ev(`!!S.bv.oh && S.bv.oh.trang_thai==='dang_chay'`), 'RPA bắt đầu', 60);
  await m.cuon('#bv-oh');
  await m.noi(T, 'RPA điền từng người vào OH (trái) · bảng 1 cập nhật: đã hoàn thành bao nhiêu / bao nhiêu, lỗi bao nhiêu (phải)');
  await doi(() => m.ev(`!!S.bv.oh && !['dang_noi','dang_chay'].includes(S.bv.oh.trang_thai)`), 'RPA chạy xong', 900);
  await m.noi(T, 'Hoàn tất: mỗi người một trạng thái và PID do OH cấp');
  await nghi(5000);                                                                  // nhìn cả hai bên lúc xong
  await m.khung();                                                                   // trang quản lý trở lại toàn màn hình
  try { cuaSo('truoc', String(ohPid), 'thu'); } catch { /* vẫn chạy */ }
  m.truoc();
  await m.noi(T, 'Xong: mỗi người một trạng thái và PID do OH cấp');
  await m.cuon('#bv-oh'); await m.chi('.oh-t tbody', 4);
  const dong = await m.ev(`S.bv.oh.dong.find(d=>d.ma===${JSON.stringify(ma)})`);
  console.log('Kết quả OH:', (await m.ev(`S.bv.oh.dong.map(d=>d.ma+' '+d.loai+' '+(d.chi_tiet||''))`)).join(' | '));
  if (await m.ev(`!!document.getElementById('oh-tai-loi')`)) {
    await m.noi(T, 'Có người lỗi: mở Excel danh sách lỗi kèm mã lỗi (toàn màn hình) để xử lý tay');
    await m.bam('#oh-tai-loi');
    await doi(() => m.ev(`!S.bv.ohTaiLoi`), 'mở danh sách lỗi', 60);
    if (!co('--khong-mo-word') && !KIEM_THU) { await sleep(6000 * CHAM); m.truoc(); }   // Excel phóng to, xem rồi quay lại
    await nghi(1500);
  }

  await m.noi(T, `In phiếu khám cho ${ma} (đã có PID ${(/PID (\w+)/.exec(dong?.chi_tiet || '') || [])[1] || ''}) theo gói khám của công ty`);
  await m.bam('#bv-in-' + ma);
  await doi(() => m.ev(`!S.bv.inDang`), 'tạo phiếu', 120);
  if (!co('--khong-mo-word') && !KIEM_THU) { await sleep(6000 * CHAM); m.truoc(); }                 // phiếu mở bằng Word, xem rồi quay lại
  await nghi(1200);

  await m.noi(T, 'Tải Excel: chọn thư mục để lưu, mỗi công ty một file');
  await m.ev(`window.showDirectoryPicker=()=>navigator.storage.getDirectory();0`);       // demo: hộp chọn thư mục của Windows không tự động bấm được → lưu vào bộ nhớ riêng của trình duyệt
  await m.bam('#bv-xuat');
  await doi(() => m.ev(`!S.bv.xuatDang && !S.bv.xuatLoi && S.bv.data.ban_ghi.some((r) => r.da_xuat)`), 'lưu Excel');
  await nghi(2500);
  await m.noi(T, 'Bấm tên tài khoản để đăng xuất');
  await m.bam('#b-out'); await nghi(1500);
}

// ---------------------------------------------------------------- 4. khách tự in phiếu ở quầy (/user, camera giả lập)
async function quayKiosk(m, goc, ma, anh) {
  const T = '5 · Khách tự in phiếu tại quầy';
  const kiosk = (js) => m.ev(`(()=>{const d=document.getElementById('kiosk').contentWindow.document;return (${js})(d)})()`);
  await m.mo(goc + '/user');
  await doi(() => m.ev(`(()=>{try{return !!document.getElementById('kiosk').contentWindow.kiosk}catch{return false}})()`), 'trang /user');
  const url = await m.ev(`fetch('/api/mo-phong/trang-thai').then(r=>r.json()).then(d=>d.url_camera)`);
  if (!url) throw new Error('Server demo chưa mở cổng camera');
  await m.noi(T, 'Màn hình 1: máy quét (camera) · Màn hình 2: màn hình xác nhận thông tin cho khách');
  await m.chi('#khung1', 2.2); await m.chi('#khung2', 2.2);
  const cam = spawn(PYTHON, ['-B', '-I', path.join(HERE, 'demo_camera_gia.py'), url, ...(anh ? ['--anh', anh.tep, '--vung', anh.vung] : ['--ma', ma]),
    '--giay', '600', '--giu', String(Math.round(10 * CHAM))], { stdio: ['ignore', 'pipe', 'pipe'] });
  let ra = '';
  cam.stdout.on('data', (d) => { ra += d; }); cam.stderr.on('data', (d) => { ra += d; });
  try {
    await m.noi(T, 'Khách đưa mã vạch trên điện thoại vào máy quét');
    await doi(async () => { if (cam.exitCode != null) throw new Error('Camera giả lập dừng: ' + ra.trim()); return m.ev(`!document.getElementById('hinh').hidden`); }, 'hình từ camera', 30);
    await doi(() => kiosk(`(d)=>(d.getElementById('man').innerText||'').includes(${JSON.stringify(ma)})`), 'kiosk hiện thông tin khách', 40);
    await m.noi(T, `Máy quét đọc được mã ${ma} → màn hình hiện đầy đủ thông tin của khách để kiểm tra`); await nghi(5500);
    await m.noi(T, 'Khách kiểm tra thông tin và bấm “Thông tin chính xác và in phiếu”'); await nghi(1500);
    await m.ev(`(()=>{const f=document.getElementById('kiosk'),e=f.contentWindow.document.getElementById('k-in'),r=e.getBoundingClientRect(),q=f.getBoundingClientRect(),s=q.width/1920;
      const v=document.createElement('div');v.className='demo-vong';v.style.left=(q.left+(r.left+r.width/2)*s)+'px';v.style.top=(q.top+(r.top+r.height/2)*s)+'px';
      document.documentElement.appendChild(v);setTimeout(()=>v.remove(),900)})()`);
    await nghi(500);
    await kiosk(`(d)=>{d.getElementById('k-in').click();return 0}`);
    await m.noi(T, 'Đang in phiếu khám…');
    await doi(() => m.ev(`!document.getElementById('phieu').hidden`), 'phiếu in ra', 120);
    await m.noi(T, 'Máy in ra tờ phiếu khám: trang 1, danh mục các phòng khám theo gói của công ty'); await nghi(7000);
    await m.bam('#dong');
    await m.noi(T, 'Kiosk báo đã in, rồi tự quay về màn chờ cho khách tiếp theo'); await nghi(5000);
  } finally {
    cam.kill();
  }
}

// ---------------------------------------------------------------- dữ liệu nền qua API (danh sách, khai báo bằng mã khám)
async function dangNhapApi(goc, ten, mk) {
  const r = await fetch(goc + '/api/quan-ly/dang-nhap', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ ten_dang_nhap: ten, mat_khau: mk }) });
  if (!r.ok) throw new Error('Không đăng nhập được ' + ten);
  return (r.headers.get('set-cookie') || '').split(';')[0];
}
async function goiApi(goc, ck, duong, body) {
  const r = await fetch(goc + '/api/quan-ly/' + duong, body ? { method: 'POST', headers: { 'Content-Type': 'application/json', Cookie: ck }, body: JSON.stringify(body) } : { headers: { Cookie: ck } });
  const j = await r.json();
  if (!r.ok) throw new Error(`API ${duong}: ${JSON.stringify(j)}`);
  return j;
}
const nguoiDs = (p) => ({ ho_ten: p.ten, ngay_sinh: p.ns, gioi_tinh: p.gt, sdt: p.sdt });
async function themVaKhai(goc, ck, ds, khai) {                  // thêm vào danh sách; người trong `khai` tự khai báo bằng mã khám
  await goiApi(goc, ck, 'danh-sach-kham', { nguoi: ds.map(nguoiDs) });
  const l = (await goiApi(goc, ck, 'danh-sach')).danh_sach;
  for (const [i, p] of khai.entries()) {
    const x = l.find((y) => y.sdt === p.sdt);
    const r = await fetch(goc + '/api/khai-bao', { method: 'POST', headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ ...banKhai(p, i), ma_kham: x.duong_dan.split('?m=')[1] }) });
    if (!r.ok) throw new Error('Không tạo được dữ liệu mẫu: ' + JSON.stringify(await r.json()));
  }
  return l;
}

// ---------------------------------------------------------------- chạy
const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'ksk-demo-'));
let server, ohPid, code = 0;
try {
  const cong = await freePort();
  const goc = `http://127.0.0.1:${cong}`;
  GOC = goc;
  const mkBv = crypto.randomBytes(9).toString('base64url'), mkCty = crypto.randomBytes(9).toString('base64url'), mkVc = crypto.randomBytes(9).toString('base64url');
  const taiKhoan = path.join(tmp, 'tai_khoan.json');
  execFileSync(PYTHON, ['-I', '-c', 'import importlib.util,sys;from pathlib import Path\n'
    + 's=importlib.util.spec_from_file_location("sv",sys.argv[1]);sv=importlib.util.module_from_spec(s);s.loader.exec_module(sv)\n'
    + 'sv.TAI_KHOAN_FILE=Path(sys.argv[2]);a,b,c=sys.stdin.read().split()\n'
    + 'sv.dat_tai_khoan("benhvien.admin",None,a,vai_tro="benh_vien");sv.dat_tai_khoan("quanly.vinfast","VINFAST",b);sv.dat_tai_khoan("quanly.vincom","VINCOM",c)',
    path.join(APP, 'server.py'), taiKhoan], { input: `${mkBv} ${mkCty} ${mkVc}` });
  if (PHAN.has(4)) {
    console.log('Mở cửa sổ OHDemo riêng cho demo…');
    ohPid = (KIEM_THU ? execFileSync(PYTHON, ['-B', '-I', path.join(HERE, 'oh_chup.py'), 'mo'], { encoding: 'utf8' }) : cuaSo('mo-oh')).trim().split(/\s+/).pop();
    cuaSo('truoc', ohPid, 'thu');
  }
  server = spawn(PYTHON, ['-B', '-I', path.join(APP, 'server.py'), '--port', String(cong), '--db', path.join(tmp, 'khai_bao_demo.json'), '--tai-khoan', taiKhoan,
    '--web-bung', path.join(tmp, 'web bung'), ...(co('--khong-mo-word') || KIEM_THU ? ['--khong-mo-word'] : []),
    ...(PHAN.has(5) ? ['--dien-thoai', '--cong-https', String(await freePort()), '--host-dien-thoai', '127.0.0.1'] : [])],   // cổng camera chỉ nghe trên máy này
  { stdio: 'ignore', env: { ...process.env, RPA_OH_PID: ohPid || '', RPA_RUNTIME: path.join(tmp, 'rpa'), PYTHONDONTWRITEBYTECODE: '1' } });
  await doi(async () => { try { return (await fetch(goc + '/api/cau-hinh')).ok; } catch { return false; } }, 'server khởi động');
  // dữ liệu nền: Vinfast đã có 2 người trong danh sách và đã khai báo; Vincom 1 người (công ty Vincom chưa xác nhận)
  const ckVf = await dangNhapApi(goc, 'quanly.vinfast', mkCty);
  await themVaKhai(goc, ckVf, NGUOI_KHAC.slice(0, 2), NGUOI_KHAC.slice(0, 2));
  await themVaKhai(goc, await dangNhapApi(goc, 'quanly.vincom', mkVc), NGUOI_KHAC.slice(2), NGUOI_KHAC.slice(2));

  const chinh = await moTrinhDuyet('chinh', tmp);                      // cửa sổ chính toàn màn hình
  await chinh.send('Browser.setDownloadBehavior', { behavior: 'allow', downloadPath: path.join(tmp, 'tai-ve') });
  if (co('--quay') && !KIEM_THU) {
    await chinh.mo('data:text/html;charset=utf-8,' + encodeURIComponent('<!doctype html><title>Demo</title><body style="margin:0;background:#fff">'));
    chinh.truoc(); await sleep(800);
    quay = await batDauQuay();
    T0 = Date.now();                                                           // mốc 0 của video
    await sleep(800);
  }
  await manSoDo(chinh, [...PHAN].sort());                                       // màn mở đầu: sơ đồ luồng các bước
  let ma, anh = null;
  if (PHAN.has(1)) {
    await choBam('1 · Công ty lên danh sách khám');
    await manTieuDe(chinh, 'PHẦN 1', 'Công ty lên danh sách khám', ['Dán danh sách nhân viên từ Excel, mỗi người một mã khám', 'Gửi mã khám qua Zalo (mô phỏng)']);
    await congTyDanhSach(chinh, goc, mkCty);
  } else {                                                                      // bỏ phần 1: thêm khách vào danh sách + "gửi Zalo" qua API
    const l = await themVaKhai(goc, ckVf, [KHACH, ...NGUOI_MOI], []);
    await goiApi(goc, ckVf, 'zalo/gui', { ids: l.filter((x) => !x.ma_dk).map((x) => x.id) });
  }
  if (PHAN.has(2)) {
    await choBam('2 · Nhân viên khai báo');
    await manTieuDe(chinh, 'PHẦN 2', 'Nhân viên khai báo', ['Mở tin Zalo, bấm “Khai báo ngay”', 'Thông tin cơ bản đã điền sẵn, chỉ cần kiểm tra', '6 bước, khoảng 3 phút']);
    const noiK = await manNenKhach(chinh);                                      // chú thích nằm hai bên, ngoài vùng điện thoại
    const k = await moTrinhDuyet('khach', tmp, { x: 510, y: 0, w: 516, h: 824 });   // hẹp như điện thoại (Edge không cho hẹp hơn 516), giữa màn hình
    k.truoc();
    ({ ma, anh } = await khachKhaiBao(k, goc, noiK, path.join(tmp, 'dien-thoai-khach.png')));
    await k.dong();
  } else {                                                                      // bỏ phần 2: khách khai báo bằng mã khám qua API
    const x = (await goiApi(goc, ckVf, 'danh-sach')).danh_sach.find((y) => y.sdt === KHACH.sdt);
    const r = await fetch(goc + '/api/khai-bao', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ ...banKhai(KHACH, 9), ma_kham: x.duong_dan.split('?m=')[1] }) });
    ma = (await r.json()).ma;
    if (!ma) throw new Error('Không tạo được khách mẫu');
  }
  if (PHAN.has(3)) {
    await choBam('3 · Công ty xác nhận danh sách');
    await manTieuDe(chinh, 'PHẦN 3', 'Công ty xác nhận danh sách khám', ['Xem ai đã đăng ký, ai chưa', 'Xác nhận danh sách và lên gói khám', 'Xuất Excel']);
    await quanLyCongTy(chinh, goc, mkCty, ma);
  } else {
    await xacNhanApi(goc, mkCty);
  }
  if (PHAN.has(4)) {
    await choBam('4 · Bệnh viện');
    await manTieuDe(chinh, 'PHẦN 4', 'Quản lý bệnh viện', ['Tìm mã, sửa thông tin khách', 'Tạo danh sách: RPA đưa vào OH', 'In phiếu khám, tải Excel']);
    await benhVien(chinh, goc, mkBv, ma, ohPid);
  }
  if (PHAN.has(5) && !PHAN.has(4)) {                                           // bỏ phần 4: kiosk chỉ cho khách đã vào OH → ghi sẵn vào nhật ký OH (CSDL của server demo)
    const dong = { thoi_gian: new Date(Date.now() + 1000).toISOString().replace('Z', '+00:00'),
      tai_khoan: 'demo', lan_id: 'demo', ma, ket_qua: 'tao', pid: 'DEMO' + ma.replace(/\D/g, '').padStart(4, '0') };
    execFileSync(PYTHON, ['-B', '-I', '-c', 'import importlib.util,json,sys;from pathlib import Path\n'
      + 's=importlib.util.spec_from_file_location("sv",sys.argv[1]);sv=importlib.util.module_from_spec(s);s.loader.exec_module(sv)\n'
      + 'sv.DB_FILE=Path(sys.argv[2]);sv.ghi_nhat_ky("oh",json.loads(sys.argv[3]))',
    path.join(APP, 'server.py'), path.join(tmp, 'khai_bao_demo.json'), JSON.stringify(dong)]);
  }
  if (PHAN.has(5)) {
    await choBam('5 · Khách tự in phiếu tại quầy');
    await manTieuDe(chinh, 'PHẦN 5', 'Khách tự in phiếu tại quầy', ['Máy quét đọc mã vạch trên điện thoại của khách', 'Khách xem lại thông tin, tự in phiếu khám']);
    await quayKiosk(chinh, goc, ma, anh);
  }

  await manTieuDe(chinh, 'HOÀN TẤT', 'Cảm ơn đã theo dõi', ['Dữ liệu trong demo là dữ liệu giả lập']);
  ghiMoc('ket_thuc', '', '');
  await dungQuay();
  const loiJs = dangMo.flatMap((b) => b.loi);
  if (loiJs.length) { console.log('Cảnh báo — trình duyệt báo lỗi JS:', loiJs); code = 1; }
  console.log(`\nXong demo (khách ${ma}).`);
} catch (e) {
  console.error('\nLỖI:', e.message, e.stderr ? '\n' + e.stderr : '');
  code = 1;
} finally {
  try { await dungQuay(); } catch (e) { console.error('Không dừng được OBS:', e.message); }
  for (const b of dangMo) { try { await b.dong(); } catch { /* đã đóng */ } }
  if (server) server.kill();
  if (ohPid && !co('--giu-oh')) { try { cuaSo('dong', ohPid); } catch { /* đã đóng */ } }
  await sleep(1500);
  try { fs.rmSync(tmp, { recursive: true, force: true, maxRetries: 5, retryDelay: 400 }); } catch { console.log('Chưa xóa được thư mục tạm:', tmp); }
  process.exit(code);
}
