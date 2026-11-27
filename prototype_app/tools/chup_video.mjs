// Tự chạy TOÀN BỘ luồng app và chụp từng bước (trước khi điền và sau khi điền/thao tác) để ghép thành video.
//
// Chạy (từ thư mục prototype_app; cần Node 22+, Microsoft Edge/Chrome, Microsoft Word, và Python có
// python-docx, openpyxl, cryptography, zxing-cpp, Pillow, PyMuPDF, pywinauto, pywin32):
//   node tools/chup_video.mjs                       -> ảnh vào screen-app/screen-video/
//   node tools/chup_video.mjs --out D:\anh          -> thư mục khác
// Đặt biến môi trường PYTHON=<đường dẫn python.exe> nếu "python" mặc định thiếu thư viện.
//
// Ảnh đặt tên NNN_<phần>_<bước>.png theo đúng thứ tự xem; mọi ảnh cùng cỡ 1440x900 (ảnh điện thoại, phiếu Word, OH được
// đặt giữa nền) để ghép video. mo_ta.txt liệt kê từng ảnh kèm mô tả; vung.json ghi vị trí các vùng cần khoanh trên từng ảnh
// (tools/dung_video.py dùng để dựng video).
// Dữ liệu GIẢ LẬP trên server tạm (không đọc/ghi data/khai_bao.json); OHDemo là một cửa sổ riêng mở ngoài màn hình;
// cổng điện thoại chỉ nghe 127.0.0.1. Các ảnh NNN_*.png cũ trong thư mục đích bị thay bằng bộ mới.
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
const OUT = path.resolve(arg('--out', path.join(APP, 'screen-app', 'screen-video')));
const PYTHON = process.env.PYTHON || 'python';
const W = 1440, H = 900;
const BROWSER = [process.env.BROWSER,
  'C:/Program Files (x86)/Microsoft/Edge/Application/msedge.exe', 'C:/Program Files/Microsoft/Edge/Application/msedge.exe',
  'C:/Program Files/Google/Chrome/Application/chrome.exe', 'C:/Program Files (x86)/Google/Chrome/Application/chrome.exe']
  .find((p) => p && fs.existsSync(p));
if (!BROWSER) { console.error('Không tìm thấy Edge/Chrome. Đặt biến môi trường BROWSER=<đường dẫn>.'); process.exit(2); }
try {
  execFileSync(PYTHON, ['-I', '-c', 'import docx, openpyxl, cryptography, zxingcpp, PIL, fitz, pywinauto, win32ui, win32com.client'], { stdio: 'pipe' });
} catch (e) {
  console.error(`Python "${PYTHON}" thiếu thư viện (đặt biến môi trường PYTHON):\n${String(e.stderr || e.message).trim().split('\n').pop()}`);
  process.exit(2);
}

const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
const freePort = () => new Promise((res) => { const s = net.createServer().listen(0, '127.0.0.1', () => { const p = s.address().port; s.close(() => res(p)); }); });
async function doi(dieuKien, moTa, lan = 300) {
  for (let i = 0; i < lan; i++) { if (await dieuKien()) return; await sleep(150); }
  throw new Error('Chờ quá lâu: ' + moTa);
}
const py = (...a) => execFileSync(PYTHON, ['-B', '-I', ...a], { encoding: 'utf8', timeout: 180000, stdio: ['pipe', 'pipe', 'pipe'] }).trim();

// ---------------------------------------------------------------- vùng khoanh trên từng ảnh
// khóa "<phần>/<bước>"; mỗi vùng: [bộ chọn CSS (có thể thêm "@chữ" để chỉ lấy phần tử chứa chữ đó), nhãn]. Nhiều phần tử khớp → gộp một khung.
const VUNG = {
  'khach/01-thong-tin-ca-nhan_trong': [['.prog', 'Thanh tiến độ: 6 bước'], ['[data-k="ho_ten"]', 'Họ và tên'], ['[data-k^="ns."]', 'Ngày sinh: ngày · tháng · năm'], ['[data-k="cong_ty"]', 'Công ty đang làm việc']],
  'khach/01-thong-tin-ca-nhan_chon-cong-ty': [['.dlg', 'Danh sách công ty để chọn']],
  'khach/01-thong-tin-ca-nhan_da-dien': [['[data-k="ho_ten"]', 'Họ tên tự viết IN HOA'], ['[data-k="gioi_tinh:Nam"]', 'Giới tính đã chọn'], ['[data-k="sdt"]', 'Số điện thoại'], ['.foot .grow', 'Bấm “Tiếp tục”']],
  'khach/02-giay-to-dia-chi_trong': [['[data-k="cccd"]', 'Số CCCD (12 số)'], ['[data-k^="nc."]', 'Ngày cấp'], ['label:has([data-k^="noi_cap="])', 'Nơi cấp'], ['[data-k^="tt."]', 'Địa chỉ thường trú (tỉnh, xã mới)']],
  'khach/02-giay-to-dia-chi_chon-tinh': [['.dlg .search', 'Gõ không dấu để tìm nhanh'], ['.dlg .opt', 'Chạm để chọn']],
  'khach/02-giay-to-dia-chi_da-dien': [['[data-k="cccd"]', 'Số CCCD'], ['label:has([data-k^="noi_cap="]:checked)', 'Nơi cấp đã chọn'], ['[data-k^="tt."]', 'Địa chỉ thường trú']],
  'khach/03-thong-tin-bo-sung_trong': [['[data-k="dan_toc"]', 'Dân tộc'], ['[data-k="nghe"]', 'Nghề nghiệp'], ['[data-k^="giong:"]', 'Nơi ở hiện tại có giống thường trú?']],
  'khach/03-thong-tin-bo-sung_da-dien': [['[data-k="giong:Không"]', 'Chọn “Không” → hiện ô nơi ở hiện tại'], ['[data-k^="nh."]', 'Nơi ở hiện tại']],
  'khach/04-tien-su-gia-dinh_trong': [['[data-k^="gd:"]:not([data-k="gd:khac"])', 'Tích từng bệnh (chọn được nhiều)']],
  'khach/04-tien-su-gia-dinh_da-dien': [['[data-k="gd:Đái tháo đường"],[data-k="gd:Tim mạch"]', 'Bệnh đã tích'], ['[data-k="gd.khac"]', '“Bệnh khác”: ghi rõ tên bệnh']],
  'khach/05a-tien-su-ban-than-phan-1_trong': [['.q', 'Mỗi câu chọn Có hoặc Không']],
  'khach/05a-tien-su-ban-than-phan-1_da-dien': [['[data-k$=":co"][aria-pressed="true"]', 'Câu trả lời “Có”']],
  'khach/05b-tien-su-ban-than-phan-2_trong': [['.q', 'Phần 2: câu 7–12']],
  'khach/05b-tien-su-ban-than-phan-2_da-dien': [['[data-k$=":co"][aria-pressed="true"]', 'Câu trả lời “Có”']],
  'khach/05c-tien-su-ban-than-phan-3_trong': [['.q', 'Phần 3: câu 13–17']],
  'khach/05c-tien-su-ban-than-phan-3_da-dien': [['[data-k$=":khong"][aria-pressed="true"]', 'Đều trả lời “Không”']],
  'khach/05d-tien-su-ban-than-phan-4_trong': [['.q', 'Phần 4: câu 18–22']],
  'khach/05d-tien-su-ban-than-phan-4_da-dien': [['[data-k$=":co"][aria-pressed="true"]', 'Câu 22 “Có”'], ['[data-k="benh_khac"]', 'Ghi rõ bệnh khác']],
  'khach/06-xem-lai-va-gui': [['button@Sửa', 'Bấm “Sửa” để quay lại phần đó'], ['.foot .grow', 'Gửi thông tin']],
  'khach/07-dong-y_trong': [['.dlg', 'Cam kết sử dụng thông tin']],
  'khach/07-dong-y_da-tich': [['label:has([data-k="dong_y"])', 'Đã tích đồng ý'], ['.dlg button@Đồng ý và gửi', 'Bấm “Đồng ý và gửi”']],
  'khach/08-gui-thanh-cong': [['.mavach', 'Mã vạch của mã đăng ký — đưa nhân viên quét']],
  'cong-ty/01-dang-nhap_trong': [['.card', 'Đăng nhập bằng tài khoản được cấp']],
  'cong-ty/01-dang-nhap_da-dien': [['#tendn', 'Tài khoản quản lý của Vinfast'], ['form button[type=submit]', 'Đăng nhập']],
  'cong-ty/02-danh-sach': [['.count', 'Số người đã gửi'], ['#dotkham', 'Đợt khám'], ['main table', 'CCCD chỉ hiện 4 số cuối']],
  'cong-ty/03-tim-theo-ho-ten_trong': [['#timkiem', 'Tìm theo họ tên'], ['.dates', 'Lọc theo ngày gửi']],
  'cong-ty/03-tim-theo-ho-ten_da-nhap': [['#timkiem', 'Gõ không cần dấu'], ['main table', 'Danh sách lọc ngay']],
  'cong-ty/04-loc-ngay-gui': [['.dates', 'Từ ngày – đến ngày']],
  'cong-ty/05-chi-tiet-nguoi-dang-ky': [['.dlg dl', 'Thông tin cơ bản'], ['.dlg .note', 'Không hiển thị thông tin sức khỏe']],
  'cong-ty/06-xuat-excel_hop-thoai': [['.dlg .cols', 'Các cột trong file'], ['.dlg .fname', 'Tên file'], ['#b-download', 'Tải xuống']],
  'cong-ty/06-xuat-excel_da-tai': [['.toast', 'Đã tải file Excel']],
  'cong-ty/07-gui-duong-dan-khai-bao': [['.lk', 'Đường dẫn khai báo, sao chép'], ['.qrbox .cv', 'Mã QR cho nhân viên quét']],
  'cong-ty/08-ho-tro': [['.dlg .bd', 'Số điện thoại, giờ làm việc']],
  'benh-vien/01-dang-nhap_trong': [['.card', 'Đăng nhập tài khoản bệnh viện']],
  'benh-vien/01-dang-nhap_da-dien': [['#tendn', 'Tài khoản bệnh viện'], ['form button[type=submit]', 'Đăng nhập']],
  'benh-vien/02-danh-sach-trong-ngay': [['.bv-brand', 'Logo, tên bệnh viện'], ['#bv-ma', 'Ô mã: quét hoặc gõ mã'], ['#bv-ngay', 'Ngày đăng ký'], ['.xuat', 'Tải Excel · Tạo danh sách']],
  'dien-thoai/03-quet-ma_dang-quet': [['#khung', 'Camera soi mã vạch của khách']],
  'dien-thoai/03-quet-ma_da-gui': [['#bao', 'Đã gửi mã sang máy tính']],
  'benh-vien/04-tim-thay-khach': [['#bv-ma', 'Mã tự điền'], ['.tim-kq', 'Thẻ khách hàng'], ['tr.tim-thay', 'Dòng được tô sáng']],
  'benh-vien/05-tao-danh-sach_xac-nhan': [['.dlg .cols', 'Số người theo công ty'], ['#oh-do', 'Đưa vào OH']],
  'benh-vien/05-tao-danh-sach_dang-chay': [['.oh progress', 'Tiến độ'], ['.oh-t tr.dang', 'Người đang xử lý'], ['#oh-dung', 'Dừng được bất cứ lúc nào']],
  'benh-vien/05-tao-danh-sach_xong': [['.oh-t tbody', 'Trạng thái và PID từng người']],
  'benh-vien/07-in-phieu_chon-goi': [['.goi-nut', 'Chọn gói khám']],
  'benh-vien/07-in-phieu_da-tao': [['#bv-tb', 'Phiếu đã tạo, mở bằng Word'], ['#bv-kq-in', 'In phiếu khám']],
  'benh-vien/09-tai-excel_hop-thoai': [['.dlg .cols', 'Mỗi công ty một file'], ['.noi', 'Nơi lưu']],
  'benh-vien/09-tai-excel_da-luu': [['#bv-ket-qua', 'Các file đã lưu']],
};
const vungAnh = {};
// Khung của từng vùng = phần NHÌN THẤY của từng phần tử khớp (không gộp các phần tử rời nhau): cắt bỏ phần nằm dưới thanh
// cố định (tiêu đề, thanh nút), phần bị khung cuộn che, phần ngoài màn hình; bỏ phần tử bị hộp thoại che. Chỉ gộp các phần tử
// nằm sát nhau (ví dụ 3 ô ngày/tháng/năm). Trả [{nhan, khung: [{x,y,w,h}]}].
async function doVung(b, khoa) {
  const ds = VUNG[khoa];
  if (!ds) return [];
  return b.ev(`(()=>{
    const W=innerWidth,H=innerHeight,out=[];
    const codinh=[...document.querySelectorAll('body *')].filter(e=>{const p=getComputedStyle(e).position;return (p==='fixed'||p==='sticky')&&!e.classList.contains('dim')&&e.getBoundingClientRect().height>0;});
    const hop=document.querySelector('.dim .dlg');
    function nhin(e){
      let r=e.getBoundingClientRect(),x1=r.left,y1=r.top,x2=r.right,y2=r.bottom;
      if(r.width<2||r.height<2) return null;
      if(hop&&!hop.contains(e)) return null;                                   // bị hộp thoại che
      for(let a=e.parentElement;a&&a!==document.body;a=a.parentElement){         // khung cuộn / ẩn phần tràn
        const st=getComputedStyle(a);
        if(/(auto|scroll|hidden)/.test(st.overflow+st.overflowX+st.overflowY)){const q=a.getBoundingClientRect();x1=Math.max(x1,q.left);y1=Math.max(y1,q.top);x2=Math.min(x2,q.right);y2=Math.min(y2,q.bottom);}
      }
      x1=Math.max(0,x1);y1=Math.max(0,y1);x2=Math.min(W,x2);y2=Math.min(H,y2);   // cắt theo màn hình trước, rồi theo thanh cố định
      for(const c of codinh){                                                    // thanh cố định ở trên / dưới
        if(c.contains(e)||e.contains(c)) continue;
        const q=c.getBoundingClientRect();
        if(q.right<=x1||q.left>=x2) continue;
        if(q.top<=Math.max(y1,0)+2&&q.bottom<H*0.45&&q.bottom>y1) y1=q.bottom;              // thanh trên che phần đầu
        else if(q.top>H*0.55&&q.bottom>=H-2&&q.top<y2) y2=q.top;                           // thanh dưới che phần cuối
      }
      x1=Math.max(0,x1);y1=Math.max(0,y1);x2=Math.min(W,x2);y2=Math.min(H,y2);
      if(x2-x1<8||y2-y1<8) return null;
      if((x2-x1)*(y2-y1)<0.5*r.width*r.height&&(y2-y1)<40) return null;          // chỉ thấy một mẩu nhỏ: bỏ
      return {x:x1,y:y1,w:x2-x1,h:y2-y1};
    }
    const sat=(a,c,g)=>a.x-g<c.x+c.w&&c.x-g<a.x+a.w&&a.y-g<c.y+c.h&&c.y-g<a.y+a.h;
    for(const [q,nhan] of ${JSON.stringify(ds)}){
      const [sel,chu]=q.split('@');
      let els=[...document.querySelectorAll(sel)];
      if(chu) els=els.filter(e=>e.textContent.includes(chu));
      els=els.filter(e=>!els.some(o=>o!==e&&o.contains(e)));                    // bỏ phần tử nằm trong phần tử khác cùng khớp
      let k=els.map(nhin).filter(Boolean);
      for(let gop=true;gop;){                                                    // gộp các khung sát nhau (cách ≤ 18px)
        gop=false;
        for(let i=0;i<k.length&&!gop;i++)for(let j=i+1;j<k.length&&!gop;j++) if(sat(k[i],k[j],18)){
          const a=k[i],c=k[j],x=Math.min(a.x,c.x),y=Math.min(a.y,c.y);
          k[i]={x,y,w:Math.max(a.x+a.w,c.x+c.w)-x,h:Math.max(a.y+a.h,c.y+c.h)-y};k.splice(j,1);gop=true;}
      }
      if(k.length) out.push({nhan,khung:k.slice(0,6)});
    }
    return out})()`);
}

// ---------------------------------------------------------------- ảnh theo thứ tự
let so = 0;
const moTa = [];
const tenAnh = (phan, buoc) => `${String(++so).padStart(3, '0')}_${phan}_${buoc}.png`;
function ghiAnh(buffer, phan, buoc, mo) {
  const ten = tenAnh(phan, buoc);
  fs.writeFileSync(path.join(OUT, ten), buffer);
  moTa.push(`${ten}\t${mo}`);
  console.log('  ', ten);
  return ten;
}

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
    if (r.result.exceptionDetails) throw new Error('Lỗi script trang: ' + (r.result.exceptionDetails.exception?.description || r.result.exceptionDetails.text) + '\n' + expr.slice(0, 300));
    return r.result.result.value;
  };
  await send('Runtime.enable'); await send('Page.enable');
  const b = {
    send, ev, loi, khi: (ten, ham) => { nghe[ten] = ham; },
    tiLe: 1,
    co: (rong, cao, tiLe = 1, mobile = false) => { b.tiLe = tiLe; return send('Emulation.setDeviceMetricsOverride', { width: rong, height: cao, deviceScaleFactor: tiLe, mobile }); },
    mo: async (url) => { await send('Page.navigate', { url }); await sleep(1200); },
    bam: async (sel) => { await ev(`(()=>{const e=document.querySelector(${JSON.stringify(sel)});if(!e)throw new Error('Không thấy '+${JSON.stringify(sel)});e.focus();e.click();return true})()`); await sleep(350); },
    bamChu: async (sel, chu) => { await ev(`(()=>{const e=[...document.querySelectorAll(${JSON.stringify(sel)})].find(x=>x.textContent.trim().startsWith(${JSON.stringify(chu)}));if(!e)throw new Error('Không thấy nút: '+${JSON.stringify(chu)});e.click();return true})()`); await sleep(350); },
    go: async (sel, chu) => {
      await ev(`(()=>{const e=document.querySelector(${JSON.stringify(sel)});if(!e)throw new Error('Không thấy ô: '+${JSON.stringify(sel)});e.focus();e.select&&e.select()})()`);
      await send('Input.dispatchKeyEvent', { type: 'keyDown', key: 'Backspace', code: 'Backspace', windowsVirtualKeyCode: 8 });
      await send('Input.dispatchKeyEvent', { type: 'keyUp', key: 'Backspace', code: 'Backspace', windowsVirtualKeyCode: 8 });
      if (chu) await send('Input.insertText', { text: chu });
      await sleep(120);
    },
    enter: async () => {
      await send('Input.dispatchKeyEvent', { type: 'keyDown', key: 'Enter', code: 'Enter', windowsVirtualKeyCode: 13, text: '\r' });
      await send('Input.dispatchKeyEvent', { type: 'keyUp', key: 'Enter', code: 'Enter', windowsVirtualKeyCode: 13 });
      await sleep(900);
    },
    ngay: (sel, v) => ev(`(()=>{const e=document.querySelector(${JSON.stringify(sel)});e.value=${JSON.stringify(v)};e.dispatchEvent(new Event('change',{bubbles:true}))})()`),
    // Ảnh khung nhìn. cuon=true: trang dài thì chụp thêm các đoạn cuộn xuống (-2, -3…)
    chup: async (phan, buoc, mo, { cuon = false, giuCuon = false } = {}) => {
      await ev(`document.activeElement&&document.activeElement.blur&&document.activeElement.blur();0`);
      if (!giuCuon) await ev(`window.scrollTo(0,0);0`);
      await sleep(250);
      const vt = [await ev(`window.scrollY`)];
      if (cuon) {
        const [cao, nhin] = await ev(`[document.documentElement.scrollHeight, innerHeight]`);
        while (vt.length < 5 && vt[vt.length - 1] + nhin < cao - 4) vt.push(Math.min(vt[vt.length - 1] + nhin - 240, cao - nhin));
      }
      for (let i = 0; i < vt.length; i++) {
        if (cuon) { await ev(`window.scrollTo(0, ${vt[i]});0`); await sleep(250); }
        const vung = await doVung(b, `${phan}/${buoc}`);
        const r = await send('Page.captureScreenshot', { format: 'png' });
        const ten = ghiAnh(Buffer.from(r.result.data, 'base64'), phan, buoc + (i ? `-${i + 1}` : ''), mo + (i ? ` (tiếp, phần ${i + 1})` : ''));
        if (vung.length) vungAnh[ten] = { ti_le: b.tiLe, vung };
      }
      if (cuon) await ev(`window.scrollTo(0,0);0`);
    },
    dong: async () => { await Promise.race([send('Browser.close'), sleep(1000)]); tienTrinh.kill(); },
  };
  dangMo.push(b);
  return b;
}

// ---------------------------------------------------------------- dữ liệu giả lập
const MAU = {
  ho_ten: 'Nguyễn Văn An', ngay_sinh: ['12', '05', '1975'], sdt: '0912345678', cong_ty: 'Vinfast',
  cccd: '001075012345', ngay_cap: ['15', '08', '2021'], noi_cap: 'Cục Cảnh sát quản lý hành chính về trật tự xã hội',
  tinh_tim: 'ha noi', xa_tim: 'ba dinh', so_nha: 'Số 12 đường Mẫu',
  dan_toc_tim: 'kinh', nghe: 'Công nhân cơ khí',
  hien_tai: { tinh_tim: 'ho chi minh', xa_tim: 'an hoi tay', so_nha: 'Số 8, ngõ 15 đường Ví Dụ' },
  gia_dinh: ['Đái tháo đường', 'Tim mạch'], gia_dinh_khac: 'viêm khớp',
  co: new Set([3, 7, 22]), benh_khac: 'viêm khớp',
};
const NHOM = [[1, 6], [7, 12], [13, 17], [18, 22]];
const NGUOI_KHAC = [   // đã khai trước trong ngày, để các danh sách có dữ liệu
  ['Trần Thị Bình', 'Nữ', '1988-03-21', 'VINFAST'], ['Lê Văn Cường', 'Nam', '1979-11-02', 'VINFAST'], ['Phạm Thị Dung', 'Nữ', '1992-07-15', 'VINCOM'],
  ['Hoàng Văn Em', 'Nam', '1985-01-30', 'VINCOM'], ['Vũ Thị Giang', 'Nữ', '1995-09-09', 'VINSCHOOL'], ['Đỗ Văn Hùng', 'Nam', '1983-04-18', 'VINROBOTICS'],
];
const banKhai = ([ten, gt, ns, cty], i) => ({
  dong_y: true, cong_ty_ma: cty,
  ca_nhan: { ho_ten: ten, gioi_tinh: gt, ngay_sinh: ns, so_dien_thoai: `09${String(81230000 + i * 1111).slice(0, 8)}` },
  giay_to: { cccd: `00119${String(4000000 + i * 7).padStart(7, '0')}`, ngay_cap: '2022-01-10', noi_cap: 'Bộ Công an',
    thuong_tru: { tinh: 'Thành phố Hà Nội', phuong_xa: 'Phường Ba Đình', so_nha_duong: `Số ${10 + i} phố Thử` } },
  bo_sung: { dan_toc: 'Kinh', nghe_nghiep: 'Nhân viên văn phòng', noi_o_giong_thuong_tru: true },
  gia_dinh: { khong: true }, ban_than: { tra_loi: Object.fromEntries(Array.from({ length: 22 }, (_, k) => [String(k + 1), 'khong'])) },
});

// ---------------------------------------------------------------- 1. khách hàng khai báo
async function khachKhaiBao(k, goc) {
  console.log('\n== 1. Khách hàng khai báo');
  const P = 'khach';
  await k.co(W, H);
  await k.mo(goc + '/');
  await k.ev(`localStorage.clear();0`); await k.mo(goc + '/');
  const prog = () => k.ev(`document.querySelector('.prog-row b')?.textContent||''`);
  const tiep = async (mongDoi) => {
    const loi = await k.ev(`[...document.querySelectorAll('[aria-invalid="true"],[data-err]')].length`);
    if (loi) throw new Error(`Bước ${await prog()} còn ${loi} ô lỗi sau khi điền`);
    await k.bamChu('button', 'Tiếp tục'); await sleep(400);
    if ((await prog()) !== mongDoi) throw new Error(`App không sang bước ${mongDoi} (đang ở ${await prog()})`);
  };
  const chonTrongDanhSach = async (moSel, tim, dung, anh) => {
    await k.bam(moSel); await sleep(300);
    if (tim) { await k.go('.dlg .search input', tim); await sleep(250); }
    if (anh) await k.chup(P, anh[0], anh[1], { giuCuon: true });
    await k.ev(`(()=>{const o=[...document.querySelectorAll('.dlg .opt')];const e=${dung ? `o.find(x=>x.textContent.trim()===${JSON.stringify(dung)})` : 'o[0]'};if(!e)throw new Error('Không thấy lựa chọn');e.click()})()`);
    await sleep(300);
  };
  const ngay = async (p, [d, m, y]) => { await k.go(`[data-k="${p}.d"]`, d); await k.go(`[data-k="${p}.m"]`, m); await k.go(`[data-k="${p}.y"]`, y); };

  await k.chup(P, '01-thong-tin-ca-nhan_trong', 'Bước 1/6 · Thông tin cá nhân — màn hình trống');
  await k.go('[data-k="ho_ten"]', MAU.ho_ten);
  await k.bam('[data-k="gioi_tinh:Nam"]');
  await ngay('ns', MAU.ngay_sinh);
  await k.go('[data-k="sdt"]', MAU.sdt);
  await chonTrongDanhSach('[data-k="cong_ty"]', null, MAU.cong_ty, ['01-thong-tin-ca-nhan_chon-cong-ty', 'Bước 1/6 · Chạm ô công ty → danh sách công ty để chọn']);
  await k.chup(P, '01-thong-tin-ca-nhan_da-dien', 'Bước 1/6 · Thông tin cá nhân — đã điền họ tên, giới tính, ngày sinh, số điện thoại, công ty');
  await tiep('Bước 2/6');

  await k.chup(P, '02-giay-to-dia-chi_trong', 'Bước 2/6 · Giấy tờ và địa chỉ thường trú — trống');
  await k.go('[data-k="cccd"]', MAU.cccd);
  await ngay('nc', MAU.ngay_cap);
  await k.bam(`[data-k="noi_cap=${MAU.noi_cap}"]`);
  await chonTrongDanhSach('[data-k="tt.tinh"]', MAU.tinh_tim, null, ['02-giay-to-dia-chi_chon-tinh', 'Bước 2/6 · Chọn tỉnh/thành mới (gõ không dấu để tìm nhanh)']);
  await chonTrongDanhSach('[data-k="tt.xa"]', MAU.xa_tim, null);
  await k.go('[data-k="tt.so"]', MAU.so_nha);
  await k.chup(P, '02-giay-to-dia-chi_da-dien', 'Bước 2/6 · Đã điền số CCCD, ngày cấp, nơi cấp, địa chỉ thường trú');
  await tiep('Bước 3/6');

  await k.chup(P, '03-thong-tin-bo-sung_trong', 'Bước 3/6 · Thông tin bổ sung — trống');
  await chonTrongDanhSach('[data-k="dan_toc"]', MAU.dan_toc_tim, null);
  await k.go('[data-k="nghe"]', MAU.nghe);
  await k.bam('[data-k="giong:Không"]'); await sleep(300);
  await chonTrongDanhSach('[data-k="nh.tinh"]', MAU.hien_tai.tinh_tim, null);
  await chonTrongDanhSach('[data-k="nh.xa"]', MAU.hien_tai.xa_tim, null);
  await k.go('[data-k="nh.so"]', MAU.hien_tai.so_nha);
  await k.chup(P, '03-thong-tin-bo-sung_da-dien', 'Bước 3/6 · Đã điền dân tộc, nghề nghiệp, nơi ở hiện tại (khác thường trú)', { cuon: true });
  await tiep('Bước 4/6');

  await k.chup(P, '04-tien-su-gia-dinh_trong', 'Bước 4/6 · Tiền sử gia đình — trống');
  for (const x of MAU.gia_dinh) await k.bam(`[data-k="gd:${x}"]`);
  await k.bam('[data-k="gd:khac"]'); await sleep(250);
  await k.go('[data-k="gd.khac"]', MAU.gia_dinh_khac);
  await k.chup(P, '04-tien-su-gia-dinh_da-dien', 'Bước 4/6 · Tích từng bệnh trong gia đình, “Bệnh khác” có ô ghi tên', { cuon: true });
  await tiep('Bước 5/6');

  for (let g = 0; g < NHOM.length; g++) {
    const ten = `05${'abcd'[g]}-tien-su-ban-than-phan-${g + 1}`, mo = `Bước 5/6 · Tiền sử bản thân, phần ${g + 1}/4 (câu ${NHOM[g][0]}–${NHOM[g][1]})`;
    await k.chup(P, ten + '_trong', mo + ' — chưa trả lời');
    for (let n = NHOM[g][0]; n <= NHOM[g][1]; n++) await k.bam(`[data-k="q${n}:${MAU.co.has(n) ? 'co' : 'khong'}"]`);
    if (g === NHOM.length - 1) await k.go('[data-k="benh_khac"]', MAU.benh_khac);
    await k.chup(P, ten + '_da-dien', mo + ' — đã trả lời Có/Không', { cuon: true });
    await tiep(g === NHOM.length - 1 ? 'Bước 6/6' : 'Bước 5/6');
  }

  await k.chup(P, '06-xem-lai-va-gui', 'Bước 6/6 · Xem lại toàn bộ thông tin trước khi gửi', { cuon: true });
  await k.bamChu('button', 'Gửi thông tin'); await sleep(400);
  await k.chup(P, '07-dong-y_trong', 'Hộp “Đồng ý sử dụng thông tin” — chưa tích', { giuCuon: true });
  await k.bam('.dlg [data-k="dong_y"]');
  await k.chup(P, '07-dong-y_da-tich', 'Tích “Tôi đã đọc và đồng ý” → nút “Đồng ý và gửi” bật', { giuCuon: true });
  await k.bamChu('.dlg button', 'Đồng ý và gửi');
  await doi(() => k.ev(`!!document.querySelector('.mavach svg')`), 'màn hình gửi thành công');
  await sleep(400);
  await k.chup(P, '08-gui-thanh-cong', 'Gửi thành công · mã vạch của mã đăng ký để đưa nhân viên quét');
  const ma = (await k.ev(`document.querySelector('.mavach svg').getAttribute('aria-label')`)).replace('Mã vạch ', '');
  return ma;
}

// Camera giả: video y4m chứa đúng khung mã vạch trên màn hình "gửi thành công" của khách
async function taoCamera(k, tep) {
  const o = await k.ev(`(()=>{const r=document.querySelector('.mavach').getBoundingClientRect();return {x:r.x,y:r.y+scrollY,width:r.width,height:r.height}})()`);
  const anh = (await k.send('Page.captureScreenshot', { format: 'png', clip: { ...o, scale: 1 }, captureBeyondViewport: true })).result.data;
  const xam = await k.ev(`(async()=>{const i=new Image();i.src='data:image/png;base64,${anh}';await i.decode();
    const c=document.createElement('canvas');c.width=640;c.height=480;const g=c.getContext('2d');g.fillStyle='#dfe8e6';g.fillRect(0,0,640,480);
    const w=590,h=i.height*w/i.width;g.drawImage(i,(640-w)/2,(480-h)/2,w,h);
    const d=g.getImageData(0,0,640,480).data;let s='';for(let p=0;p<d.length;p+=4)s+=String.fromCharCode(Math.round(.299*d[p]+.587*d[p+1]+.114*d[p+2]));return btoa(s)})()`);
  const khung = Buffer.concat([Buffer.from('FRAME\n'), Buffer.from(xam, 'base64'), Buffer.alloc(320 * 240 * 2, 128)]);
  fs.writeFileSync(tep, Buffer.concat([Buffer.from('YUV4MPEG2 W640 H480 F10:1 Ip A1:1 C420jpeg\n'), ...Array(10).fill(khung)]));
}

async function dangNhap(m, P, goc, ten, matKhau, mo) {
  await m.co(W, H);
  await m.mo(goc + '/quan-ly');
  await doi(() => m.ev(`!!document.getElementById('tendn')`), 'màn đăng nhập');
  await doi(() => m.ev(`[...document.images].every((i) => i.complete)`), 'logo');
  await m.chup(P, '01-dang-nhap_trong', `${mo} · Màn đăng nhập — trống`);
  await m.go('#tendn', ten); await m.go('#matkhau', matKhau);
  await m.chup(P, '01-dang-nhap_da-dien', `${mo} · Đã nhập tên đăng nhập và mật khẩu`);
  await m.bam('form button[type=submit]');
}

// ---------------------------------------------------------------- 2. quản lý công ty
async function quanLyCongTy(m, goc, matKhau, ma, thuMucTai) {
  console.log('\n== 2. Quản lý công ty (Vinfast)');
  const P = 'cong-ty';
  await m.send('Page.setDownloadBehavior', { behavior: 'allow', downloadPath: thuMucTai });
  await dangNhap(m, P, goc, 'quanly.vinfast', matKhau, 'Quản lý công ty');
  await doi(() => m.ev(`document.querySelectorAll('table tbody tr').length > 0`), 'danh sách công ty');
  await m.chup(P, '02-danh-sach', 'Danh sách nhân viên Vinfast đã gửi khai báo (CCCD chỉ hiện 4 số cuối, không có thông tin sức khỏe)');
  await m.chup(P, '03-tim-theo-ho-ten_trong', 'Ô “Tìm theo họ tên” và lọc “Ngày gửi” — chưa nhập');
  await m.go('#timkiem', 'nguyen van'); await sleep(300);
  await m.chup(P, '03-tim-theo-ho-ten_da-nhap', 'Gõ “nguyen van” (không cần dấu) → lọc ngay danh sách');
  await m.go('#timkiem', ''); await sleep(200);
  const homNay = await m.ev(`todayISO()`);
  await m.ngay('#tungay', homNay); await m.ngay('#denngay', homNay); await sleep(300);
  await m.chup(P, '04-loc-ngay-gui', 'Lọc theo khoảng ngày gửi');
  await m.bam('#mo-' + ma); await sleep(300);
  await m.chup(P, '05-chi-tiet-nguoi-dang-ky', 'Bấm tên → xem chi tiết người đăng ký (thông tin sức khỏe không hiển thị cho công ty)', { giuCuon: true });
  await m.bam('#b-close');
  await m.bam('#b-export');
  await m.chup(P, '06-xuat-excel_hop-thoai', 'Xuất Excel → hộp xác nhận: số dòng, các cột, tên file', { giuCuon: true });
  await m.bam('#b-download');
  await doi(() => m.ev(`!!document.querySelector('.toast')`), 'tải file');
  await m.chup(P, '06-xuat-excel_da-tai', 'Đã tải file Excel danh sách');
  await m.bam('#b-link'); await sleep(300);
  await m.chup(P, '07-gui-duong-dan-khai-bao', 'Gửi đường dẫn khai báo: sao chép đường dẫn hoặc mã QR cho nhân viên chưa đăng ký', { giuCuon: true });
  await m.bam('#b-close');
  await m.bam('#b-help');
  await m.chup(P, '08-ho-tro', 'Hỗ trợ: số điện thoại và giờ làm việc của phòng khám', { giuCuon: true });
  await m.bam('#b-close');
  await m.bam('#b-out'); await sleep(500);
}

// ---------------------------------------------------------------- 3. bệnh viện
async function benhVien(m, goc, matKhau, ma, camera, tmp, ohPid, nguonPhieu) {
  console.log('\n== 3. Quản lý bệnh viện');
  const P = 'benh-vien';
  await dangNhap(m, P, goc, 'benhvien.admin', matKhau, 'Bệnh viện');
  await doi(() => m.ev(`!!S.bv.data && S.bv.quetSeq >= 0 && document.querySelectorAll('table.bv tbody tr').length > 0`), 'trang bệnh viện');
  await doi(() => m.ev(`[...document.images].every((i) => i.complete && i.naturalWidth)`), 'logo');
  await m.chup(P, '02-danh-sach-trong-ngay', 'Danh sách đăng ký khám trong ngày, mọi công ty · ô tìm mã đang trống, chờ quét');

  // điện thoại quét mã vạch
  const url = (await m.ev(`api('bv/ghep-dien-thoai').then((g) => g.url_quet)`)).replace(/\/\/[^/:]+:/, '//127.0.0.1:');
  const dt = await moTrinhDuyet(path.join(tmp, 'dien-thoai'), ['--ignore-certificate-errors', '--use-fake-device-for-media-stream', '--use-fake-ui-for-media-stream', `--use-file-for-fake-video-capture=${camera}`]);
  await dt.co(390, 844, 2, true);
  let giu = null;
  dt.khi('Fetch.requestPaused', (p) => { if (!giu) giu = p.requestId; else dt.send('Fetch.continueRequest', { requestId: p.requestId }); });
  await dt.send('Fetch.enable', { patterns: [{ urlPattern: '*/api/quet-anh' }] });
  await dt.mo(url);
  await doi(() => !!giu, 'điện thoại bắt đầu quét');
  await sleep(700);
  await dt.chup('dien-thoai', '03-quet-ma_dang-quet', 'Điện thoại của nhân viên mở trang quét, camera soi mã vạch trên màn hình của khách');
  await dt.send('Fetch.continueRequest', { requestId: giu });
  await dt.send('Fetch.disable');
  await doi(() => dt.ev(`document.getElementById('bao').textContent.includes(${JSON.stringify('Đã gửi ' + ma)})`), 'điện thoại gửi mã');
  await sleep(300);
  await dt.chup('dien-thoai', '03-quet-ma_da-gui', `Điện thoại đọc được mã ${ma} và gửi sang máy tính`);
  await dt.dong();
  await doi(() => m.ev(`document.getElementById('bv-ma').value===${JSON.stringify(ma)} && !!document.getElementById('bv-tim-kq') && !!document.querySelector('tr.tim-thay')`), 'máy tính nhận mã');
  await sleep(500);
  await m.chup(P, '04-tim-thay-khach', `Máy tính tự điền ${ma}, hiện thẻ khách hàng và tô sáng dòng trong danh sách`);

  // tạo danh sách trên OH
  await m.bam('#bv-tao');
  await m.chup(P, '05-tao-danh-sach_xac-nhan', 'Tạo danh sách → hộp xác nhận: số người sẽ đưa vào OH theo công ty', { giuCuon: true });
  await m.bam('#oh-do');
  await doi(() => m.ev(`!!S.bv.oh && S.bv.oh.dong.filter(d=>!['cho','dang'].includes(d.loai)).length >= 2 && S.bv.oh.trang_thai==='dang_chay'`), 'RPA đang chạy', 400);
  await m.ev(`document.getElementById('bv-oh').scrollIntoView({block:'start'});0`);
  await m.chup(P, '05-tao-danh-sach_dang-chay', 'RPA đang đưa từng người vào OH (chạy nền, không cần mở RPA_OHDemo.exe)', { giuCuon: true });
  await doi(() => m.ev(`!!S.bv.oh && ['xong','loi'].includes(S.bv.oh.trang_thai)`), 'RPA chạy xong', 800);
  await sleep(500);
  await m.ev(`document.getElementById('bv-oh').scrollIntoView({block:'start'});0`);
  await m.chup(P, '05-tao-danh-sach_xong', 'Xong: mỗi người một trạng thái và PID do OH cấp', { giuCuon: true });
  const dong = await m.ev(`S.bv.oh.dong.find(d=>d.ma===${JSON.stringify(ma)})`);
  const pid = /PID (\w+)/.exec(dong?.chi_tiet || '')?.[1];
  if (!pid) throw new Error('RPA không tạo được hồ sơ cho khách: ' + (dong?.chi_tiet || ''));
  const anhOh = path.join(tmp, 'oh.png');
  py(path.join(HERE, 'oh_chup.py'), 'chup', ohPid, pid, anhOh);
  ghiAnh(fs.readFileSync(anhOh), P, '06-ho-so-tren-oh', `Hồ sơ ${pid} vừa được tạo trên OH (OHDemo)`);

  // in phiếu khám
  await m.ev(`window.scrollTo(0,0);0`);
  await m.bam('#bv-kq-in');
  await m.chup(P, '07-in-phieu_chon-goi', 'In phiếu khám → chọn gói (form Nam/Nữ theo giới tính đã khai)', { giuCuon: true });
  await m.bam('#bv-goi-coban');
  await doi(() => m.ev(`!!document.getElementById('bv-tb')`), 'tạo phiếu');
  await sleep(400);
  await m.chup(P, '07-in-phieu_da-tao', `Đã tạo phiếu khám ${ma} · PID ${pid} và mở bằng Word`);
  const ngay = fs.readdirSync(nguonPhieu).find((d) => fs.existsSync(path.join(nguonPhieu, d, 'phieu_in')));
  const thu = path.join(nguonPhieu, ngay, 'phieu_in');
  const phieu = path.join(thu, fs.readdirSync(thu).find((f) => f.endsWith('.docx')));
  const tPhieu = path.join(tmp, 'anh-phieu'), tCat = path.join(tmp, 'anh-phieu-cat');
  py(path.join(HERE, 'phieu_ra_anh.py'), phieu, tPhieu, '1', '--day-du');
  py(path.join(HERE, 'phieu_ra_anh.py'), phieu, tCat, '1');
  const lay = (thuMuc, khoa) => path.join(thuMuc, fs.readdirSync(thuMuc).find((f) => f.includes(khoa)));
  ghiAnh(fs.readFileSync(lay(tPhieu, 'trang-1')), P, '08-phieu_trang-1', `Phiếu khám trang 1: danh mục gói khám, PID ${pid}`);
  ghiAnh(fs.readFileSync(lay(tPhieu, 'trang-2')), P, '08-phieu_trang-2', 'Phiếu khám trang 2: phiếu sàng lọc — PID, họ tên, ngày sinh, giới tính, số điện thoại, địa chỉ');
  ghiAnh(fs.readFileSync(lay(tCat, 'trang-2')), P, '08-phieu_trang-2-phong-to', 'Trang 2 phóng to: phần thông tin cá nhân đã điền');
  ghiAnh(fs.readFileSync(lay(tPhieu, 'trang-4')), P, '08-phieu_trang-4', 'Phiếu khám trang 4: giấy khám sức khỏe — hành chính, tiền sử gia đình, 22 câu tiền sử bản thân');
  ghiAnh(fs.readFileSync(lay(tCat, 'trang-4')), P, '08-phieu_trang-4-phong-to', 'Trang 4 phóng to: thông tin hành chính đã điền');
  ghiAnh(fs.readFileSync(lay(tPhieu, 'trang-5')), P, '08-phieu_trang-5', 'Phiếu khám trang 5: lời cam đoan và tên người đề nghị khám');

  // tải Excel
  await m.ev(`S.bv.tb=null;render();0`);
  await m.bam('#bv-xuat');
  await m.chup(P, '09-tai-excel_hop-thoai', 'Tải Excel → mỗi công ty một file, chọn nơi lưu', { giuCuon: true });
  await m.bam('#bv-do');
  await doi(() => m.ev(`!!document.getElementById('bv-ket-qua')`), 'lưu file Excel');
  await sleep(500);
  await m.ev(`document.getElementById('bv-ket-qua').scrollIntoView({block:'center'});0`);
  await m.chup(P, '09-tai-excel_da-luu', 'Đã lưu các file Excel vào thư mục web bung của hôm nay', { giuCuon: true });
}

// Mọi ảnh về đúng 1440x900 (ảnh khác cỡ đặt giữa nền, không kéo méo), ghi mo_ta.txt
function chuanHoa() {
  const tep = path.join(os.tmpdir(), `ksk-chuan-${process.pid}.py`);
  fs.writeFileSync(tep, `import sys, os
from PIL import Image
d, W, H = sys.argv[1], ${W}, ${H}
import json
bd = {}
for f in sorted(os.listdir(d)):
    if not f.endswith('.png'): continue
    p = os.path.join(d, f); im = Image.open(p).convert('RGB')
    if im.size == (W, H): continue
    w0, h0 = im.size
    k = min((W - 80) / im.width, (H - 40) / im.height, 1.0) if im.width > W or im.height > H else min((W - 80) / im.width, (H - 40) / im.height)
    k = min(k, 2.0)
    im = im.resize((max(1, round(im.width * k)), max(1, round(im.height * k))), Image.LANCZOS)
    nen = Image.new('RGB', (W, H), (226, 236, 234)); nen.paste(im, ((W - im.width) // 2, (H - im.height) // 2)); nen.save(p, optimize=True)
    bd[f] = [k, (W - im.width) // 2, (H - im.height) // 2]
open(os.path.join(d, 'bien_doi.json'), 'w', encoding='utf-8').write(json.dumps(bd))
`);
  try { execFileSync(PYTHON, ['-B', '-I', tep, OUT], { stdio: 'pipe' }); } finally { fs.rmSync(tep, { force: true }); }
  fs.writeFileSync(path.join(OUT, 'vung.json'), JSON.stringify(vungAnh, null, 1), 'utf8');
  fs.writeFileSync(path.join(OUT, 'mo_ta.txt'), '\ufeff' + ['Ảnh\tMô tả (dữ liệu giả lập)', ...moTa].join('\r\n') + '\r\n', 'utf8');
}

// ---------------------------------------------------------------- chạy
const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'ksk-video-'));
let server, ohPid, code = 0;
try {
  fs.mkdirSync(OUT, { recursive: true });
  for (const f of fs.readdirSync(OUT)) if (/^\d{3}_.+\.png$/.test(f) || ['mo_ta.txt', 'vung.json', 'bien_doi.json'].includes(f)) fs.rmSync(path.join(OUT, f));
  const [http, https] = [await freePort(), await freePort()];
  const goc = `http://127.0.0.1:${http}`;
  const mkBv = crypto.randomBytes(12).toString('base64url'), mkCty = crypto.randomBytes(12).toString('base64url');
  const taiKhoan = path.join(tmp, 'tai_khoan.json'), webBung = path.join(tmp, 'web bung');
  execFileSync(PYTHON, ['-I', '-c', 'import importlib.util,sys;from pathlib import Path\n'
    + 's=importlib.util.spec_from_file_location("sv",sys.argv[1]);sv=importlib.util.module_from_spec(s);s.loader.exec_module(sv)\n'
    + 'sv.TAI_KHOAN_FILE=Path(sys.argv[2]);a,b=sys.stdin.read().split()\n'
    + 'sv.dat_tai_khoan("benhvien.admin",None,a,vai_tro="benh_vien");sv.dat_tai_khoan("quanly.vinfast","VINFAST",b)',
    path.join(APP, 'server.py'), taiKhoan], { input: `${mkBv} ${mkCty}` });
  ohPid = py(path.join(HERE, 'oh_chup.py'), 'mo').split(/\s+/).pop();
  server = spawn(PYTHON, ['-B', '-I', path.join(APP, 'server.py'), '--port', String(http), '--db', path.join(tmp, 'khai_bao_tam.json'), '--tai-khoan', taiKhoan,
    '--web-bung', webBung, '--khong-mo-word', '--dien-thoai', '--cong-https', String(https), '--host-dien-thoai', '127.0.0.1'],
  { stdio: 'ignore', env: { ...process.env, RPA_OH_PID: ohPid, RPA_RUNTIME: path.join(tmp, 'rpa'), PYTHONDONTWRITEBYTECODE: '1' } });
  await doi(async () => { try { return (await fetch(goc + '/api/cau-hinh')).ok; } catch { return false; } }, 'server khởi động');
  for (const [i, x] of NGUOI_KHAC.entries()) {
    const r = await fetch(goc + '/api/khai-bao', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(banKhai(x, i)) });
    if (!r.ok) throw new Error('Không tạo được dữ liệu mẫu: ' + JSON.stringify(await r.json()));
  }

  const k = await moTrinhDuyet(path.join(tmp, 'khach'));
  const ma = await khachKhaiBao(k, goc);
  const camera = path.join(tmp, 'camera.y4m');
  await taoCamera(k, camera);
  await k.dong();

  const ct = await moTrinhDuyet(path.join(tmp, 'cong-ty'));
  fs.mkdirSync(path.join(tmp, 'tai-ve'));
  await quanLyCongTy(ct, goc, mkCty, ma, path.join(tmp, 'tai-ve'));
  await ct.dong();

  const bv = await moTrinhDuyet(path.join(tmp, 'benh-vien'));
  await benhVien(bv, goc, mkBv, ma, camera, tmp, ohPid, webBung);

  const loiJs = dangMo.flatMap((b) => b.loi);
  chuanHoa();
  if (loiJs.length) { console.log('Cảnh báo — trình duyệt báo lỗi JS:', loiJs); code = 1; }
  console.log(`\nXong: ${so} ảnh (${W}x${H}) và mo_ta.txt trong ${OUT}`);
} catch (e) {
  console.error('\nLỖI:', e.message, e.stderr ? '\n' + e.stderr : '');
  code = 1;
} finally {
  for (const b of dangMo) { try { await b.dong(); } catch { /* đã đóng */ } }
  if (server) server.kill();
  if (ohPid) { try { py(path.join(HERE, 'oh_chup.py'), 'dong', ohPid); } catch { /* đã đóng */ } }
  await sleep(1200);
  try { fs.rmSync(tmp, { recursive: true, force: true, maxRetries: 5, retryDelay: 400 }); } catch { console.log('Chưa xóa được thư mục tạm:', tmp); }
  process.exit(code);
}
