/* Tab "Khách lẻ chờ duyệt" của trang BỆNH VIỆN (lễ tân). Dùng chung tiện ích trong quan-ly.js, quan-ly-bv.js.
 * - Bảng: Tạo hồ sơ | Mã khám | Họ và tên | Ngày sinh | Giới tính | Số CCCD | SĐT | Gói khám | Địa chỉ thường trú | Trạng thái | ✎
 * - Tự cập nhật mỗi 3 giây; tìm theo mã KL / họ tên, hoặc quét mã vạch (máy quét USB, điện thoại quét).
 * - "Tạo hồ sơ": khách chưa duyệt → duyệt (gói đang chọn) và đưa vào hàng đợi RPA; khách đã duyệt nhưng chưa có hồ sơ /
 *   RPA báo lỗi → đưa vào OH lại. CCCD, số điện thoại che; bấm cây bút để xem đủ và sửa (máy chủ ghi nhật ký đối chiếu). */
'use strict';

const leMoi = () => ({ data: null, q: '', loi: '', busy: '', tb: null });

async function leTai() {
  const b = S.bv;
  if (!b.le) b.le = leMoi();
  const l = b.le;
  try {
    const d = await api('bv/le/ds' + (l.q.trim() ? '?q=' + encodeURIComponent(l.q.trim()) : ''));
    if (S.bv !== b || b.le !== l) return;
    l.data = d; l.loi = '';
  } catch (e) {
    if (e.status === 401) return xuLy401(e);
    l.loi = e.status ? e.message : 'Không kết nối được hệ thống.';
  }
  if (b.tab === 'le' && S.ov === 'none' && !dangGoLe()) render();
}
// đang gõ trong ô tìm: không vẽ lại giữa chừng
const dangGoLe = () => { const a = document.activeElement; return !!(a && a.id === 'le-tim' && a.value); };

let dangHoiLe = false;
setInterval(async () => {
  if (dangHoiLe || S.view !== 'main' || S.expired || S.vaiTro !== 'benh_vien' || !S.bv || S.bv.tab !== 'le') return;
  dangHoiLe = true;
  try { await leTai(); } finally { dangHoiLe = false; }
}, 3000);

function moTabLe(ma) {
  const b = S.bv;
  b.tab = 'le';
  if (!b.le) b.le = leMoi();
  if (ma) b.le.q = ma;
  render();
  leTai();
}

// Gọi một thao tác của tab; chỉ báo khi có lỗi (thành công thì bảng tự cập nhật trạng thái)
async function leLam(viec, ma, body = {}) {
  const l = S.bv.le;
  if (l.busy) return;
  l.busy = viec + ':' + ma; l.tb = null; render();
  try {
    await api('bv/le/' + viec, { body: { ma, ...body } });
  } catch (e) {
    if (e.status === 401) { l.busy = ''; return xuLy401(e); }
    l.tb = { ok: false, text: e.status ? e.message : 'Không kết nối được hệ thống.' };
  }
  l.busy = ''; render();
  leTai();
}

// "Tạo hồ sơ": chưa duyệt → duyệt với gói khách đã chọn (đổi gói bằng cây bút) rồi RPA tạo hồ sơ; đã duyệt / lỗi → chạy lại RPA
function taoHoSo(k) {
  if (k.trang_thai === 'cho_duyet') leLam('duyet', k.ma, { goi_kham: k.goi_kham, da_thu_tien: false });
  else leLam('dua-vao-oh', k.ma);
}

const LE_SUA_DUOC = ['cho_duyet', 'loi'];
const dungHang = () => !!(S.bv.le && S.bv.le.data && S.bv.le.data.hang && S.bv.le.data.hang.tam_dung);

function oTrangThai(k) {
  const tt = k.trang_thai, xl = k.xu_ly || {};
  const chinh = tt === 'cho_duyet' ? 'Chưa duyệt' : tt === 'tu_choi' ? 'Từ chối' : 'Đã duyệt';
  let phu = null;
  if (k.rpa) phu = h('small', { class: 'le-phu' }, k.rpa === 'dang_chay' ? 'Đang tạo hồ sơ…' : dungHang() ? 'Đang chờ (RPA đang dừng, bấm Chạy tiếp)' : 'Đang chờ tạo hồ sơ');
  else if (tt === 'loi') phu = h('small', { class: 'le-phu loi', title: k.ly_do || '' }, `Chưa tạo được hồ sơ (${xl.ma_loi || 'lỗi'})`, k.ly_do ? h('span', {}, k.ly_do) : null);
  else if (tt === 'da_duyet') phu = h('small', { class: 'le-phu' }, 'Chưa tạo hồ sơ');
  return h('td', { class: 'le-tt-o' }, h('span', { class: 'le-tt ' + (tt === 'cho_duyet' ? 'cho_duyet' : tt === 'tu_choi' ? 'tu_choi' : tt === 'loi' ? 'loi' : 'da_vao_oh'), id: 'le-tt-' + k.ma }, chinh), phu);
}

function dongKhachLe(k) {
  const l = S.bv.le, tt = k.trang_thai, xl = k.xu_ly || {};
  const chay = !!k.rpa || l.busy === 'duyet:' + k.ma || l.busy === 'dua-vao-oh:' + k.ma;
  const xong = tt === 'da_vao_oh', khoa = tt === 'tu_choi';
  const nut = btn(xong ? 'Đã tạo' : k.rpa === 'trong_hang' && dungHang() ? 'Đang chờ…' : chay ? 'Đang tạo…' : 'Tạo hồ sơ', xong ? 'check' : 'send',
    'sm le-tao' + (xong ? ' da-tao' : ''), () => taoHoSo(k), {
    id: 'le-tao-' + k.ma, disabled: chay || xong || khoa || !!l.busy,
    title: xong ? `Đã có hồ sơ trên OH (PID ${xl.pid || '—'})` : khoa ? 'Khách đã bị từ chối' : null,
    'aria-label': `Tạo hồ sơ cho ${k.ho_ten} (${k.ma})` });
  const suaDuoc = LE_SUA_DUOC.includes(tt) && !k.rpa;
  const but = h('button', { type: 'button', class: 'ico le-sua', id: 'le-sua-' + k.ma, disabled: !suaDuoc || !!l.busy, onclick: () => moSua(k.ma),
    title: suaDuoc ? 'Xem đủ và điều chỉnh thông tin' : 'Chỉ điều chỉnh được khi chưa duyệt hoặc chưa tạo được hồ sơ',
    'aria-label': `Điều chỉnh thông tin ${k.ho_ten} (${k.ma})` }, ic('edit', 20, 2));
  return h('tr', { 'data-ma': k.ma, id: 'le-' + k.ma, class: k.ma === (l.data && l.data.ma_tim) ? 'tim-thay' : null },
    h('td', { class: 'le-tao-o' }, nut),
    h('td', { class: 'mk' }, k.ma),
    h('td', { class: 'nm' }, k.ho_ten),
    h('td', {}, fmtDate(k.ngay_sinh)),
    h('td', {}, k.gioi_tinh),
    h('td', { class: 'so' }, k.cccd_che),
    h('td', { class: 'so' }, k.sdt_che || '—'),
    h('td', {}, k.goi_ten || '—'),
    h('td', { class: 'dc' }, k.thuong_tru || '—'),
    oTrangThai(k),
    h('td', { class: 'le-sua-o' }, but));
}

function leView() {
  const b = S.bv, l = b.le || (b.le = leMoi()), d = l.data;
  const hang = d && d.hang;
  const tim = h('form', { class: 'tim', role: 'search', novalidate: true, onsubmit: (e) => { e.preventDefault(); leTai(); } },
    h('div', { class: 'sbox' }, ic('search', 20, 2),
      h('input', { id: 'le-tim', class: 'in', type: 'search', value: l.q, placeholder: 'Mã KL hoặc họ tên', 'aria-label': 'Tìm khách lẻ', autocomplete: 'off',
        oninput: (e) => { l.q = e.target.value; if (!e.target.value) leTai(); } })));
  const banner = [];
  if (hang && hang.tam_dung) {
    banner.push(h('div', { class: 'note alert', role: 'alert', id: 'le-tam-dung' }, ic('alert', 20, 2),
      hang.tam_dung === 'Phần mềm OH chưa khởi động' ? h('p', {}, h('strong', {}, hang.tam_dung))      // OH chưa mở: chỉ một câu ngắn
        : h('p', {}, h('strong', {}, 'RPA khách lẻ đang dừng: '), hang.tam_dung, '. Kiểm tra cửa sổ OH rồi bấm Chạy tiếp.'),
      btn('Chạy tiếp', 'refresh', 'sec sm', () => leLam('chay-tiep', ''), { id: 'le-chay-tiep', disabled: !!l.busy })));
  }
  if (l.tb) banner.push(h('div', { class: 'note alert', role: 'alert', id: 'le-tb' }, ic('alert', 20, 2),
    h('p', {}, l.tb.text), h('button', { type: 'button', class: 'ico', 'aria-label': 'Đóng thông báo', onclick: () => { l.tb = null; render(); } }, ic('x', 20, 2))));
  if (l.loi) banner.push(h('div', { class: 'note alert', role: 'alert' }, ic('alert', 20, 2), h('p', {}, l.loi)));
  const khach = d ? d.khach : [];
  const than = !d ? h('p', { class: 'loading', role: 'status' }, 'Đang tải danh sách khách lẻ…')
    : !khach.length ? h('div', { class: 'empty' }, h('div', { class: 'circ' }, ic('inbox', 34, 2)),
      h('h2', {}, d.tim ? `Không có khách lẻ “${d.tim}”` : 'Chưa có khách lẻ chờ duyệt'), h('p', {}, 'Khách quét mã QR trên màn hình tại quầy để tự khai báo.'))
      : h('section', { class: 'panel' }, h('div', { class: 'tw' }, h('table', { class: 'bv le-bang' }, h('caption', {}, 'Khách lẻ'),
        h('thead', {}, h('tr', {}, ['', 'Mã khám', 'Họ và tên', 'Ngày sinh', 'Giới tính', 'Số CCCD', 'Số điện thoại', 'Gói khám', 'Địa chỉ thường trú', 'Trạng thái', '']
          .map((t, i) => h('th', { scope: 'col', class: i === 0 ? 'le-tao-o' : i === 10 ? 'le-sua-o' : null }, t, !t && i === 0 ? h('span', { class: 'an' }, 'Tạo hồ sơ') : null,
            !t && i === 10 ? h('span', { class: 'an' }, 'Điều chỉnh') : null)))),
        h('tbody', {}, khach.map(dongKhachLe)))));
  return [h('div', { class: 'le-thanh' }, tim), ...banner, than];
}
