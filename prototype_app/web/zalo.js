/* Hộp thư Zalo MÔ PHỎNG: hiện các tin mời khai báo mà hệ thống "đã gửi" tới một số điện thoại.
 * /zalo?sdt=0912345678 mở thẳng hộp thư của số đó (ẩn ô chọn). Bấm "Khai báo ngay" → đường dẫn khai báo riêng của người đó. */
'use strict';
(() => {
  const $ = (id) => document.getElementById(id);
  const may = $('may'), tin = $('tin');
  const qs = new URLSearchParams(location.search);
  let sdt = qs.get('sdt') || '', soTin = -1;
  if (qs.get('sdt')) $('chon').hidden = true;

  const el = (tag, cls, text) => { const e = document.createElement(tag); if (cls) e.className = cls; if (text != null) e.textContent = text; return e; };
  const gio = (iso) => { const d = new Date(iso); return `${String(d.getHours()).padStart(2, '0')}:${String(d.getMinutes()).padStart(2, '0')} ${String(d.getDate()).padStart(2, '0')}/${String(d.getMonth() + 1).padStart(2, '0')}`; };

  async function taiMay() {
    try {
      const d = await (await fetch('/api/zalo/hop-thu', { cache: 'no-store' })).json();
      const cu = may.value;
      may.replaceChildren(el('option', null, '— Chọn số điện thoại —'), ...d.may.map((m) => { const o = el('option', null, `${m.sdt} (${m.so_tin} tin)`); o.value = m.sdt; return o; }));
      may.firstChild.value = '';
      may.value = cu || sdt;
    } catch { /* bỏ qua */ }
  }

  async function taiTin() {
    if (!sdt) { tin.replaceChildren(el('p', 'trong', 'Chọn số điện thoại để xem tin nhắn.')); soTin = -1; return; }
    try {
      const d = await (await fetch('/api/zalo/hop-thu?sdt=' + encodeURIComponent(sdt), { cache: 'no-store' })).json();
      if (d.tin.length === soTin) return;
      soTin = d.tin.length;
      if (!d.tin.length) { tin.replaceChildren(el('p', 'trong', 'Chưa có tin nhắn.')); return; }
      tin.replaceChildren(...d.tin.map((t) => {
        const w = el('div');
        const c = el('article', 'the');
        const a = el('a', null, 'Khai báo ngay');
        // mô phỏng chạy trên máy chủ: mở đường dẫn khai báo trên chính máy này (cùng chuỗi mã), không qua cổng điện thoại
        const u = new URL(t.duong_dan, location.href);
        a.href = location.origin + u.pathname + u.search; a.id = 'khai-' + t.id;
        c.append(el('div', 'dau', t.tieu_de), el('p', null, t.noi_dung), el('div', 'ma', 'Mã khám: ' + t.ma), a);
        w.append(c, el('div', 'gio', gio(t.luc)));
        return w;
      }));
      tin.scrollTop = tin.scrollHeight;
    } catch { /* thử lại lần sau */ }
  }

  may.addEventListener('change', () => { sdt = may.value; soTin = -1; taiTin(); });
  taiMay(); taiTin();
  setInterval(() => { taiMay(); taiTin(); }, 3000);
})();
