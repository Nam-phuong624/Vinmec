/* Mô phỏng quầy tự in (/user, chỉ máy chạy hệ thống).
 * Màn hình 1: hình mới nhất do điện thoại (trang /camera.html) gửi lên; máy chủ đọc mã vạch trong hình.
 * Màn hình 2: trang kiosk thật (chế độ mo_phong) thu nhỏ; mã vừa quét được đưa vào kiosk như máy quét USB.
 * Bấm "In phiếu" trên kiosk: không in ra máy in, trang này hiện tờ phiếu (PDF trang 1). */
'use strict';
(() => {
  const $ = (id) => document.getElementById(id);
  const hinh = $('hinh'), vach = $('vach'), cho = $('cho'), tt1 = $('tt1'), khung1 = $('khung1');
  const khung2 = $('khung2'), kiosk = $('kiosk');
  let seq = 0, maSeq = -1, coCamera = null, urlCam, hinhCu = null, henThay = null;

  // ---------------------------------------------------------------- màn hình 2: thu nhỏ kiosk 1920×1080
  const coGian = () => {
    khung1.style.aspectRatio = 'auto';
    khung1.style.height = khung2.offsetHeight + 'px';          // hai màn hình cao bằng nhau
    const s = Math.min(khung2.clientWidth / 1920, khung2.clientHeight / 1080);
    kiosk.style.transform = `translate(${(khung2.clientWidth - 1920 * s) / 2}px, ${(khung2.clientHeight - 1080 * s) / 2}px) scale(${s})`;
  };
  new ResizeObserver(coGian).observe(khung2); coGian();

  // ---------------------------------------------------------------- màn hình 1: lấy khung hình (chờ tối đa 2 giây mỗi lần)
  async function layKhung() {
    for (;;) {
      try {
        const r = await fetch('/api/mo-phong/khung?sau=' + seq, { cache: 'no-store' });
        if (r.status === 200) {
          seq = Number(r.headers.get('X-Seq')) || seq + 1;
          const url = URL.createObjectURL(await r.blob());
          hinh.src = url;
          if (hinhCu) URL.revokeObjectURL(hinhCu);
          hinhCu = url;
        } else if (r.status !== 204) {
          await new Promise((x) => setTimeout(x, 2000));
        }
      } catch {
        await new Promise((x) => setTimeout(x, 2000));
      }
    }
  }

  function hienCho() {
    cho.replaceChildren();
    if (urlCam) {
      const c = document.createElement('canvas');
      try { QR.draw(c, urlCam, 6, 4); cho.append(c); } catch { /* bỏ qua */ }
      const p = document.createElement('p');
      p.textContent = 'Quét QR này bằng điện thoại (cùng mạng Wi-Fi) để dùng camera điện thoại làm máy quét. Lần đầu điện thoại báo cảnh báo bảo mật: chọn tiếp tục truy cập.';
      const code = document.createElement('code'); code.textContent = urlCam;
      cho.append(p, code);
    } else {
      const p = document.createElement('p');
      p.textContent = 'Chưa bật kết nối điện thoại. Chạy server với tùy chọn --dien-thoai để dùng camera điện thoại, hoặc gõ mã ở ô bên dưới.';
      cho.append(p);
    }
  }

  function datCamera(co) {
    if (co === coCamera) return;
    coCamera = co;
    hinh.hidden = vach.hidden = !co;
    cho.hidden = co;
    if (!co) hienCho();
    if (!henThay) {
      tt1.textContent = co ? 'Camera điện thoại đang gửi hình. Đưa mã vạch vào giữa khung.' : 'Đang chờ camera điện thoại…';
    }
  }

  function baoDaQuet(ma) {
    clearTimeout(henThay);
    khung1.classList.add('thay');
    tt1.textContent = 'Đã quét mã ' + ma;
    henThay = setTimeout(() => { henThay = null; khung1.classList.remove('thay'); const c = coCamera; coCamera = null; datCamera(c); }, 4000);
  }

  function guiKiosk(ma) {
    try { kiosk.contentWindow.kiosk.traCuu(ma); } catch { /* kiosk chưa tải xong */ }
  }

  // ---------------------------------------------------------------- trạng thái: có camera không, có mã mới không
  async function hoiTrangThai() {
    try {
      const r = await fetch('/api/mo-phong/trang-thai?sau=' + maSeq, { cache: 'no-store' });
      if (r.ok) {
        const d = await r.json();
        if (d.url_camera !== urlCam) { urlCam = d.url_camera; if (coCamera === false) hienCho(); }
        if (maSeq >= 0 && d.ma) { baoDaQuet(d.ma); guiKiosk(d.ma); }
        maSeq = d.ma_seq;
        datCamera(!!d.co_camera);
      }
    } catch { /* thử lại */ }
    setTimeout(hoiTrangThai, 700);
  }

  // ---------------------------------------------------------------- tờ phiếu "in ra"
  const phieu = $('phieu'), pdf = $('pdf');
  let urlPdf = null;
  window.addEventListener('message', (ev) => {
    if (ev.origin !== location.origin || ev.source !== kiosk.contentWindow) return;
    const d = ev.data;
    if (!d || d.loai !== 'phieu-in' || typeof d.url !== 'string' || !d.url.startsWith('blob:' + location.origin)) return;
    if (urlPdf) URL.revokeObjectURL(urlPdf);
    urlPdf = d.url;
    pdf.src = d.url;
    phieu.hidden = false;
    $('dong').focus();
  });
  const dong = () => { phieu.hidden = true; pdf.removeAttribute('src'); };
  $('dong').addEventListener('click', dong);
  document.addEventListener('keydown', (e) => { if (e.key === 'Escape' && !phieu.hidden) dong(); });

  const logo = document.querySelector('.logo');
  logo.addEventListener('error', () => { if (!logo.dataset.svg) { logo.dataset.svg = '1'; logo.src = 'logo-vinmec.svg'; } else logo.remove(); });

  datCamera(false);
  hoiTrangThai();
  layKhung();
})();
