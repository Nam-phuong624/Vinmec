/* Điện thoại làm camera cho trang mô phỏng /user: gửi liên tục khung hình JPEG lên máy chủ
 * (gửi xong khung trước mới gửi khung sau, khoảng 4–5 hình/giây); máy chủ đọc mã vạch và báo lại. */
'use strict';
(() => {
  const $ = (id) => document.getElementById(id);
  const video = $('video'), bao = $('bao'), bat = $('bat'), khung = $('khung');
  const RONG = 640, CHAT_LUONG = 0.6, NGHI_MS = 120;
  const canvas = document.createElement('canvas');
  let chay = false, henOk = null;

  const logo = document.querySelector('.dau img');
  logo.addEventListener('error', () => {
    if (!logo.dataset.svg) { logo.dataset.svg = '1'; logo.src = 'logo-vinmec.svg'; return; }
    const chu = document.createElement('strong'); chu.textContent = 'Vinmec'; chu.style.cssText = 'font-size:22px;color:#fff'; logo.replaceWith(chu);
  });

  function baoTin(lop, txt) { bao.className = 'bao' + (lop ? ' ' + lop : ''); bao.textContent = txt; }

  async function moCamera() {
    if (!navigator.mediaDevices || !navigator.mediaDevices.getUserMedia) {
      baoTin('loi', 'Trình duyệt không cho dùng camera. Hãy mở bằng Chrome/Safari qua đường dẫn https từ mã QR.');
      return;
    }
    try {
      const s = await navigator.mediaDevices.getUserMedia({ audio: false, video: { facingMode: { ideal: 'environment' }, width: { ideal: 1280 }, height: { ideal: 720 } } });
      video.srcObject = s;
      await video.play();
      bat.hidden = true;
      baoTin('', 'Camera đang gửi hình tới màn hình mô phỏng.');
      if (!chay) { chay = true; vongGui(); }
    } catch (e) {
      bat.hidden = false;
      baoTin('loi', e && e.name === 'NotAllowedError' ? 'Chưa được cấp quyền camera. Bấm "Bật camera" và chọn Cho phép.' : 'Không mở được camera.');
    }
  }

  function chupKhung() {
    const w = video.videoWidth, hh = video.videoHeight;
    if (!w || !hh) return Promise.resolve(null);
    const tl = Math.min(1, RONG / w);
    canvas.width = Math.round(w * tl); canvas.height = Math.round(hh * tl);
    canvas.getContext('2d').drawImage(video, 0, 0, canvas.width, canvas.height);
    return new Promise((x) => canvas.toBlob(x, 'image/jpeg', CHAT_LUONG));
  }

  async function vongGui() {
    while (chay) {
      const blob = await chupKhung();
      if (blob) {
        try {
          const r = await fetch('/api/mo-phong/khung', { method: 'POST', credentials: 'same-origin', headers: { 'Content-Type': 'image/jpeg' }, body: blob });
          if (r.status === 401 || r.status === 403) {
            chay = false;
            baoTin('loi', 'Phiên kết nối đã hết. Quét lại mã QR trên màn hình mô phỏng.');
            return;
          }
          const d = await r.json().catch(() => ({}));
          if (d.ma_moi) {
            clearTimeout(henOk);
            baoTin('ok', 'Đã quét ' + d.ma_moi);
            khung.classList.add('thay');
            if (navigator.vibrate) navigator.vibrate(120);
            henOk = setTimeout(() => { khung.classList.remove('thay'); baoTin('', 'Camera đang gửi hình tới màn hình mô phỏng.'); }, 3000);
          } else if (bao.classList.contains('loi')) {
            baoTin('', 'Camera đang gửi hình tới màn hình mô phỏng.');
          }
        } catch {
          baoTin('loi', 'Mất kết nối tới máy tính. Đang thử lại…');
          await new Promise((x) => setTimeout(x, 1500));
        }
      }
      await new Promise((x) => setTimeout(x, NGHI_MS));
    }
  }

  bat.addEventListener('click', moCamera);
  document.addEventListener('visibilitychange', () => {
    if (document.hidden) chay = false;
    else if (video.srcObject && !chay) { chay = true; vongGui(); }
  });
  moCamera();
})();
