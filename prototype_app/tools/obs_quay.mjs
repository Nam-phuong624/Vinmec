// Điều khiển OBS Studio quay màn hình qua obs-websocket (có sẵn trong OBS 28 trở lên), dùng cho demo_tu_dong.mjs --quay.
// - OBS chưa chạy: bật WebSocket Server trong cấu hình OBS (nếu đang tắt; giữ mật khẩu sẵn có, chưa có thì tạo), mở OBS thu nhỏ
//   xuống khay hệ thống, quay xong thì đóng OBS (đóng bình thường, file được ghi trọn).
// - OBS đang chạy: dùng luôn (cần đã bật Tools → WebSocket Server Settings → Enable WebSocket server); quay xong để nguyên OBS.
// - Chọn cảnh (scene) có nguồn "Display Capture" (quay cả màn hình); chưa có thì tạo cảnh "Demo KSK" với nguồn đó.
// File quay lưu theo cài đặt Output của OBS (đường dẫn in ra khi dừng). Mật khẩu WebSocket chỉ đọc từ máy này, không in ra.
import { spawn, execFileSync } from 'node:child_process';
import crypto from 'node:crypto';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';

const OBS_EXE = [process.env.OBS_EXE, 'C:/Program Files/obs-studio/bin/64bit/obs64.exe', 'C:/Program Files (x86)/obs-studio/bin/64bit/obs64.exe']
  .find((p) => p && fs.existsSync(p));
const CAU_HINH = path.join(process.env.APPDATA || path.join(os.homedir(), 'AppData', 'Roaming'), 'obs-studio', 'plugin_config', 'obs-websocket', 'config.json');
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

const obsDangChay = () => {
  try { return /obs64\.exe/i.test(execFileSync('tasklist', ['/FI', 'IMAGENAME eq obs64.exe', '/NH'], { encoding: 'utf8' })); } catch { return false; }
};

function docCauHinh() {
  try { return JSON.parse(fs.readFileSync(CAU_HINH, 'utf8')); } catch { return null; }
}

// Bật WebSocket Server khi OBS chưa chạy (OBS đọc cấu hình lúc khởi động). Trả cấu hình đang dùng.
function batWebSocket() {
  const ch = docCauHinh() || { alerts_enabled: false, auth_required: true, first_load: false, server_enabled: false, server_port: 4455 };
  let doi = false;
  if (!ch.server_enabled) { ch.server_enabled = true; doi = true; }
  if (!ch.auth_required || !ch.server_password) { ch.auth_required = true; ch.server_password = ch.server_password || crypto.randomBytes(12).toString('base64url'); doi = true; }
  if (!ch.server_port) { ch.server_port = 4455; doi = true; }
  if (doi) {
    fs.mkdirSync(path.dirname(CAU_HINH), { recursive: true });
    if (fs.existsSync(CAU_HINH)) fs.copyFileSync(CAU_HINH, CAU_HINH + '.truoc-demo');
    fs.writeFileSync(CAU_HINH, JSON.stringify(ch, null, 2));
    console.log(`Đã bật WebSocket Server của OBS (cổng ${ch.server_port}, có mật khẩu). Bản cấu hình cũ: ${CAU_HINH}.truoc-demo`);
  }
  return ch;
}

// ---------------------------------------------------------------- giao thức obs-websocket v5
async function noi(cong, matKhau, giay) {
  let loiCuoi;
  for (let i = 0; i < giay * 2; i++) {
    try {
      return await new Promise((ok, hong) => {
        const ws = new WebSocket(`ws://127.0.0.1:${cong}`);
        const cho = new Map(); const nghe = [];
        let xong = false;
        const het = setTimeout(() => { if (!xong) { ws.close(); hong(new Error('OBS không trả lời')); } }, 5000);
        ws.onerror = () => { if (!xong) { clearTimeout(het); hong(new Error('Chưa nối được OBS')); } };
        ws.onclose = (e) => {
          if (!xong) { clearTimeout(het); hong(new Error(e.code === 4009 ? 'Sai mật khẩu WebSocket của OBS' : `OBS đóng kết nối (${e.code})`)); }
          for (const [, f] of cho) f({ requestStatus: { result: false, comment: 'mất kết nối OBS' } });
        };
        ws.onmessage = (m) => {
          const { op, d } = JSON.parse(m.data);
          if (op === 0) {                                      // Hello
            const id = { rpcVersion: 1, eventSubscriptions: 64 };   // 64 = sự kiện Outputs (trạng thái quay)
            if (d.authentication) {
              if (!matKhau) { ws.close(); return; }
              const bm = crypto.createHash('sha256').update(matKhau + d.authentication.salt).digest('base64');
              id.authentication = crypto.createHash('sha256').update(bm + d.authentication.challenge).digest('base64');
            }
            ws.send(JSON.stringify({ op: 1, d: id }));
          } else if (op === 2) {                               // Identified
            xong = true; clearTimeout(het);
            const goi = (requestType, requestData = {}) => new Promise((res, rej) => {
              const requestId = crypto.randomUUID();
              cho.set(requestId, (r) => (r.requestStatus.result ? res(r.responseData || {}) : rej(new Error(`OBS ${requestType}: ${r.requestStatus.comment || r.requestStatus.code}`))));
              ws.send(JSON.stringify({ op: 6, d: { requestType, requestId, requestData } }));
            });
            ok({ goi, nghe, dong: () => ws.close() });
          } else if (op === 7 && cho.has(d.requestId)) {
            cho.get(d.requestId)(d); cho.delete(d.requestId);
          } else if (op === 5) {
            for (const f of nghe) f(d);
          }
        };
      });
    } catch (e) {
      loiCuoi = e;
      if (/mật khẩu/.test(e.message)) throw e;
      await sleep(500);
    }
  }
  throw loiCuoi;
}

async function chonCanhQuayManHinh(obs) {
  const { scenes, currentProgramSceneName } = await obs.goi('GetSceneList');
  const ten = [currentProgramSceneName, ...scenes.map((s) => s.sceneName).filter((t) => t !== currentProgramSceneName)];
  for (const t of ten) {
    const { sceneItems } = await obs.goi('GetSceneItemList', { sceneName: t });
    if (sceneItems.some((x) => x.inputKind === 'monitor_capture' && x.sceneItemEnabled)) {
      if (t !== currentProgramSceneName) await obs.goi('SetCurrentProgramScene', { sceneName: t });
      return t;
    }
  }
  const moi = 'Demo KSK';
  if (!scenes.some((s) => s.sceneName === moi)) await obs.goi('CreateScene', { sceneName: moi });
  await obs.goi('CreateInput', { sceneName: moi, inputName: 'Demo KSK - Màn hình', inputKind: 'monitor_capture', inputSettings: {}, sceneItemEnabled: true })
    .catch(() => { /* đã có nguồn cùng tên */ });
  await obs.goi('SetCurrentProgramScene', { sceneName: moi });
  return moi;
}

// Bắt đầu quay. Trả đối tượng { tamDung, tiepTuc, dung } ; dung() trả đường dẫn file đã quay.
export async function batDauQuay() {
  if (!OBS_EXE && !obsDangChay()) throw new Error('Không thấy OBS Studio. Cài OBS hoặc đặt biến môi trường OBS_EXE=<đường dẫn obs64.exe>.');
  const daChay = obsDangChay();
  let ch;
  if (daChay) {
    ch = docCauHinh();
    if (!ch || !ch.server_enabled) {
      throw new Error('OBS đang mở nhưng chưa bật WebSocket Server. Trong OBS: Tools → WebSocket Server Settings → tích "Enable WebSocket server" → OK; '
        + 'hoặc đóng OBS để script tự bật và tự mở OBS.');
    }
  } else {
    ch = batWebSocket();
    spawn(OBS_EXE, ['--minimize-to-tray', '--disable-shutdown-check', '--disable-updater'], { cwd: path.dirname(OBS_EXE), detached: true, stdio: 'ignore' }).unref();
    console.log('Đang mở OBS (thu nhỏ xuống khay hệ thống)…');
  }
  const dongObs = () => { if (!daChay) { try { execFileSync('taskkill', ['/IM', 'obs64.exe'], { stdio: 'ignore' }); } catch { /* đã đóng */ } } };
  let obs, canh;
  try {
    obs = await noi(ch.server_port || 4455, ch.auth_required ? ch.server_password : '', daChay ? 10 : 40);
    // OBS vừa mở cần vài giây mới nhận lệnh ("not ready"): hỏi lại tới 30 giây
    let tt;
    for (let i = 0; ; i++) {
      try { tt = await obs.goi('GetRecordStatus'); break; } catch (e) { if (i >= 60 || !/not ready|207/i.test(e.message)) throw e; await sleep(500); }
    }
    if (tt.outputActive) throw new Error('OBS đang quay một video khác. Dừng quay trong OBS rồi chạy lại.');
    canh = await chonCanhQuayManHinh(obs);
    await obs.goi('StartRecord');
  } catch (e) {
    if (obs) obs.dong();
    dongObs();
    throw e;
  }
  for (let i = 0; i < 40 && !(await obs.goi('GetRecordStatus')).outputActive; i++) await sleep(250);
  console.log(`OBS bắt đầu quay (cảnh "${canh}").`);
  let daDung = false;
  return {
    tamDung: () => obs.goi('PauseRecord').catch(() => {}),
    tiepTuc: () => obs.goi('ResumeRecord').catch(() => {}),
    dung: async () => {
      if (daDung) return null;
      daDung = true;
      // chờ OBS ghi xong file (sự kiện dừng hẳn) rồi mới đóng
      const daGhi = new Promise((r) => {
        obs.nghe.push((d) => { if (d.eventType === 'RecordStateChanged' && d.eventData.outputState === 'OBS_WEBSOCKET_OUTPUT_STOPPED') r(d.eventData.outputPath); });
        setTimeout(() => r(null), 20000);
      });
      const kq = await obs.goi('StopRecord').catch(() => ({}));
      const tep = (await daGhi) || kq.outputPath || null;
      obs.dong();
      dongObs();                                   // OBS do script mở: đóng bình thường (không để lại cảnh báo "tắt không đúng cách")
      return tep;
    },
  };
}
