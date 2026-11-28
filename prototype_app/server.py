# -*- coding: utf-8 -*-
"""Máy chủ cho app "Khai báo thông tin khám sức khỏe".

Chạy:  python server.py            (chỉ máy này truy cập: http://127.0.0.1:8000)
       python server.py --host 0.0.0.0   (cho máy tính bảng/điện thoại cùng mạng truy cập)

- Giao diện: thư mục web/
- Cấu hình (công ty, danh sách chọn, 22 câu hỏi): data/cau_hinh.json
- Cơ sở dữ liệu: data/khai_bao.json — mỗi lần bấm "Gửi thông tin" thêm một bản ghi (mã KS-0001, KS-0002, ...)
- Địa chỉ Tỉnh/Phường-xã: đọc từ mapping địa chỉ/du-lieu/tat-ca.csv (34 tỉnh, 3.321 xã sau sáp nhập 2025)

- Trang quản lý cho công ty khách hàng: http://127.0.0.1:8000/quan-ly (đăng nhập bằng tài khoản do tools/tao_tai_khoan.py tạo,
  lưu ở data/tai_khoan.json — chỉ chứa mã băm mật khẩu)
  Tài khoản BỆNH VIỆN: chọn công ty + ngày đăng ký, xuất file Excel cho RPA (lưu vào web bung/<hôm nay>/ hoặc thư mục tự chọn);
  mặc định chỉ đăng nhập được trên chính máy chạy server.
- Điện thoại cùng mạng: python server.py --dien-thoai  (thêm cổng HTTPS 8443 + mã ghép đôi, chỉ có trang khai báo)
- Trang bệnh viện: tìm theo mã khai báo, nhận mã vạch do điện thoại quét (mã ghép riêng cho điện thoại quét),
  in phiếu khám bằng form của In_Phieu (lưu web bung/<hôm nay>/phieu_in/ rồi mở trong Word).
- Nút "Tạo danh sách" (bệnh viện, chỉ trên máy chạy server): mở tools/rpa_web.py để điền thẳng vào OH đang mở.
- Kiosk tự phục vụ /kiosk: khách quét mã vạch, xem thông tin chính, tự in trang 1 của phiếu khám (danh mục phòng khám).
  Trên máy chạy server: http://127.0.0.1:8000/kiosk ; máy kiosk khác (cần --dien-thoai): đường dẫn kiosk in khi khởi động.
- Mô phỏng quầy tự in /user (chỉ máy chạy server): màn hình 1 = hình từ camera điện thoại (làm máy quét),
  màn hình 2 = kiosk; máy chủ đọc mã vạch trong khung hình rồi đưa sang kiosk.

Chỉ dùng thư viện chuẩn của Python.
"""
import argparse
import base64
import csv
import hashlib
import importlib.util
import hmac
import io
import ipaddress
import json
import mimetypes
import os
import re
import secrets
import socket
import ssl
import subprocess
import sys
import threading
import time
import unicodedata
import webbrowser
import zipfile
from datetime import date, datetime, timedelta, timezone
from http.cookies import SimpleCookie
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import parse_qs, unquote, urlparse

BASE = Path(__file__).resolve().parent
WEB = BASE / "web"
DATA = BASE / "data"
CFG_FILE = DATA / "cau_hinh.json"
DB_FILE = DATA / "khai_bao.json"
_ADDR_REL = Path("mapping địa chỉ") / "du-lieu" / "tat-ca.csv"
# Ưu tiên bản nằm trong prototype_app (chạy độc lập); nếu thiếu thì dùng bản ở thư mục cha của repo.
ADDR_CSV = next((p for p in (BASE / _ADDR_REL, BASE.parent / _ADDR_REL) if p.exists()), BASE / _ADDR_REL)

MAX_BODY = 256 * 1024
MAX_ANH = 3 * 1024 * 1024        # ảnh camera gửi lên để đọc mã vạch
DB_LOCK = threading.Lock()

mimetypes.add_type("font/woff2", ".woff2")
mimetypes.add_type("text/javascript", ".js")  # Windows có thể trả text/plain
mimetypes.add_type("text/css", ".css")
mimetypes.add_type("application/json; charset=utf-8", ".json")


# ---------------------------------------------------------------- dữ liệu

def doc_cau_hinh():
    with open(CFG_FILE, encoding="utf-8") as f:
        return json.load(f)


_addr_cache = {"mtime": None, "data": {}}


def doc_dia_chi():
    """{tỉnh: [xã, ...]} từ file CSV; nạp lại khi file đổi."""
    mtime = ADDR_CSV.stat().st_mtime
    if _addr_cache["mtime"] != mtime:
        tmp = {}
        with open(ADDR_CSV, encoding="utf-8-sig", newline="") as f:
            for r in csv.DictReader(f):
                tinh, xa = r["tinh_moi"].strip(), r["xa_moi"].strip()
                if tinh and xa:
                    tmp.setdefault(tinh, set()).add(xa)
        _addr_cache["data"] = {t: sorted(x) for t, x in sorted(tmp.items())}
        _addr_cache["mtime"] = mtime
    return _addr_cache["data"]


def doc_db():
    if not DB_FILE.exists():
        return {"phien_ban": 1, "so_tiep_theo": 1, "khai_bao": []}
    with open(DB_FILE, encoding="utf-8") as f:
        return json.load(f)


def ghi_db(db):
    """Ghi nguyên tử: ghi file tạm rồi thay, tránh hỏng file nếu mất điện giữa chừng."""
    DB_FILE.parent.mkdir(parents=True, exist_ok=True)
    tmp = DB_FILE.with_suffix(".json.tmp")
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(db, f, ensure_ascii=False, indent=2)
        f.write("\n")
        f.flush()
        os.fsync(f.fileno())
    os.replace(tmp, DB_FILE)


# ---------------------------------------------------------------- kiểm tra dữ liệu

def _s(v, toi_da=200):
    return v.strip()[:toi_da] if isinstance(v, str) else ""


def _ngay(v):
    """'YYYY-MM-DD' -> date hoặc None."""
    try:
        d = datetime.strptime(v, "%Y-%m-%d").date() if isinstance(v, str) else None
    except ValueError:
        return None
    return d if d and d.year >= 1900 else None


def _dia_chi(v, dc, loi, khoa):
    v = v if isinstance(v, dict) else {}
    tinh, xa = _s(v.get("tinh")), _s(v.get("phuong_xa"))
    if tinh not in dc:
        loi[khoa + ".tinh"] = "Chọn tỉnh / thành phố"
    elif xa not in dc[tinh]:
        loi[khoa + ".phuong_xa"] = "Chọn phường / xã"
    return {"tinh": tinh, "phuong_xa": xa, "so_nha_duong": _s(v.get("so_nha_duong"))}


def kiem_tra(p, cfg):
    """Trả về (bản ghi đã chuẩn hóa, {trường: lỗi})."""
    loi = {}
    p = p if isinstance(p, dict) else {}
    dc = doc_dia_chi()
    hom_nay = date.today()

    if p.get("dong_y") is not True:
        loi["dong_y"] = "Cần đồng ý sử dụng thông tin"

    cty = next((c for c in cfg["cong_ty"] if c["ma"] == _s(p.get("cong_ty_ma"))), None)
    if not cty:
        loi["cong_ty"] = "Chọn công ty"

    cn = p.get("ca_nhan") if isinstance(p.get("ca_nhan"), dict) else {}
    ho_ten = re.sub(r"\s+", " ", _s(cn.get("ho_ten"), 100)).upper()
    if len(ho_ten) < 2:
        loi["ho_ten"] = "Nhập họ và tên"
    gioi_tinh = _s(cn.get("gioi_tinh"))
    if gioi_tinh not in ("Nam", "Nữ"):
        loi["gioi_tinh"] = "Chọn giới tính"
    ngay_sinh = _ngay(cn.get("ngay_sinh"))
    if not ngay_sinh or ngay_sinh > hom_nay:
        loi["ngay_sinh"] = "Ngày sinh chưa đúng"
    sdt = re.sub(r"[ .\-()]", "", _s(cn.get("so_dien_thoai"), 20))
    if not re.fullmatch(r"0\d{9,10}", sdt):
        loi["so_dien_thoai"] = "Số điện thoại gồm 10 chữ số, bắt đầu bằng số 0"
    tuoi = None
    if ngay_sinh and ngay_sinh <= hom_nay:
        tuoi = hom_nay.year - ngay_sinh.year - ((hom_nay.month, hom_nay.day) < (ngay_sinh.month, ngay_sinh.day))

    gt = p.get("giay_to") if isinstance(p.get("giay_to"), dict) else {}
    cccd = _s(gt.get("cccd"), 12)
    if not re.fullmatch(r"\d{12}", cccd):
        loi["cccd"] = "Số CCCD gồm 12 chữ số"
    ngay_cap = _ngay(gt.get("ngay_cap"))
    if not ngay_cap or ngay_cap > hom_nay or (ngay_sinh and ngay_cap < ngay_sinh):
        loi["ngay_cap"] = "Ngày cấp chưa đúng"
    noi_cap = _s(gt.get("noi_cap"))
    if noi_cap not in cfg["noi_cap_cccd"]:
        loi["noi_cap"] = "Chọn nơi cấp CCCD"
    thuong_tru = _dia_chi(gt.get("thuong_tru"), dc, loi, "thuong_tru")

    bs = p.get("bo_sung") if isinstance(p.get("bo_sung"), dict) else {}
    dan_toc = _s(bs.get("dan_toc"))
    if dan_toc not in cfg["dan_toc"]:
        loi["dan_toc"] = "Chọn dân tộc"
    nghe_nghiep = _s(bs.get("nghe_nghiep"), 100)
    if not nghe_nghiep:
        loi["nghe_nghiep"] = "Nhập nghề nghiệp"
    giong = bs.get("noi_o_giong_thuong_tru")
    if not isinstance(giong, bool):
        loi["noi_o_giong_thuong_tru"] = "Chọn Có hoặc Không"
        giong = None
    noi_o = thuong_tru if giong else (
        _dia_chi(bs.get("noi_o_hien_tai"), dc, loi, "noi_o_hien_tai") if giong is False else None)

    gd = p.get("gia_dinh") if isinstance(p.get("gia_dinh"), dict) else {}
    gd_khong = gd.get("khong") is True
    gd_benh = [b for b in (gd.get("benh") if isinstance(gd.get("benh"), list) else []) if isinstance(b, str)]
    gd_khac = _s(gd.get("benh_khac"), 300)
    if any(b not in cfg["benh_gia_dinh"] for b in gd_benh):
        loi["gia_dinh"] = "Bệnh được chọn không có trong danh sách"
    gd_benh = [b for b in cfg["benh_gia_dinh"] if b in gd_benh]  # bỏ trùng, giữ thứ tự danh sách
    if gd_khong and (gd_benh or gd_khac):
        loi["gia_dinh"] = "Không thể vừa chọn “không có ai mắc bệnh” vừa chọn bệnh"
    elif not gd_khong and not gd_benh and not gd_khac and "gia_dinh" not in loi:
        loi["gia_dinh"] = "Tích vào bệnh có người mắc, hoặc chọn “không có ai mắc bệnh nào”"

    ds = cfg["tien_su_ban_than"]
    tl = p.get("ban_than") if isinstance(p.get("ban_than"), dict) else {}
    benh_khac = _s(tl.get("benh_khac"), 300)
    tra_loi = []
    for stt, cau in enumerate(ds["cau_hoi"], 1):
        v = tl.get("tra_loi", {}).get(str(stt)) if isinstance(tl.get("tra_loi"), dict) else None
        if v not in ("co", "khong"):
            loi["ban_than." + str(stt)] = "Chưa trả lời câu này"
        tra_loi.append({"stt": stt, "cau_hoi": cau, "tra_loi": v})
    if tra_loi[ds["cau_benh_khac"] - 1]["tra_loi"] == "co" and not benh_khac:
        loi["benh_khac"] = "Ghi rõ tên bệnh"

    if loi:
        return None, loi
    ban_ghi = {
        "thoi_gian_gui": datetime.now().astimezone().isoformat(timespec="seconds"),
        "dot_kham": cfg["dot_kham"],
        "cong_ty": {"ma": cty["ma"], "ten": cty["ten"]},
        "dong_y_su_dung_thong_tin": True,
        "ca_nhan": {"ho_ten": ho_ten, "gioi_tinh": gioi_tinh,
                    "ngay_sinh": ngay_sinh.isoformat(), "tuoi": tuoi, "so_dien_thoai": sdt},
        "giay_to": {"cccd": cccd, "ngay_cap": ngay_cap.isoformat(), "noi_cap": noi_cap,
                    "thuong_tru": thuong_tru},
        "bo_sung": {"dan_toc": dan_toc, "nghe_nghiep": nghe_nghiep,
                    "noi_o_giong_thuong_tru": giong, "noi_o_hien_tai": noi_o},
        "tien_su_gia_dinh": {"co": not gd_khong, "benh": gd_benh, "benh_khac": gd_khac},
        "tien_su_ban_than": {"tra_loi": tra_loi,
                             "benh_khac": benh_khac if tra_loi[ds["cau_benh_khac"] - 1]["tra_loi"] == "co" else ""},
    }
    return ban_ghi, {}


def luu_khai_bao(payload):
    """Kiểm tra rồi thêm vào data/khai_bao.json. Trả về (mã, {}) hoặc (None, lỗi).
    Có mã khám (bắt buộc khi BAT_BUOC_MA): công ty theo danh sách; mã đã khai thì bản mới THAY bản cũ (giữ mã KS-xxxx)."""
    cfg = doc_cau_hinh()
    payload = payload if isinstance(payload, dict) else {}
    nguoi = None
    if payload.get("ma_kham") or BAT_BUOC_MA:
        nguoi, loi_ma = tim_nguoi(payload.get("ma_kham"))
        if not nguoi:
            return None, {"ma_kham": loi_ma or "Cần mã khám do công ty gửi"}
        payload = {**payload, "cong_ty_ma": nguoi["cong_ty"]}
    ban_ghi, loi = kiem_tra(payload, cfg)
    if loi:
        return None, loi
    with DS_LOCK:                                                   # khóa danh sách trước, rồi khóa file khai báo
        d = doc_ds() if nguoi else None
        if nguoi:                                                   # đọc lại trong khóa: hai lần gửi cùng lúc không tạo 2 bản
            nguoi = next(p for p in d["nguoi"] if p["id"] == nguoi["id"])
        with DB_LOCK:
            db = doc_db()
            cu = next((i for i, r in enumerate(db["khai_bao"]) if nguoi and nguoi.get("ma_dk") and r.get("ma") == nguoi["ma_dk"]), None)
            if cu is not None:                                      # khai lại: thay bản cũ, giữ mã đăng ký
                ma = nguoi["ma_dk"]
                now = datetime.now().astimezone().isoformat(timespec="seconds")
                db["khai_bao"][cu] = {"ma": ma, **ban_ghi, "ma_kham": nguoi["ma"],
                                      "so_lan_gui": int(db["khai_bao"][cu].get("so_lan_gui", 1)) + 1,
                                      "sua_lan_cuoi": {"thoi_gian": now, "tai_khoan": "(nhân viên khai lại)", "truong": []}}
            else:
                so = max(int(db.get("so_tiep_theo", 1)), len(db["khai_bao"]) + 1)
                ma = f"{cfg.get('tien_to_ma', 'KS')}-{so:04d}"
                db["khai_bao"].append({"ma": ma, **ban_ghi, **({"ma_kham": nguoi["ma"]} if nguoi else {})})
                db["so_tiep_theo"] = so + 1
            ghi_db(db)
        if nguoi and nguoi.get("ma_dk") != ma:
            nguoi["ma_dk"] = ma
            ghi_ds(d)
    return ma, {}


# ---------------------------------------------------------------- danh sách khám do công ty nhập + mã khám riêng từng người
# Công ty nhập danh sách (họ tên, ngày sinh, giới tính, số điện thoại). Mỗi người có MÃ KHÁM (hiện trên trang công ty,
# chỉ gồm chữ và số, không dấu gạch, ví dụ MK7KQ4MX) tạo từ họ tên + ngày sinh + số điện thoại (HMAC với khóa bí mật: cùng người thì cùng mã, không đoán
# được từ thông tin cá nhân) và một CHUỖI ĐƯỜNG DẪN ngẫu nhiên riêng (12 ký tự, không suy ra được mã). Mã chỉ dùng cho
# đợt khám hiện tại (cau_hinh.json "dot_kham"); đổi đợt thì mã hết hiệu lực. Mỗi mã khai được nhiều lần: lần sau thay
# bản khai trước (giữ nguyên mã đăng ký KS-xxxx).
# data/danh_sach_kham.json (cạnh file khai báo): {"khoa": ..., "nguoi": [{id, cong_ty, dot, ho_ten, ngay_sinh, gioi_tinh,
#   sdt, ma, chuoi, ma_dk, them_luc, them_boi, zalo}]}

DS_LOCK = threading.Lock()
BAT_BUOC_MA = True                          # khách phải có mã khám mới khai báo được (--khai-bao-tu-do: tắt, để kiểm thử)
KY_TU_MA = "ABCDEFGHJKMNPQRSTUVWXYZ23456789"   # bỏ 0 O 1 I L cho dễ đọc, dễ gõ
KY_TU_CHUOI = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijkmnopqrstuvwxyz0123456789-_~"   # ký tự an toàn trong đường dẫn
MA_TRA = {}                                 # giới hạn số lần tra mã khám theo máy (chống dò mã)
MA_GIOI_HAN = (20, 60)
CONG_HTTP = 8000


def ds_file():
    return DB_FILE.with_name("danh_sach_kham.json")


def doc_ds():
    try:
        d = json.loads(ds_file().read_text(encoding="utf-8"))
    except (FileNotFoundError, ValueError):
        d = {}
    if not isinstance(d, dict):
        d = {}
    d.setdefault("nguoi", [])
    for p in d["nguoi"]:                        # mã khám cũ dạng MK-XXXXXX -> MKXXXXXX (mã chỉ gồm chữ và số)
        if isinstance(p, dict) and "-" in str(p.get("ma", "")):
            p["ma"] = str(p["ma"]).replace("-", "")
    if not d.get("khoa"):
        d["khoa"] = secrets.token_hex(32)
    return d


def ghi_ds(d):
    ds_file().parent.mkdir(parents=True, exist_ok=True)
    tam = ds_file().with_suffix(".json.tmp")
    tam.write_text(json.dumps(d, ensure_ascii=False, indent=1), encoding="utf-8")
    os.replace(tam, ds_file())


def bo_dau(s):
    s = unicodedata.normalize("NFD", str(s)).replace("đ", "d").replace("Đ", "D")
    return "".join(c for c in s if unicodedata.category(c) != "Mn")


def chuan_ten(s):
    return re.sub(r"\s+", " ", str(s or "")).strip().upper()


def chuan_sdt(s):
    so = re.sub(r"\D", "", str(s or ""))
    if so.startswith("84") and len(so) == 11:
        so = "0" + so[2:]
    if len(so) == 9 and not so.startswith("0"):                 # Excel làm mất số 0 đầu
        so = "0" + so
    return so


def tao_ma_kham(khoa, cty, dot, ten, ns, sdt, them=0):
    """Mã khám từ tổ hợp họ tên + ngày sinh + số điện thoại (HMAC: cùng người → cùng mã; không đảo ngược được)."""
    goc = f"{cty}|{dot}|{bo_dau(chuan_ten(ten))}|{ns}|{sdt}|{them}"
    so = int.from_bytes(hmac.new(bytes.fromhex(khoa), goc.encode(), hashlib.sha256).digest()[:8], "big")
    out = ""
    for _ in range(6):
        so, du = divmod(so, len(KY_TU_MA))
        out += KY_TU_MA[du]
    return "MK" + out                        # chỉ chữ và số, không dấu gạch


def chuan_ma_kham(v):
    """'mk7kq4mx', 'MK-7KQ4MX', '7KQ4MX' -> 'MK7KQ4MX' (bỏ mọi ký tự không phải chữ/số); không đúng dạng thì None."""
    s = re.sub(r"[^0-9A-Za-z]", "", str(v or "")).upper()
    if s.startswith("MK"):
        s = s[2:]
    return "MK" + s if re.fullmatch(f"[{KY_TU_MA}]{{6}}", s) else None


def ma_kham_cho_phep(ip):
    now, (n, giay) = time.time(), MA_GIOI_HAN
    with DS_LOCK:
        ds = [t for t in MA_TRA.get(ip, []) if now - t < giay]
        if len(ds) >= n:
            MA_TRA[ip] = ds
            return False
        ds.append(now)
        MA_TRA[ip] = ds
        return True


def tim_nguoi(gia_tri, d=None):
    """Tìm người trong danh sách theo chuỗi đường dẫn hoặc mã khám. Trả (người, lỗi)."""
    d = d or doc_ds()
    v = str(gia_tri or "").strip()
    if not v or len(v) > 40 or not v.isascii():
        return None, "Mã khám không đúng"
    ma = chuan_ma_kham(v)
    p = next((x for x in d["nguoi"] if (ma and x["ma"] == ma) or hmac.compare_digest(x.get("chuoi", ""), v)), None)
    if not p:
        return None, "Mã khám không đúng"
    if p.get("dot") != doc_cau_hinh()["dot_kham"]:
        return None, "Mã khám đã hết hiệu lực (đợt khám đã kết thúc)"
    return p, None


def duong_dan_kham(chuoi):
    """Đường dẫn khai báo riêng của một người (gốc công khai trong cấu hình, cổng điện thoại, hoặc máy này)."""
    goc = (doc_cau_hinh().get("dia_chi_cong_khai") or "").rstrip("/")
    if not goc and GHEP.get("url"):
        u = urlparse(GHEP["url"])
        goc = f"{u.scheme}://{u.netloc}"
    return f"{goc or f'http://127.0.0.1:{CONG_HTTP}'}/?m={chuoi}"


def them_danh_sach(cty, tai_khoan, ds):
    """Thêm người vào danh sách khám của công ty (đợt hiện tại). Trả (số thêm, [trùng], {dòng: {trường: lỗi}})."""
    if not isinstance(ds, list) or not ds or len(ds) > 2000:
        return 0, [], {"0": {"chung": "Danh sách trống hoặc quá 2.000 dòng"}}
    dot = doc_cau_hinh()["dot_kham"]
    loi, sach = {}, []
    hom_nay = date.today()
    for i, r in enumerate(ds, 1):
        r = r if isinstance(r, dict) else {}
        e = {}
        ten = chuan_ten(_s(r.get("ho_ten"), 100))
        if len(ten) < 2:
            e["ho_ten"] = "Nhập họ và tên"
        ns = _ngay(r.get("ngay_sinh"))
        if not ns or ns > hom_nay:
            e["ngay_sinh"] = "Ngày sinh chưa đúng"
        gt = _s(r.get("gioi_tinh"), 5)
        if gt not in ("Nam", "Nữ"):
            e["gioi_tinh"] = "Chọn Nam hoặc Nữ"
        sdt = chuan_sdt(r.get("sdt"))
        if not re.fullmatch(r"0\d{9}", sdt):
            e["sdt"] = "Số điện thoại gồm 10 chữ số, bắt đầu bằng 0"
        if e:
            loi[str(i)] = e
        else:
            sach.append((i, ten, ns.isoformat(), gt, sdt))
    if loi:
        return 0, [], loi
    now = datetime.now().astimezone().isoformat(timespec="seconds")
    trung, them = [], 0
    with DS_LOCK:
        d = doc_ds()
        co = {(x["cong_ty"], x["dot"], x["ma"]): x for x in d["nguoi"]}
        da_dung = {x["ma"] for x in d["nguoi"]} | {x.get("chuoi") for x in d["nguoi"]}
        for i, ten, ns, gt, sdt in sach:
            ma = tao_ma_kham(d["khoa"], cty, dot, ten, ns, sdt)
            if (cty, dot, ma) in co:
                trung.append({"dong": i, "ma": ma, "ho_ten": ten})
                continue
            n = 0
            while ma in da_dung:                                       # trùng mã với người khác (rất hiếm): đổi mã
                n += 1
                ma = tao_ma_kham(d["khoa"], cty, dot, ten, ns, sdt, n)
            chuoi = "".join(secrets.choice(KY_TU_CHUOI) for _ in range(12))
            while chuoi in da_dung:
                chuoi = "".join(secrets.choice(KY_TU_CHUOI) for _ in range(12))
            p = {"id": secrets.token_hex(6), "cong_ty": cty, "dot": dot, "ho_ten": ten, "ngay_sinh": ns, "gioi_tinh": gt, "sdt": sdt,
                 "ma": ma, "chuoi": chuoi, "ma_dk": None, "them_luc": now, "them_boi": tai_khoan, "zalo": None}
            d["nguoi"].append(p)
            co[(cty, dot, ma)] = p
            da_dung |= {ma, chuoi}
            them += 1
        if them:
            ghi_ds(d)
    return them, trung, {}


def danh_sach_cong_ty(cty):
    """Danh sách khám của công ty (đợt hiện tại) cho trang công ty: có mã khám, chuỗi đường dẫn (để xuất / gửi Zalo)."""
    dot = doc_cau_hinh()["dot_kham"]
    return [{"id": p["id"], "ma": p["ma"], "ho_ten": p["ho_ten"], "ngay_sinh": p["ngay_sinh"], "gioi_tinh": p["gioi_tinh"],
             "sdt": p["sdt"], "ma_dk": p.get("ma_dk"), "duong_dan": duong_dan_kham(p["chuoi"]), "zalo": p.get("zalo"),
             "them_luc": p.get("them_luc")}
            for p in doc_ds()["nguoi"] if p["cong_ty"] == cty and p["dot"] == dot]


# ---- gửi Zalo: GIẢ LẬP (chưa có Zalo OA / ZNS). Tin "gửi" được lưu vào hộp thư giả lập, xem ở trang /zalo trên máy này.
# Khi có OA thật: thay gui_zalo() bằng lời gọi ZNS (mẫu tin đã duyệt), giữ nguyên cách ghi trạng thái.
ZALO_LOCK = threading.Lock()


def zalo_file():
    return DB_FILE.with_name("zalo_hop_thu.json")


def doc_hop_thu():
    try:
        d = json.loads(zalo_file().read_text(encoding="utf-8"))
        return d if isinstance(d, list) else []
    except (FileNotFoundError, ValueError):
        return []


def gui_zalo(p, ten_cty, dot):
    """Gửi tin mời khai báo cho một người. Trả {"trang_thai": "da_gui"|"loi", "luc", "loi"?}."""
    now = datetime.now().astimezone().isoformat(timespec="seconds")
    che_do = (doc_cau_hinh().get("zalo") or {}).get("che_do", "gia_lap")
    if che_do != "gia_lap":
        return {"trang_thai": "loi", "luc": now, "loi": "Chưa cấu hình Zalo OA / ZNS"}
    if p["sdt"].startswith("0900"):                                    # giả lập: số chưa dùng Zalo
        return {"trang_thai": "loi", "luc": now, "loi": "Số điện thoại chưa đăng ký Zalo (giả lập)"}
    tin = {"id": secrets.token_hex(6), "sdt": p["sdt"], "luc": now, "tu": "Bệnh viện Vinmec (OA mô phỏng)",
           "tieu_de": "Mời khai báo khám sức khỏe",
           "noi_dung": f"Kính gửi Ông/Bà {p['ho_ten']}, {ten_cty} mời Ông/Bà khai báo thông tin trước buổi {dot.lower()}. "
                       f"Mã khám của Ông/Bà: {p['ma']}. Bấm “Khai báo ngay” để mở mẫu khai báo (thông tin cơ bản đã được điền sẵn).",
           "ma": p["ma"], "duong_dan": duong_dan_kham(p["chuoi"])}
    with ZALO_LOCK:
        hop = doc_hop_thu()
        hop.append(tin)
        tam = zalo_file().with_suffix(".json.tmp")
        tam.write_text(json.dumps(hop[-5000:], ensure_ascii=False, indent=1), encoding="utf-8")
        os.replace(tam, zalo_file())
    return {"trang_thai": "da_gui", "luc": now}


def gui_zalo_cong_ty(cty, ids):
    cfg = doc_cau_hinh()
    ten_cty = next((c["ten"] for c in cfg["cong_ty"] if c["ma"] == cty), cty)
    kq = []
    with DS_LOCK:
        d = doc_ds()
        for p in d["nguoi"]:
            if p["cong_ty"] == cty and p["dot"] == cfg["dot_kham"] and p["id"] in ids:
                p["zalo"] = gui_zalo(p, ten_cty, cfg["dot_kham"])
                kq.append({"id": p["id"], **p["zalo"]})
        if kq:
            ghi_ds(d)
    return kq


# ---------------------------------------------------------------- bệnh viện sửa thông tin cơ bản của một bản khai
# Chỉ phần hành chính (công ty, họ tên, giới tính, ngày sinh, số điện thoại, CCCD, địa chỉ, dân tộc, nghề nghiệp);
# không sửa tiền sử bệnh. Cùng quy tắc kiểm tra như khi khách khai báo. Ghi nhật ký: ai, lúc nào, sửa trường nào.

NHAT_KY_SUA = DATA / "nhat_ky_sua.jsonl"
TEN_TRUONG = {"cong_ty": "Công ty", "ho_ten": "Họ và tên", "gioi_tinh": "Giới tính", "ngay_sinh": "Ngày sinh", "so_dien_thoai": "Số điện thoại",
              "cccd": "Số CCCD", "ngay_cap": "Ngày cấp", "noi_cap": "Nơi cấp", "thuong_tru": "Địa chỉ thường trú", "dan_toc": "Dân tộc",
              "nghe_nghiep": "Nghề nghiệp", "noi_o_hien_tai": "Nơi ở hiện tại"}


def ho_so_co_ban(rec):
    cn, gt, bs = rec.get("ca_nhan") or {}, rec.get("giay_to") or {}, rec.get("bo_sung") or {}
    dc = lambda d: {"tinh": (d or {}).get("tinh", ""), "phuong_xa": (d or {}).get("phuong_xa", ""), "so_nha_duong": (d or {}).get("so_nha_duong", "")}
    giong = bs.get("noi_o_giong_thuong_tru")
    return {"ma": rec.get("ma", ""), "cong_ty_ma": (rec.get("cong_ty") or {}).get("ma", ""),
            "ho_ten": cn.get("ho_ten", ""), "gioi_tinh": cn.get("gioi_tinh", ""), "ngay_sinh": cn.get("ngay_sinh", ""),
            "so_dien_thoai": cn.get("so_dien_thoai", ""), "cccd": str(gt.get("cccd", "")), "ngay_cap": gt.get("ngay_cap", ""),
            "noi_cap": gt.get("noi_cap", ""), "thuong_tru": dc(gt.get("thuong_tru")), "dan_toc": bs.get("dan_toc", ""),
            "nghe_nghiep": bs.get("nghe_nghiep", ""), "noi_o_giong_thuong_tru": giong is not False,
            "noi_o_hien_tai": dc(bs.get("noi_o_hien_tai") if giong is False else gt.get("thuong_tru")),
            "thoi_gian_gui": rec.get("thoi_gian_gui", ""), "sua_lan_cuoi": rec.get("sua_lan_cuoi")}


def kiem_tra_sua(p, cfg):
    """Kiểm tra phần hành chính (như kiem_tra). Trả ({phần đã chuẩn hóa}, {trường: lỗi})."""
    loi, dc, hom_nay = {}, doc_dia_chi(), date.today()
    p = p if isinstance(p, dict) else {}
    cty = next((c for c in cfg["cong_ty"] if c["ma"] == _s(p.get("cong_ty_ma"))), None)
    if not cty:
        loi["cong_ty"] = "Chọn công ty"
    ho_ten = re.sub(r"\s+", " ", _s(p.get("ho_ten"), 100)).upper()
    if len(ho_ten) < 2:
        loi["ho_ten"] = "Nhập họ và tên"
    gioi_tinh = _s(p.get("gioi_tinh"))
    if gioi_tinh not in ("Nam", "Nữ"):
        loi["gioi_tinh"] = "Chọn giới tính"
    ngay_sinh = _ngay(p.get("ngay_sinh"))
    if not ngay_sinh or ngay_sinh > hom_nay:
        loi["ngay_sinh"] = "Ngày sinh chưa đúng"
    sdt = re.sub(r"[ .\-()]", "", _s(p.get("so_dien_thoai"), 20))
    if not re.fullmatch(r"0\d{9,10}", sdt):
        loi["so_dien_thoai"] = "Số điện thoại gồm 10 chữ số, bắt đầu bằng số 0"
    cccd = _s(p.get("cccd"), 12)
    if not re.fullmatch(r"\d{12}", cccd):
        loi["cccd"] = "Số CCCD gồm 12 chữ số"
    ngay_cap = _ngay(p.get("ngay_cap"))
    if not ngay_cap or ngay_cap > hom_nay or (ngay_sinh and ngay_cap < ngay_sinh):
        loi["ngay_cap"] = "Ngày cấp chưa đúng"
    noi_cap = _s(p.get("noi_cap"))
    if noi_cap not in cfg["noi_cap_cccd"]:
        loi["noi_cap"] = "Chọn nơi cấp CCCD"
    thuong_tru = _dia_chi(p.get("thuong_tru"), dc, loi, "thuong_tru")
    dan_toc = _s(p.get("dan_toc"))
    if dan_toc not in cfg["dan_toc"]:
        loi["dan_toc"] = "Chọn dân tộc"
    nghe_nghiep = _s(p.get("nghe_nghiep"), 100)
    if not nghe_nghiep:
        loi["nghe_nghiep"] = "Nhập nghề nghiệp"
    giong = p.get("noi_o_giong_thuong_tru") is not False
    noi_o = thuong_tru if giong else _dia_chi(p.get("noi_o_hien_tai"), dc, loi, "noi_o_hien_tai")
    if loi:
        return None, loi
    tuoi = hom_nay.year - ngay_sinh.year - ((hom_nay.month, hom_nay.day) < (ngay_sinh.month, ngay_sinh.day))
    return {"cong_ty": {"ma": cty["ma"], "ten": cty["ten"]},
            "ca_nhan": {"ho_ten": ho_ten, "gioi_tinh": gioi_tinh, "ngay_sinh": ngay_sinh.isoformat(), "tuoi": tuoi, "so_dien_thoai": sdt},
            "giay_to": {"cccd": cccd, "ngay_cap": ngay_cap.isoformat(), "noi_cap": noi_cap, "thuong_tru": thuong_tru},
            "bo_sung": {"dan_toc": dan_toc, "nghe_nghiep": nghe_nghiep, "noi_o_giong_thuong_tru": giong, "noi_o_hien_tai": noi_o}}, {}


def sua_ho_so(ma, p, tai_khoan):
    """Sửa phần hành chính của bản khai `ma`. Trả (danh sách trường đã đổi, {lỗi}) hoặc (None, None) nếu không có mã."""
    moi, loi = kiem_tra_sua(p, doc_cau_hinh())
    if loi:
        return None, loi
    with DB_LOCK:
        db = doc_db()
        rec = next((r for r in db.get("khai_bao", []) if r.get("ma") == ma), None)
        if rec is None:
            return None, None
        cu = ho_so_co_ban(rec)
        rec["cong_ty"] = moi["cong_ty"]
        rec.setdefault("ca_nhan", {}).update(moi["ca_nhan"])
        rec.setdefault("giay_to", {}).update(moi["giay_to"])
        rec.setdefault("bo_sung", {}).update(moi["bo_sung"])
        sau = ho_so_co_ban(rec)
        khoa = lambda k: "cong_ty_ma" if k == "cong_ty" else k
        doi = [k for k in TEN_TRUONG if cu.get(khoa(k)) != sau.get(khoa(k))]
        if "noi_o_hien_tai" not in doi and cu["noi_o_giong_thuong_tru"] != sau["noi_o_giong_thuong_tru"]:
            doi.append("noi_o_hien_tai")
        if not doi:
            return [], {}
        now = datetime.now().astimezone().isoformat(timespec="seconds")
        rec["sua_lan_cuoi"] = {"thoi_gian": now, "tai_khoan": tai_khoan}
        ghi_db(db)
    NHAT_KY_SUA.parent.mkdir(parents=True, exist_ok=True)
    with open(NHAT_KY_SUA, "a", encoding="utf-8") as f:                   # chỉ ghi TÊN trường đã sửa, không ghi giá trị
        f.write(json.dumps({"thoi_gian": now, "tai_khoan": tai_khoan, "ma": ma, "truong": doi}, ensure_ascii=False) + "\n")
    return doi, {}


# ---------------------------------------------------------------- cổng quản lý (cho người quản lý của công ty khách hàng)
# Chỉ xem: họ tên, giới tính, ngày sinh, 4 số cuối CCCD, thời gian gửi. Không bao giờ trả về thông tin sức khỏe,
# số điện thoại hay đủ số CCCD. Mỗi tài khoản gắn với MỘT công ty và chỉ thấy người của công ty đó.

TAI_KHOAN_FILE = DATA / "tai_khoan.json"
PHIEN_GIAY = int(os.environ.get("KSK_PHIEN_GIAY", "900"))  # tự đăng xuất sau ngần này giây không thao tác
PBKDF2_LAN = 200_000
MAT_KHAU_TOI_THIEU = 10
SAI_TOI_DA, KHOA_GIAY = 5, 60                  # sai 5 lần liên tiếp thì khóa 60 giây
COOKIE_PHIEN = "ksk_ql"
PHIEN = {}     # token -> {tk, cty, het}   (chỉ trong bộ nhớ: khởi động lại server là đăng xuất hết)
THU_SAI = {}   # (ip, tên) -> [số lần sai, khóa đến]
QL_LOCK = threading.Lock()


def bam_mat_khau(mat_khau, muoi_hex, lan=PBKDF2_LAN):
    return hashlib.pbkdf2_hmac("sha256", mat_khau.encode("utf-8"), bytes.fromhex(muoi_hex), lan).hex()


def doc_tai_khoan():
    try:
        with open(TAI_KHOAN_FILE, encoding="utf-8") as f:
            return json.load(f).get("tai_khoan", [])
    except FileNotFoundError:
        return []


def ghi_tai_khoan(ds):
    TAI_KHOAN_FILE.parent.mkdir(parents=True, exist_ok=True)
    tmp = TAI_KHOAN_FILE.with_suffix(".json.tmp")
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump({"phien_ban": 1, "tai_khoan": ds}, f, ensure_ascii=False, indent=2)
        f.write("\n")
        f.flush()
        os.fsync(f.fileno())
    os.replace(tmp, TAI_KHOAN_FILE)


def dat_tai_khoan(ten, cong_ty_ma, mat_khau, vai_tro="cong_ty"):
    """Tạo tài khoản mới hoặc đổi mật khẩu/công ty của tài khoản đã có. Ném ValueError nếu không hợp lệ.
    vai_tro: "cong_ty" (gắn một công ty) hoặc "benh_vien" (thấy mọi công ty, xuất file cho RPA)."""
    ten = ten.strip()
    if not re.fullmatch(r"[A-Za-z0-9._-]{3,40}", ten):
        raise ValueError("Tên đăng nhập gồm 3–40 ký tự: chữ không dấu, số, dấu chấm, gạch dưới hoặc gạch ngang.")
    if len(mat_khau) < MAT_KHAU_TOI_THIEU:
        raise ValueError(f"Mật khẩu tối thiểu {MAT_KHAU_TOI_THIEU} ký tự.")
    if vai_tro == "benh_vien":
        cong_ty_ma = None
    elif not any(c["ma"] == cong_ty_ma for c in doc_cau_hinh()["cong_ty"]):
        raise ValueError(f"Mã công ty không có trong data/cau_hinh.json: {cong_ty_ma}")
    muoi = secrets.token_hex(16)
    moi = {"ten_dang_nhap": ten, "vai_tro": vai_tro, "cong_ty_ma": cong_ty_ma, "muoi": muoi, "lan": PBKDF2_LAN,
           "bam": bam_mat_khau(mat_khau, muoi)}
    with QL_LOCK:
        ds = [t for t in doc_tai_khoan() if t["ten_dang_nhap"].lower() != ten.lower()]
        ds.append(moi)
        ghi_tai_khoan(ds)
    return moi


def xac_thuc(ten, mat_khau):
    """Trả về tài khoản nếu đúng. Luôn băm một lần dù tên không tồn tại để thời gian không lộ tên nào có thật."""
    tk = next((t for t in doc_tai_khoan() if t["ten_dang_nhap"].lower() == ten.strip().lower()), None)
    h = bam_mat_khau(mat_khau, tk["muoi"] if tk else "00" * 16, tk["lan"] if tk else PBKDF2_LAN)
    dung = hmac.compare_digest(h, tk["bam"] if tk else "0" * 64)
    return tk if (tk and dung) else None


def tao_phien(tk):
    token = secrets.token_urlsafe(32)
    with QL_LOCK:
        now = time.monotonic()
        for k in [k for k, v in PHIEN.items() if v["het"] < now]:
            del PHIEN[k]
        PHIEN[token] = {"tk": tk["ten_dang_nhap"], "vai_tro": tk.get("vai_tro", "cong_ty"), "cty": tk.get("cong_ty_ma"),
                        "het": now + PHIEN_GIAY}
    return token


def lay_phien(token, gia_han=True):
    """Phiên còn hạn (và gia hạn thêm nếu gia_han) hoặc None."""
    if not token:
        return None
    with QL_LOCK:
        p = PHIEN.get(token)
        if not p:
            return None
        now = time.monotonic()
        if p["het"] < now:
            del PHIEN[token]
            return None
        if gia_han:
            p["het"] = now + PHIEN_GIAY
        return dict(p)


def huy_phien(token):
    with QL_LOCK:
        PHIEN.pop(token, None)


def con_bi_khoa(ip, ten):
    now = time.monotonic()
    with QL_LOCK:
        return max((max(0, THU_SAI.get(k, [0, 0])[1] - now) for k in ((ip, ten.lower()), (ip, "*"))), default=0)


def ghi_dang_nhap_sai(ip, ten):
    now = time.monotonic()
    with QL_LOCK:
        for k, han_muc in (((ip, ten.lower()), SAI_TOI_DA), ((ip, "*"), SAI_TOI_DA * 4)):
            n, khoa = THU_SAI.get(k, [0, 0])
            n = 0 if khoa and khoa < now else n
            n += 1
            THU_SAI[k] = [n, now + KHOA_GIAY if n >= han_muc else 0]
            if n >= han_muc:
                THU_SAI[k][0] = 0


def xoa_dang_nhap_sai(ip, ten):
    with QL_LOCK:
        THU_SAI.pop((ip, ten.lower()), None)


def ban_ghi_cong_ty(cty_ma):
    """Danh sách tối thiểu cho công ty: không có CCCD đầy đủ, SĐT, địa chỉ, tiền sử."""
    out = []
    xn, vao_oh = doc_xac_nhan(), lan_vao_oh()
    for r in doc_db().get("khai_bao", []):
        if (r.get("cong_ty") or {}).get("ma") != cty_ma:
            continue
        cn, gt = r.get("ca_nhan") or {}, r.get("giay_to") or {}
        e = xn_cua(r, xn) or {}
        out.append({"id": r.get("ma", ""), "ho_ten": cn.get("ho_ten", ""), "gioi_tinh": cn.get("gioi_tinh", ""),
                    "ngay_sinh": cn.get("ngay_sinh", ""), "cccd4": str(gt.get("cccd", ""))[-4:],
                    "thoi_gian_gui": r.get("thoi_gian_gui", ""), "dot_kham": r.get("dot_kham", ""),
                    "xac_nhan": trang_thai_xn(r, xn), "goi": goi_cua(r, xn), "xac_nhan_luc": e.get("thoi_gian"),
                    "khoa": bool(da_vao_oh_cua(r, vao_oh))})                 # đã vào OH: công ty không tự đổi được
    return out


def _xml(s):
    s = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", str(s))
    return s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def tao_xlsx(tieu_de, dong, ten_sheet="Danh sách", do_rong=None):
    """Tạo file .xlsx tối giản bằng thư viện chuẩn (zipfile). Mọi ô là chuỗi hoặc số; không có công thức."""
    def cot(i):
        return chr(65 + i)

    hang = []
    for r, row in enumerate([tieu_de] + dong, 1):
        o = []
        for c, v in enumerate(row):
            kieu = ' s="1"' if r == 1 else ""
            if isinstance(v, (int, float)) and not isinstance(v, bool):
                o.append(f'<c r="{cot(c)}{r}"{kieu}><v>{v}</v></c>')
            else:
                o.append(f'<c r="{cot(c)}{r}"{kieu} t="inlineStr"><is><t xml:space="preserve">{_xml(v)}</t></is></c>')
        hang.append(f'<row r="{r}">{"".join(o)}</row>')
    do_rong = do_rong or [6, 34, 12, 14, 22, 20]
    cols = "".join(f'<col min="{i + 1}" max="{i + 1}" width="{w}" customWidth="1"/>' for i, w in enumerate(do_rong[:len(tieu_de)]))
    ns = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
    files = {
        "[Content_Types].xml": '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>',
        "_rels/.rels": '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>',
        "xl/workbook.xml": f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook {ns} xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="{_xml(ten_sheet)}" sheetId="1" r:id="rId1"/></sheets></workbook>',
        "xl/_rels/workbook.xml.rels": '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>',
        "xl/styles.xml": f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet {ns}><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>',
        "xl/worksheets/sheet1.xml": f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet {ns}><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><cols>{cols}</cols><sheetData>{"".join(hang)}</sheetData></worksheet>',
    }
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        for ten, nd in files.items():
            z.writestr(ten, nd)
    return buf.getvalue()


def _ngay_vn(iso):
    return f"{iso[8:10]}/{iso[5:7]}/{iso[0:4]}" if len(iso) >= 10 else iso


def _gio_vn(iso):
    return f"{_ngay_vn(iso)} {iso[11:16]}" if len(iso) >= 16 else iso


# ---------------------------------------------------------------- bệnh viện: xuất danh sách cho RPA
# File này chứa ĐỦ CCCD và số điện thoại (RPA cần để nhập OH) nên chỉ tài khoản bệnh viện mới tạo được.
# Không đưa tiền sử bệnh vào file.

WEB_BUNG = BASE / "web bung"
NHAT_KY_XUAT = DATA / "nhat_ky_xuat.jsonl"     # ai xuất, lúc nào, mã nào (không chứa thông tin cá nhân)
BV_TU_XA = False                               # True: cho tài khoản bệnh viện đăng nhập từ máy khác
CHO_XAC_NHAN = {}                              # lan_id -> bản ghi nhật ký chờ trình duyệt báo đã lưu xong
XUAT_LOCK = threading.Lock()
_mod = {}


def mo_dun_xuat():
    """tools/xuat_cho_rpa.py: định dạng cột đúng như RPA đọc (dùng chung, tránh lệch giữa hai nơi)."""
    if "xuat" not in _mod:
        spec = importlib.util.spec_from_file_location("ksk_xuat", BASE / "tools" / "xuat_cho_rpa.py")
        m = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(m)
        _mod["xuat"] = m
    return _mod["xuat"]


def luat_rpa():
    """(ohdemo_record, ReviewRequired) của RPA để báo trước dòng RPA sẽ từ chối; None nếu thiếu openpyxl."""
    if "rpa" not in _mod:
        try:
            sys.path.insert(0, str(BASE / "RPA"))
            from shared.excel import ohdemo_record
            from shared.identity import ReviewRequired
            _mod["rpa"] = (ohdemo_record, ReviewRequired)
        except Exception:
            _mod["rpa"] = None
    return _mod["rpa"]


def van_de_rpa(rec):
    """Lý do RPA sẽ không nhập trọn dòng này (None = sẵn sàng)."""
    x = mo_dun_xuat()
    try:
        row = dict(zip(x.HEADER, x.dong(rec, "Việt Nam")))
    except (KeyError, ValueError, AttributeError, TypeError):
        return "Bản khai thiếu dữ liệu bắt buộc"
    luat = luat_rpa()
    if luat:
        ohdemo_record, ReviewRequired = luat
        try:
            r = ohdemo_record({"values": row})
        except ReviewRequired as e:
            return str(e)
        parts = r["address_parts"]
        return None if parts and parts[1] else "Địa chỉ: RPA không tách được Phường/Xã"
    if not row["Business Phone Number"]:
        return "Thiếu số điện thoại"
    return None


def lan_xuat_gan_nhat():
    """{mã khai báo: thời điểm xuất gần nhất} từ nhật ký xuất."""
    out = {}
    try:
        with open(NHAT_KY_XUAT, encoding="utf-8") as f:
            for line in f:
                try:
                    j = json.loads(line)
                except ValueError:
                    continue
                for ma in j.get("ids", []):
                    out[ma] = j.get("thoi_gian", "")
    except FileNotFoundError:
        pass
    return out


def ghi_nhat_ky_xuat(muc):
    with XUAT_LOCK:
        NHAT_KY_XUAT.parent.mkdir(parents=True, exist_ok=True)
        with open(NHAT_KY_XUAT, "a", encoding="utf-8") as f:
            f.write(json.dumps(muc, ensure_ascii=False) + "\n")


def che_sdt(sdt):
    s = str(sdt or "")
    return f"{s[:3]}****{s[-3:]}" if len(s) >= 7 else ""


def ngay_hop_le(v):
    if isinstance(v, str) and re.fullmatch(r"\d{4}-\d{2}-\d{2}", v):
        try:
            datetime.strptime(v, "%Y-%m-%d")
            return v
        except ValueError:
            pass
    return None


# ---------------------------------------------------------------- công ty xác nhận danh sách và lên gói khám
# Người khai báo xong ở trạng thái "chờ công ty xác nhận". Quản lý công ty xác nhận từng người kèm gói khám (một gói chung,
# có thể nâng gói cho vài người) hoặc loại khỏi danh sách. Bệnh viện chỉ thấy gói khám, đưa vào OH, in phiếu, xuất Excel
# và kiosk chỉ in cho người ĐÃ XÁC NHẬN; người bị loại không hiện ở bệnh viện.
# data/xac_nhan.json (cạnh file khai báo): {mã: {"trang_thai": "xac_nhan"|"loai", "goi", "cong_ty", "tai_khoan", "thoi_gian"}}

XN_LOCK = threading.Lock()
XN_TRANG_THAI = ("xac_nhan", "loai", "cho")


def xn_file():
    return DB_FILE.with_name("xac_nhan.json")


def doc_xac_nhan():
    try:
        d = json.loads(xn_file().read_text(encoding="utf-8"))
        return d if isinstance(d, dict) else {}
    except (FileNotFoundError, ValueError):
        return {}


def xn_cua(rec, xn=None):
    """Xác nhận còn hiệu lực của bản khai (bỏ qua nếu bản khai đã chuyển sang công ty khác sau khi xác nhận)."""
    e = (doc_xac_nhan() if xn is None else xn).get(rec.get("ma", ""))
    return e if e and e.get("cong_ty") == (rec.get("cong_ty") or {}).get("ma") else None


def trang_thai_xn(rec, xn=None):
    e = xn_cua(rec, xn)
    return e["trang_thai"] if e and e.get("trang_thai") in ("xac_nhan", "loai") else "cho"


def goi_cua(rec, xn=None):
    """Gói khám công ty đã xác nhận cho người này, hoặc None (chưa xác nhận / đã loại)."""
    e = xn_cua(rec, xn)
    return e["goi"] if e and e.get("trang_thai") == "xac_nhan" and e.get("goi") in GOI_KHAM else None


def da_vao_oh_cua(rec, vao_oh):
    t = vao_oh.get(rec.get("ma"))
    return t if t and t > ((rec.get("sua_lan_cuoi") or {}).get("thoi_gian") or "") else None


def luu_xac_nhan(cty_ma, tai_khoan, muc):
    """muc: [{"ma", "trang_thai": "xac_nhan"|"loai"|"cho", "goi"}] của công ty `cty_ma`.
    Người đã đưa vào OH không đổi được trạng thái/gói (phải liên hệ bệnh viện). Trả (số người thay đổi, lỗi)."""
    if not isinstance(muc, list) or not muc or len(muc) > 20000:
        return 0, "Danh sách xác nhận không hợp lệ"
    theo_ma = {r.get("ma"): r for r in doc_db().get("khai_bao", []) if (r.get("cong_ty") or {}).get("ma") == cty_ma}
    vao_oh = lan_vao_oh()
    now = datetime.now().astimezone().isoformat(timespec="seconds")
    with XN_LOCK:
        xn = doc_xac_nhan()
        doi, khoa = [], []
        for m in muc:
            if not isinstance(m, dict):
                return 0, "Danh sách xác nhận không hợp lệ"
            ma, tt, goi = m.get("ma"), m.get("trang_thai"), m.get("goi")
            rec = theo_ma.get(ma)
            if not rec:
                return 0, f"Mã {ma} không thuộc công ty này"
            if tt not in XN_TRANG_THAI or (tt == "xac_nhan" and goi not in GOI_KHAM):
                return 0, f"Trạng thái hoặc gói khám của {ma} không hợp lệ"
            cu = (trang_thai_xn(rec, xn), goi_cua(rec, xn))
            moi = (tt, goi if tt == "xac_nhan" else None)
            if cu == moi:
                continue
            if da_vao_oh_cua(rec, vao_oh):
                khoa.append(ma)
                continue
            doi.append((ma, moi))
        if khoa:
            return 0, ("Không đổi được người đã được bệnh viện đưa vào OH: " + ", ".join(khoa[:10])
                       + ("…" if len(khoa) > 10 else "") + ". Vui lòng liên hệ bệnh viện.")
        for ma, (tt, goi) in doi:
            if tt == "cho":
                xn.pop(ma, None)
            else:
                xn[ma] = {"trang_thai": tt, "goi": goi, "cong_ty": cty_ma, "tai_khoan": tai_khoan, "thoi_gian": now}
        if doi:
            tam = xn_file().with_suffix(".json.tmp")
            tam.write_text(json.dumps(xn, ensure_ascii=False, indent=1), encoding="utf-8")
            os.replace(tam, xn_file())
            with open(DB_FILE.with_name("nhat_ky_xac_nhan.jsonl"), "a", encoding="utf-8") as fh:     # không ghi tên, CCCD
                for ma, (tt, goi) in doi:
                    fh.write(json.dumps({"thoi_gian": now, "tai_khoan": tai_khoan, "cong_ty": cty_ma, "ma": ma,
                                         "trang_thai": tt, "goi": goi}, ensure_ascii=False) + "\n")
    return len(doi), None


def dong_benh_vien(r, da_xuat, da_vao_oh=None, xn=None):
    """Một dòng cho trang bệnh viện: CCCD và số điện thoại đã che; không có tiền sử bệnh."""
    cn, gt = r.get("ca_nhan") or {}, r.get("giay_to") or {}
    return {"id": r.get("ma", ""), "cong_ty_ma": (r.get("cong_ty") or {}).get("ma", ""),
            "cong_ty_ten": (r.get("cong_ty") or {}).get("ten", ""),
            "ho_ten": cn.get("ho_ten", ""), "gioi_tinh": cn.get("gioi_tinh", ""), "ngay_sinh": cn.get("ngay_sinh", ""),
            "cccd4": str(gt.get("cccd", ""))[-4:], "sdt_che": che_sdt(cn.get("so_dien_thoai")),
            "thoi_gian_gui": r.get("thoi_gian_gui", ""), "van_de": van_de_rpa(r), "da_xuat": da_xuat.get(r.get("ma")),
            "da_vao_oh": (lambda t: t if t and t > ((r.get("sua_lan_cuoi") or {}).get("thoi_gian") or "") else None)(
                da_vao_oh.get(r.get("ma")) if da_vao_oh else None),
            "sua_lan_cuoi": (r.get("sua_lan_cuoi") or {}).get("thoi_gian"),
            "goi": goi_cua(r, xn), "xac_nhan": trang_thai_xn(r, xn),                # gói chỉ có khi công ty đã xác nhận
            "bao_sai": bao_sai().get(r.get("ma"))}


def du_lieu_benh_vien(ngay=None):
    cfg = doc_cau_hinh()
    tat_ca = doc_db().get("khai_bao", [])
    theo_ngay = {}
    for r in tat_ca:
        d = str(r.get("thoi_gian_gui", ""))[:10]
        if d:
            theo_ngay[d] = theo_ngay.get(d, 0) + 1
    ngay = ngay_hop_le(ngay) or (max(theo_ngay) if theo_ngay else date.today().isoformat())
    da_xuat = lan_xuat_gan_nhat()
    vao_oh = lan_vao_oh()
    xn = doc_xac_nhan()
    rows = [dong_benh_vien(r, da_xuat, vao_oh, xn) for r in tat_ca
            if str(r.get("thoi_gian_gui", ""))[:10] == ngay and trang_thai_xn(r, xn) != "loai"]       # người bị công ty loại: không hiện
    ds = [{"ma": c["ma"], "ten": c["ten"], "so": sum(x["cong_ty_ma"] == c["ma"] for x in rows)} for c in cfg["cong_ty"]]
    biet = {c["ma"] for c in ds}
    for ma in sorted({x["cong_ty_ma"] for x in rows} - biet):   # công ty đã bị bỏ khỏi cấu hình nhưng vẫn có bản khai
        ds.append({"ma": ma, "ten": ma or "(không rõ)", "so": sum(x["cong_ty_ma"] == ma for x in rows)})
    return {"ngay": ngay, "ngay_co_du_lieu": [{"ngay": d, "so": n} for d, n in sorted(theo_ngay.items(), reverse=True)[:7]],
            "cong_ty": ds, "ban_ghi": rows, "thu_muc_mac_dinh": f"{WEB_BUNG.name}\\{date.today():%d-%m-%Y}"}


def tao_file_rpa(ngay, cong_ty_chon):
    """Mỗi công ty một file. Trả về [(mã công ty, tên file, nội dung bytes, [mã khai báo])]."""
    x = mo_dun_xuat()
    tat_ca = doc_db().get("khai_bao", [])
    xn = doc_xac_nhan()
    now = datetime.now()
    out = []
    for ma in cong_ty_chon:
        recs = [r for r in tat_ca if (r.get("cong_ty") or {}).get("ma") == ma and str(r.get("thoi_gian_gui", ""))[:10] == ngay
                and goi_cua(r, xn)]                                  # chỉ người công ty đã xác nhận
        recs.sort(key=lambda r: str(r.get("thoi_gian_gui", "")))
        dong, ids = [], []
        for r in recs:
            try:
                dong.append(x.dong(r, "Việt Nam"))
                ids.append(r.get("ma", ""))
            except (KeyError, ValueError, AttributeError, TypeError):
                continue   # bản khai hỏng: trang đã báo "thiếu dữ liệu bắt buộc"
        if not dong:
            continue
        an_toan = re.sub(r"[^A-Za-z0-9-]", "", ma) or "CTY"
        ten = f"DS_app_{an_toan}_{ngay[8:10]}{ngay[5:7]}{ngay[0:4]}_{now:%H%M%S}.xlsx"
        data = tao_xlsx(x.HEADER, dong, "Sheet1", do_rong=[12, 8, 16, 18, 16, 14, 8, 50, 20, 12, 18, 16, 16, 16])
        out.append((ma, ten, data, ids))
    return out


def luu_vao_web_bung(files):
    """Ghi các file vào web bung/<hôm nay>/ (ghi file tạm rồi đổi tên). Không ghi đè file đã có."""
    folder = WEB_BUNG / date.today().strftime("%d-%m-%Y")
    folder.mkdir(parents=True, exist_ok=True)
    ket_qua = []
    for ma, ten, data, ids in files:
        path, n = folder / ten, 1
        while path.exists():
            n += 1
            path = folder / f"{Path(ten).stem}_{n}.xlsx"
        tmp = path.with_name("~" + path.name + ".tmp")
        tmp.write_bytes(data)
        os.replace(tmp, path)
        ket_qua.append((ma, path, ids))
    return folder, ket_qua


# ---------------------------------------------------------------- "Tạo danh sách": đưa thẳng vào OH bằng RPA
# Server chỉ chuẩn bị dữ liệu và theo dõi; tools/rpa_web.py (tiến trình riêng) điều khiển OH. Mỗi lúc một lượt.

OH_WORKER = BASE / "tools" / "rpa_web.py"
NHAT_KY_OH = DATA / "nhat_ky_oh.jsonl"      # ai đưa, lúc nào, mã nào, PID, kết quả (không có tên, CCCD, số điện thoại)
OH_CHO_NOI = 40                             # giây chờ tiến trình RPA nối được với OH
LUOT = None                                 # lượt đang chạy hoặc vừa xong (chỉ trong bộ nhớ)
LUOT_LOCK = threading.Lock()
DA_VAO_OH = ("tao", "cap_nhat", "khong_doi", "can_dien")     # đã có hồ sơ trên OH
LOAI_THEO_CHU = (("Đang xử lý", "dang"), ("Đã tạo", "tao"), ("Đã cập nhật", "cap_nhat"), ("Không đổi", "khong_doi"),
                 ("Cần điền tay", "can_dien"), ("Đã dừng", "dung"), ("Lỗi", "loi"))


def lan_vao_oh():
    """{mã khai báo: lần gần nhất RPA đưa được vào OH} theo nhật ký."""
    out = {}
    try:
        with open(NHAT_KY_OH, encoding="utf-8") as f:
            for line in f:
                try:
                    j = json.loads(line)
                except ValueError:
                    continue
                if j.get("ket_qua") in DA_VAO_OH:
                    out[j.get("ma")] = j.get("thoi_gian", "")
    except FileNotFoundError:
        pass
    return out


def chuan_bi_oh(ngay, cong_ty_chon, bo_qua_da_vao):
    """(header, dòng gửi cho RPA, dòng hiển thị). Thứ tự: theo công ty trong cấu hình rồi theo giờ gửi."""
    x = mo_dun_xuat()
    thu_tu = {c["ma"]: i for i, c in enumerate(doc_cau_hinh()["cong_ty"])}
    ma_cty = lambda r: (r.get("cong_ty") or {}).get("ma")
    xn = doc_xac_nhan()
    recs = [r for r in doc_db().get("khai_bao", []) if ma_cty(r) in cong_ty_chon and str(r.get("thoi_gian_gui", ""))[:10] == ngay
            and goi_cua(r, xn)]                                       # chỉ người công ty đã xác nhận
    recs.sort(key=lambda r: (thu_tu.get(ma_cty(r), 999), str(ma_cty(r)), str(r.get("thoi_gian_gui", ""))))
    da_vao = lan_vao_oh() if bo_qua_da_vao else {}
    gui_di, hien = [], []
    for r in recs:
        ma = r.get("ma", "")
        if ma in da_vao and da_vao[ma] > ((r.get("sua_lan_cuoi") or {}).get("thoi_gian") or ""):
            continue                                              # đã vào OH và không sửa gì sau đó
        muc = {"ma": ma, "ho_ten": (r.get("ca_nhan") or {}).get("ho_ten", ""), "cong_ty": (r.get("cong_ty") or {}).get("ten", ""),
               "loai": "cho", "chi_tiet": ""}
        try:
            values = {k: str(v) for k, v in zip(x.HEADER, x.dong(r, "Việt Nam"))}
        except (KeyError, ValueError, AttributeError, TypeError):
            muc.update(loai="loi", chi_tiet="Bản khai thiếu dữ liệu bắt buộc; không đưa vào OH")
        else:
            gui_di.append({"ma": ma, "line": len(gui_di) + 2, "values": values})
        hien.append(muc)
    return x.HEADER, gui_di, hien


def luot_cong_khai():
    """Trạng thái lượt chạy cho trang bệnh viện (không gồm tiến trình)."""
    with LUOT_LOCK:
        if not LUOT:
            return None
        return json.loads(json.dumps({k: v for k, v in LUOT.items() if not k.startswith("_")}, ensure_ascii=False))


def _ghi_ket_qua_oh(luot, muc):
    m = re.search(r"PID (\w+)", muc["chi_tiet"])
    dong = {"thoi_gian": datetime.now().astimezone().isoformat(timespec="seconds"), "tai_khoan": luot["tai_khoan"], "lan_id": luot["id"],
            "ma": muc["ma"], "ket_qua": muc["loai"], "pid": m.group(1) if m else None}
    NHAT_KY_OH.parent.mkdir(parents=True, exist_ok=True)
    with open(NHAT_KY_OH, "a", encoding="utf-8") as f:
        f.write(json.dumps(dong, ensure_ascii=False) + "\n")


def _theo_doi_rpa(luot, proc, tin_dau):
    """Luồng đọc kết quả từ tiến trình RPA."""
    for line in proc.stdout:
        try:
            tin = json.loads(line)
            su_kien = tin["su_kien"]
        except (ValueError, KeyError, TypeError):
            continue
        with LUOT_LOCK:
            if su_kien == "san_sang":
                luot.update(trang_thai="dang_chay", _da_noi=True)
            elif su_kien == "dong":
                muc = next((d for d in luot["dong"] if d["ma"] == tin.get("ma")), None)
                if muc:
                    chu = str(tin.get("trang_thai", ""))
                    muc["loai"] = next((l for dau, l in LOAI_THEO_CHU if chu.startswith(dau)), "loi")
                    muc["chi_tiet"] = chu
                    if muc["loai"] not in ("dang", "dung"):
                        try:
                            _ghi_ket_qua_oh(luot, muc)
                        except OSError:
                            pass
            elif su_kien == "xong":
                luot.update(trang_thai="xong", ds_loi=tin.get("ds_loi"))
            elif su_kien == "loi":
                luot.update(trang_thai="loi", thong_bao=str(tin.get("loi", "Lỗi không rõ")))
        tin_dau.set()
    proc.wait()
    with LUOT_LOCK:
        if luot["trang_thai"] in ("dang_noi", "dang_chay"):
            luot.update(trang_thai="loi", thong_bao="Tiến trình RPA dừng bất thường. Kiểm tra người đang xử lý trên OH rồi chạy lại.")
        for d in luot["dong"]:
            if d["loai"] in ("cho", "dang"):
                d.update(loai="dung", chi_tiet="Chưa xử lý xong")
    tin_dau.set()


GIAY_MOI_O = None                           # --rpa-giay-moi-o: ghi đè cấu hình (ví dụ 0 khi kiểm thử)


def giay_moi_o():
    """Tốc độ điền của RPA: mỗi ô (ghi chữ / chọn mục) trên OH kéo dài ít nhất bấy nhiêu giây (cau_hinh.json "rpa_giay_moi_o";
    0 hoặc không có = nhanh nhất). Giới hạn 0–5 giây."""
    try:
        gt = GIAY_MOI_O if GIAY_MOI_O is not None else doc_cau_hinh().get("rpa_giay_moi_o")
        return max(0.0, min(5.0, float(gt or 0)))
    except (TypeError, ValueError):
        return 0.0


def bat_dau_rpa(tai_khoan, ngay, cong_ty_chon, bo_qua_da_vao):
    """Mở tiến trình RPA và chờ nó nối được với OH. Trả (mã HTTP, dữ liệu)."""
    global LUOT
    header, gui_di, hien = chuan_bi_oh(ngay, cong_ty_chon, bo_qua_da_vao)
    if not gui_di:
        return HTTPStatus.BAD_REQUEST, {"loi": "Không có ai để đưa vào OH (chưa được công ty xác nhận, đã vào OH hết, hoặc bản khai thiếu dữ liệu)."}
    now = datetime.now()
    luot = {"id": secrets.token_urlsafe(9), "trang_thai": "dang_noi", "ngay": ngay, "bat_dau": now.astimezone().isoformat(timespec="seconds"),
            "tai_khoan": tai_khoan, "dong": hien, "thong_bao": "", "ds_loi": None, "yeu_cau_dung": False}
    with LUOT_LOCK:
        if LUOT and LUOT["trang_thai"] in ("dang_noi", "dang_chay"):
            return HTTPStatus.CONFLICT, {"loi": "RPA đang chạy một danh sách khác. Chờ xong hoặc bấm Dừng."}
        truoc, LUOT = LUOT, luot
    viec = {"header": header, "rows": gui_di, "folder": str(WEB_BUNG / date.today().strftime("%d-%m-%Y")),
            "file_name": f"DS_app_OH_{ngay[8:10]}{ngay[5:7]}{ngay[0:4]}_{now:%H%M%S}.xlsx",   # tên lượt chạy, không tạo file này
            "giay_moi_o": giay_moi_o()}
    tin_dau = threading.Event()
    try:
        proc = subprocess.Popen([sys.executable, "-I", str(OH_WORKER)], stdin=subprocess.PIPE, stdout=subprocess.PIPE, stderr=subprocess.DEVNULL,
                                encoding="utf-8", creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
        proc.stdin.write(json.dumps(viec, ensure_ascii=False) + "\n")
        proc.stdin.flush()
    except OSError as e:
        with LUOT_LOCK:
            LUOT = truoc
        return HTTPStatus.INTERNAL_SERVER_ERROR, {"loi": f"Không mở được tiến trình RPA: {e}"}
    luot["_proc"] = proc
    threading.Thread(target=_theo_doi_rpa, args=(luot, proc, tin_dau), daemon=True).start()
    xong = tin_dau.wait(OH_CHO_NOI)                          # tin đầu tiên: "san_sang" hoặc "loi"
    with LUOT_LOCK:
        da_noi, thong_bao = luot.get("_da_noi", False), luot["thong_bao"]
    if not da_noi:                                           # không bắt đầu được: bỏ lượt này, giữ kết quả lượt trước
        proc.kill()
        with LUOT_LOCK:
            LUOT = truoc
        return HTTPStatus.UNPROCESSABLE_ENTITY, {"loi": thong_bao if xong and thong_bao else f"Không nối được với OH sau {OH_CHO_NOI} giây."}
    return HTTPStatus.OK, {"luot": luot_cong_khai()}


MA_LOI = [   # (chữ có trong lý do, mã lỗi, nhóm) — theo thứ tự ưu tiên
    ("Cửa sổ OH đã đóng", "OH-DONG", "OH"), ("Mất kết nối", "OH-DONG", "OH"), ("Hết thời gian chờ", "OH-CHO", "OH"),
    ("Không điều khiển được", "OH-LOI", "OH"), ("Lỗi khi điều khiển OH", "OH-LOI", "OH"), ("Kết quả tìm kiếm không phải", "OH-THAO-TAC", "OH"),
    ("cùng tên và năm sinh", "TRUNG-HO-SO", "Hồ sơ trùng"), ("cùng họ tên và năm sinh", "TRUNG-HO-SO", "Hồ sơ trùng"),
    ("Trùng tên và số điện thoại", "TRUNG-HO-SO", "Hồ sơ trùng"), ("không khớp", "LECH-DU-LIEU", "Dữ liệu sau khi lưu lệch"),
    ("Số điện thoại", "SO-DIEN-THOAI", "Số điện thoại"), ("Ngày sinh", "NGAY-SINH", "Ngày sinh"), ("Giới tính", "GIOI-TINH", "Giới tính"),
    ("Thiếu họ", "HO-TEN", "Họ tên"), ("ký tự không hợp lệ", "HO-TEN", "Họ tên"), ("Phường/Xã", "DIA-CHI", "Địa chỉ"),
    ("Địa chỉ", "DIA-CHI", "Địa chỉ"), ("Nationality", "QUOC-TICH", "Quốc tịch"), ("Title", "DANH-XUNG", "Danh xưng"),
    ("Bản khai thiếu dữ liệu", "BAN-KHAI", "Bản khai thiếu dữ liệu"), ("Đã dừng", "DA-DUNG", "Đã dừng giữa chừng"),
]
TEN_LOAI = {"loi": "Lỗi", "can_dien": "Cần điền tay"}


def ma_loi(ly_do):
    for chu, ma, nhom in MA_LOI:
        if chu.casefold() in ly_do.casefold():
            return ma, nhom
    return "KHAC", "Khác"


def excel_loi_oh(lan_id):
    """(tên file, bytes) danh sách Lỗi / Cần điền tay của lượt chạy, hoặc None."""
    with LUOT_LOCK:
        if not LUOT or LUOT["id"] != lan_id:
            return None
        ngay = LUOT["ngay"]
        dong = [dict(d) for d in LUOT["dong"] if d["loai"] in TEN_LOAI]
    if not dong:
        return None
    ra = []
    for i, d in enumerate(dong, 1):
        ly_do = re.sub(r"^(Lỗi|Cần điền tay) · ", "", d["chi_tiet"] or "")
        m = re.search(r"PID (\w+)", ly_do)
        ma, nhom = ma_loi(ly_do)
        r = tim_ban_ghi(d["ma"]) or {}
        cn, gt = r.get("ca_nhan") or {}, r.get("giay_to") or {}
        tt = gt.get("thuong_tru") or {}
        ra.append([i, d["ma"], ma, nhom, TEN_LOAI[d["loai"]], ly_do, m.group(1) if m else "", cn.get("ho_ten", d["ho_ten"]), d["cong_ty"],
                   cn.get("gioi_tinh", ""), _ngay_vn(cn.get("ngay_sinh", "")), str(gt.get("cccd", "")), str(cn.get("so_dien_thoai", "")),
                   ", ".join(x for x in (tt.get("so_nha_duong"), tt.get("phuong_xa"), tt.get("tinh")) if x)])
    tieu_de = ["STT", "Mã đăng ký", "Mã lỗi", "Nhóm lỗi", "Trạng thái", "Lý do", "PID (nếu có)", "Họ và tên", "Công ty",
               "Giới tính", "Ngày sinh", "Số CCCD", "Số điện thoại", "Địa chỉ thường trú"]
    data = tao_xlsx(tieu_de, ra, "ds lỗi OH", do_rong=[6, 12, 16, 22, 14, 60, 13, 26, 16, 10, 12, 16, 14, 50])
    return f"ds_loi_OH_{ngay[8:10]}{ngay[5:7]}{ngay[0:4]}_{datetime.now():%H%M%S}.xlsx", data


def dung_rpa():
    with LUOT_LOCK:
        if not LUOT or LUOT["trang_thai"] not in ("dang_noi", "dang_chay"):
            return False
        LUOT["yeu_cau_dung"] = True
        proc = LUOT.get("_proc")
    try:
        proc.stdin.write("dung\n")
        proc.stdin.flush()
    except (OSError, ValueError, AttributeError):
        pass
    return True


# ---------------------------------------------------------------- mã khai báo: tìm, quét mã vạch, in phiếu khám

GOI_KHAM = {"coban": "Gói cơ bản", "tieuchuan": "Gói tiêu chuẩn"}
KHONG_MO_FILE = False                     # True (khi kiểm thử): tạo phiếu / file lỗi nhưng không mở Word, Excel


def mo_excel_phong_to(tep):
    """Mở file trong Excel trên máy này, cửa sổ phóng to toàn màn hình và đưa lên trước. True nếu mở được."""
    try:
        import pythoncom
        import win32com.client
        import win32con
        import win32gui
    except ImportError:
        return False
    pythoncom.CoInitialize()
    try:
        xl = win32com.client.Dispatch("Excel.Application")
        xl.Visible = True
        wb = xl.Workbooks.Open(str(tep))
        xl.WindowState = -4137                             # xlMaximized: cửa sổ Excel
        wb.Windows(1).WindowState = -4137                  # và cửa sổ của file trong Excel
        h = int(xl.Hwnd)
        win32gui.ShowWindow(h, win32con.SW_MAXIMIZE)
        try:                                               # Windows chỉ cho đổi cửa sổ trước khi vừa có thao tác bàn phím
            import ctypes
            ctypes.windll.user32.keybd_event(0x12, 0, 0, 0)
            ctypes.windll.user32.keybd_event(0x12, 0, 2, 0)
            win32gui.SetForegroundWindow(h)
        except Exception:
            pass
        return True
    except Exception:
        return False
    finally:
        xl = wb = None
        pythoncom.CoUninitialize()
QUET = {"seq": 0, "ma": None}             # mã quét gần nhất (chỉ trong bộ nhớ)
QUET_LOCK = threading.Lock()


def chuan_ma(v):
    """'ks 4', 'KS-0004', '0004' -> 'KS-0004' (theo tien_to_ma); không đúng dạng thì None."""
    tien_to = str(doc_cau_hinh().get("tien_to_ma", "KS")).upper()
    t = re.sub(r"\s", "", str(v or "")).upper()[:20]
    m = re.fullmatch(r"(?:%s-?)?(\d{1,8})" % re.escape(tien_to), t)
    return f"{tien_to}-{int(m.group(1)):04d}" if m else None


def tim_ban_ghi(ma):
    return next((r for r in doc_db().get("khai_bao", []) if r.get("ma") == ma), None)


def nhan_quet(v):
    """Ghi nhận một lần quét (từ điện thoại hoặc giả lập). Trả mã đã chuẩn hóa hoặc None."""
    ma = chuan_ma(v)
    if ma:
        with QUET_LOCK:
            QUET["seq"] += 1
            QUET["ma"] = ma
    return ma


def mo_dun_phieu():
    """In_Phieu/fill.py: cùng form, cùng cách điền như khi quét CCCD trong In_Phieu."""
    if "phieu" not in _mod:
        for thu_muc in (BASE / "RPA", BASE / "In_Phieu"):
            if str(thu_muc) not in sys.path:
                sys.path.insert(0, str(thu_muc))
        import fill
        _mod["phieu"] = fill
    return _mod["phieu"]


def pid_oh(ma):
    """PID gần nhất RPA nhận được từ OH cho mã khai báo này (theo nhật ký "Tạo danh sách"); chưa có thì rỗng."""
    pid = ""
    try:
        with open(NHAT_KY_OH, encoding="utf-8") as f:
            for line in f:
                try:
                    j = json.loads(line)
                except ValueError:
                    continue
                if j.get("ma") == ma and j.get("pid") and j.get("ket_qua") in DA_VAO_OH:
                    pid = str(j["pid"])
    except FileNotFoundError:
        pass
    return pid


def mo_dun_dien_phieu():
    if "dien" not in _mod:
        spec = importlib.util.spec_from_file_location("ksk_dien_phieu", BASE / "tools" / "dien_phieu.py")
        m = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(m)
        _mod["dien"] = m
    return _mod["dien"]


def tao_phieu(rec, goi):
    """Điền form Word cho một bản khai báo. Trả (đường dẫn file, tên form). Ném ValueError nếu thiếu dữ liệu."""
    fill = mo_dun_phieu()
    x = mo_dun_xuat()
    sach = lambda t: re.sub(r"[\x00-\x1f]", " ", str(t or "")).strip()
    try:
        row_values = {k: sach(v) for k, v in zip(x.HEADER, x.dong(rec, "Việt Nam"))}
        cn, gt = rec["ca_nhan"], rec["giay_to"]
    except (KeyError, ValueError, AttributeError, TypeError):
        raise ValueError("Bản khai thiếu dữ liệu bắt buộc nên không in được phiếu")
    so = int(re.sub(r"\D", "", rec.get("ma", "")) or 0)
    row = {"line": so, "values": row_values}
    # Dữ liệu người khai đóng vai trò "thẻ CCCD" trong In_Phieu (họ tên, ngày sinh, giới tính, địa chỉ, số và ngày cấp).
    scan = {"cccd": sach(gt.get("cccd")), "old_id": "", "name": sach(cn.get("ho_ten")), "dob": sach(cn.get("ngay_sinh")),
            "sex": sach(cn.get("gioi_tinh")), "address": row_values["Patient Address"], "issued": sach(gt.get("ngay_cap"))}
    gioi = fill.sex_kind(scan["sex"])
    if not gioi:
        raise ValueError("Không xác định được giới tính nên không chọn được form")
    values = fill.build_values(row, scan)
    # Địa chỉ trên phiếu ("Nơi ở hiện tại") = nơi ở hiện tại đã khai (trùng thường trú nếu người khai chọn "Có"), giữ nguyên
    # tên tỉnh, xã/phường đã chọn. Không đưa qua bộ đổi địa chỉ của In_Phieu: nó so tên không dấu nên vài xã bị đổi nhầm
    # sang tên gần giống, ví dụ "Xã Đồng Tiến" thành "Phường Đông Tiến".
    bs = rec.get("bo_sung") or {}
    o = bs.get("noi_o_hien_tai") or gt.get("thuong_tru") or {}
    tinh, xa, so_nha = sach(o.get("tinh")), sach(o.get("phuong_xa")), sach(o.get("so_nha_duong"))
    if tinh and xa:
        values.update(TINH=tinh, PHUONG_XA=xa, P2_DIA_CHI=", ".join(p for p in (so_nha, xa, tinh) if p))
        values.pop("SO_NHA", None)
        if so_nha:
            values["SO_NHA"] = so_nha
    pid = pid_oh(rec.get("ma"))
    for tag, v in (("DAN_TOC", bs.get("dan_toc")), ("NGHE_NGHIEP", bs.get("nghe_nghiep")), ("PID", pid)):
        if sach(v):
            values[tag] = sach(v)
    if gt.get("noi_cap"):
        values["NOI_CAP"] = sach(gt["noi_cap"])          # app biết nơi cấp thật, không dùng giá trị mặc định của In_Phieu
    mau = fill.templates_dir() / fill.FORMS[(gioi, goi)]
    slug = re.sub(r"[^a-z0-9]+", "_", fill.fold(scan["name"])).strip("_")[:60]   # chỉ chữ/số: không thể thoát thư mục
    ra = WEB_BUNG / date.today().strftime("%d-%m-%Y") / "phieu_in" / f"{so:03d}_{slug or 'phieu'}.docx"
    try:
        fill.fill_docx(mau, ra, values)
    except PermissionError:                                  # phiếu cũ đang mở trong Word
        ra = ra.with_name(f"{ra.stem}_{datetime.now():%H%M%S}{ra.suffix}")
        fill.fill_docx(mau, ra, values)
    try:
        mo_dun_dien_phieu().dien(ra, rec, pid)               # tiền sử bệnh, PID trang 2
    except Exception:
        ra.unlink(missing_ok=True)                           # không để lại phiếu điền dở
        raise
    return ra, mau.name


# ---------------------------------------------------------------- kiosk tự phục vụ
# Khách quét mã vạch → xem 5 thông tin chính → tự in TRANG 1 của phiếu khám (danh mục phòng khám).
# Mã đăng ký là số liên tiếp nên kiosk che bớt CCCD, số điện thoại, số nhà (đổi bằng "kiosk_hien_day_du": true trong
# data/cau_hinh.json) và giới hạn số lần tra cứu.

KIOSK_FILE = DATA / "kiosk.json"             # mã ghép CỐ ĐỊNH cho máy kiosk ở máy khác (không đổi khi khởi động lại)
NHAT_KY_KIOSK = DATA / "nhat_ky_kiosk.jsonl"  # thời điểm, mã khai báo, máy kiosk, việc (in / báo sai)
BAO_SAI_FILE = DATA / "bao_sai.json"         # {mã khai báo: lúc khách báo thông tin chưa đúng}
KIOSK_LOCK = threading.Lock()                # mỗi lúc chỉ một lần xuất PDF bằng Word
KIOSK_TRA = {}                               # ip -> [thời điểm tra cứu gần đây]
KIOSK_GIOI_HAN = (15, 60)                     # tối đa 15 lần tra cứu / 60 giây mỗi máy


def ma_kiosk():
    try:
        m = json.loads(KIOSK_FILE.read_text(encoding="utf-8")).get("ma")
        if m:
            return m
    except (FileNotFoundError, ValueError, AttributeError):
        pass
    m = secrets.token_urlsafe(12)
    KIOSK_FILE.parent.mkdir(parents=True, exist_ok=True)
    KIOSK_FILE.write_text(json.dumps({"ma": m}), encoding="utf-8")
    return m


def kiosk_cho_phep(ip):
    now, (n, giay) = time.time(), KIOSK_GIOI_HAN
    with KIOSK_LOCK:
        ds = [t for t in KIOSK_TRA.get(ip, []) if now - t < giay]
        if len(ds) >= n:
            KIOSK_TRA[ip] = ds
            return False
        ds.append(now)
        KIOSK_TRA[ip] = ds
        return True


def _doc_json_file(p):
    try:
        d = json.loads(p.read_text(encoding="utf-8"))
        return d if isinstance(d, dict) else {}
    except (FileNotFoundError, ValueError):
        return {}


def bao_sai():
    return _doc_json_file(BAO_SAI_FILE)


def dat_bao_sai(ma, co):
    with KIOSK_LOCK:
        d = bao_sai()
        if co:
            d[ma] = datetime.now().astimezone().isoformat(timespec="seconds")
        else:
            d.pop(ma, None)
        BAO_SAI_FILE.parent.mkdir(parents=True, exist_ok=True)
        tam = BAO_SAI_FILE.with_suffix(".json.tmp")
        tam.write_text(json.dumps(d, ensure_ascii=False, indent=1), encoding="utf-8")
        os.replace(tam, BAO_SAI_FILE)


def ghi_kiosk(viec, ma, may):
    NHAT_KY_KIOSK.parent.mkdir(parents=True, exist_ok=True)
    with open(NHAT_KY_KIOSK, "a", encoding="utf-8") as f:
        f.write(json.dumps({"thoi_gian": datetime.now().astimezone().isoformat(timespec="seconds"), "viec": viec, "ma": ma, "may": may},
                           ensure_ascii=False) + "\n")


def lan_in_kiosk(ma):
    """Lần in gần nhất ở kiosk của mã này (hoặc rỗng)."""
    gan = ""
    try:
        with open(NHAT_KY_KIOSK, encoding="utf-8") as f:
            for line in f:
                try:
                    j = json.loads(line)
                except ValueError:
                    continue
                if j.get("ma") == ma and j.get("viec") == "in":
                    gan = j.get("thoi_gian", "")
    except FileNotFoundError:
        pass
    return gan


KIOSK_CHUA_XN = "Quý khách chưa được công ty xác nhận vào danh sách khám. Vui lòng gặp nhân viên tại quầy."


def kiosk_thong_tin(rec, mo_phong=False):
    """Thông tin hiện trên màn hình kiosk (mặc định đã che bớt).
    mo_phong=True (kiosk trong trang /user, chỉ máy chạy server): hiện đủ ngày sinh, SĐT, CCCD, số nhà để kiểm tra."""
    cn, gt = rec.get("ca_nhan") or {}, rec.get("giay_to") or {}
    o = (rec.get("bo_sung") or {}).get("noi_o_hien_tai") or gt.get("thuong_tru") or {}
    day_du = mo_phong or bool(doc_cau_hinh().get("kiosk_hien_day_du"))
    ns = str(cn.get("ngay_sinh", ""))
    cccd, sdt = str(gt.get("cccd", "")), str(cn.get("so_dien_thoai", ""))
    phan = [o.get("so_nha_duong") if day_du else "", o.get("phuong_xa"), o.get("tinh")]
    return {"ma": rec.get("ma", ""), "ho_ten": cn.get("ho_ten", ""), "nam_sinh": ns[:4],
            "ngay_sinh": f"{ns[8:10]}/{ns[5:7]}/{ns[:4]}" if mo_phong and len(ns) >= 10 else "",
            "gioi_tinh": cn.get("gioi_tinh", ""),
            "so_dien_thoai": sdt if day_du else (f"{sdt[:4]} *** {sdt[-3:]}" if len(sdt) >= 8 else sdt),
            "cccd": cccd if day_du else ("•" * max(0, len(cccd) - 4) + cccd[-4:]),
            "dia_chi": ", ".join(p for p in phan if p), "cong_ty": (rec.get("cong_ty") or {}).get("ten", ""),
            "goi": GOI_KHAM.get(goi_cua(rec), ""), "da_in": lan_in_kiosk(rec.get("ma", "")), "day_du": day_du}


def pdf_trang_dau(docx, pdf):
    """Xuất RIÊNG trang 1 của phiếu (danh mục phòng khám) ra PDF bằng Microsoft Word."""
    import pythoncom
    import win32com.client
    pythoncom.CoInitialize()
    try:
        word = win32com.client.DispatchEx("Word.Application")
        try:
            word.Visible = False
            word.DisplayAlerts = 0
            tai_lieu = word.Documents.Open(str(docx), ReadOnly=True, AddToRecentFiles=False)
            try:
                tai_lieu.ExportAsFixedFormat(str(pdf), 17, False, 0, 3, 1, 1)    # PDF, từ trang 1 đến trang 1
            finally:
                tai_lieu.Close(False)
        finally:
            word.Quit()
    finally:
        pythoncom.CoUninitialize()


def kiosk_in(rec):
    """Tạo phiếu (lưu như In phiếu của nhân viên) rồi trả bytes PDF chỉ gồm trang 1."""
    ra, _ = tao_phieu(rec, goi_cua(rec))
    pdf = ra.with_name(ra.stem + "_trang1.pdf")
    with KIOSK_LOCK:
        pdf_trang_dau(ra.resolve(), pdf.resolve())
    try:
        return pdf.read_bytes()
    finally:
        pdf.unlink(missing_ok=True)


# ---------------------------------------------------------------- mô phỏng quầy tự in (/user)
# Điện thoại (trang /camera.html, mã ghép riêng) gửi liên tục khung hình JPEG; máy chủ giữ khung mới nhất cho
# "màn hình 1" và đọc mã vạch trong khung (zxing). Mã đọc được chuyển cho "màn hình 2" (kiosk) trên trang /user.
# Chỉ giữ trong bộ nhớ, không lưu ảnh.

MP = {"seq": 0, "khung": None, "luc": 0.0, "ma_seq": 0, "ma": None, "ma_luc": 0.0}
MP_COND = threading.Condition()
MP_LAP_GIAY = 6                               # cùng một mã trong 6 giây chỉ tính một lần quét


def mp_nhan_khung(data):
    """Lưu khung hình mới nhất, đọc mã vạch. Trả mã vừa nhận (lần quét mới) hoặc None."""
    ma = None
    try:
        import zxingcpp
        from PIL import Image
        for kq in zxingcpp.read_barcodes(Image.open(io.BytesIO(data)).convert("L")):
            if kq.text.lstrip()[:1].isalpha():
                ma = chuan_ma(kq.text)
                if ma:
                    break
    except Exception:
        ma = None
    now = time.time()
    with MP_COND:
        MP.update(seq=MP["seq"] + 1, khung=data, luc=now)
        moi = bool(ma) and not (ma == MP["ma"] and now - MP["ma_luc"] < MP_LAP_GIAY)
        if ma and (moi or ma == MP["ma"]):
            MP["ma_luc"] = now
        if moi:
            MP.update(ma_seq=MP["ma_seq"] + 1, ma=ma)
        MP_COND.notify_all()
    return ma if moi else None, ma


def mp_gia_lap_ma(v):
    ma = chuan_ma(v)
    if ma:
        with MP_COND:
            MP.update(ma_seq=MP["ma_seq"] + 1, ma=ma, ma_luc=time.time())
            MP_COND.notify_all()
    return ma


# ---------------------------------------------------------------- điện thoại cùng mạng (HTTPS + mã ghép đôi)
# Chạy với --dien-thoai: mở thêm MỘT cổng HTTPS ra mạng, chỉ phục vụ trang khai báo, và chỉ cho thiết bị đã mở
# đường dẫn có mã ghép đôi (trong mã QR). Trang quản lý và dữ liệu không có trên cổng này.
# Chứng chỉ tự ký (cùng cách In_Phieu/phone_scan.py) nên điện thoại phải bấm "Nâng cao → Tiếp tục".

CHUNG_CHI = DATA / "chung_chi"
COOKIE_DT = "ksk_dt"
GHEP = {"ma": None, "url": None, "ma_quet": None, "url_quet": None, "ma_kiosk": None, "url_kiosk": None, "ma_camera": None, "url_camera": None}   # chỉ khi chạy --dien-thoai; mã mới mỗi lần
COOKIE_KIOSK = "ksk_kiosk"                # máy kiosk tự phục vụ (mã ghép cố định trong data/kiosk.json)
COOKIE_CAM = "ksk_cam"                    # điện thoại làm camera cho trang mô phỏng /user
COOKIE_QUET = "ksk_quet"                  # điện thoại của nhân viên dùng để quét mã vạch (khác mã của khách khai báo)


def tao_chung_chi(thu_muc, ip):
    """Chứng chỉ tự ký cho IP của máy; tạo lại khi IP đổi. Cần thư viện cryptography."""
    from cryptography import x509
    from cryptography.hazmat.primitives import hashes, serialization
    from cryptography.hazmat.primitives.asymmetric import rsa
    from cryptography.x509.oid import NameOID
    thu_muc.mkdir(parents=True, exist_ok=True)
    crt, key, dau = thu_muc / "cert.pem", thu_muc / "key.pem", thu_muc / "ip.txt"
    if crt.exists() and key.exists() and dau.exists() and dau.read_text().strip() == ip:
        return crt, key
    rieng = rsa.generate_private_key(public_exponent=65537, key_size=2048)
    ten = x509.Name([x509.NameAttribute(NameOID.COMMON_NAME, "Khai bao kham suc khoe")])
    now = datetime.now(timezone.utc)
    san = [x509.DNSName("localhost"), x509.IPAddress(ipaddress.ip_address("127.0.0.1")), x509.IPAddress(ipaddress.ip_address(ip))]
    cert = (x509.CertificateBuilder().subject_name(ten).issuer_name(ten).public_key(rieng.public_key())
            .serial_number(x509.random_serial_number()).not_valid_before(now - timedelta(days=1))
            .not_valid_after(now + timedelta(days=825)).add_extension(x509.SubjectAlternativeName(san), False)
            .sign(rieng, hashes.SHA256()))
    crt.write_bytes(cert.public_bytes(serialization.Encoding.PEM))
    key.write_bytes(rieng.private_bytes(serialization.Encoding.PEM, serialization.PrivateFormat.TraditionalOpenSSL,
                                        serialization.NoEncryption()))
    dau.write_text(ip)
    return crt, key


# ---------------------------------------------------------------- HTTP

class Handler(BaseHTTPRequestHandler):
    server_version = "KhaiBaoKSK/1.0"

    def log_message(self, fmt, *args):
        if (args and str(args[0]).startswith(("GET /api/quan-ly/bv/quet", "GET /api/quan-ly/bv/oh/tien-do", "GET /api/mo-phong/"))
                and str(args[1:2][0] if args[1:2] else "") in ("200", "204")):
            return          # trang bệnh viện hỏi mã quét / tiến độ liên tục: không làm đầy cửa sổ nhật ký
        # Không ghi chuỗi đường dẫn khai báo / mã khám ra màn hình.
        sys.stderr.write("%s  %s\n" % (self.log_date_time_string(), re.sub(r"([?&](?:m|ma)=)[^&\s\"]+", r"\1***", fmt % args)))

    def _gui(self, status, body, ctype, cache="no-store", extra=None):
        self.send_response(status)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", cache)
        self.send_header("X-Content-Type-Options", "nosniff")
        if "X-Frame-Options" not in (extra or {}):
            self.send_header("X-Frame-Options", "DENY")
        self.send_header("Referrer-Policy", "no-referrer")
        for k, v in (extra or {}).items():
            self.send_header(k, v)
        self.end_headers()
        self.wfile.write(body)

    def _json(self, obj, status=HTTPStatus.OK, extra=None):
        self._gui(status, json.dumps(obj, ensure_ascii=False).encode("utf-8"), "application/json; charset=utf-8", extra=extra)

    def _doc_json(self):
        """Đọc thân JSON; nếu sai thì đã trả lỗi 400 và trả về None."""
        try:
            n = int(self.headers.get("Content-Length", "0"))
        except ValueError:
            n = -1
        if n <= 0 or n > MAX_BODY:
            self._json({"loi": "Dữ liệu gửi lên không hợp lệ"}, HTTPStatus.BAD_REQUEST)
            return None
        try:
            return json.loads(self.rfile.read(n).decode("utf-8"))
        except (ValueError, UnicodeDecodeError):
            self._json({"loi": "Dữ liệu gửi lên không hợp lệ"}, HTTPStatus.BAD_REQUEST)
            return None

    def _token(self):
        m = SimpleCookie(self.headers.get("Cookie", "")).get(COOKIE_PHIEN)
        return m.value if m else None

    def _tu_may_nay(self):
        return self.client_address[0] in ("127.0.0.1", "::1")

    def _phien(self, vai_tro=None, gia_han=True):
        """Phiên đăng nhập hợp lệ (đúng vai trò), hoặc đã trả 401/403 và trả về None."""
        token = self._token()
        p = lay_phien(token, gia_han)
        if p:
            if vai_tro and p["vai_tro"] != vai_tro:
                self._json({"loi": "Tài khoản không có quyền này"}, HTTPStatus.FORBIDDEN)
                return None
            if p["vai_tro"] == "benh_vien" and not (BV_TU_XA or self._tu_may_nay()):
                self._json({"loi": "Tài khoản bệnh viện chỉ dùng được trên máy chạy hệ thống"}, HTTPStatus.FORBIDDEN)
                return None
            return p
        self._json({"loi": "Phiên đăng nhập đã hết hạn" if token else "Chưa đăng nhập", "het_phien": bool(token)},
                   HTTPStatus.UNAUTHORIZED)
        return None

    def _cung_nguon(self):
        """Chống gọi chéo trang (CSRF): nếu có Origin thì phải trùng máy chủ này."""
        o = self.headers.get("Origin")
        return not o or urlparse(o).netloc == self.headers.get("Host", "")

    def _cong_ty(self, ma):
        return next((c for c in doc_cau_hinh()["cong_ty"] if c["ma"] == ma), {"ma": ma, "ten": ma})

    # ---- API quản lý
    def _ql_get(self, path):
        cfg = doc_cau_hinh()
        ho_tro = cfg.get("ho_tro") or {"dien_thoai": "1900 xxxx", "gio_lam_viec": "[Thứ Hai – Thứ Bảy, 7:00 – 16:30]"}
        if path == "/api/quan-ly/thong-tin":                     # công khai: chỉ thông tin hỗ trợ cho màn đăng nhập
            return self._json({"ho_tro": ho_tro})
        if path == "/api/quan-ly/toi":
            p = self._phien()
            if not p:
                return
            return self._json({"tai_khoan": p["tk"], "vai_tro": p["vai_tro"], "ho_tro": ho_tro, "het_phien_giay": PHIEN_GIAY,
                               "cong_ty": self._cong_ty(p["cty"]) if p["cty"] else None})
        if path == "/api/quan-ly/bv/ghep-dien-thoai":
            p = self._phien("benh_vien")
            if not p:
                return
            if not self._tu_may_nay():
                return self._json({"loi": "Chỉ xem mã ghép đôi trên máy chạy hệ thống"}, HTTPStatus.FORBIDDEN)
            return self._json({"url": GHEP["url"], "url_quet": GHEP["url_quet"]})
        if path == "/api/quan-ly/bv/ho-so":
            p = self._phien("benh_vien")
            if not p:
                return
            ma = chuan_ma(parse_qs(urlparse(self.path).query).get("ma", [""])[0])
            rec = tim_ban_ghi(ma) if ma else None
            if not rec:
                return self._json({"loi": "Không tìm thấy bản khai báo với mã này"}, HTTPStatus.NOT_FOUND)
            cfg = doc_cau_hinh()
            return self._json({"ho_so": ho_so_co_ban(rec), "cong_ty": [{"ma": c["ma"], "ten": c["ten"]} for c in cfg["cong_ty"]],
                               "noi_cap": cfg["noi_cap_cccd"], "dan_toc": cfg["dan_toc"], "tinh": list(doc_dia_chi())})
        if path == "/api/quan-ly/bv/tim":
            p = self._phien("benh_vien")
            if not p:
                return
            ma = chuan_ma(parse_qs(urlparse(self.path).query).get("ma", [""])[0])
            rec = tim_ban_ghi(ma) if ma else None
            if not rec:
                return self._json({"loi": "Không tìm thấy bản khai báo với mã này"}, HTTPStatus.NOT_FOUND)
            if trang_thai_xn(rec) == "loai":
                return self._json({"loi": f"{rec.get('ma')} đã bị công ty loại khỏi danh sách khám."}, HTTPStatus.NOT_FOUND)
            return self._json({**dong_benh_vien(rec, lan_xuat_gan_nhat()), "ngay": str(rec.get("thoi_gian_gui", ""))[:10]})
        if path == "/api/quan-ly/bv/quet":
            p = self._phien("benh_vien", gia_han=False)          # hỏi định kỳ không được kéo dài phiên
            if not p:
                return
            try:
                sau = int(parse_qs(urlparse(self.path).query).get("sau", ["-1"])[0])
            except ValueError:
                sau = -1
            with QUET_LOCK:
                seq, ma = QUET["seq"], QUET["ma"]
            return self._json({"seq": seq, "ma": ma if 0 <= sau < seq else None})
        if path == "/api/quan-ly/bv/oh/tien-do":
            p = self._phien("benh_vien", gia_han=False)          # hỏi định kỳ không được kéo dài phiên
            if not p:
                return
            if not self._tu_may_nay():
                return self._json({"loi": "Chỉ xem được trên máy chạy hệ thống"}, HTTPStatus.FORBIDDEN)
            return self._json({"luot": luot_cong_khai()})
        if path == "/api/quan-ly/bv/du-lieu":
            p = self._phien("benh_vien")
            if not p:
                return
            ngay = parse_qs(urlparse(self.path).query).get("ngay", [None])[0]
            return self._json({"tai_khoan": p["tk"], "ho_tro": ho_tro, "het_phien_giay": PHIEN_GIAY, **du_lieu_benh_vien(ngay)})
        p = self._phien("cong_ty")
        if not p:
            return
        cty = self._cong_ty(p["cty"])
        if path == "/api/quan-ly/danh-sach":
            rows = ban_ghi_cong_ty(p["cty"])
            dots = sorted({r["dot_kham"] for r in rows if r["dot_kham"]} | {cfg["dot_kham"]}, reverse=True)
            base = (cfg.get("dia_chi_cong_khai") or "").rstrip("/")
            return self._json({"tai_khoan": p["tk"], "cong_ty": cty, "ban_ghi": rows, "dot_kham": dots, "goi_kham": GOI_KHAM,
                               "danh_sach": danh_sach_cong_ty(p["cty"]), "bat_buoc_ma": BAT_BUOC_MA,
                               "dot_hien_tai": cfg["dot_kham"], "ho_tro": ho_tro, "het_phien_giay": PHIEN_GIAY,
                               "duong_dan_khai_bao": f"{base}/?cty={cty['ma']}" if base else None})
        return self._json({"loi": "Không tìm thấy"}, HTTPStatus.NOT_FOUND)

    def _ql_post(self, path):
        if not self._cung_nguon():
            return self._json({"loi": "Yêu cầu không hợp lệ"}, HTTPStatus.FORBIDDEN)
        if path == "/api/quan-ly/dang-xuat":
            huy_phien(self._token())
            return self._json({"ok": True}, extra={"Set-Cookie": f"{COOKIE_PHIEN}=; Path=/; HttpOnly; SameSite=Strict; Max-Age=0"})
        body = self._doc_json()
        if body is None:
            return
        body = body if isinstance(body, dict) else {}
        if path == "/api/quan-ly/dang-nhap":
            ten, mk = str(body.get("ten_dang_nhap", ""))[:80], str(body.get("mat_khau", ""))[:200]
            ip = self.client_address[0]
            cho = con_bi_khoa(ip, ten)
            if cho > 0:
                return self._json({"loi": f"Đăng nhập sai nhiều lần. Vui lòng thử lại sau {int(cho) + 1} giây.", "cho_giay": int(cho) + 1},
                                  HTTPStatus.TOO_MANY_REQUESTS, extra={"Retry-After": str(int(cho) + 1)})
            tk = xac_thuc(ten, mk) if ten else None                 # mật khẩu trống: chỉ đúng với tài khoản đặt mật khẩu rỗng
            if not tk:
                ghi_dang_nhap_sai(ip, ten)
                return self._json({"loi": "Sai tên đăng nhập hoặc mật khẩu."}, HTTPStatus.UNAUTHORIZED)
            xoa_dang_nhap_sai(ip, ten)
            vai_tro = tk.get("vai_tro", "cong_ty")
            if vai_tro == "benh_vien" and not (BV_TU_XA or self._tu_may_nay()):
                return self._json({"loi": "Tài khoản bệnh viện chỉ đăng nhập được trên máy chạy hệ thống."}, HTTPStatus.FORBIDDEN)
            token = tao_phien(tk)
            return self._json({"tai_khoan": tk["ten_dang_nhap"], "vai_tro": vai_tro,
                               "cong_ty": self._cong_ty(tk["cong_ty_ma"]) if tk.get("cong_ty_ma") else None},
                              extra={"Set-Cookie": f"{COOKIE_PHIEN}={token}; Path=/; HttpOnly; SameSite=Strict"})
        if path.startswith("/api/quan-ly/bv/"):
            return self._bv_post(path, body)
        p = self._phien("cong_ty")
        if not p:
            return
        if path == "/api/quan-ly/danh-sach-kham":                # thêm người vào danh sách khám (bảng nhập kiểu Excel)
            them, trung, loi = them_danh_sach(p["cty"], p["tk"], body.get("nguoi"))
            if loi:
                return self._json({"loi": "Có dòng chưa đúng, vui lòng sửa các ô được đánh dấu", "chi_tiet": loi}, HTTPStatus.UNPROCESSABLE_ENTITY)
            return self._json({"them": them, "trung": trung})
        if path == "/api/quan-ly/zalo/gui":                       # gửi mã khám qua Zalo (giả lập)
            ids = body.get("ids")
            if not isinstance(ids, list) or not ids or len(ids) > 2000:
                return self._json({"loi": "Chưa chọn người để gửi"}, HTTPStatus.BAD_REQUEST)
            return self._json({"ket_qua": gui_zalo_cong_ty(p["cty"], {i for i in ids if isinstance(i, str)})})
        if path == "/api/quan-ly/xac-nhan":
            so, loi = luu_xac_nhan(p["cty"], p["tk"], body.get("muc"))
            if loi:
                return self._json({"loi": loi}, HTTPStatus.CONFLICT if "OH" in loi else HTTPStatus.BAD_REQUEST)
            return self._json({"so_thay_doi": so})
        if path == "/api/quan-ly/xuat-excel":                    # theo danh sách khám: mã khám, đường dẫn, trạng thái
            ids, ds_ids = body.get("ids") or [], body.get("ds") or []
            if not isinstance(ids, list) or not isinstance(ds_ids, list) or not (ids or ds_ids) or len(ids) + len(ds_ids) > 20000:
                return self._json({"loi": "Danh sách xuất không hợp lệ"}, HTTPStatus.BAD_REQUEST)
            theo_id = {r["id"]: r for r in ban_ghi_cong_ty(p["cty"])}
            theo_ds = {x["id"]: x for x in danh_sach_cong_ty(p["cty"])}       # chỉ người của công ty này, đợt hiện tại
            tt = lambda r: (GOI_KHAM.get(r["goi"]) if r["xac_nhan"] == "xac_nhan" else ("Đã loại" if r["xac_nhan"] == "loai" else "Chờ xác nhận")) if r else ""
            dong = []
            for i in ds_ids:
                x = theo_ds.get(i) if isinstance(i, str) else None
                if x:
                    r = theo_id.get(x["ma_dk"]) if x["ma_dk"] else None
                    dong.append([x["ma"], (r or x)["ho_ten"], (r or x)["gioi_tinh"], _ngay_vn((r or x)["ngay_sinh"]), x["sdt"],
                                 ("Đã đăng ký " + _gio_vn(r["thoi_gian_gui"])) if r else "Chưa đăng ký", tt(r), x["duong_dan"]])
            for i in ids:
                r = theo_id.get(i) if isinstance(i, str) else None
                if r:
                    dong.append(["", r["ho_ten"], r["gioi_tinh"], _ngay_vn(r["ngay_sinh"]), "", "Đã đăng ký " + _gio_vn(r["thoi_gian_gui"]), tt(r), ""])
            if not dong:
                return self._json({"loi": "Không có dòng nào để xuất"}, HTTPStatus.BAD_REQUEST)
            data = tao_xlsx(["STT", "Mã khám", "Họ và tên", "Giới tính", "Ngày sinh", "Số điện thoại", "Đăng ký", "Gói khám", "Đường dẫn khai báo"],
                            [[n, *d] for n, d in enumerate(dong, 1)])
            return self._gui(HTTPStatus.OK, data, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                             extra={"Content-Disposition": 'attachment; filename="DanhSachDaDangKy.xlsx"'})
        return self._json({"loi": "Không tìm thấy"}, HTTPStatus.NOT_FOUND)

    def _bv_post(self, path, body):
        p = self._phien("benh_vien")
        if not p:
            return
        if path == "/api/quan-ly/bv/xac-nhan":                  # trình duyệt báo đã lưu xong vào thư mục tự chọn
            with XUAT_LOCK:
                muc = CHO_XAC_NHAN.pop(str(body.get("lan_id", "")), None)
            if not muc or muc["tai_khoan"] != p["tk"]:
                return self._json({"loi": "Không có lần xuất này"}, HTTPStatus.NOT_FOUND)
            ghi_nhat_ky_xuat(muc)
            return self._json({"ok": True})
        if path == "/api/quan-ly/bv/quet":                      # giả lập điện thoại quét (từ trang bệnh viện)
            ma = nhan_quet(body.get("ma"))
            if not ma:
                return self._json({"loi": "Mã quét không đúng dạng"}, HTTPStatus.BAD_REQUEST)
            return self._json({"ma": ma})
        if path == "/api/quan-ly/bv/in-phieu":
            return self._in_phieu(body)
        if path == "/api/quan-ly/bv/sua":
            ma = chuan_ma(body.get("ma"))
            doi, loi = sua_ho_so(ma, body.get("ho_so"), p["tk"]) if ma else (None, None)
            if loi:
                return self._json({"loi": "Thông tin chưa đúng, vui lòng kiểm tra các ô được đánh dấu", "chi_tiet": loi}, HTTPStatus.UNPROCESSABLE_ENTITY)
            if doi is None:
                return self._json({"loi": "Không tìm thấy bản khai báo với mã này"}, HTTPStatus.NOT_FOUND)
            return self._json({"ma": ma, "truong": [TEN_TRUONG[k] for k in doi]})
        if path in ("/api/quan-ly/bv/oh/chay", "/api/quan-ly/bv/oh/dung", "/api/quan-ly/bv/oh/tai-loi"):
            if not self._tu_may_nay():                           # RPA điều khiển máy này: không nhận lệnh từ máy khác
                return self._json({"loi": "Chỉ đưa vào OH được trên máy chạy hệ thống (máy đang mở OH)."}, HTTPStatus.FORBIDDEN)
            if path.endswith("/dung"):
                return self._json({"ok": dung_rpa(), "luot": luot_cong_khai()})
            if path.endswith("/tai-loi"):                        # có CCCD, số điện thoại: chỉ trên máy chạy hệ thống
                kq = excel_loi_oh(str(body.get("lan_id", "")))
                if not kq:
                    return self._json({"loi": "Kết quả của lượt chạy này không còn trên máy chủ (server đã khởi động lại hoặc đã có lượt chạy mới). "
                                              "Bấm “Tạo danh sách” để chạy lại rồi tải."}, HTTPStatus.NOT_FOUND)
                if not KHONG_MO_FILE:                            # lưu vào web bung rồi mở trong Excel, phóng to toàn màn hình
                    ra = WEB_BUNG / date.today().strftime("%d-%m-%Y") / "ds_loi_oh" / kq[0]
                    try:
                        ra.parent.mkdir(parents=True, exist_ok=True)
                        ra.write_bytes(kq[1])
                    except OSError:
                        ra = None
                    if ra and mo_excel_phong_to(ra):
                        return self._json({"mo": True, "ten": kq[0], "duong_dan": str(ra)})
                return self._gui(HTTPStatus.OK, kq[1], "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                 extra={"Content-Disposition": f'attachment; filename="{kq[0]}"'})
            ngay, chon = ngay_hop_le(body.get("ngay")), body.get("cong_ty")
            if not ngay or not isinstance(chon, list) or not chon or len(chon) > 200:
                return self._json({"loi": "Hãy chọn ngày và ít nhất một công ty"}, HTTPStatus.BAD_REQUEST)
            ma_st, kq = bat_dau_rpa(p["tk"], ngay, {c for c in chon if isinstance(c, str)}, body.get("bo_qua_da_vao") is not False)
            return self._json(kq, ma_st)
        if path != "/api/quan-ly/bv/xuat":
            return self._json({"loi": "Không tìm thấy"}, HTTPStatus.NOT_FOUND)
        ngay = ngay_hop_le(body.get("ngay"))
        chon = body.get("cong_ty")
        noi_luu = body.get("noi_luu")
        if not ngay or noi_luu not in ("web_bung", "tra_ve") or not isinstance(chon, list) or not chon or len(chon) > 200:
            return self._json({"loi": "Hãy chọn ngày, ít nhất một công ty và nơi lưu"}, HTTPStatus.BAD_REQUEST)
        co_du_lieu = {(r.get("cong_ty") or {}).get("ma") for r in doc_db().get("khai_bao", [])}
        chon = list(dict.fromkeys(c for c in chon if isinstance(c, str) and c in co_du_lieu))
        files = tao_file_rpa(ngay, chon)
        if not files:
            return self._json({"loi": "Không có bản khai báo nào của công ty đã chọn trong ngày này"}, HTTPStatus.BAD_REQUEST)
        muc = {"thoi_gian": datetime.now().astimezone().isoformat(timespec="seconds"), "tai_khoan": p["tk"], "ngay": ngay,
               "cong_ty": [f[0] for f in files], "ids": [i for f in files for i in f[3]], "noi_luu": noi_luu}
        if noi_luu == "web_bung":
            folder, kq = luu_vao_web_bung(files)
            muc["tep"] = [path_.name for _, path_, _ in kq]
            ghi_nhat_ky_xuat(muc)
            return self._json({"thu_muc": str(folder),
                               "tep": [{"cong_ty_ma": ma, "ten": path_.name, "so_dong": len(ids)} for ma, path_, ids in kq]})
        lan_id = secrets.token_urlsafe(12)
        muc["tep"] = [f[1] for f in files]
        with XUAT_LOCK:
            CHO_XAC_NHAN[lan_id] = muc
            while len(CHO_XAC_NHAN) > 50:
                CHO_XAC_NHAN.pop(next(iter(CHO_XAC_NHAN)))
        return self._json({"lan_id": lan_id, "tep": [{"cong_ty_ma": ma, "ten": ten, "so_dong": len(ids),
                                                      "noi_dung": base64.b64encode(data).decode("ascii")}
                                                     for ma, ten, data, ids in files]})

    def _in_phieu(self, body):
        ma = chuan_ma(body.get("ma"))
        rec = tim_ban_ghi(ma) if ma else None
        if not rec:
            return self._json({"loi": "Không tìm thấy bản khai báo với mã này"}, HTTPStatus.NOT_FOUND)
        goi = goi_cua(rec)                                         # gói do công ty xác nhận
        if not goi:
            return self._json({"loi": f"{ma} chưa được công ty xác nhận nên chưa có gói khám để in phiếu."}, HTTPStatus.CONFLICT)
        try:
            ra, mau = tao_phieu(rec, goi)
        except ValueError as e:
            return self._json({"loi": str(e)}, HTTPStatus.UNPROCESSABLE_ENTITY)
        except ImportError as e:
            return self._json({"loi": f"Máy chủ thiếu thư viện để tạo phiếu ({e.name}). Cần python-docx và openpyxl."},
                              HTTPStatus.INTERNAL_SERVER_ERROR)
        except Exception as e:  # lỗi của In_Phieu (thiếu thư mục Mau...) hoặc ghi file
            return self._json({"loi": f"Không tạo được phiếu: {e}"}, HTTPStatus.INTERNAL_SERVER_ERROR)
        kq = {"ma": ma, "pid": pid_oh(ma), "ten": ra.name, "mau": mau, "duong_dan": str(ra), "mo": False}
        if bao_sai().get(ma):
            dat_bao_sai(ma, False)                                # nhân viên đã xử lý và in cho khách
        if self._tu_may_nay():                                    # mở trong Word trên chính máy này, như In_Phieu
            if not KHONG_MO_FILE:
                try:
                    os.startfile(str(ra))
                    kq["mo"] = True
                except (OSError, AttributeError):
                    pass
        else:                                                    # người dùng ở máy khác: gửi file về
            kq["noi_dung"] = base64.b64encode(ra.read_bytes()).decode("ascii")
            del kq["duong_dan"]
        return self._json(kq)

    def _kiosk_duoc(self):
        """Cổng máy tính (HTTP): chỉ máy chạy server dùng kiosk được."""
        return self._tu_may_nay()

    def _ten_may(self):
        return self.client_address[0]

    def _kiosk(self, method, path):
        if not self._kiosk_duoc():
            return self._json({"loi": "Máy này chưa được phép dùng kiosk"}, HTTPStatus.FORBIDDEN)
        if method == "GET":
            if path != "/api/kiosk/tra-cuu":
                return self._json({"loi": "Không tìm thấy"}, HTTPStatus.NOT_FOUND)
            if not kiosk_cho_phep(self._ten_may()):
                return self._json({"loi": "Tra cứu quá nhiều lần. Vui lòng chờ một chút hoặc gặp nhân viên tại quầy."}, HTTPStatus.TOO_MANY_REQUESTS)
            ma = chuan_ma(parse_qs(urlparse(self.path).query).get("ma", [""])[0])
            rec = tim_ban_ghi(ma) if ma else None
            if not rec:
                return self._json({"loi": "Không tìm thấy mã đăng ký này"}, HTTPStatus.NOT_FOUND)
            if not goi_cua(rec):
                return self._json({"loi": KIOSK_CHUA_XN, "chua_xac_nhan": True}, HTTPStatus.CONFLICT)
            mo_phong = parse_qs(urlparse(self.path).query).get("mo_phong", [""])[0] == "1"
            return self._json(kiosk_thong_tin(rec, mo_phong))
        if not self._cung_nguon():
            return self._json({"loi": "Yêu cầu không hợp lệ"}, HTTPStatus.FORBIDDEN)
        body = self._doc_json()
        if body is None:
            return
        ma = chuan_ma(body.get("ma") if isinstance(body, dict) else None)
        rec = tim_ban_ghi(ma) if ma else None
        if not rec:
            return self._json({"loi": "Không tìm thấy mã đăng ký này"}, HTTPStatus.NOT_FOUND)
        if path == "/api/kiosk/bao-sai":
            dat_bao_sai(ma, True)
            ghi_kiosk("bao_sai", ma, self._ten_may())
            return self._json({"ok": True, "ma": ma})
        if path != "/api/kiosk/in":
            return self._json({"loi": "Không tìm thấy"}, HTTPStatus.NOT_FOUND)
        if not goi_cua(rec):
            return self._json({"loi": KIOSK_CHUA_XN, "chua_xac_nhan": True}, HTTPStatus.CONFLICT)
        try:
            pdf = kiosk_in(rec)
        except ValueError as e:
            return self._json({"loi": str(e)}, HTTPStatus.UNPROCESSABLE_ENTITY)
        except Exception as e:  # thiếu Word, In_Phieu...
            return self._json({"loi": f"Không tạo được phiếu in: {str(e)[:150]}"}, HTTPStatus.INTERNAL_SERVER_ERROR)
        ghi_kiosk("in", ma, self._ten_may())
        if bao_sai().get(ma):
            dat_bao_sai(ma, False)
        return self._gui(HTTPStatus.OK, pdf, "application/pdf", extra={"Content-Disposition": f'inline; filename="{ma}_phieu_kham.pdf"'})

    def _mo_phong(self, method, path):
        if not self._tu_may_nay():
            return self._json({"loi": "Trang mô phỏng chỉ dùng trên máy chạy hệ thống"}, HTTPStatus.FORBIDDEN)
        q = parse_qs(urlparse(self.path).query)
        if method == "GET" and path == "/api/mo-phong/khung":         # chờ khung mới (tối đa 2 giây)
            try:
                sau = int(q.get("sau", ["0"])[0])
            except ValueError:
                sau = 0
            with MP_COND:
                MP_COND.wait_for(lambda: MP["seq"] > sau, timeout=2)
                seq, khung = MP["seq"], MP["khung"]
            if not khung or seq <= sau:
                return self._gui(HTTPStatus.NO_CONTENT, b"", "text/plain")
            return self._gui(HTTPStatus.OK, khung, "image/jpeg", extra={"X-Seq": str(seq)})
        if method == "GET" and path == "/api/mo-phong/trang-thai":
            try:
                sau = int(q.get("sau", ["-1"])[0])
            except ValueError:
                sau = -1
            with MP_COND:
                d = {"ma_seq": MP["ma_seq"], "ma": MP["ma"] if 0 <= sau < MP["ma_seq"] else None,
                     "co_camera": time.time() - MP["luc"] < 3}
            return self._json({**d, "url_camera": GHEP.get("url_camera")})
        if method == "POST" and path == "/api/mo-phong/gia-lap":      # không có điện thoại: gõ mã thay cho quét
            if not self._cung_nguon():
                return self._json({"loi": "Yêu cầu không hợp lệ"}, HTTPStatus.FORBIDDEN)
            body = self._doc_json()
            if body is None:
                return
            ma = mp_gia_lap_ma(body.get("ma") if isinstance(body, dict) else None)
            return self._json({"ma": ma}) if ma else self._json({"loi": "Mã không đúng dạng"}, HTTPStatus.BAD_REQUEST)
        return self._json({"loi": "Không tìm thấy"}, HTTPStatus.NOT_FOUND)

    def _zalo_get(self, path):
        if not self._tu_may_nay():
            return self._json({"loi": "Hộp thư Zalo giả lập chỉ mở trên máy chạy hệ thống"}, HTTPStatus.FORBIDDEN)
        sdt = chuan_sdt(parse_qs(urlparse(self.path).query).get("sdt", [""])[0])
        hop = doc_hop_thu()
        if sdt:
            return self._json({"sdt": sdt, "tin": [t for t in hop if t["sdt"] == sdt]})
        so = {}
        for t in hop:
            so.setdefault(t["sdt"], {"sdt": t["sdt"], "so_tin": 0, "moi_nhat": ""})
            so[t["sdt"]]["so_tin"] += 1
            so[t["sdt"]]["moi_nhat"] = max(so[t["sdt"]]["moi_nhat"], t["luc"])
        return self._json({"may": sorted(so.values(), key=lambda x: x["moi_nhat"], reverse=True)})

    def do_GET(self):
        u = urlparse(self.path)
        path = unquote(u.path)
        try:
            if path == "/api/zalo/hop-thu":
                return self._zalo_get(path)
            if path in ("/zalo", "/zalo/", "/zalo.html") and not self._tu_may_nay():
                return self._json({"loi": "Không tìm thấy"}, HTTPStatus.NOT_FOUND)
            if path.startswith("/api/mo-phong/"):
                return self._mo_phong("GET", path)
            if path.startswith("/api/kiosk/"):
                return self._kiosk("GET", path)
            if path.startswith("/api/quan-ly/"):
                return self._ql_get(path)
            if path == "/api/ma-kham":                            # tra mã khám / chuỗi đường dẫn → thông tin điền sẵn
                if not ma_kham_cho_phep(self.client_address[0]):
                    return self._json({"loi": "Nhập sai quá nhiều lần. Vui lòng thử lại sau 1 phút."}, HTTPStatus.TOO_MANY_REQUESTS)
                q = parse_qs(u.query)
                nguoi, loi = tim_nguoi(q.get("m", [""])[0] or q.get("ma", [""])[0])
                if not nguoi:
                    return self._json({"loi": loi}, HTTPStatus.GONE if "hết hiệu lực" in loi else HTTPStatus.NOT_FOUND)
                cty = self._cong_ty(nguoi["cong_ty"])
                # đã đăng ký thành công: trả mã đăng ký (mã vạch) để người đó xem lại khi quên; bản khai phải còn trên máy chủ
                dk = tim_ban_ghi(nguoi["ma_dk"]) if nguoi.get("ma_dk") else None
                return self._json({"ma": nguoi["ma"], "ho_ten": nguoi["ho_ten"], "ngay_sinh": nguoi["ngay_sinh"], "gioi_tinh": nguoi["gioi_tinh"],
                                   "sdt": nguoi["sdt"], "cong_ty": {"ma": cty["ma"], "ten": cty["ten"]}, "da_khai": bool(dk),
                                   "ma_dk": dk["ma"] if dk else None, "gui_luc": dk.get("thoi_gian_gui") if dk else None})
            if path == "/api/cau-hinh":
                cfg = doc_cau_hinh()
                return self._json({
                    "dot_kham": cfg["dot_kham"], "bat_buoc_ma": BAT_BUOC_MA,
                    "cong_ty": cfg["cong_ty"], "noi_cap_cccd": cfg["noi_cap_cccd"],
                    "dan_toc": cfg["dan_toc"], "benh_gia_dinh": cfg["benh_gia_dinh"],
                    "tien_su_ban_than": cfg["tien_su_ban_than"],
                })
            if path == "/api/dia-chi/tinh":
                return self._json(list(doc_dia_chi()))
            if path == "/api/dia-chi/xa":
                tinh = parse_qs(u.query).get("tinh", [""])[0]
                dc = doc_dia_chi()
                if tinh not in dc:
                    return self._json({"loi": "Không có tỉnh này"}, HTTPStatus.NOT_FOUND)
                return self._json(dc[tinh])
        except (OSError, ValueError, KeyError) as e:
            return self._json({"loi": f"Lỗi đọc dữ liệu máy chủ: {e}"}, HTTPStatus.INTERNAL_SERVER_ERROR)
        if path.startswith("/api/"):
            return self._json({"loi": "Không tìm thấy"}, HTTPStatus.NOT_FOUND)
        self._static(path)

    def do_POST(self):
        path = urlparse(self.path).path
        try:
            if path.startswith("/api/mo-phong/"):
                return self._mo_phong("POST", path)
            if path.startswith("/api/kiosk/"):
                return self._kiosk("POST", path)
            if path.startswith("/api/quan-ly/"):
                return self._ql_post(path)
        except (OSError, ValueError, KeyError) as e:
            return self._json({"loi": f"Lỗi máy chủ: {e}"}, HTTPStatus.INTERNAL_SERVER_ERROR)
        if path != "/api/khai-bao":
            return self._json({"loi": "Không tìm thấy"}, HTTPStatus.NOT_FOUND)
        payload = self._doc_json()
        if payload is None:
            return
        try:
            ma, loi = luu_khai_bao(payload)
        except (OSError, ValueError, KeyError) as e:
            return self._json({"loi": f"Không lưu được: {e}"}, HTTPStatus.INTERNAL_SERVER_ERROR)
        if loi:
            return self._json({"loi": "Thông tin chưa đầy đủ hoặc chưa đúng", "chi_tiet": loi},
                              HTTPStatus.UNPROCESSABLE_ENTITY)
        return self._json({"ma": ma}, HTTPStatus.CREATED)

    def _static(self, path):
        if path in ("", "/"):
            path = "/index.html"
        elif path in ("/quan-ly", "/quan-ly/"):
            path = "/quan-ly.html"
        elif path in ("/kiosk", "/kiosk/"):
            path = "/kiosk.html"
        elif path in ("/user", "/user/"):
            path = "/user.html"
        elif path in ("/zalo", "/zalo/"):
            path = "/zalo.html"
        f = (WEB / path.lstrip("/")).resolve()
        # chặn thoát khỏi thư mục web/ (../)
        if WEB not in f.parents or not f.is_file():
            self.send_error(HTTPStatus.NOT_FOUND)
            return
        data = f.read_bytes()
        ctype = mimetypes.guess_type(f.name)[0] or "application/octet-stream"
        if ctype.startswith("text/") or ctype in ("application/javascript", "application/json"):
            ctype += "; charset=utf-8" if "charset" not in ctype else ""
        # kiosk được nhúng vào trang mô phỏng /user (cùng nguồn); các trang khác không cho nhúng
        self._gui(HTTPStatus.OK, data, ctype, cache="no-cache", extra={"X-Frame-Options": "SAMEORIGIN"} if f.name == "kiosk.html" else None)


class DienThoaiHandler(Handler):
    """Cổng cho điện thoại, chỉ sau khi ghép đôi. Hai loại mã:
    - mã khai báo (khách): chỉ trang khai báo và gửi bản khai;
    - mã quét (nhân viên): chỉ trang quét mã vạch và gửi mã quét được."""
    timeout = 30
    TEP_CHO_PHEP = {"/", "/index.html", "/app.js", "/barcode.js", "/styles.css", "/fonts.css", "/logo-vinmec.svg", "/logo-vinmec.png"}
    TEP_QUET = {"/quet.html", "/quet.js", "/styles.css", "/fonts.css", "/logo-vinmec.svg", "/logo-vinmec.png"}
    TEP_CAM = {"/camera.html", "/camera.js", "/fonts.css", "/logo-vinmec.svg", "/logo-vinmec.png"}
    TEP_KIOSK = {"/kiosk.html", "/kiosk.js", "/kiosk.css", "/fonts.css", "/logo-vinmec.svg", "/logo-vinmec.png"}
    API_GET = {"/api/cau-hinh", "/api/dia-chi/tinh", "/api/dia-chi/xa", "/api/ma-kham"}

    def log_message(self, fmt, *args):
        dong = re.sub(r"([?&](?:[ksqcm]|ma)=)[^&\s\"]+", r"\1***", fmt % args)   # không ghi mã ghép đôi, mã khám ra màn hình
        sys.stderr.write("%s  [điện thoại %s]  %s\n" % (self.log_date_time_string(), self.client_address[0], dong))

    def _co(self, cookie, ma):
        m = SimpleCookie(self.headers.get("Cookie", "")).get(cookie)
        return bool(m and GHEP[ma]) and hmac.compare_digest(m.value.encode(), GHEP[ma].encode())

    def _tu_choi(self, la_api):
        loi = "Mã ghép đôi không đúng hoặc đã hết hiệu lực. Hãy quét lại mã QR trên máy tính."
        if la_api:
            return self._json({"loi": loi}, HTTPStatus.FORBIDDEN)
        trang = ('<!doctype html><html lang="vi"><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">'
                 '<title>Chưa ghép đôi</title><body style="font:20px/1.5 system-ui;padding:24px;color:#12302D">'
                 f'<h1 style="font-size:24px">Chưa ghép đôi</h1><p>{loi}</p></body></html>')
        return self._gui(HTTPStatus.FORBIDDEN, trang.encode("utf-8"), "text/html; charset=utf-8")

    def _ghep(self, cookie, ma, nhap, dich, giu=""):
        if not GHEP[ma] or not hmac.compare_digest(nhap.encode(), GHEP[ma].encode()):
            return self._tu_choi(False)
        return self._gui(HTTPStatus.SEE_OTHER, b"", "text/plain", extra={
            "Location": dich, "Set-Cookie": f"{cookie}={GHEP[ma]}; Path=/; HttpOnly; Secure; SameSite=Lax{giu}"})

    def _kiosk_duoc(self):
        return self._co(COOKIE_KIOSK, "ma_kiosk")

    def _ten_may(self):
        return "kiosk " + self.client_address[0]

    def do_GET(self):
        u = urlparse(self.path)
        path, q = unquote(u.path), parse_qs(u.query)
        k, sq = q.get("k", [""])[0], q.get("s", [""])[0]
        m = q.get("m", [""])[0]
        if path == "/" and m and not k and not self._co(COOKIE_DT, "ma"):    # đường dẫn mời (Zalo): mã khám hợp lệ → cho khai báo
            if tim_nguoi(m)[0] and re.fullmatch(r"[A-Za-z0-9_~-]{8,20}", m):
                return self._ghep(COOKIE_DT, "ma", GHEP["ma"], "/?m=" + m)
            return self._tu_choi(False)
        if path == "/" and k:                                  # lần đầu mở từ mã QR: đổi mã trên URL thành cookie
            cty = q.get("cty", [""])[0]
            return self._ghep(COOKIE_DT, "ma", k, "/?cty=" + cty if re.fullmatch(r"[A-Za-z0-9_-]{1,40}", cty) else "/")
        if path == "/quet" and sq:
            return self._ghep(COOKIE_QUET, "ma_quet", sq, "/quet.html")
        if path == "/camera" and q.get("c", [""])[0]:
            return self._ghep(COOKIE_CAM, "ma_camera", q.get("c", [""])[0], "/camera.html")
        if path == "/kiosk" and q.get("q", [""])[0]:                     # máy kiosk: nhớ 1 năm (mã cố định)
            return self._ghep(COOKIE_KIOSK, "ma_kiosk", q.get("q", [""])[0], "/kiosk.html", "; Max-Age=31536000")
        khach, quet, kiosk = self._co(COOKIE_DT, "ma"), self._co(COOKIE_QUET, "ma_quet"), self._co(COOKIE_KIOSK, "ma_kiosk")
        cam = self._co(COOKIE_CAM, "ma_camera")
        if not khach and not quet and not kiosk and not cam:
            return self._tu_choi(path.startswith("/api/"))
        if cam and path in self.TEP_CAM:
            return self._static(path)
        if khach and path in self.API_GET:
            return super().do_GET()
        if kiosk and path.startswith("/api/kiosk/"):
            return super().do_GET()
        if ((khach and path in self.TEP_CHO_PHEP) or (quet and path in self.TEP_QUET) or (kiosk and path in self.TEP_KIOSK)
                or re.fullmatch(r"/fonts/[A-Za-z0-9-]+\.woff2", path)):
            return self._static(path)
        return self._json({"loi": "Không tìm thấy"}, HTTPStatus.NOT_FOUND)

    def _doc_bo(self):
        """Đọc bỏ thân yêu cầu trước khi từ chối: đóng kết nối khi còn dữ liệu chưa đọc làm điện thoại không nhận được câu trả lời."""
        try:
            n = int(self.headers.get("Content-Length", "0"))
        except ValueError:
            return
        if 0 < n <= MAX_ANH:
            self.rfile.read(n)

    def _tu_choi_post(self, loi, ma_loi):
        self._doc_bo()
        return self._json({"loi": loi}, ma_loi)

    def do_POST(self):
        path = urlparse(self.path).path
        khach, quet, kiosk = self._co(COOKIE_DT, "ma"), self._co(COOKIE_QUET, "ma_quet"), self._co(COOKIE_KIOSK, "ma_kiosk")
        cam = self._co(COOKIE_CAM, "ma_camera")
        if not khach and not quet and not kiosk and not cam:
            self._doc_bo()
            return self._tu_choi(True)
        if cam and path == "/api/mo-phong/khung":
            if not self._cung_nguon():
                return self._tu_choi_post("Yêu cầu không hợp lệ", HTTPStatus.FORBIDDEN)
            try:
                n = int(self.headers.get("Content-Length", "0"))
            except ValueError:
                n = 0
            if not 0 < n <= 1024 * 1024:
                return self._tu_choi_post("Khung hình không hợp lệ", HTTPStatus.BAD_REQUEST)
            moi, thay = mp_nhan_khung(self.rfile.read(n))
            return self._json({"ma_moi": moi, "thay": thay})
        if kiosk and path in ("/api/kiosk/in", "/api/kiosk/bao-sai"):
            return super().do_POST()
        if path not in ("/api/khai-bao", "/api/quet", "/api/quet-anh") or not (khach if path == "/api/khai-bao" else quet):
            return self._tu_choi_post("Không tìm thấy", HTTPStatus.NOT_FOUND)
        if not self._cung_nguon():
            return self._tu_choi_post("Yêu cầu không hợp lệ", HTTPStatus.FORBIDDEN)
        if path == "/api/khai-bao":
            return super().do_POST()
        if path == "/api/quet":
            body = self._doc_json()
            if body is None:
                return
            ma = nhan_quet(body.get("ma") if isinstance(body, dict) else None)
            return self._json({"ma": ma}) if ma else self._json({"loi": "Mã quét không phải mã khai báo"}, HTTPStatus.BAD_REQUEST)
        return self._quet_anh()

    def _quet_anh(self):
        """Trình duyệt không tự đọc được mã vạch (ví dụ iPhone): gửi ảnh, máy chủ đọc bằng zxingcpp."""
        try:
            n = int(self.headers.get("Content-Length", "0"))
        except ValueError:
            n = 0
        if not 0 < n <= MAX_ANH:
            return self._json({"loi": "Ảnh không hợp lệ"}, HTTPStatus.BAD_REQUEST)
        data = self.rfile.read(n)
        try:
            import zxingcpp
            from PIL import Image
            doc = zxingcpp.read_barcodes(Image.open(io.BytesIO(data)).convert("L"))
        except ImportError:
            return self._json({"loi": "Máy chủ không đọc được ảnh mã vạch; hãy nhập mã bằng tay"}, HTTPStatus.NOT_IMPLEMENTED)
        except Exception:
            return self._json({"ma": None})
        for kq in doc:
            if not kq.text.lstrip()[:1].isalpha():       # mã vạch hàng hóa chỉ toàn số: không phải mã đăng ký
                continue
            ma = nhan_quet(kq.text)
            if ma:
                return self._json({"ma": ma})
        return self._json({"ma": None})


class MayChuHttps(ThreadingHTTPServer):
    """Bắt tay TLS trong luồng riêng của từng kết nối, để một điện thoại chậm không chặn các máy khác."""
    daemon_threads = True

    def __init__(self, dia_chi, handler, ssl_context):
        self.ssl_context = ssl_context
        super().__init__(dia_chi, handler)

    def finish_request(self, request, client_address):
        request.settimeout(30)
        try:
            tls = self.ssl_context.wrap_socket(request, server_side=True)
        except (OSError, ValueError):
            return          # điện thoại chưa chấp nhận chứng chỉ, hoặc kết nối không phải HTTPS
        try:
            self.RequestHandlerClass(tls, client_address, self)
        finally:
            tls.close()

    def handle_error(self, request, client_address):
        sys.stderr.write(f"[điện thoại {client_address[0]}] kết nối bị ngắt ({sys.exc_info()[0].__name__})\n")


def mo_cong_dien_thoai(host, port):
    ip = ip_lan()
    if not ip:
        sys.exit("Máy chưa nối mạng nên không mở được cổng cho điện thoại.")
    try:
        crt, key = tao_chung_chi(CHUNG_CHI, ip)
    except ImportError:
        sys.exit("Cần thư viện cryptography cho chế độ điện thoại:  pip install cryptography")
    ctx = ssl.SSLContext(ssl.PROTOCOL_TLS_SERVER)
    ctx.minimum_version = ssl.TLSVersion.TLSv1_2
    ctx.load_cert_chain(str(crt), str(key))
    GHEP["ma"] = secrets.token_urlsafe(8)
    srv = MayChuHttps((host, port), DienThoaiHandler, ctx)
    GHEP["url"] = f"https://{ip}:{port}/?k={GHEP['ma']}"
    GHEP["ma_quet"] = secrets.token_urlsafe(8)
    GHEP["url_quet"] = f"https://{ip}:{port}/quet?s={GHEP['ma_quet']}"
    GHEP["ma_camera"] = secrets.token_urlsafe(8)
    GHEP["url_camera"] = f"https://{ip}:{port}/camera?c={GHEP['ma_camera']}"
    GHEP["ma_kiosk"] = ma_kiosk()
    GHEP["url_kiosk"] = f"https://{ip}:{port}/kiosk?q={GHEP['ma_kiosk']}"
    threading.Thread(target=srv.serve_forever, daemon=True).start()
    return srv


def ip_lan():
    try:
        with socket.socket(socket.AF_INET, socket.SOCK_DGRAM) as s:
            s.connect(("10.255.255.255", 1))
            return s.getsockname()[0]
    except OSError:
        return None


def main():
    # Console Windows hay dùng bảng mã cũ (cp1252) nên in tiếng Việt sẽ lỗi nếu không ép UTF-8.
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(encoding="utf-8", errors="replace")
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--host", default="127.0.0.1", help="mặc định 127.0.0.1; dùng 0.0.0.0 để thiết bị khác truy cập")
    ap.add_argument("--port", type=int, default=8000)
    ap.add_argument("--open", action="store_true", help="tự mở trình duyệt")
    ap.add_argument("--db", help="đường dẫn file JSON lưu khai báo (mặc định data/khai_bao.json)")
    ap.add_argument("--tai-khoan", help="đường dẫn file JSON tài khoản quản lý (mặc định data/tai_khoan.json)")
    ap.add_argument("--dien-thoai", action="store_true", help="cho điện thoại cùng mạng khai báo qua HTTPS + mã ghép đôi")
    ap.add_argument("--cong-https", type=int, default=8443, help="cổng HTTPS cho điện thoại (mặc định 8443)")
    ap.add_argument("--host-dien-thoai", default="0.0.0.0", help=argparse.SUPPRESS)   # dùng khi kiểm thử: 127.0.0.1
    ap.add_argument("--rpa-worker", help=argparse.SUPPRESS)          # dùng khi kiểm thử: thay tools/rpa_web.py
    ap.add_argument("--rpa-giay-moi-o", type=float, help='số giây cho mỗi ô RPA điền vào OH (ghi đè "rpa_giay_moi_o" trong data/cau_hinh.json; 0 = nhanh nhất)')
    ap.add_argument("--khong-mo-word", action="store_true", help=argparse.SUPPRESS)   # dùng khi kiểm thử
    ap.add_argument("--khai-bao-tu-do", action="store_true", help=argparse.SUPPRESS)  # kiểm thử cũ: khai báo không cần mã khám
    ap.add_argument("--web-bung", help="thư mục lưu file xuất cho RPA (mặc định: web bung/ cạnh server.py)")
    ap.add_argument("--cho-benh-vien-tu-xa", action="store_true", help="cho tài khoản bệnh viện đăng nhập từ máy khác (nên có HTTPS)")
    a = ap.parse_args()
    if a.db:
        global DB_FILE
        DB_FILE = Path(a.db).resolve()
    if a.tai_khoan:
        global TAI_KHOAN_FILE
        TAI_KHOAN_FILE = Path(a.tai_khoan).resolve()
    if a.web_bung:
        global WEB_BUNG, NHAT_KY_XUAT, NHAT_KY_OH
        WEB_BUNG = Path(a.web_bung).resolve()
        NHAT_KY_XUAT = WEB_BUNG.parent / "nhat_ky_xuat.jsonl"
        NHAT_KY_OH = WEB_BUNG.parent / "nhat_ky_oh.jsonl"
        global NHAT_KY_SUA
        NHAT_KY_SUA = WEB_BUNG.parent / "nhat_ky_sua.jsonl"
        global NHAT_KY_KIOSK, BAO_SAI_FILE, KIOSK_FILE
        NHAT_KY_KIOSK, BAO_SAI_FILE, KIOSK_FILE = (WEB_BUNG.parent / n for n in ("nhat_ky_kiosk.jsonl", "bao_sai.json", "kiosk.json"))
    if a.rpa_worker:
        global OH_WORKER
        OH_WORKER = Path(a.rpa_worker).resolve()
    if a.rpa_giay_moi_o is not None:
        global GIAY_MOI_O
        GIAY_MOI_O = a.rpa_giay_moi_o
    global BV_TU_XA, KHONG_MO_FILE, BAT_BUOC_MA, CONG_HTTP
    BV_TU_XA = a.cho_benh_vien_tu_xa
    KHONG_MO_FILE = a.khong_mo_word
    BAT_BUOC_MA = not a.khai_bao_tu_do
    CONG_HTTP = a.port

    for p in (CFG_FILE, ADDR_CSV, WEB / "index.html"):
        if not p.exists():
            sys.exit(f"Thiếu file: {p}")
    srv = ThreadingHTTPServer((a.host, a.port), Handler)
    print(f"Ứng dụng đang chạy: http://127.0.0.1:{a.port}")
    print(f"Trang quản lý (bệnh viện / công ty khách hàng): http://127.0.0.1:{a.port}/quan-ly  — {len(doc_tai_khoan())} tài khoản")
    print(f"Kiosk tự phục vụ trên máy này: http://127.0.0.1:{a.port}/kiosk")
    print(f"Mô phỏng quầy tự in (camera điện thoại + kiosk): http://127.0.0.1:{a.port}/user")
    print(f"Hộp thư Zalo giả lập (tin mời khai báo đã gửi): http://127.0.0.1:{a.port}/zalo")
    if a.host == "0.0.0.0" and ip_lan():
        print(f"Thiết bị khác cùng mạng mở: http://{ip_lan()}:{a.port}")
        print("LƯU Ý: kết nối này không mã hóa (kể cả mật khẩu trang quản lý); chỉ dùng trong mạng tin cậy.")
    if a.dien_thoai:
        mo_cong_dien_thoai(a.host_dien_thoai, a.cong_https)
        print("\nĐIỆN THOẠI CÙNG MẠNG - khách khai báo mở đường dẫn sau:")
        print(f"    {GHEP['url']}")
        print("Điện thoại của nhân viên dùng để quét mã vạch mở đường dẫn sau:")
        print(f"    {GHEP['url_quet']}")
        print("Máy KIOSK tự phục vụ ở máy khác mở (mã cố định, chỉ cần ghép một lần):")
        print(f"    {GHEP['url_kiosk']}")
        print("Điện thoại làm camera cho trang mô phỏng /user (mã QR cũng hiện trên trang /user):")
        print(f"    {GHEP['url_camera']}")
        print('    Trình duyệt cảnh báo chứng chỉ: bấm "Nâng cao" → "Tiếp tục". Nếu Windows hỏi về tường lửa: bấm "Cho phép".\n')
    print(f"Dữ liệu khai báo lưu tại: {DB_FILE}", flush=True)
    print("Nhấn Ctrl+C để dừng.")
    if a.open:
        webbrowser.open(f"http://127.0.0.1:{a.port}")
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        print("\nĐã dừng.")
    finally:
        srv.server_close()


if __name__ == "__main__":
    main()
