# -*- coding: utf-8 -*-
"""Kiểm thử luồng khách lẻ (chỉ dữ liệu giả lập, CSDL tạm — không đụng data/ thật).

Chạy (từ thư mục prototype_app):   python tests/test_khach_le.py
Gồm: kiểm tra chéo CCCD, token QR (hết hạn, dùng lại, đổi mã, giới hạn thử), quy tắc tra PID (0 khớp, 1 khớp, mơ hồ),
lưu bản khai khách lẻ (mã KL, người giám hộ, mã hóa, không ảnh hưởng số đếm mã KS của khách đoàn).
"""
import importlib.util
import json
import shutil
import sqlite3
import sys
import tempfile
import unittest
from datetime import date
from pathlib import Path

APP = Path(__file__).resolve().parents[1]


def nap_server(thu_muc):
    spec = importlib.util.spec_from_file_location("ksk_server_test_le", APP / "server.py")
    sv = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(sv)
    sv.DB_FILE = Path(thu_muc) / "ksk.db"
    sv.WEB_BUNG = Path(thu_muc) / "web bung"
    return sv


TMP = tempfile.mkdtemp(prefix="ksk-test-le-")
SV = nap_server(TMP)


def tearDownModule():
    shutil.rmtree(TMP, ignore_errors=True)


class KiemTraCccd(unittest.TestCase):
    k = staticmethod(SV.kiem_tra_cccd)

    def test_dung(self):
        self.assertIsNone(self.k("001090123456", "1990-05-12", "Nam"))      # 1900–1999, Nam → 0; năm 90
        self.assertIsNone(self.k("079190123456", "1990-05-12", "Nữ"))       # 1900–1999, Nữ → 1
        self.assertIsNone(self.k("001205123456", "2005-01-31", "Nam"))      # 2000–2099, Nam → 2; năm 05
        self.assertIsNone(self.k("001310123456", "2010-12-01", "Nữ"))       # 2000–2099, Nữ → 3
        self.assertIsNone(self.k("001400123456", "2100-01-01", "Nam"))      # 2100–2199, Nam → 4

    def test_sai_ma_the_ky(self):
        self.assertEqual(self.k("001005123456", "2005-01-31", "Nam"), SV.CCCD_KHONG_KHOP)   # sinh 2005 nhưng mã thế kỷ 1900
        self.assertEqual(self.k("001290123456", "1990-05-12", "Nam"), SV.CCCD_KHONG_KHOP)   # sinh 1990 nhưng mã 2000

    def test_sai_gioi_tinh(self):
        self.assertEqual(self.k("001190123456", "1990-05-12", "Nam"), SV.CCCD_KHONG_KHOP)
        self.assertEqual(self.k("001205123456", "2005-01-31", "Nữ"), SV.CCCD_KHONG_KHOP)

    def test_sai_nam(self):
        self.assertEqual(self.k("001091123456", "1990-05-12", "Nam"), SV.CCCD_KHONG_KHOP)
        self.assertEqual(self.k("001206123456", "2005-01-31", "Nam"), SV.CCCD_KHONG_KHOP)

    def test_sai_do_dai(self):
        for so in ("00109012345", "0010901234567", "", "00109012345a", None):
            self.assertEqual(self.k(so, "1990-05-12", "Nam"), "Số CCCD gồm 12 chữ số", so)


class TokenQr(unittest.TestCase):
    def setUp(self):
        SV.QUAY.update(tokens={}, hien=None, seq=0)
        SV.LE_PHIEN.clear()
        SV.LE_THU.clear()

    def test_dung_mot_lan(self):
        t = SV.quay_token(now=1000)["token"]
        self.assertGreaterEqual(len(t), 22)                                  # ≥ 128 bit
        phien, loi = SV.dung_token(t, "10.0.0.5", now=1010)
        self.assertTrue(phien)
        self.assertIsNone(loi)
        self.assertEqual(SV.dung_token(t, "10.0.0.6", now=1011), (None, SV.QUET_LAI))   # dùng lại
        self.assertNotEqual(SV.quay_token(now=1012)["token"], t)            # vừa có người dùng: màn hình đổi mã ngay

    def test_het_han(self):
        t = SV.quay_token(now=1000)["token"]
        self.assertEqual(SV.dung_token(t, "10.0.0.5", now=1000 + SV.TOKEN_HAN_GIAY), (None, SV.QUET_LAI))

    def test_doi_ma_sau_60_giay_ma_cu_van_dung_trong_90_giay(self):
        t1 = SV.quay_token(now=1000)["token"]
        self.assertEqual(SV.quay_token(now=1059)["token"], t1)
        t2 = SV.quay_token(now=1060)["token"]
        self.assertNotEqual(t1, t2)
        self.assertTrue(SV.dung_token(t1, "10.0.0.5", now=1080)[0])        # người vừa quét mã cũ (còn trong 90 giây)

    def test_sai_ma_va_gioi_han_theo_ip(self):
        self.assertEqual(SV.dung_token("khongcoma-khongcoma-xx", "10.0.0.9", now=1000), (None, SV.QUET_LAI))
        self.assertEqual(SV.dung_token("<script>", "10.0.0.9", now=1000), (None, SV.QUET_LAI))
        for i in range(SV.LE_THU_GIOI_HAN[0]):
            SV.dung_token("sai" * 8, "10.0.0.7", now=2000 + i)
        t = SV.quay_token(now=2020)["token"]
        phien, loi = SV.dung_token(t, "10.0.0.7", now=2021)                 # IP đã thử sai quá nhiều: chặn cả mã đúng
        self.assertIsNone(phien)
        self.assertIn("quá nhiều", loi)
        self.assertTrue(SV.dung_token(t, "10.0.0.8", now=2022)[0])          # IP khác không bị ảnh hưởng

    def test_phien_30_phut(self):
        t = SV.quay_token(now=1000)["token"]
        phien, _ = SV.dung_token(t, "10.0.0.5", now=1000)
        self.assertIsNotNone(SV.phien_le(phien, now=1000 + SV.PHIEN_LE_GIAY - 1))
        self.assertIsNone(SV.phien_le(phien, now=1000 + SV.PHIEN_LE_GIAY))
        self.assertIsNone(SV.phien_le("khong-co", now=1000))


class QuyTacTraPid(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        sys.path.insert(0, str(APP / "RPA"))
        try:
            from rpa_tool.ohdemo_engine import classify
        except ImportError as e:                                            # máy không có pywinauto / pywin32
            raise unittest.SkipTest(f"thiếu thư viện RPA: {e}")
        cls.classify = staticmethod(classify)
        cls.rec = {"full_name": "NGUYỄN VĂN AN", "year": "1990", "dob": "12/05/1990", "phone": "0901234567"}

    def test_khong_khop(self):
        self.assertEqual(self.classify([], self.rec)["ket_qua"], "chua_co")
        khac = [{"pid": "P1", "name": "Nguyễn Văn An", "dob": "1985", "phone": "0911111111"},     # cùng tên, khác năm, khác SĐT
                {"pid": "P2", "name": "Nguyễn Văn Anh", "dob": "12/05/1990", "phone": "0901234567"}]
        self.assertEqual(self.classify(khac, self.rec)["ket_qua"], "chua_co")

    def test_mot_khop_theo_cccd(self):
        rows = [{"pid": "P1", "name": "Nguyễn Văn An", "dob": "12/05/1990", "phone": "0901234567", "cccd": "001090123456"}]
        kq = self.classify(rows, self.rec, "001090123456")
        self.assertEqual((kq["ket_qua"], kq["pid"]), ("khop", "P1"))

    def test_mo_ho(self):
        cung = {"pid": "P1", "name": "nguyen van an", "dob": "1990", "phone": ""}
        self.assertEqual(self.classify([cung], self.rec)["ket_qua"], "mo_ho")                       # OH không có CCCD
        self.assertEqual(self.classify([cung], self.rec, "001090123456")["ket_qua"], "mo_ho")       # có CCCD khai nhưng OH thiếu
        sdt = {"pid": "P2", "name": "Nguyễn Văn An", "dob": "1991", "phone": "0901234567"}
        self.assertEqual(self.classify([sdt], self.rec)["ket_qua"], "mo_ho")                        # cùng tên + SĐT, khác năm
        khac_cccd = dict(cung, cccd="001090999999")
        kq = self.classify([khac_cccd], self.rec, "001090123456")
        self.assertEqual(kq["ket_qua"], "mo_ho")
        self.assertIn("khác CCCD", kq["ly_do"])
        hai = [dict(cung, cccd="001090123456"), dict(cung, pid="P9", cccd="001090123456")]
        self.assertEqual(self.classify(hai, self.rec, "001090123456")["ket_qua"], "mo_ho")         # 2 hồ sơ cùng CCCD


def ban_khai(**them):
    cfg = SV.doc_cau_hinh()
    dc = SV.doc_dia_chi()
    tinh = next(iter(dc))
    dia_chi = {"tinh": tinh, "phuong_xa": dc[tinh][0], "so_nha_duong": "Số 1 (giả lập)"}
    p = {"dong_y": True, "loai_khach": "le", "doi_tuong": "lao_dong", "noi_lam_viec_hoc_tap": "", "goi_kham": cfg["goi_kham_le"][0]["ma"],
         "da_kiem_tra_cccd": True, "nguoi_giam_ho": None,
         "ca_nhan": {"ho_ten": "Trần Thị Giả Lập", "gioi_tinh": "Nữ", "ngay_sinh": "1990-05-12", "so_dien_thoai": "0900000001"},
         "giay_to": {"cccd": "001190000001", "ngay_cap": "2021-01-01", "noi_cap": cfg["noi_cap_cccd"][0], "thuong_tru": dia_chi},
         "bo_sung": {"dan_toc": cfg["dan_toc"][0], "nghe_nghiep": "Kế toán", "noi_o_giong_thuong_tru": True, "noi_o_hien_tai": None},
         "gia_dinh": {"khong": True, "benh": [], "benh_khac": ""},
         "ban_than": {"tra_loi": {str(i + 1): "khong" for i in range(len(cfg["tien_su_ban_than"]["cau_hoi"]))}, "benh_khac": ""}}
    for k, v in them.items():
        if isinstance(v, dict) and isinstance(p.get(k), dict):
            p[k] = {**p[k], **v}
        else:
            p[k] = v
    return p


class LuuKhachLe(unittest.TestCase):
    def test_luu_ma_kl_va_ma_hoa(self):
        ma, loi = SV.luu_khai_bao_le(ban_khai())
        self.assertEqual(loi, {})
        self.assertRegex(ma, r"^KL-\d{4}$")
        r = SV.doc_ban_ghi(ma)
        self.assertEqual((r["loai_khach"], r["trang_thai"], r["doi_tuong"]), ("le", "cho_duyet", "lao_dong"))
        self.assertNotIn("cong_ty", r)
        self.assertEqual(SV.chuan_ma(ma.lower().replace("-", " ")), ma)
        nk = json.dumps(SV.doc_nhat_ky("le", ma), ensure_ascii=False)
        self.assertNotIn("001190000001", nk)                                 # nhật ký không có CCCD, tên, SĐT
        self.assertNotIn("GIẢ LẬP", nk)

    def test_duoi_18_can_nguoi_giam_ho(self):
        nam = date.today().year - 10
        cn = {"ngay_sinh": f"{nam}-01-01", "gioi_tinh": "Nam"}
        gt = {"cccd": f"0012{nam % 100:02d}000002", "ngay_cap": f"{nam + 5}-01-01" if nam + 5 <= date.today().year else "2025-01-01"}
        _, loi = SV.luu_khai_bao_le(ban_khai(ca_nhan=cn, giay_to=gt, doi_tuong="hoc_sinh"))
        self.assertIn("giam_ho.ho_ten", loi)
        ma, loi = SV.luu_khai_bao_le(ban_khai(ca_nhan=cn, giay_to=gt, doi_tuong="hoc_sinh",
                                               nguoi_giam_ho={"ho_ten": "Trần Văn Bố", "quan_he": "Bố", "so_dien_thoai": "0900000002"}))
        self.assertEqual(loi, {})
        r = SV.doc_ban_ghi(ma)
        self.assertEqual(r["bo_sung"]["nghe_nghiep"], "Học sinh/Sinh viên")
        self.assertTrue(r["nguoi_giam_ho"]["xac_nhan_dong_y"])
        with sqlite3.connect(SV.csdl_file()) as con:                       # người giám hộ: mã hóa trong CSDL
            tho = con.execute("SELECT nguoi_giam_ho FROM khai_bao WHERE ma = ?", (ma,)).fetchone()[0]
        self.assertNotIn("TRẦN VĂN BỐ", tho)
        self.assertIn("mh1:", tho)

    def test_cccd_khong_khop_tra_loi(self):
        _, loi = SV.luu_khai_bao_le(ban_khai(giay_to={"cccd": "001090000001"}))     # Nữ 1990 nhưng chữ số 4 = 0 (Nam)
        self.assertEqual(loi.get("cccd"), SV.CCCD_KHONG_KHOP)
        _, loi = SV.luu_khai_bao_le(ban_khai(da_kiem_tra_cccd=False, doi_tuong="lao_dong", bo_sung={"nghe_nghiep": ""}))
        self.assertIn("da_kiem_tra_cccd", loi)
        self.assertIn("nghe_nghiep", loi)

    def test_khach_doan_khong_doi_so_dem(self):
        SV.luu_khai_bao_le(ban_khai())
        with SV.csdl() as con:
            so_ks = SV.tt_doc(con, "so_tiep_theo", 1)
            so_le = SV.tt_doc(con, "so_tiep_theo_le", 1)
        self.assertEqual(so_ks, 1)                                           # chưa có bản khách đoàn nào
        self.assertGreater(so_le, 1)
        self.assertEqual(SV.du_lieu_benh_vien(date.today().isoformat())["ban_ghi"], [])   # trang khách đoàn không lẫn khách lẻ


if __name__ == "__main__":
    for s in (sys.stdout, sys.stderr):
        if hasattr(s, "reconfigure"):
            s.reconfigure(encoding="utf-8", errors="replace")
    unittest.main(verbosity=2)
