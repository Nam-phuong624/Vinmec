"""Chụp phần THÔNG TIN CÁ NHÂN đã điền trên phiếu khám (.docx) thành ảnh PNG.

Dùng:  python tools/phieu_ra_anh.py <phiếu.docx> <thư mục ảnh> [số thứ tự ảnh đầu tiên] [--day-du]
       --day-du: chụp cả các trang có dữ liệu được điền (trang 1, 2, 4 và phần trên trang 5).

Word (chạy ẩn, tiến trình riêng, không đụng tài liệu đang mở) xuất phiếu ra PDF đúng như khi in; PyMuPDF cắt phần đầu
của "Phiếu sàng lọc" (trang 2) và "Giấy khám sức khỏe" (trang 4). Cần: Microsoft Word, pywin32, PyMuPDF.
"""
import sys
import tempfile
import unicodedata
from pathlib import Path

# (tên ảnh, chữ nhận ra trang, chữ nhận ra chỗ kết thúc phần thông tin cá nhân)
PHAN = [
    ("phieu-kham_trang-2_thong-tin-ca-nhan", "PHIẾU SÀNG LỌC", "Sàng lọc ban đầu"),
    ("phieu-kham_trang-4_thong-tin-ca-nhan", "Số CCCD", "TIỀN SỬ BỆNH CỦA"),
]
# --day-du: trang 1, 2, 4 chụp cả trang (None); trang 5 đến trước phần khám
PHAN_DAY_DU = [
    ("phieu_trang-1_danh-muc-goi-kham_pid", "DANH MỤC GÓI KHÁM", None),
    ("phieu_trang-2_sang-loc", "PHIẾU SÀNG LỌC", None),
    ("phieu_trang-4_hanh-chinh_tien-su", "Số CCCD", None),
    ("phieu_trang-5_cam-doan", "Người đề nghị khám sức khỏe", "KHÁM THỂ LỰC"),
]


def chuan(s):
    return " ".join(unicodedata.normalize("NFC", s).split())


def ra_pdf(docx, pdf):
    import win32com.client
    word = win32com.client.DispatchEx("Word.Application")     # tiến trình Word riêng: Quit() không đóng Word của người dùng
    try:
        word.Visible = False
        word.DisplayAlerts = 0
        tai_lieu = word.Documents.Open(str(docx), ReadOnly=True, AddToRecentFiles=False)
        try:
            tai_lieu.ExportAsFixedFormat(str(pdf), 17)        # 17 = PDF
        finally:
            tai_lieu.Close(False)
    finally:
        word.Quit()


def main():
    sys.stdout.reconfigure(encoding="utf-8")
    tham_so = [a for a in sys.argv[1:] if a != "--day-du"]
    if len(tham_so) < 2:
        sys.exit(__doc__)
    cac_phan = PHAN_DAY_DU if "--day-du" in sys.argv else PHAN
    docx, ra = Path(tham_so[0]).resolve(), Path(tham_so[1]).resolve()
    so = int(tham_so[2]) if len(tham_so) > 2 else 1
    ra.mkdir(parents=True, exist_ok=True)
    try:
        import pymupdf as fitz                      # tên mới của PyMuPDF
    except ImportError:
        import fitz
    with tempfile.TemporaryDirectory() as tam:
        pdf = Path(tam) / "phieu.pdf"
        ra_pdf(docx, pdf)
        with fitz.open(pdf) as tai_lieu:
            for ten, dau_trang, het in cac_phan:
                trang = next((p for p in tai_lieu if dau_trang in chuan(p.get_text())), None)
                if trang is None:
                    sys.exit(f"Không tìm thấy trang có “{dau_trang}” trong phiếu")
                dong = [(fitz.Rect(d["bbox"]), chuan("".join(s["text"] for s in d["spans"])))
                        for khoi in trang.get_text("dict")["blocks"] for d in khoi.get("lines", [])]
                if het:
                    day = min((r.y0 for r, t in dong if het in t), default=trang.rect.height) - 3
                    tren = [r for r, t in dong if t and r.y1 <= day]
                    vung, dpi = fitz.Rect(20, max(0, min(r.y0 for r in tren) - 14), trang.rect.width - 20, day), 170
                else:
                    vung, dpi = trang.rect, 130
                anh = ra / f"{so:02d}_{ten}.png"
                trang.get_pixmap(dpi=dpi, clip=vung).save(anh)
                print(f"đã lưu {anh.name} (trang {trang.number + 1}/{tai_lieu.page_count})")
                if cac_phan is PHAN:
                    print(trang.get_text("text", clip=vung).strip())
                so += 1


if __name__ == "__main__":
    main()
