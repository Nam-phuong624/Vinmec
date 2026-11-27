"""Điền phần còn lại của phiếu khám từ bản khai trên app, sau khi In_Phieu/fill.py đã điền các ô có sẵn:
tiền sử gia đình, tiền sử bản thân (trang 4) và PID trong khung ở đầu trang 2.

Các chỗ này là chữ in sẵn (không phải content control) nên sửa thẳng trên file đã tạo; KHÔNG sửa file mẫu của In_Phieu.
Mẫu khác dự kiến (thiếu chỗ, câu hỏi không khớp) thì ném ValueError, không tích bừa.
"""
import copy
import unicodedata

from docx import Document
from docx.oxml.ns import qn

TRONG, TICH = "☐", "☒"


def _chu(el):
    return "".join(t.text or "" for t in el.iter(qn("w:t")))


def _chuan(s):
    return " ".join(unicodedata.normalize("NFC", str(s)).split()).casefold()


def _tich(el, thu=0):
    """Đổi ô vuông thứ `thu` (đếm từ 0) trong phần tử thành ô đã tích."""
    dem = 0
    for t in el.iter(qn("w:t")):
        chu = t.text or ""
        for i, c in enumerate(chu):
            if c in (TRONG, TICH):
                if dem == thu:
                    t.text = chu[:i] + TICH + chu[i + 1:]
                    return
                dem += 1
    raise ValueError("Mẫu phiếu thiếu ô đánh dấu")


def _run_sau(run, chu=None, dam=False, tab=False):
    """Thêm một run ngay sau `run`, cùng định dạng (tùy chọn in đậm), chứa chữ hoặc dấu tab."""
    moi = run.makeelement(qn("w:r"), {})
    rpr = run.find(qn("w:rPr"))
    rpr = copy.deepcopy(rpr) if rpr is not None else run.makeelement(qn("w:rPr"), {})
    if dam and rpr.find(qn("w:b")) is None:
        rpr.insert(0, rpr.makeelement(qn("w:b"), {}))
    moi.append(rpr)
    if tab:
        moi.append(moi.makeelement(qn("w:tab"), {}))
    else:
        t = moi.makeelement(qn("w:t"), {"{http://www.w3.org/XML/1998/namespace}space": "preserve"})
        t.text = chu
        moi.append(t)
    run.addnext(moi)
    return moi


def _doan(doc, bat_dau):
    p = next((p for p in doc.element.body.iter(qn("w:p")) if _chu(p).startswith(bat_dau)), None)
    if p is None:
        raise ValueError(f"Mẫu phiếu không có dòng “{bat_dau}”")
    return p


def _gia_dinh(doc, ts):
    co = bool(ts.get("co"))
    _tich(_doan(doc, "a) "), 1 if co else 0)                     # "a) ☐ Không   b) ☐ Có"
    ten = ", ".join(x for x in [*(ts.get("benh") or []), ts.get("benh_khac")] if x)
    if co and ten:
        p = _doan(doc, "Nếu “có”, đề nghị ghi cụ thể tên bệnh")
        run = p.findall(qn("w:r"))[-1]
        tab = run.find(qn("w:tab"))
        if tab is not None:
            run.remove(tab)
        sau = _run_sau(run, ten, dam=True)
        if tab is not None:
            _run_sau(sau, tab=True)                              # giữ đường chấm đến hết dòng


def _ban_than(doc, ts):
    tra_loi = {int(x["stt"]): x for x in ts.get("tra_loi") or []}
    if not tra_loi:
        return
    bang = next((b for b in doc.tables if len(b.columns) == 8 and b.rows[0].cells[0].text.strip() == "STT"), None)
    if bang is None:
        raise ValueError("Mẫu phiếu không có bảng tiền sử bản thân")
    da = set()
    for hang in bang.rows[1:]:
        o = hang.cells
        for i in (0, 4):                                         # hai nửa bảng: STT | tên bệnh | Có | Không
            stt = o[i].text.strip()
            if not stt.isdigit() or int(stt) not in tra_loi:
                continue
            x, mau = tra_loi[int(stt)], _chuan(o[i + 1].text)
            cau = _chuan(x.get("cau_hoi", ""))
            if not (mau == cau or (cau == "bệnh khác" and mau.startswith(cau))):
                raise ValueError(f"Câu {stt} trên mẫu phiếu không khớp câu hỏi trong bản khai")
            _tich((o[i + 2] if x.get("tra_loi") == "co" else o[i + 3])._tc)
            if cau == "bệnh khác" and x.get("tra_loi") == "co" and ts.get("benh_khac"):
                run = o[i + 1]._tc.find(qn("w:p")).findall(qn("w:r"))[0]
                for t in o[i + 1]._tc.iter(qn("w:t")):
                    t.text = ""
                run.find(qn("w:t")).text = "Bệnh khác (ghi rõ): "
                run.find(qn("w:t")).set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                _run_sau(run, ts["benh_khac"], dam=True)
            da.add(int(stt))
    if da != set(tra_loi):
        raise ValueError("Mẫu phiếu thiếu một số câu tiền sử bản thân")


def _pid_trang_2(doc, pid):
    for bang in doc.tables:
        o = bang.rows[0].cells
        if len(o) == 3 and "PHIẾU SÀNG LỌC" in o[1].text and o[2].text.strip() == "PID":
            run = o[2]._tc.find(qn("w:p")).findall(qn("w:r"))[-1]
            _run_sau(run, ": " + pid)
            return
    raise ValueError("Mẫu phiếu không có khung PID ở trang 2")


def dien(duong_dan, rec, pid=""):
    """Sửa file .docx tại `duong_dan` theo bản khai `rec`."""
    doc = Document(str(duong_dan))
    if rec.get("tien_su_gia_dinh"):
        _gia_dinh(doc, rec["tien_su_gia_dinh"])
    if rec.get("tien_su_ban_than"):
        _ban_than(doc, rec["tien_su_ban_than"])
    if pid:
        _pid_trang_2(doc, pid)
    doc.save(str(duong_dan))
