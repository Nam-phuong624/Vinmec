"""Kiểm thử đổi địa chỉ CCCD → xã/tỉnh mới nhất và ghi Excel tổng. Chạy: python test_dia_chi_moi.py (không cần pytest, không cần python-docx)."""
import os
import sys
import tempfile
import types
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
sys.path.insert(0, str(HERE.parent / 'RPA'))
os.environ['DS_BUNG_DIR'] = tempfile.mkdtemp()
os.environ['TONG_HOP_XLSX'] = str(Path(tempfile.mkdtemp()) / 'tong_hop.xlsx')

import dia_chi_moi as d
from openpyxl import load_workbook

CASES = [
    # (địa chỉ trên thẻ, xã mới, tỉnh mới, trạng thái)
    ('Thôn 3, Xã Châu Sơn, Huyện Ba Vì, Hà Nội', 'Xã Cổ Đô', 'Thành phố Hà Nội', d.OK_CU),            # xã cũ → xã mới
    ('Thôn 3, Xã Phú Hồng, Huyện Ba Vì, Hà Nội', 'Xã Cổ Đô', 'Thành phố Hà Nội', d.OK_CU),            # qua_don_vi (xã đổi tên 2 lần) → xã mới
    ('Thôn 3, Xã Cổ Đô, Hà Nội', 'Xã Cổ Đô', 'Thành phố Hà Nội', d.OK_MOI),                          # đã là địa chỉ mới
    ('Thôn 1, Xã Châu Sơn, Huyện Sai, Hà Nội, Việt Nam', 'Xã Cổ Đô', 'Thành phố Hà Nội', d.OK_CU),     # huyện sai, có "Việt Nam"
    ('Phường 5, Quận 3, TP. Hồ Chí Minh', 'Phường Bàn Cờ', 'Thành phố Hồ Chí Minh', d.OK_CU),
    ('Xã Tây Đằng, Huyện Ba Vì, Hà Nội', '', '', d.NHIEU),                                            # xã cũ chia cho nhiều xã mới: không đoán
    ('Xã Không Có, Huyện Z, Hà Nội', '', '', d.KHONG_THAY),
    ('Hà Nội', '', '', d.KHONG_TACH),
]


def main():
    assert d.get_mapper() is not None, 'Không thấy tat-ca.csv'
    for address, xa, tinh, status in CASES:
        got = d.convert(address)
        assert (got['xa'], got['tinh'], got['status']) == (xa, tinh, status), (address, got)
    assert 'Minh Châu' in d.convert('Xã Tây Đằng, Huyện Ba Vì, Hà Nội')['note']

    # Excel tổng: mỗi lần quét thêm một dòng, STT tăng, số 0 đầu của CCCD được giữ
    person = dict(cccd='001085000001', name='Nguyễn Văn Mẫu', dob='15/03/1985', sex='nam', issued='01/01/2022')
    for address in (CASES[0][0], CASES[5][0]):
        msg = d.record(person, d.convert(address))
        assert msg.startswith('Đã ghi'), msg
    sheet = load_workbook(os.environ['TONG_HOP_XLSX']).active
    rows = list(sheet.iter_rows(values_only=True))
    assert rows[0] == tuple(d.HEADERS), rows[0]
    assert len(rows) == 3 and [r[0] for r in rows[1:]] == [1, 2], rows
    assert rows[1][2] == '001085000001' and rows[1][5] == 'Nam' and rows[1][7:10] == ('Xã Cổ Đô', 'Thành phố Hà Nội', d.OK_CU), rows[1]
    assert rows[2][7] in (None, '') and rows[2][9] == d.NHIEU, rows[2]

    # Form phiếu: dùng xã/tỉnh mới, bỏ thôn/số nhà (stub python-docx vì chỉ kiểm tra build_values)
    for name in ('docx', 'docx.oxml', 'docx.oxml.ns'):
        sys.modules.setdefault(name, types.ModuleType(name))
    sys.modules['docx'].Document = object
    sys.modules['docx.oxml.ns'].qn = lambda x: x
    import fill
    row = {'line': 2, 'values': {'Patient Last Name': 'Nguyễn', 'Patient Middle Name': 'Văn', 'Patient Given Name': 'Mẫu', 'Sex': 'Nam',
                                 'Date Of Birth': '15/03/1985', 'National ID': '001085000001', 'Patient Address': ''}}
    scan = dict(cccd='001085000001', old_id='', name='Nguyễn Văn Mẫu', dob='15031985', sex='Nam', address=CASES[0][0], issued='01012022')
    values = fill.build_values(row, scan)
    assert (values['TINH'], values['PHUONG_XA']) == ('Thành phố Hà Nội', 'Xã Cổ Đô') and 'SO_NHA' not in values, values
    assert values['P2_DIA_CHI'] == 'Xã Cổ Đô, Thành phố Hà Nội'
    scan['address'] = CASES[6][0]               # không đổi được → giữ nguyên địa chỉ trên thẻ
    values = fill.build_values(row, scan)
    assert values['TINH'] == 'Hà Nội' and values['PHUONG_XA'] == 'Huyện Z' and values['P2_DIA_CHI'] == CASES[6][0], values
    print('OK:', len(CASES), 'ca đổi địa chỉ, Excel tổng, form phiếu')


if __name__ == '__main__':
    main()
