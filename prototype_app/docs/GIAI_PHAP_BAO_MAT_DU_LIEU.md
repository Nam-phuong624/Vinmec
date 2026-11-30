# Giải pháp bảo mật dữ liệu khách hàng: che thông tin trên file Excel, RPA vẫn nhập đủ vào OH

> **Trạng thái** (cập nhật 30/11/2026): **đã triển khai** mã hóa trường nhạy cảm trong `data/khai_bao.json` và `data/danh_sach_kham.json` (AES-256-GCM, khóa bọc bằng DPAPI; xem README mục "Mã hóa dữ liệu" và `tools/ma_hoa_du_lieu.py`). **Chưa triển khai**: che Excel + cột mã hóa và phần sửa RPA (mục 3, 7), mật khẩu mở khóa (mục 5). File Excel xuất cho RPA vẫn là chữ thường, có đủ CCCD và số điện thoại.

## 1. Mục tiêu và phạm vi

- Người vào được máy tính **không đọc được** họ tên, ngày sinh, số điện thoại, CCCD, địa chỉ khi mở file Excel.
- RPA vẫn nhập **đầy đủ, đúng** dữ liệu vào OH.
- **Không che trên OH**: OH là phần mềm đóng, ai đăng nhập được OH thì xem được. Phạm vi chỉ là các file trên máy.

## 2. Nguyên tắc

Không thể "che" trong file rồi mong khôi phục: từ `091****678` không suy ra được số thật. Mỗi giá trị cần hai dạng:

1. **Bản che** để người đọc.
2. **Bản mã hóa** chứa dữ liệu thật, chỉ RPA giải được, và chỉ giải trong bộ nhớ đúng lúc nhập.

```
Khách gửi → app lưu (mã hóa) → xuất Excel: ô hiển thị = bản che + một cột mã hóa
          → RPA giải mã trong bộ nhớ → OH nhận đủ → file lỗi, báo cáo, nhật ký vẫn che
```

## 3. Bản che trên Excel

| Họ | Đệm | Tên | Ngày sinh | Số điện thoại | CCCD | Dữ liệu bảo vệ |
| --- | --- | --- | --- | --- | --- | --- |
| NGUYỄN | V\*\* | A\* | \*\*/\*\*/1975 | 091\*\*\*\*678 | \*\*\*\*\*\*\*\*2345 | *(chuỗi mã hóa)* |

- Địa chỉ cũng che.
- Nếu ai đó **sửa tay** một ô đã che, RPA phải **báo lỗi**, không được âm thầm dùng dữ liệu trong cột mã hóa.
- Chuỗi mã hóa gắn với mã khai báo `KS-xxxx` để không bị chép sang dòng khác.
- File danh sách bung thông thường (không có cột mã hóa) vẫn chạy như cũ.

## 4. Nơi dữ liệu đang lộ và cách xử lý

| Nơi | Hiện tại | Đề xuất |
| --- | --- | --- |
| `data/khai_bao.json` | **Đã mã hóa** (30/11/2026): ngày sinh, SĐT, giấy tờ, thông tin bổ sung, tiền sử bệnh; họ tên, giới tính, tuổi còn chữ thường | **Mã hóa ngay khi khách gửi**. Nếu chỉ che Excel, người vào máy chỉ cần mở file này. |
| `web bung\<ngày>\DS_app_*.xlsx` | Chữ thường | Bản che + cột mã hóa |
| `ds lỗi*.xlsx` | Chữ thường; lý do lỗi có thể in nguyên địa chỉ | Che |
| `bao_cao_thay_doi.xlsx` | Giá trị trước và sau khi sửa | Che |
| `nhat_ky_thay_doi.jsonl` | Giá trị trước và sau khi sửa | **Mã hóa** (chức năng Khôi phục cần giá trị cũ) |
| Cửa sổ RPA | Hiện đủ mọi cột | Che; muốn xem đủ phải bấm "Hiện" và nhập lại mật khẩu, có ghi nhật ký |
| Nháp trên trình duyệt máy tính bảng/điện thoại | Chữ thường đến khi gửi | Giữ như hiện tại (xóa sau khi gửi); cân nhắc tắt lưu nháp trên thiết bị dùng chung |

## 5. Khóa giải mã

Khóa **không được** nằm trong file cạnh dữ liệu. Đề xuất dùng **DPAPI của Windows** (`CryptProtectData`, gọi qua `ctypes`, không cần cài thêm thư viện):

- Chỉ đúng tài khoản Windows đã mã hóa mới giải được, nên **server app và RPA phải chạy cùng một tài khoản Windows**.
- Chép file sang máy khác hoặc tài khoản khác thì không đọc được.
- **Không chống được** người đang dùng chính tài khoản đó. Muốn chặn thì thêm **mật khẩu mở khóa** nhập khi khởi động (khóa chỉ nằm trong bộ nhớ); đổi lại sau mỗi lần khởi động phải có người mở khóa.
- **Cài lại Windows hoặc mất tài khoản là mất dữ liệu** → phải có quy định sao lưu/khôi phục.

## 6. Chống được ai

| Người truy cập trái phép là | Che trên màn hình | Mã hóa theo tài khoản Windows | Thêm mật khẩu mở khóa |
| --- | --- | --- | --- |
| Người nhìn trộm màn hình | Được | Không | Không |
| Người dùng tài khoản Windows khác | Không | Được | Được |
| Người sao chép file hoặc lấy ổ đĩa | Không | Được | Được |
| Người dùng đúng tài khoản, phần mềm đang mở khóa | Một phần | Không | Không |
| Quản trị viên máy hoặc mã độc | Không | Không | Không |

Biện pháp hiệu quả và rẻ cho tình huống "người khác vào được máy": mỗi người một tài khoản Windows, tự khóa màn hình, bật BitLocker, giới hạn quyền thư mục dữ liệu, và **xóa dữ liệu sau khi đã vào OH** theo thời hạn quy định.

## 7. Phần cần sửa

| Nơi | Thay đổi |
| --- | --- |
| `server.py` | Mã hóa khi lưu, giải mã khi hiển thị trang quản lý; chuyển bản ghi cũ sang dạng mã hóa; xuất Excel dạng che + cột mã hóa |
| `tools/xuat_cho_rpa.py` | Cùng định dạng che + cột mã hóa |
| `RPA/shared/excel.py`, `RPA/rpa_tool/` | Giải mã trước khi nhập OH; che cửa sổ, thông báo, báo cáo; mã hóa nhật ký; đóng gói lại `RPA_OHDemo.exe` |

Ước lượng: **1,5–2 ngày công**, gồm kiểm thử (là ước lượng, chưa đo).

## 8. Việc cần quyết định trước khi triển khai

1. "Người khác" cần chặn là **tài khoản Windows khác** hay **cùng tài khoản đang mở**? (quyết định có cần mật khẩu mở khóa)
2. Nhân viên có bắt buộc **mở đọc được** file Excel không? (che thì chỉ còn đọc được bản che)
3. Thời hạn giữ dữ liệu sau khi đã vào OH, và ai chịu trách nhiệm sao lưu khóa.
4. Hỏi bộ phận pháp chế: CCCD và dữ liệu sức khỏe là dữ liệu cá nhân nhạy cảm.
