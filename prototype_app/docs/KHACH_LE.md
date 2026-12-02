# Khách lẻ khám tổng quát: kiểm thử và câu hỏi chờ xác nhận

Mô tả luồng và cấu hình: mục **Khách lẻ khám tổng quát** trong [README.md](../README.md). Tài liệu này gồm danh sách kiểm thử tay và các câu hỏi cần khoa và IT xác nhận trước khi dùng thật.

Chỉ dùng **dữ liệu giả lập** khi kiểm thử. Nên chạy server với thư mục dữ liệu riêng (`--db`, `--tai-khoan`, `--web-bung` trỏ vào thư mục tạm) để không ghi vào `data/` thật.

## Kiểm thử tự động

```powershell
python tests/test_khach_le.py
```

Bộ kiểm thử gồm:

- **Kiểm tra CCCD**: số đúng; sai mã thế kỷ; sai giới tính; sai năm; sai độ dài.
- **Token QR**: dùng một lần; dùng lại; hết hạn sau 90 giây; đổi mã sau 60 giây hoặc ngay khi có người dùng; giới hạn số lần thử theo IP; phiên 30 phút.
- **Quy tắc tra PID**: 0 khớp; khớp 1 theo CCCD; mơ hồ (cùng họ tên + năm sinh hoặc số điện thoại, thiếu hoặc khác CCCD, nhiều hồ sơ cùng CCCD).
- **Lưu bản khai**:
  - Mã KL; người giám hộ khi dưới 18 tuổi; trường nhạy cảm được mã hóa.
  - Nhật ký không có tên, CCCD.
  - Số đếm mã KS của khách đoàn không đổi; trang khách đoàn không lẫn khách lẻ.

## Kiểm thử tay

Chuẩn bị:

1. Chạy server với `--dien-thoai`.
2. Mở `OH_Demo\OHDemo.exe`.
3. Đăng nhập `/quan-ly` bằng tài khoản bệnh viện trên máy chạy server.
4. Mở `http://127.0.0.1:8000/quay` trên máy chạy server (hoặc màn hình phụ đã ghép đôi).
5. Dùng điện thoại nối cùng Wi-Fi.

| # | Tình huống | Các bước | Kết quả mong đợi |
| --- | --- | --- | --- |
| 1 | Khách lẻ người lớn | Quét mã trên `/quay`; khai đủ, đối tượng “Người lao động”, nhập nghề nghiệp; chọn gói; tích “Tôi đã kiểm tra họ tên và số CCCD”; đồng ý và gửi. Lễ tân: bấm cây bút để xem đủ CCCD / số điện thoại và đối chiếu với thẻ, đóng lại, bấm **Tạo hồ sơ**. | Điện thoại hiện mã vạch KL-xxxx. Màn `/quay` đổi mã ngay sau khi quét. Bảng lễ tân hiện khách với trạng thái “Chưa duyệt”, CCCD / số điện thoại che. Sau khi bấm Tạo hồ sơ: “Đã duyệt · Đang tạo hồ sơ…” rồi “Đã duyệt · Đã có hồ sơ · PID …”. Kiosk quét mã KL in được trang 1 của phiếu (mẫu theo giới tính × gói); CCCD, số điện thoại vẫn che. |
| 2 | Khách dưới 18 tuổi | Ngày sinh dưới 18 tuổi; đối tượng “Học sinh, sinh viên”. | Nghề nghiệp tự ghi “Học sinh/Sinh viên”. Bước 3 hiện phần Người giám hộ; bỏ trống thì không qua được. Hộp đồng ý ghi rõ người giám hộ là người xác nhận. Sau khi vào OH: kiosk báo “Vui lòng đến quầy lễ tân”; trang bệnh viện báo in tay; **không** in bằng mẫu người lớn. |
| 3 | CCCD không khớp ngày sinh | Nam sinh năm 1990 nhưng nhập CCCD có chữ số thứ 4 = 1, hoặc chữ số 5–6 ≠ 90. | Bước 2 báo “Số CCCD không khớp với ngày sinh/giới tính, vui lòng kiểm tra lại”, không đi tiếp. Gửi thẳng lên máy chủ bỏ qua giao diện thì máy chủ trả 422 kèm lý do. |
| 4 | Token hết hạn / đã dùng | Chụp mã QR, đợi hơn 90 giây mới mở; hoặc mở lại đúng đường dẫn đã dùng trên máy khác. | Trang “Vui lòng quét lại mã tại quầy”. Mở mã sai quá 10 lần trong 5 phút từ một máy thì bị chặn tạm. |
| 5 | Khách cũ đã có PID | Khách A đã có hồ sơ trên OH; khách B khai cùng họ tên, cùng năm sinh (hoặc cùng số điện thoại); bấm Tạo hồ sơ cho B. | RPA dừng với mã **TRUNG-HO-SO**; trạng thái B “Đã duyệt · Chưa tạo được hồ sơ (TRUNG-HO-SO)” kèm lý do có PID của A; không tạo, không ghi đè hồ sơ nào. Lễ tân kiểm tra trên OH, điều chỉnh bằng cây bút nếu khách khai sai, rồi bấm Tạo hồ sơ lại. Hàng đợi vẫn chạy cho khách khác. |
| 6 | Hồ sơ mơ hồ | Trên OH có 2 hồ sơ cùng họ tên với khách. | Như mục 5 (TRUNG-HO-SO). |
| 7 | Kiosk quét mã chưa duyệt | Quét mã KL vừa gửi, chưa duyệt. | Kiosk: “Vui lòng đến quầy lễ tân”, không hiện thông tin, không in. |
| 8 | OH không mở / sai giao diện / máy chủ thiếu thư viện | Đóng OHDemo, bấm Tạo hồ sơ cho một khách. Hoặc chạy server bằng Python không có `pywinauto` / `pywin32`. | Trạng thái “Chưa tạo được hồ sơ” với mã **OH-GIAO-DIEN** (hoặc **THIEU-THU-VIEN**); dòng báo “RPA khách lẻ đang dừng”; không chạy khách kế tiếp cho đến khi bấm **Chạy tiếp**. Thiếu thư viện thì server đã cảnh báo ngay lúc khởi động. |
| 9 | Luồng khách đoàn vẫn như cũ | Công ty thêm danh sách, gửi mã khám; khách đoàn khai báo; công ty xác nhận gói; bệnh viện **Tạo danh sách**; kiosk in phiếu. | Như trước: mã KS-xxxx, tab Khách đoàn không có khách lẻ, form khách đoàn không có Đối tượng khám / Gói khám. Không bấm được Tạo danh sách khi RPA đang nhập một khách lẻ (báo chờ). |
| 10 | Phiên 30 phút | Mở form, để quá 30 phút rồi gửi. | Báo phiên hết hạn, quét lại mã tại quầy. Thông tin đã nhập vẫn còn trên điện thoại (bản nháp); quét mã mới thì được hỏi tiếp tục bản nháp. |
| 11 | Một phiên một bản khai | Gửi xong, mở lại trang. | Vẫn thấy mã vạch đã gửi; muốn khai cho người khác phải quét mã mới. |

## Câu hỏi cần xác nhận với khoa và IT

Các điểm dưới đây hiện đang để giả lập hoặc TODO, chưa tự quyết.

1. **OH thật có ô lưu CCCD không, tên ô là gì?**
   - OHDemo hiện chỉ có nhãn “Official Documents” với nút “+”, không lưu và không tìm được theo CCCD. Vì vậy mọi khách cũ trùng họ tên + năm sinh / số điện thoại đều dừng ở TRUNG-HO-SO.
   - Nếu OH thật có ô này: cần tên ô / AutomationId, và biết kết quả tìm kiếm có cột CCCD hay tìm được trực tiếp theo CCCD. Khi đó RPA mới bật được nhánh “khớp đúng 1 hồ sơ theo CCCD → dùng PID cũ, chỉ điền ô trống”.
2. **Mẫu phiếu cho khách dưới 18 tuổi.**
   - Khoa dùng mẫu nào cho người dưới 18 tuổi?
   - Có nhận khám trẻ nhỏ (phụ huynh khai thay) không?
   - Ngày cấp / nơi cấp CCCD hiện vẫn bắt buộc cho mọi khách lẻ. Trẻ chưa làm thẻ (chỉ có mã định danh) sẽ không gửi được trên điện thoại.
   - Hiện tại khách dưới 18 tuổi: kiosk và trang bệnh viện báo lễ tân in tay (TODO trong `server.py`, `DUOI_18_IN_TAY`).
3. **Danh mục và tên gói khám tổng quát cho khách lẻ.** `goi_kham_le` trong `data/cau_hinh.json` đang là 2 gói giả lập (tên, giá, mô tả, mẫu phiếu). Cần danh mục thật và mẫu phiếu tương ứng.
4. **Thu tiền trước hay sau khi duyệt; có cần ghi số hóa đơn không?** Giao diện lễ tân hiện không có ô “Đã thu tiền” (máy chủ vẫn ghi được `xu_ly.duyet.da_thu_tien`, ai duyệt, lúc nào; nút Tạo hồ sơ ghi “chưa thu tiền”), không có số hóa đơn.
5. **Lý do khám cho đối tượng “Khác”** (ô “Lý do khám” trên phiếu). Đã xác nhận:
   - Học sinh, sinh viên → “Khám sức khỏe cho học sinh, sinh viên”.
   - Người lao động → “Khám sức khỏe cho người đi làm”.
   - Người nghỉ hưu, người cao tuổi → “Khám sức khỏe người cao tuổi”.

   “Khác” đang để trống.
