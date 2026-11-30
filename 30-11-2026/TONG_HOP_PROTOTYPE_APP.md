# Tổng hợp dự án: App đăng ký khám sức khỏe định kỳ (`prototype_app/`)

> Tổng hợp ngày 30/11/2026, từ `prototype_app/README.md`, README của các thư mục con (`In_Phieu/`, `OH_Demo/`, `RPA/`, `mapping địa chỉ/`), `docs/GIAI_PHAP_BAO_MAT_DU_LIEU.md` và mã nguồn hiện tại.
> Đây là **bản thử nghiệm (prototype)**: dữ liệu giả lập, Zalo giả lập, OH là phần mềm mô phỏng (OHDemo).

## Mục lục

1. [Tổng quan](#1-tổng-quan)
2. [Luồng nghiệp vụ từ đầu đến cuối](#2-luồng-nghiệp-vụ-từ-đầu-đến-cuối)
3. [Các trang và người dùng](#3-các-trang-và-người-dùng)
4. [Chức năng chi tiết](#4-chức-năng-chi-tiết)
5. [Các công cụ đi kèm](#5-các-công-cụ-đi-kèm)
6. [Cách chạy](#6-cách-chạy)
7. [Dữ liệu và cấu hình](#7-dữ-liệu-và-cấu-hình)
8. [Bảo mật và quyền riêng tư](#8-bảo-mật-và-quyền-riêng-tư)
9. [Giới hạn, rủi ro và việc chưa làm](#9-giới-hạn-rủi-ro-và-việc-chưa-làm)
10. [Cấu trúc thư mục](#10-cấu-trúc-thư-mục)

---

## 1. Tổng quan

**Mục tiêu:** số hóa việc đăng ký khám sức khỏe định kỳ cho nhân viên các công ty khách hàng. Công ty lên danh sách, nhân viên tự khai báo trên điện thoại, bệnh viện đưa danh sách vào phần mềm OH, in phiếu khám, và khách tự in phiếu tại kiosk.

**Các bên tham gia:**

| Bên | Việc làm trong hệ thống |
| --- | --- |
| Quản lý của công ty khách hàng | Lên danh sách khám, gửi mã khám qua Zalo, theo dõi ai đã khai, xác nhận danh sách và gói khám, xuất Excel |
| Nhân viên công ty (khách) | Nhận tin Zalo, khai báo thông tin và tiền sử bệnh (6 bước), nhận mã vạch đăng ký |
| Nhân viên bệnh viện | Xem danh sách, tìm khách theo mã hoặc quét mã vạch, sửa thông tin, đưa danh sách vào OH, in phiếu khám, tải Excel |
| Kiosk tại quầy | Khách quét mã vạch, kiểm tra thông tin, tự in trang 1 của phiếu khám |

**Công nghệ:**

- Máy chủ: Python 3 (`http.server`, nhiều luồng), một file `server.py`. Không dùng cơ sở dữ liệu: dữ liệu lưu bằng file JSON trong `data/`, ghi nguyên tử (ghi file tạm rồi thay).
- Giao diện: HTML, CSS, JavaScript thuần (không dùng framework), chạy offline, font Be Vietnam Pro đã kèm sẵn (giấy phép OFL).
- Đưa dữ liệu vào OH: RPA viết bằng Python, điều khiển OHDemo qua UI Automation (`pywinauto`).
- In phiếu: điền form Word (`python-docx`); kiosk xuất trang 1 ra PDF bằng Microsoft Word.

---

## 2. Luồng nghiệp vụ từ đầu đến cuối

```
Công ty                     Nhân viên (khách)            Công ty                  Bệnh viện                         Khách tại quầy
───────                     ─────────────────            ───────                  ─────────                         ──────────────
Thêm danh sách khám    →    Nhận tin Zalo           →    Xác nhận danh sách  →    Tạo danh sách (RPA → OH, có PID)  →  Quét mã vạch ở kiosk
(cấp mã khám MK…,           Khai báo 6 bước,             và gói khám              In phiếu khám (Word)                 Kiểm tra thông tin
 gửi Zalo)                  nhận mã vạch KS-xxxx                                  hoặc Tải Excel cho RPA chạy riêng    In trang 1 phiếu khám
```

1. **Công ty lên danh sách khám** (trang `/quan-ly`): dán bảng từ Excel (họ tên, ngày sinh, giới tính, số điện thoại). Mỗi người được cấp một **mã khám** `MK` + 6 ký tự chữ và số. Có thể gửi ngay tin Zalo kèm mã và đường dẫn khai báo riêng.
2. **Nhân viên khai báo** (trang `/`): mở đường dẫn trong tin Zalo hoặc nhập mã khám. Thông tin cơ bản đã điền sẵn từ danh sách của công ty. Khai đủ 6 bước, đồng ý sử dụng thông tin, gửi. Nhận **mã đăng ký** `KS-0001`, `KS-0002`… hiển thị dưới dạng mã vạch.
3. **Công ty xác nhận** danh sách và chọn **gói khám** (Gói cơ bản / Gói tiêu chuẩn) cho từng người, hoặc loại người không thuộc danh sách.
4. **Bệnh viện** (trang `/quan-ly`, tài khoản bệnh viện):
   - **Tạo danh sách**: đưa thẳng những người đã xác nhận vào OH bằng RPA, theo dõi tiến độ từng người, nhận PID.
   - Hoặc **Tải Excel** rồi chạy `RPA_OHDemo.exe` riêng.
   - **In phiếu khám**: điền form Word theo giới tính và gói khám, có PID nếu đã vào OH.
5. **Khách tự in phiếu tại kiosk**: quét mã vạch, kiểm tra thông tin, bấm in trang 1 (danh mục phòng khám theo gói). Thông tin sai thì báo nhân viên.

---

## 3. Các trang và người dùng

| Đường dẫn | Người dùng | Chức năng chính |
| --- | --- | --- |
| `/` | Nhân viên công ty (khách) | Nhập mã khám, khai báo 6 bước, nhận mã vạch |
| `/quan-ly` (tài khoản công ty) | Quản lý công ty | Danh sách khám, mã khám, Zalo, theo dõi, xác nhận, xuất Excel |
| `/quan-ly` (tài khoản bệnh viện) | Nhân viên bệnh viện | Danh sách theo ngày và công ty, tìm hoặc quét mã, sửa thông tin, Tạo danh sách vào OH, In phiếu, Tải Excel |
| `/kiosk` | Khách tại quầy | Quét mã vạch, xác nhận thông tin, tự in trang 1 |
| `/user` | Trình diễn (chỉ trên máy chạy server) | Mô phỏng quầy tự in trên một màn hình: camera điện thoại + màn hình kiosk thu nhỏ |
| `/zalo` | Trình diễn (chỉ trên máy chạy server) | Hộp thư Zalo giả lập, xem tin mời như trên điện thoại |
| `/quet?s=…` | Điện thoại của nhân viên bệnh viện | Quét mã vạch của khách bằng camera, mã tự hiện trên máy tính |
| `/camera?c=…` | Điện thoại làm camera cho `/user` | Gửi hình từ camera lên máy chủ để đọc mã vạch |

Các đường dẫn `/quet`, `/camera`, `/kiosk?q=` và trang khai báo qua Wi-Fi chỉ mở được sau khi **ghép đôi** bằng mã in ra khi máy chủ khởi động (chế độ `--dien-thoai`, HTTPS cổng 8443).

---

## 4. Chức năng chi tiết

### 4.1. Trang công ty

**Thêm danh sách khám**

- Bảng nhập kiểu Excel, 4 cột bắt buộc: Họ và tên, Ngày sinh (dd/mm/yyyy), Giới tính (Nam/Nữ), Số điện thoại.
- Dán từ Excel: có dòng tiêu đề thì cột tự xếp đúng chỗ (nhận "Họ tên", "SĐT", "Năm sinh"…), cột thừa bị bỏ qua.
- Tự chuẩn hóa: họ tên viết hoa; số điện thoại mất số 0 đầu hoặc có `+84` được sửa thành `0…`; giới tính nhận Nam/Nữ/M/F. Ô sai tô đỏ, còn lỗi thì không lưu. Bảng tự lưu nháp.
- Người trùng (cùng họ tên, ngày sinh, số điện thoại) bị bỏ qua và báo lại.
- Ô **"Gửi mã khám qua Zalo ngay sau khi lưu"** (mặc định bật): nút lưu thành **"Lưu, cấp mã khám và gửi Zalo"**, chỉ gửi cho người vừa thêm.

**Theo dõi danh sách**

- Bảng hiện toàn bộ danh sách: mã khám, họ tên, giới tính, ngày sinh, số điện thoại, Đăng ký (Chưa / Đã + giờ), Xác nhận (Chờ / gói khám / Đã loại), Zalo (Chưa gửi / Đã gửi + giờ / Lỗi gửi).
- Cột Zalo: người chưa đăng ký có nút **Gửi / Gửi lại / Nhắc lại** để gửi riêng cho người đó.
- Tìm theo họ tên, mã khám hoặc mã đăng ký (không cần gõ dấu); lọc nhanh Tất cả / Chưa đăng ký / Đã đăng ký / Chờ xác nhận; sắp xếp theo cột.
- Lọc theo **ngày gửi** (Từ – đến):
  - Bấm vào đâu trong ô cũng bắt đầu gõ từ phần "ngày".
  - Tab sang ô kế tiếp.
  - Esc hoặc Delete xóa ngày để bỏ lọc.
  - Ngày "Từ" sau ngày "đến" thì báo lỗi.
- Xem chi tiết người đã khai. **Không sửa** được thông tin khai báo.

**Xác nhận danh sách và gói khám**

- Nút **Xác nhận danh sách (N chờ)**: chọn gói chung cho cả danh sách, nâng gói cho từng người, bỏ tích người không thuộc danh sách (loại).
- Người khai sau lần xác nhận ở trạng thái chờ, có thể xác nhận bổ sung. Mở lại hộp xác nhận thì giữ lựa chọn cũ.
- Người đã được bệnh viện đưa vào OH thì công ty không tự đổi gói hay loại được (báo "liên hệ bệnh viện").

**Xuất Excel:** có mã khám, trạng thái đăng ký, gói khám, đường dẫn khai báo. Không có cột CCCD.

### 4.2. Form khai báo của nhân viên

**Luồng màn hình (6 bước):** Nhập mã khám (nếu không mở bằng đường dẫn riêng) → 1. Thông tin cá nhân → 2. Giấy tờ và địa chỉ → 3. Thông tin bổ sung → 4. Tiền sử gia đình → 5. Tiền sử bản thân (4 phần, 22 câu) → 6. Xem lại và gửi → hộp Đồng ý sử dụng thông tin → Hoàn tất (mã vạch).

| Bước | Thông tin thu |
| --- | --- |
| Thông tin cá nhân | Họ tên, giới tính, ngày sinh, số điện thoại, công ty (điền sẵn từ danh sách; sửa được trừ công ty) |
| Giấy tờ và địa chỉ | Số CCCD (12 số), ngày cấp, nơi cấp, địa chỉ thường trú (tỉnh, phường/xã theo danh mục sau sáp nhập 2025, số nhà không bắt buộc) |
| Thông tin bổ sung | Dân tộc, nghề nghiệp, nơi ở hiện tại |
| Tiền sử gia đình | Tích nhiều bệnh trong 8 nhóm, "Bệnh khác", hoặc "Gia đình không có ai mắc bệnh nào ở trên" |
| Tiền sử bản thân | 22 câu Có / Không, chia 4 phần, kèm bệnh khác |

**Quy tắc chung:**

- Cần **mã khám** do công ty cấp. Đường dẫn riêng trong tin Zalo vào thẳng mẫu khai báo.
- Mỗi mã khai được nhiều lần: lần sau **thay** bản trước, giữ nguyên mã đăng ký.
- **Điều chỉnh thông tin** (sau khi đã gửi): form điền lại toàn bộ bản đã gửi; bấm vào ô chữ thì nội dung ô được bôi đen để gõ thay.
- Tự lưu nháp trong trình duyệt. Mở lại thì hỏi tiếp tục hay xóa, nháp không tự điền lên màn hình vì thiết bị có thể dùng chung. Nháp bị xóa sau khi gửi.
- Bấm **Tiếp tục** khi còn thiếu thì chỉ ra đúng chỗ cần sửa.

**Kiểm tra ngày tháng năm** (ngày sinh, ngày cấp):

- Chặn ngay khi gõ: ngày không quá 31, tháng không quá 12, năm từ 1900 đến năm nay.
- Báo lỗi cụ thể, ví dụ:
  - "Tháng 4 chỉ có 30 ngày"
  - "Năm 2025 không phải năm nhuận, tháng 2 chỉ có 28 ngày"
  - "Ngày sinh không được sau hôm nay"
  - "Ngày cấp không được trước ngày sinh"
- Máy chủ kiểm tra lại toàn bộ dữ liệu (CCCD 12 số, ngày hợp lệ, tỉnh/xã có trong danh mục, đủ 22 câu…), sai thì trả mã 422.

### 4.3. Trang bệnh viện

- Chọn **ngày đăng ký**, tích một hoặc nhiều công ty. Người chờ công ty xác nhận vẫn hiện nhưng cột Gói khám ghi "Chờ công ty xác nhận" và chưa in phiếu, chưa đưa vào OH được. Người bị loại không hiện.
- **Tìm theo mã** bằng ba cách: gõ tay (`KS-0004`, `ks 4`, `4`), máy quét mã vạch USB, hoặc điện thoại quét qua trang `/quet`. Tìm thấy thì hiện thẻ khách (CCCD, số điện thoại đã che) và nút **In phiếu khám**.
- **Sửa thông tin khách**: bấm tên khách, sửa thông tin cơ bản theo cùng quy tắc kiểm tra như khi khai báo. Tiền sử bệnh không sửa ở đây.
  - Người đã vào OH mà bị sửa thì được đưa lại vào OH ở lần Tạo danh sách sau.
  - Đổi công ty thì xác nhận của công ty cũ hết hiệu lực.
  - Nhật ký chỉ ghi tên trường đã sửa.
- **Tạo danh sách (đưa thẳng vào OH)**:
  - Máy chủ chạy tiến trình `tools/rpa_web.py`, dùng bộ máy của RPA (tìm trùng, đọc lại sau khi lưu).
  - Tiến độ từng người: Đã tạo / Đã cập nhật / Không đổi / Cần điền tay / Lỗi. Dòng "Đã hoàn thành x/y · Lỗi z" cập nhật mỗi giây.
  - Mặc định bỏ qua người đã vào OH.
  - Có người lỗi thì có nút **Tải Excel lỗi**, mỗi người một mã lỗi: `SO-DIEN-THOAI`, `NGAY-SINH`, `DIA-CHI`, `HO-TEN`, `TRUNG-HO-SO`, `OH-CHO`.
  - Tốc độ điền chỉnh bằng `rpa_giay_moi_o` (hiện 1 giây/ô).
  - Chỉ dùng trên máy chạy server, mỗi lúc một lượt.
- **Tải Excel**: mỗi công ty một file `DS_app_<CÔNG TY>_<ngày>_<giờ>.xlsx`, chọn thư mục lưu. File chứa đủ CCCD và số điện thoại (RPA cần), không chứa tiền sử bệnh. Người chờ xác nhận không có trong file.
- **In phiếu khám**: dùng 4 form Word của `In_Phieu/Mau/` (Nam/Nữ × Cơ bản/Tiêu chuẩn).
  - Điền họ tên, ngày sinh, tuổi, giới tính, CCCD, ngày cấp, nơi cấp, dân tộc, nghề nghiệp, số điện thoại, công ty, nơi ở hiện tại, tiền sử gia đình và bản thân, PID (nếu đã vào OH).
  - File lưu ở `web bung\<hôm nay>\phieu_in\` và tự mở bằng Word.
  - Người chưa được xác nhận thì nút In phiếu bị khóa.
- Trên màn hình máy tính, trang không cuộn cả trang, chỉ bảng cuộn bên trong.

### 4.4. Kiosk tự in phiếu

- Khách quét mã vạch → màn hình chữ lớn hiện họ tên, năm sinh, số điện thoại, CCCD, giới tính, địa chỉ, công ty, gói khám.
  - **Đúng – In phiếu**: in một tờ là trang 1 của phiếu khám.
  - **Chưa đúng – Gặp nhân viên**: trang bệnh viện đánh dấu "Khách báo sai" ở dòng của khách.
- Tự quay về màn chờ sau 45 giây không thao tác, hoặc 10 giây sau khi in.
- Mặc định **che bớt** dữ liệu: CCCD chỉ 4 số cuối, số điện thoại dạng `0912 *** 678`, bỏ số nhà. Mỗi máy tối đa 15 lần tra cứu/phút.
- Lắp đặt: `tools\mo_kiosk.cmd` mở Edge toàn màn hình, in thẳng ra máy in mặc định. Máy kiosk riêng ghép đôi một lần bằng mã cố định trong `data/kiosk.json`. Mỗi kiosk cần một máy tính riêng.
- Trang `/user` mô phỏng quầy tự in trên một màn hình: điện thoại làm camera, hiện đủ thông tin (không che) và hiện tờ phiếu trên trang thay vì in ra máy in.

### 4.5. Zalo (đang giả lập)

- Tin "gửi" được lưu vào bảng `zalo_tin` của `data/ksk.db`, xem ở trang `/zalo`. Tin gồm mã khám và nút **Khai báo ngay** (đường dẫn riêng).
- Số điện thoại bắt đầu bằng `0900` được giả lập là "chưa dùng Zalo" để thấy trường hợp gửi lỗi.
- Khi có Zalo OA thật: thay hàm `gui_zalo()` trong `server.py` bằng lời gọi ZNS. Mẫu tin phải được Zalo duyệt, có tính phí, và cần căn cứ sử dụng số điện thoại theo quy định bảo vệ dữ liệu cá nhân.

---

## 5. Các công cụ đi kèm

Thư mục `prototype_app/` chạy độc lập: đã kèm bản sao của `In_Phieu`, `OH_Demo`, `RPA` và bảng địa chỉ. Sửa bản này không ảnh hưởng bản trong `Prototype/`.

| Thành phần | Mô tả |
| --- | --- |
| `OH_Demo/OHDemo.exe` | Phần mềm OH mô phỏng (C#, WinForms, .NET Framework 4.x). Có trang xem / sửa hồ sơ bệnh nhân, tìm theo PID hoặc tên, tạo bệnh nhân mới (cấp PID `NEW000001`…). Dữ liệu giả, **mất khi đóng**. |
| `RPA/` (`RPA_OHDemo.exe`) | Đọc file Excel và điền vào OHDemo qua UI Automation, không chiếm chuột, bàn phím. Tìm theo họ tên + năm sinh: cập nhật nếu trùng đúng một hồ sơ, tạo mới nếu chưa có, trường hợp mơ hồ thì ghi lỗi để xử lý tay. Sau khi lưu đọc lại hồ sơ để so. Có nhật ký thay đổi (trước / sau), báo cáo, **Đối soát** (chỉ đọc) và **Khôi phục lượt chạy**. |
| `In_Phieu/` (`In_Phieu.exe`) | Công cụ gốc: quét CCCD (hoặc ghép điện thoại quét QR CCCD), đối chiếu với danh sách bung trong ngày, chọn 1 trong 4 form, điền trang 1, 2, 4 và in. Đổi địa chỉ trên thẻ sang xã/tỉnh mới, ghi Excel tổng các lần quét. |
| `mapping địa chỉ/` | Bảng đổi 11.558 xã cũ (63 tỉnh) sang 3.321 xã mới (34 tỉnh) sau sáp nhập 2025. Nguồn Dorabot, giấy phép CC BY 4.0. Dùng cho ô chọn địa chỉ trong form khai báo. |
| `tools/` | Công cụ phụ, xem bảng dưới. |

**Công cụ trong `tools/`:**

| File | Việc |
| --- | --- |
| `tao_tai_khoan.py` | Tạo / đổi mật khẩu / liệt kê / xóa tài khoản công ty và bệnh viện |
| `chay_qua_usb.py` | Chạy server và dùng `adb reverse` để điện thoại Android cắm cáp USB mở app |
| `xuat_cho_rpa.py` | Xuất file Excel cho RPA bằng dòng lệnh (phương án phụ), báo trước dòng RPA sẽ từ chối |
| `rpa_web.py` | Tiến trình RPA cho nút "Tạo danh sách" trên web |
| `dien_phieu.py` | Đánh dấu tiền sử bệnh và PID lên phiếu |
| `mo_kiosk.cmd` | Mở kiosk toàn màn hình, in không hỏi |
| `demo_tu_dong.mjs` + `demo_cua_so.py`, `obs_quay.mjs`, `demo_camera_gia.py` | Demo tự thao tác 5 phần trên màn hình, camera giả lập, tự quay bằng OBS |
| `chup_man_hinh.mjs`, `chup_quet_in_phieu.mjs` + `phieu_ra_anh.py`, `chup_ho_so_day_du.mjs` + `oh_chup.py`, `chup_video.mjs`, `dung_video.py` | Chụp ảnh các luồng (vào `screen-app/`) và dựng video từ ảnh |

Các công cụ demo và chụp ảnh đều chạy trên **server tạm với dữ liệu giả lập**, không đụng dữ liệu thật.

---

## 6. Cách chạy

```powershell
python server.py                       # http://127.0.0.1:8000, chỉ máy này
python server.py --dien-thoai          # thêm cổng HTTPS 8443 cho điện thoại, kiosk, camera (mã ghép đôi)
python tools/chay_qua_usb.py           # điện thoại Android qua cáp USB
```

- Khai báo và trang quản lý cần Python 3 và `cryptography` (mã hóa dữ liệu).
- `--host` khác `127.0.0.1` (HTTP không mã hóa ra mạng) bị từ chối, trừ khi thêm `--cho-phep-http-lan` để thử với dữ liệu giả lập.
- Các phần khác cần thêm thư viện:

  | Phần | Thư viện |
  | --- | --- |
  | In phiếu | `python-docx`, `openpyxl` |
  | Đọc mã vạch từ ảnh | `zxing-cpp`, `Pillow` |
  | Tạo danh sách vào OH | `pywinauto`, `pywin32`, `openpyxl` |

- Sửa `server.py` thì phải khởi động lại server. Sửa file trong `web/` thì chỉ cần tải lại trang.

**Tùy chọn dòng lệnh của `server.py`:**

| Tùy chọn | Ý nghĩa |
| --- | --- |
| `--host`, `--port`, `--open` | Địa chỉ nghe (mặc định `127.0.0.1`), cổng (mặc định 8000), tự mở trình duyệt |
| `--db`, `--tai-khoan`, `--web-bung` | Đổi file khai báo, file tài khoản, thư mục lưu file xuất |
| `--dien-thoai`, `--cong-https` | Bật cổng HTTPS cho điện thoại (mặc định 8443) |
| `--chung-chi`, `--khoa-chung-chi`, `--ten-mien` | Dùng chứng chỉ PEM do IT cấp cho cổng HTTPS thay cho chứng chỉ tự ký |
| `--cho-phep-http-lan` | Cho `--host` khác `127.0.0.1` (HTTP không mã hóa); chỉ để thử với dữ liệu giả lập |
| `--cho-benh-vien-tu-xa` | Cho tài khoản bệnh viện đăng nhập từ máy khác (mặc định chỉ trên máy chạy server) |
| `--sau-proxy` | Chạy sau reverse proxy HTTPS: lấy IP từ `X-Forwarded-For`, cookie có cờ `Secure` |
| `--rpa-giay-moi-o N` | Số giây cho mỗi ô RPA điền vào OH, ghi đè cấu hình |

---

## 7. Dữ liệu và cấu hình

### 7.1. File dữ liệu trong `data/`

| File | Nội dung | Đưa lên Git |
| --- | --- | --- |
| `cau_hinh.json` | Cấu hình, xem 7.2 | Có |
| `ksk.db` | **Cơ sở dữ liệu SQLite**: bảng `khai_bao`, `danh_sach_kham`, `xac_nhan`, `bao_sai`, `zalo_tin`, `nhat_ky`, `thong_tin` (trường nhạy cảm được mã hóa AES-256-GCM) | Không |
| `khoa_du_lieu.bin` | Khóa mã hóa dữ liệu, bọc bằng Windows DPAPI. Mất khóa là mất dữ liệu: sao lưu bằng `tools/ma_hoa_du_lieu.py xuat-khoa` | Không |
| `tai_khoan.json` | Tài khoản trang quản lý (chỉ lưu mã băm mật khẩu) | Không |
| `kiosk.json` | Mã ghép cố định cho máy kiosk | Không |
| `da_chuyen_sang_csdl/` | Các file JSON/JSONL cũ đã nhập vào `ksk.db` (giữ để đối chiếu, không còn được đọc) | Không |
| `goi_cong_ty.json` | Gói giả lập theo công ty, **không còn dùng** | Không |

**Các bảng trong `ksk.db`:** `khai_bao` (bản khai, khóa là mã KS), `danh_sach_kham` (người công ty nhập + mã khám), `xac_nhan` (xác nhận, gói khám), `bao_sai` (khách báo sai ở kiosk), `zalo_tin` (hộp thư Zalo giả lập, nội dung mã hóa), `nhat_ky` (loại `xuat`, `oh`, `sua`, `dang_nhap`, `kiosk`, `xac_nhan`), `oh_lan` (mỗi lượt Tạo danh sách), `oh_dong` (từng người trong lượt: giá trị đã điền vào OH, kết quả, PID, ds lỗi; mã hóa), `oh_thay_doi` (nhật ký thay đổi trước / sau của RPA; mã hóa), `thong_tin` (số đếm mã KS, khóa tạo mã khám). Bản RPA trên web không còn ghi file `ds lỗi`, `nhat_ky_thay_doi`, `bao_cao_thay_doi`; xem / xuất bằng `tools/xuat_nhat_ky_oh.py`. Lần đầu chạy, server tự nhập các file JSON/JSONL cũ cùng thư mục rồi chuyển chúng vào `da_chuyen_sang_csdl/`.

Các nhật ký đều không ghi tên, CCCD hay số điện thoại.

Ngoài ra, `web bung\<ngày>\` chứa file Excel xuất, phiếu in, danh sách lỗi và nhật ký thay đổi của RPA. Thư mục này **chứa thông tin cá nhân**, không đưa lên Git.

**Cấu trúc một bản khai** (trong bộ nhớ server; lưu ở bảng `khai_bao`):

| Trường | Nội dung |
| --- | --- |
| `ma`, `thoi_gian_gui`, `dot_kham`, `cong_ty` | Mã đăng ký, thời gian gửi, đợt khám, công ty |
| `ca_nhan` | Họ tên IN HOA, giới tính, ngày sinh `YYYY-MM-DD`, tuổi, số điện thoại |
| `giay_to` | CCCD, ngày cấp, nơi cấp, thường trú |
| `bo_sung` | Dân tộc, nghề nghiệp, nơi ở hiện tại |
| `tien_su_gia_dinh` | `co`, danh sách `benh` đã tích, `benh_khac` |
| `tien_su_ban_than` | 22 câu kèm nội dung câu hỏi, `co`/`khong`, bệnh khác |

### 7.2. Cấu hình `data/cau_hinh.json`

Sửa trực tiếp, không cần khởi động lại server.

| Khóa | Giá trị hiện tại |
| --- | --- |
| `dot_kham` | "Khám sức khỏe định kỳ năm 2026". Đổi đợt thì mã khám cũ hết hiệu lực. |
| `tien_to_ma` | `KS` (mã đăng ký `KS-0001`…) |
| `cong_ty` | 6 công ty: Vindynamic, Vincom, Vincons, Vinschool, Vinfast, VinRobotics |
| `noi_cap_cccd`, `dan_toc`, `benh_gia_dinh`, `tien_su_ban_than` | Danh mục cho form khai báo (8 nhóm bệnh gia đình, 22 câu tiền sử bản thân) |
| `rpa_giay_moi_o` | `1` giây mỗi ô (0 = nhanh nhất, tối đa 5) |
| `cho_mat_khau_rong` | `true`: đang cho phép mật khẩu rỗng (giai đoạn thử nghiệm) |
| `ho_tro` | Số điện thoại, giờ làm việc hỗ trợ: **đang là chỗ giữ chỗ** (`1900 xxxx`) |
| `dia_chi_cong_khai` | Đang để trống: đường dẫn khai báo dùng địa chỉ đang mở (localhost) |
| `kiosk_hien_day_du` | Không có trong file (mặc định che bớt). Thêm `true` để kiosk hiện đầy đủ. |
| `zalo` | Không có trong file (mặc định giả lập) |

**Gói khám:** Gói cơ bản (`coban`), Gói tiêu chuẩn (`tieuchuan`).

---

## 8. Bảo mật và quyền riêng tư

**Phân quyền dữ liệu**

- Tài khoản công ty chỉ thấy người của công ty mình. Với người đã khai, chỉ thấy họ tên, giới tính, ngày sinh, 4 số cuối CCCD, thời gian gửi. Không bao giờ thấy đủ CCCD, địa chỉ, nghề nghiệp hay thông tin sức khỏe, kể cả trong file Excel.
- Tài khoản bệnh viện thấy mọi công ty. CCCD và số điện thoại được che trên màn hình, đầy đủ trong file xuất. Mặc định chỉ đăng nhập được trên máy chạy server.

**Đăng nhập**

- Mật khẩu băm PBKDF2-SHA256 (200.000 vòng, muối riêng).
- Quy định mật khẩu: tối thiểu 10 ký tự, không chứa tên đăng nhập, ít nhất 4 ký tự khác nhau. Mật khẩu không đạt thì bị bắt đổi. **Hiện đang tắt** do bật `cho_mat_khau_rong`.
- Phiên hết hạn sau 15 phút không thao tác, tối đa 12 giờ.
- Đăng nhập sai 5 lần thì khóa 60 giây, mỗi lần khóa lại thời gian gấp đôi (tối đa 15 phút). Có giới hạn theo máy và theo tài khoản.
- Cookie `HttpOnly` + `SameSite=Strict`, từ chối yêu cầu khác nguồn. Có nhật ký đăng nhập.

**Mã khám và đường dẫn**

- Mã khám tạo bằng HMAC từ họ tên + ngày sinh + số điện thoại với khóa bí mật, không đoán được từ thông tin cá nhân.
- Đường dẫn riêng dùng chuỗi ngẫu nhiên 12 ký tự khác, không suy ra được mã khám.
- Tra mã sai bị chặn tạm (20 lần/phút mỗi máy).

**Điện thoại, kiosk, camera**

- Mỗi loại có mã ghép đôi riêng và chỉ mở đúng trang của mình.
- Mã ghép khai báo, quét, camera đổi mỗi lần khởi động server. Mã kiosk cố định.
- Chứng chỉ HTTPS tự ký, hoặc chứng chỉ do IT cấp (`--chung-chi`, `--khoa-chung-chi`). Cổng HTTPS gửi kèm `Strict-Transport-Security`.
- Trường nhạy cảm trong bảng `khai_bao` (ngày sinh, SĐT, giấy tờ, thông tin bổ sung, tiền sử bệnh), `danh_sach_kham` (ngày sinh, SĐT) và nội dung tin `zalo_tin` được mã hóa AES-256-GCM; khóa bọc bằng DPAPI.

**Tài liệu đề xuất:** `docs/GIAI_PHAP_BAO_MAT_DU_LIEU.md` đề xuất che dữ liệu trên file Excel kèm cột mã hóa, mã hóa `khai_bao.json` bằng DPAPI của Windows, ước lượng 1,5–2 ngày công. **Đã triển khai phần mã hóa `khai_bao.json`, `danh_sach_kham.json` (30/11/2026); phần che Excel và sửa RPA chưa triển khai.**

---

## 9. Giới hạn, rủi ro và việc chưa làm

**Phải xử lý trước khi cho công ty thật dùng**

| Vấn đề | Hiện trạng |
| --- | --- |
| Mật khẩu rỗng | `cho_mat_khau_rong: true`, mọi tài khoản đang để mật khẩu rỗng. Phải đặt `false` và đặt mật khẩu đạt quy định. |
| Chứng chỉ HTTPS | Mặc định tự ký. Dùng thật phải có chứng chỉ do IT cấp (`--chung-chi`) và tên miền nội bộ; trang quản lý từ máy khác đặt sau reverse proxy HTTPS (`--sau-proxy`). |
| Dữ liệu lưu dạng chữ thường | Cơ sở dữ liệu `ksk.db` đã mã hóa trường nhạy cảm. File Excel xuất cho RPA và phiếu Word vẫn là chữ thường. Phải sao lưu khóa mã hóa. |
| Zalo | Mới giả lập. Chưa có Zalo OA / ZNS. Chưa có kênh SMS. |
| Địa chỉ công khai, thông tin hỗ trợ | `dia_chi_cong_khai` trống, `ho_tro` là chỗ giữ chỗ. |
| Kiosk ở máy khác | API tra cứu kiosk nhận tham số `mo_phong=1` (dành cho trang `/user`) mà không kiểm tra máy gọi có phải máy chạy server không. Máy kiosk đã ghép đôi có thể dùng tham số này để xem đủ thông tin không che. **Chưa sửa.** |

**Giới hạn về OH và RPA**

- Bộ điều khiển RPA viết riêng cho OHDemo (tên cửa sổ, mã từng ô). Dùng với OH thật phải viết lại phần này.
- Màn tạo bệnh nhân mới của OHDemo là phỏng đoán, chưa đối chiếu với OH thật. Vị trí nút Save của OH thật chưa được xác nhận.
- OHDemo không có ô CCCD, nên nhận diện người dựa trên họ tên + năm sinh + số điện thoại, yếu hơn CCCD.
- OHDemo mất dữ liệu khi đóng, nhưng nhật ký "đã vào OH" không biết điều này. Khi đó phải bỏ tích "bỏ qua người đã đưa vào OH".
- Chạy RPA lại với người đã nhập sẽ ghi đè chỗ đã sửa tay trên OH.
- **Đối soát** và **Khôi phục** của RPA chưa dùng được cho lượt chạy từ web (cần file danh sách).
- Tạo danh sách chỉ chạy trên máy chạy server, mỗi lúc một lượt. Trường hợp khóa màn hình trong lúc chạy chưa kiểm thử.
- Dân tộc, nghề nghiệp, nơi ở hiện tại và tiền sử bệnh chưa được RPA nhập vào OH.

**Giới hạn về kiosk và in phiếu**

- Mỗi lần in ở kiosk khoảng 5–6 giây (xuất PDF bằng Word trên máy chạy server). Hai kiosk bấm cùng lúc thì lần sau chờ lần trước.
- Mỗi kiosk cần một máy tính riêng.
- Mã đăng ký là số liên tiếp nên người đứng ở kiosk có thể gõ mã người khác. Đã giảm thiểu bằng cách che bớt dữ liệu và giới hạn số lần tra cứu.
- Phiếu in chứa thông tin cá nhân đầy đủ và tiền sử bệnh.
- 4 form phiếu:
  - Chỉ tên gói "2026 GÓI TIÊU CHUẨN NỮ <40" có trong ảnh mẫu; 3 tên còn lại đặt theo quy ước.
  - Form Nam chưa có dịch vụ riêng cho nam.
- Phiếu để trống những mục app không thu: nguồn chi trả, nhóm máu, câu hỏi trang 2 và 5, phần khám.

**Khác**

- Bảng địa chỉ sau sáp nhập cần đối chiếu nghị quyết gốc trước khi dùng chính thức. Xã cũ bị chia cho nhiều xã mới thì không tự đoán.
- Logo Vinmec lấy từ trang vinmec.com. Dùng chính thức nên lấy bản do bộ phận truyền thông cấp.
- Máy chủ báo lỗi ngày tháng bằng câu chung "Ngày sinh chưa đúng". Câu cụ thể chỉ có ở giao diện.
- App web chưa có bộ kiểm thử tự động trong repo. Thư mục `RPA/kiem_thu/` có kiểm thử riêng cho RPA.

---

## 10. Cấu trúc thư mục

```
prototype_app/
├─ server.py                               máy chủ + API khai báo, quản lý, kiosk, mô phỏng, Zalo giả lập
├─ Khai báo thông tin khám sức khỏe.html   bản thiết kế gốc của form khai báo (không sửa)
├─ Quản lý đăng ký khám sức khỏe.html      bản thiết kế gốc của trang quản lý (không sửa)
├─ data/                                   cấu hình, cơ sở dữ liệu JSON, tài khoản, nhật ký
├─ web/
│  ├─ index.html, app.js, styles.css       form khai báo
│  ├─ quan-ly.html, quan-ly.js, quan-ly-bv.js, quan-ly.css, qr.js   trang quản lý (công ty, bệnh viện)
│  ├─ barcode.js                           mã vạch Code 128
│  ├─ quet.html, quet.js                   điện thoại quét mã vạch
│  ├─ kiosk.html, kiosk.js, kiosk.css      kiosk tự in phiếu
│  ├─ user.html, user.js, user.css         mô phỏng quầy tự in
│  ├─ camera.html, camera.js               điện thoại làm camera
│  ├─ zalo.html, zalo.js, zalo.css         hộp thư Zalo giả lập
│  └─ logo-vinmec.png, fonts/              logo, font Be Vietnam Pro
├─ tools/                                  công cụ phụ, demo, chụp ảnh, dựng video
├─ docs/                                   GIAI_PHAP_BAO_MAT_DU_LIEU.md, báo cáo cơ chế hoạt động (PDF)
├─ screen-app/                             ảnh chụp màn hình các luồng, ảnh và video demo
├─ In_Phieu/                               công cụ in phiếu theo CCCD + 4 form Word
├─ OH_Demo/                                OH mô phỏng (OHDemo.exe)
├─ RPA/                                    RPA điền danh sách vào OHDemo
├─ mapping địa chỉ/                        bảng đổi địa chỉ sau sáp nhập 2025
└─ web bung/                               file xuất, phiếu in, nhật ký RPA theo ngày (không đưa lên Git)
```
