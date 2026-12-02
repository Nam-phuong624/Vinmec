# App khai báo thông tin khám sức khỏe

Chuyển từ bản thiết kế `Khai báo thông tin khám sức khỏe.html` thành app chạy được: giao diện cho máy tính bảng/điện thoại, cơ sở dữ liệu SQLite (`data/ksk.db`), trang quản lý cho công ty khách hàng (theo thiết kế `Quản lý đăng ký khám sức khỏe.html`). Thư mục này **chạy độc lập**: đã kèm bản sao In_Phieu, OH_Demo, RPA và bảng địa chỉ, không cần thư mục `Prototype/` ở ngoài.

## Chạy

```powershell
python server.py                 # http://127.0.0.1:8000 (chỉ máy này)
python server.py --dien-thoai    # thêm cổng HTTPS 8443 cho điện thoại / máy tính bảng / kiosk cùng mạng
python server.py --dien-thoai --cong-khai   # thêm đường dẫn đăng ký qua internet (Cloudflare Tunnel, xem mục bên dưới)
python server.py --port 8080 --open
python server.py --db D:\du-lieu\ksk.db         # dùng file cơ sở dữ liệu khác
```

Khai báo và trang quản lý cần Python 3 và `cryptography` (mã hóa dữ liệu, xem mục "Mã hóa dữ liệu"). **In phiếu khám** cần thêm `python-docx`, `openpyxl`; **RPA điền OH** (nút Tạo danh sách, Tạo hồ sơ khách lẻ) cần `pywinauto`, `pywin32`, `openpyxl`, và chạy bằng **chính Python đang chạy server** — server in cảnh báo lúc khởi động nếu Python đó thiếu thư viện (ví dụ chạy bằng Python cài sẵn của miniconda thay vì môi trường đã cài đủ); đọc mã vạch từ ảnh (iPhone) cần `zxing-cpp`, `Pillow`. Giao diện chạy offline (font đã kèm sẵn). **Sửa `server.py` thì phải tắt (Ctrl+C) và chạy lại server**; sửa file trong `web/` thì chỉ cần tải lại trang.

## Dùng trên điện thoại qua cáp USB (Android)

```powershell
python tools/chay_qua_usb.py
```

Lệnh này khởi động server rồi dùng `adb reverse` tạo đường hầm qua cáp USB: trình duyệt trên điện thoại mở `http://localhost:8000/` là vào đúng server trên máy tính, và tự mở sẵn app trên điện thoại. Dữ liệu điền trên điện thoại gửi qua cáp về máy tính, lưu vào `data/khai_bao.json` như khi nhập trên máy tính.

- Server chỉ nghe ở `127.0.0.1`, **không mở ra mạng Wi-Fi/LAN**: chỉ máy tính và điện thoại đang cắm cáp truy cập được.
- Chuẩn bị một lần: cài adb (`winget install Google.PlatformTools`; script tự tìm trong PATH, `ANDROID_HOME`, WinGet). Trên điện thoại bật **Tùy chọn nhà phát triển → Gỡ lỗi USB**, cắm cáp (cáp có truyền dữ liệu), bấm **Cho phép** khi điện thoại hỏi.
- Rút cáp rồi cắm lại: script tự dựng lại đường hầm. Dữ liệu đã gửi không bị ảnh hưởng; nếu mất kết nối đúng lúc bấm gửi, app báo "Mất kết nối mạng" và giữ nguyên thông tin đã nhập.
- Tuỳ chọn: `--port`, `--may <số seri>` (khi cắm nhiều điện thoại), `--khong-mo`, `--cho-toi-da <giây>`, `--db`. Ctrl+C để dừng (script gỡ đường hầm và tắt server).
- **iPhone** không có `adb reverse`. Cách thay thế: bật "Chia sẻ Internet" của iPhone và cắm USB vào máy tính, rồi chạy `python server.py --dien-thoai` và mở đường dẫn HTTPS server in ra trên iPhone. (`--host <IP>` là HTTP không mã hóa nên bị từ chối, chỉ chạy được khi thêm `--cho-phep-http-lan` để thử với dữ liệu giả lập.)
- Dữ liệu nháp đang khai nằm trong trình duyệt của điện thoại đến khi gửi hoặc bấm "Về trang đầu".

## Dùng trên điện thoại cùng mạng Wi-Fi (HTTPS + mã ghép đôi)

```powershell
python server.py --dien-thoai          # cổng HTTPS 8443 (đổi bằng --cong-https)
```

1. Cửa sổ server in ra hai đường dẫn: khách khai báo `https://<IP máy>:8443/?k=<mã>` và điện thoại nhân viên quét mã vạch `https://<IP máy>:8443/quet?s=<mã>`.
2. Điện thoại cùng mạng mở đúng đường dẫn đó (gõ tay hoặc gửi sang điện thoại; trang quản lý không còn hiện mã QR ghép). Trình duyệt cảnh báo chứng chỉ tự ký: kiểm tra địa chỉ khớp rồi bấm **Nâng cao → Tiếp tục** (iPhone: **Hiện chi tiết → truy cập trang web này**).
3. Khai báo như bình thường; dữ liệu lưu vào cơ sở dữ liệu `data/ksk.db` trên máy tính.

- Mã ghép đôi của khách **chỉ mở trang khai báo** (mã ghép của điện thoại quét chỉ mở trang quét, xem mục tìm theo mã): không có trang quản lý, không đọc được dữ liệu. Không có mã ghép đôi thì mọi đường dẫn bị từ chối (403).
- Mã ghép đôi mới mỗi lần khởi động server: tắt server là đường dẫn cũ hết hiệu lực. Ai có đường dẫn đều gửi được bản khai, không chia sẻ ra ngoài.
- Chứng chỉ lưu ở `data/chung_chi/` (đã `.gitignore`), tạo lại khi IP máy đổi. Chứng chỉ tự ký chống nghe lén nhưng không chống giả mạo máy chủ; dùng thật nên có chứng chỉ do IT cấp (xem dưới). Cần thư viện `cryptography`.
- **Chứng chỉ do IT cấp** (không còn cảnh báo trên điện thoại):
  ```powershell
  python server.py --dien-thoai --chung-chi D:\cc\kham.crt --khoa-chung-chi D:\cc\kham.key [--ten-mien kham.<tên miền>] [--cong-https 443]
  ```
  File PEM (chứng chỉ kèm chuỗi CA trung gian, và khóa riêng; khóa có mật khẩu thì đặt biến môi trường `KSK_MAT_KHAU_KHOA_CC`). Đường dẫn và mã QR dùng `--ten-mien`, hoặc tên đầu tiên trong chứng chỉ; tên đó phải được DNS nội bộ trỏ về IP máy chạy server. Điện thoại phải tin CA đã cấp: CA công khai thì không cần làm gì, CA nội bộ thì IT cài chứng chỉ gốc lên điện thoại. Server không chạy nếu chứng chỉ hết hạn hoặc không khớp khóa riêng, và cảnh báo nếu tên miền không có trong chứng chỉ.
- Cổng HTTPS gửi kèm `Strict-Transport-Security` (trình duyệt chỉ ghi nhớ khi chứng chỉ hợp lệ). Cổng HTTP 8000 chỉ nghe trên máy chạy server: `--host` khác `127.0.0.1` (HTTP không mã hóa ra mạng) bị từ chối, trừ khi thêm `--cho-phep-http-lan` (chỉ để thử với dữ liệu giả lập).
- Tường lửa: nếu Windows hỏi thì bấm **Cho phép** (tích đúng loại mạng đang dùng). Hoặc chạy bằng quyền Administrator (đổi `Public` thành `Private` nếu mạng là Private):
  ```powershell
  New-NetFirewallRule -DisplayName "Khai bao KSK dien thoai" -Direction Inbound -Protocol TCP -LocalPort 8443 -RemoteAddress LocalSubnet -Profile Public -Action Allow
  Remove-NetFirewallRule -DisplayName "Khai bao KSK dien thoai"     # đóng lại khi dùng xong
  ```
- Mạng phải cho các thiết bị thấy nhau. Mạng Wi-Fi khách thường chặn: dùng điểm phát sóng của điện thoại, Wi-Fi nội bộ, hoặc cáp USB.

## Mở đăng ký ra internet (Cloudflare Tunnel, miễn phí)

Server vẫn chạy trên máy này (dữ liệu nằm trong `data/ksk.db` của máy này, RPA và in phiếu tại quầy như bình thường); Cloudflare Tunnel cho người dùng ở bất kỳ đâu mở form đăng ký qua HTTPS mà không cần cấu hình router.

```powershell
winget install --id Cloudflare.cloudflared        # cài một lần
C:\Users\User\miniconda3\envs\vinmec\python.exe server.py --dien-thoai --cong-khai
```

- Khi khởi động server in dòng **Đăng ký KHÁCH LẺ**: `https://<ngẫu nhiên>.trycloudflare.com/dang-ky`. Gửi đường dẫn này cho người dùng (Zalo, web…): mỗi lần mở là một phiên khai báo khách lẻ 30 phút, gửi được một bản khai; mỗi IP mở tối đa 10 phiên / giờ.
- Mã QR tại quầy (`/quay`) và đường dẫn mời khách đoàn (`?m=`) cũng dùng địa chỉ công khai, nên điện thoại dùng 4G vẫn mở được.
- **Chỉ có form đăng ký** đi qua tunnel (cổng riêng `127.0.0.1:8081`, đổi bằng `--cong-noi-bo-cong-khai`). Trang quản lý, lễ tân, `/quay`, kiosk, Zalo giả lập, quét mã, camera **không** mở được từ internet. IP người dùng lấy từ header của Cloudflare để giới hạn số lần thử.
- **Bản nhanh (không tài khoản): đường dẫn đổi mỗi lần khởi động server**; đường dẫn cũ (đã gửi cho người dùng, trong mã QR, trong tin Zalo) hết dùng được. Muốn đường dẫn cố định: tạo Cloudflare Tunnel có tên với tên miền riêng (hoặc tunnel khác) trỏ vào `http://127.0.0.1:8081` rồi chạy `--dia-chi-cong-khai https://ten-mien-cua-ban` thay cho `--cong-khai`.
- Máy phải bật và chạy server trong suốt thời gian nhận đăng ký. Tắt server (kể cả đóng cửa sổ đột ngột) thì tunnel tắt theo.
- **Dữ liệu cá nhân thật đi qua internet và qua Cloudflare** (Cloudflare giải mã HTTPS ở máy chủ của họ rồi mã hóa lại tới máy này). Cần IT / pháp chế bệnh viện đồng ý trước khi nhận đăng ký thật.

## Luồng màn hình khai báo

(**Nhập mã khám**, nếu không mở bằng đường dẫn riêng) → Thông tin cá nhân (đã điền sẵn từ danh sách của công ty) → Giấy tờ và địa chỉ → Thông tin bổ sung → Tiền sử gia đình → Tiền sử bản thân (4 phần, 22 câu) → Xem lại và gửi → hộp **Đồng ý sử dụng thông tin** → Hoàn tất (hiện **mã vạch** của mã đăng ký `KS-0001`, ... để nhân viên quét; màn hình không in mã bằng chữ). Tổng cộng 6 bước.

- Logo Vinmec ở đầu mọi màn hình, lấy từ `web/logo-vinmec.png` (hoặc `.svg`). File hiện tại tải ngày 26/11/2026 từ đầu trang vinmec.com (`https://www.vinmec.com/static/uploads/Logo_Vinmec_System_1_ba89716472.png`). Logo là nhãn hiệu của Vinmec; dùng chính thức nên lấy bản được bộ phận truyền thông cấp và thay file này.
- **Khai báo cần mã khám** do công ty cấp (xem mục “Danh sách khám và mã khám”). Mở bằng đường dẫn riêng trong tin Zalo thì vào thẳng mẫu khai báo; mở trang chung thì phải nhập mã khám trước. Họ tên, giới tính, ngày sinh, số điện thoại, công ty được **điền sẵn** theo danh sách của công ty; nhân viên kiểm tra, sửa được (trừ công ty). Đường dẫn chung theo công ty (`?cty=`) không còn dùng (chỉ khi chạy server với tùy chọn kiểm thử `--khai-bao-tu-do`).
- Mỗi mã khai được nhiều lần: lần gửi sau **thay** bản khai trước (giữ nguyên mã đăng ký `KS-xxxx`), dùng khi khai nhầm.
- Mở lại đường dẫn sau khi đã gửi → màn **Đã hoàn thành đăng ký** → nút **Điều chỉnh thông tin**: form điền lại **toàn bộ** bản đã gửi (bản mới nhất trên máy chủ, gồm cả phần bệnh viện đã sửa; API `/api/ma-kham/da-gui`, cùng mã khám và giới hạn số lần tra như `/api/ma-kham`). Khi điều chỉnh, bấm hoặc chạm vào một ô chữ (họ tên, ngày tháng năm, số điện thoại, CCCD, số nhà, nghề nghiệp, bệnh khác…) thì **toàn bộ nội dung ô được bôi đen**, gõ là thay luôn; bấm lần nữa vào ô đang sửa thì đặt con trỏ như bình thường. Khai lần đầu không bôi đen.
- Cam kết sử dụng thông tin chỉ hiện khi bấm **Gửi thông tin**; phải tích "Tôi đã đọc và đồng ý" rồi bấm "Đồng ý và gửi" thì dữ liệu mới được gửi và màn "Đã gửi thông tin thành công" mới hiện.
- Tự lưu nháp trong trình duyệt khi đang khai. Mở lại trang sẽ hỏi tiếp tục hay xóa; nháp **không tự điền** lên màn hình (thiết bị dùng chung). Nháp bị xóa sau khi gửi hoặc bấm "Về trang đầu".
- Bấm **Tiếp tục** khi còn thiếu sẽ chỉ ra đúng chỗ cần sửa (không làm mờ nút).
- Tiền sử gia đình: tích từng bệnh (chọn nhiều); "Bệnh khác" hiện ô nhập tên bệnh. Có thêm ô "Gia đình không có ai mắc bệnh nào ở trên" để phân biệt "không có" với "chưa trả lời"; ô này loại trừ các ô còn lại.
- Số nhà, tên đường không bắt buộc (cùng quy tắc OH_Demo: chỉ bắt buộc Tỉnh và Phường/Xã).

## Bệnh viện: đưa danh sách vào OH hoặc tải Excel (không cần gõ lệnh khi dùng hằng ngày)

1. Tạo tài khoản bệnh viện một lần: `python tools/tao_tai_khoan.py tao --benh-vien --ten benhvien.admin`
2. Mở `http://127.0.0.1:8000/quan-ly` và đăng nhập bằng tài khoản đó.
3. Chọn **ngày đăng ký**, **tích một hoặc nhiều công ty**, rồi chọn một trong hai nút: **Tạo danh sách** (đưa thẳng vào OH, xem mục dưới) hoặc **Tải Excel** (bước 4–5).
   Tải Excel: mỗi công ty một file `DS_app_<CÔNG TY>_<ngày đăng ký>_<giờ>.xlsx`.
4. Bấm **Tải Excel** → mở **hộp chọn thư mục** (Edge/Chrome) → chọn thư mục muốn lưu: mỗi công ty một file được lưu vào đó (trùng tên thì thêm `_2`, `_3`…). Bấm Hủy trong hộp thì không lưu gì. Xong không hiện thông báo; có lỗi thì báo trên trang. Trình duyệt không chọn được thư mục thì file vào thư mục Tải xuống.
5. Mở `OH_Demo\OHDemo.exe` và `RPA\dist\RPA_OHDemo.exe`. Trong RPA bấm **Chọn file…**, chọn file cần chạy, rồi bấm **Chạy RPA**.

- Người chờ công ty xác nhận không có trong file. Chạy RPA lại với người đã nhập sẽ **ghi đè chỗ đã sửa tay trên OH** bằng dữ liệu đăng ký.
- "Đã xuất" nghĩa là đã tạo và lưu file, **chưa chắc đã vào OH**: xem cột trạng thái trong RPA và file `ds lỗi - <tên file>.xlsx` cạnh file đã chạy.
- File xuất **chứa đủ CCCD và số điện thoại** (RPA cần để nhập), không chứa tiền sử bệnh. Trên màn hình CCCD và số điện thoại được che. Giải pháp che dữ liệu ngay trong file: xem [docs/GIAI_PHAP_BAO_MAT_DU_LIEU.md](docs/GIAI_PHAP_BAO_MAT_DU_LIEU.md) (**chưa triển khai**).
- Mỗi lần xuất ghi vào nhật ký (bảng `nhat_ky`, loại `xuat`: ai, lúc nào, mã khai báo; không có thông tin cá nhân).
- Tài khoản bệnh viện mặc định **chỉ đăng nhập được trên máy chạy server**; muốn dùng từ máy khác phải đặt sau reverse proxy HTTPS và chạy `python server.py --sau-proxy --cho-benh-vien-tu-xa` (xem mục Quyền riêng tư và bảo mật).

Trên màn hình máy tính (từ 900×560), trang bệnh viện **không cuộn cả trang**: chỉ bảng danh sách và bảng trạng thái OH cuộn bên trong; số trang nằm cạnh nút **Tải Excel**. Điện thoại thì trang cuộn bình thường.

### Tạo danh sách: đưa thẳng vào OH (không cần mở RPA_OHDemo.exe)

1. Mở `OH_Demo\OHDemo.exe` (**một cửa sổ**) trên máy chạy server.
2. Trên trang bệnh viện, tích công ty → **Tạo danh sách** → kiểm tra số người trong hộp xác nhận → **Đưa N người vào OH**.
3. Theo dõi tiến độ từng người ngay trên trang: Đã tạo / Đã cập nhật / Không đổi / Cần điền tay / Lỗi. Cạnh tiêu đề bảng có dòng **“Đã hoàn thành x/y · Lỗi z”** cập nhật mỗi giây cho tới khi xong (Lỗi tính cả Cần điền tay); xong thì giữ kết quả cuối. **Dừng** làm xong người đang xử lý rồi mới dừng.

- Server mở tiến trình riêng `tools/rpa_web.py`, dùng đúng bộ máy của RPA (tìm trùng, đọc lại sau khi lưu). Dữ liệu chuyển trực tiếp và **không ghi file nào**: mọi kết quả lưu vào cơ sở dữ liệu (bảng `oh_lan`, `oh_dong`, `oh_thay_doi`, xem mục "Cơ sở dữ liệu"), gồm giá trị đã điền vào OH ở lượt đó, kết quả và PID từng người, danh sách lỗi, nhật ký thay đổi trước / sau của RPA; thông tin cá nhân được mã hóa. Xuất bản đọc được khi cần đối soát: `python tools/xuat_nhat_ky_oh.py lan | loi --lan <mã lượt> | thay-doi --ngay DD-MM-YYYY` (file xuất có thông tin cá nhân). `RPA_OHDemo.exe` chạy riêng vẫn ghi `ds lỗi`, `nhat_ky_thay_doi.jsonl`, `bao_cao_thay_doi.xlsx` cạnh file Excel như cũ; lần khởi động server sau, các file đó trong `web bung\<ngày>\` được nhập vào cơ sở dữ liệu rồi cất vào `data/da_chuyen_sang_csdl/web bung/<ngày>/`.
- **Tốc độ điền**: `"rpa_giay_moi_o"` trong `data/cau_hinh.json` = số giây cho **mỗi ô** RPA ghi chữ / chọn mục trên OH (hiện là `1`, để người xem theo kịp; `0` = nhanh nhất, tối đa `5`). Với 1 giây/ô, một khách mới (14 ô) mất khoảng 18 giây thay vì khoảng 6 giây. Đọc khi bấm **Đưa N người vào OH**, sửa xong không cần khởi động lại server. Chạy server với `--rpa-giay-moi-o N` thì dùng N thay cho cấu hình (ví dụ `0` khi kiểm thử). Không áp dụng cho `RPA_OHDemo.exe` chạy riêng.
- Mặc định **bỏ qua người đã đưa vào OH** (theo nhật ký `oh` trong cơ sở dữ liệu). Bỏ tích để chạy lại: chỗ đã sửa tay trên OH có thể bị ghi đè. Nhật ký không biết OH đã bị xóa hay khởi động lại (OHDemo mất dữ liệu khi đóng): khi đó cũng bỏ tích.
- Chỉ dùng được **trên máy chạy server** (máy đang mở OH), kể cả khi bật `--cho-benh-vien-tu-xa`; điện thoại không gọi được. Mỗi lúc một lượt; không chạy `RPA_OHDemo.exe` cùng lúc.
- OH đang thu nhỏ được tự mở lại (không giành tiêu điểm). Bị thu nhỏ đúng lúc đang ghi thì người đó có thể báo Lỗi; chạy lại để làm nốt. Đóng OH thì lượt chạy dừng. Khóa màn hình: chưa kiểm thử.
- Đóng trình duyệt hay hết phiên đăng nhập không làm lượt chạy dừng; tắt server thì RPA dừng sau người đang xử lý.
- Lượt chạy có người Lỗi / Cần điền tay: bảng trạng thái có nút **Tải Excel lỗi**: mỗi người một dòng với **mã lỗi** (ví dụ `SO-DIEN-THOAI`, `NGAY-SINH`, `DIA-CHI`, `HO-TEN`, `TRUNG-HO-SO`, `OH-CHO`), nhóm lỗi, lý do và dữ liệu **đã gửi vào OH ở lượt đó** (có CCCD, số điện thoại; chỉ tải được trên máy chạy server). Đọc từ cơ sở dữ liệu nên vẫn tải được sau khi khởi động lại server. Bấm nút: file được lưu vào `web bung\<hôm nay>\ds_loi_oh\` và **mở trong Excel ở chế độ phóng to toàn màn hình**; không mở được Excel (hoặc chạy với `--khong-mo-word`) thì tải file về như thường.
- **Đối soát** và **Khôi phục** của RPA_OHDemo.exe cần file danh sách nên **chưa dùng được** cho các lượt chạy từ web.
- Cần Python chạy server có `pywinauto`, `pywin32`, `openpyxl`. Bộ điều khiển viết riêng cho OHDemo (tên cửa sổ, mã từng ô); dùng với OH thật phải viết lại phần này.

## Bệnh viện: tìm theo mã, quét mã vạch, in phiếu khám

Khách gửi khai báo xong thấy **mã vạch** (Code 128) của mã đăng ký `KS-xxxx`; màn hình của khách không in mã bằng chữ. Trên trang bệnh viện, **ô tìm mã** nằm bên trái ô lọc Ngày đăng ký; nhận mã theo ba cách:

| Cách | Thao tác |
| --- | --- |
| Gõ tay | Gõ `KS-0004`, `ks 4` hoặc `4` rồi **Enter** |
| Máy quét mã vạch cắm USB | Bấm vào ô mã rồi quét (máy quét gõ mã và Enter). Sau mỗi lần tìm, mã cũ được chọn sẵn để lần quét sau ghi đè |
| Điện thoại | Chạy `python server.py --dien-thoai` → điện thoại mở đường dẫn quét in trên cửa sổ server → chĩa camera vào mã vạch của khách. Mã **tự hiện** trên máy tính và tìm đến người đó |

- Tìm thấy: hiện thẻ khách hàng với dòng "họ tên - năm sinh - giới tính - công ty", CCCD và số điện thoại (đã che), ngày đăng ký và nút **In phiếu khám**. Ẩn thẻ: bấm × trong ô mã hoặc xóa trống ô. Nếu người đó đang có trong danh sách phía dưới thì lật đến đúng trang và tô sáng dòng. Việc tìm không đổi ngày hay công ty đang chọn để xuất.
- Điện thoại quét: Chrome Android đọc mã ngay trên máy; trình duyệt không hỗ trợ (ví dụ iPhone) gửi ảnh để máy tính đọc. Camera không mở được thì dùng **Chụp ảnh mã vạch** hoặc gõ mã.
- Mã ghép của điện thoại quét **khác** mã ghép khai báo: chỉ mở được trang quét, chỉ gửi được mã; không đọc dữ liệu, không in phiếu. Mã mới mỗi lần khởi động server.
- Mọi trang bệnh viện đang đăng nhập trên máy chủ đều nhận cùng một lần quét; nên dùng một trang tại một thời điểm.
- Việc trang tự hỏi mã quét không giữ phiên đăng nhập: quá 15 phút không thao tác vẫn tự đăng xuất.

**In phiếu khám** (cột cuối của danh sách và nút trong thẻ kết quả):

- Dùng đúng form Word và cách điền của `In_Phieu/` (thư mục `In_Phieu/Mau/`): Nam/Nữ chọn theo giới tính đã khai; **gói khám theo xác nhận của công ty** (xem mục “Công ty xác nhận danh sách và gói khám”). Người công ty chưa xác nhận: nút **In phiếu** bị khóa.
- Điền từ bản khai: họ tên, ngày sinh, tuổi, giới tính, số CCCD, ngày cấp, nơi cấp, dân tộc, nghề nghiệp, số điện thoại, công ty, **nơi ở hiện tại** (số nhà, phường/xã, tỉnh), **tiền sử gia đình và tiền sử bản thân** (trang 4, do `tools/dien_phieu.py` đánh dấu), và **PID** nếu người đó đã được đưa vào OH bằng **Tạo danh sách**: in dạng **mã vạch Code 128** kèm PID chữ nhỏ (8 pt) bên dưới, ngay dưới nhãn "PID" ở trang 1 và trong khung PID trang 2, để nhân viên quét vào OH; chưa có PID thì trang 1 giữ dòng chấm để viết tay. "Đối tượng", "lý do khám" lấy theo cấu hình của In_Phieu. Để trống vì app không thu: nguồn chi trả, nhóm máu, các câu hỏi ở trang 2 và trang 5, phần khám.
- File lưu ở `web bung\<hôm nay>\phieu_in\` và tự mở bằng ứng dụng mở `.docx` của máy (Word) để in. File đang mở thì phiếu mới được lưu tên khác. Dùng từ máy khác (`--cho-benh-vien-tu-xa`) thì file được tải về.
- Phiếu chứa thông tin cá nhân đầy đủ **và tiền sử bệnh**: chỉ in cho người được phép xem, xóa khi không còn cần.

**Chụp lại luồng quét mã và phiếu in** (ảnh `09_…` đến `15_…` trong `screen-app/`):

```powershell
$env:PYTHON = "<đường dẫn python.exe có đủ thư viện>"   # bỏ qua nếu lệnh python đã đủ
node tools/chup_quet_in_phieu.mjs
```

Công cụ tự chạy với **dữ liệu giả lập** trên server tạm (không đụng `data/ksk.db`): khách gửi khai báo → máy tính mở trang bệnh viện → trình duyệt cỡ điện thoại dùng camera giả soi mã vạch → máy tính tự tìm khách → in phiếu → chụp phần thông tin cá nhân trên trang 2 và trang 4 của phiếu. Cần Node 22+, Edge/Chrome, Microsoft Word và thêm `PyMuPDF`, `pywin32`.

**Chụp một hồ sơ trọn vẹn** (ảnh `16_…` đến `21_…` và file phiếu mẫu `.docx` trong `screen-app/`):

```powershell
node tools/chup_ho_so_day_du.mjs        # đặt $env:PYTHON như trên nếu cần
```

Một khách hàng **giả lập** khai đủ mọi mục → **Tạo danh sách** (RPA tạo hồ sơ, OH cấp PID) → in phiếu → chụp tiến độ, hồ sơ trên OH và các trang phiếu đã điền. Dùng server tạm và một cửa sổ OHDemo riêng mở ngoài màn hình (`tools/oh_chup.py`), không đụng dữ liệu thật hay cửa sổ OH đang mở.

**Chụp toàn bộ luồng để ghép video** (ảnh vào `screen-app/screen-video/`):

```powershell
node tools/chup_video.mjs        # đặt $env:PYTHON như trên nếu cần
```

Tự thao tác lần lượt: khách khai báo 6 bước → quản lý công ty (đăng nhập, danh sách, tìm, lọc, chi tiết, xuất Excel, gửi đường dẫn, hỗ trợ) → bệnh viện (đăng nhập, điện thoại quét mã vạch, tìm thấy khách, Tạo danh sách vào OH, hồ sơ trên OH, in phiếu và các trang phiếu, Tải Excel). Mỗi bước có ảnh **trống** (`_trong`) và **sau khi điền/thao tác** (`_da-dien`…), đặt tên `NNN_<phần>_<bước>.png` theo thứ tự xem, cùng cỡ 1440x900. `mo_ta.txt` ghi mô tả từng ảnh (dùng làm phụ đề). Dữ liệu giả lập, server tạm và cửa sổ OHDemo riêng; ảnh `NNN_*.png` cũ trong thư mục bị thay.

**Dựng video** từ bộ ảnh trên (không âm thanh, 1920x1080, khoảng 4,5 phút): có màn giới thiệu, màn mở đầu từng phần, màn kết; mỗi ảnh kèm mô tả bước, nhãn “trước/sau khi điền” và các vùng quan trọng được khoanh cam, đánh số (theo `vung.json` do `chup_video.mjs` ghi).

```powershell
python tools/dung_video.py      # -> screen-app/screen-video/video_luong_hoat_dong.mp4 (cần Pillow, numpy, imageio-ffmpeg)
```

**Chạy demo tự động trên màn hình để quay video** (bật phần mềm quay màn hình trước, rồi chạy):

```powershell
node tools/demo_tu_dong.mjs                 # đặt $env:PYTHON như trên nếu cần
node tools/demo_tu_dong.mjs --cho-bam       # trước mỗi phần chờ bấm Enter ở cửa sổ lệnh
node tools/demo_tu_dong.mjs --cham 1.5      # chậm hơn 1,5 lần
node tools/demo_tu_dong.mjs --quay --cho-bam   # tự quay video bằng OBS Studio
node tools/demo_tu_dong.mjs --phan 4,5         # chỉ chạy các phần chọn (1–5); phần bị bỏ được làm sẵn qua API
```

Trình duyệt hiện thật trên màn hình và tự thao tác như người dùng (gõ từng ký tự, vòng tròn vàng ở chỗ bấm, dòng chú thích mỗi bước). Màn mở đầu từng phần nền trắng:

1. **Công ty lên danh sách khám**: đăng nhập, **Thêm danh sách** → dán bảng từ Excel (có tiêu đề, cột thừa, số điện thoại mất số 0) → **Lưu, cấp mã khám và gửi Zalo**: mỗi người một mã khám và nhận ngay tin Zalo (một số giả lập lỗi) → đăng xuất.
2. **Nhân viên khai báo** (cửa sổ hẹp như điện thoại, giữa màn hình): mở hộp thư Zalo giả lập → **Khai báo ngay** → thông tin cơ bản đã điền sẵn, kiểm tra rồi khai tiếp đủ 6 bước, đồng ý, gửi → màn hình mã vạch. Chú thích nằm **bên trái** điện thoại, danh sách các bước **bên phải**.
3. **Công ty xác nhận**: danh sách đã cập nhật Đã đăng ký / Chưa đăng ký, lọc “Chưa đăng ký”, tìm, lọc ngày, xem chi tiết, **xác nhận danh sách** (gói chung cơ bản, nâng gói tiêu chuẩn cho một người, loại một người), xuất Excel, đăng xuất. Bỏ phần 3 thì script tự xác nhận cả danh sách Vinfast; người Vincom luôn ở trạng thái chờ để thấy cách bệnh viện hiển thị.
4. **Bệnh viện**: đăng nhập, gõ mã để lọc, bấm tên để sửa thông tin và lưu, **Tạo danh sách** → màn hình chia đôi: **OH bên trái** (RPA điền từng người), **trang quản lý bên phải** (bảng 1 và dòng “Đã hoàn thành x/y · Lỗi z”); xong trang quản lý trở lại toàn màn hình với bảng kết quả có PID; có người lỗi thì mở Excel danh sách lỗi toàn màn hình; **In phiếu** (mở bằng Word); **Tải Excel**; đăng xuất.
5. **Khách tự in phiếu tại quầy** (trang `/user`): **camera giả lập** — script `tools/demo_camera_gia.py` tạo hình như camera ở quầy (mặt quầy, điện thoại của khách hiện đúng màn hình mã vạch ở phần 2 được đưa vào giữa khung, hơi rung tay, rồi rút ra) và gửi lên máy chủ đúng như trang camera của điện thoại thật; máy chủ đọc mã vạch trong hình → màn hình xác nhận hiện thông tin khách → bấm **Đúng – In phiếu** → hiện tờ phiếu in ra. Không cần điện thoại; cổng camera của server demo chỉ nghe trên máy này.

- `--quay`: tự quay bằng **OBS Studio** — bắt đầu ở màn mở đầu, dừng ở màn kết, in đường dẫn file (lưu theo cài đặt Output của OBS, hiện là MKV). Khi có `--cho-bam`, lúc chờ bấm Enter thì tạm dừng quay. Nguồn quay: cảnh có “Display Capture” (cả màn hình); chưa có thì tạo cảnh “Demo KSK”.
- `--moc <file.jsonl>`: ghi mốc thời gian của từng chú thích / màn tiêu đề (giây kể từ lúc bắt đầu quay, trừ thời gian tạm dừng) để viết kịch bản lồng tiếng khớp video, ví dụ `node tools/demo_tu_dong.mjs --quay --cham 1.3 --moc moc.jsonl`.
  - OBS chưa mở: script tự bật **WebSocket Server** trong cấu hình OBS (có mật khẩu; bản cũ lưu `config.json.truoc-demo`), mở OBS thu nhỏ xuống khay, quay xong tự đóng.
  - OBS đang mở: cần đã bật Tools → WebSocket Server Settings → Enable WebSocket server (hoặc đóng OBS để script tự làm); quay xong để nguyên OBS.
  - Lần đầu Windows Firewall có thể hỏi quyền mạng cho OBS: bấm **Cancel** là đủ (script nối qua chính máy này, không cần mở cho mạng ngoài).
- Dữ liệu giả lập trên server tạm (cổng riêng, thư mục tạm), không đụng `data/ksk.db` hay tài khoản thật. Mỗi lần chạy ngày sinh, CCCD, số điện thoại khác nhau.
- OH: mở **một cửa sổ OHDemo riêng** (OHDemo không lưu dữ liệu khi đóng), RPA chỉ điều khiển cửa sổ đó; đóng khi xong (`--giu-oh` để giữ lại). Cửa sổ OH khác đang mở không bị đụng tới.
- Trong lúc chạy không dùng chuột, bàn phím. `--khong-mo-word`: in phiếu / danh sách lỗi nhưng không mở Word, Excel. Cửa sổ OH không thu nhỏ được dưới cỡ tối thiểu của nó (1000 điểm ảnh) nên phần OH có thể rộng hơn nửa màn hình một chút.

### Sửa thông tin của khách (nhân viên bệnh viện)

Bấm **tên khách** trong bảng “Danh sách đăng ký khám” → biểu mẫu bên phải có đủ thông tin cơ bản (không che): công ty, họ tên, giới tính, ngày sinh, số điện thoại, số CCCD, ngày cấp, nơi cấp, địa chỉ thường trú (tỉnh, phường/xã, số nhà), dân tộc, nghề nghiệp, nơi ở hiện tại. Sửa rồi **Lưu thay đổi**: bảng cập nhật ngay, kiosk và phiếu in sau đó dùng thông tin mới.

- Cùng quy tắc kiểm tra như khi khách khai báo (CCCD 12 số, số điện thoại 10 số, tỉnh/xã trong danh mục…); ô sai được đánh dấu đỏ. **Tiền sử bệnh không sửa ở đây.**
- Họ tên tự viết hoa, tuổi tính lại theo ngày sinh. Mã đăng ký, thời gian gửi, tiền sử bệnh giữ nguyên; bản khai ghi thêm ai sửa, lúc nào.
- Người **đã đưa vào OH** mà sửa sau đó: được coi là chưa vào OH, nên lần **Tạo danh sách** tiếp theo tự đưa lại để cập nhật OH. Phiếu đã in trước khi sửa cần in lại.
- Nhật ký (bảng `nhat_ky`, loại `sua`): ai, lúc nào, mã nào, **tên các trường** đã sửa (không ghi giá trị).

## Công ty xác nhận danh sách và gói khám

Gói khám do **công ty khách hàng** chốt, không do bệnh viện chọn hay gán sẵn.

1. Khách gửi khai báo → trạng thái **Chờ xác nhận**. Bệnh viện **vẫn thấy** người đó trong danh sách nhưng cột Gói khám ghi “Chờ công ty xác nhận”: chưa **In phiếu**, chưa được đưa vào OH (**Tạo danh sách**), không có trong **Tải Excel**; kiosk báo “chưa được công ty xác nhận, gặp nhân viên”. Đã xác nhận nhưng bệnh viện chưa đưa vào OH thì kiosk báo “Chưa có thông tin trên hệ thống”.
2. Quản lý công ty (trang `/quan-ly`) bấm **Xác nhận danh sách (N chờ)** → chọn **gói khám chung** cho cả danh sách, **nâng gói** cho từng người nếu cần (ví dụ nhân viên cấp cao), **bỏ tích** người không thuộc danh sách khám (loại) → **Xác nhận**.
3. Bệnh viện thấy gói khám ngay (trang tự tải lại khi đổi ngày hoặc bấm F5). Người **bị loại** không còn hiện ở bệnh viện; tìm mã người đó thì báo “đã bị công ty loại”.

- Người khai báo **sau** lần xác nhận ở trạng thái chờ; nút trên trang công ty hiện số người chờ để xác nhận bổ sung. Mở lại hộp xác nhận thì giữ đúng lựa chọn cũ; có thể đổi gói, đưa lại người đã loại.
- Người **đã được bệnh viện đưa vào OH**: công ty không tự đổi gói hay loại được (báo “liên hệ bệnh viện”), để không lệch với hồ sơ trên OH.
- Bệnh viện **đổi công ty** của một người (biểu mẫu sửa): xác nhận của công ty cũ hết hiệu lực, người đó chờ công ty mới xác nhận.
- Lưu ở bảng `xac_nhan`; nhật ký (loại `xac_nhan`) ghi ai, lúc nào, mã nào, trạng thái, gói (không ghi tên, CCCD). File Excel của công ty có thêm cột **Gói khám**.
- `data/goi_cong_ty.json` (gói giả lập ngẫu nhiên theo công ty trước đây) **không còn được dùng**.

## Kiosk tự in phiếu khám (khách tự làm)

Khách quét mã vạch đăng ký ở máy kiosk → màn hình chữ lớn hiện **họ tên, năm sinh, số điện thoại, số CCCD, giới tính, địa chỉ** (kèm công ty, gói khám) → khách bấm:

- **Chỉ người đã được bệnh viện đưa vào OH mới quét ra thông tin** (đã có lần **Tạo danh sách** thành công, theo nhật ký `oh`). Người chưa vào OH: kiosk báo **“Chưa có thông tin trên hệ thống”**, không hiện họ tên hay thông tin nào, không in được. Người chưa được công ty xác nhận: báo “Chưa được công ty xác nhận” như trước. Áp dụng cho cả kiosk thật và màn hình 2 của trang `/user`.
- Bệnh viện **sửa thông tin** người đã vào OH thì người đó được coi là chưa vào OH (giống nút Tạo danh sách): kiosk chặn lại cho đến khi được đưa vào OH lần nữa.

- **Đúng – In phiếu**: in **một tờ duy nhất là trang 1 của phiếu khám** (danh mục các phòng khám theo gói công ty đã xác nhận; người chưa được xác nhận không in được). Phiếu Word đầy đủ vẫn được lưu ở `web bung\<hôm nay>\phieu_in\` như khi nhân viên in.
- **Chưa đúng – Gặp nhân viên**: màn hình hướng dẫn đến quầy kèm mã to; trên trang bệnh viện dòng của khách có dấu **“Khách báo sai”**. Nhân viên sửa xong bấm **In phiếu** cho khách thì dấu tự mất.
- Không thao tác 45 giây, hoặc 10 giây sau khi in, màn hình tự xóa thông tin và quay về màn chờ.

**Cách lắp đặt**

| Trường hợp | Mở kiosk |
| --- | --- |
| Màn hình + máy quét + máy in cắm vào máy chạy server | `tools\mo_kiosk.cmd` (mở `http://127.0.0.1:8000/kiosk`) |
| Máy kiosk riêng cùng mạng (cần chạy `server.py --dien-thoai`) | `tools\mo_kiosk.cmd "https://<IP>:8443/kiosk?q=<mã>"`: đường dẫn in ra khi server khởi động. Mã ghép **cố định** (lưu ở `data/kiosk.json`), chỉ cần ghép một lần; xóa file này để đổi mã |

- `mo_kiosk.cmd` mở Edge **toàn màn hình** với `--kiosk-printing`: bấm In là in thẳng ra **máy in mặc định** của máy kiosk, không hiện hộp thoại. Thoát: Alt+F4.
- Máy quét mã vạch USB (kiểu bàn phím, có Enter sau mã) dùng ngay. **Mỗi kiosk cần một máy tính riêng**: hai máy quét cắm chung một máy tính cùng gõ vào một cửa sổ nên không tách được hai màn hình.
- Xuất trang 1 ra PDF dùng **Microsoft Word trên máy chạy server**, mỗi lần in khoảng 5–6 giây; hai kiosk bấm cùng lúc thì lần sau chờ lần trước.
- **Bảo vệ dữ liệu:** mã đăng ký là số liên tiếp nên ai đứng ở kiosk cũng có thể gõ mã người khác. Mặc định kiosk **che bớt** CCCD (chỉ 4 số cuối), số điện thoại (0912 \*\*\* 678), bỏ số nhà; mỗi máy tối đa 15 lần tra cứu/phút. Muốn hiện đầy đủ: thêm `"kiosk_hien_day_du": true` vào `data/cau_hinh.json`.
- Nhật ký (loại `kiosk`): thời điểm, việc (in / báo sai), mã đăng ký, máy (không có tên, CCCD).

### Mô phỏng quầy tự in trên một màn hình (`/user`)

Mở `http://127.0.0.1:8000/user` **trên máy chạy server** để trình diễn toàn bộ thao tác của khách mà không cần máy quét, màn hình kiosk và máy in thật. Trang có hai màn hình nhỏ:

- **Màn hình 1 · Máy quét**: hình trực tiếp từ **camera điện thoại**. Chạy server với `--dien-thoai`, rồi dùng điện thoại (cùng Wi-Fi) quét mã QR hiện trong màn hình 1 (đường dẫn `https://<IP>:8443/camera?c=<mã>` cũng in ra khi server khởi động). Trình duyệt hỏi quyền camera: chọn Cho phép. Điện thoại gửi khoảng 4–5 hình/giây; máy chủ đọc mã vạch trong hình và chuyển mã sang màn hình 2.
- **Màn hình 2 · Màn hình xác nhận thông tin**: chính trang kiosk 1920×1080 thu nhỏ. Mã vừa quét hiện **đầy đủ** thông tin khách (ngày sinh, số điện thoại, số CCCD, địa chỉ có số nhà — không che như kiosk thật) để kiểm tra; chỉ có một nút **Thông tin chính xác và in phiếu**. Khi in, **không gửi ra máy in**: trang hiện tờ phiếu (PDF trang 1) trong khung “Phiếu in ra”.
- Cùng một mã nằm trong khung hình chỉ tính một lần quét trong 6 giây. Hình từ camera chỉ giữ khung mới nhất trong bộ nhớ, không lưu ra đĩa. Mã ghép camera đổi mỗi lần khởi động server.
- Trang `/user` và các API `/api/mo-phong/*` chỉ dùng trên máy chạy server; điện thoại ghép camera chỉ gửi được hình, không mở được trang khai báo, kiosk hay quản lý.

## Khách lẻ khám tổng quát (tự khai tại quầy)

Khách lẻ tới quầy tự khai trên điện thoại; nhân viên **không nhập tay** thông tin; RPA nhập OH theo nguyên tắc **thà dừng còn hơn ghi sai**. Không dùng quét QR trên CCCD hay VNeID. Luồng khách đoàn không đổi. Danh sách kiểm thử tay và các câu hỏi còn chờ khoa / IT: [docs/KHACH_LE.md](docs/KHACH_LE.md).

1. **Mã QR động tại quầy**: chạy server với `--dien-thoai`, mở `http://127.0.0.1:8000/quay` **trên máy chạy server** (màn hình phụ ở máy khác: đường dẫn `https://<IP>:8443/quay?p=<mã>` in ra khi khởi động; mã ghép cố định, lưu trong CSDL). Mã QR đổi mỗi 60 giây và đổi ngay khi có người vừa quét. Mỗi mã chứa một token ngẫu nhiên 144 bit, hạn 90 giây, **dùng 1 lần**.
2. **Khách quét mã** → `https://<IP>:8443/le?t=<token>` (chỉ cổng HTTPS, Wi-Fi nội bộ) → phiên khai báo **30 phút**, gửi được **một** bản khai. Mã sai, hết hạn, đã dùng: “Vui lòng quét lại mã tại quầy”; một IP mở mã sai 10 lần trong 5 phút bị chặn tạm.
3. **Form khai báo** (cùng form khách đoàn, chế độ khách lẻ): không cần mã khám, không có ô nào điền sẵn, không có ô Công ty; thêm **Đối tượng khám** (bắt buộc), **Nơi làm việc / học tập** (không bắt buộc), bước **Gói khám**. Nghề nghiệp chỉ nhập khi là “Người lao động”; “Học sinh, sinh viên” tự ghi “Học sinh/Sinh viên”. **Chưa đủ 18 tuổi** (tính tại ngày khai): bắt buộc người giám hộ (họ tên, quan hệ, số điện thoại); hộp “Đồng ý sử dụng thông tin” ghi rõ người giám hộ là người xác nhận. Màn xem lại hiện họ tên và số CCCD chữ lớn; khách phải tích “Tôi đã kiểm tra họ tên và số CCCD”. Gửi xong nhận **mã vạch KL-0001, KL-0002…**
4. **Kiểm tra chéo CCCD** (giao diện và máy chủ; máy chủ trả 422 kèm lý do): chữ số thứ 4 = thế kỷ + giới tính (1900–1999: Nam 0, Nữ 1; 2000–2099: Nam 2, Nữ 3; 2100–2199: Nam 4, Nữ 5), chữ số 5–6 = 2 số cuối năm sinh. Sai: “Số CCCD không khớp với ngày sinh/giới tính, vui lòng kiểm tra lại”. Chỉ áp dụng cho khách lẻ. Không phát hiện được sai ở 6 số cuối, sai ngày/tháng sinh, hay CCCD của người khác cùng năm sinh và giới tính.
5. **Lễ tân** (tài khoản bệnh viện, `/quan-ly` → tab **Khách lẻ chờ duyệt**, tự cập nhật mỗi 3 giây; gõ / quét mã KL ở ô tìm của tab nào cũng được): bảng gồm nút **Tạo hồ sơ**, mã khám, họ tên, ngày sinh, giới tính, số CCCD, số điện thoại (che), gói khám, địa chỉ thường trú, trạng thái (**Chưa duyệt** / **Đã duyệt**, kèm dòng nhỏ: đang tạo hồ sơ, đã có PID, hoặc chưa tạo được hồ sơ + mã lỗi và lý do) và **cây bút** để xem đủ / điều chỉnh thông tin (cùng quy tắc kiểm tra; chỉ khi chưa duyệt hoặc chưa tạo được hồ sơ; mỗi lần mở ghi nhật ký `doi_chieu`: ai, lúc nào, mã nào; nhật ký sửa chỉ ghi tên trường). **Tạo hồ sơ**: khách chưa duyệt → duyệt với gói khách đã chọn rồi tự vào hàng đợi RPA; khách đã duyệt mà chưa có hồ sơ / RPA báo lỗi → chạy lại RPA. Máy chủ vẫn có các thao tác tra PID, từ chối, ghi PID tay, ghi nhận đã thu tiền (API `/api/quan-ly/bv/le/*`) nhưng giao diện hiện không có nút cho các việc này.
6. **RPA**: hàng đợi riêng, **mỗi lúc một khách**, không chạy cùng lượt “Tạo danh sách” của khách đoàn; khách đang chạy / đã vào OH thì không chạy lại. Tra hồ sơ: (a) theo CCCD nếu OH có ô giấy tờ — khớp đúng 1 hồ sơ thì dùng PID cũ, **chỉ điền ô trống**, chỗ khác nhau ghi thành danh sách cho lễ tân; (b) theo họ tên + năm sinh / số điện thoại. Mơ hồ (trùng họ tên + năm sinh hoặc số điện thoại mà thiếu / khác CCCD, nhiều hồ sơ) → **dừng, mã TRUNG-HO-SO**, về hàng chờ lễ tân. Không thấy cửa sổ / ô nhập như dự kiến → **dừng, mã OH-GIAO-DIEN**, cả hàng đợi tạm dừng đến khi lễ tân bấm **Chạy tiếp**. Vẫn đọc lại sau khi lưu và ghi nhật ký trước / sau (`oh_thay_doi`, cột `loai_khach = le`). Không nhập tiền sử bệnh vào OH.
   - **OHDemo không có ô CCCD** (mục Official Documents chỉ có nút “+”), nên với OHDemo mọi khách đã có hồ sơ cùng họ tên + năm sinh / SĐT đều dừng ở TRUNG-HO-SO; nhánh (a) chỉ chạy khi OH thật có cột CCCD trong kết quả tìm.
7. **Kiosk / in phiếu**: kiosk nhận mã KL; chỉ in khi đã vào OH (có PID), trạng thái khác: “Vui lòng đến quầy lễ tân”. Phiếu chọn mẫu theo giới tính × gói (`mau_phieu` của gói); ghi đối tượng khám, lý do khám theo đối tượng, nơi làm việc / học tập. **Dưới 18 tuổi**: chưa có mẫu riêng (TODO chờ khoa) → kiosk và trang bệnh viện báo lễ tân in tay, **không dùng mẫu người lớn**. Kiosk vẫn che CCCD, số điện thoại.

**Cấu hình** (`data/cau_hinh.json`): `tien_to_ma_le` (mặc định `KL`); `doi_tuong_kham` (`ma`, `ten`, `nhap_nghe` = phải nhập nghề nghiệp, `nghe_nghiep` = tự ghi, `ly_do_kham` = ô “Lý do khám” trên phiếu); `goi_kham_le` (`ma`, `ten`, `mo_ta`, `gia`, `mau_phieu`: `coban` | `tieuchuan`) — **hiện là dữ liệu mẫu giả lập**, chờ khoa xác nhận danh mục, tên, giá.

**Giới hạn còn lại**: token, phiên khai báo, hàng đợi RPA chỉ trong bộ nhớ (khởi động lại server: khách quét lại mã; khách đã duyệt chưa chạy thì lễ tân bấm **Đưa vào OH**); chưa có mẫu phiếu dưới 18 tuổi; lý do khám cho đối tượng “Khác” để trống; chưa ghi số hóa đơn; OHDemo không lưu CCCD.

## Danh sách khám và mã khám (công ty)

Công ty lên danh sách người được khám trước; chỉ người trong danh sách mới khai báo được.

1. Trang công ty → **Thêm danh sách** → bảng nhập kiểu Excel với 4 cột bắt buộc: **Họ và tên, Ngày sinh (dd/mm/yyyy), Giới tính (Nam/Nữ), Số điện thoại**.
   - Gõ trực tiếp, hoặc **dán từ Excel**: chọn các ô trong Excel → Ctrl+C → bấm ô đầu tiên → Ctrl+V. Dán cả bảng **có dòng tiêu đề** thì cột tự xếp đúng chỗ (nhận “Họ tên”, “SĐT”, “Điện thoại”, “Năm sinh”…), cột thừa (STT, phòng ban…) bị bỏ qua. Không có tiêu đề thì dán **từng cột** vào đúng cột.
   - Tự chuẩn hóa: họ tên viết hoa, bỏ khoảng trắng thừa; số điện thoại mất số 0 đầu (Excel) hoặc `+84` → `0…`; giới tính Nam/Nữ/M/F. Ô sai tô đỏ, còn lỗi thì không lưu. Bảng tự lưu nháp trên máy đang dùng.
   - **Lưu và cấp mã khám** → mỗi người một **mã khám** `MKXXXXXX` (chỉ gồm chữ và số, không dấu gạch; ô nhập mã tự bỏ ký tự khác) (hiện trên bảng công ty). Người **trùng** (cùng họ tên + ngày sinh + số điện thoại) trong lần dán hoặc đã có trong danh sách thì bỏ qua và báo lại.
2. **Gửi Zalo nằm ngay trong "Thêm danh sách"**: ô **"Gửi mã khám qua Zalo ngay sau khi lưu"** (mặc định bật) → nút đổi thành **Lưu, cấp mã khám và gửi Zalo**; lưu xong máy chủ gửi tin mời kèm mã khám và nút **Khai báo ngay** (đường dẫn riêng) cho **những người vừa thêm** (người trùng, đã có trong danh sách thì không gửi lại). Bỏ chọn ô này thì chỉ lưu và cấp mã. Cột **Zalo**: Chưa gửi / Đã gửi (giờ) / Lỗi gửi; với người **chưa đăng ký** có thêm nút **Gửi** / **Gửi lại** / **Nhắc lại** để gửi cho riêng người đó (khi gửi lỗi hoặc cần nhắc khai báo). Trang công ty không còn nút "Gửi Zalo" riêng.
3. Bảng công ty hiện **toàn bộ danh sách**: mã khám, họ tên, giới tính, ngày sinh, SĐT, **Đăng ký** (Chưa đăng ký / Đã đăng ký + giờ), **Xác nhận** (chỉ với người đã đăng ký: Chờ xác nhận / gói khám / Đã loại), Zalo. Lọc nhanh: Tất cả / Chưa đăng ký / Đã đăng ký / Chờ xác nhận. Xuất Excel có thêm mã khám, trạng thái đăng ký, gói khám và đường dẫn khai báo (để gửi tay nếu cần).
4. Bước **Xác nhận danh sách và gói khám** giữ nguyên như mục “Công ty xác nhận danh sách và gói khám”.

- **Mã khám** tạo từ họ tên + ngày sinh + số điện thoại bằng HMAC với khóa bí mật (cùng người thì cùng mã; không đoán được từ thông tin cá nhân). **Đường dẫn riêng** dùng một chuỗi ngẫu nhiên 12 ký tự khác (chữ hoa, chữ thường, số, `-_~`), không suy ra được mã khám; bảng công ty chỉ hiện mã, không hiện chuỗi. Nhật ký máy chủ không ghi mã hay chuỗi.
- Mã chỉ dùng cho **đợt khám hiện tại** (`dot_kham` trong `data/cau_hinh.json`); đổi sang đợt mới thì mã cũ hết hiệu lực và danh sách công ty chỉ hiện người của đợt mới.
- Tra mã sai liên tục bị chặn tạm (20 lần/phút mỗi máy). Điện thoại mở đường dẫn riêng qua cổng HTTPS (`--dien-thoai`) không cần mã ghép đôi: mã khám hợp lệ là đủ.
- Lưu ở bảng `danh_sach_kham` (khóa bí mật tạo mã ở bảng `thong_tin`).

**Zalo đang là GIẢ LẬP** (chưa có Zalo OA / ZNS):
- Tin “gửi” được lưu vào bảng `zalo_tin` (nội dung tin mã hóa); xem như trên điện thoại của nhân viên ở trang **`http://127.0.0.1:8000/zalo`** (chỉ mở trên máy chạy server; `?sdt=09…` để mở thẳng một số). Bấm **Khai báo ngay** mở mẫu khai báo đã điền sẵn.
- Số bắt đầu bằng `0900` được giả lập là “chưa dùng Zalo” để thấy trường hợp gửi lỗi.
- Khi có OA thật: thay hàm `gui_zalo()` trong `server.py` bằng lời gọi ZNS (mẫu tin phải được Zalo duyệt, có tính phí; cần căn cứ dùng số điện thoại của nhân viên theo quy định bảo vệ dữ liệu cá nhân). Cấu hình `"zalo": {"che_do": "gia_lap"}` trong `data/cau_hinh.json` (mặc định giả lập).

## Trang quản lý cho công ty khách hàng

Địa chỉ: `http://127.0.0.1:8000/quan-ly`. Dành cho **người quản lý của công ty khách hàng** (đầu trang như trang bệnh viện: logo, bấm tên tài khoản để đăng xuất): **thêm danh sách khám**, **gửi mã khám qua Zalo**, theo dõi ai đã / chưa đăng ký (rộng hết màn hình, chỉ cuộn trong bảng), tìm theo họ tên hoặc mã khám (không cần gõ dấu), lọc theo ngày gửi (bấm vào ô ngày là gõ từ phần "ngày"; Tab sang ô kế tiếp; Esc hoặc Delete xóa ngày để bỏ lọc) và trạng thái, sắp xếp theo cột, xem chi tiết người đã khai, **xác nhận danh sách và gói khám**, **xuất Excel**. Không sửa được thông tin khai báo.

**Tạo tài khoản** (mỗi tài khoản gắn với một công ty và chỉ thấy người của công ty đó). Mã công ty xem trong `data/cau_hinh.json`:

```powershell
python tools/tao_tai_khoan.py tao --cong-ty VINFAST --ten quanly.vinfast               # hỏi mật khẩu
python tools/tao_tai_khoan.py tao --cong-ty VINFAST --ten quanly.vinfast --ngau-nhien   # tự sinh, in ra một lần
python tools/tao_tai_khoan.py ds                                                        # liệt kê
python tools/tao_tai_khoan.py xoa --ten quanly.vinfast
```

Tên đã có thì lệnh `tao` đổi mật khẩu của tài khoản đó. Không cần khởi động lại server.

**Quyền riêng tư và bảo mật**
- Về người đã khai báo, máy chủ chỉ gửi ra trình duyệt: họ tên, giới tính, ngày sinh, **4 số cuối CCCD**, thời gian gửi. Không bao giờ gửi đủ số CCCD, địa chỉ, nghề nghiệp hay thông tin sức khỏe — kể cả trong file Excel (Excel không có cột CCCD). Số điện thoại hiện trên trang công ty là số **công ty tự nhập** trong danh sách khám.
- Mật khẩu lưu dạng băm PBKDF2-SHA256 (200.000 vòng, muối riêng) trong `data/tai_khoan.json` (đã `.gitignore`). Quy định mật khẩu: tối thiểu 10 ký tự, không chứa tên đăng nhập, ít nhất 4 ký tự khác nhau.
- **Giai đoạn thử nghiệm — cho phép mật khẩu rỗng**: `"cho_mat_khau_rong": true` trong `data/cau_hinh.json` (đang bật) bỏ qua quy định mật khẩu và không bắt đổi mật khẩu; mọi tài khoản hiện để mật khẩu rỗng. Đặt `false` để bật lại quy định và cơ chế bắt đổi mật khẩu bên dưới (không cần khởi động lại server). **Phải tắt trước khi cho công ty thật dùng.**
- **Bắt đổi mật khẩu** (khi `cho_mat_khau_rong` là `false`): tài khoản cũ đang dùng mật khẩu không đạt quy định (ví dụ mật khẩu rỗng) vẫn đăng nhập được, nhưng chỉ thấy màn **Đổi mật khẩu**; mọi API khác trả 403 cho đến khi đổi xong. Server in cảnh báo lúc khởi động nếu có tài khoản dùng mật khẩu rỗng. Đổi mật khẩu xong thì các máy khác đang đăng nhập bằng tài khoản đó bị đăng xuất.
- Phiên đăng nhập hết hạn sau **15 phút không thao tác** (đổi bằng biến môi trường `KSK_PHIEN_GIAY`) và **tối đa 12 giờ** kể từ lúc đăng nhập; khi hết hạn trang tự xóa dữ liệu khỏi màn hình. Thao tác thường xuyên (lọc, tìm kiếm...) vẫn giữ phiên. Xóa tài khoản, đổi mật khẩu hoặc đổi công ty bằng `tools/tao_tai_khoan.py` làm phiên đang mở mất hiệu lực ngay.
- Đăng nhập sai 5 lần liên tiếp (cùng máy, cùng tài khoản) thì khóa tạm 60 giây; mỗi lần bị khóa lại, thời gian khóa gấp đôi (tối đa 15 phút). Một máy sai 20 lần với mọi tài khoản, hoặc một tài khoản bị sai 20 lần từ mọi máy, cũng bị khóa như vậy. Thông báo lỗi không cho biết tên đăng nhập có tồn tại hay không. Cookie `HttpOnly` + `SameSite=Strict`; yêu cầu từ trang khác nguồn bị từ chối.
- **Nhật ký đăng nhập** (bảng `nhat_ky`, loại `dang_nhap`): thời gian, IP, tên đăng nhập, kết quả (`dung`, `sai`, `bi_khoa`, `sai_may`, `can_doi_mat_khau`, `doi_mat_khau`, `doi_mat_khau_sai`, `dang_xuat`). Không ghi mật khẩu.
- **HTTP không mã hóa không được mở ra mạng**: `--host 0.0.0.0` bị từ chối (chỉ chạy với `--cho-phep-http-lan`, để thử với dữ liệu giả lập; khi đó mật khẩu truyền không mã hóa). Khi đưa cho công ty thật dùng qua mạng, đặt sau reverse proxy HTTPS (IIS, nginx…) **trên cùng máy** và chạy server với `--sau-proxy`: IP người dùng lấy từ `X-Forwarded-For` (để khóa đăng nhập sai và giới hạn tra mã khám đúng từng máy, và tài khoản bệnh viện không bị coi là "trên máy chạy hệ thống"), cookie đăng nhập có cờ `Secure`, mọi phản hồi có `Strict-Transport-Security`. Proxy phải chuyển tiếp nguyên `Host` (kiểm tra chống gọi chéo trang so `Origin` với `Host`) và đặt IP thật của người dùng ở **cuối** `X-Forwarded-For` (server chỉ tin giá trị cuối cùng).
- Đường dẫn khai báo gửi cho nhân viên dùng địa chỉ trong `data/cau_hinh.json` → `dia_chi_cong_khai` (ví dụ `https://khaibao.benhvien.vn`). Để trống thì dùng địa chỉ đang mở (localhost) và trang cảnh báo rằng chỉ mở được trên máy đó. `ho_tro` (số điện thoại, giờ làm việc) cũng nằm trong file này, hiện là chỗ giữ chỗ như thiết kế.

## Dữ liệu

| File | Nội dung |
| --- | --- |
| `data/cau_hinh.json` | Đợt khám, danh sách công ty, dân tộc, nơi cấp CCCD, 22 câu hỏi, thông tin hỗ trợ, địa chỉ công khai; khách lẻ: tiền tố mã, đối tượng khám, gói khám. Sửa trực tiếp, không cần khởi động lại. |
| `data/ksk.db` | **Cơ sở dữ liệu SQLite** (xem mục "Cơ sở dữ liệu" bên dưới): khai báo, danh sách khám, xác nhận, nhật ký… Các trường nhạy cảm được mã hóa. |
| `data/khoa_du_lieu.bin` | **Khóa mã hóa dữ liệu**, bọc bằng Windows DPAPI. Tự tạo lần chạy đầu. **Mất khóa là mất dữ liệu**: sao lưu bằng `tools/ma_hoa_du_lieu.py xuat-khoa`. |
| `data/tai_khoan.json` | Tài khoản trang quản lý: công ty và bệnh viện (chỉ mã băm mật khẩu). Tạo bằng `tools/tao_tai_khoan.py`. |
| `data/kiosk.json` | Mã ghép cố định của máy kiosk ở máy khác. |
| `data/da_chuyen_sang_csdl/` | Các file JSON/JSONL cũ (trước khi có cơ sở dữ liệu), đã nhập vào `ksk.db`; giữ để đối chiếu, server không đọc nữa. |
| `mapping địa chỉ/du-lieu/tat-ca.csv` | Tỉnh/Phường-xã mới (34 tỉnh, 3.321 xã) cho ô chọn địa chỉ. |

`data/ksk.db` chứa CCCD và tiền sử bệnh (đã mã hóa) nên đã được `.gitignore` (trong thư mục này) bỏ qua, cùng `ksk.db-wal`, `ksk.db-shm` và `da_chuyen_sang_csdl/`. Chỉ máy chạy server mới có file này; hãy sao lưu và bảo vệ theo quy định của đơn vị.

### Cơ sở dữ liệu

SQLite (thư viện `sqlite3` có sẵn trong Python, không cần cài máy chủ CSDL): một file `data/ksk.db`, chế độ WAL, mỗi thao tác ghi là một giao dịch (lỗi giữa chừng thì không ghi gì). Mở xem được bằng DB Browser for SQLite; các trường nhạy cảm chỉ thấy dạng `"mh1:…"`.

| Bảng | Nội dung |
| --- | --- |
| `khai_bao` | Một dòng một bản khai (khóa `ma` = KS-xxxx khách đoàn, KL-xxxx khách lẻ): thời gian gửi, đợt, công ty, họ tên, giới tính, tuổi, mã khám, số lần gửi, lần sửa cuối; khách lẻ: `loai_khach` (`le`; trống = khách đoàn), `doi_tuong`, `goi_kham`, `trang_thai` (`cho_duyet` · `da_duyet` · `tu_choi` · `da_vao_oh` · `loi`), `xu_ly` (JSON: tra PID, duyệt, đã thu tiền, PID, mã lỗi); **mã hóa**: ngày sinh, SĐT, `giay_to`, `bo_sung`, `tien_su_gia_dinh`, `tien_su_ban_than`, `noi_lam_viec_hoc_tap`, `nguoi_giam_ho` (JSON). |
| `danh_sach_kham` | Danh sách khám công ty nhập: họ tên, giới tính, mã khám, chuỗi đường dẫn, mã đăng ký, người thêm, trạng thái Zalo; **mã hóa**: ngày sinh, SĐT. |
| `xac_nhan` | Công ty xác nhận / loại từng mã khai báo, gói khám, ai, lúc nào. |
| `bao_sai` | Khách báo thông tin chưa đúng ở kiosk. |
| `zalo_tin` | Hộp thư Zalo giả lập (SĐT đã che; nội dung tin mã hóa). |
| `nhat_ky` | Nhật ký theo `loai`: `xuat`, `oh` (Tạo danh sách, PID), `sua`, `dang_nhap`, `kiosk`, `xac_nhan`, `le` (khách lẻ: khai báo, tra PID, duyệt, từ chối, ghi PID tay), `doi_chieu` (lễ tân hiện đủ CCCD / SĐT). Không chứa CCCD, tiền sử bệnh; nhật ký khách lẻ không có tên, CCCD, SĐT. |
| `oh_lan` | Mỗi lần bấm **Tạo danh sách** (hoặc mỗi lần RPA nhập một khách lẻ, `loai_khach = le`): mã lượt, ngày đăng ký, ai chạy, giờ bắt đầu / kết thúc, trạng thái, thông báo lỗi. |
| `oh_dong` | Từng người trong lượt: mã khai báo, số dòng, họ tên, công ty, kết quả (`tao`, `cap_nhat`, `khong_doi`, `can_dien`, `loi`, `dung`), PID, mã lỗi / nhóm lỗi; **mã hóa**: giá trị đã điền vào OH, lý do. Đây cũng là **ds lỗi** (các dòng `loi`, `can_dien`). Dòng `lan_id` trống: nhập từ file `ds lỗi` cũ. |
| `oh_thay_doi` | Nhật ký thay đổi của RPA trên OH: lượt, mã khai báo, PID, hành động, giờ, `loai_khach`; **mã hóa**: giá trị trước / sau, dữ liệu mong đợi, trường cần điền tay. |
| `thong_tin` | Số đếm mã KS / mã KL tiếp theo, khóa bí mật tạo mã khám, mã ghép màn hình phụ tại quầy, phiên bản CSDL. |

- **CSDL tạo trước khi có khách lẻ**: lần khởi động đầu tự thêm các cột mới (dữ liệu cũ giữ nguyên, cột mới trống = khách đoàn).
- **Chuyển từ file JSON cũ**: lần đầu chạy, server tự nhập `khai_bao.json`, `danh_sach_kham.json`, `xac_nhan.json`, `bao_sai.json`, `zalo_hop_thu.json` và các `nhat_ky_*.jsonl` **cùng thư mục** với `ksk.db`, rồi chuyển chúng vào `data/da_chuyen_sang_csdl/` (không xóa). Chỉ nhập một lần.
- Vẫn là file riêng: `cau_hinh.json`, `tai_khoan.json`, `kiosk.json`, `chung_chi/`, `khoa_du_lieu.bin`.
- `--db D:\du-lieu\ksk.db` dùng file CSDL khác; `--db <thư mục>\khai_bao.json` (cách cũ) dùng `ksk.db` cùng thư mục đó.
- **Sao lưu**: tắt server rồi chép `ksk.db` (kèm `ksk.db-wal` nếu có), hoặc khi server đang chạy dùng lệnh `.backup` của SQLite. Sao lưu **cả khóa** (`xuat-khoa`) ở nơi khác; thiếu khóa thì bản sao lưu không đọc được.
- **Dùng thật nhiều máy / nhiều người cùng lúc**: chuyển sang PostgreSQL hoặc SQL Server (theo hệ thống IT của bệnh viện). Mọi truy cập dữ liệu nằm trong mục "cơ sở dữ liệu SQLite" của `server.py` (`csdl()`, `doc_db`, `ghi_ban_ghi`, `doc_ds`, `ghi_nhat_ky`…), bảng đã chia sẵn như trên.

### Mã hóa dữ liệu

- **Trường được mã hóa** (AES-256-GCM, trong cơ sở dữ liệu lưu dạng `"mh1:<base64>"`): trong bảng `khai_bao` là `ca_nhan.ngay_sinh`, `ca_nhan.so_dien_thoai`, toàn bộ `giay_to` (CCCD, ngày cấp, nơi cấp, thường trú), `bo_sung` (dân tộc, nghề nghiệp, nơi ở hiện tại), `tien_su_gia_dinh`, `tien_su_ban_than`, khách lẻ: `noi_lam_viec_hoc_tap`, `nguoi_giam_ho`; trong bảng `danh_sach_kham` là `ngay_sinh`, `sdt`; trong bảng `zalo_tin` là cả nội dung tin. Giữ chữ thường để tra cứu, lọc: mã, thời gian, đợt, công ty, họ tên, giới tính, tuổi, mã khám, trạng thái. Mỗi giá trị có nonce riêng và gắn với tên trường (chép sang trường khác hoặc sửa bản mã thì giải mã báo lỗi).
- Server giải mã khi đọc, mã hóa khi ghi; trong bộ nhớ và trên giao diện không đổi gì. Dữ liệu cũ còn chữ thường được **mã hóa ngay lần khởi động đầu** (server in số trường đã mã hóa).
- **Khóa**: `khoa_du_lieu.bin` cạnh file dữ liệu, bọc bằng Windows DPAPI: chỉ đúng tài khoản Windows trên đúng máy mở được, chép thư mục `data/` sang máy khác không đọc được. Hoặc đặt khóa (32 byte, base64) trong biến môi trường `KSK_KHOA_DU_LIEU` khi IT cấp khóa từ kho khóa. Thiếu hoặc sai khóa thì server **dừng**, không tạo khóa mới đè lên dữ liệu cũ.
- **Mất khóa là mất dữ liệu** (cài lại Windows, mất tài khoản Windows). Sao lưu ngay sau lần chạy đầu và cất nơi an toàn, không để trong repo, không gửi qua chat/email:
  ```powershell
  python tools/ma_hoa_du_lieu.py xuat-khoa     # in khóa (base64) để sao lưu
  python tools/ma_hoa_du_lieu.py nhap-khoa     # khôi phục trên máy mới / tài khoản Windows mới
  python tools/ma_hoa_du_lieu.py kiem-tra      # kiểm tra giải mã được toàn bộ dữ liệu
  ```
- **Không chống được** người dùng chính tài khoản Windows chạy server, quản trị viên máy hoặc mã độc (xem [docs/GIAI_PHAP_BAO_MAT_DU_LIEU.md](docs/GIAI_PHAP_BAO_MAT_DU_LIEU.md) mục 6). Nên bật thêm BitLocker cho ổ đĩa và ổ sao lưu.
- **Vẫn là chữ thường**: file Excel xuất cho RPA (`web bung/`), phiếu khám Word đã tạo, dữ liệu trong OH; nên xóa các file trong `web bung/` sau khi đã vào OH và in xong.

Mỗi bản ghi gồm: `ma`, `thoi_gian_gui`, `dot_kham`, `cong_ty`, `ca_nhan` (họ tên IN HOA, giới tính, ngày sinh `YYYY-MM-DD`, tuổi, số điện thoại), `giay_to` (CCCD, ngày cấp, nơi cấp, thường trú), `bo_sung` (dân tộc, nghề nghiệp, nơi ở hiện tại), `tien_su_gia_dinh` (`co`, danh sách `benh` đã tích, `benh_khac`), `tien_su_ban_than` (22 câu kèm nội dung câu hỏi, `co`/`khong`, bệnh khác). Khách lẻ không có `cong_ty`, `dot_kham`; thêm `loai_khach`, `doi_tuong`, `noi_lam_viec_hoc_tap`, `nguoi_giam_ho` (khi dưới 18 tuổi), `goi_kham`, `trang_thai`, `xu_ly`. Bản ghi không có `loai_khach` là khách đoàn.

Server kiểm tra lại toàn bộ dữ liệu (CCCD 12 số, ngày hợp lệ, tỉnh/xã có trong danh mục, đủ 22 câu...; khách lẻ thêm kiểm tra chéo CCCD, đối tượng, gói, người giám hộ) và trả mã lỗi 422 nếu sai.

## Xuất cho RPA bằng dòng lệnh (phương án phụ)

Công cụ `tools/xuat_cho_rpa.py` tạo file cùng định dạng từ cơ sở dữ liệu `data/ksk.db` (chỉ đọc, không đụng OH):

```powershell
python tools/xuat_cho_rpa.py                    # bản khai báo của hôm nay -> web bung\<hôm nay>\
python tools/xuat_cho_rpa.py --ngay 25-11-2026  # ngày khác; --tat-ca: mọi ngày; --out: thư mục khác
```

Sau đó trong RPA bấm **Chọn file…** và chọn file vừa tạo. Công cụ tự chạy bộ kiểm tra của RPA và liệt kê trước dòng nào RPA sẽ từ chối (mã `KS-xxxx` và lý do).

- RPA **bắt buộc có số điện thoại**: app thu ở bước 1 (`ca_nhan.so_dien_thoai`). Các bản khai báo gửi trước khi có ô này không có số nên RPA sẽ từ chối.
- Quốc tịch xuất là `Việt Nam` (đổi bằng `--quoc-tich`); địa chỉ xuất là địa chỉ thường trú; dân tộc, nghề nghiệp, nơi ở hiện tại và tiền sử bệnh chưa được RPA nhập vào OH.

## In phiếu, OH mô phỏng, RPA (bản sao chạy độc lập)

`In_Phieu/`, `OH_Demo/`, `RPA/` là bản sao của `Prototype/In_Phieu`, `Prototype/OH_Demo`, `Prototype/RPA` (bỏ `build/`, `__pycache__`, dữ liệu chạy thử `runtime/`; giữ các file chạy `In_Phieu.exe`, `RPA_OHDemo.exe`, `OHDemo.exe`). Mỗi bản có README riêng. Hai bản (trong `prototype_app/` và `Prototype/`) hoạt động riêng lẻ, sửa bản này không ảnh hưởng bản kia.

- **RPA bản này khác bản gốc:** không tự nạp, không tự chạy; người dùng bấm **Chọn file…** rồi **Chạy RPA** (hoặc dùng nút **Tạo danh sách** trên web, không cần mở RPA). File `DS_app_*` có danh sách lỗi riêng `ds lỗi - <tên file>.xlsx`; việc tự nạp danh sách bung (In_Phieu) bỏ qua các file `DS_app_*`.
- Đóng gói lại RPA sau khi sửa mã: chạy lệnh PyInstaller trong `RPA/README.md` từ thư mục `RPA/` (đã đóng gói lại ngày 26/11/2026).
- RPA và In_Phieu tự tìm thư mục `web bung/` và `mapping địa chỉ/` ngay trong `prototype_app/` (do cùng nằm cạnh nhau), nên không đọc/ghi sang thư mục `Prototype/` ở ngoài.
- `In_Phieu/In_Phieu.spec` đã đổi sang đường dẫn tương đối để build lại exe từ bản sao này.
- Dữ liệu cá nhân phát sinh khi chạy (`web bung/*`, `RPA/runtime/`, `In_Phieu/phieu_in/`...) đã được `.gitignore` của thư mục này bỏ qua.

## Lưu ý

- `--host 0.0.0.0` (HTTP không mã hóa) bị từ chối; `--cho-phep-http-lan` chỉ để thử với dữ liệu giả lập. Thiết bị cùng mạng dùng `--dien-thoai` (HTTPS).
- Không có API công khai đọc danh sách khai báo: phải đăng nhập trang quản lý. Tài khoản công ty chỉ thấy 5 trường nêu trên của công ty mình; tài khoản bệnh viện thấy mọi công ty (CCCD, số điện thoại che trên màn hình, đầy đủ trong file xuất).

## Cấu trúc

```
prototype_app/
├─ Khai báo thông tin khám sức khỏe.html   bản thiết kế gốc (không sửa)
├─ Quản lý đăng ký khám sức khỏe.html      bản thiết kế trang quản lý (không sửa)
├─ server.py                               máy chủ + API khai báo + API quản lý
├─ data/                                   cau_hinh.json, ksk.db (cơ sở dữ liệu SQLite), tai_khoan.json
├─ web/                                    index.html, app.js, styles.css (khai báo)
│                                          quan-ly.html, quan-ly.js, quan-ly-bv.js, quan-ly-le.js (tab khách lẻ), quan-ly.css, qr.js (trang quản lý)
│                                          quay.html, quay.js (mã QR động tại quầy cho khách lẻ)
│                                          barcode.js (mã vạch), quet.html, quet.js (điện thoại quét mã vạch)
│                                          kiosk.html, kiosk.js, kiosk.css (kiosk tự in phiếu)
│                                          user.html, user.js, user.css (mô phỏng quầy tự in), camera.html, camera.js (điện thoại làm camera)
│                                          zalo.html, zalo.js, zalo.css (hộp thư Zalo giả lập)
│                                          logo-vinmec.svg (tự đặt vào), fonts/ (Be Vietnam Pro, giấy phép OFL)
├─ tools/                                  chay_qua_usb.py, tao_tai_khoan.py, xuat_cho_rpa.py, chup_man_hinh.mjs,
│                                          chup_quet_in_phieu.mjs + phieu_ra_anh.py (chụp luồng quét mã, phiếu in),
│                                          rpa_web.py (tiến trình RPA cho nút "Tạo danh sách"), dien_phieu.py (tiền sử bệnh, mã vạch PID lên phiếu),
│                                          ma_hoa_du_lieu.py (mã hóa trường nhạy cảm; sao lưu / khôi phục / kiểm tra khóa),
│                                          xuat_nhat_ky_oh.py (xem / xuất các lượt Tạo danh sách, ds lỗi, báo cáo thay đổi từ CSDL),
│                                          chup_ho_so_day_du.mjs + oh_chup.py (chụp một hồ sơ: khai báo → PID → phiếu),
│                                          chup_video.mjs (chụp toàn bộ luồng để ghép video), dung_video.py (dựng video),
│                                          demo_tu_dong.mjs + demo_cua_so.py + obs_quay.mjs + demo_camera_gia.py (demo tự thao tác, camera giả lập, tự quay bằng OBS),
│                                          mo_kiosk.cmd (mở kiosk toàn màn hình, in không hỏi)
├─ docs/                                   GIAI_PHAP_BAO_MAT_DU_LIEU.md, KHACH_LE.md (khách lẻ: kiểm thử tay, câu hỏi chờ xác nhận)
├─ tests/                                  test_khach_le.py (kiểm tra CCCD, token QR, quy tắc tra PID; python tests/test_khach_le.py)
├─ screen-app/                             ảnh chụp màn hình khai báo (01–08), quét mã và phiếu in (09–15)
├─ In_Phieu/  OH_Demo/  RPA/               bản sao chạy độc lập
├─ mapping địa chỉ/                        bảng đổi địa chỉ sau sáp nhập
└─ web bung/                               nơi RPA/In_Phieu đọc-ghi Excel theo ngày (không đưa lên Git)
```
