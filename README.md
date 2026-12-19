# CrayonNote Studio 0.3.8

## Bản cập nhật 0.3.8

- Thêm **Mouse Click Sound** cho chuột vật lý toàn hệ thống bằng Windows `WH_MOUSE_LL`.
- Đã nhập 5 bộ âm thanh từ `mouse click sound.zip`: `G pro red`, `logiteen G pro`, `normal`, `rainbow mouse`, `Razer_Deathadder`.
- Dùng chính xác `config.json` của từng pack để ánh xạ âm trái/phải/giữa/nút phụ/bánh xe; clip đã được cắt sẵn thành WAV PCM nên máy người dùng không cần FFmpeg.
- Có công tắc riêng trên thanh công cụ, Tools menu, Settings và menu khay hệ thống.
- Settings có lựa chọn bộ âm thanh chuột và bật/tắt trái, phải, giữa, nút phụ, cuộn bánh xe. Âm lượng dùng chung thanh Volume hiện có.
- Khi Windows tự khởi động CrayonNote bằng `--background`, ứng dụng chỉ hiện icon khay hệ thống. Bấm đúp icon hoặc chọn **Mở CrayonNote** để mở giao diện.
- Đã thêm single-instance IPC: chạy `CrayonNote.exe` khi tiến trình nền đang tồn tại sẽ yêu cầu tiến trình đó mở giao diện, không tạo thêm hook và không phát âm thanh trùng lặp.
- Các cài đặt Mouse Sound được lưu trong `%LOCALAPPDATA%\CrayonNote\settings.json`.

## Cài đặt từ source trên Windows 10/11

```powershell
py -3 -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt
python main.py
```

## Build EXE

Chạy `build.bat`. File đầu ra là `dist\CrayonNote.exe`. Build script đóng gói cả keyboard và mouse sound resources, đồng thời đăng ký tự khởi động bằng đối số `--background`.

## Cách sử dụng

- Bật **Mouse Click Sound** trên thanh công cụ hoặc trong Settings.
- Chọn bộ âm thanh ở Settings → Mouse Sound.
- Có thể bật/tắt riêng chuột trái, phải, giữa, nút phụ và cuộn bánh xe.
- Nhấn X/Alt+F4 để ẩn cửa sổ xuống khay. Chọn **Mở CrayonNote** trong menu chuột phải để mở lại.
- Khi CrayonNote đã chạy nền, mở lại `CrayonNote.exe` sẽ hiện giao diện của tiến trình đang chạy.
- **Thoát hoàn toàn** từ menu chuột phải icon khay hoặc File → Thoát hoàn toàn.

## Quyền riêng tư và giới hạn

Mouse hook chỉ chuyển loại thao tác (`MouseLeft`, `MouseRight`, `MouseMiddle`, `Mouse4/5`, `MouseWheelUp/Down`) sang bộ phát âm thanh; không lưu tọa độ con trỏ hay nội dung clipboard. Sự kiện được chuyển tiếp cho Windows bình thường, không chặn thao tác chuột. Windows `WH_MOUSE_LL` tiêu chuẩn cung cấp hai nút phụ XBUTTON1/XBUTTON2; các nút bổ sung do phần mềm riêng của nhà sản xuất xử lý có thể không được nhận dạng riêng. Một số pack không có file cho bánh xe hoặc nút phụ sẽ dùng clip click gần nhất làm âm dự phòng.

## Kiểm thử

Đã kiểm tra cú pháp Python, cấu trúc dữ liệu của 5 pack, các WAV đã cắt, ánh xạ từng event và cấu trúc ZIP. Cần build và thử hook/âm thanh trên Windows thực tế trước khi phát hành EXE cuối cùng.
