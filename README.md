# Replace Images: PowerPoint Add-in

Add-in thêm nút **Replace Images** vào tab **Home** của PowerPoint. Bấm nút thì khung bên phải mở ra:

1. Tool tự đọc **slide đang chọn** và hiện các hình trên slide, có đánh số.
2. Bấm **Mở folder** để chọn folder hình.
3. Bấm một khung trên slide (hoặc một dòng trong danh sách), rồi bấm hình muốn thay. Kéo-thả hình vào khung cũng được, hoặc bấm **Tự map**.
4. Chọn **Fill** (cắt cho đầy khung) hoặc **Fit** (hiện trọn hình).
5. Bấm **Áp dụng vào slide**: slide được thay ngay tại chỗ, vị trí và kích thước các khung giữ nguyên.

Khi chuyển sang slide khác, tool tự đọc slide mới. Nếu còn hình đã map mà chưa áp dụng, tool sẽ hỏi trước.

## Yêu cầu

- **Microsoft 365** bản mới (PowerPoint Windows, Mac hoặc bản web). Tool cần PowerPointApi 1.8. Bản cũ hơn sẽ hiện thông báo yêu cầu cập nhật Office.
- **Node.js** 18 trở lên, chỉ cần trên máy chạy server khi đang phát triển.

## Chạy thử trên máy mình (khi đang phát triển)

```powershell
npm install
```
```powershell
npm start
```

- Lần đầu chạy, Windows hỏi cài chứng chỉ cho `localhost`: bấm **Yes**. Chứng chỉ này để PowerPoint mở được trang `https://localhost:3000`.
- PowerPoint tự mở và có sẵn nút **Replace Images** ở tab Home.
- Sửa file trong `src/` rồi bấm ⟳ hoặc mở lại khung bên phải là thấy thay đổi.
- Chạy `npm stop` để gỡ add-in khỏi PowerPoint.

### Thử giao diện mà không cần PowerPoint

```powershell
npm run try
```

Mở `http://localhost:3000/src/taskpane.html` bằng Chrome hoặc Edge. Trang chạy ở chế độ thử: chọn file PPTX, chọn slide, map hình, bấm Áp dụng là tải về file đã sửa. File mẫu để thử nằm trong `test-files/`.

## Cài thủ công bằng Shared Folder (PowerPoint desktop)

1. Share một folder chứa `manifest.xml`, ví dụ `\\TEN-MAY\OfficeAddins`.
2. PowerPoint → **File → Options → Trust Center → Trust Center Settings → Trusted Add-in Catalogs**. Dán đường dẫn vào, bấm **Add catalog**, tick **Show in Menu**, rồi bấm **OK**.
3. Đóng hẳn PowerPoint rồi mở lại.
4. **Home → Add-ins → More Add-ins → SHARED FOLDER**, chọn **Replace Images** rồi bấm **Add**.

Với PowerPoint bản web: **Home → Add-ins → More Add-ins → My Add-ins → Upload My Add-in**, rồi chọn `manifest.xml`.

> Trang HTML vẫn phải mở được ở địa chỉ ghi trong manifest. Khi còn dùng `https://localhost:3000` thì máy đó phải đang chạy `npm run dev-server` (hoặc `npm start`).

## Cho người khác dùng

1. Host 2 folder `src/` và `assets/` lên một trang **https** mà máy user truy cập được, ví dụ server nội bộ, Azure Static Web Apps hoặc GitHub Pages.
2. Trong `manifest.xml`, thay **mọi** chỗ `https://localhost:3000` bằng địa chỉ đó.
3. Gửi `manifest.xml` cho user cài theo cách Shared Folder ở trên, hoặc nhờ IT deploy qua Microsoft 365 admin center (Integrated apps).
4. Sau này sửa tool thì chỉ cần cập nhật file trên host, user không phải cài lại. Chỉ khi đổi `manifest.xml` mới cần cài lại.

Hình và file PPTX chỉ được xử lý trong khung add-in trên máy user, không gửi lên server.

## Cách hoạt động

| Bước | API |
|---|---|
| Lấy slide đang chọn | `presentation.getSelectedSlides()` |
| Xuất slide đó thành file pptx một slide | `slide.exportAsBase64()` |
| Thay hình trong file đó | `src/pptx-core.js`: đổi `r:embed` sang hình mới, tính `a:srcRect` cho Fill/Fit, **không đụng `a:xfrm`** |
| Chèn slide mới ngay sau slide gốc | `presentation.insertSlidesFromBase64(..., { targetSlideId })` |
| Xóa slide gốc, chọn slide mới | `slide.delete()`, `presentation.setSelectedSlides()` |

## Cấu trúc

```
manifest.xml        khai báo add-in và nút trên ribbon
server.js           server https cho localhost (dùng chứng chỉ dev của Office)
src/taskpane.html   giao diện khung bên phải
src/taskpane.js     đọc/ghi slide qua Office.js, xử lý map hình
src/pptx-core.js    đọc/ghi PPTX, thay hình giữ nguyên khung (không cần thư viện)
src/commands.html   file bắt buộc theo manifest
assets/             icon
test-files/         file PPTX và hình mẫu để thử
```

## Giới hạn hiện tại

- **Khung hình trống** (placeholder chưa có hình) chỉ được hiện ra, chưa thay được.
- Hình làm nền của shape (picture fill) chưa được nhận.
- Slide được chèn lại nên **ID của slide đổi**. Link nội bộ trỏ tới slide đó (ví dụ "đi tới slide X") và comment trên slide nên kiểm tra lại.
- Tùy chọn **Khi chèn lại slide** mặc định là "Dùng theme/layout của file đang mở", để không sinh thêm slide master. Nếu thấy slide bị đổi định dạng thì thử chuyển sang "Giữ nguyên định dạng gốc".
