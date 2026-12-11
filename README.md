# Replace Images: PowerPoint Add-in

Add-in thêm nút **Replace Images** vào tab **Home** của PowerPoint. Bấm nút thì khung bên phải mở ra:

1. Tool tự đọc **slide đang chọn** và hiện các hình trên slide, có đánh số.
2. **Kéo-thả folder hình** vào khu vực Hình ảnh, hoặc bấm vào khu vực đó để chọn folder. Nút **＋** để thêm vài hình lẻ.
3. Map hình bằng một trong các cách:
   - Bấm một khung (trên slide hoặc trong danh sách), rồi bấm hình muốn thay.
   - Kéo hình thả vào khung trên slide, hoặc vào ô **Drop/Thả** cạnh tên khung.
   - Chọn rule ở ô **Auto-map rule** rồi bấm **Auto map**.
   - Ô lọc nhận nhiều mã cùng lúc, cách nhau bằng dấu phẩy, chấm phẩy hoặc khoảng trắng (ví dụ `SG26OB00172, SG26OB00182`). Hình khớp **một trong các mã** sẽ hiện ra.
4. Chọn **Fill** (cắt cho đầy khung) hoặc **Fit** (hiện trọn hình).
5. Bấm **Apply to slide**: slide được thay ngay tại chỗ, vị trí và kích thước các khung giữ nguyên.

Khi chuyển sang slide khác, tool tự đọc slide mới. Nếu còn hình đã map mà chưa áp dụng, tool sẽ hỏi trước. Nút **EN/VI** ở góc trên đổi ngôn ngữ (mặc định EN, tool nhớ lựa chọn).

## Rule tự map

Các rule nằm trong `src/rules.js`. Thêm rule mới bằng cách thêm một object vào `window.MapRules`; cách viết có ghi ở đầu file. Rule mới tự hiện trong ô chọn.

**Novo:**
1. Đọc số Veeva ở hàng **"Veeva number (add to content)"** trong bảng trên slide. Một ô có thể chứa nhiều số, ví dụ `SG26OB00166, SG26OB00179`.
   Nếu slide không có hàng này, rule dùng các mã user gõ trong ô lọc.
2. Lọc các hình có tên chứa số Veeva, rồi ghi số đó vào ô lọc.
3. Khung có size trong tên (`..._1x1`, `..._Carousel_9x16_Card2`) được map với hình cùng size. Nếu nhiều hình cùng size thì chọn hình trùng nhiều phần tên nhất (ví dụ `Card2`).
4. Slide chỉ có **1** khung tên mặc định (`Picture 3`...): map hình Veeva có dáng gần khung nhất.
5. Slide có **2 khung trở lên** tên mặc định: map theo **dáng khung** (dọc/ngang/vuông), chỉ khi chọn được rõ ràng, và báo để user kiểm tra lại.
   Khung không chắc chắn thì để user map tay, danh sách đã lọc theo Veeva. Ví dụ:
   - 2 khung giống dáng nhau (2 khung dọc).
   - Có 2 hình cùng size (2 số Veeva đều có bản 9x16).
   - Dáng khung lệch quá xa so với mọi hình (hơn khoảng 35%).

Text giao diện EN/VI nằm trong `src/i18n.js`.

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

## Hai file manifest

| File | Tải tool từ | Dùng khi |
|---|---|---|
| `manifest.prod.xml` | GitHub Pages: `https://hien-illidan.github.io/ppt-image-addin-tool` | **Dùng hằng ngày và gửi cho user.** Không cần chạy npm |
| `manifest.xml` | `https://localhost:3000` | Đang sửa code, chạy bằng `npm start` |

Hai file có Id khác nhau. Nếu cài cả hai thì ribbon sẽ có 2 nút: chạy `npm stop` để gỡ bản localhost khi không sửa code nữa.

## Cài cho user (khuyên dùng): file `install.cmd`

Không cần quyền admin, không cần share folder, không cần npm. Folder `install/` có 3 file: `install.cmd`, `uninstall.cmd`, `manifest.prod.xml`.

1. Nén 3 file đó thành zip rồi gửi user.
2. User giải nén, **đóng PowerPoint**, rồi double-click `install.cmd`.
3. Mở PowerPoint: nút **Replace Images** nằm ở tab Home, nhóm **Img Tool**.

`install.cmd` copy manifest vào `%LOCALAPPDATA%\ImgToolAddin`, đăng ký vào `HKCU\Software\Microsoft\Office\16.0\Wef\Developer` (giống cách `npm start` làm, chỉ cho user hiện tại), rồi xóa cache add-in của Office. Gỡ thì chạy `uninstall.cmd`.

Khi sửa `manifest.prod.xml` thì nhớ copy lại vào `install/` và gửi lại zip.

## Cài bằng Shared Folder (PowerPoint desktop)

Chỉ dùng được khi máy user truy cập được folder share. Laptop công ty thường bị firewall chặn chia sẻ file, nên nên dùng folder share trên server chung, và cấp quyền **Read** cho mọi người (Everyone hoặc Domain Users).

1. Tạo một folder, ví dụ `C:\OfficeAddins`, rồi copy `manifest.prod.xml` vào. Nên chỉ để manifest này trong folder.
2. Chuột phải folder → **Properties → Sharing → Share…** → chọn tài khoản của mình → **Share**. Ghi lại đường dẫn dạng `\\TEN-MAY\OfficeAddins`. Nếu cài cho nhiều người thì dùng một folder share trên server chung.
3. PowerPoint → **File → Options → Trust Center → Trust Center Settings → Trusted Add-in Catalogs**. Dán đường dẫn vào, bấm **Add catalog**, tick **Show in Menu**, rồi bấm **OK**.
4. Đóng hẳn PowerPoint rồi mở lại.
5. **Home → Add-ins → More Add-ins → SHARED FOLDER**, chọn **Replace Images** rồi bấm **Add**.

Với PowerPoint bản web: **Home → Add-ins → More Add-ins → My Add-ins → Upload My Add-in**, rồi chọn `manifest.prod.xml`.

## Cập nhật tool

- **Sửa code** trong `src/` hoặc `assets/`:
  1. Chạy `npm run bump` để tăng số phiên bản (ví dụ 1.1.0 → 1.1.1), hoặc `npm run bump -- 1.2.0` để đặt số cụ thể. Số phiên bản hiện mờ ở góc dưới bên phải khung tool.
  2. `git add .`, `git commit`, `git push`.
  3. Đợi khoảng 10 phút (GitHub Pages có cache), rồi user đóng hẳn PowerPoint và mở lại. Thấy số phiên bản mới là đã cập nhật.
  4. Nếu vẫn là bản cũ: đóng PowerPoint, chạy lệnh bên dưới để xóa cache add-in rồi mở lại (hoặc chạy lại `install.cmd`, file này cũng xóa cache):
     `Remove-Item "$env:LOCALAPPDATA\Microsoft\Office\16.0\Wef\*" -Recurse -Force`
- **Sửa `manifest.prod.xml`** (đổi tên nút, icon, link): user phải gỡ và cài lại add-in. Nếu vẫn hiện bản cũ thì đóng PowerPoint và xóa cache `%LOCALAPPDATA%\Microsoft\Office\16.0\Wef\`.
- Nhờ IT deploy `manifest.prod.xml` qua Microsoft 365 admin center (Integrated apps) thì nút sẽ tự hiện trên máy mọi người.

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
manifest.prod.xml   khai báo add-in, tải tool từ GitHub Pages (dùng hằng ngày)
manifest.xml        bản trỏ tới localhost, dùng với npm start khi sửa code
server.js           server https cho localhost (dùng chứng chỉ dev của Office)
src/taskpane.html   giao diện khung bên phải
src/taskpane.js     đọc/ghi slide qua Office.js, xử lý map hình
src/rules.js        rule tự map (Novo, ...)
src/i18n.js         text giao diện EN/VI
src/pptx-core.js    đọc/ghi PPTX, thay hình giữ nguyên khung (không cần thư viện)
src/commands.html   file bắt buộc theo manifest
scripts/bump-version.js  tăng số phiên bản (npm run bump)
assets/             icon
test-files/         file PPTX và hình mẫu để thử
```

## Giới hạn hiện tại

- **Khung hình trống** (placeholder chưa có hình) chỉ được hiện ra, chưa thay được.
- Hình làm nền của shape (picture fill) chưa được nhận.
- Slide được chèn lại nên **ID của slide đổi**. Link nội bộ trỏ tới slide đó (ví dụ "đi tới slide X") và comment trên slide nên kiểm tra lại.
- Tùy chọn **Khi chèn lại slide** mặc định là "Dùng theme/layout của file đang mở", để không sinh thêm slide master. Nếu thấy slide bị đổi định dạng thì thử chuyển sang "Giữ nguyên định dạng gốc".
