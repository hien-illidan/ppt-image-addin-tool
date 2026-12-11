/* UI text in English and Vietnamese. English is the default.
   In HTML: data-i18n="key" (text), data-i18n-title="key", data-i18n-placeholder="key".
   In JS: I18n.t('key', { n: 3 }) -> fills {n}. */
(function () {
  'use strict';
  const STR = {
    en: {
      'app.connecting': 'Connecting to PowerPoint…',
      'refresh.title': 'Reload the selected slide',
      'lang.title': 'Language',
      'dev.title': 'Test mode outside PowerPoint.',
      'dev.desc': 'Pick a PPTX file to try. "Apply" downloads the edited file.',
      'dev.pick': 'Choose PPTX file',
      'dev.slideOpt': 'Slide {n} ({c} images)',
      'folder.title': 'Images',
      'rule.label': 'Auto-map rule',
      'add.title': 'Add images',
      'clear.title': 'Clear the image list',
      'search.ph': 'Filter: name or codes, e.g. SG26OB00172, SG26OB00182',
      'automap': 'Auto map',
      'automap.title': 'Map images to the empty boxes using the selected rule',
      'drop.empty': 'Drag & drop an image folder here, or click to choose a folder',
      'drop.more': 'Drop another folder to replace the list',
      'mode.fill': 'Fill', 'mode.fill.title': 'Crop the image to fill the box',
      'mode.fit': 'Fit', 'mode.fit.title': 'Show the whole image, may leave empty space',
      'apply': 'Apply to slide',
      'busy.reading': 'Reading slide…', 'busy.applying': 'Replacing images…', 'busy.default': 'Working…',
      'hdr.noSlide': 'No slide selected', 'hdr.noFile': 'No file opened',
      'hdr.slide': 'Slide {n}', 'hdr.sub': '{c} images · {m} mapped', 'hdr.noPics': 'No pictures to replace on this slide',
      'stage.selectSlide': 'Select a slide in PowerPoint.', 'stage.pickFile': 'Choose a PPTX file above to try.',
      'stage.emptyPh': 'Empty picture box',
      'stage.emptyPhNote': 'Orange striped boxes are empty picture placeholders: not supported yet.',
      'slot.drop': 'Drop', 'slot.clear': 'Remove mapped image',
      'toast.pickSlot': 'Select a picture box on the slide first',
      'toast.allMapped': 'All boxes on this slide are already mapped',
      'toast.noImages': 'Add an image folder first',
      'toast.added': 'Added {n} images', 'toast.skipped': ', skipped {n} unreadable files',
      'banner.selectSlide': 'Select a slide in PowerPoint to start.',
      'banner.multiSel': '{c} slides are selected; the tool uses the first one (slide {n}).',
      'banner.readError': 'Could not read the slide: {e}',
      'banner.switched': 'You moved to <b>slide {n}</b>. Images mapped for slide {o} are not applied yet.',
      'btn.applyTo': 'Apply to slide {n}', 'btn.discardOpen': 'Discard, open slide {n}',
      'banner.applied': 'Replaced {c} images on slide {n}.',
      'btn.undo': 'Undo', 'busy.undoing': 'Undoing…',
      'pdf.btn': 'PDF', 'pdf.title': 'Export each selected slide as its own PDF, named after its Veeva number',
      'busy.pdf': 'Exporting PDF…',
      'pdf.onlyOffice': 'PDF export works inside PowerPoint only.',
      'pdf.saved': 'Saved {c} PDF file(s) to folder "{f}": {names}',
      'pdf.replaced': 'These files already existed and were replaced: {names}',
      'pdf.downloaded': 'Downloaded {names}.',
      'pdf.zipped': 'This PowerPoint cannot open a folder picker, so the {c} PDF files were downloaded together as {f}: {names}',
      'pdf.hidden': 'Hidden slides are not in the PDF and were skipped: slide {n}.',
      'pdf.unapplied': 'Images you mapped but have not applied yet are not in the PDF.',
      'pdf.error': 'PDF export failed: {e}',
      'pdf.err.noSel': 'Select one or more slides first (in the slide thumbnails on the left).',
      'pdf.err.allHidden': 'All selected slides are hidden, so they are not in the PDF.',
      'pdf.err.pages': 'The PDF has {p} pages but the deck has {s} slides, so pages cannot be matched to slides.',
      'banner.undone': 'The slide is back as it was before.',
      'banner.undoError': 'Undo failed: {e}',
      'banner.downloaded': 'Replaced {c} images on slide {n} and downloaded <b>{f}</b>.',
      'banner.applyError': 'Apply failed: {e}',
      'banner.fileError': 'Could not read the file: {e}',
      'banner.unsupported': 'PowerPoint on this computer does not support this tool yet (needs a recent Microsoft 365, PowerPointApi 1.8). Update Office: File → Account → Update Options → Update Now.',
      'banner.reloadWarn': 'Reloading the slide discards mapped images that are not applied yet.',
      'btn.reload': 'Reload', 'btn.cancel': 'Cancel',
      'err.noOriginal': 'The original slide was not found (it may have been deleted or moved).',
      'err.insertFail': 'The new slide did not appear. Please check the deck: if a copy of the slide was added, delete it, then try again.',
      'err.deleteFail': 'The original slide could not be removed (someone else may be editing it). Nothing was changed.',
      'err.leftCopy': 'The original slide could not be removed, and the new copy (slide {n}) could not be removed either. Please delete one of the two slides yourself.',
      'rule.noVeeva': 'No Veeva number on this slide ("Veeva number" row of the table). Type the codes in the filter box, e.g. SG26OB00172, SG26OB00182, then press Auto map again.',
      'rule.noImages': 'No image name contains {v}.',
      'rule.mapped': 'Mapped {m}/{t} boxes using {v}.',
      'rule.dummy': 'Picture names ({names}) do not follow the naming needed for auto map. The list is filtered by {v}: please map them yourself.',
      'rule.unmatched': 'No matching image for: {names}.',
      'rule.byShape': 'Mapped by frame shape because the names have no size: {names}. Please double-check.',
    },
    vi: {
      'app.connecting': 'Đang kết nối PowerPoint…',
      'refresh.title': 'Đọc lại slide đang chọn',
      'lang.title': 'Ngôn ngữ',
      'dev.title': 'Chế độ thử ngoài PowerPoint.',
      'dev.desc': 'Chọn một file PPTX để thử. Bấm "Áp dụng" sẽ tải về file đã sửa.',
      'dev.pick': 'Chọn file PPTX',
      'dev.slideOpt': 'Slide {n} ({c} hình)',
      'folder.title': 'Hình ảnh',
      'rule.label': 'Rule tự map',
      'add.title': 'Thêm hình',
      'clear.title': 'Xóa danh sách hình',
      'search.ph': 'Lọc: tên file hoặc mã, vd. SG26OB00172, SG26OB00182',
      'automap': 'Tự map',
      'automap.title': 'Map hình vào các khung còn trống theo rule đang chọn',
      'drop.empty': 'Kéo-thả folder hình vào đây, hoặc bấm để chọn folder',
      'drop.more': 'Kéo-thả folder khác để thay danh sách',
      'mode.fill': 'Fill', 'mode.fill.title': 'Cắt hình cho lấp đầy khung',
      'mode.fit': 'Fit', 'mode.fit.title': 'Hiện trọn hình, có thể có viền trống',
      'apply': 'Áp dụng vào slide',
      'busy.reading': 'Đang đọc slide…', 'busy.applying': 'Đang thay hình…', 'busy.default': 'Đang xử lý…',
      'hdr.noSlide': 'Chưa chọn slide', 'hdr.noFile': 'Chưa mở file',
      'hdr.slide': 'Slide {n}', 'hdr.sub': '{c} hình · đã map {m}', 'hdr.noPics': 'Slide này không có hình để thay',
      'stage.selectSlide': 'Chọn một slide trong PowerPoint.', 'stage.pickFile': 'Chọn file PPTX ở trên để thử.',
      'stage.emptyPh': 'Khung hình trống',
      'stage.emptyPhNote': 'Khung sọc cam là khung hình trống (placeholder chưa có hình): bản này chưa thay được.',
      'slot.drop': 'Thả', 'slot.clear': 'Bỏ hình đã map',
      'toast.pickSlot': 'Chọn một khung hình trên slide trước',
      'toast.allMapped': 'Slide này đã map hết rồi',
      'toast.noImages': 'Thêm folder hình trước đã',
      'toast.added': 'Đã thêm {n} hình', 'toast.skipped': ', bỏ qua {n} file không đọc được',
      'banner.selectSlide': 'Chọn một slide trong PowerPoint để bắt đầu.',
      'banner.multiSel': 'Đang chọn {c} slide, tool dùng slide đầu tiên (slide {n}).',
      'banner.readError': 'Không đọc được slide: {e}',
      'banner.switched': 'Bạn vừa chuyển sang <b>slide {n}</b>. Các hình đã map cho slide {o} chưa được áp dụng.',
      'btn.applyTo': 'Áp dụng cho slide {n}', 'btn.discardOpen': 'Bỏ, mở slide {n}',
      'banner.applied': 'Đã thay {c} hình trên slide {n}.',
      'btn.undo': 'Hoàn tác', 'busy.undoing': 'Đang hoàn tác…',
      'pdf.btn': 'PDF', 'pdf.title': 'Xuất mỗi slide đang chọn thành một file PDF, đặt tên theo số Veeva',
      'busy.pdf': 'Đang xuất PDF…',
      'pdf.onlyOffice': 'Xuất PDF chỉ chạy trong PowerPoint.',
      'pdf.saved': 'Đã lưu {c} file PDF vào folder "{f}": {names}',
      'pdf.replaced': 'Các file này đã có sẵn và được ghi đè: {names}',
      'pdf.downloaded': 'Đã tải về {names}.',
      'pdf.zipped': 'PowerPoint này không mở được hộp chọn folder, nên {c} file PDF được tải về chung trong {f}: {names}',
      'pdf.hidden': 'Slide ẩn không có trong PDF nên đã bỏ qua: slide {n}.',
      'pdf.unapplied': 'Hình đã map nhưng chưa bấm Áp dụng sẽ không có trong PDF.',
      'pdf.error': 'Xuất PDF không thành công: {e}',
      'pdf.err.noSel': 'Bạn chọn một hoặc nhiều slide trước (ở cột hình slide bên trái).',
      'pdf.err.allHidden': 'Các slide đã chọn đều đang ẩn nên không có trong PDF.',
      'pdf.err.pages': 'File PDF có {p} trang nhưng file có {s} slide, nên không khớp được trang với slide.',
      'banner.undone': 'Slide đã trở lại như trước khi thay.',
      'banner.undoError': 'Hoàn tác không thành công: {e}',
      'banner.downloaded': 'Đã thay {c} hình trên slide {n} và tải về <b>{f}</b>.',
      'banner.applyError': 'Áp dụng không thành công: {e}',
      'banner.fileError': 'Không đọc được file: {e}',
      'banner.unsupported': 'PowerPoint trên máy này chưa hỗ trợ tool (cần Microsoft 365 bản mới, PowerPointApi 1.8). Hãy cập nhật Office: File → Account → Update Options → Update Now.',
      'banner.reloadWarn': 'Đọc lại slide sẽ bỏ các hình đã map nhưng chưa áp dụng.',
      'btn.reload': 'Đọc lại', 'btn.cancel': 'Thôi',
      'err.noOriginal': 'Không tìm thấy slide gốc (có thể đã bị xóa hoặc di chuyển).',
      'err.insertFail': 'Slide mới chưa hiện ra. Bạn kiểm tra lại file: nếu có slide bị nhân đôi thì xóa bản thừa rồi thử lại.',
      'err.deleteFail': 'Không xóa được slide gốc (có thể người khác đang sửa slide này). File chưa bị thay đổi.',
      'err.leftCopy': 'Không xóa được slide gốc, và cũng không xóa được bản mới (slide {n}). Bạn xóa giúp một trong hai slide nhé.',
      'rule.noVeeva': 'Slide này không có số Veeva (hàng "Veeva number" trong bảng). Nhập mã vào ô lọc, vd. SG26OB00172, SG26OB00182, rồi bấm Tự map lại.',
      'rule.noImages': 'Không có hình nào có tên chứa {v}.',
      'rule.mapped': 'Đã map {m}/{t} khung theo {v}.',
      'rule.dummy': 'Tên hình ({names}) chưa đúng naming để tự map. Danh sách đã được lọc theo {v}: bạn map tay giúp nhé.',
      'rule.unmatched': 'Không tìm thấy hình phù hợp cho: {names}.',
      'rule.byShape': 'Đã map theo dáng khung vì tên hình không có size: {names}. Bạn kiểm tra lại giúp nhé.',
    },
  };

  const KEY = 'imgtool.lang';
  let lang = 'en';
  try { const saved = localStorage.getItem(KEY); if (saved && STR[saved]) lang = saved; } catch { /* storage blocked */ }

  function t(key, params) {
    let s = (STR[lang] && STR[lang][key]) || STR.en[key] || key;
    if (params) s = s.replace(/\{(\w+)\}/g, (m, k) => (params[k] != null ? params[k] : m));
    return s;
  }
  function apply(root = document) {
    document.documentElement.lang = lang;
    root.querySelectorAll('[data-i18n]').forEach(el => { el.textContent = t(el.dataset.i18n); });
    root.querySelectorAll('[data-i18n-title]').forEach(el => { el.title = t(el.dataset.i18nTitle); });
    root.querySelectorAll('[data-i18n-placeholder]').forEach(el => { el.placeholder = t(el.dataset.i18nPlaceholder); });
  }
  function setLang(l) {
    if (!STR[l]) return;
    lang = l;
    try { localStorage.setItem(KEY, l); } catch { /* storage blocked */ }
    apply();
  }

  window.I18n = { t, apply, setLang, get lang() { return lang; } };
})();
