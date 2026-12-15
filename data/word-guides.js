(function (root) {
  'use strict';

  const WORD_GUIDES = [
    {
      id: 'word-page-number-from-page',
      app: 'word',
      category: 'Đánh số trang & Mục lục',
      title: 'Đánh số trang từ trang bất kỳ (bỏ trang bìa, kết hợp La Mã & Ả Rập)',
      symptoms: 'Muốn trang bìa không có số trang, phần mở đầu đánh số i, ii, iii và từ Chương 1 đánh lại từ số 1.',
      keywords: ['danh so trang', 'bo trang bia', 'so trang tu trang 2', 'so trang tu trang 3', 'section break', 'link to previous', 'la ma', 'header footer'],
      difficulty: 'Trung bình',
      shortcut: '',
      cause: 'Mặc định toàn bộ file Word thuộc chung 1 Section nên đánh số trang sẽ áp dụng từ trang 1 đến hết. Cần tách Section độc lập và ngắt liên kết giữa các Section.',
      steps: [
        {
          title: 'Tách Section tại điểm muốn đổi kiểu số trang',
          detail: 'Đặt con trỏ chuột ở cuối trang trước trang cần bắt đầu đánh số (ví dụ: cuối trang bìa, hoặc cuối trang trước Chương 1), rồi chèn ngắt Section sang trang mới.',
          menuPath: ['Layout', 'Breaks', 'Next Page']
        },
        {
          title: 'Mở vùng chân trang (Footer) của Section mới',
          detail: 'Nhấp đúp chuột vào lề dưới của trang bắt đầu Section mới. Thanh Header & Footer sẽ hiện ra. Kiểm tra nhãn góc trái phải hiện "Footer - Section 2".'
        },
        {
          title: 'Ngắt liên kết với Section trước (Bước quan trọng nhất)',
          detail: 'Tắt nút Link to Previous (để không còn tô đậm nền). Nếu quên bước này, xóa số trang ở trang bìa sẽ xóa luôn cả file.',
          menuPath: ['Header & Footer', 'Navigation', 'Link to Previous']
        },
        {
          title: 'Định dạng kiểu số và số bắt đầu',
          detail: 'Chọn Format Page Numbers → chọn kiểu số (1, 2, 3 hoặc i, ii, iii) → chọn "Start at:" nhập 1 → bấm OK.',
          menuPath: ['Header & Footer', 'Page Number', 'Format Page Numbers...']
        },
        {
          title: 'Chèn số trang',
          detail: 'Chọn vị trí đặt số trang (thường là Bottom of Page → Plain Number 2 để căn giữa dưới).',
          menuPath: ['Header & Footer', 'Page Number', 'Bottom of Page']
        },
        {
          title: 'Đóng Header & Footer',
          detail: 'Bấm Close Header and Footer hoặc nhấn phím Esc để quay lại soạn thảo.',
          shortcut: 'Esc'
        }
      ],
      tips: [
        'Bật nút ¶ (Show/Hide) trên thẻ Home (Ctrl + Shift + 8) để nhìn rõ vị trí dòng "Section Break (Next Page)".',
        'Trong Word 2013 trở về trước, thẻ Layout có tên là Page Layout.'
      ],
      relatedIds: ['word-auto-toc', 'word-remove-blank-page', 'word-landscape-one-page']
    },
    {
      id: 'word-auto-toc',
      app: 'word',
      category: 'Đánh số trang & Mục lục',
      title: 'Tạo mục lục tự động và cập nhật lại số trang',
      symptoms: 'Muốn tạo mục lục tự nhảy số trang, tự căn dấu chấm thẳng hàng mà không phải gõ thủ công.',
      keywords: ['muc luc tu dong', 'toc', 'table of contents', 'heading', 'cap nhat muc luc', 'update table'],
      difficulty: 'Dễ',
      shortcut: 'Ctrl + Alt + 1',
      cause: 'Word tự động quét các dòng được gán kiểu Heading 1, Heading 2, Heading 3 để gom thành mục lục.',
      steps: [
        {
          title: 'Gán Heading cho các tiêu đề mục',
          detail: 'Bôi đen tiêu đề Chương (cấp 1) → chọn Heading 1. Tiêu đề mục con (1.1, 1.2) → chọn Heading 2. Mục nhỏ hơn (1.1.1) → chọn Heading 3.',
          menuPath: ['Home', 'Styles', 'Heading 1 / 2 / 3'],
          shortcut: 'Ctrl + Alt + 1 / 2 / 3'
        },
        {
          title: 'Chỉnh lại font chữ chuẩn cho Heading (nếu bị đổi màu xanh)',
          detail: 'Chuột phải vào ô Heading 1 trên thanh Styles → chọn Modify... → chỉnh font Times New Roman, màu đen, cỡ chữ mong muốn → OK.'
        },
        {
          title: 'Chèn Mục lục tự động',
          detail: 'Đặt con trỏ chuột tại trang muốn đặt Mục lục → chọn Automatic Table 1 hoặc Automatic Table 2.',
          menuPath: ['References', 'Table of Contents', 'Automatic Table 1']
        },
        {
          title: 'Cập nhật mục lục sau khi sửa nội dung',
          detail: 'Click vào bảng Mục lục → bấm Update Table (hoặc nhấn F9) → chọn "Update page numbers only" (chỉ cập nhật số trang) hoặc "Update entire table" (cập nhật cả tên mục mới).',
          shortcut: 'F9'
        }
      ],
      tips: [
        'Mở khung Navigation Pane (Ctrl + F → tab Headings, hoặc View → tích Navigation Pane) để kiểm tra cây mục lục trước khi xuất.',
        'Nếu cần tùy chỉnh số cấp hiển thị (ví dụ hiện tới cấp 4), chọn References → Table of Contents → Custom Table of Contents → chỉnh Show levels.'
      ],
      relatedIds: ['word-page-number-from-page', 'word-caption-list', 'word-export-pdf']
    },
    {
      id: 'word-remove-blank-page',
      app: 'word',
      category: 'Bố cục & Định dạng',
      title: 'Xóa trang trắng thừa không xóa được ở cuối hoặc giữa văn bản',
      symptoms: 'Có một trang trắng trống ở cuối file hoặc ngay sau bảng biểu, nhấn Backspace mãi không mất.',
      keywords: ['xoa trang trang', 'trang trong', 'blank page', 'trang thua', 'page break', 'sau bang', 'backspace khong xoa duoc'],
      difficulty: 'Dễ',
      shortcut: 'Ctrl + Shift + 8',
      cause: 'Thường do dấu Enter thừa, dấu ngắt trang (Page Break / Section Break), hoặc một bảng nằm sát mép dưới trang nên Word tự tạo thêm 1 đoạn ẩn ở trang kế tiếp.',
      steps: [
        {
          title: 'Bật hiển thị ký tự ẩn để thấy nguyên nhân',
          detail: 'Nhấn biểu tượng ¶ (Show/Hide) trên thẻ Home để hiện toàn bộ dấu Enter (¶), Page Break và Section Break.',
          menuPath: ['Home', 'Paragraph', '¶ (Show/Hide)'],
          shortcut: 'Ctrl + Shift + 8'
        },
        {
          title: 'Trường hợp 1: Do dấu Enter hoặc Page Break thừa',
          detail: 'Bôi đen toàn bộ dấu ¶ hoặc dòng "Page Break" trên trang trắng → nhấn Delete hoặc Backspace.'
        },
        {
          title: 'Trường hợp 2: Trang trắng ngay sau một Bảng (Table) ở cuối file',
          detail: 'Word bắt buộc phải có 1 dấu ¶ sau bảng. Bôi đen dấu ¶ duy nhất trên trang trắng → đổi cỡ chữ (Font Size) xuống 1pt rồi nhấn Enter → trang trắng sẽ tự rút lên.',
          menuPath: ['Home', 'Font', 'Font Size → nhập 1']
        },
        {
          title: 'Trường hợp 3: Do Section Break (Next Page)',
          detail: 'Đặt con trỏ ngay trước dòng "Section Break" → nhấn Delete. Nếu muốn giữ Section nhưng không sang trang, đổi loại Section trong Layout → Page Setup → tab Layout → Section start: Continuous.'
        },
        {
          title: 'Tắt lại ký tự ẩn',
          detail: 'Nhấn lại Ctrl + Shift + 8 để trở về giao diện sạch sẽ.',
          shortcut: 'Ctrl + Shift + 8'
        }
      ],
      tips: [
        'Mẹo nhanh: Nhấn Ctrl + G → gõ \\page → Enter → bấm Close → nhấn Delete để xóa nhanh toàn bộ nội dung trang hiện tại.'
      ],
      relatedIds: ['word-find-replace-empty-lines', 'word-page-number-from-page', 'word-table-overflow']
    },
    {
      id: 'word-justify-stretch',
      app: 'word',
      category: 'Bố cục & Định dạng',
      title: 'Sửa lỗi chữ bị kéo giãn, khoảng trắng thưa khi căn đều (Justify)',
      symptoms: 'Dòng cuối đoạn hoặc dòng trước khi xuống hàng bị kéo giãn khoảng cách giữa các từ rất xấu khi bấm căn đều hai bên.',
      keywords: ['chu bi gian', 'khoang trang lon', 'justify', 'can deu bi thua', 'shift enter', 'xuong dong bi gian chu'],
      difficulty: 'Dễ',
      shortcut: 'Ctrl + H',
      cause: 'Do bạn dùng Shift + Enter (xuống dòng mềm - biểu tượng mũi tên cong ↵) thay vì Enter (¶). Khi căn đều Justify, Word sẽ kéo căng dòng kết thúc bằng Shift + Enter ra sát lề phải.',
      steps: [
        {
          title: 'Kiểm tra dấu xuống dòng mềm',
          detail: 'Nhấn Ctrl + Shift + 8. Nếu thấy cuối dòng có ký hiệu mũi tên cong ↵ thay vì ¶ thì chính xác là lỗi Shift + Enter.',
          shortcut: 'Ctrl + Shift + 8'
        },
        {
          title: 'Cách 1: Thay toàn bộ Shift + Enter thành Enter chuẩn',
          detail: 'Mở hộp thoại Find and Replace (Ctrl + H). Ô Find what nhập ^l (chữ L thường). Ô Replace with nhập ^p → bấm Replace All.',
          shortcut: 'Ctrl + H',
          copyText: '^l'
        },
        {
          title: 'Cách 2: Giữ nguyên Shift + Enter nhưng không cho kéo giãn chữ',
          detail: 'Vào File → Options → Advanced → kéo xuống cuối cùng mục "Layout Options for..." → tích chọn "Don\'t expand character spaces on a line that ends with SHIFT-RETURN" → bấm OK.',
          menuPath: ['File', 'Options', 'Advanced', 'Layout Options']
        }
      ],
      tips: [
        'Nếu chỉ bị giãn 1 dòng duy nhất, đơn giản nhất là đặt con trỏ ở cuối dòng đó, xóa dấu ↵ và bấm Enter bình thường.',
        'Khi copy văn bản từ PDF hay bị dính rất nhiều dấu ^l, dùng Cách 1 (Find ^l → Replace ^p) xử lý sạch cả bài trong 2 giây.'
      ],
      relatedIds: ['word-clear-formatting', 'word-find-replace-empty-lines', 'word-vietnamese-font-error']
    },
    {
      id: 'word-vietnamese-font-error',
      app: 'word',
      category: 'Soạn thảo & Xuất file',
      title: 'Khắc phục lỗi font tiếng Việt, nhảy chữ hoặc mất dấu khi gõ',
      symptoms: 'Mở file thấy chữ loằng ngoằng (VNI/TCVN3), gõ tiếng Việt bị tách chữ hoặc đổi sang font khác (Calibri/Arial) mỗi khi gõ dấu.',
      keywords: ['loi font', 'font tieng viet', 'vni', 'tcvn3', 'unicode', 'unikey', 'chuyen ma', 'nhay font'],
      difficulty: 'Dễ',
      shortcut: 'Ctrl + Shift + F6',
      cause: 'Có 2 nguyên nhân chính: (1) File dùng bảng mã cũ (VNI-Windows hoặc TCVN3/.VnTime) nhưng máy không có font đó; (2) Chọn nhầm bảng mã trong UniKey/EVKey hoặc font chữ không hỗ trợ tiếng Việt Unicode.',
      steps: [
        {
          title: 'Kiểm tra bảng mã bộ gõ (UniKey / EVKey)',
          detail: 'Mở UniKey/EVKey ở khay hệ thống → đảm bảo Bảng mã là "Unicode" và Kiểu gõ là "Telex" (hoặc "VNI" tùy thói quen).'
        },
        {
          title: 'Chuyển mã văn bản bị lỗi chữ loằng ngoằng (từ VNI / TCVN3 sang Unicode)',
          detail: 'Bôi đen đoạn bị lỗi → nhấn Ctrl + C để copy → nhấn Ctrl + Shift + F6 mở công cụ chuyển mã UniKey → chọn Nguồn là TCVN3 (ABC) hoặc VNI Windows, Đích là Unicode → tích "Chuyển mã clipboard" → bấm "Chuyển mã" → quay lại Word nhấn Ctrl + V.',
          shortcut: 'Ctrl + Shift + F6'
        },
        {
          title: 'Đồng bộ lại font Unicode chuẩn cho toàn bài',
          detail: 'Nhấn Ctrl + A chọn toàn bộ văn bản → đổi font sang Times New Roman hoặc Arial (các font hỗ trợ tiếng Việt đầy đủ).',
          menuPath: ['Home', 'Font', 'Times New Roman'],
          shortcut: 'Ctrl + A'
        },
        {
          title: 'Tắt tính năng tự đổi font khi gõ (nếu bị nhảy font)',
          detail: 'Vào File → Options → Proofing → AutoCorrect Options → bỏ tích các mục tự động sửa không cần thiết.',
          menuPath: ['File', 'Options', 'Proofing', 'AutoCorrect Options']
        }
      ],
      tips: [
        'Mẹo nhận biết: Nếu thấy font tên ".VnTime" hoặc ".VnArial" là bảng mã TCVN3; tên "VNI-Times" là bảng mã VNI-Windows.',
        'Luôn ưu tiên lưu font Times New Roman hoặc Arial chuẩn Unicode để mở trên mọi máy tính, điện thoại đều không lỗi.'
      ],
      relatedIds: ['word-clear-formatting', 'word-export-pdf', 'word-spellcheck-red-line']
    },
    {
      id: 'word-image-wrap-text',
      app: 'word',
      category: 'Bảng & Hình ảnh',
      title: 'Cố định hình ảnh không bị nhảy lung tung khi chèn hoặc chỉnh chữ',
      symptoms: 'Chèn ảnh vào Word nhưng không kéo di chuyển được, hoặc gõ thêm chữ ở trên thì ảnh nhảy loạn xạ đè lên văn bản.',
      keywords: ['hinh anh bi nhay', 'co dinh anh', 'wrap text', 'di chuyen anh', 'chen anh', 'inline with text', 'square'],
      difficulty: 'Dễ',
      shortcut: '',
      cause: 'Mặc định ảnh chèn vào có chế độ "In Line with Text" (coi như 1 ký tự nên khó kéo tự do), ngược lại ảnh để chế độ trôi nổi không neo dễ bị xô lệch khi sửa bài.',
      steps: [
        {
          title: 'Chọn hình ảnh và mở tùy chọn bố cục',
          detail: 'Click vào ảnh → bấm biểu tượng cầu vồng nhỏ (Layout Options) xuất hiện ngay góc trên bên phải ảnh, hoặc vào thanh công cụ.',
          menuPath: ['Picture Format', 'Arrange', 'Wrap Text']
        },
        {
          title: 'Chọn chế độ phù hợp mục đích',
          detail: '• Báo cáo/luận văn cần ổn định tuyệt đối: chọn "In Line with Text" rồi căn giữa (Ctrl + E) trên 1 dòng riêng.\n• Cần chữ bao quanh ảnh (báo chí, tờ rơi): chọn "Square" hoặc "Tight".\n• Cần kéo tự do đè chữ/làm nền: chọn "In Front of Text" hoặc "Behind Text".'
        },
        {
          title: 'Cố định ảnh đi cùng đoạn văn hoặc đứng yên trên trang',
          detail: 'Bấm vào ảnh → Picture Format → Position → More Layout Options → tab Position → chọn "Move object with text" (đi theo đoạn văn) hoặc bỏ chọn nếu muốn cố định cứng vị trí trên trang.',
          menuPath: ['Picture Format', 'Arrange', 'Position', 'More Layout Options']
        }
      ],
      tips: [
        'Khi làm luận văn/đồ án, cách chống nhảy ảnh tốt nhất là để ảnh ở chế độ "In Line with Text" và đặt trong 1 đoạn riêng căn giữa, ngay dưới là dòng Caption.'
      ],
      relatedIds: ['word-caption-list', 'word-table-overflow', 'word-export-pdf']
    },
    {
      id: 'word-repeat-table-header',
      app: 'word',
      category: 'Bảng & Hình ảnh',
      title: 'Tự động lặp lại dòng tiêu đề bảng khi bảng sang trang mới',
      symptoms: 'Bảng dữ liệu dài nhiều trang nhưng sang trang 2 trở đi không thấy dòng tiêu đề cột, rất khó đọc.',
      keywords: ['lap lai tieu de bang', 'repeat header rows', 'bang sang trang', 'tieu de bang', 'table header'],
      difficulty: 'Dễ',
      shortcut: '',
      cause: 'Word không tự bật chế độ lặp tiêu đề bảng; người dùng cần đánh dấu dòng (hoặc nhóm dòng) tiêu đề đầu bảng.',
      steps: [
        {
          title: 'Chọn dòng tiêu đề đầu bảng',
          detail: 'Đặt con trỏ vào dòng đầu tiên của bảng (hoặc bôi đen 2–3 dòng đầu nếu tiêu đề gộp nhiều hàng).'
        },
        {
          title: 'Bật Repeat Header Rows',
          detail: 'Vào thẻ Layout (thẻ Layout nằm ở ngoài cùng bên phải thuộc nhóm Table Tools) → bấm nút "Repeat Header Rows".',
          menuPath: ['Table Tools → Layout', 'Data', 'Repeat Header Rows']
        },
        {
          title: 'Kiểm tra kết quả ở trang kế tiếp',
          detail: 'Cuộn xuống trang tiếp theo để xem dòng tiêu đề đã tự động xuất hiện chưa.'
        }
      ],
      tips: [
        'Nếu bấm nút Repeat Header Rows nhưng không thấy tác dụng, hãy kiểm tra xem bảng có đang bị tách thành 2 bảng rời nhau không, hoặc vào Table Properties → tab Table → Text wrapping phải là "None" (không phải Around).'
      ],
      relatedIds: ['word-table-overflow', 'word-remove-blank-page']
    },
    {
      id: 'word-table-overflow',
      app: 'word',
      category: 'Bảng & Hình ảnh',
      title: 'Sửa lỗi bảng bị tràn lề phải hoặc bị cắt ngang dòng khi sang trang',
      symptoms: 'Bảng copy từ Excel hoặc web sang bị tràn ra ngoài lề giấy không thấy cột cuối; hoặc một dòng trong bảng bị xẻ làm đôi giữa 2 trang.',
      keywords: ['bang tran le', 'autofit', 'cat ngang dong bang', 'allow row to break across pages', 'can chinh bang', 'table'],
      difficulty: 'Dễ',
      shortcut: '',
      cause: 'Bảng bị cố định độ rộng cột quá lớn so với khổ giấy A4, và mặc định Word cho phép ngắt ngang 1 hàng khi hết trang.',
      steps: [
        {
          title: 'Chọn toàn bộ bảng',
          detail: 'Di chuột lên góc trên bên trái của bảng và bấm vào biểu tượng dấu cộng 4 mũi tên để chọn cả bảng.'
        },
        {
          title: 'Thu bảng vừa khít chiều ngang trang giấy',
          detail: 'Vào thẻ Layout (của Table Tools) → AutoFit → chọn "AutoFit Window". Toàn bộ bảng sẽ lập tức co lại đúng bằng lề văn bản.',
          menuPath: ['Table Tools → Layout', 'Cell Size', 'AutoFit', 'AutoFit Window']
        },
        {
          title: 'Chống cắt ngang dòng bảng khi sang trang',
          detail: 'Chuột phải vào bảng → chọn Table Properties... → chuyển sang tab Row → BỎ TÍCH ô "Allow row to break across pages" → bấm OK.',
          menuPath: ['Chuột phải bảng', 'Table Properties', 'Tab Row', 'Bỏ tích Allow row to break across pages']
        },
        {
          title: 'Căn giữa bảng',
          detail: 'Trong hộp thoại Table Properties → tab Table → chọn Alignment: Center → OK.'
        }
      ],
      tips: [
        'Với bảng có nhiều cột (6–10 cột), hãy giảm cỡ chữ trong bảng xuống 10pt–11pt hoặc xoay ngang riêng trang chứa bảng đó.'
      ],
      relatedIds: ['word-repeat-table-header', 'word-landscape-one-page', 'word-remove-blank-page']
    },
    {
      id: 'word-landscape-one-page',
      app: 'word',
      category: 'Bố cục & Định dạng',
      title: 'Xoay ngang 1 trang duy nhất trong văn bản đang để dọc',
      symptoms: 'Cần xoay ngang riêng 1 trang để đặt bảng lớn hoặc sơ đồ, các trang trước và sau vẫn giữ khổ dọc.',
      keywords: ['xoay ngang 1 trang', 'landscape', 'portrait', 'xoay giay', 'mot trang ngang', 'orientation'],
      difficulty: 'Dễ',
      shortcut: '',
      cause: 'Nếu chọn Orientation → Landscape thông thường, Word sẽ xoay toàn bộ file. Cần áp dụng xoay ngang riêng cho vùng được chọn (Selected text).',
      steps: [
        {
          title: 'Bôi đen toàn bộ nội dung cần xoay ngang',
          detail: 'Chọn toàn bộ bảng biểu hoặc đoạn văn bản bạn muốn nằm trên trang ngang.'
        },
        {
          title: 'Mở hộp thoại Page Setup',
          detail: 'Vào thẻ Layout → bấm mũi tên mở rộng nhỏ ở góc dưới bên phải nhóm Page Setup.',
          menuPath: ['Layout', 'Page Setup (nút mở rộng ↘)']
        },
        {
          title: 'Chọn hướng ngang cho riêng phần đã bôi đen',
          detail: 'Ở tab Margins → mục Orientation chọn "Landscape" → kéo xuống mục "Apply to:" đổi từ Whole document thành "Selected text" → bấm OK.',
          menuPath: ['Page Setup', 'Margins', 'Landscape + Apply to: Selected text']
        }
      ],
      tips: [
        'Word sẽ tự động chèn 2 Section Break ở trước và sau trang ngang. Nhớ kiểm tra lại số trang ở Header/Footer của trang ngang và trang sau nó.'
      ],
      relatedIds: ['word-table-overflow', 'word-page-number-from-page']
    },
    {
      id: 'word-spellcheck-red-line',
      app: 'word',
      category: 'Soạn thảo & Xuất file',
      title: 'Tắt gạch chân đỏ / xanh kiểm tra chính tả trong Word',
      symptoms: 'Văn bản tiếng Việt hiện đầy đường gạch chân lượn sóng màu đỏ và xanh rất rối mắt.',
      keywords: ['gach chan do', 'gach chan xanh', 'spell check', 'chinh ta', 'tat kiem tra chinh ta', 'proofing'],
      difficulty: 'Dễ',
      shortcut: '',
      cause: 'Word đang bật kiểm tra chính tả tiếng Anh cho đoạn văn bản tiếng Việt.',
      steps: [
        {
          title: 'Mở Word Options',
          detail: 'Vào thẻ File ở góc trên bên trái → chọn Options (ở dưới cùng).',
          menuPath: ['File', 'Options']
        },
        {
          title: 'Tắt kiểm tra chính tả và ngữ pháp khi gõ',
          detail: 'Chọn mục Proofing ở cột trái → kéo xuống phần "When correcting spelling and grammar in Word" → BỎ TÍCH 4 ô: Check spelling as you type, Mark grammar errors as you type, Frequently confused words, Check grammar with spelling.',
          menuPath: ['File', 'Options', 'Proofing']
        },
        {
          title: 'Lưu thay đổi',
          detail: 'Bấm OK. Toàn bộ gạch chân đỏ/xanh sẽ biến mất ngay lập tức.'
        }
      ],
      tips: [
        'Gạch chân đỏ/xanh chỉ hiển thị trên màn hình soạn thảo, khi in ra giấy hoặc xuất PDF sẽ không xuất hiện.'
      ],
      relatedIds: ['word-vietnamese-font-error', 'word-export-pdf']
    },
    {
      id: 'word-remove-horizontal-line',
      app: 'word',
      category: 'Bố cục & Định dạng',
      title: 'Xóa đường kẻ ngang tự xuất hiện không thể bấm Delete để xóa',
      symptoms: 'Gõ vài dấu gạch ngang (---) hoặc gạch dưới (___) rồi nhấn Enter, Word tự biến thành đường kẻ dài hết trang, bấm Backspace không mất.',
      keywords: ['duong ke ngang', 'xoa duong ke', 'horizontal line', 'border', 'gach ngang khong xoa duoc', 'footnote line'],
      difficulty: 'Dễ',
      shortcut: '',
      cause: 'Đường kẻ đó không phải ký tự mà là đường viền dưới (Bottom Border) của đoạn văn bản.',
      steps: [
        {
          title: 'Đặt con trỏ ngay phía trên đường kẻ ngang',
          detail: 'Click chuột vào dòng chữ nằm ngay sát phía trên đường kẻ ngang bị lỗi.'
        },
        {
          title: 'Tắt viền đoạn văn (No Border)',
          detail: 'Vào thẻ Home → trong nhóm Paragraph bấm mũi tên cạnh biểu tượng Borders (ô vuông 4 khung) → chọn "No Border".',
          menuPath: ['Home', 'Paragraph', 'Borders', 'No Border']
        },
        {
          title: 'Ngăn Word tự tạo lại đường kẻ trong tương lai (tùy chọn)',
          detail: 'Vào File → Options → Proofing → AutoCorrect Options → tab "AutoFormat As You Type" → bỏ tích "Border lines" → OK.',
          menuPath: ['File', 'Options', 'Proofing', 'AutoCorrect Options', 'AutoFormat As You Type']
        }
      ],
      tips: [
        'Nếu vừa nhấn Enter mà đường kẻ mới xuất hiện, nhấn ngay Ctrl + Z 1 lần để hoàn tác về ký tự gốc.'
      ],
      relatedIds: ['word-page-border-first-page', 'word-clear-formatting']
    },
    {
      id: 'word-caption-list',
      app: 'word',
      category: 'Đánh số trang & Mục lục',
      title: 'Đánh số tự động Hình ảnh / Bảng biểu và tạo Danh mục Hình ảnh',
      symptoms: 'Muốn chú thích Hình 1.1, Hình 1.2, Bảng 1... tự động cập nhật thứ tự khi chèn thêm hình và tự tạo trang Danh mục hình ảnh.',
      keywords: ['danh muc hinh anh', 'danh muc bang', 'caption', 'insert caption', 'table of figures', 'chu thich hinh'],
      difficulty: 'Trung bình',
      shortcut: '',
      cause: 'Cần dùng tính năng Insert Caption thay vì gõ tay chữ "Hình 1:", sau đó dùng Insert Table of Figures để tổng hợp.',
      steps: [
        {
          title: 'Chèn chú thích tự động (Caption)',
          detail: 'Chuột phải vào hình ảnh (hoặc bảng) → chọn Insert Caption... → bấm "New Label..." để tạo nhãn "Hình" hoặc "Bảng" (nếu chưa có) → nhập nội dung chú thích → OK.',
          menuPath: ['References', 'Captions', 'Insert Caption']
        },
        {
          title: 'Đặt vị trí chú thích chuẩn',
          detail: 'Trong hộp thoại Caption: Hình ảnh thường chọn Position là "Below selected item" (dưới ảnh); Bảng biểu chọn "Above selected item" (trên bảng).'
        },
        {
          title: 'Tạo trang Danh mục Hình ảnh / Bảng biểu',
          detail: 'Đặt con trỏ tại trang Danh mục → vào References → Insert Table of Figures → ở mục Caption label chọn "Hình" (hoặc "Bảng") → bấm OK.',
          menuPath: ['References', 'Captions', 'Insert Table of Figures']
        },
        {
          title: 'Cập nhật lại số thứ tự khi thêm/xóa hình',
          detail: 'Nhấn Ctrl + A chọn toàn văn bản rồi nhấn F9 để Word tự đánh lại toàn bộ số Hình/Bảng và cập nhật Danh mục.',
          shortcut: 'Ctrl + A → F9'
        }
      ],
      tips: [
        'Nếu muốn đánh số theo Chương (ví dụ Hình 1.1, Hình 2.1), bấm nút "Numbering..." trong hộp thoại Caption → tích "Include chapter number".'
      ],
      relatedIds: ['word-auto-toc', 'word-image-wrap-text']
    },
    {
      id: 'word-page-border-first-page',
      app: 'word',
      category: 'Bố cục & Định dạng',
      title: 'Tạo khung viền bìa đẹp chỉ áp dụng cho riêng trang 1',
      symptoms: 'Tạo khung trang bìa nhưng khung viền lại hiện ra ở tất cả các trang nội dung phía sau.',
      keywords: ['khung bia', 'page borders', 'tao bia word', 'vien trang 1', 'first page only', 'khung vien'],
      difficulty: 'Dễ',
      shortcut: '',
      cause: 'Mặc định Page Borders áp dụng cho "Whole document" (toàn bộ tài liệu) thay vì chỉ trang đầu tiên.',
      steps: [
        {
          title: 'Mở hộp thoại Borders and Shading',
          detail: 'Vào thẻ Design (Word 2013–365) → bấm nút Page Borders ở góc phải ngoài cùng.',
          menuPath: ['Design', 'Page Background', 'Page Borders']
        },
        {
          title: 'Chọn kiểu khung viền',
          detail: 'Chọn Setting là "Box", chọn kiểu đường viền ở mục Style (hoặc mẫu hoa văn ở mục Art), chọn màu và độ dày.'
        },
        {
          title: 'Chỉ áp dụng cho trang đầu tiên',
          detail: 'Ở mục "Apply to:" góc dưới bên phải, đổi từ Whole document sang "This section - First page only".'
        },
        {
          title: 'Căn khoảng cách khung bám sát chữ cho cân đối',
          detail: 'Bấm nút "Options..." → ở mục Measure from đổi thành "Text" (hoặc giữ Edge of page và chỉnh lề Top/Bottom/Left/Right là 24pt) → bấm OK hai lần.'
        }
      ],
      tips: [
        'Nếu tài liệu có 2 trang bìa (bìa chính và bìa phụ), hãy tách Section ở cuối trang 2 rồi chọn Apply to: "This section".'
      ],
      relatedIds: ['word-page-number-from-page', 'word-remove-horizontal-line']
    },
    {
      id: 'word-merge-documents',
      app: 'word',
      category: 'Soạn thảo & Xuất file',
      title: 'Gộp nhiều file Word thành 1 file mà không bị lỗi định dạng',
      symptoms: 'Copy-paste từng chương từ nhiều file Word khác nhau vào chung 1 file thì bị nhảy font, hỏng số thứ tự hoặc vỡ bố cục.',
      keywords: ['gop file word', 'merge word', 'noi file word', 'text from file', 'chen file word'],
      difficulty: 'Dễ',
      shortcut: '',
      cause: 'Copy-paste thủ công dễ mang theo style xung đột hoặc mất định dạng bảng/ảnh.',
      steps: [
        {
          title: 'Đặt con trỏ tại vị trí muốn ghép thêm file',
          detail: 'Mở file Word chính (ví dụ Chương 1), di chuyển con trỏ xuống cuối văn bản và chèn ngắt trang (Ctrl + Enter) nếu muốn file mới sang trang riêng.',
          shortcut: 'Ctrl + Enter'
        },
        {
          title: 'Chèn nội dung trực tiếp từ file khác',
          detail: 'Vào thẻ Insert → nhóm Text → bấm mũi tên nhỏ cạnh nút Object → chọn "Text from File...".',
          menuPath: ['Insert', 'Text', 'Object ▾', 'Text from File...']
        },
        {
          title: 'Chọn một hoặc nhiều file cần gộp',
          detail: 'Giữ phím Ctrl để chọn nhiều file theo thứ tự → bấm Insert. Word sẽ tự nối toàn bộ nội dung vào file hiện tại.'
        }
      ],
      tips: [
        'Nên đặt tên file theo thứ tự 01_Chuong1.docx, 02_Chuong2.docx trước khi chọn gộp để Word ghép đúng thứ tự.'
      ],
      relatedIds: ['word-auto-toc', 'word-page-number-from-page', 'word-compare-documents']
    },
    {
      id: 'word-tab-stops-dots',
      app: 'word',
      category: 'Bố cục & Định dạng',
      title: 'Tạo dấu chấm hàng thẳng tắp (.....) cho mẫu đơn, sơ yếu lý lịch',
      symptoms: 'Gõ dấu chấm thủ công bằng phím dấu chấm (........) làm các dòng bị lệch, gõ chữ vào bị đẩy xuống dòng.',
      keywords: ['dau cham', 'tab stops', 'dau cham thang hang', 'mau don', 'gach cham', 'leader'],
      difficulty: 'Trung bình',
      shortcut: 'Tab',
      cause: 'Gõ dấu chấm thủ công không căn được lề phải chính xác; cần dùng Tab Stops có ký tự dẫn (Leader).',
      steps: [
        {
          title: 'Bật thanh thước kẻ (Ruler)',
          detail: 'Vào thẻ View → tích chọn ô "Ruler" để xem chiều rộng trang tính bằng cm.',
          menuPath: ['View', 'Show', 'Ruler']
        },
        {
          title: 'Mở hộp thoại thiết lập Tabs',
          detail: 'Bôi đen các dòng cần tạo dấu chấm → bấm mũi tên mở rộng góc dưới phải nhóm Paragraph (thẻ Home) → bấm nút "Tabs..." ở góc dưới bên trái.',
          menuPath: ['Home', 'Paragraph (↘)', 'Tabs...']
        },
        {
          title: 'Đặt vị trí dừng và kiểu dấu chấm',
          detail: '• Ô Tab stop position: nhập vị trí muốn kết thúc dấu chấm (ví dụ 16 cm).\n• Alignment: chọn Right.\n• Leader: chọn số 2 (......).\n• Bấm Set → bấm OK.'
        },
        {
          title: 'Sử dụng phím Tab để tạo dấu chấm',
          detail: 'Đặt con trỏ sau chữ (ví dụ "Họ và tên:") rồi nhấn phím Tab 1 lần — hàng dấu chấm thẳng tắp sẽ tự động hiện ra.',
          shortcut: 'Tab'
        }
      ],
      tips: [
        'Nếu muốn có 2 cột dấu chấm trên cùng 1 dòng (ví dụ "Họ tên: ...... Ngày sinh: ......"), chỉ cần Set thêm 1 điểm dừng ở giữa (ví dụ 8 cm) trước rồi Set tiếp 16 cm.'
      ],
      relatedIds: ['word-justify-stretch', 'word-clear-formatting']
    },
    {
      id: 'word-clear-formatting',
      app: 'word',
      category: 'Bố cục & Định dạng',
      title: 'Xóa định dạng rác, nền màu xám khi copy chữ từ Web / PDF vào Word',
      symptoms: 'Copy văn bản từ trang web hoặc PDF dán vào Word bị dính màu nền, đường link xanh, cỡ chữ lộn xộn.',
      keywords: ['copy tu web', 'xoa dinh dang', 'paste khong dinh dang', 'keep text only', 'nen xam', 'clear formatting'],
      difficulty: 'Dễ',
      shortcut: 'Ctrl + Shift + V',
      cause: 'Lệnh Ctrl + V mặc định dán kèm toàn bộ mã HTML/CSS từ trang web nguồn.',
      steps: [
        {
          title: 'Cách 1: Dán chỉ lấy chữ sạch (Khuyên dùng)',
          detail: 'Thay vì Ctrl + V, hãy chuột phải → trong mục Paste Options chọn biểu tượng chữ A ("Keep Text Only"). Trên Word 365 mới có thể nhấn nhanh Ctrl + Shift + V.',
          menuPath: ['Chuột phải', 'Paste Options', 'Keep Text Only (Chữ A)'],
          shortcut: 'Ctrl + Shift + V'
        },
        {
          title: 'Cách 2: Dọn sạch định dạng cho đoạn đã lỡ dán',
          detail: 'Bôi đen đoạn bị lỗi → bấm nút "Clear All Formatting" (biểu tượng chữ A có cục tẩy) trên thẻ Home.',
          menuPath: ['Home', 'Font', 'Clear All Formatting'],
          shortcut: 'Ctrl + Space'
        },
        {
          title: 'Xóa nền màu xám cứng đầu (nếu vẫn còn)',
          detail: 'Bôi đen đoạn đó → vào Home → Paragraph → Shading (biểu tượng thùng sơn) → chọn "No Color".',
          menuPath: ['Home', 'Paragraph', 'Shading', 'No Color']
        }
      ],
      tips: [
        'Bạn có thể đặt mặc định dán không định dạng trong File → Options → Advanced → mục Cut, copy, and paste → Pasting from other programs: Keep Text Only.'
      ],
      relatedIds: ['word-justify-stretch', 'word-vietnamese-font-error', 'word-find-replace-empty-lines']
    },
    {
      id: 'word-find-replace-empty-lines',
      app: 'word',
      category: 'Soạn thảo & Xuất file',
      title: 'Xóa hàng loạt dòng trống thừa và khoảng trắng kép bằng Find & Replace',
      symptoms: 'Tài liệu dài hàng chục trang có rất nhiều dòng Enter trống thừa hoặc 2–3 dấu cách liền nhau, xóa tay rất mất thời gian.',
      keywords: ['xoa dong trong', 'khoang trang thua', 'find and replace', 'tim va thay the', '^p^p', 'enter thua'],
      difficulty: 'Dễ',
      shortcut: 'Ctrl + H',
      cause: 'Có thể dùng ký tự đặc biệt ^p (dấu ngắt đoạn) trong hộp thoại Find & Replace để dọn sạch toàn bộ văn bản trong vài giây.',
      steps: [
        {
          title: 'Mở hộp thoại Find and Replace',
          detail: 'Nhấn tổ hợp phím Ctrl + H trên bàn phím.',
          shortcut: 'Ctrl + H'
        },
        {
          title: 'Xóa các dòng Enter trống liên tiếp',
          detail: '• Ô Find what: nhập ^p^p\n• Ô Replace with: nhập ^p\n• Bấm "Replace All" lặp lại cho đến khi Word báo 0 replacements.',
          copyText: '^p^p'
        },
        {
          title: 'Xóa khoảng trắng kép (2 dấu cách liền nhau)',
          detail: '• Ô Find what: gõ 2 dấu cách (Space Space)\n• Ô Replace with: gõ 1 dấu cách (Space)\n• Bấm "Replace All" cho đến khi báo 0 replacements.'
        }
      ],
      tips: [
        'Cẩn thận: ^p^p sẽ gộp cả những dòng trống bạn cố ý để cách giữa các đoạn. Nếu muốn tạo khoảng cách đẹp giữa các đoạn mà không cần Enter trống, hãy chỉnh Paragraph → Spacing After (6pt).'
      ],
      relatedIds: ['word-remove-blank-page', 'word-justify-stretch', 'word-clear-formatting']
    },
    {
      id: 'word-mail-merge',
      app: 'word',
      category: 'Soạn thảo & Xuất file',
      title: 'Trộn thư tự động (Mail Merge) từ danh sách Excel để in giấy mời / chứng nhận',
      symptoms: 'Cần tạo hàng trăm giấy mời, bằng khen, phiếu lương giống nhau chỉ khác Họ tên, Đơn vị, Số tiền lấy từ file Excel.',
      keywords: ['tron thu', 'mail merge', 'giay moi', 'in hang loat', 'excel sang word', 'chung nhan'],
      difficulty: 'Trung bình',
      shortcut: '',
      cause: 'Tính năng Mailings trong Word cho phép kết nối trực tiếp cột dữ liệu Excel vào mẫu Word và xuất hàng loạt.',
      steps: [
        {
          title: 'Chuẩn bị bảng dữ liệu Excel sạch',
          detail: 'Dòng 1 của Excel là tên cột (HoTen, ChucVu, DonVi...), các dòng dưới là dữ liệu. Lưu và đóng file Excel lại.'
        },
        {
          title: 'Kết nối file Excel vào mẫu Word',
          detail: 'Mở file mẫu Word → vào thẻ Mailings → Select Recipients → chọn "Use an Existing List..." → chọn file Excel và Sheet chứa danh sách → bấm OK.',
          menuPath: ['Mailings', 'Start Mail Merge', 'Select Recipients', 'Use an Existing List...']
        },
        {
          title: 'Chèn các trường dữ liệu vào đúng vị trí',
          detail: 'Đặt con trỏ tại chỗ cần điền tên → bấm "Insert Merge Field" → chọn cột tương ứng (ví dụ «HoTen»). Làm tương tự cho các cột khác.',
          menuPath: ['Mailings', 'Write & Insert Fields', 'Insert Merge Field']
        },
        {
          title: 'Xem trước kết quả',
          detail: 'Bấm nút "Preview Results" và bấm mũi tên qua lại để kiểm tra từng người.',
          menuPath: ['Mailings', 'Preview Results']
        },
        {
          title: 'Xuất ra file Word hoàn chỉnh hoặc in ngay',
          detail: 'Bấm "Finish & Merge" → chọn "Edit Individual Documents..." (chọn All → OK) để xuất ra 1 file chứa đủ tất cả các trang, hoặc chọn "Print Documents" để in luôn.',
          menuPath: ['Mailings', 'Finish', 'Finish & Merge']
        }
      ],
      tips: [
        'Nếu cột số tiền từ Excel sang Word bị mất dấu phẩy ngăn cách hàng nghìn, bấm chuột phải vào trường đó → Toggle Field Codes → thêm \\# "#,##0" vào cuối trước dấu } rồi nhấn F9.'
      ],
      relatedIds: ['word-export-pdf', 'excel-number-format-separator']
    },
    {
      id: 'word-compare-documents',
      app: 'word',
      category: 'Soạn thảo & Xuất file',
      title: 'So sánh 2 phiên bản file Word để tìm chính xác chỗ đã sửa',
      symptoms: 'Có 2 file hợp đồng hoặc báo cáo (bản gốc và bản đối tác sửa lại) nhưng không biết họ đã sửa những câu nào.',
      keywords: ['so sanh word', 'compare', 'tim diem khac nhau', 'track changes', 'hop dong', 'phien ban'],
      difficulty: 'Dễ',
      shortcut: '',
      cause: 'Word có sẵn công cụ Compare giúp đối chiếu từng từ bị thêm, xóa, đổi định dạng giữa 2 file.',
      steps: [
        {
          title: 'Mở tính năng Compare',
          detail: 'Vào thẻ Review → bấm nút Compare → chọn "Compare...".',
          menuPath: ['Review', 'Compare', 'Compare...']
        },
        {
          title: 'Chọn file gốc và file đã chỉnh sửa',
          detail: '• Original document: bấm biểu tượng thư mục chọn file bản gốc.\n• Revised document: chọn file bản mới đã chỉnh sửa.\n• Bấm OK.'
        },
        {
          title: 'Đọc kết quả đối chiếu',
          detail: 'Word mở ra cửa sổ hiển thị rõ các đoạn thêm/xóa gạch đỏ ở giữa, khung trái liệt kê chi tiết từng thay đổi, khung phải cho xem song song 2 bản.'
        }
      ],
      tips: [
        'Bạn có thể duyệt nhanh từng thay đổi bằng các nút Next / Accept / Reject trên thẻ Review.'
      ],
      relatedIds: ['word-merge-documents']
    },
    {
      id: 'word-export-pdf',
      app: 'word',
      category: 'Soạn thảo & Xuất file',
      title: 'Xuất Word sang PDF không lỗi font và giữ nguyên mục lục Bookmark',
      symptoms: 'Gửi file Word sang máy khác hay bị nhảy trang, vỡ bố cục; cần xuất PDF nhẹ, sắc nét và có cây mục lục bên trái.',
      keywords: ['xuat pdf', 'save as pdf', 'chuyen word sang pdf', 'bookmark', 'khong nhay trang', 'in an'],
      difficulty: 'Dễ',
      shortcut: 'F12',
      cause: 'Xuất trực tiếp bằng Save As PDF trong Word và bật tùy chọn Create bookmarks using Headings sẽ tạo file PDF chuẩn nhất.',
      steps: [
        {
          title: 'Cập nhật lại toàn bộ Mục lục và số trang trước khi xuất',
          detail: 'Nhấn Ctrl + A rồi nhấn F9 để đảm bảo số trang và Mục lục mới nhất.',
          shortcut: 'Ctrl + A → F9'
        },
        {
          title: 'Mở cửa sổ Save As',
          detail: 'Nhấn phím F12 (hoặc File → Save As) → ở mục "Save as type" chọn "PDF (*.pdf)".',
          menuPath: ['File', 'Save As', 'Save as type: PDF'],
          shortcut: 'F12'
        },
        {
          title: 'Bật giữ cây mục lục (Bookmarks)',
          detail: 'Bấm nút "Options..." ngay dưới mục Save as type → tích chọn "Create bookmarks using: Headings" → bấm OK → bấm Save.'
        }
      ],
      tips: [
        'Nếu file PDF quá nặng để gửi email, chọn mục "Minimum size (publishing online)" trước khi bấm Save.',
        'Luôn gửi file PDF khi nộp bài hoặc mang ra tiệm in để chắc chắn 100% không bị nhảy trang.'
      ],
      relatedIds: ['word-auto-toc', 'word-vietnamese-font-error', 'word-page-number-from-page']
    }
  ];

  root.OfficeHelperData = root.OfficeHelperData || {};
  root.OfficeHelperData.word = WORD_GUIDES;
  if (typeof module !== 'undefined' && module.exports) {
    module.exports = WORD_GUIDES;
  }
})(typeof window !== 'undefined' ? window : globalThis);
