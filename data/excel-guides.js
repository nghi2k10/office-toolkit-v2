(function (root) {
  'use strict';

  const EXCEL_GUIDES = [
    {
      id: 'excel-error-na',
      app: 'excel',
      category: 'Xử lý lỗi công thức',
      title: 'Khắc phục lỗi #N/A trong VLOOKUP, XLOOKUP, MATCH',
      symptoms: 'Dùng hàm VLOOKUP/XLOOKUP dò tìm rõ ràng mắt thường thấy có giá trị nhưng Excel vẫn báo #N/A.',
      keywords: ['#n/a', 'na', 'loi #n/a', 'vlookup khong ra', 'xlookup', 'match', 'do tim loi', 'iferror'],
      difficulty: 'Dễ',
      shortcut: '',
      cause: 'Thường do 4 nguyên nhân: (1) Khác kiểu dữ liệu (1 bên là Số, 1 bên là Text); (2) Dư dấu cách thừa ở đầu/cuối chuỗi; (3) Quên cố định vùng bảng dò ($); (4) Giá trị thực sự không tồn tại trong cột đầu tiên của bảng dò.',
      steps: [
        {
          title: 'Kiểm tra dấu cách thừa (Nguyên nhân phổ biến nhất)',
          detail: 'Dùng hàm TRIM để xóa khoảng trắng thừa trong giá trị tìm kiếm: =VLOOKUP(TRIM(A2), $D$2:$F$100, 2, 0).',
          copyText: '=VLOOKUP(TRIM(A2), $D$2:$F$100, 2, 0)'
        },
        {
          title: 'Kiểm tra lệch kiểu dữ liệu (Số vs Text)',
          detail: 'Nếu 1 cột có tam giác xanh ở góc trái ô (số lưu dạng Text), hãy chọn cột đó → bấm biểu tượng chấm than vàng → "Convert to Number", hoặc nhân giá trị tìm với 1: =VLOOKUP(A2*1, ...).'
        },
        {
          title: 'Cố định vùng bảng dò bằng phím F4',
          detail: 'Bôi đen vùng bảng dò trong công thức (ví dụ D2:F100) rồi nhấn F4 để thành $D$2:$F$100, tránh bị trượt bảng khi kéo công thức xuống.',
          shortcut: 'F4'
        },
        {
          title: 'Đảm bảo kiểu dò là Chính xác (0 / FALSE)',
          detail: 'Tham số cuối của VLOOKUP nên để là 0 (hoặc FALSE) để dò chính xác tuyệt đối.'
        },
        {
          title: 'Bọc hàm IFERROR để hiển thị đẹp khi thực sự không có dữ liệu',
          detail: 'Bọc ngoài công thức để thay #N/A bằng ô trống hoặc chữ "Không tìm thấy".',
          copyText: '=IFERROR(VLOOKUP(A2, $D$2:$F$100, 2, 0), "Không tìm thấy")'
        }
      ],
      tips: [
        'VLOOKUP chỉ dò từ trái sang phải (cột khóa phải là cột đầu tiên của bảng dò). Nếu cần dò ngược từ phải sang trái, hãy dùng XLOOKUP (Excel 2021/365) hoặc INDEX + MATCH.'
      ],
      relatedIds: ['excel-error-common', 'excel-formula-not-calculating']
    },
    {
      id: 'excel-error-common',
      app: 'excel',
      category: 'Xử lý lỗi công thức',
      title: 'Giải mã và sửa nhanh các lỗi #REF!, #VALUE!, #NAME?, #DIV/0!, #SPILL!',
      symptoms: 'Ô công thức hiện mã lỗi lạ bắt đầu bằng dấu # khiến cả bảng báo cáo bị lỗi dây chuyền.',
      keywords: ['#ref!', '#value!', '#name?', '#div/0!', '#spill!', '#num!', 'loi cong thuc', 'sua loi excel'],
      difficulty: 'Dễ',
      shortcut: '',
      cause: 'Mỗi mã lỗi # trong Excel chỉ rõ chính xác loại sai sót của công thức hoặc dữ liệu đầu vào.',
      steps: [
        {
          title: 'Sửa #REF! (Mất tham chiếu)',
          detail: 'Xảy ra khi bạn lỡ xóa hàng/cột hoặc Sheet mà công thức đang trỏ tới. Nhấn Ctrl + Z ngay để khôi phục, hoặc sửa lại địa chỉ ô bị #REF! trong thanh công thức.'
        },
        {
          title: 'Sửa #VALUE! (Sai kiểu dữ liệu)',
          detail: 'Xảy ra khi cộng/trừ/nhân/chia chữ với số (ví dụ =A1+B1 mà B1 chứa chữ hoặc dấu cách). Kiểm tra lại dữ liệu đầu vào hoặc dùng SUM(A1,B1) vì SUM tự bỏ qua chữ.'
        },
        {
          title: 'Sửa #NAME? (Sai tên hàm hoặc thiếu dấu ngoặc kép)',
          detail: 'Kiểm tra chính tả tên hàm (ví dụ gõ nhầm VLOKUP thay vì VLOOKUP), hoặc chữ trong công thức quên đặt trong ngoặc kép (phải viết "Đạt" thay vì Đạt). Cũng xảy ra nếu dùng hàm mới như XLOOKUP trên Excel cũ (2016/2019).'
        },
        {
          title: 'Sửa #DIV/0! (Chia cho 0 hoặc ô trống)',
          detail: 'Mẫu số đang bằng 0 hoặc trống. Dùng IFERROR bọc ngoài công thức chia.',
          copyText: '=IFERROR(A2/B2, 0)'
        },
        {
          title: 'Sửa #SPILL! (Vùng tràn kết quả bị chắn)',
          detail: 'Xảy ra với hàm mảng động (XLOOKUP, FILTER, UNIQUE) khi các ô bên dưới/bên phải có dữ liệu chắn đường. Xóa sạch các ô bị chắn trong khung nét đứt màu xanh.'
        }
      ],
      tips: [
        'Bạn có thể chuyển sang tab "Công thức Excel" ở thanh trên để xem bảng tra cứu mã lỗi nhanh và tự lắp công thức có sẵn IFERROR.'
      ],
      relatedIds: ['excel-error-na', 'excel-formula-not-calculating']
    },
    {
      id: 'excel-hash-and-leading-zero',
      app: 'excel',
      category: 'Hiển thị & Dữ liệu',
      title: 'Sửa lỗi ô hiện #####, số CCCD/SĐT thành 1.23E+11 hoặc mất số 0 đầu',
      symptoms: 'Gõ số điện thoại 0912... bị mất số 0 ở đầu; gõ số CCCD 12 số bị biến thành 1.23457E+11; hoặc ô hiện đầy dấu #####.',
      keywords: ['#####', 'mat so 0', 'so dien thoai', 'cccd', '1.23e+11', 'scientific', 'text', 'dau nhay don'],
      difficulty: 'Dễ',
      shortcut: 'Ctrl + 1',
      cause: 'Excel mặc định coi mọi dãy số là giá trị tính toán nên tự cắt số 0 vô nghĩa ở đầu và rút gọn số dài ≥ 12 chữ số sang dạng khoa học (E+). Dấu ##### nghĩa là cột quá hẹp.',
      steps: [
        {
          title: 'Sửa lỗi ##### (Cột quá hẹp)',
          detail: 'Đưa chuột vào đường ranh giới bên phải tiêu đề cột (ví dụ giữa cột B và C) rồi nhấp đúp chuột để tự giãn vừa khít nội dung.'
        },
        {
          title: 'Cách 1: Định dạng cả cột thành Text TRƯỚC khi nhập (Khuyên dùng)',
          detail: 'Chọn cả cột SĐT/CCCD → nhấn Ctrl + 1 (Format Cells) → tab Number → chọn "Text" → bấm OK. Sau đó nhập số thoải mái không mất số 0 và không bị E+11.',
          menuPath: ['Home', 'Number', 'Đổi General → Text'],
          shortcut: 'Ctrl + 1'
        },
        {
          title: 'Cách 2: Nhập nhanh 1 vài ô bằng dấu nháy đơn (\')',
          detail: 'Gõ dấu nháy đơn trước dãy số, ví dụ \'0912345678 rồi nhấn Enter. Dấu nháy đơn sẽ tự ẩn đi và giữ nguyên số 0.'
        },
        {
          title: 'Khôi phục số 0 đầu cho cả cột SĐT đã lỡ nhập',
          detail: 'Dùng cột phụ với công thức ="0"&A2 (hoặc =TEXT(A2,"0000000000") cho SĐT 10 số), sau đó Copy → Paste Values đè lại cột cũ.',
          copyText: '=TEXT(A2, "0000000000")'
        }
      ],
      tips: [
        'Với số dài trên 15 chữ số (số tài khoản ngân hàng, mã thẻ), BẮT BUỘC phải định dạng Text trước khi nhập, vì Excel sẽ tự biến từ chữ số thứ 16 trở đi thành số 0 và không khôi phục được.'
      ],
      relatedIds: ['excel-date-format-fix', 'excel-paste-values']
    },
    {
      id: 'excel-freeze-panes',
      app: 'excel',
      category: 'Thao tác bảng & Báo cáo',
      title: 'Cố định dòng tiêu đề và cột đầu tiên khi cuộn trang (Freeze Panes)',
      symptoms: 'Bảng có hàng trăm dòng, kéo xuống dưới thì mất luôn dòng tiêu đề nên không biết cột nào là cột nào.',
      keywords: ['co dinh dong', 'co dinh cot', 'freeze panes', 'dong bang', 'giu tieu de khi cuon', 'cuon trang'],
      difficulty: 'Dễ',
      shortcut: '',
      cause: 'Tính năng Freeze Panes giúp neo cứng hàng tiêu đề phía trên và/hoặc cột tên bên trái khi bạn cuộn chuột.',
      steps: [
        {
          title: 'Trường hợp 1: Chỉ cố định đúng dòng 1 (hoặc cột A)',
          detail: 'Vào thẻ View → Freeze Panes → chọn "Freeze Top Row" (cố định dòng 1) hoặc "Freeze First Column" (cố định cột A).',
          menuPath: ['View', 'Window', 'Freeze Panes', 'Freeze Top Row']
        },
        {
          title: 'Trường hợp 2: Cố định nhiều dòng và cột tùy ý (ví dụ dòng 1–3 và cột A–B)',
          detail: 'Click chọn ĐÚNG 1 Ô nằm ngay dưới dòng cuối muốn cố định VÀ ngay bên phải cột cuối muốn cố định (trong ví dụ này là ô C4).'
        },
        {
          title: 'Bật Freeze Panes',
          detail: 'Vào View → Freeze Panes → chọn dòng đầu tiên "Freeze Panes".',
          menuPath: ['View', 'Window', 'Freeze Panes', 'Freeze Panes']
        },
        {
          title: 'Hủy cố định khi không cần nữa',
          detail: 'Vào View → Freeze Panes → chọn "Unfreeze Panes".'
        }
      ],
      tips: [
        'Freeze Panes chỉ có tác dụng khi xem trên màn hình. Nếu muốn lặp lại dòng tiêu đề khi IN RA GIẤY, hãy dùng tính năng Print Titles.'
      ],
      relatedIds: ['excel-print-fit-page', 'excel-filter-subtotal']
    },
    {
      id: 'excel-print-fit-page',
      app: 'excel',
      category: 'In ấn & Hiệu năng',
      title: 'In Excel vừa khít 1 trang ngang (không tràn cột) và lặp lại tiêu đề khi in',
      symptoms: 'Bấm in Excel thì 2–3 cột cuối bị nhảy sang trang riêng rất lãng phí giấy; sang trang 2 không có dòng tiêu đề bảng.',
      keywords: ['in excel', 'in tran trang', 'fit all columns', 'in vua 1 trang', 'print titles', 'lap tieu de khi in', 'ngat trang in'],
      difficulty: 'Dễ',
      shortcut: 'Ctrl + P',
      cause: 'Mặc định Excel in theo tỷ lệ 100% (No Scaling) nên bảng rộng sẽ tự bị cắt cột sang trang khác.',
      steps: [
        {
          title: 'Xoay ngang khổ giấy nếu bảng nhiều cột',
          detail: 'Vào Page Layout → Orientation → chọn "Landscape" (Ngang).',
          menuPath: ['Page Layout', 'Page Setup', 'Orientation', 'Landscape']
        },
        {
          title: 'Ép toàn bộ cột vừa khít chiều ngang 1 trang',
          detail: 'Nhấn Ctrl + P mở Print Preview → kéo xuống mục cuối cùng bên trái (No Scaling) → đổi thành "Fit All Columns on One Page" (vừa tất cả cột trên 1 trang, chiều dọc vẫn tự sang trang bình thường).',
          menuPath: ['File', 'Print', 'Scaling → Fit All Columns on One Page'],
          shortcut: 'Ctrl + P'
        },
        {
          title: 'Lặp lại dòng tiêu đề bảng ở mọi trang in',
          detail: 'Vào thẻ Page Layout → bấm "Print Titles" → click vào ô "Rows to repeat at top:" → quét chọn dòng tiêu đề trên bảng tính (ví dụ $1:$2) → bấm OK.',
          menuPath: ['Page Layout', 'Page Setup', 'Print Titles', 'Rows to repeat at top']
        },
        {
          title: 'Căn chỉnh ranh giới trang trực quan (nếu cần)',
          detail: 'Vào thẻ View → chọn "Page Break Preview" → kéo thả các đường nét đứt màu xanh để quyết định chính xác chỗ ngắt trang.',
          menuPath: ['View', 'Workbook Views', 'Page Break Preview']
        }
      ],
      tips: [
        'Nếu chỉ muốn in 1 bảng nhỏ trong Sheet, hãy bôi đen bảng đó → Page Layout → Print Area → Set Print Area.'
      ],
      relatedIds: ['excel-freeze-panes', 'word-repeat-table-header']
    },
    {
      id: 'excel-split-text',
      app: 'excel',
      category: 'Hiển thị & Dữ liệu',
      title: 'Tách Họ và Tên, hoặc tách 1 cột thành nhiều cột nhanh (Flash Fill / Text to Columns)',
      symptoms: 'Có cột "Nguyễn Văn An" muốn tách riêng cột Họ đệm và cột Tên; hoặc cột địa chỉ ngăn cách bởi dấu phẩy muốn tách ra từng cột.',
      keywords: ['tach ho ten', 'tach cot', 'text to columns', 'flash fill', 'tach chuoi', 'ctrl e'],
      difficulty: 'Dễ',
      shortcut: 'Ctrl + E',
      cause: 'Excel có sẵn 2 công cụ cực nhanh là Flash Fill (học theo mẫu bạn gõ) và Text to Columns (tách theo dấu phân cách).',
      steps: [
        {
          title: 'Cách 1: Dùng Flash Fill (Nhanh nhất để tách Họ và Tên)',
          detail: 'Ở cột trống ngay bên phải cột Họ tên (ví dụ B2), gõ tay mẫu đầu tiên (ví dụ "An") → nhấn Enter → nhấn tổ hợp phím Ctrl + E. Excel tự điền chính xác tên cho cả nghìn dòng còn lại!',
          menuPath: ['Data', 'Data Tools', 'Flash Fill'],
          shortcut: 'Ctrl + E'
        },
        {
          title: 'Cách 2: Dùng Text to Columns (Tách theo dấu phẩy, gạch ngang, khoảng trắng)',
          detail: 'Chọn cột dữ liệu → vào thẻ Data → chọn "Text to Columns" → chọn "Delimited" → Next.',
          menuPath: ['Data', 'Data Tools', 'Text to Columns']
        },
        {
          title: 'Chọn ký tự phân cách',
          detail: 'Tích chọn ký tự ngăn cách (Comma = dấu phẩy, Space = dấu cách, hoặc tích Other rồi gõ dấu - / |) → xem khung Preview bên dưới → bấm Finish.'
        }
      ],
      tips: [
        'Nếu Flash Fill đoán sai 1 dòng, hãy sửa tay dòng mẫu thứ 2 rồi nhấn Ctrl + E lại để Excel học chính xác hơn.',
        'Trước khi dùng Text to Columns, hãy chèn sẵn các cột trống bên phải để dữ liệu tách ra không ghi đè cột kế bên.'
      ],
      relatedIds: ['excel-remove-duplicates', 'excel-hash-and-leading-zero']
    },
    {
      id: 'excel-remove-duplicates',
      app: 'excel',
      category: 'Hiển thị & Dữ liệu',
      title: 'Tìm, tô màu hoặc xóa các dòng dữ liệu trùng lặp',
      symptoms: 'Danh sách khách hàng hoặc mã hàng bị nhập trùng nhiều lần, cần lọc xem dòng nào trùng hoặc xóa giữ lại 1 bản duy nhất.',
      keywords: ['xoa trung lap', 'remove duplicates', 'tim trung lap', 'duplicate values', 'loc trung'],
      difficulty: 'Dễ',
      shortcut: '',
      cause: 'Có thể tô màu trước bằng Conditional Formatting để kiểm tra, rồi mới xóa hẳn bằng Remove Duplicates.',
      steps: [
        {
          title: 'Bước 1 (Khuyên làm): Tô màu để kiểm tra các ô trùng trước',
          detail: 'Bôi đen cột cần kiểm tra → Home → Conditional Formatting → Highlight Cells Rules → Duplicate Values → bấm OK. Mọi ô trùng sẽ được tô đỏ.',
          menuPath: ['Home', 'Styles', 'Conditional Formatting', 'Highlight Cells Rules', 'Duplicate Values']
        },
        {
          title: 'Bước 2: Xóa hẳn dòng trùng lặp',
          detail: 'Click vào bất kỳ ô nào trong bảng → vào thẻ Data → chọn "Remove Duplicates".',
          menuPath: ['Data', 'Data Tools', 'Remove Duplicates']
        },
        {
          title: 'Chọn cột làm tiêu chí so sánh trùng',
          detail: 'Nếu bảng có dòng tiêu đề, tích "My data has headers". Chỉ tích chọn cột xác định trùng (ví dụ cột Mã KH hoặc SĐT) → bấm OK. Excel sẽ giữ lại dòng đầu tiên và xóa các dòng trùng bên dưới.'
        }
      ],
      tips: [
        'Nên copy dữ liệu sang 1 Sheet dự phòng trước khi bấm Remove Duplicates để tránh xóa nhầm dữ liệu cần thiết.',
        'Trên Excel 365/2021, bạn có thể dùng hàm =UNIQUE(A2:A100) để lấy danh sách duy nhất sang cột khác mà không làm mất bảng gốc.'
      ],
      relatedIds: ['excel-conditional-formatting', 'excel-filter-subtotal']
    },
    {
      id: 'excel-filter-subtotal',
      app: 'excel',
      category: 'Thao tác bảng & Báo cáo',
      title: 'Lọc dữ liệu (Filter) và tính tổng CHỈ các dòng đang lọc (SUBTOTAL)',
      symptoms: 'Dùng hàm SUM để tính tổng cuối bảng, nhưng khi lọc Filter theo 1 phòng ban thì số tổng vẫn cộng cả các dòng đang bị ẩn.',
      keywords: ['loc du lieu', 'filter', 'subtotal', 'tinh tong dong loc', 'sum bi sai khi loc', 'ctrl shift l'],
      difficulty: 'Dễ',
      shortcut: 'Ctrl + Shift + L',
      cause: 'Hàm SUM luôn cộng toàn bộ vùng kể cả dòng ẩn do Filter. Cần thay bằng hàm SUBTOTAL(9, ...) hoặc SUBTOTAL(109, ...).',
      steps: [
        {
          title: 'Bật bộ lọc Filter cho bảng',
          detail: 'Click vào dòng tiêu đề bảng → nhấn Ctrl + Shift + L (hoặc thẻ Data → Filter). Các mũi tên lọc sẽ xuất hiện ở từng cột.',
          menuPath: ['Data', 'Sort & Filter', 'Filter'],
          shortcut: 'Ctrl + Shift + L'
        },
        {
          title: 'Dùng hàm SUBTOTAL thay cho SUM',
          detail: 'Tại ô tính tổng, nhập công thức =SUBTOTAL(9, D2:D100) (thay D2:D100 bằng cột tiền/số lượng của bạn).',
          copyText: '=SUBTOTAL(9, D2:D100)'
        },
        {
          title: 'Kiểm tra khi lọc',
          detail: 'Bấm mũi tên lọc ở 1 cột bất kỳ để lọc dữ liệu → ô SUBTOTAL sẽ tự động nhảy đúng tổng các dòng đang hiển thị.'
        }
      ],
      tips: [
        'Mã chức năng hay dùng trong SUBTOTAL: 9 (hoặc 109) = Tính tổng SUM; 1 (101) = Trung bình AVERAGE; 3 (103) = Đếm ô có dữ liệu COUNTA. Dùng đầu 10x (109) nếu muốn bỏ qua cả dòng bạn tự Hide thủ công.'
      ],
      relatedIds: ['excel-pivottable', 'excel-sort-multi']
    },
    {
      id: 'excel-dropdown-list',
      app: 'excel',
      category: 'Thao tác bảng & Báo cáo',
      title: 'Tạo danh sách chọn xổ xuống (Drop-down List) trong ô Excel',
      symptoms: 'Muốn người nhập liệu chỉ được chọn sẵn trong danh sách (ví dụ: Đang xử lý / Hoàn thành / Hủy) để tránh gõ sai chính tả.',
      keywords: ['dropdown', 'drop down', 'danh sach chon', 'data validation', 'list', 'o chon xo xuong'],
      difficulty: 'Dễ',
      shortcut: '',
      cause: 'Tính năng Data Validation (List) giúp tạo mũi tên chọn nhanh và chặn dữ liệu nhập sai quy chuẩn.',
      steps: [
        {
          title: 'Chọn vùng ô muốn gắn danh sách xổ xuống',
          detail: 'Bôi đen các ô cần tạo Drop-down (ví dụ C2:C100).'
        },
        {
          title: 'Mở hộp thoại Data Validation',
          detail: 'Vào thẻ Data → nhóm Data Tools → bấm "Data Validation".',
          menuPath: ['Data', 'Data Tools', 'Data Validation']
        },
        {
          title: 'Thiết lập nguồn danh sách',
          detail: 'Trong tab Settings → mục Allow chọn "List" → mục Source: quét chọn vùng chứa danh sách mẫu (khuyên dùng, ví dụ =$G$2:$G$5) HOẶC gõ trực tiếp cách nhau bằng dấu phẩy (ví dụ: Đang xử lý, Hoàn thành, Hủy) → bấm OK.'
        }
      ],
      tips: [
        'Để khi thêm mục mới vào danh sách mẫu mà Drop-down tự cập nhật, hãy biến danh sách mẫu thành Table (Ctrl + T).'
      ],
      relatedIds: ['excel-conditional-formatting', 'excel-protect-sheet']
    },
    {
      id: 'excel-date-format-fix',
      app: 'excel',
      category: 'Hiển thị & Dữ liệu',
      title: 'Sửa lỗi định dạng ngày tháng (dd/mm/yyyy bị đảo thành mm/dd/yyyy)',
      symptoms: 'Gõ ngày 20/05/2026 bị căn lề trái (thành chữ không tính toán được), còn 05/06/2026 lại bị hiểu nhầm là ngày 6 tháng 5.',
      keywords: ['loi ngay thang', 'dd/mm/yyyy', 'mm/dd/yyyy', 'date format', 'khong tinh duoc ngay', 'ngay thang bi nguoc'],
      difficulty: 'Trung bình',
      shortcut: 'Ctrl + 1',
      cause: 'Hệ điều hành Windows đang đặt định dạng ngày kiểu Mỹ (MM/DD/YYYY), trong khi người dùng gõ theo kiểu Việt Nam (DD/MM/YYYY).',
      steps: [
        {
          title: 'Cách 1: Chuyển nhanh cả cột ngày bị lỗi dạng Text về Ngày chuẩn',
          detail: 'Chọn cột ngày bị lỗi → Data → Text to Columns → chọn Delimited → Next → Next (bỏ tích hết) → ở bước 3 mục Column data format chọn "Date" → đổi kế bên thành "DMY" → bấm Finish.',
          menuPath: ['Data', 'Text to Columns', 'Bước 3: Date (DMY)']
        },
        {
          title: 'Định dạng hiển thị dd/mm/yyyy đẹp mắt',
          detail: 'Chọn cột ngày → nhấn Ctrl + 1 → tab Number → chọn Custom → gõ dd/mm/yyyy vào ô Type → OK.',
          shortcut: 'Ctrl + 1',
          copyText: 'dd/mm/yyyy'
        },
        {
          title: 'Cách 2: Chỉnh chuẩn Windows để lần sau gõ dd/mm/yyyy luôn đúng',
          detail: 'Mở Control Panel trên Windows → Clock and Region → Change date, time, or number formats → đổi Short date thành dd/MM/yyyy → Apply → OK.'
        }
      ],
      tips: [
        'Mẹo kiểm tra nhanh: Ngày tháng hợp lệ trong Excel mặc định luôn căn LỀ PHẢI (như số). Nếu ngày nằm bên trái (khi không bấm căn lề) nghĩa là Excel đang hiểu đó là chữ (Text).'
      ],
      relatedIds: ['excel-hash-and-leading-zero', 'excel-number-format-separator']
    },
    {
      id: 'excel-formula-not-calculating',
      app: 'excel',
      category: 'Xử lý lỗi công thức',
      title: 'Sửa lỗi công thức không tự nhảy kết quả hoặc chỉ hiện chữ =SUM(...)',
      symptoms: 'Sửa số liệu đầu vào nhưng ô tổng không đổi kết quả; hoặc gõ xong công thức bấm Enter nó hiện nguyên dòng chữ =VLOOKUP(...) chứ không tính.',
      keywords: ['cong thuc khong nhay', 'khong tu tinh', 'hien cong thuc', 'manual calculation', 'show formulas', 'text'],
      difficulty: 'Dễ',
      shortcut: 'Ctrl + `',
      cause: 'Có 3 nguyên nhân phổ biến: (1) Excel đang bật chế độ tính thủ công (Manual); (2) Đang bật chế độ Show Formulas; (3) Ô đó đang bị định dạng là Text.',
      steps: [
        {
          title: 'Kiểm tra 1: Đổi chế độ tính sang Tự động (Automatic)',
          detail: 'Vào thẻ Formulas → Calculation Options → chọn "Automatic" (nếu đang ở Manual thì bấm F9 mới tính).',
          menuPath: ['Formulas', 'Calculation', 'Calculation Options', 'Automatic']
        },
        {
          title: 'Kiểm tra 2: Tắt chế độ Show Formulas',
          detail: 'Nếu TẤT CẢ các ô công thức đều hiện chữ =..., bạn đã lỡ bấm tắt chế độ hiển thị kết quả. Nhấn tổ hợp phím Ctrl + ` (phím dấu huyền dưới Esc) hoặc tắt nút Show Formulas.',
          menuPath: ['Formulas', 'Formula Auditing', 'Show Formulas'],
          shortcut: 'Ctrl + `'
        },
        {
          title: 'Kiểm tra 3: Ô công thức bị định dạng Text',
          detail: 'Chọn ô bị lỗi → thẻ Home → đổi ô định dạng từ Text sang "General" → nhấn F2 rồi nhấn Enter để Excel tính lại.',
          menuPath: ['Home', 'Number', 'General'],
          shortcut: 'F2 → Enter'
        }
      ],
      tips: [
        'Nếu có hàng trăm ô công thức bị dính Text, sau khi đổi cả cột sang General, hãy nhấn Ctrl + H → Find: = → Replace with: = → Replace All để ép Excel tính lại toàn bộ cùng lúc!'
      ],
      relatedIds: ['excel-error-common', 'excel-error-na']
    },
    {
      id: 'excel-pivottable',
      app: 'excel',
      category: 'Thao tác bảng & Báo cáo',
      title: 'Tạo PivotTable tổng hợp báo cáo nhanh theo nhóm trong 1 phút',
      symptoms: 'Có bảng dữ liệu hàng nghìn dòng (bán hàng, chi phí, nhân sự) muốn tổng hợp nhanh doanh thu theo tháng, theo nhân viên mà không cần viết nhiều công thức SUMIFS.',
      keywords: ['pivottable', 'pivot table', 'tong hop bao cao', 'bao cao nhanh', 'thong ke theo nhom'],
      difficulty: 'Trung bình',
      shortcut: '',
      cause: 'PivotTable giúp kéo-thả để nhóm, tính tổng, đếm và so sánh dữ liệu tự động chỉ trong vài cú click.',
      steps: [
        {
          title: 'Đảm bảo bảng dữ liệu chuẩn',
          detail: 'Mỗi cột đều có tên tiêu đề ở dòng đầu tiên, không có ô gộp (Merge Cells) và không có cột/dòng trống cắt ngang bảng.'
        },
        {
          title: 'Chèn PivotTable',
          detail: 'Click vào 1 ô bất kỳ trong bảng → vào thẻ Insert → bấm "PivotTable" → chọn New Worksheet → bấm OK.',
          menuPath: ['Insert', 'Tables', 'PivotTable']
        },
        {
          title: 'Kéo thả các trường vào 4 khung bên phải',
          detail: '• Rows: kéo tên nhóm muốn xem theo dòng (ví dụ: Tên nhân viên, Sản phẩm).\n• Columns: kéo nhóm muốn chia cột (ví dụ: Tháng/Quý).\n• Values: kéo cột số cần tính tổng (ví dụ: Doanh thu).\n• Filters: kéo tiêu chí muốn lọc tổng thể (ví dụ: Khu vực).'
        },
        {
          title: 'Cập nhật khi dữ liệu gốc thay đổi',
          detail: 'Chuột phải vào bảng PivotTable → chọn "Refresh" để cập nhật số liệu mới nhất.'
        }
      ],
      tips: [
        'Nếu PivotTable hiển thị Count of DoanhThu thay vì Sum, click vào nó ở khung Values → Value Field Settings → chọn Sum → OK.'
      ],
      relatedIds: ['excel-filter-subtotal', 'excel-sort-multi']
    },
    {
      id: 'excel-conditional-formatting',
      app: 'excel',
      category: 'Thao tác bảng & Báo cáo',
      title: 'Tô màu tự động theo điều kiện (ví dụ: Quá hạn, Doanh số < KPI, Giá trị âm)',
      symptoms: 'Muốn các ô có chữ "Quá hạn" hoặc số âm tự động tô màu đỏ để dễ nhìn mà không phải tô tay.',
      keywords: ['to mau tu dong', 'conditional formatting', 'dinh dang co dieu kien', 'to mau theo dieu kien', 'highlight'],
      difficulty: 'Dễ',
      shortcut: '',
      cause: 'Tính năng Conditional Formatting tự động đổi màu nền/chữ mỗi khi giá trị trong ô thỏa mãn điều kiện.',
      steps: [
        {
          title: 'Bôi đen vùng dữ liệu cần tô màu tự động',
          detail: 'Chọn cột hoặc vùng số liệu bạn muốn áp dụng quy tắc.'
        },
        {
          title: 'Chọn loại điều kiện',
          detail: 'Vào thẻ Home → Conditional Formatting → Highlight Cells Rules → chọn điều kiện (Greater Than = lớn hơn, Less Than = nhỏ hơn, Text that Contains = chứa chữ...).',
          menuPath: ['Home', 'Styles', 'Conditional Formatting', 'Highlight Cells Rules']
        },
        {
          title: 'Nhập ngưỡng và chọn màu',
          detail: 'Nhập giá trị điều kiện (ví dụ 0 hoặc chữ "Quá hạn") → chọn màu hiển thị bên phải (Light Red Fill with Dark Red Text...) → bấm OK.'
        },
        {
          title: 'Xóa hoặc chỉnh sửa quy tắc đã tạo',
          detail: 'Vào Home → Conditional Formatting → Manage Rules... để sửa hoặc xóa quy tắc cũ.'
        }
      ],
      tips: [
        'Muốn tô màu CẢ HÀNG dựa theo 1 cột (ví dụ cột C = "Xong"): bôi đen cả bảng từ hàng 2 → Conditional Formatting → New Rule → Use a formula → nhập =$C2="Xong" → chọn màu Format → OK.'
      ],
      relatedIds: ['excel-remove-duplicates', 'excel-dropdown-list']
    },
    {
      id: 'excel-protect-sheet',
      app: 'excel',
      category: 'Thao tác bảng & Báo cáo',
      title: 'Khóa riêng các ô chứa công thức, vẫn cho phép người khác nhập liệu ô khác',
      symptoms: 'Gửi file báo cáo mẫu cho đồng nghiệp điền số liệu nhưng họ hay xóa nhầm công thức tính tổng.',
      keywords: ['khoa cong thuc', 'protect sheet', 'khoa o excel', 'bao ve cong thuc', 'chi cho nhap lieu'],
      difficulty: 'Trung bình',
      shortcut: 'Ctrl + 1',
      cause: 'Mặc định MỌI ô trong Excel đều mang thuộc tính Locked. Để chỉ khóa ô công thức, ta mở khóa các ô nhập liệu trước rồi mới bật Protect Sheet.',
      steps: [
        {
          title: 'Mở khóa riêng vùng ô cho phép người khác nhập liệu',
          detail: 'Bôi đen các ô người dùng ĐƯỢC PHÉP gõ dữ liệu → nhấn Ctrl + 1 → chọn tab "Protection" → BỎ TÍCH ô "Locked" → bấm OK.',
          menuPath: ['Ctrl + 1', 'Tab Protection', 'Bỏ tích Locked'],
          shortcut: 'Ctrl + 1'
        },
        {
          title: 'Bật bảo vệ Sheet để khóa tất cả các ô còn lại (chứa công thức)',
          detail: 'Vào thẻ Review → bấm "Protect Sheet" → nhập mật khẩu (hoặc để trống nếu chỉ chống sửa nhầm) → giữ tích 2 ô đầu (Select locked/unlocked cells) → bấm OK.',
          menuPath: ['Review', 'Protect', 'Protect Sheet']
        },
        {
          title: 'Mở khóa lại khi bạn cần chỉnh sửa công thức',
          detail: 'Vào thẻ Review → bấm "Unprotect Sheet" → nhập mật khẩu (nếu có).'
        }
      ],
      tips: [
        'Mẹo chọn nhanh toàn bộ ô công thức: nhấn F5 → Special... → chọn Formulas → OK.'
      ],
      relatedIds: ['excel-dropdown-list', 'excel-paste-values']
    },
    {
      id: 'excel-paste-values',
      app: 'excel',
      category: 'Thao tác bảng & Báo cáo',
      title: 'Copy kết quả từ công thức dán sang nơi khác mà không bị lỗi #REF! (Paste Values)',
      symptoms: 'Copy cột tổng có công thức sang Sheet mới hoặc file khác thì bị biến thành #REF!, #N/A hoặc số 0.',
      keywords: ['paste values', 'dan gia tri', 'copy khong lay cong thuc', 'chi lay gia tri', 'ctrl alt v'],
      difficulty: 'Dễ',
      shortcut: 'Ctrl + Alt + V',
      cause: 'Ctrl + V mặc định dán nguyên công thức khiến tham chiếu ô bị lệch sang vị trí mới. Cần dùng Paste Values để chỉ dán giá trị kết quả.',
      steps: [
        {
          title: 'Sao chép vùng dữ liệu gốc',
          detail: 'Bôi đen vùng chứa công thức cần lấy kết quả → nhấn Ctrl + C.',
          shortcut: 'Ctrl + C'
        },
        {
          title: 'Dán chỉ lấy giá trị (Values)',
          detail: 'Click vào ô đích → chuột phải → trong Paste Options chọn biểu tượng có số "123" (Values). Hoặc nhấn Ctrl + Alt + V → bấm V → Enter.',
          menuPath: ['Chuột phải', 'Paste Options', 'Values (123)'],
          shortcut: 'Ctrl + Alt + V → V → Enter'
        }
      ],
      tips: [
        'Trên Excel 365 mới, bạn có thể nhấn thẳng Ctrl + Shift + V để Paste Values trong 1 giây!',
        'Nếu muốn giữ luôn cả định dạng màu sắc/số tiền, chọn Paste Special → Values and Number Formatting.'
      ],
      relatedIds: ['excel-transpose', 'excel-error-common']
    },
    {
      id: 'excel-transpose',
      app: 'excel',
      category: 'Thao tác bảng & Báo cáo',
      title: 'Chuyển đổi bảng dọc thành bảng ngang và ngược lại (Transpose)',
      symptoms: 'Lỡ nhập danh sách các tháng theo hàng dọc, nay muốn xoay sang hàng ngang (hoặc ngược lại) mà không phải gõ lại.',
      keywords: ['chuyen doc thanh ngang', 'transpose', 'xoay bang', 'hang thanh cot', 'cot thanh hang'],
      difficulty: 'Dễ',
      shortcut: 'Ctrl + Alt + V',
      cause: 'Tính năng Paste Special → Transpose của Excel cho phép hoán đổi hàng và cột ngay lập tức.',
      steps: [
        {
          title: 'Copy toàn bộ bảng cần xoay',
          detail: 'Bôi đen bảng dữ liệu → nhấn Ctrl + C.',
          shortcut: 'Ctrl + C'
        },
        {
          title: 'Dán xoay chiều bằng Transpose',
          detail: 'Click vào 1 ô trống mới → chuột phải → Paste Special... → tích vào ô "Transpose" ở góc dưới phải → bấm OK.',
          menuPath: ['Chuột phải', 'Paste Special...', 'Tích Transpose'],
          shortcut: 'Ctrl + Alt + V → E → Enter'
        }
      ],
      tips: [
        'Nếu muốn bảng xoay tự động cập nhật khi bảng gốc thay đổi, dùng hàm =TRANSPOSE(A1:D10) (Excel 365/2021).'
      ],
      relatedIds: ['excel-paste-values']
    },
    {
      id: 'excel-sort-multi',
      app: 'excel',
      category: 'Thao tác bảng & Báo cáo',
      title: 'Sắp xếp dữ liệu (A-Z, lớn đến nhỏ) theo nhiều tiêu chí mà không làm lệch hàng',
      symptoms: 'Sắp xếp cột Điểm hoặc cột Tên nhưng chỉ 1 cột bị đảo còn các cột bên cạnh đứng im làm sai lệch thông tin từng người.',
      keywords: ['sap xep', 'sort', 'lech hang', 'sap xep a z', 'sap xep nhieu cot', 'custom sort'],
      difficulty: 'Dễ',
      shortcut: '',
      cause: 'Do chỉ bôi đen 1 cột rồi bấm Sort và chọn "Continue with the current selection" thay vì mở rộng cả bảng.',
      steps: [
        {
          title: 'Chọn toàn bộ bảng dữ liệu (hoặc chỉ click 1 ô trong bảng)',
          detail: 'Không bôi đen lẻ 1 cột. Hãy chọn cả bảng (hoặc click đúng 1 ô bất kỳ trong bảng liền mạch).'
        },
        {
          title: 'Mở hộp thoại Sort nhiều tầng',
          detail: 'Vào thẻ Data → bấm nút "Sort" (biểu tượng lớn, không bấm nút A-Z nhanh).',
          menuPath: ['Data', 'Sort & Filter', 'Sort']
        },
        {
          title: 'Thiết lập tiêu chí sắp xếp',
          detail: 'Tích chọn "My data has headers" (nếu có dòng tiêu đề). Chọn cột ưu tiên 1 ở Sort by (ví dụ: Phòng ban, A to Z). Muốn thêm tiêu chí phụ (ví dụ cùng phòng thì xếp Lương từ cao đến thấp), bấm "Add Level" → chọn cột Lương, Largest to Smallest → bấm OK.'
        }
      ],
      tips: [
        'Nếu Excel hỏi "Sort Warning", LUÔN chọn "Expand the selection" để sắp xếp đồng bộ cả hàng.'
      ],
      relatedIds: ['excel-filter-subtotal', 'excel-pivottable']
    },
    {
      id: 'excel-number-format-separator',
      app: 'excel',
      category: 'Hiển thị & Dữ liệu',
      title: 'Đổi dấu chấm (.) và dấu phẩy (,) ngăn cách hàng nghìn / thập phân',
      symptoms: 'Số tiền hiện 1,000,000.50 kiểu Mỹ trong khi cần hiển thị 1.000.000,50 theo chuẩn Việt Nam (hoặc ngược lại).',
      keywords: ['dau cham', 'dau phay', 'hang nghin', 'thap phan', 'decimal separator', 'thousands separator', 'dinh dang so'],
      difficulty: 'Dễ',
      shortcut: '',
      cause: 'Excel dùng dấu ngăn cách theo cài đặt hệ thống (Use system separators). Có thể đổi riêng trong Excel mà không ảnh hưởng phần mềm khác.',
      steps: [
        {
          title: 'Mở Excel Options',
          detail: 'Vào File → Options → chọn mục "Advanced" ở cột trái.',
          menuPath: ['File', 'Options', 'Advanced']
        },
        {
          title: 'Tùy chỉnh dấu thập phân và dấu hàng nghìn',
          detail: 'Kéo xuống mục Editing options → BỎ TÍCH "Use system separators":\n• Chuẩn Việt Nam: Decimal separator nhập dấu phẩy (,) — Thousands separator nhập dấu chấm (.).\n• Chuẩn Quốc tế: Decimal separator nhập dấu chấm (.) — Thousands separator nhập dấu phẩy (,).'
        },
        {
          title: 'Lưu và kiểm tra',
          detail: 'Bấm OK. Toàn bộ số trong Excel sẽ tự đổi hiển thị ngay lập tức.'
        }
      ],
      tips: [
        'Lưu ý: Thay đổi này cũng có thể ảnh hưởng đến dấu phân cách đối số trong công thức (, hay ;) nếu bạn đổi trong Windows Region.'
      ],
      relatedIds: ['excel-date-format-fix', 'excel-hash-and-leading-zero']
    },
    {
      id: 'excel-delete-blank-rows',
      app: 'excel',
      category: 'Hiển thị & Dữ liệu',
      title: 'Xóa hàng loạt dòng trống xen kẽ trong bảng dữ liệu',
      symptoms: 'File xuất từ phần mềm ra có hàng trăm dòng trống xen kẽ giữa các dòng dữ liệu, xóa tay từng dòng quá lâu.',
      keywords: ['xoa dong trong', 'blank rows', 'go to special', 'blanks', 'dong trong xen ke'],
      difficulty: 'Dễ',
      shortcut: 'Ctrl + G',
      cause: 'Tính năng Go To Special → Blanks cho phép chọn toàn bộ ô trống cùng lúc chỉ trong 3 giây.',
      steps: [
        {
          title: 'Chọn cột chính (cột mà dòng có dữ liệu chắc chắn không bị bỏ trống)',
          detail: 'Bôi đen 1 cột khóa quan trọng (ví dụ cột STT hoặc Họ tên) từ dòng đầu đến dòng cuối bảng.'
        },
        {
          title: 'Chọn toàn bộ các ô trống trong cột đó',
          detail: 'Nhấn phím F5 (hoặc Ctrl + G) → bấm nút "Special..." → chọn "Blanks" → bấm OK.',
          menuPath: ['Home', 'Find & Select', 'Go To Special...', 'Blanks'],
          shortcut: 'Ctrl + G → Special → Blanks'
        },
        {
          title: 'Xóa toàn bộ các dòng chứa ô trống vừa chọn',
          detail: 'Chuột phải vào 1 ô trống đang được bôi đen → chọn "Delete..." → chọn "Entire row" → bấm OK.',
          menuPath: ['Chuột phải ô đang chọn', 'Delete...', 'Entire row']
        }
      ],
      tips: [
        'Rất quan trọng: Chỉ bôi đen 1 cột chuẩn ở Bước 1! Nếu bôi đen cả bảng mà có ô trống lẻ (ví dụ 1 người chưa có email), lệnh Entire row sẽ xóa nhầm luôn cả dòng người đó.'
      ],
      relatedIds: ['excel-remove-duplicates', 'excel-filter-subtotal']
    },
    {
      id: 'excel-heavy-file-slow',
      app: 'excel',
      category: 'In ấn & Hiệu năng',
      title: 'Xử lý file Excel quá nặng, mở chậm hoặc giật lag khi thao tác',
      symptoms: 'File chỉ có vài trăm dòng dữ liệu nhưng dung lượng lên tới vài chục MB, kéo thanh cuộn rất nhỏ và mở file mất cả phút.',
      keywords: ['file excel nang', 'mo cham', 'lag', 'giam dung luong excel', 'thanh cuon nho', 'used range'],
      difficulty: 'Trung bình',
      shortcut: 'Ctrl + End',
      cause: 'Thường do định dạng thừa (viền, màu nền) kéo dài xuống tận dòng 1.048.576, ảnh chèn dung lượng lớn, hoặc quá nhiều công thức mảng / Conditional Formatting bị nhân bản.',
      steps: [
        {
          title: 'Kiểm tra vùng thừa bằng Ctrl + End',
          detail: 'Nhấn Ctrl + End. Nếu con trỏ nhảy xuống tít dòng hàng chục nghìn toàn ô trắng nghĩa là file bị rác định dạng thừa.',
          shortcut: 'Ctrl + End'
        },
        {
          title: 'Xóa sạch các dòng và cột trắng thừa phía ngoài bảng',
          detail: 'Chọn dòng trắng đầu tiên dưới bảng → nhấn Ctrl + Shift + Mũi tên xuống để chọn hết đến đáy → chuột phải chọn Delete. Làm tương tự cho các cột trắng bên phải bảng → nhấn Ctrl + S lưu lại.'
        },
        {
          title: 'Nén ảnh trong file Excel (nếu có chèn ảnh)',
          detail: 'Click 1 ảnh → Picture Format → Compress Pictures → bỏ tích "Apply only to this picture" → chọn Email (96 ppi) hoặc Web (150 ppi) → OK.',
          menuPath: ['Picture Format', 'Adjust', 'Compress Pictures']
        },
        {
          title: 'Lưu dưới định dạng nhị phân .xlsb (giảm 40–70% dung lượng)',
          detail: 'Nhấn F12 (Save As) → đổi Save as type sang "Excel Binary Workbook (*.xlsb)" → Save. File vẫn giữ đủ công thức và mở nhanh hơn rõ rệt.',
          shortcut: 'F12'
        }
      ],
      tips: [
        'Hạn chế viết công thức tham chiếu cả cột (như SUMIFS(A:A, B:B, ...)) trong hàng nghìn dòng; thay vào đó hãy giới hạn vùng như A2:A5000 hoặc dùng Excel Table.'
      ],
      relatedIds: ['excel-formula-not-calculating', 'ppt-reduce-file-size']
    }
  ];

  root.OfficeHelperData = root.OfficeHelperData || {};
  root.OfficeHelperData.excel = EXCEL_GUIDES;
  if (typeof module !== 'undefined' && module.exports) {
    module.exports = EXCEL_GUIDES;
  }
})(typeof window !== 'undefined' ? window : globalThis);
