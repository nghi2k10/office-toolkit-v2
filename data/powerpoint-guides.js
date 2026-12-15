(function (root) {
  'use strict';

  const POWERPOINT_GUIDES = [
    {
      id: 'ppt-replace-fonts',
      app: 'powerpoint',
      category: 'Font chữ & Đồng bộ',
      title: 'Thay đổi font chữ hàng loạt cho toàn bộ bài thuyết trình trong 5 giây',
      symptoms: 'Bài thuyết trình có 40 slide ghép từ nhiều thành viên, mỗi slide một kiểu font khác nhau, sửa từng khung chữ quá lâu.',
      keywords: ['doi font hang loat', 'replace fonts', 'dong bo font', 'font powerpoint', 'thay font toan bo'],
      difficulty: 'Dễ',
      shortcut: '',
      cause: 'PowerPoint có sẵn công cụ Replace Fonts giúp quét và thay thế toàn bộ 1 font cũ sang font mới trên tất cả các slide cùng lúc.',
      steps: [
        {
          title: 'Mở công cụ Replace Fonts',
          detail: 'Vào thẻ Home → ở nhóm Editing góc phải ngoài cùng, bấm mũi tên nhỏ cạnh nút Replace → chọn "Replace Fonts...".',
          menuPath: ['Home', 'Editing', 'Replace ▾', 'Replace Fonts...']
        },
        {
          title: 'Chọn font cần thay và font mới',
          detail: '• Ô Replace: chọn font cũ đang muốn bỏ (ví dụ Arial).\n• Ô With: chọn font mới muốn áp dụng (ví dụ Segoe UI, Montserrat hoặc Times New Roman).\n• Bấm nút "Replace".'
        },
        {
          title: 'Lặp lại cho các font thừa khác',
          detail: 'Mở danh sách ô Replace để xem còn font lẻ nào không và tiếp tục thay cho đến khi cả bài chỉ còn 1–2 font thống nhất → bấm Close.'
        }
      ],
      tips: [
        'Lưu ý: Một số font đặc biệt (Double-byte) không thay được bằng Replace Fonts nếu chữ bên trong bị khóa ở Slide Master; khi đó hãy chỉnh thêm trong View → Slide Master → Fonts.'
      ],
      relatedIds: ['ppt-embed-fonts', 'ppt-slide-master-logo']
    },
    {
      id: 'ppt-embed-fonts',
      app: 'powerpoint',
      category: 'Font chữ & Đồng bộ',
      title: 'Nhúng font chữ vào file PowerPoint để mở máy khác không bị lỗi font',
      symptoms: 'Thiết kế slide trên máy mình rất đẹp bằng font lạ/Việt hóa, nhưng mang sang máy trường hoặc máy chiếu thuyết trình thì bị nhảy font, vỡ chữ.',
      keywords: ['nhung font', 'embed fonts', 'loi font may khac', 'mang sang may khac bi loi font', 'luu font'],
      difficulty: 'Dễ',
      shortcut: '',
      cause: 'Máy chiếu/máy khác không cài sẵn font bạn dùng nên PowerPoint tự đổi sang Arial hoặc Calibri làm lệch bố cục.',
      steps: [
        {
          title: 'Mở PowerPoint Options',
          detail: 'Vào thẻ File → chọn Options ở góc dưới bên trái.',
          menuPath: ['File', 'Options']
        },
        {
          title: 'Bật tính năng nhúng font khi lưu',
          detail: 'Chọn mục "Save" ở cột trái → kéo xuống dưới cùng tích vào ô "Embed fonts in the file".',
          menuPath: ['File', 'Options', 'Save', 'Embed fonts in the file']
        },
        {
          title: 'Chọn chế độ nhúng phù hợp',
          detail: '• Chọn "Embed only the characters used in the presentation" (nhẹ file, chỉ xem/trình chiếu).\n• Chọn "Embed all characters" (nếu máy kia cần chỉnh sửa thêm chữ).\n• Bấm OK rồi nhấn Ctrl + S lưu lại file.'
        }
      ],
      tips: [
        'Một số font bản quyền hoặc định dạng .otf không cho phép nhúng. Phương án dự phòng an toàn nhất khi đi thuyết trình là xuất thêm 1 bản PDF mang theo.'
      ],
      relatedIds: ['ppt-replace-fonts', 'ppt-export-video-pdf']
    },
    {
      id: 'ppt-slide-master-logo',
      app: 'powerpoint',
      category: 'Font chữ & Đồng bộ',
      title: 'Chèn Logo, số trang và chân trang đồng loạt cho tất cả Slide (Slide Master)',
      symptoms: 'Muốn gắn logo công ty/trường học ở góc trên và số trang ở góc dưới tất cả slide mà không cần copy-paste thủ công từng trang.',
      keywords: ['chen logo', 'slide master', 'so trang powerpoint', 'footer', 'chan trang', 'dong loat'],
      difficulty: 'Trung bình',
      shortcut: '',
      cause: 'Slide Master là lớp khung nền gốc điều khiển toàn bộ bố cục của tất cả slide con.',
      steps: [
        {
          title: 'Mở chế độ Slide Master',
          detail: 'Vào thẻ View → bấm "Slide Master".',
          menuPath: ['View', 'Master Views', 'Slide Master']
        },
        {
          title: 'Chọn Slide cha trên cùng để chèn Logo',
          detail: 'Ở cột trái, cuộn lên TRÊN CÙNG và click vào slide lớn nhất (số 1). Vào Insert → Pictures để chèn logo, thu nhỏ và đặt vào góc mong muốn. Logo sẽ tự hiện trên mọi slide.'
        },
        {
          title: 'Đóng Slide Master',
          detail: 'Vào thẻ Slide Master → bấm nút màu đỏ "Close Master View".',
          menuPath: ['Slide Master', 'Close', 'Close Master View']
        },
        {
          title: 'Bật hiển thị Số trang & Chân trang (Footer)',
          detail: 'Vào thẻ Insert → bấm "Header & Footer" → tích chọn "Slide number" và "Footer" (nhập tên bài/đơn vị) → tích "Don\'t show on title slide" (ẩn ở trang bìa) → bấm "Apply to All".',
          menuPath: ['Insert', 'Text', 'Header & Footer', 'Apply to All']
        }
      ],
      tips: [
        'Nếu slide bìa vẫn bị hiện logo, quay lại Slide Master → chọn slide con thứ 2 (Title Slide Layout) → tích chọn "Hide Background Graphics" trên thẻ Slide Master.'
      ],
      relatedIds: ['ppt-replace-fonts', 'ppt-slide-size']
    },
    {
      id: 'ppt-slide-size',
      app: 'powerpoint',
      category: 'Bố cục & Hình ảnh',
      title: 'Đổi kích thước Slide 16:9 ↔ 4:3 hoặc tạo Slide khổ dọc (A4 / Poster)',
      symptoms: 'Chiếu lên màn hình rộng bị thừa 2 viền đen hai bên (slide đang là 4:3), hoặc cần làm poster/infographic khổ dọc trên PowerPoint.',
      keywords: ['kich thuoc slide', '16:9', '4:3', 'slide doc', 'slide size', 'vien den khi chieu', 'a4'],
      difficulty: 'Dễ',
      shortcut: '',
      cause: 'Tỷ lệ màn hình chiếu hiện đại là Widescreen 16:9; có thể tùy chỉnh kích thước tự do trong Slide Size.',
      steps: [
        {
          title: 'Mở menu Slide Size',
          detail: 'Vào thẻ Design → góc phải ngoài cùng bấm "Slide Size".',
          menuPath: ['Design', 'Customize', 'Slide Size']
        },
        {
          title: 'Chọn tỷ lệ mong muốn',
          detail: '• Chọn "Widescreen (16:9)" cho màn hình rộng/TV/laptop hiện đại.\n• Chọn "Standard (4:3)" cho máy chiếu cũ.\n• Muốn làm khổ dọc / A4: chọn "Custom Slide Size..." → chọn Portrait (Dọc) hoặc nhập Width/Height tùy ý → OK.'
        },
        {
          title: 'Chọn cách co giãn nội dung cũ',
          detail: 'Nếu slide đã có sẵn nội dung, chọn "Ensure Fit" để thu gọn vật thể không bị cắt xén ra ngoài lề.'
        }
      ],
      tips: [
        'Nên chọn đúng tỷ lệ Slide ngay từ lúc mới tạo file để không phải căn chỉnh lại bố cục về sau.'
      ],
      relatedIds: ['ppt-align-distribute', 'ppt-slide-master-logo']
    },
    {
      id: 'ppt-reduce-file-size',
      app: 'powerpoint',
      category: 'Xuất file & Khôi phục',
      title: 'Giảm dung lượng file PowerPoint quá nặng (từ hàng trăm MB xuống vài MB)',
      symptoms: 'File PowerPoint nặng 50–200MB không gửi được qua Email/Zalo hoặc mở bị giật lag do chứa nhiều ảnh độ phân giải cao và video.',
      keywords: ['file ppt nang', 'giam dung luong', 'compress pictures', 'nen anh', 'compress media', 'file qua nang'],
      difficulty: 'Dễ',
      shortcut: '',
      cause: 'Ảnh chụp điện thoại/mạng thường nặng 3–10MB mỗi tấm và PowerPoint vẫn lưu phần ảnh đã cắt (Crop) ẩn bên trong.',
      steps: [
        {
          title: 'Nén toàn bộ hình ảnh trong bài thuyết trình',
          detail: 'Click vào 1 hình ảnh bất kỳ → thẻ Picture Format → bấm "Compress Pictures".',
          menuPath: ['Picture Format', 'Adjust', 'Compress Pictures']
        },
        {
          title: 'Chọn độ phân giải tối ưu và xóa phần ảnh thừa đã cắt',
          detail: '• BỎ TÍCH "Apply only to this picture" (để nén TẤT CẢ ảnh trong file).\n• TÍCH "Delete cropped areas of pictures".\n• Chọn "Web (150 ppi)" (đủ nét tuyệt đối cho máy chiếu và màn hình) → bấm OK.'
        },
        {
          title: 'Nén Video / Âm thanh (nếu có chèn Media)',
          detail: 'Vào thẻ File → Info → bấm "Compress Media" → chọn "Standard (480p)" hoặc "HD (720p)" để giảm mạnh dung lượng video.',
          menuPath: ['File', 'Info', 'Compress Media']
        },
        {
          title: 'Lưu lại file mới',
          detail: 'Nhấn Ctrl + S (hoặc F12 Save As thành file mới) để xem dung lượng giảm đi rõ rệt.',
          shortcut: 'Ctrl + S'
        }
      ],
      tips: [
        'Kết hợp tắt nhúng toàn bộ ký tự font (chỉ chọn "Embed only the characters used") nếu file vẫn nặng do nhúng font lớn.'
      ],
      relatedIds: ['ppt-embed-fonts', 'ppt-insert-video-audio', 'excel-heavy-file-slow']
    },
    {
      id: 'ppt-align-distribute',
      app: 'powerpoint',
      category: 'Bố cục & Hình ảnh',
      title: 'Căn chỉnh nhiều đối tượng thẳng hàng và cách đều nhau chính xác 100%',
      symptoms: 'Xếp 3–4 khung nội dung hoặc icon trên 1 slide bằng mắt thường nhưng vẫn thấy hơi lệch lên xuống, khoảng cách không đều.',
      keywords: ['can chinh doi tuong', 'thang hang', 'cach deu', 'align', 'distribute', 'can giua slide'],
      difficulty: 'Dễ',
      shortcut: '',
      cause: 'Công cụ Align & Distribute tự động tính toán tọa độ chính xác từng pixel thay vì kéo tay.',
      steps: [
        {
          title: 'Chọn tất cả các đối tượng cần căn chỉnh',
          detail: 'Giữ phím Shift rồi click chọn lần lượt các khung/ảnh (hoặc kéo chuột quét qua tất cả chúng).'
        },
        {
          title: 'Căn thẳng hàng theo chiều ngang hoặc dọc',
          detail: 'Vào Shape Format (hoặc Home → Arrange) → bấm "Align" → chọn:\n• "Align Top" / "Align Middle" để các vật thể thẳng hàng ngang.\n• "Align Left" / "Align Center" để thẳng hàng dọc.',
          menuPath: ['Shape Format', 'Arrange', 'Align']
        },
        {
          title: 'Chia khoảng cách giữa các đối tượng đều tăm tắp',
          detail: 'Tiếp tục bấm "Align" → chọn "Distribute Horizontally" (cách đều theo hàng ngang) hoặc "Distribute Vertically" (cách đều theo cột dọc).',
          menuPath: ['Shape Format', 'Arrange', 'Align', 'Distribute Horizontally / Vertically']
        }
      ],
      tips: [
        'Bật Smart Guides (Chuột phải vùng trống slide → Grid and Guides → Smart Guides) để khi kéo vật thể sẽ hiện đường nét đứt màu đỏ tự bắt dính thẳng hàng.',
        'Muốn căn 1 nhóm vật thể vào chính giữa slide: chọn hết → nhấn Ctrl + G (Group) → Align Center → Align Middle → Ctrl + Shift + G (Ungroup).'
      ],
      relatedIds: ['ppt-selection-pane', 'ppt-format-animation-painter']
    },
    {
      id: 'ppt-remove-bg-crop-shape',
      app: 'powerpoint',
      category: 'Bố cục & Hình ảnh',
      title: 'Xóa nền ảnh trực tiếp trong PowerPoint và cắt ảnh theo hình tròn / hình khối',
      symptoms: 'Chèn ảnh sản phẩm hoặc ảnh chân dung bị dính nền trắng/rối mắt, muốn tách nền hoặc cắt ảnh thành khung tròn đẹp mà không cần Photoshop.',
      keywords: ['xoa nen anh', 'tach nen', 'remove background', 'cat anh hinh tron', 'crop to shape'],
      difficulty: 'Dễ',
      shortcut: '',
      cause: 'PowerPoint tích hợp sẵn công cụ Remove Background và Crop to Shape rất tiện cho ảnh đơn giản.',
      steps: [
        {
          title: 'Xóa nền ảnh (Remove Background)',
          detail: 'Click vào ảnh → thẻ Picture Format → bấm "Remove Background" (ngoài cùng bên trái). Vùng màu tím là vùng sẽ bị xóa.',
          menuPath: ['Picture Format', 'Adjust', 'Remove Background']
        },
        {
          title: 'Tinh chỉnh vùng giữ lại / xóa bỏ',
          detail: 'Bấm "Mark Areas to Keep" để tô nhẹ vào phần bị tô tím nhầm (cần giữ), hoặc "Mark Areas to Remove" để tô vào phần nền thừa → bấm "Keep Changes".'
        },
        {
          title: 'Cắt ảnh thành hình tròn hoàn hảo',
          detail: 'Click vào ảnh → Picture Format → bấm mũi tên dưới nút Crop → Aspect Ratio → chọn "1:1" (để thành hình vuông trước) → bấm lại Crop → "Crop to Shape" → chọn hình Oval (hình tròn).',
          menuPath: ['Picture Format', 'Size', 'Crop ▾', 'Crop to Shape']
        }
      ],
      tips: [
        'Mẹo: Nếu chỉ cần xóa nền màu trắng trơn (logo nền trắng), dùng Picture Format → Color → Set Transparent Color rồi chấm vào vùng trắng — cực nhanh trong 1 click!'
      ],
      relatedIds: ['ppt-image-overlay', 'ppt-reduce-file-size']
    },
    {
      id: 'ppt-morph-transition',
      app: 'powerpoint',
      category: 'Hiệu ứng, Media & Trình chiếu',
      title: 'Tạo hiệu ứng chuyển cảnh mượt Morph (phóng to, di chuyển vật thể siêu đẹp)',
      symptoms: 'Muốn slide chuyển cảnh mượt mà như video chuyên nghiệp (vật thể tự bay sang vị trí mới, phóng to hoặc biến hình sang slide sau).',
      keywords: ['morph', 'hieu ung muot', 'chuyen canh', 'transition', 'zoom slide', 'animation'],
      difficulty: 'Trung bình',
      shortcut: 'Ctrl + D',
      cause: 'Hiệu ứng Morph (có từ PowerPoint 2019 và Office 365) tự động nội suy chuyển động giữa các vật thể giống nhau ở 2 slide liền kề.',
      steps: [
        {
          title: 'Nhân đôi Slide gốc',
          detail: 'Thiết kế xong Slide 1 → chọn Slide 1 ở cột trái → nhấn Ctrl + D (Duplicate Slide) để tạo Slide 2 y hệt.',
          shortcut: 'Ctrl + D'
        },
        {
          title: 'Thay đổi vị trí / kích thước vật thể ở Slide 2',
          detail: 'Trên Slide 2, kéo vật thể sang vị trí mới, phóng to/thu nhỏ, xoay góc hoặc đẩy bớt vật thể cũ ra ngoài khung slide.'
        },
        {
          title: 'Gắn hiệu ứng chuyển cảnh Morph cho Slide 2',
          detail: 'Đang chọn Slide 2 → vào thẻ Transitions → chọn "Morph". Có thể chỉnh Duration (thời gian chuyển, đẹp nhất từ 0.75s – 1.25s).',
          menuPath: ['Transitions', 'Transition to This Slide', 'Morph']
        },
        {
          title: 'Biến hình giữa 2 vật thể khác nhau (Mẹo nâng cao)',
          detail: 'Mở Selection Pane (Alt + F10) và đặt tên 2 vật thể giống hệt nhau bắt đầu bằng 2 dấu chấm than, ví dụ !!icon trên cả Slide 1 và Slide 2.'
        }
      ],
      tips: [
        'Lưu ý phiên bản: Hiệu ứng Morph yêu cầu PowerPoint 2019, 2021 hoặc Microsoft 365. Nếu mở trên PowerPoint 2016 cũ, Morph sẽ tự chuyển về hiệu ứng Fade.'
      ],
      relatedIds: ['ppt-selection-pane', 'ppt-format-animation-painter']
    },
    {
      id: 'ppt-insert-video-audio',
      app: 'powerpoint',
      category: 'Hiệu ứng, Media & Trình chiếu',
      title: 'Chèn Video / Nhạc nền phát xuyên suốt nhiều slide & không mất file khi gửi máy khác',
      symptoms: 'Chèn nhạc nền nhưng sang slide 2 là tắt nhạc; hoặc mang file sang máy khác bấm play thì video báo lỗi không chạy được.',
      keywords: ['chen video', 'chen nhac', 'audio', 'play across slides', 'phat xuyen suot', 'video khong chay'],
      difficulty: 'Dễ',
      shortcut: '',
      cause: 'Mặc định âm thanh chỉ phát trong 1 slide; và nếu chọn Link to File thay vì Insert, mang sang máy khác sẽ bị mất đường dẫn video.',
      steps: [
        {
          title: 'Chèn trực tiếp (nhúng) Video / Audio vào file',
          detail: 'Vào thẻ Insert → Video (hoặc Audio) → "This Device..." → chọn file (nên dùng .mp4 cho video và .mp tối ưu .mp3 cho âm thanh) → bấm thẳng nút "Insert" (KHÔNG bấm Link to File).',
          menuPath: ['Insert', 'Media', 'Video / Audio', 'This Device...']
        },
        {
          title: 'Cài đặt nhạc nền phát xuyên suốt bài thuyết trình',
          detail: 'Click vào biểu tượng chiếc loa → thẻ Playback → bấm nút "Play in Background" (tự bật: tự phát, chạy xuyên suốt mọi slide, lặp lại và ẩn biểu tượng loa khi chiếu).',
          menuPath: ['Audio Tools → Playback', 'Audio Styles', 'Play in Background']
        },
        {
          title: 'Cài đặt Video tự chạy khi tới slide',
          detail: 'Click vào Video → thẻ Playback → mục Start đổi từ "In Click Sequence" sang "Automatically".'
        },
        {
          title: 'Tối ưu tương thích trước khi mang đi thuyết trình',
          detail: 'Vào File → Info → nếu thấy nút "Optimize Compatibility", hãy bấm để PowerPoint chuyển mã video chạy mượt trên mọi máy.',
          menuPath: ['File', 'Info', 'Optimize Compatibility']
        }
      ],
      tips: [
        'Luôn dùng định dạng MP4 (chuẩn H.264/AAC) để PowerPoint phát mượt nhất và không đòi cài thêm codec.'
      ],
      relatedIds: ['ppt-reduce-file-size', 'ppt-auto-play-timings']
    },
    {
      id: 'ppt-presenter-view',
      app: 'powerpoint',
      category: 'Hiệu ứng, Media & Trình chiếu',
      title: 'Trình chiếu chế độ Người thuyết trình (Presenter View) xem ghi chú riêng trên laptop',
      symptoms: 'Muốn màn hình máy chiếu chỉ hiện Slide cho khán giả xem, còn màn hình laptop của mình hiện Ghi chú (Notes), đồng hồ đếm giờ và slide tiếp theo.',
      keywords: ['presenter view', 'xem ghi chu', 'trinh chieu', 'notes', 'man hinh phu', 'may chieu'],
      difficulty: 'Dễ',
      shortcut: 'Alt + F5',
      cause: 'Cần để Windows ở chế độ Mở rộng màn hình (Extend) thay vì Nhân bản (Duplicate), và bật Use Presenter View.',
      steps: [
        {
          title: 'Nhập ghi chú thuyết trình cho từng slide',
          detail: 'Bấm nút "Notes" ở thanh trạng thái góc dưới cùng bên phải của PowerPoint để mở khung nhập lời nhắc cho từng slide.'
        },
        {
          title: 'Chuyển chế độ 2 màn hình sang Extend',
          detail: 'Khi đã cắm dây HDMI/máy chiếu, nhấn tổ hợp phím Windows + P → chọn "Extend" (Mở rộng).',
          shortcut: 'Win + P → Extend'
        },
        {
          title: 'Bật Use Presenter View',
          detail: 'Vào thẻ Slide Show → nhóm Monitors → tích chọn ô "Use Presenter View" → nhấn F5 để bắt đầu trình chiếu.',
          menuPath: ['Slide Show', 'Monitors', 'Use Presenter View'],
          shortcut: 'F5'
        },
        {
          title: 'Đảo màn hình nếu máy chiếu bị hiện nhầm phần Ghi chú',
          detail: 'Trên màn hình Presenter View, bấm nút "Display Settings" ở thanh trên cùng → chọn "Swap Presenter View and Slide Show".'
        }
      ],
      tips: [
        'Bạn có thể tập thử chế độ Presenter View ngay trên 1 màn hình laptop (không cần cắm máy chiếu) bằng cách nhấn Alt + F5.'
      ],
      relatedIds: ['ppt-auto-play-timings', 'ppt-export-video-pdf']
    },
    {
      id: 'ppt-export-video-pdf',
      app: 'powerpoint',
      category: 'Xuất file & Khôi phục',
      title: 'Xuất PowerPoint thành Video MP4 hoặc PDF nhiều slide/trang để in phát tay',
      symptoms: 'Cần xuất bài thuyết trình kèm hiệu ứng thành video MP4 để nộp/đăng YouTube, hoặc xuất PDF 4–6 slide trên 1 tờ A4 để in phát cho người nghe.',
      keywords: ['xuat video', 'mp4', 'xuat pdf', 'handouts', 'in nhieu slide tren 1 trang', 'export'],
      difficulty: 'Dễ',
      shortcut: '',
      cause: 'PowerPoint hỗ trợ xuất trực tiếp video Full HD 1080p và PDF Handouts mà không cần phần mềm thứ ba.',
      steps: [
        {
          title: 'Xuất thành Video MP4 sắc nét',
          detail: 'Vào File → Export → Create a Video → chọn chất lượng (Full HD 1080p) → chỉnh số giây dừng mỗi slide (Seconds spent on each slide) → bấm "Create Video".',
          menuPath: ['File', 'Export', 'Create a Video']
        },
        {
          title: 'Xuất PDF thông thường (1 slide/trang, không bao giờ lỗi font)',
          detail: 'Nhấn F12 (Save As) → Save as type chọn "PDF (*.pdf)" → Save.',
          shortcut: 'F12'
        },
        {
          title: 'Xuất PDF nhiều slide trên 1 trang (Handouts để in tiết kiệm giấy)',
          detail: 'Nhấn Ctrl + P (Print) → mục Printer chọn "Microsoft Print to PDF" → mục Slides (Full Page Slides) đổi sang "Handouts: 4 Slides Horizontal" hoặc "6 Slides Horizontal" → bấm Print để lưu file PDF.',
          menuPath: ['File', 'Print', 'Full Page Slides → Handouts (4/6 Slides)'],
          shortcut: 'Ctrl + P'
        }
      ],
      tips: [
        'Nếu chọn Handouts: "3 Slides", PowerPoint sẽ tự tạo thêm các dòng kẻ ngang bên cạnh mỗi slide để người nghe ghi chú rất chuyên nghiệp.'
      ],
      relatedIds: ['ppt-embed-fonts', 'ppt-auto-play-timings']
    },
    {
      id: 'ppt-image-overlay',
      app: 'powerpoint',
      category: 'Bố cục & Hình ảnh',
      title: 'Tạo lớp phủ tối (Overlay) giúp chữ nổi bật, dễ đọc trên nền ảnh chụp',
      symptoms: 'Đặt ảnh làm nền slide nhưng ảnh quá nhiều chi tiết sáng tối nên chữ viết đè lên rất khó đọc.',
      keywords: ['lop phu', 'overlay', 'lam mo nen', 'chu kho doc tren anh', 'transparency', 'hinh nen'],
      difficulty: 'Dễ',
      shortcut: '',
      cause: 'Chèn thêm 1 hình chữ nhật tối màu có độ trong suốt (Transparency) nằm giữa ảnh nền và lớp chữ sẽ tăng độ tương phản rõ rệt.',
      steps: [
        {
          title: 'Vẽ hình chữ nhật phủ kín ảnh nền',
          detail: 'Vào Insert → Shapes → chọn hình chữ nhật (Rectangle) và kéo phủ toàn bộ slide (hoặc vùng ảnh).',
          menuPath: ['Insert', 'Shapes', 'Rectangle']
        },
        {
          title: 'Tô màu tối và tắt viền',
          detail: 'Trong Shape Format → Shape Outline chọn "No Outline" → Shape Fill chọn màu Đen (hoặc Xanh đậm theo tông bài).'
        },
        {
          title: 'Chỉnh độ trong suốt (Transparency)',
          detail: 'Chuột phải vào hình chữ nhật → Format Shape... → mở mục Fill → kéo thanh Transparency lên khoảng 45% – 65% để vẫn thấy mờ ảnh nền phía sau.',
          menuPath: ['Chuột phải Shape', 'Format Shape', 'Fill', 'Transparency 50%']
        },
        {
          title: 'Đưa lớp phủ xuống dưới lớp chữ',
          detail: 'Chuột phải vào lớp phủ → chọn "Send to Back" → sau đó bấm "Bring Forward" 1 lần (để lớp phủ nằm ngay TRÊN ảnh nền và DƯỚI chữ). Đổi màu chữ sang Trắng.'
        }
      ],
      tips: [
        'Muốn tạo hiệu ứng chuyển sáng-tối nghệ thuật hơn (chỉ tối 1 bên để đặt chữ), hãy chọn Gradient Fill với 1 đầu đen 80% và 1 đầu trong suốt 100%.'
      ],
      relatedIds: ['ppt-selection-pane', 'ppt-remove-bg-crop-shape']
    },
    {
      id: 'ppt-selection-pane',
      app: 'powerpoint',
      category: 'Bố cục & Hình ảnh',
      title: 'Chọn, đổi thứ tự lớp hoặc tạm ẩn vật thể bị che khuất (Selection Pane)',
      symptoms: 'Slide có nhiều lớp hình/chữ chồng lên nhau, không thể click trúng vật thể nằm bên dưới để chỉnh sửa.',
      keywords: ['selection pane', 'vat the bi che', 'layer', 'lop', 'khong click duoc', 'alt f10'],
      difficulty: 'Dễ',
      shortcut: 'Alt + F10',
      cause: 'Selection Pane hoạt động giống bảng Layers trong Photoshop/Canva, cho phép quản lý từng đối tượng trên slide.',
      steps: [
        {
          title: 'Mở bảng Selection Pane',
          detail: 'Nhấn tổ hợp phím Alt + F10 (hoặc vào thẻ Home → nhóm Editing → Select → Selection Pane).',
          menuPath: ['Home', 'Editing', 'Select', 'Selection Pane'],
          shortcut: 'Alt + F10'
        },
        {
          title: 'Chọn, tạm ẩn hoặc kéo thả đổi thứ tự lớp',
          detail: '• Click vào tên đối tượng trong danh sách để chọn chính xác dù nó đang bị che.\n• Bấm biểu tượng con mắt bên phải để tạm ẩn lớp đang chắn phía trên.\n• Kéo thả tên lên/xuống để đổi thứ tự đè lên nhau (trên cùng = nằm trên hết).'
        }
      ],
      tips: [
        'Trên PowerPoint 365, bạn còn có thể chuột phải vào đối tượng chọn "Lock" để khóa cứng không lỡ tay kéo lệch hình nền.'
      ],
      relatedIds: ['ppt-align-distribute', 'ppt-image-overlay', 'ppt-morph-transition']
    },
    {
      id: 'ppt-format-animation-painter',
      app: 'powerpoint',
      category: 'Bố cục & Hình ảnh',
      title: 'Sao chép nhanh định dạng (Format Painter) và hiệu ứng (Animation Painter)',
      symptoms: 'Đã chỉnh màu, viền, đổ bóng và hiệu ứng xuất hiện rất đẹp cho 1 khung chữ, muốn áp dụng y hệt cho 10 khung khác mà không phải cài lại từ đầu.',
      keywords: ['sao chep dinh dang', 'format painter', 'animation painter', 'copy hieu ung', 'ctrl shift c'],
      difficulty: 'Dễ',
      shortcut: 'Ctrl + Shift + C',
      cause: 'Format Painter sao chép toàn bộ giao diện, còn Animation Painter sao chép toàn bộ chuỗi hiệu ứng chuyển động trong 1 click.',
      steps: [
        {
          title: 'Sao chép định dạng (màu sắc, font, viền, bóng)',
          detail: 'Click chọn vật thể mẫu → nhấn Ctrl + Shift + C (hoặc bấm biểu tượng cây chổi Format Painter trên thẻ Home) → click vào vật thể đích (hoặc nhấn Ctrl + Shift + V).',
          menuPath: ['Home', 'Clipboard', 'Format Painter'],
          shortcut: 'Ctrl + Shift + C → Ctrl + Shift + V'
        },
        {
          title: 'Mẹo quét liên tục nhiều đối tượng',
          detail: 'NHẤP ĐÚP (Double-click) vào nút Format Painter → click lần lượt vào từng đối tượng cần áp dụng → xong nhấn Esc để tắt chổi.'
        },
        {
          title: 'Sao chép toàn bộ hiệu ứng (Animation Painter)',
          detail: 'Click vật thể đã gắn hiệu ứng → vào thẻ Animations → bấm "Animation Painter" (nhấp đúp nếu muốn quét nhiều vật thể) → click vào đối tượng đích.',
          menuPath: ['Animations', 'Advanced Animation', 'Animation Painter']
        }
      ],
      tips: [
        'Phím tắt Ctrl + Shift + C / Ctrl + Shift + V dùng được trên cả Word và PowerPoint cực kỳ tiết kiệm thời gian!'
      ],
      relatedIds: ['ppt-align-distribute', 'ppt-morph-transition']
    },
    {
      id: 'ppt-auto-play-timings',
      app: 'powerpoint',
      category: 'Hiệu ứng, Media & Trình chiếu',
      title: 'Cài đặt Slide tự động chạy liên tục và lặp lại vòng tròn (cho sự kiện / gian hàng)',
      symptoms: 'Cần trình chiếu slide tự động chạy qua từng trang sau vài giây và tự quay lại trang 1 chạy liên tục mà không cần người đứng bấm chuột.',
      keywords: ['tu dong chay slide', 'loop', 'lap lai', 'rehearse timings', 'tu chuyen trang', 'kiosk'],
      difficulty: 'Dễ',
      shortcut: '',
      cause: 'Kết hợp thiết lập thời gian tự chuyển trang (Transitions → After) với chế độ lặp liên tục (Loop continuously until Esc).',
      steps: [
        {
          title: 'Cài thời gian tự động chuyển cho tất cả Slide',
          detail: 'Vào thẻ Transitions → ở góc phải mục Advance Slide, tích chọn ô "After:" và nhập số giây dừng mỗi trang (ví dụ 00:05.00 cho 5 giây) → bấm "Apply to All".',
          menuPath: ['Transitions', 'Timing', 'After: 00:05.00 → Apply to All']
        },
        {
          title: 'Bật chế độ lặp lại vô tận',
          detail: 'Vào thẻ Slide Show → bấm "Set Up Slide Show" → tích chọn "Loop continuously until \'Esc\'" → bấm OK.',
          menuPath: ['Slide Show', 'Set Up', 'Set Up Slide Show', 'Loop continuously until Esc']
        },
        {
          title: 'Bắt đầu trình chiếu tự động',
          detail: 'Nhấn F5 để chạy thử. Khi nào muốn dừng hẳn chỉ cần nhấn phím Esc.',
          shortcut: 'F5'
        }
      ],
      tips: [
        'Nếu mỗi slide cần thời gian dừng khác nhau theo tốc độ nói, hãy dùng Slide Show → Rehearse Timings để bấm thử 1 lượt và PowerPoint sẽ tự ghi nhớ thời gian cho từng slide.'
      ],
      relatedIds: ['ppt-insert-video-audio', 'ppt-export-video-pdf']
    },
    {
      id: 'ppt-recover-unsaved',
      app: 'powerpoint',
      category: 'Xuất file & Khôi phục',
      title: 'Khôi phục file PowerPoint / Word / Excel chưa kịp lưu khi bị tắt máy đột ngột',
      symptoms: 'Đang làm bài thuyết trình cả tiếng đồng hồ nhưng quên bấm Ctrl + S thì mất điện, sập nguồn hoặc lỡ bấm nhầm "Don\'t Save".',
      keywords: ['khoi phuc file', 'chua kip luu', 'autorecover', 'recover unsaved', 'mat dien', 'quen luu'],
      difficulty: 'Dễ',
      shortcut: '',
      cause: 'Office mặc định tự động lưu bản nháp định kỳ mỗi 10 phút vào thư mục AutoRecover ẩn trên máy.',
      steps: [
        {
          title: 'Tìm trong mục Recover Unsaved Presentations (áp dụng tương tự cho Word/Excel)',
          detail: 'Mở lại PowerPoint → vào thẻ File → Open → kéo xuống dưới cùng bấm nút "Recover Unsaved Presentations" (hoặc File → Info → Manage Presentation → Recover Unsaved Presentations).',
          menuPath: ['File', 'Open', 'Recover Unsaved Presentations']
        },
        {
          title: 'Mở bản lưu gần nhất và lưu lại ngay',
          detail: 'Tìm file theo ngày giờ gần nhất → bấm Open → ngay khi mở ra, bấm ngay nút "Save As" trên thanh màu vàng phía trên để lưu thành file chính thức.'
        },
        {
          title: 'Giảm thời gian tự động lưu xuống 3 phút để phòng rủi ro sau này',
          detail: 'Vào File → Options → Save → chỉnh "Save AutoRecover information every" từ 10 minutes xuống 3 minutes → tích "Keep the last AutoRecovered version if I close without saving" → OK.',
          menuPath: ['File', 'Options', 'Save', 'Save AutoRecover every 3 minutes']
        }
      ],
      tips: [
        'Cách khôi phục này hoạt động giống hệt nhau trên cả Word (Recover Unsaved Documents), Excel (Recover Unsaved Workbooks) và PowerPoint!'
      ],
      relatedIds: ['ppt-reduce-file-size', 'word-export-pdf']
    }
  ];

  root.OfficeHelperData = root.OfficeHelperData || {};
  root.OfficeHelperData.powerpoint = POWERPOINT_GUIDES;
  if (typeof module !== 'undefined' && module.exports) {
    module.exports = POWERPOINT_GUIDES;
  }
})(typeof window !== 'undefined' ? window : globalThis);
