(function (root) {
  'use strict';

  const EXCEL_FORMULAS = [
    {
      id: 'vlookup',
      name: 'VLOOKUP',
      group: 'Dò tìm & Tham chiếu',
      summary: 'Dò tìm giá trị ở cột đầu tiên của bảng và trả về dữ liệu ở cột tương ứng bên phải.',
      version: 'Mọi phiên bản Excel',
      exampleResult: 'Tìm tên sản phẩm hoặc đơn giá theo Mã SP',
      params: [
        { key: 'lookup_value', label: 'Giá trị cần tìm', placeholder: 'A2', defaultValue: 'A2', hint: 'Ô chứa mã cần dò (ví dụ Mã NV, Mã SP)' },
        { key: 'table_array', label: 'Bảng dò (nhớ cố định $)', placeholder: 'Sheet2!$A$2:$D$100', defaultValue: 'Sheet2!$A$2:$D$100', hint: 'Cột đầu tiên của bảng này PHẢI chứa giá trị cần tìm' },
        { key: 'col_index', label: 'Số thứ tự cột lấy kết quả', placeholder: '2', defaultValue: '2', hint: 'Đếm từ trái sang phải trong Bảng dò (1, 2, 3...)' },
        { key: 'range_lookup', label: 'Kiểu dò', type: 'select', defaultValue: '0', options: [
          { value: '0', label: '0 (FALSE) — Dò chính xác tuyệt đối (Khuyên dùng)' },
          { value: '1', label: '1 (TRUE) — Dò gần đúng (bảng đã xếp tăng dần)' }
        ]}
      ],
      build: function (v, sep) {
        return 'VLOOKUP(' + v.lookup_value + sep + ' ' + v.table_array + sep + ' ' + v.col_index + sep + ' ' + v.range_lookup + ')';
      }
    },
    {
      id: 'xlookup',
      name: 'XLOOKUP',
      group: 'Dò tìm & Tham chiếu',
      summary: 'Thay thế hiện đại cho VLOOKUP: dò được cả trái sang phải lẫn phải sang trái, không cần đếm cột, tích hợp sẵn thông báo khi không tìm thấy.',
      version: 'Excel 2021 / Microsoft 365',
      exampleResult: 'Dò ngược từ cột tên sang mã, hoặc dò linh hoạt 2 chiều',
      params: [
        { key: 'lookup_value', label: 'Giá trị cần tìm', placeholder: 'A2', defaultValue: 'A2', hint: 'Ô chứa giá trị cần dò' },
        { key: 'lookup_array', label: 'Cột chứa giá trị dò', placeholder: 'Sheet2!$B$2:$B$100', defaultValue: 'Sheet2!$B$2:$B$100', hint: 'Chỉ quét đúng 1 cột chứa khóa dò' },
        { key: 'return_array', label: 'Cột chứa kết quả trả về', placeholder: 'Sheet2!$A$2:$A$100', defaultValue: 'Sheet2!$A$2:$A$100', hint: 'Có thể nằm bên trái hoặc bên phải cột dò' },
        { key: 'if_not_found', label: 'Hiển thị nếu không thấy', placeholder: '"Không tìm thấy"', defaultValue: '"Không tìm thấy"', hint: 'Bỏ trống nếu muốn giữ mặc định' }
      ],
      build: function (v, sep) {
        const parts = [v.lookup_value, v.lookup_array, v.return_array];
        if (v.if_not_found && v.if_not_found.trim() !== '') {
          parts.push(v.if_not_found.trim());
        }
        return 'XLOOKUP(' + parts.join(sep + ' ') + ')';
      }
    },
    {
      id: 'index-match',
      name: 'INDEX + MATCH',
      group: 'Dò tìm & Tham chiếu',
      summary: 'Cặp hàm thay thế VLOOKUP trên mọi phiên bản Excel cũ, cho phép dò ngược từ phải sang trái và không bị hỏng khi chèn thêm cột.',
      version: 'Mọi phiên bản Excel',
      exampleResult: 'Dò ngược không cần Excel 365',
      params: [
        { key: 'return_col', label: 'Cột lấy kết quả', placeholder: '$A$2:$A$100', defaultValue: '$A$2:$A$100', hint: 'Vùng cột muốn trả về giá trị' },
        { key: 'lookup_value', label: 'Giá trị cần tìm', placeholder: 'E2', defaultValue: 'E2', hint: 'Ô chứa khóa dò' },
        { key: 'lookup_col', label: 'Cột chứa khóa dò', placeholder: '$C$2:$C$100', defaultValue: '$C$2:$C$100', hint: 'Cùng số hàng với cột lấy kết quả' }
      ],
      build: function (v, sep) {
        return 'INDEX(' + v.return_col + sep + ' MATCH(' + v.lookup_value + sep + ' ' + v.lookup_col + sep + ' 0))';
      }
    },
    {
      id: 'sumif',
      name: 'SUMIF',
      group: 'Tính tổng & Đếm có điều kiện',
      summary: 'Tính tổng các ô thỏa mãn 1 điều kiện duy nhất (ví dụ: tổng doanh thu của riêng 1 sản phẩm).',
      version: 'Mọi phiên bản Excel',
      exampleResult: 'Tính tổng tiền theo tên phòng ban hoặc mã hàng',
      params: [
        { key: 'range', label: 'Vùng chứa điều kiện', placeholder: '$B$2:$B$100', defaultValue: '$B$2:$B$100', hint: 'Cột chứa tên phòng ban / mã sản phẩm' },
        { key: 'criteria', label: 'Điều kiện lọc', placeholder: '"Kinh doanh"', defaultValue: '"Kinh doanh"', hint: 'Chữ đặt trong ngoặc kép "..." hoặc trỏ ô như F2; có thể dùng ">1000"' },
        { key: 'sum_range', label: 'Vùng cần tính tổng', placeholder: '$D$2:$D$100', defaultValue: '$D$2:$D$100', hint: 'Cột chứa số tiền / số lượng' }
      ],
      build: function (v, sep) {
        return 'SUMIF(' + v.range + sep + ' ' + v.criteria + sep + ' ' + v.sum_range + ')';
      }
    },
    {
      id: 'sumifs',
      name: 'SUMIFS',
      group: 'Tính tổng & Đếm có điều kiện',
      summary: 'Tính tổng thỏa mãn đồng thời NHIỀU điều kiện (ví dụ: tổng doanh thu theo cả Nhân viên VÀ Tháng).',
      version: 'Mọi phiên bản Excel',
      exampleResult: 'Báo cáo doanh thu theo nhiều tiêu chí cùng lúc',
      params: [
        { key: 'sum_range', label: 'Vùng cần tính tổng (đặt ĐẦU TIÊN)', placeholder: '$D$2:$D$100', defaultValue: '$D$2:$D$100', hint: 'Khác SUMIF: vùng tính tổng trong SUMIFS đứng đầu tiên' },
        { key: 'crit_range1', label: 'Vùng điều kiện 1', placeholder: '$B$2:$B$100', defaultValue: '$B$2:$B$100', hint: 'Ví dụ cột Phòng ban' },
        { key: 'crit1', label: 'Điều kiện 1', placeholder: 'F2', defaultValue: 'F2', hint: 'Ô hoặc chuỗi điều kiện 1' },
        { key: 'crit_range2', label: 'Vùng điều kiện 2', placeholder: '$C$2:$C$100', defaultValue: '$C$2:$C$100', hint: 'Ví dụ cột Tháng' },
        { key: 'crit2', label: 'Điều kiện 2', placeholder: '"Tháng 5"', defaultValue: '"Tháng 5"', hint: 'Ô hoặc chuỗi điều kiện 2' }
      ],
      build: function (v, sep) {
        return 'SUMIFS(' + v.sum_range + sep + ' ' + v.crit_range1 + sep + ' ' + v.crit1 + sep + ' ' + v.crit_range2 + sep + ' ' + v.crit2 + ')';
      }
    },
    {
      id: 'countif',
      name: 'COUNTIF',
      group: 'Tính tổng & Đếm có điều kiện',
      summary: 'Đếm số lượng ô thỏa mãn 1 điều kiện (ví dụ: đếm số nhân viên đạt KPI hoặc kiểm tra dữ liệu trùng).',
      version: 'Mọi phiên bản Excel',
      exampleResult: 'Đếm số đơn hàng "Hoàn thành" hoặc đếm ô > 8',
      params: [
        { key: 'range', label: 'Vùng cần đếm', placeholder: '$C$2:$C$100', defaultValue: '$C$2:$C$100', hint: 'Cột dữ liệu cần kiểm tra' },
        { key: 'criteria', label: 'Điều kiện đếm', placeholder: '"Hoàn thành"', defaultValue: '"Hoàn thành"', hint: 'Ví dụ: "Hoàn thành", ">=5", hoặc ô E2' }
      ],
      build: function (v, sep) {
        return 'COUNTIF(' + v.range + sep + ' ' + v.criteria + ')';
      }
    },
    {
      id: 'countifs',
      name: 'COUNTIFS',
      group: 'Tính tổng & Đếm có điều kiện',
      summary: 'Đếm số dòng thỏa mãn đồng thời nhiều điều kiện khác nhau.',
      version: 'Mọi phiên bản Excel',
      exampleResult: 'Đếm số sinh viên Lớp A có điểm >= 8',
      params: [
        { key: 'range1', label: 'Vùng điều kiện 1', placeholder: '$B$2:$B$100', defaultValue: '$B$2:$B$100', hint: 'Ví dụ cột Lớp / Phòng ban' },
        { key: 'crit1', label: 'Điều kiện 1', placeholder: '"Lớp A"', defaultValue: '"Lớp A"', hint: 'Giá trị cần lọc 1' },
        { key: 'range2', label: 'Vùng điều kiện 2', placeholder: '$D$2:$D$100', defaultValue: '$D$2:$D$100', hint: 'Ví dụ cột Điểm / Doanh số' },
        { key: 'crit2', label: 'Điều kiện 2', placeholder: '">=8"', defaultValue: '">=8"', hint: 'Phép so sánh phải đặt trong ngoặc kép' }
      ],
      build: function (v, sep) {
        return 'COUNTIFS(' + v.range1 + sep + ' ' + v.crit1 + sep + ' ' + v.range2 + sep + ' ' + v.crit2 + ')';
      }
    },
    {
      id: 'if',
      name: 'IF',
      group: 'Logic & Xử lý lỗi',
      summary: 'Kiểm tra một điều kiện: nếu Đúng trả về giá trị 1, nếu Sai trả về giá trị 2.',
      version: 'Mọi phiên bản Excel',
      exampleResult: 'Xếp loại Đạt / Không đạt, tính thưởng theo doanh số',
      params: [
        { key: 'logical_test', label: 'Điều kiện kiểm tra', placeholder: 'C2>=5', defaultValue: 'C2>=5', hint: 'Dùng =, >, <, >=, <=, <> (khác)' },
        { key: 'value_if_true', label: 'Kết quả nếu ĐÚNG', placeholder: '"Đạt"', defaultValue: '"Đạt"', hint: 'Chữ nhớ đặt trong ngoặc kép "..."' },
        { key: 'value_if_false', label: 'Kết quả nếu SAI', placeholder: '"Chưa đạt"', defaultValue: '"Chưa đạt"', hint: 'Có thể là chữ, số hoặc 1 công thức khác' }
      ],
      build: function (v, sep) {
        return 'IF(' + v.logical_test + sep + ' ' + v.value_if_true + sep + ' ' + v.value_if_false + ')';
      }
    },
    {
      id: 'iferror',
      name: 'IFERROR',
      group: 'Logic & Xử lý lỗi',
      summary: 'Bắt mọi lỗi công thức (#N/A, #DIV/0!, #VALUE!...) và thay bằng kết quả gọn đẹp (số 0, ô trống "" hoặc thông báo).',
      version: 'Mọi phiên bản Excel',
      exampleResult: 'Chống lỗi #DIV/0! khi chia tỷ lệ hoặc #N/A khi dò tìm',
      params: [
        { key: 'value', label: 'Biểu thức / Công thức gốc', placeholder: 'A2/B2', defaultValue: 'A2/B2', hint: 'Không cần gõ dấu = ở đây' },
        { key: 'value_if_error', label: 'Giá trị thay thế khi lỗi', placeholder: '0', defaultValue: '0', hint: 'Nhập "" để để trống, 0 để hiện số 0, hoặc "Không có"' }
      ],
      build: function (v, sep) {
        return 'IFERROR(' + v.value + sep + ' ' + v.value_if_error + ')';
      }
    },
    {
      id: 'mid-text',
      name: 'LEFT / RIGHT / MID',
      group: 'Xử lý chuỗi văn bản',
      summary: 'Trích xuất một phần ký tự từ bên trái, bên phải hoặc ở giữa chuỗi (mã hàng, mã tỉnh, số hóa đơn).',
      version: 'Mọi phiên bản Excel',
      exampleResult: 'Lấy 3 ký tự đầu hoặc lấy đoạn mã ở giữa chuỗi',
      params: [
        { key: 'func', label: 'Hàm muốn dùng', type: 'select', defaultValue: 'LEFT', options: [
          { value: 'LEFT', label: 'LEFT — Lấy từ bên trái' },
          { value: 'RIGHT', label: 'RIGHT — Lấy từ bên phải' },
          { value: 'MID', label: 'MID — Lấy từ vị trí ở giữa' }
        ]},
        { key: 'text', label: 'Ô chứa chuỗi', placeholder: 'A2', defaultValue: 'A2', hint: 'Ô chứa văn bản gốc' },
        { key: 'start_num', label: 'Vị trí bắt đầu (chỉ dùng cho MID)', placeholder: '4', defaultValue: '4', hint: 'Ký tự đầu tiên là vị trí 1 (bỏ qua nếu dùng LEFT/RIGHT)' },
        { key: 'num_chars', label: 'Số ký tự cần lấy', placeholder: '3', defaultValue: '3', hint: 'Số lượng ký tự muốn cắt ra' }
      ],
      build: function (v, sep) {
        if (v.func === 'MID') {
          return 'MID(' + v.text + sep + ' ' + v.start_num + sep + ' ' + v.num_chars + ')';
        }
        return v.func + '(' + v.text + sep + ' ' + v.num_chars + ')';
      }
    },
    {
      id: 'textjoin',
      name: 'TEXTJOIN',
      group: 'Xử lý chuỗi văn bản',
      summary: 'Ghép nhiều ô thành 1 chuỗi duy nhất có dấu phân cách và tự động bỏ qua các ô trống.',
      version: 'Excel 2019 / 2021 / Microsoft 365',
      exampleResult: 'Ghép Họ + Tên đệm + Tên hoặc ghép địa chỉ đầy đủ',
      params: [
        { key: 'delimiter', label: 'Ký tự nối ở giữa', placeholder: '", "', defaultValue: '", "', hint: 'Ví dụ " " (dấu cách), ", " hoặc " - "' },
        { key: 'ignore_empty', label: 'Bỏ qua ô trống?', type: 'select', defaultValue: 'TRUE', options: [
          { value: 'TRUE', label: 'TRUE — Tự bỏ qua ô trống (Khuyên dùng)' },
          { value: 'FALSE', label: 'FALSE — Giữ cả ô trống' }
        ]},
        { key: 'range', label: 'Vùng ô cần ghép', placeholder: 'A2:D2', defaultValue: 'A2:D2', hint: 'Có thể chọn cả dãy ô như A2:D2' }
      ],
      build: function (v, sep) {
        return 'TEXTJOIN(' + v.delimiter + sep + ' ' + v.ignore_empty + sep + ' ' + v.range + ')';
      }
    },
    {
      id: 'datedif',
      name: 'DATEDIF',
      group: 'Ngày tháng & Thời gian',
      summary: 'Tính chính xác số Năm (tuổi, thâm niên), số Tháng hoặc số Ngày giữa 2 mốc thời gian.',
      version: 'Mọi phiên bản Excel',
      exampleResult: 'Tính tuổi từ ngày sinh hoặc tính thâm niên công tác',
      params: [
        { key: 'start_date', label: 'Ngày bắt đầu (ví dụ Ngày sinh)', placeholder: 'B2', defaultValue: 'B2', hint: 'Ô chứa ngày cũ hơn' },
        { key: 'end_date', label: 'Ngày kết thúc', placeholder: 'TODAY()', defaultValue: 'TODAY()', hint: 'Dùng TODAY() để lấy ngày hôm nay' },
        { key: 'unit', label: 'Đơn vị kết quả', type: 'select', defaultValue: '"Y"', options: [
          { value: '"Y"', label: '"Y" — Số năm tròn (Tuổi / Thâm niên)' },
          { value: '"M"', label: '"M" — Tổng số tháng tròn' },
          { value: '"D"', label: '"D" — Tổng số ngày' },
          { value: '"YM"', label: '"YM" — Số tháng lẻ sau khi trừ năm' }
        ]}
      ],
      build: function (v, sep) {
        return 'DATEDIF(' + v.start_date + sep + ' ' + v.end_date + sep + ' ' + v.unit + ')';
      }
    }
  ];

  const EXCEL_ERRORS = [
    {
      code: '#N/A',
      meaning: 'Không tìm thấy giá trị phù hợp (Not Available)',
      causes: 'Sai kiểu dữ liệu (Số vs Text), dư dấu cách thừa, quên cố định $ bảng dò, hoặc giá trị thực sự không có.',
      quickFix: 'Kiểm tra TRIM(), cố định $ bằng F4, hoặc bọc IFERROR(..., "").',
      guideId: 'excel-error-na'
    },
    {
      code: '#REF!',
      meaning: 'Tham chiếu ô không hợp lệ (Reference Error)',
      causes: 'Bạn vừa xóa hàng, cột hoặc Sheet mà công thức đang trỏ tới.',
      quickFix: 'Nhấn Ctrl + Z ngay nếu mới xóa, hoặc sửa lại vùng tham chiếu trong công thức.',
      guideId: 'excel-error-common'
    },
    {
      code: '#VALUE!',
      meaning: 'Sai kiểu dữ liệu trong phép tính',
      causes: 'Thực hiện phép cộng/trừ/nhân/chia giữa Số và Chữ (hoặc ô chứa dấu cách).',
      quickFix: 'Kiểm tra các ô đầu vào; thay A1+B1 bằng SUM(A1,B1) để bỏ qua chữ.',
      guideId: 'excel-error-common'
    },
    {
      code: '#NAME?',
      meaning: 'Excel không nhận diện được tên hàm hoặc tên vùng',
      causes: 'Gõ sai chính tả tên hàm, quên dấu ngoặc kép "" quanh chữ, hoặc dùng hàm mới (XLOOKUP) trên Excel cũ.',
      quickFix: 'Kiểm tra lại tên hàm và đảm bảo mọi chuỗi văn bản nằm trong ngoặc kép "...".',
      guideId: 'excel-error-common'
    },
    {
      code: '#DIV/0!',
      meaning: 'Phép chia cho số 0 hoặc ô trống',
      causes: 'Mẫu số trong phép chia đang bằng 0 hoặc chưa nhập dữ liệu.',
      quickFix: 'Bọc công thức bằng =IFERROR(A2/B2, 0).',
      guideId: 'excel-error-common'
    },
    {
      code: '#NUM!',
      meaning: 'Giá trị số không hợp lệ trong phép toán',
      causes: 'Tính căn bậc hai số âm, ngày bắt đầu lớn hơn ngày kết thúc trong DATEDIF, hoặc số quá lớn.',
      quickFix: 'Kiểm tra lại thứ tự ngày tháng hoặc giá trị đầu vào của hàm toán học.',
      guideId: 'excel-error-common'
    },
    {
      code: '#SPILL!',
      meaning: 'Vùng tràn kết quả của hàm mảng bị chắn',
      causes: 'Hàm mảng động (XLOOKUP, UNIQUE, FILTER) cần trả về nhiều ô nhưng ô bên dưới đang có chữ chắn đường.',
      quickFix: 'Xóa sạch dữ liệu trong vùng khung nét đứt màu xanh bên dưới công thức.',
      guideId: 'excel-error-common'
    },
    {
      code: '#####',
      meaning: 'Cột quá hẹp hoặc ngày giờ bị âm',
      causes: 'Độ rộng cột không đủ hiển thị toàn bộ con số / ngày tháng dài.',
      quickFix: 'Nhấp đúp vào đường biên bên phải tiêu đề cột để tự giãn vừa khít.',
      guideId: 'excel-hash-and-leading-zero'
    }
  ];

  root.OfficeHelperData = root.OfficeHelperData || {};
  root.OfficeHelperData.formulas = EXCEL_FORMULAS;
  root.OfficeHelperData.excelErrors = EXCEL_ERRORS;
  if (typeof module !== 'undefined' && module.exports) {
    module.exports = { EXCEL_FORMULAS, EXCEL_ERRORS };
  }
})(typeof window !== 'undefined' ? window : globalThis);
