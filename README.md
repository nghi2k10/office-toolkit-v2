# Office Helper & Chuẩn hóa Word Tự động (GitHub Pages + Pyodide)

Công cụ Web All-in-One hỗ trợ **Microsoft Word, Excel & PowerPoint**, chạy hoàn toàn phía trình duyệt (không cần backend server, bảo mật 100% vì file Word xử lý ngay trên máy người dùng):

1. **Tra cứu hướng dẫn thao tác (56 hướng dẫn Word · Excel · PowerPoint)**: Tìm kiếm tiếng Việt không dấu, từ đồng nghĩa, mã lỗi, kèm checklist từng bước và đường dẫn menu.
2. **⚡ Công thức & Lỗi Excel**: Lắp công thức trực quan (`VLOOKUP`, `XLOOKUP`, `SUMIFS`, `IF`...), chuyển nhanh dấu `,` / `;`, bọc `IFERROR` và giải mã 8 mã lỗi `#...`.
3. **🛠️ Chuẩn hóa Word Tự động (`.docx`)**: Chạy thẳng Python (`word_formatter.py` + `python-docx` + `lxml`) ngay trong trình duyệt qua **Pyodide WebAssembly** — kiểm tra lỗi & chuẩn hóa theo Nghị định 30/2020/NĐ-CP hoặc Luận văn Bộ GD&ĐT.

---

## Cách đưa lên GitHub Pages miễn phí (2 phút có link gửi mọi người)

1. Tạo một Repository mới trên GitHub (chọn **Public**), ví dụ đặt tên `office-toolkit`.
2. Tải toàn bộ các file & thư mục **bên trong thư mục `office-helper/`** (`index.html`, `css/`, `data/`, `js/`, `py/`) lên nhánh `main` của Repository đó.
3. Vào **Settings** → **Pages** (cột trái):
   - Mục **Source**: chọn `Deploy from a branch`.
   - Mục **Branch**: chọn `main` và thư mục `/ (root)` → bấm **Save**.
4. Đợi 1–2 phút, GitHub sẽ cấp đường link dạng `https://<ten-github-cua-ban>.github.io/office-toolkit/`.
5. Gửi link đó cho bất kỳ ai — chỉ cần bấm mở là dùng được ngay trên mọi máy tính!

---

## Cách chạy thử trên máy cá nhân (Local)

- **Đầy đủ 3 tính năng (gồm cả Chuẩn hóa Word Pyodide)**: Nhấp đúp `run_web_local.bat` (mở tại `http://localhost:8765`).
- **Chỉ tra cứu & công thức Excel (Offline 100% không cần mạng)**: Nhấp đúp `open_office_helper.bat` hoặc mở trực tiếp `index.html`.
