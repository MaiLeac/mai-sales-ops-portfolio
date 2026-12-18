# AGENTS.md — Mai Sales Ops Portfolio

## Thư mục chuẩn & Đồng bộ Git
- **Thư mục làm việc:** `C:\Users\ACER\.gemini\antigravity\scratch\mai-sales-ops-portfolio`
- **Repo & nhánh chính:** `MaiLeac/mai-sales-ops-portfolio` · `main` (GitHub Pages: `https://maileac.github.io/mai-sales-ops-portfolio/`)
- **Kho skill dùng chung:** `MaiLeac/agent-skills` (`C:\Users\ACER\.agents\skills`)
- Đầu phiên chạy `git pull --ff-only origin main`; xong việc và qua kiểm tra thì `git push origin main`.

## Quy tắc cốt lõi
- **Tìm vàng.** So diff thật với Excel Lab, ghi trong commit cơ chế dùng/bỏ. Thử cùng SKU, sau 5 giây người xem có chỉ đúng thay đổi và lý do giữ Exception Hold không? Chưa thử với người thì ghi rõ.
UI sản phẩm mới → `design-director` phối hợp `research-first-uiux` và `taste-skill` trên cùng bản thử. So diff trên điện thoại khi tắt motion.
- **Trung thực dữ liệu:** không bịa thành tích hay số liệu; giữ nguyên tách biệt `Auto-correct` vs `Exception Hold` trong `js/data.js` và `js/excel-lab.js`.
- **Tài nguyên & Mockup:** tài nguyên sản phẩm lưu vào `assets/` hoặc `templates/`; mockup/screenshot đối chiếu lưu vào `design/`. Không để kẹt ở Desktop hay thư mục tạm.
- **Tiết kiệm token:** chỉ đọc file cần sửa; khi đổi lệnh kiểm tra hoặc đường dẫn chuẩn, cập nhật đồng bộ `AGENTS.md` và `README.md` trong cùng commit.

## Việc → File cần đọc
- Giao diện & cấu trúc trang: `index.html`, `styles.css`
- Điều phối, Hero chart & Motion: `js/main.js`
- Dữ liệu mô phỏng & luật DQA: `js/data.js`
- Kinh nghiệm, Excel Lab, Pipeline, Dashboard: `js/experience.js`, `js/excel-lab.js`, `js/pipeline.js`, `js/dashboard.js`
- Sinh file Excel mẫu: `build_templates.py` → `templates/`

## Kiểm tra trước khi commit
- Phục vụ tĩnh local (`python -m http.server 8765`) và kiểm tra desktop + mobile: 0 lỗi console, biểu đồ ECharts không đè nhãn, tương tác Excel Lab & Pipeline hoạt động, link tải `assets/` & `templates/` trả HTTP 200.
- Kiểm tra cú pháp JS nếu sửa script (`node --check js/*.js` nếu có Node).
