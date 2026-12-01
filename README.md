# Excel for Data Analyst 📊

Tổng hợp các bài tập thực hành, chuẩn hóa dữ liệu, Pivot Table, Macro/VBA và Case Study phân tích kinh doanh bằng **Microsoft Excel** trong lộ trình học **Data Analyst (VTI Academy - DASH 2609 HCM)**.

- **Tác giả:** Lê Tấn Vĩ
- **GitHub:** [@TanVi3001](https://github.com/TanVi3001)

---

## 📁 Cấu trúc Repository

```text
Excel-for-Data-Analyst/
├── 01-Adventure-Works-Inventory/
│   └── Adventure-Works-Inventory1(Raw data).xlsx
├── 02-Pivot-Tables-and-LAcier-Case-Study/
│   └── Analyze-Data-in-Excel-Using-Pivot-Tables_with_Pivot_Tasks_LeTanVi.xlsx
├── 03-Excel-Macros-VBA/
│   └── Data_Macro_LeTanVii.xlsm
├── 04-Case-Study-Coffee-House/
│   └── LeTanVi_NopBai_BaiTapBuoi2CaseStudy.docx
├── .gitignore
└── README.md
```

---

## 📌 Chi tiết từng phần

### 1. [01-Adventure-Works-Inventory](./01-Adventure-Works-Inventory)
- **File:** `Adventure-Works-Inventory1(Raw data).xlsx`
- **Nội dung:** Dữ liệu tồn kho thô (Raw Data) của hệ thống bán xe đạp & phụ kiện (*Frames, Tyres, Brake System, Gear Components, Saddles*) gồm các trường: `Category`, `Date Entered`, `Product Name`, `Supplier`, `Unit Price`, `Units In Stock`, `Units On Order`, `Reorder Level`, `Discontinued`.
- **Kỹ năng:** Làm sạch dữ liệu (Data Cleaning), xử lý bản ghi trùng lặp, chuẩn hóa định dạng và tính toán tổng hợp tồn kho.

### 2. [02-Pivot-Tables-and-LAcier-Case-Study](./02-Pivot-Tables-and-LAcier-Case-Study)
- **File:** `Analyze-Data-in-Excel-Using-Pivot-Tables_with_Pivot_Tasks_LeTanVi.xlsx`
- **Nội dung gồm 2 phần:**
  1. **Practice Tasks – Analyzing Data Using Pivot Tables (10 bài tập trên Dataset_1 & Dataset_2):**
     - Tổng hợp doanh thu (`Revenue`), chi phí (`Expenses`), số lượng (`Quantity`) theo `Region`, `Category`, `Sales Method`.
     - Tính giá trị trung bình (`Average of Rating`, `Average of Price per unit`, `Cost per unit`) bằng Value Field Settings.
     - Tạo **Calculated Field** tính `Profit Margin = (Revenue - Cost) / Revenue`.
     - Phân tích theo thời gian (Group Date theo Month + **Timeline**), tách sheet tự động bằng **Show Report Filter Pages**, và dùng **Slicer + Filter Connections** điều khiển nhiều Pivot Table cùng lúc.
  2. **Case Study: L'Acier – Tối ưu ngân sách quảng cáo:**
     - Phân tích dữ liệu `Sessions`, `Conversions`, `Conversion Rate` theo `Day of Week` và `Hour` (`09:00`, `12:00`, `18:00`, `21:00`).
     - **Insight & Đề xuất:** Đề xuất chuyển dịch ngân sách quảng cáo sang khung giờ **18:00–21:00**, đặc biệt từ **Thứ Sáu đến Chủ Nhật** (trong đó Chủ Nhật 18:00 đạt 3,200 sessions, 384 conversions, CR = 12%; Chủ Nhật 21:00 đạt CR cao nhất = 13%), đồng thời cắt giảm ở khung giờ 09:00–12:00 (đặc biệt Thứ Tư–Thứ Sáu chỉ đạt CR ~2%).

### 3. [03-Excel-Macros-VBA](./03-Excel-Macros-VBA)
- **File:** `Data_Macro_LeTanVii.xlsm`
- **Nội dung:** Workbook hỗ trợ Macro (`.xlsm`) thực hành tự động hóa thao tác lặp lại trong Excel bằng Macro / VBA để tăng tốc độ xử lý và chuẩn hóa báo cáo dữ liệu.

### 4. [04-Case-Study-Coffee-House](./04-Case-Study-Coffee-House)
- **File:** `LeTanVi_NopBai_BaiTapBuoi2CaseStudy.docx`
- **Nội dung:** Case Study **Coffee House – Tìm hiểu nguyên nhân doanh thu suy giảm 12% tại chuỗi 12 cửa hàng TP.HCM**:
  - Xác định mục tiêu dự án & các bên liên quan (*Quản lý khu vực, Quản lý chi nhánh, Nhân viên*) cùng bộ câu hỏi khai thác thông tin.
  - Đề xuất nguồn dữ liệu cần thu thập (POS, khảo sát hài lòng, thông tin thành viên, nhân khẩu học) và quy trình kiểm tra chất lượng dữ liệu.
  - Thiết kế **Dashboard sản phẩm & tồn kho** (KPI cards, Tỷ trọng doanh thu, Top 10 sản phẩm bán chạy, Tồn kho theo nhóm sản phẩm, Xu hướng tiêu thụ nguyên liệu, Boxplot phân bổ doanh thu theo chi nhánh, Cảnh báo tồn kho).
  - Rút ra **Business Insights**, **Business Recommendations** và kế hoạch theo dõi hiệu quả sau triển khai (3–6 tháng).

---

## 🛠️ Công cụ sử dụng
- **Microsoft Excel** (Pivot Table, Calculated Field, Slicer, Timeline, Macro/VBA)
- **Microsoft Word** (Báo cáo Case Study & Thiết kế Dashboard)
