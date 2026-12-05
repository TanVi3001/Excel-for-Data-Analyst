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
├── assets/
│   └── snapshots/
├── .gitignore
└── README.md
```

---

## 📌 Chi tiết từng phần

### 1. [Adventure Works Inventory](./01-Adventure-Works-Inventory)

Workbook tồn kho xe đạp và phụ kiện gồm hai sheet, `ProductsA` và `Products`. Các trường chính gồm nhóm hàng, ngày nhập, sản phẩm, nhà cung cấp, đơn giá, tồn thực tế, lượng đang đặt và ngưỡng tái đặt hàng.

![Snapshot sheet Products, tô nổi hai dòng trùng nhau](./assets/snapshots/01-adventure-works.png)

- **Kiểm tra dữ liệu.** `ProductsA` có 151 dòng có dữ liệu. `Products` có 150 dòng, đã bỏ một dòng thiếu các trường mô tả. So theo cả 9 cột, `Products` có 129 tổ hợp giá trị khác nhau và còn 21 lượt lặp. Cần xác nhận đơn vị của mỗi dòng và khóa sản phẩm hoặc lô trước khi loại các bản ghi trùng.
- **Quyết định tồn kho.** Hai dòng 102–103 cùng ghi nhận `belt drives` tồn **0**, ngưỡng tái đặt **20** và đang đặt **70**. Mặt hàng cần theo dõi vì đã hết tồn thực tế. Trước khi đặt thêm, cần xác nhận đây có phải một đơn đang về được ghi hai lần và kiểm tra ngày dự kiến nhận hàng.

### 2. [PivotTable và case study L’Acier](./02-Pivot-Tables-and-LAcier-Case-Study)

#### Thực hành PivotTable

Workbook có 10 bài tập trên `Dataset_1` và `Dataset_2`, bao gồm tổng hợp theo khu vực, nhóm hàng và kênh bán, tính trung bình, Calculated Field cho biên lợi nhuận, nhóm thời gian theo tháng, tách báo cáo theo sản phẩm và dùng Slicer điều khiển PivotTable.

![Snapshot Pivot_1 và Pivot_2 với doanh thu theo khu vực và nhóm hàng](./assets/snapshots/02a-pivot-tables.png)

- **Theo khu vực.** Middle-East Asia dẫn đầu với **416.890**, chiếm **47,0%** tổng doanh thu **886.365** của `Dataset_1`.
- **Theo nhóm hàng.** Housing chiếm **68,4% doanh thu**, với **143 đơn vị**. Home Appliances dẫn đầu về số lượng (**284 đơn vị**) và có doanh thu **106.050**. Cần xem đồng thời doanh thu và số lượng vì thứ hạng giữa hai chỉ số khác nhau.
- **Biên lợi nhuận.** `Pivot_5` ghi nhận biên lợi nhuận chung **4,45%**. Cách tính ở cấp tổng hợp là `(SUM(Revenue) − SUM(Cost)) / SUM(Revenue)`. Housing có biên **2,26%**, thấp hơn mức chung dù dẫn đầu về doanh thu.

#### L’Acier · Phân tích khung giờ quảng cáo

![Snapshot dữ liệu sessions, conversions và conversion rate từ thứ Sáu đến Chủ nhật](./assets/snapshots/02b-lacier.png)

| Giờ | Sessions | Conversions | Tỷ lệ chuyển đổi |
| --- | ---: | ---: | ---: |
| 09:00 | 10.000 | 258 | 2,58% |
| 12:00 | 12.100 | 353 | 2,92% |
| 18:00 | 17.100 | 1.533 | 8,96% |
| 21:00 | 10.700 | 1.140 | 10,65% |
| **Tổng** | **49.900** | **3.284** | **6,58%** |

- **Khối lượng và tỷ lệ.** 18:00 mang về nhiều lượt đăng ký nhất. 21:00 có tỷ lệ chuyển đổi cao nhất khi gộp theo giờ. Riêng Chủ nhật, 18:00 đạt **384 lượt đăng ký trên 3.200 phiên (12%)**, còn 21:00 đạt **286 lượt trên 2.200 phiên (13%)**.
- **Cách tổng hợp.** Một số PivotTable trên sheet `Case study` dùng `Sum of Conversion Rate` và cho ra **172,5%** khi cộng các tỷ lệ từng dòng. Bảng trên tính lại bằng `SUM(Conversions) / SUM(Sessions)`, cho tỷ lệ chung **6,58%**.
- **Đề xuất thử nghiệm.** Ưu tiên thử tăng ngân sách ở 18:00 và 21:00, nhất là thứ Sáu đến Chủ nhật. Hai khung giờ này đóng góp **81,4%** lượt đăng ký trong dữ liệu. Theo dõi chi phí mỗi lượt đăng ký và số lượt đăng ký tăng thêm để quyết định có nên mở rộng, vì dữ liệu hiện có gồm lượt truy cập và lượt đăng ký.

### 3. [Excel Macros và VBA](./03-Excel-Macros-VBA)

Workbook `.xlsm` có bốn sheet `Finance`, `Sales`, `Marketing` và `Procurement`. Mỗi sheet có một Excel Table và một biểu đồ cột lưu sẵn cho hai chỉ số của bộ phận.

![Snapshot bảng Finance và biểu đồ dẫn xuất từ hai chuỗi Labour cost và Revenue](./assets/snapshots/03-excel-macro.png)

- **Macro thực hiện gì.** Theo mã `Module1.Macro2`, macro lấy Excel Table đầu tiên trên sheet đang mở, dùng cột đầu làm nhãn trục ngang cho hai chuỗi của biểu đồ đầu tiên, rồi định dạng hai cột số theo mẫu `#,##0`.
- **Điểm cần chỉnh trước khi dùng lặp lại.** Mã có hai lệnh `AddChart2` và mỗi lần chạy sẽ thêm biểu đồ mới nếu chạy thành công. Để chuẩn hóa báo cáo, nên xác định bảng theo tên và cập nhật một biểu đồ có tên cố định. Cột `Month` cũng nên đổi thành `Date` nếu mỗi dòng thực sự đại diện cho một ngày, như các giá trị **01–10/01/2026** trong file.

### 4. [Case study Coffee House](./04-Case-Study-Coffee-House)

Bài tập đặt vấn đề doanh thu giảm khoảng **12% trong 6 tháng** tại chuỗi **12 cửa hàng ở TP.HCM**. Báo cáo đề xuất phỏng vấn các bên liên quan, thu thập dữ liệu POS, khảo sát và thông tin thành viên, cùng kế hoạch theo dõi sau triển khai.

![Dashboard sản phẩm và tồn kho mô phỏng trong báo cáo Coffee House](./assets/snapshots/04-coffee-house.png)

- **Dashboard minh họa.** Thiết kế theo dõi tỷ trọng doanh thu theo nhóm sản phẩm, top sản phẩm, vòng quay tồn kho, tỷ lệ hết hàng, xu hướng tiêu thụ và cảnh báo nhập hàng. Các số trong ảnh là dữ liệu minh họa của bài tập.
- **Khoanh vùng nguyên nhân.** Tách doanh thu thành **số đơn × giá trị trung bình mỗi đơn** theo tháng và chi nhánh. Sau đó đối chiếu với tỷ lệ khách quay lại, nhóm sản phẩm và các đợt khuyến mãi để xác định giả thuyết cần kiểm tra.
- **Đo sau triển khai.** So sánh doanh thu, số đơn, khách quay lại và chi phí khuyến mãi qua các kỳ tương đương trong **3–6 tháng**. Nếu triển khai thử ở một số chi nhánh, dùng nhóm cửa hàng tương đồng để đối chiếu.

*Các snapshot Excel được kết xuất từ dữ liệu và vùng ô trong workbook. Ảnh Coffee House lấy trực tiếp từ báo cáo Word.*

---

## 🛠️ Công cụ sử dụng
- **Microsoft Excel** (Pivot Table, Calculated Field, Slicer, Timeline, Macro/VBA)
- **Microsoft Word** (Báo cáo Case Study & Thiết kế Dashboard)
