# Báo cáo Đồ án Chuyên ngành – CoffeeFed Care

**Đề tài:** CoffeeFed Care – Nền tảng ứng dụng AI sàng lọc sức khỏe cây cà phê liên nông trại  
**Đơn vị:** Trường Đại học Bách khoa – ĐHQG TP.HCM | Khoa Khoa học và Kỹ thuật Máy tính  
**Học kỳ:** 261 (Năm học 2026–2027)  
**Giảng viên hướng dẫn:** PGS. TS. Võ Thị Ngọc Châu  

### Nhóm sinh viên thực hiện
| STT | Họ và tên | MSSV |
| :-: | :--- | :---: |
| 1 | Huỳnh Nhật Linh | 2311847 |
| 2 | Cao Thành Lộc | 2311942 |
| 3 | Đỗ Quang Long | 2311896 |

---

## Cấu trúc thư mục

```text
.
├── .github/workflows/
│   └── build-pdf.yml          # Workflow tự động biên dịch PDF khi push lên main
├── fonts/                     # Bộ font chuẩn (Times New Roman, Arial, Consolas) dùng chung cho CI/CD
├── images/                    # Hình ảnh minh họa phân theo từng chương
│   ├── logo_hcmut.png
│   ├── chuong3/
│   ├── chuong4/
│   └── chuong5/               # Phân chia theo activity, usecase, congnghe, kientruc, sitemap, sequence, database, api, uiux
├── section/                   # Nội dung từng phần/chương của báo cáo
│   ├── modau.tex              # Lời cam đoan, lời cảm ơn, tóm tắt
│   ├── viettat.tex            # Danh mục từ viết tắt
│   ├── chuong1.tex – chuong8.tex
│   ├── tailieuthamkhao.tex    # Tài liệu tham khảo (chuẩn IEEE)
│   └── phuluc.tex             # Phụ lục (mô tả chi tiết EERD)
├── tools/                     # Công cụ hỗ trợ chuyển đổi (tex2docx.py)
├── ke_hoach_datn_gantt.xlsx   # Kế hoạch triển khai Đồ án tốt nghiệp (Gantt)
└── main.tex                   # Tệp gốc tổng hợp và định dạng toàn báo cáo
```

---

## Hướng dẫn biên dịch cục bộ (Local)

Dự án sử dụng **XeLaTeX** (khuyến nghị cài đặt TeX Live hoặc MiKTeX).

### Cách 1: Dùng `latexmk` (khuyên dùng)
```bash
latexmk -xelatex -interaction=nonstopmode main.tex
```

### Cách 2: Dùng `xelatex` trực tiếp (chạy 2 lượt để cập nhật mục lục và tham chiếu)
```bash
xelatex -interaction=nonstopmode main.tex
xelatex -interaction=nonstopmode main.tex
```

Để dọn các tệp tạm sau khi biên dịch:
```bash
latexmk -c
```

---

## Tự động biên dịch trên GitHub Actions

Mỗi khi push lên nhánh `main` (hoặc chạy thủ công qua tab **Actions** → **Run workflow**), workflow [build-pdf.yml](.github/workflows/build-pdf.yml) sẽ tự động:
1. Nạp bộ font chuẩn từ thư mục `fonts/*.ttf` để bảo đảm bản PDF trên Linux (GitHub Actions) hiển thị giống hệt khi biên dịch trên Windows.
2. Biên dịch `main.tex` bằng `latexmk` với XeLaTeX.
3. Đính kèm tệp `main.pdf` mới nhất vào mục **Releases** (`latest`) của repository.
