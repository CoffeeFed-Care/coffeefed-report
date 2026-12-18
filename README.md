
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
