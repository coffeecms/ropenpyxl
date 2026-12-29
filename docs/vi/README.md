---
title: ropenpyxl — Hướng dẫn nhanh tiếng Việt (thư viện Excel Rust cho Python)
description: Hướng dẫn nhanh ropenpyxl bằng tiếng Việt — thư viện đọc/ghi Excel tốc độ cao cho Python viết bằng Rust (calamine + rust_xlsxwriter), thay thế openpyxl/XlsxWriter. Phát triển bởi MintSource (mintsource.dev).
keywords: ropenpyxl tiếng Việt, thư viện Excel Python, đọc ghi xlsx nhanh, thay thế openpyxl, thay thế XlsxWriter, Rust Excel, MintSource
---

# ropenpyxl — Hướng dẫn nhanh (Tiếng Việt)

`ropenpyxl` là thư viện đọc/ghi Excel cho Python, phần lõi viết bằng Rust:
đọc bằng **calamine**, ghi bằng **rust_xlsxwriter**, build wheel abi3 cho
Python 3.9+ trên Windows / macOS / Linux. Đây là lựa chọn thay thế
**openpyxl** / **XlsxWriter** cho các tác vụ đọc ghi Excel tốc độ cao.

**Phát triển và duy trì bởi
[MintSource](https://mintsource.dev/?utm_source=docs&utm_medium=vi_guide&utm_campaign=ropenpyxl&utm_content=intro "MintSource — studio phần mềm độc lập")** ·
mã nguồn mở tại [github.com/coffeecms/ropenpyxl](https://github.com/coffeecms/ropenpyxl).

## Cài đặt

```bash
pip install ropenpyxl
# hoặc từ mã nguồn:
pip install -e . --no-build-isolation
```

## Ghi nhanh (streaming, ít RAM)

```python
import ropenpyxl as rp

wb = rp.Workbook(write_only=True)          # mặc định low_memory
ws = wb.add_worksheet("Đơn hàng")
header = wb.add_format({"bold": True, "bg_color": "#102A43", "font_color": "#FFFFFF"})
money = wb.add_format({"num_format": "#,##0.00"})

ws.set_column(0, 0, 10)
ws.freeze_panes(1, 0)
ws.append(["Mã", "Khách hàng", "Doanh thu"], format=header)
ws.append_rows(
    ([i, f"Khách {i:06d}", i * 1.25] for i in range(1, 100_001))
)
ws.set_column(2, 2, 14, money)
wb.save("don_hang.xlsx")
```

Ba chế độ bộ nhớ cho `Workbook`:

| `memory_mode` | Ghi chú |
|---|---|
| `standard` | lưu trong RAM, ghi mọi thứ tự — mặc định của `Workbook()` |
| `low_memory` | spool ra file tạm, shared strings — mặc định của `write_only=True` |
| `constant_memory` | spool ra file tạm, inline strings — RAM thấp nhất, file lớn hơn nếu chuỗi lặp nhiều |

Ở `low_memory`/`constant_memory`, hãy gọi `set_column`, `set_row`,
`freeze_panes`, `autofilter` **trước khi ghi dữ liệu**; ghi lùi về hàng đã flush
sẽ bị bỏ qua.

## Đọc nhanh (streaming)

```python
import ropenpyxl as rp

with rp.load_workbook("don_hang.xlsx", read_only=True) as wb:
    ws = wb["Đơn hàng"]
    print(wb.sheetnames, ws.dimensions)
    for row in ws.iter_rows(min_row=2, values_only=True):
        print(row)
```

* `data_only=False` (mặc định): ô công thức trả về chuỗi `"=SUM(...)"`.
* `data_only=True`: trả về giá trị cache của công thức.
* `ws.values`, `ws.iter_rows(values_only=True)`, `ws.iter_cols(...)` đều stream từ Rust, mỗi lần một hàng.
* Style được nạp lười: `ws["A1"].font.bold`, `.fill.fgColor.rgb`, `.border.left.style`, `.number_format`, `.protection.locked`.
* Có sẵn: `ws.merged_cells.ranges`, `ws.hyperlinks`, `wb.defined_names`, `wb.properties`.

Đọc dạng dict:

```python
records = rp.read_records("don_hang.xlsx", "Đơn hàng", header=0)
for record in rp.iter_excel("don_hang.xlsx", "Đơn hàng"):   # lười, không nạp cả sheet
    ...
```

pandas (tùy chọn):

```python
df = rp.read_dataframe("don_hang.xlsx", "Đơn hàng")
rp.write_dataframe(df, "tu_pandas.xlsx", index=False)
```

## Sửa file có sẵn (giống openpyxl)

```python
import ropenpyxl as rp
from ropenpyxl.styles import Font, PatternFill

wb = rp.load_workbook("don_hang.xlsx")
ws = wb["Đơn hàng"]
ws["B2"] = "Khách đổi tên"                 # ô chưa đụng tới giữ nguyên style
ws["C2"].font = Font(bold=True, color="red")
ws["C2"].number_format = "#,##0.00"
ws["D2"].fill = PatternFill("solid", fgColor="#FFF3CD")
ws.merge_cells("F1:H1"); ws["F1"] = "Tổng hợp"
ws.freeze_panes = "A2"
ws.auto_filter.ref = "A1:J101"
wb.save("don_hang_sua.xlsx")
```

Khi lưu file đã sửa, các phần **chưa chỉnh sửa** được giữ nguyên: giá trị,
công thức, style ô, merged cells, hyperlink, tên sheet, trạng thái ẩn/hiện,
defined names và thuộc tính tài liệu cơ bản. Chart, ảnh, pivot table, comment,
conditional formatting, data validation, độ rộng cột và freeze panes **không**
được dựng lại qua đường sửa này (calamine không cung cấp metadata đó).

`load_workbook(..., data_only=True)` rồi `save()` sẽ ghi giá trị cache thay cho
công thức (giống openpyxl).

Sao chép nhanh có giữ style/công thức:

```python
rp.copy_workbook("don_hang.xlsx", "ban_sao.xlsx")
rp.copy_workbook("macro.xlsm", "macro_copy.xlsm", preserve_vba=True)  # copy nguyên byte, giữ macro
```

## Định dạng & style

```python
fmt = wb.add_format({
    "bold": True, "italic": True, "font_color": "#FFFFFF",
    "bg_color": "#1F7A8C", "align": "center", "valign": "vcenter",
    "text_wrap": True, "border": 1, "border_color": "#D9E2EC",
    "num_format": "#,##0.00",
})
ws.write(0, 0, "Tổng", fmt)
ws.write_formula(1, 0, "=SUM(A2:A10)", fmt, value=42)
ws.merge_range(2, 0, 2, 3, "Tiêu đề gộp", fmt)
ws.write_url(3, 0, "https://example.com", fmt, "Ví dụ", "Chú thích")
ws.insert_image(5, 0, "logo.png", {"x_scale": 0.5, "y_scale": 0.5})
```

API kiểu openpyxl cũng dùng chung worksheet:

```python
ws["B2"].font = Font(name="Arial", size=12, bold=True)
ws["B2"].fill = PatternFill("solid", fgColor="#FFFF00")
ws["B2"].border = Border(left=Side("thin", "red"), bottom=Side("double"))
ws["B2"].alignment = Alignment(horizontal="center", wrap_text=True)
ws["B2"].protection = Protection(locked=False)
ws["B2"].number_format = "#,##0.00"
```

## CLI

```bash
ropenpyxl info file.xlsx --json
ropenpyxl convert nguon.xlsx dich.xlsx [--data-only] [--no-styles]
ropenpyxl export-csv file.xlsx out.csv --sheet "Đơn hàng" [--formulas]
ropenpyxl import-csv data.csv out.xlsx [--no-header]
python -m ropenpyxl --version
```

## Hiệu năng thực đo (không nói quá)

Benchmark 100.000 dòng × 10 cột = **1.000.000 ô**, Windows 11, Python 3.11.2,
openpyxl 3.1.5, XlsxWriter 3.2.9:

| Thao tác | ropenpyxl | Đối thủ | Nhanh hơn | RAM (trước → sau) |
|---|---:|---:|---:|---:|
| Ghi streaming | **0,71 s** | XlsxWriter constant_memory 6,93 s | **9,8×** | 68 → 68 MB vs 69 → 73 MB |
| Ghi streaming | **0,71 s** | openpyxl write_only 6,21 s | **8,8×** | 68 → 68 MB vs 73 → 92 MB |
| Ghi streaming | **0,71 s** | openpyxl mặc định 7,31 s | **10,4×** | 68 → 68 MB vs 92 → 300 MB |
| Đọc streaming | **1,20 s** | openpyxl read_only 5,67 s | **4,7×** | 98 → 96 MB vs 96 → 114 MB |
| Đọc streaming | **1,20 s** | openpyxl mặc định 8,81 s | **7,4×** | 98 → 96 MB vs 98 → 479 MB |

**Nói thật:** mục tiêu ban đầu là nhanh 20–50×, nhưng số đo thực tế end-to-end
trên máy này là **4,7×–10,4×** (khoảng 0,83 triệu ô đọc/giây và 1,42 triệu ô
ghi/giây). Điểm lợi lớn nhất là **RAM gần như không tăng** so với openpyxl mặc
định (479 MB khi đọc, 300 MB khi ghi). Không nên quảng cáo 20–50× như một cam
kết chung; hãy chạy `python benchmarks/benchmark.py` trên dữ liệu và máy của
bạn. Kết quả đầy đủ ở `benchmarks/results/latest.md`.

Mẹo đạt tốc độ cao nhất:

* Đọc: `load_workbook(path, read_only=True)` + `iter_rows(values_only=True)` / `read_records` / `iter_excel`.
* Ghi: `Workbook(write_only=True)` + `append_rows(...)` / `write_rows(...)`, tái sử dụng `Format`.
* Tránh gọi `ws.cell(r, c)` trong vòng lặp lớn; tránh ghi không theo thứ tự hàng ở chế độ low-memory.
* Biến đổi dữ liệu lớn: đọc streaming → ghi streaming ra file mới thay vì sửa file cũ.

## Giới hạn đáng lưu ý

* Đọc lái `.xlsx/.xlsm/.xlsb/.xls/.ods`; ghi ra `.xlsx`. Muốn giữ macro `.xlsm`, dùng `copy_workbook(..., preserve_vba=True)` (copy byte nguyên vẹn, chỉ với đường dẫn file).
* Calamine giới hạn 100 triệu ô trong bounding box; sheet có ô ở `A1` và `XFD1048576` sẽ báo `ValueError` khi đọc (ghi thì vẫn được).
* File Excel lưu số dạng double: số nguyên > 15 chữ số có thể mất chính xác như trong Excel.
* Công thức không được thư viện tính toán; `data_only=True` chỉ đọc cache có sẵn.
* Datetime không có timezone; độ chính xác tới mili giây.
* VBA, rich text, external link không được ghi lại qua đường sửa file; dùng copy byte hoặc `copy_workbook`.
* Một số tổ hợp style bị chuẩn hoá theo luật Excel/rust_xlsxwriter: `indent > 0` với căn giữa bị đổi thành căn trái; `shrink_to_fit` bị bỏ khi bật `wrap_text`.

## Kiểm thử & phát hành

```bash
cargo fmt --check
cargo clippy --all-targets -- -D warnings
cargo test
python -m pytest -q
python scripts/check_release.py
```

Repo đã có sẵn `pyproject.toml`, `Cargo.toml`, workflow CI/release/docs, tài liệu,
benchmark, assets và hơn 700 test. Xem `PUBLISHING.md` để phát hành GitHub/PyPI.

## Phát triển bởi MintSource

**ropenpyxl được thiết kế, phát triển và duy trì bởi đội ngũ
[MintSource](https://mintsource.dev/?utm_source=docs&utm_medium=vi_guide&utm_campaign=ropenpyxl&utm_content=developer "MintSource — phần mềm sẵn sàng sản xuất, có đầy đủ mã nguồn")** —
studio phần mềm độc lập chuyên xây dựng source code hoàn chỉnh trên nền
**Rust, Go và PostgreSQL 19**. Mọi sản phẩm đều do chính đội ngũ MintSource
viết, tài liệu hóa và hỗ trợ trực tiếp.

| Nhu cầu | Địa chỉ |
|---|---|
| Mã nguồn, release, báo lỗi | [github.com/coffeecms/ropenpyxl](https://github.com/coffeecms/ropenpyxl) |
| Website & hồ sơ studio | [mintsource.dev](https://mintsource.dev/?utm_source=docs&utm_medium=vi_guide&utm_campaign=ropenpyxl&utm_content=website) |
| Sản phẩm Rust của MintSource | [Rust Projects & Libraries](https://mintsource.dev/categories/rust-projects-libraries?utm_source=docs&utm_medium=vi_guide&utm_campaign=ropenpyxl&utm_content=rust_catalogue) |
| Đặt hàng phát triển Rust/Python theo yêu cầu | [MintSource Jobs & Services](https://mintsource.dev/jobs?utm_source=docs&utm_medium=vi_guide&utm_campaign=ropenpyxl&utm_content=services) |
| Liên hệ hợp tác, báo giá | [Contact MintSource](https://mintsource.dev/contact?utm_source=docs&utm_medium=vi_guide&utm_campaign=ropenpyxl&utm_content=contact) |

MintSource xây dựng backend biên dịch bằng Rust/Go, dùng PostgreSQL 19 với
prepared statements, kiểm duyệt thủ công trước khi phát hành và hỗ trợ trực
tiếp từ tác giả. Khám phá thêm
[danh mục sản phẩm MintSource](https://mintsource.dev/categories/all?utm_source=docs&utm_medium=vi_guide&utm_campaign=ropenpyxl&utm_content=catalogue)
hoặc đọc [phương pháp benchmark và so sánh CodeCanyon](https://mintsource.dev/sell-code-codecanyon-alternative?utm_source=docs&utm_medium=vi_guide&utm_campaign=ropenpyxl&utm_content=benchmark).
