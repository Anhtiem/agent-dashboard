# COD Linvol → Báo giá Midea

```
pip install openpyxl pymupdf
python cod_to_quote.py "ELV-xxxx - COD ....xlsm"
python cod_to_quote.py COD.xlsm --gia "FF1-FF4=541700000,P5=329500000" --loi-nhuan 10 -o BaoGia.xlsx
```

| Lấy tự động từ COD | Nhập tay (ô vàng, sheet "Tính giá") |
|---|---|
| Tên dự án, địa chỉ, ngày, số BG | Giá thiết bị Linvol (hoặc truyền `--gia`) |
| Danh sách thang, số lượng, mô tả | % lợi nhuận PPP (hoặc `--loi-nhuan`) |
| Toàn bộ thông số kỹ thuật (sheet Technical) | Giá lắp đặt bên thứ 3 nếu khác bảng COD |
| Giá lắp đặt (bảng InstallationCost ẩn trong COD) | |
| Ảnh cabin/COP/LOP/tay vịn (thư mục `anh/`) | |

- File báo giá lưu **cùng thư mục với file COD**, tên `BG-LINVOL-<dự án>-<ddmmyy>.xlsx`; muốn nơi khác thì thêm `-o "D:\BaoGia\ten.xlsx"`.
- Thêm `--bang-gia "<file giá sếp>.xls"`: tự lấy giá theo Project No. của COD (ngày mới nhất), ghép theo model + tải + tầng. `--tru-vat 8` nếu giá đã gồm VAT. Quy trình đầy đủ: `.claude/skills/bao-gia-linvol-cod/SKILL.md`.
- Thêm `--lap-dat-trong`: không tra giá lắp đặt từ COD, ô lắp đặt (vàng) để trống cho nhập tay.
- Thêm `--phuong-an`: lưu vào `Phuong_An\04_Du_an\<Mã DA>_<Tên>\03_Output\YYYYMMDD_Bao-gia-thang-may_<Mã DA>_vN.xlsx`. Mã DA lấy từ ô Project No. trong COD. Nếu đã có thư mục bắt đầu bằng mã đó thì dùng lại, chưa có thì tạo `01_Input`, `02_Checking`, `03_Output`. COD được chép vào `01_Input`; số `vN` tự tăng nên không ghi đè bản cũ. Thư mục gốc khác thì ghi `--phuong-an "D:\Phuong_An"`.
- `mau_bao_gia.xlsx`: mẫu (thư, logo, sheet chức năng P/F). Sửa mẫu là sửa mọi báo giá sau.
- Ảnh theo mã `<MÃ>.png`, tìm ở `Phuong_An\02_San_pham\Anh_thang\` trước, rồi `anh/` đóng gói sẵn (79 ảnh: cabin, COP, LOP, tay vịn, trần, sàn, đèn báo tầng từ catalogue Linvol V8 2025 và Midea Linvol 251215).
- Cập nhật ảnh nhanh, ngay trong tab "Lập COD" (bấm vào ô cần ảnh trước):
  - **Dán ảnh**: Win+Shift+S khoanh ảnh trên PDF/web rồi bấm Dán. Lưu thành `<MÃ>.png` (ghi đè ảnh cũ).
  - **Chọn ảnh…**: lấy file ảnh có sẵn.
  - **Từ catalogue…**: chọn 1 hay nhiều PDF catalogue mới, tự tách ảnh mọi mã có trong COD mẫu (không ghi đè ảnh có sẵn). Trang chỉ có hình thì đọc mã bằng OCR.
- Dòng lệnh: `python tach_anh_catalog.py cat1.pdf cat2.pdf --cod COD_Template_Official_R9.xlsm [--ra THU_MUC] [--ghi-de]`.
- Kiểm tra: `python test_cod_to_quote.py`

## Phần mềm trên máy (BaoGiaThang.exe)

- Tải `BaoGiaThang.exe` từ GitHub → Actions → "Build BaoGiaThang.exe" → Artifacts. Mỗi lần sửa `tools/cod_bao_gia` sẽ tự build lại.
- Mở file exe, chọn COD, chọn file giá sếp, nhập % lợi nhuận, bấm **Tạo báo giá**. File lưu vào `Phuong_An\04_Du_an\<Mã DA>_<Tên>\03_Output`.
- Không cần cài Python. Lựa chọn lần trước được nhớ lại.
- Chạy bằng Python: `python app_bao_gia.py`.

## Lập COD (tab thứ 2 của BaoGiaThang.exe)

- COD mẫu: tự lấy bản có số R lớn nhất trong `Phuong_An\02_San_pham\COD_Template\` (R9, R10…). Phòng Kỹ thuật cập nhật mẫu mới thì chỉ cần thả file vào đó rồi bấm **Lấy bản mới nhất**. Không đưa file mẫu lên repo, vì file có bảng giá vốn ẩn.
- Nhập thông tin dự án một lần. Thêm hoặc nhân bản từng thang, chọn loại thang, cấu hình, mẫu cabin. Các ô xổ xuống lấy đúng danh sách của mẫu. Ảnh cabin, COP, LOP, tay vịn, trần, sàn hiện bên phải; dưới ảnh có nút cập nhật ảnh.
- **Xuất file COD**: mở Excel trên máy, chép sheet thang của mẫu cho từng thang (giữ macro, nút, danh sách, khoá ô như khi bấm Apply), xoá sheet trống, lưu `04_Du_an\<Mã DA>_<Tên>\01_Input\YYYYMMDD_COD_<Mã DA>_vN.xlsm`. Kèm file `.json` cùng tên, mở lại bằng **Mở dự án…** để sửa hoặc làm COD tương tự.
- Cần Microsoft Excel. Nếu macro Apply của mẫu mới khác R9, phần mềm báo để kiểm lại (`cod_lap.APPLY_DA_BIET`).
- Kiểm tra: `python test_cod_lap.py` (chạy trên Excel giả).

### Gợi ý thông số theo catalogue Midea (tab Lập COD)

- Khung **Gợi ý theo catalogue Midea** ở đầu form mỗi thang. Chọn loại thang, phòng máy, đối trọng, tải trọng, tốc độ (càng nhiều càng thu hẹp), chọn phương án, bấm **Áp dụng**: điền cabin (rộng × sâu × cao), cửa (kiểu, rộng × cao), hố thang (rộng × sâu), OH, pit, ký hiệu thang.
- Tiêu chuẩn EN 81-1 thì lấy OH/pit cột EN 81-1 nếu catalogue có.
- Mọi ô vẫn sửa tay được. Kích thước hố, OH, pit nhập nhỏ hơn catalogue thì hiện cảnh báo đỏ.
- Số tầng = số điểm dừng = số cửa: nhập một ô, hai ô kia tự theo (trừ ô đã nhập số khác).
- Dữ liệu: `thong_so_midea.csv` (229 dòng: MLVEL-RML, MLVEL-RMR đối trọng hông/sau, LTHX, LTHW, LTC, HOMI cabin/quan sát). Nguồn: Catalogue Midea Linvol 251215 (Planning Data) và Catalogue LINVOL V8 2025.
- Thang chữa cháy dùng bảng thang khách. Thang quan sát MLVEL và thang ô tô: catalogue chưa có bảng, nhập tay.
- Cập nhật: chép `thong_so_midea.csv` vào `Phuong_An\02_San_pham\`, sửa bằng Excel (giữ tên cột). Phần mềm ưu tiên file này.

## Bản web (Lập COD)

`tools/cod_web/` chạy trong trình duyệt, không cần Excel: `index.html` (giao diện), `cod.js` (sửa XML trong file .xlsm),
`goi_y.js` (gợi ý theo `thong_so_midea.csv`). Ảnh lấy từ `cod_bao_gia/anh/`. Kiểm thử: `node tools/cod_web/test.js [COD_mau.xlsm]`.
File COD mẫu không đưa lên repo; trên web anh tự chọn file, file chỉ nằm trong trình duyệt.
Tab Báo giá trên web chạy chính `cod_to_quote.py` bằng Pyodide (Python trong trình duyệt). Sửa `cod_to_quote.py`,
`mau_bao_gia.xlsx` hoặc thêm ảnh thì chạy `python tools/cod_web/dong_goi.py` rồi đăng lại `py_goi.json`, `anh_ds.json`.
