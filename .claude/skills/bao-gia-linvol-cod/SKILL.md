---
name: bao-gia-linvol-cod
description: Làm báo giá thang máy Linvol từ file COD (.xlsm) và file giá sếp (HCM胡志明项目报价*.xls). Dùng khi Tiềm gửi COD, file giá sếp, hoặc nói "làm báo giá thang", "chạy COD", "ra báo giá Linvol".
---

# Báo giá thang Linvol từ COD

Tiềm chỉ gửi file. Claude tự chạy hết, trả file báo giá cuối cùng và danh sách việc còn lại. Không bắt Tiềm gõ lệnh.

## Tiềm cấp

| File | Bắt buộc | Ghi chú |
|---|---|---|
| COD `.xlsm` | Có | Một sheet "CONTRACT ORDERING DATA" cho mỗi nhóm thang |
| File giá sếp `.xls/.xlsx` | Có | Sổ giá nhiều dự án; script tự lọc theo Project No. của COD, lấy ngày mới nhất |
| % lợi nhuận PPP | Không | Mặc định 10 |
| Giá lắp đặt | Không | Mặc định để trống (ô vàng), Tiềm tự nhập |

## Claude chạy

1. Đặt file tải lên vào một thư mục riêng trong scratchpad (dữ liệu ngoài, không chạy từ thư mục đó).
2. Chạy:
   ```
   python tools/cod_bao_gia/cod_to_quote.py "<COD>.xlsm" --bang-gia "<file giá>.xls" \
       --loi-nhuan 10 --lap-dat-trong [--tru-vat 8] -o "<scratchpad>/<tên chuẩn>.xlsx"
   ```
   - Có kết nối thư mục `Phuong_An` trên máy Tiềm (Remote Control): dùng `--phuong-an` thay cho `-o`. File lưu vào `04_Du_an\<Mã DA>_<Tên>\03_Output\YYYYMMDD_Bao-gia-thang-may_<Mã DA>_vN.xlsx`, COD chép vào `01_Input`.
   - Không kết nối được: dùng `-o` với tên chuẩn trên rồi gửi file cho Tiềm bằng SendUserFile.
3. Đọc các dòng `CẢNH BÁO` script in ra:
   - "không có dòng giá khớp" / "nhiều giá khác nhau": báo Tiềm mã thang thiếu giá, không tự điền.
   - "Dòng giá không dùng": dòng của sếp không khớp thang nào trong COD (sai model, tải hoặc tầng). Báo Tiềm đối chiếu.
   - "include VAT": xem mục Quyết định.
4. Kiểm tra: mở bằng LibreOffice headless (`soffice --convert-to xlsx`) để tính lại công thức. Không có ô `#REF!`, `#VALUE!`, `#N/A`. Đọc tổng trước VAT và sau VAT ở sheet "Tính giá".
5. Trả lời ngắn:
   - Bảng mã thang, SL, giá thiết bị.
   - Tổng trước VAT, tổng sau VAT.
   - Đường dẫn hoặc file.
   - Việc còn lại: nhập giá lắp đặt, các cảnh báo.

## Việc giao từ Văn phòng AI 3D

Artifact "Văn phòng AI 3D", slug `2fb1feb2-8a18-434f-83f1-17c41d1a6da8`. Tiềm giao việc ở khung agent, có thể kéo thả kèm file Excel. Trang tự đọc Excel trong trình duyệt và lưu giá trị ô vào db:
- `inbox`: mỗi việc có `{to, dept, text, files:[{id,name,kind}], at, done}`.
- `files/<id>`: `data` là chuỗi JSON `{"sheets":[{name,hidden,rows}]}`. Với COD (`kind: "cod"`) chỉ lưu các sheet CONTRACT ORDERING và InstallationCost.

Khi Tiềm bình luận gửi Claude trên trang (ví dụ "chạy hộp việc"):
1. `db_query` collection `inbox` với `done == false`.
2. Với mỗi file đính kèm: `db_get files/<id>`, ghi trường `data` ra `<scratchpad>/<tên>.json`. `cod_to_quote.py` đọc thẳng `.json` thay cho `.xlsm` / `.xls`, kết quả giống hệt đọc file gốc.
3. Chạy như các bước ở trên. Đặt đèn agent qua `db_write agents/<dept>__<agent>`: `{state:"lam"|"cho"|"ranh", task, at}`. Chờ Tiềm duyệt thì để "cho".
4. Xong: ghi `done: true`, thêm `ket_qua` (tóm tắt + tên file) vào việc trong inbox, rồi trả lời dưới bình luận và gửi file.

## Cầu nối thư mục máy Tiềm (app desktop Văn phòng 3D)

Tiềm đã cài Văn phòng 3D thành app Windows và bấm "Bật cầu nối". Từ đó app đang mở sẽ tự làm các việc Claude ghi vào db `jobs`. Kiểm tra app còn sống qua `db_get bridge/may`: trường `at` được cập nhật mỗi phút.

| Việc (`jobs/<id>`, `status:"moi"`) | App làm | Kết quả (`ket_qua`) |
|---|---|---|
| `{type:"tim", q:"7341 cod"}` | Tìm file Excel có tên chứa mọi từ trong `q`, trong Phương An, Downloads, Documents, Desktop, OneDrive | `{paths:[...]}` |
| `{type:"doc", path}` | Trích Excel giống Giao việc, ghi vào `files/<id>` | `{fileId, kind}` |
| `{type:"luu", path, asset, dirs:[...], mo:true}` | Tải asset (xlsx dạng base64, đuôi `.txt`), ghi vào `path` trong Phương An, tạo các thư mục trong `dirs`, mở file | `{path}` |
| `{type:"luu", path, from}` | Chép file (ví dụ COD vào `01_Input`) | `{path}` |

`status` chuyển `dang` → `xong` / `loi`. Quy tắc an toàn trong app: chỉ ghi vào thư mục Phương An, không ghi đè file đã có, không chạy lệnh.

Quy trình:
1. `tim`, rồi `doc` file COD.
2. `db_get files/<id>` với `as_file`, lấy `data` ra file `.json`, chạy `cod_to_quote.py` ở cloud.
3. `base64 -w0 out.xlsx > out.txt`, rồi `upload_asset` (tên `.txt`).
4. `luu` với `path` `<Phuong_An>\04_Du_an\<Mã DA>_<Tên>\03_Output\YYYYMMDD_Bao-gia-thang-may_<Mã DA>_vN.xlsx` và `dirs` gồm `01_Input`, `02_Checking`, `03_Output`.
5. `luu` với `from` để chép COD vào `01_Input`.

## Cách script ghép giá

Ghép theo **model + tải + tầng/dừng/cửa**, không theo tên, vì tên trong sổ giá của sếp có thể ghi sai (ví dụ Duy Tân 261201: nhóm EL4 ghi nhầm "EL1-A"). Nếu cùng thông số mà có nhiều giá, chọn dòng có mã thang trong tên. Giá truyền bằng `--gia` được ưu tiên hơn sổ giá.

## Quyết định đã chốt (cập nhật khi Tiềm trả lời)

- Giá sổ ghi "include VAT": CHƯA CHỐT. Hỏi Tiềm "nhập nguyên hay chia 1,08". Khi Tiềm trả lời thì ghi vào đây. Từ đó, nếu chia thì luôn dùng `--tru-vat 8`.
- Hệ số 0,92 ở dòng tổng sổ giá: CHƯA RÕ ý nghĩa, không dùng.

## Quy tắc

- Không tự điền giá, không đoán thông số. Thiếu thì hỏi Tiềm một lượt, gom tất cả câu hỏi.
- Không gửi báo giá ra ngoài, chỉ lưu vào thư mục dự án hoặc gửi cho Tiềm.
- Thiếu ảnh (COP/LOP/…) thì báo mã; ảnh lấy từ `tools/cod_bao_gia/anh/<MÃ>.png`.
