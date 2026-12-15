"""Gói các file Python cho tab Báo giá thành py_goi.json (trang web chỉ phục vụ được .json/.js...).
Chạy lại khi sửa cod_to_quote.py, mau_bao_gia.xlsx hoặc thêm ảnh:  python tools/cod_web/dong_goi.py"""
import base64, glob, io, json, os
import openpyxl
from pathlib import Path
H = Path(__file__).parent
Q = H.parent / 'cod_bao_gia'


def mau_sach():
    """File báo giá mẫu bỏ giá vốn ví dụ (sheet Tính giá, cột F các dòng thang): trang web có thể được chia sẻ.
    cod_to_quote ghi lại cột này cho từng báo giá, nên kết quả không đổi."""
    wb = openpyxl.load_workbook(Q / 'mau_bao_gia.xlsx')
    ws = wb['Tính giá']
    for r in range(16, 21):
        if isinstance(ws[f'F{r}'].value, (int, float)):
            ws[f'F{r}'] = None
    b = io.BytesIO()
    wb.save(b)
    return b.getvalue()
f = {'/app/cod_to_quote.py': (Q / 'cod_to_quote.py').read_bytes(), '/app/mau_bao_gia.xlsx': mau_sach()}
for w in glob.glob(str(H / '*.whl')):
    f['/whl/' + Path(w).name] = Path(w).read_bytes()
json.dump({k: base64.b64encode(b).decode() for k, b in f.items()}, open(H / 'py_goi.json', 'w'))
json.dump(sorted(os.listdir(Q / 'anh')), open(H / 'anh_ds.json', 'w'))
print('OK', list(f))
