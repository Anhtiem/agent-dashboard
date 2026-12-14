"""Gói các file Python cho tab Báo giá thành py_goi.json (trang web chỉ phục vụ được .json/.js...).
Chạy lại khi sửa cod_to_quote.py, mau_bao_gia.xlsx hoặc thêm ảnh:  python tools/cod_web/dong_goi.py"""
import base64, glob, json, os
from pathlib import Path
H = Path(__file__).parent
Q = H.parent / 'cod_bao_gia'
f = {'/app/cod_to_quote.py': Q / 'cod_to_quote.py', '/app/mau_bao_gia.xlsx': Q / 'mau_bao_gia.xlsx'}
for w in glob.glob(str(H / '*.whl')):
    f['/whl/' + Path(w).name] = Path(w)
json.dump({k: base64.b64encode(p.read_bytes()).decode() for k, p in f.items()}, open(H / 'py_goi.json', 'w'))
json.dump(sorted(os.listdir(Q / 'anh')), open(H / 'anh_ds.json', 'w'))
print('OK', list(f))
