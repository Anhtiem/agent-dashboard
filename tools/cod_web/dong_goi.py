"""Gói các file Python cho tab Báo giá thành py_goi.json (trang web chỉ phục vụ được .json/.js...).
Chạy lại khi sửa cod_to_quote.py, mau_bao_gia.xlsx hoặc thêm ảnh:  python tools/cod_web/dong_goi.py
Bộ chạy Python (Pyodide 0.27.7) phải nằm trong thư mục py/ của trang: trang chỉ được tải file của chính nó.
Lần đầu: tải pyodide-0.27.7.tar.bz2 trên github.com/pyodide/pyodide/releases, giải nén, rồi
  python tools/cod_web/dong_goi.py <thư mục pyodide đã giải nén>"""
import base64, glob, io, json, os, shutil, sys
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

PY = ['pyodide.js', 'pyodide.asm.js', 'pyodide.asm.wasm', 'pyodide-lock.json', 'python_stdlib.zip',
      'xlrd-2.0.1-py2.py3-none-any.whl', 'pillow-10.2.0-cp312-cp312-pyodide_2024_0_wasm32.whl']
if len(sys.argv) > 1:
    (H / 'py').mkdir(exist_ok=True)
    for n in PY:
        src = Path(sys.argv[1]) / n
        if n.endswith(('.zip', '.whl')):   # server không phục vụ .zip/.whl: gói base64 trong .json, trang tự giải
            json.dump(base64.b64encode(src.read_bytes()).decode(), open(H / 'py' / (n + '.json'), 'w'))
        else:
            shutil.copy(src, H / 'py' / n)
    print('OK py/', PY)
