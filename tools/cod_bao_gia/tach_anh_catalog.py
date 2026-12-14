"""Tách ảnh từng mã (cabin, COP, LOP, trần, tay vịn, sàn...) từ catalogue PDF -> <thư mục ảnh>/<MÃ>.png

    python tach_anh_catalog.py catalogue1.pdf [catalogue2.pdf ...] [--ra THU_MUC] [--cod COD_mau.xlsm] [--ghi-de]

--cod: chỉ lấy mã có trong danh sách chọn của COD mẫu (bỏ chữ rác ở trang dự án).

Cách tìm: đọc nhãn mã trên trang (chữ trong PDF; trang chỉ có hình thì dùng OCR nếu máy có
rapidocr_onnxruntime), rồi lấy hình gần nhãn nhất:
  - nhãn ngay dưới hình (chú thích)  -> hình đó
  - nhãn in đè lên hình              -> hình nhỏ nhất chứa nhãn
  - nhãn tiêu đề (chữ to)            -> hình gần nhất chưa ai lấy
Không bố cục cứng theo trang, nên catalogue mới thả vào là chạy.
Ảnh đã có không bị ghi đè (giữ ảnh anh tự thay tay), trừ khi dùng --ghi-de.
"""
import re, sys
from pathlib import Path
import pymupdf

ZOOM = 2.5                      # độ nét ảnh xuất
CODE = re.compile(r'[A-Z]{1,4}-?\d{2,4}[A-Z]{0,3}')
BO = re.compile(r'(EI?|RAL|KG|MM|V|M|S|HZ|KW)\d', re.I)   # không phải mã hình (E30, RAL..., 1000KG)


def sua_ocr(t):
    """LQPQ23 -> LOP023: phần số OCR hay đọc O/Q thành chữ."""
    t = t.upper().replace(' ', '')
    m = re.fullmatch(r'(L[OQ0]P|C[OQ0]P)([0-9OQI]{3}[A-Z]?)', t)
    if m:
        so = m[2][:3].translate(str.maketrans('OQI', '001')) + m[2][3:]
        return m[1][0] + 'O' + 'P' + so
    return t


def nhan_tren_trang(page, ocr):
    """[(mã, Rect)] trên trang."""
    out = [(w[4], pymupdf.Rect(w[:4])) for w in page.get_text('words')]
    if not out and ocr:
        import numpy as np
        z = 3
        pix = page.get_pixmap(matrix=pymupdf.Matrix(z, z))
        img = np.frombuffer(pix.samples, np.uint8).reshape(pix.h, pix.w, pix.n)[:, :, :3]
        for box, t, _ in (ocr(img)[0] or []):
            xs, ys = [p[0] / z for p in box], [p[1] / z for p in box]
            out.append((t, pymupdf.Rect(min(xs), min(ys), max(xs), max(ys))))
    res = []
    for t, r in out:
        for m in CODE.finditer(sua_ocr(t)):
            if not BO.match(m[0]):
                res.append((m[0], r))
    return res


def khoang_cach(a, b):
    dx = max(0, b.x0 - a.x1, a.x0 - b.x1)
    dy = max(0, b.y0 - a.y1, a.y0 - b.y1)
    return (dx * dx + dy * dy) ** .5


def ghep(page, nhan):
    """{mã: Rect hình}. Chú thích, rồi nhãn in đè, rồi tiêu đề, mỗi hình chỉ cho một mã."""
    pa = page.rect.width * page.rect.height
    hinh = []
    for i in page.get_image_info():
        r = pymupdf.Rect(i['bbox']) & page.rect
        if 1200 < r.width * r.height < pa * .35 and r not in hinh:
            hinh.append(r)
    kq, dung = {}, set()
    for ma, r in nhan:                                         # chú thích: nhãn sát dưới hình
        for i, h in enumerate(hinh):
            if ma not in kq and i not in dung and 0 <= r.y0 - h.y1 < 35 and r.x1 > h.x0 - 15 and r.x0 < h.x1 + 15:
                kq[ma] = h
                dung.add(i)
    for ma, r in nhan:                                         # nhãn in đè: hình nhỏ nhất chứa nhãn
        ung = [(h.get_area(), i) for i, h in enumerate(hinh)
               if i not in dung and (r & h).get_area() > .8 * r.get_area()]
        if ma not in kq and ung:
            kq[ma] = hinh[min(ung)[1]]
            dung.add(min(ung)[1])
    for ma, r in nhan:                                         # tiêu đề: chữ to, hình gần nhất
        if ma in kq or r.height < 14:
            continue
        ung = sorted((khoang_cach(r, h), i) for i, h in enumerate(hinh) if i not in dung)
        if ung and ung[0][0] < 260:
            kq[ma] = hinh[ung[0][1]]
            dung.add(ung[0][1])
    return kq


def ma_trong_mau(mau):
    """Các mã hình xuất hiện trong danh sách chọn của COD mẫu (kết quả cod_lap.doc_mau)."""
    return {m[0] for fs in mau['truong'].values() for fd in fs for v in (fd.get('chon') or [])
            for m in CODE.finditer(str(v).upper())}


def tach(pdf, ra, chi_ma=None, ghi_de=False):
    """Tách ảnh một catalogue. chi_ma: chỉ lấy các mã này (vd. mã trong danh sách COD). Trả [mã đã lưu]."""
    ra = Path(ra)
    ra.mkdir(parents=True, exist_ok=True)
    try:
        from rapidocr_onnxruntime import RapidOCR
        ocr = RapidOCR()
    except Exception:
        ocr = None
    doc, luu = pymupdf.open(pdf), []
    for page in doc:
        for ma, r in ghep(page, nhan_tren_trang(page, ocr)).items():
            f = ra / f'{ma}.png'
            if (chi_ma and ma not in chi_ma) or ma in luu or (f.exists() and not ghi_de):
                continue
            page.get_pixmap(matrix=pymupdf.Matrix(ZOOM, ZOOM), clip=r + (-2, -2, 2, 2)).save(f)
            luu.append(ma)
    return luu


if __name__ == '__main__':
    a = sys.argv[1:]
    ra = a[a.index('--ra') + 1] if '--ra' in a else Path(__file__).with_name('anh')
    chi_ma = None
    if '--cod' in a:
        import cod_lap
        chi_ma = ma_trong_mau(cod_lap.doc_mau(a[a.index('--cod') + 1]))
    pdfs = [x for x in a if x.lower().endswith('.pdf')]
    for p in pdfs:
        luu = tach(p, ra, chi_ma, ghi_de='--ghi-de' in a)
        print(f'{Path(p).name}: {len(luu)} ảnh mới:', ', '.join(sorted(luu)))
