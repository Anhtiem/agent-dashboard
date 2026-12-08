"""Cắt ảnh từng mã (cabin, COP, LOP, tay vịn, sàn...) từ catalogue Linvol -> anh/<MÃ>.png

Chạy 1 lần khi có catalogue mới:
    python tach_anh_catalog.py "LINVOL Catalog 2025.pdf"
Ảnh đã có trong anh/ sẽ không bị ghi đè (để giữ ảnh anh tự thay tay).
Mã không có trong catalogue: tự chụp/cắt ảnh rồi lưu anh/<MÃ>.png là xong.
"""
import re, sys
from pathlib import Path
import pymupdf

OUT = Path(__file__).with_name('anh')
ZOOM = 2.5  # độ nét ảnh


def crop_for(code, page_no, x0, y0, x1, y1):
    """Vùng ảnh ứng với nhãn mã (toạ độ pt), theo bố cục từng nhóm trang catalogue 2025."""
    cx = (x0 + x1) / 2
    if re.fullmatch(r'A(QY|GY|WS|LX)-\w+', code):           # cabin thang khách: ảnh nhỏ + ảnh lớn + mô tả
        return (x1 - 112, y0 - 192, x1 + 232, y0 + 142)
    if code == 'AHZ-07':                                       # nhãn nằm bên phải ảnh
        return (x0 - 125, y0 - 2, x0 + 125, y0 + 145)
    if code.startswith('AHZ-'):                                # cabin thang hàng: ảnh + mô tả bên dưới
        return (x0 - 2, y0 - 140, x0 + 118, y1 + 72)
    if code.startswith('COP') and page_no == 31:
        return (cx - 40, 310, cx + 40, y1 + 2)
    if code.startswith('LOP') and page_no == 31:
        return (cx - 45, 490, cx + 45, y1 + 2)
    if code.startswith('COP'):
        return (cx - 90, 90, cx + 90, y1 + 2)
    if code.startswith('LOP'):
        return (cx - 60, y0 - 215, cx + 60, y1 + 2)
    if re.fullmatch(r'H00\d', code) and page_no == 23:                           # tay vịn
        return (cx - 28, 290, cx + 28, 420)
    return None


# Ảnh chung không có mã (trang, vùng pt)
FIXED = {
    'SAN_THEP_GAN': (29, (912, 600, 1135, 745)),      # sàn thép tấm gân
    'CUA_TANG_HANG': (31, (56, 172, 463, 512)),       # cửa tầng thang hàng
}

CODE = re.compile(r'A(QY|GY|WS|LX|HZ)-\w+|COP\d+|LOP\d+|H00\d')


def main(pdf):
    OUT.mkdir(exist_ok=True)
    doc = pymupdf.open(pdf)
    if len(doc) < 31:
        print(f'Bỏ qua {pdf}: chỉ hỗ trợ catalogue Linvol 2025 chính (41 trang).')
        return
    done = []

    def save(name, page, rect):
        f = OUT / f'{name}.png'
        if f.exists() or name in done:
            return
        r = pymupdf.Rect(rect) & page.rect
        page.get_pixmap(matrix=pymupdf.Matrix(ZOOM, ZOOM), clip=r).save(f)
        done.append(name)

    for page in doc:
        # nhãn thấp nhất trước: bỏ qua nhãn trong hình chú thích phía trên
        for x0, y0, x1, y1, w, *_ in sorted(page.get_text('words'), key=lambda t: -t[1]):
            if CODE.fullmatch(w):
                rect = crop_for(w, page.number + 1, x0, y0, x1, y1)
                if rect:
                    save(w, page, rect)
    for name, (p, rect) in FIXED.items():
        save(name, doc[p - 1], rect)
    print(f'Đã tách {len(done)} ảnh:', ', '.join(sorted(done)))


if __name__ == '__main__':
    for p in sys.argv[1:]:
        main(p)
