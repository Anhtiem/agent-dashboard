"""Test tách ảnh: PDF giả có 1 hình + nhãn chú thích bên dưới, 1 hình + nhãn in đè."""
import tempfile
from pathlib import Path
import pymupdf
from PIL import Image
import tach_anh_catalog as T

d = Path(tempfile.mkdtemp())
png = d / 'x.png'
Image.new('RGB', (60, 100), 'gray').save(png)
doc = pymupdf.open()
pg = doc.new_page(width=600, height=400)
pg.insert_image(pymupdf.Rect(50, 50, 110, 150), filename=str(png))
pg.insert_text((55, 165), 'COP022', fontsize=9)                 # chú thích dưới hình
pg.insert_image(pymupdf.Rect(300, 50, 400, 150), filename=str(png))
pg.insert_text((325, 140), 'F016', fontsize=9)                   # in đè
pg.insert_text((450, 300), 'RAL7015 1000KG', fontsize=9)         # không phải mã hình
doc.save(d / 'c.pdf')
assert T.sua_ocr('LQPQ23') == 'LOP023'
luu = T.tach(d / 'c.pdf', d / 'anh')
assert sorted(luu) == ['COP022', 'F016'], luu
assert T.tach(d / 'c.pdf', d / 'anh') == []                     # không ghi đè
assert T.tach(d / 'c.pdf', d / 'anh2', {'F016'}) == ['F016']     # lọc theo mã COD
print('OK tach_anh')
