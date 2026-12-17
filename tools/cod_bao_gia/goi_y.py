"""Gợi ý thông số theo catalogue Midea/Linvol: tải trọng -> cabin, cửa, hố thang, OH, pit.

Dữ liệu: thong_so_midea.csv (mở bằng Excel để sửa/thêm dòng). Nếu có file cùng tên trong
Phuong_An\\02_San_pham\\ thì dùng file đó (cập nhật không cần build lại phần mềm).
"""
import csv
from pathlib import Path

from cod_to_quote import ANH_MAY

FILE = 'thong_so_midea.csv'
DUNG_BANG = {'Firefighter Elevator': 'Passenger Elevator'}   # catalogue chưa có bảng riêng
KIEU_CUA = {'C2': '2 Panels Center Opening', '2PCO': '2 Panels Center Opening',
            'S2': '2 Panels Side Opening', '2PSO': '2 Panels Side Opening',
            'C4': '4 Panels Center Opening', '4PCO': '4 Panels Center Opening',
            'C6': '6 Panels Center Opening'}
TANG = ('D10', 'D11', 'D12')   # số tầng = số điểm dừng = số cửa


def doc(path=None):
    for p in [path, ANH_MAY.parent / FILE, Path(__file__).with_name(FILE)]:
        if p and Path(p).exists():
            with open(p, encoding='utf-8-sig', newline='') as f:
                return list(csv.DictReader(f))
    return []


def _so(x):
    try:
        return float(str(x).replace(',', '.'))
    except ValueError:
        return None


def loc(bang, loai, v):
    """Các dòng catalogue khớp loại thang + giá trị đã nhập. Bộ lọc nào làm rỗng thì bỏ qua và ghi chú.
    Trả (dòng, ghi chú)."""
    loai_bang = DUNG_BANG.get(loai, loai)
    ds = [r for r in bang if r['loai'] == loai_bang]
    if not ds:
        return [], [f'Catalogue chưa có bảng thông số cho {loai}: tự nhập kích thước.']
    note = [f'{loai}: dùng bảng {loai_bang}.'] if loai_bang != loai else []
    cwt = {'Rear': 'Rear', 'Left': 'Side', 'Right': 'Side'}.get(v.get('B12') or '')
    loc_ = [('Ký hiệu', v.get('D9'), lambda r, x: r['model'] == x),
            ('Phòng máy', v.get('B11'), lambda r, x: r['phong_may'] == x),
            ('Đối trọng', cwt, lambda r, x: r['doi_trong'] == x),
            ('Tải trọng', _so(v.get('B13') or ''), lambda r, x: _so(r['tai']) == x),
            ('Tốc độ', _so(v.get('B14') or ''), lambda r, x: x in [_so(s) for s in r['toc_do'].split(';')]),
            ('Kiểu cửa ra vào', v.get('D13'), lambda r, x: r['mo_cua'] == x)]
    for ten, x, ok in loc_:
        if x in (None, ''):
            continue
        con = [r for r in ds if ok(r, x)]
        if con:
            ds = con
        else:
            note.append(f'Catalogue không có {ten} = {v.get(_addr(ten)) or x} cho lựa chọn này: bỏ qua điều kiện đó.')
    return sorted(ds, key=lambda r: bool(r['bien_the'])), note   # bản tiêu chuẩn trước biến thể


def _addr(ten):
    return {'Ký hiệu': 'D9', 'Phòng máy': 'B11', 'Đối trọng': 'B12', 'Tải trọng': 'B13',
            'Tốc độ': 'B14', 'Kiểu cửa ra vào': 'D13'}[ten]


def _en811(r, v):
    """OH/pit theo tiêu chuẩn: EN 81-1 dùng cột _en811 nếu catalogue có."""
    e = str(v.get('D18') or '').startswith('EN 81-1 ')
    return (r['oh_en811'] or r['oh']) if e else r['oh'], (r['pit_en811'] or r['pit']) if e else r['pit']


def nhan(r, v=None):
    oh, pit = _en811(r, v or {})
    dt = {'Side': 'ĐT hông', 'Rear': 'ĐT sau'}[r['doi_trong']]
    ng = f" {r['nguoi']} người" if r['nguoi'] else ''
    them = f" · {r['bien_the']}" if r['bien_the'] else ''
    mo = ' · 2 cửa thông' if r['mo_cua'] == 'Through' else ''
    return (f"{r['model']} {dt} {r['tai']}kg{ng} {r['toc_do'].replace(';', '/')}m/s{mo}{them} | cabin {r['cabin']}"
            f" | cửa {r['kieu_cua']} {r['cua']} | hố {r['ho']} | OH {oh} | pit {pit}")


def gia_tri(r, v, chon=None):
    """{ô: giá trị} để điền vào COD theo dòng catalogue r. chon: {ô: danh sách chọn} để không điền giá trị lạ."""
    chon = chon or {}
    cw, cd, ch = r['cabin'].split('x')
    dw, dh = r['cua'].split('x')
    sw, sd = r['ho'].split('x')
    oh, pit = _en811(r, v)
    out = {'B26': cw, 'B27': cd, 'B28': ch, 'B29': dw, 'B30': dh, 'B20': sw, 'B21': sd, 'B23': oh, 'B22': pit,
           'B13': r['tai'], 'D9': r['model'], 'B11': r['phong_may'], 'D13': r['mo_cua']}
    sp = r['toc_do'].split(';')
    if len(sp) == 1:
        out['B14'] = sp[0]
    if r['doi_trong'] == 'Rear':
        out['B12'] = 'Rear'
    elif v.get('B12') not in ('Left', 'Right'):
        out['B12'] = 'Left'
    if r['kieu_cua'] in KIEU_CUA:
        out['B18'] = KIEU_CUA[r['kieu_cua']]
    return {a: x for a, x in out.items() if not chon.get(a) or str(x) in [str(c) for c in chon[a]]}


def kiem_tra(r, v):
    """Cảnh báo khi kích thước anh nhập nhỏ hơn yêu cầu catalogue."""
    oh, pit = _en811(r, v)
    sw, sd = r['ho'].split('x')
    out = []
    for a, ten, can in [('B20', 'Rộng hố', sw), ('B21', 'Sâu hố', sd), ('B23', 'OH', oh), ('B22', 'Pit', pit)]:
        x = _so(v.get(a) or '')
        if x is not None and _so(can) and x < _so(can):
            out.append(f'{ten} {int(x)} < {can} theo catalogue')
    return out


def dong_bo_tang(v, addr, cu):
    """Nhập 1 trong số tầng / điểm dừng / số cửa: 2 ô kia theo, trừ ô anh đã nhập khác. Trả {ô: giá trị mới}."""
    moi = str(v.get(addr) or '').strip()
    return {a: moi for a in TANG if a != addr and str(v.get(a) or '').strip() in ('', str(cu or '').strip())}


if __name__ == '__main__':
    b = doc()
    ds, note = loc(b, 'Passenger Elevator', {'B11': 'Machine Room', 'B12': 'Left', 'B13': '1000', 'B14': '1.5'})
    assert len(ds) == 1 and ds[0]['ho'] == '2300x1800' and ds[0]['oh'] == '4300', ds
    g = gia_tri(ds[0], {'D18': 'EN 81-1 with China certificate'})
    assert g['B23'] == '3900' and g['B26'] == '1600' and g['B18'] == '2 Panels Center Opening' and g['B12'] == 'Left', g
    assert kiem_tra(ds[0], {'B20': '2200', 'B21': '1800'}) == ['Rộng hố 2200 < 2300 theo catalogue']
    ds, note = loc(b, 'Freight Elevator', {'B13': '3000', 'D13': 'Through', 'B11': 'Machine Roomless'})
    assert len(ds) == 1 and ds[0]['ho'] == '3500x3150'
    ds, note = loc(b, 'Passenger Elevator', {'B13': '630', 'D13': 'Through'})
    assert ds and note, note                                     # không có cửa thông: bỏ điều kiện, có ghi chú
    assert loc(b, 'Observation Elevator', {})[0] == []
    assert len(loc(b, 'Home Elevator', {'B13': '320', 'B12': 'Rear'})[0]) == 4
    assert dong_bo_tang({'D10': '8', 'D11': '', 'D12': '5'}, 'D10', '5') == {'D11': '8', 'D12': '8'}
    assert dong_bo_tang({'D10': '8', 'D11': '', 'D12': '6'}, 'D10', '5') == {'D11': '8'}
    print('OK goi_y', len(b), 'dòng')
