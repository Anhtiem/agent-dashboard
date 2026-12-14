"""Kiểm tra nhanh: python test_cod_to_quote.py"""
from cod_to_quote import install_cost, lines

T1 = [('LTHX', 2000, '<=3', 100), ('LTHX', 2000, '<=5', 110), ('LTHX', 2000, '>5', 110),
      ('MLVEL-RMR', 1600, '<=5', 85), ('MLVEL-RMR', 2000, '<=5', 90)]
T2 = [('LTHX', 2000, '>5', 8), ('MLVEL-RMR', 1600, '<=8', 18), ('MLVEL-RMR', 1600, '>8', 7)]
T = (T1, T2)
assert install_cost(T, 'LTHX', 2000, 3) == 100
assert install_cost(T, 'LTHX', 2000, 4) == 110
assert install_cost(T, 'LTHX', 2000, 7) == 110 + 2 * 8               # 2 điểm dừng trên 5
assert install_cost(T, 'MLVEL-RMR (EVIK)', 1600, 4) == 85
assert install_cost(T, 'MLVEL-RMR', 1600, 10) == 85 + 3 * 18 + 2 * 7  # tầng 6-8 và 9-10
assert install_cost(T, 'MLVEL-RMR', 1700, 4) == 90                    # lấy tải trọng lớn hơn gần nhất
assert install_cost(T, 'LTHW', 2000, 4) is None
assert lines('abc', 10) == 1 and lines('a' * 25, 10) == 3 and lines('a\nb', 10) == 2
print('OK')

from cod_to_quote import parse_gia
assert parse_gia('EL1-A=956700000,EL1-C, EL1-D=642200000,EL2=493400000') == {'EL1-A': 956700000, 'EL1-C,EL1-D': 642200000, 'EL2': 493400000}
assert parse_gia('FF1-FF4=541700000, P5 = 329500000') == {'FF1-FF4': 541700000, 'P5': 329500000}
print('OK parse_gia')

from cod_to_quote import ghep_gia
B = lambda ten, m, l, f, g: dict(ten=ten, model=m, load=l, floor=f, gia=g)
bang = [B('X EL1-A', 'LTHW', 4000, '6/6/6', 9), B('X EL1-A', 'MLVEL-RML', 2000, '7/7/7', 6),
        B('X EL5', 'MLVEL-RML', 2000, '5/5/5', 5), B('X EL6', 'MLVEL-RML', 2000, '5/5/5', 7)]
L = lambda no, m, l, f: dict(no=no, model=m, load=l, fsd=f, price=None)
lifts = [L('EL1-A', 'LTHW', 4000, '6/6/6'), L('EL4-A, EL4-B', 'MLVEL-RML', 2000, '7/7/7'),  # tên sai, khớp theo thông số
         L('EL6', 'MLVEL-RML', 2000, '5/5/5'), L('EL9', 'LTHX', 1000, '2/2/2')]          # trùng thông số -> theo mã
cb = ghep_gia(lifts, bang)
assert [e['price'] for e in lifts] == [9, 6, 7, None], lifts
assert len(cb) == 2 and cb[0].startswith('EL9') and 'X EL5' in cb[1], cb
print('OK ghep_gia')

import app_bao_gia
ok, t, out = app_bao_gia.chay('khong_co.xlsm')
assert not ok and 'không tìm thấy file' in t, t
print('OK app_bao_gia')
