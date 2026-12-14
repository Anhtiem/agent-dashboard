"""Kiểm tra cod_lap: logic khoá ô, tên sheet, và ghi_excel chạy trên Excel giả (không cần Windows)."""
import cod_lap as c

assert c.bi_khoa('D27', 'Passenger Elevator', 'Standard') and not c.bi_khoa('D27', 'Passenger Elevator', 'Customization')
assert c.bi_khoa('B68', 'Passenger Elevator', 'Customization') and not c.bi_khoa('B68', 'Freight Elevator', 'Customization')
assert c.ten_sheet('F1/F3', ['F1-F3']) == 'F1-F3(2)'


class O:  # đối tượng COM giả
    def __init__(self, **k):
        self.__dict__.update(k)


class Ws:
    def __init__(self, wb, name, cod=False, visible=-1):
        self.wb, self.Name, self.Visible, self.cells = wb, name, visible, {}
        self.cod, self.protected, self.log = cod, True, []
        self.Cells = O(Locked=True)

    @property
    def Index(self):
        return self.wb.sheets.index(self) + 1

    def Range(self, a):
        ws = self
        if a == 'B1':
            return O(Value='CONTRACT ORDERING DATA' if self.cod else None)
        cell = self.cells.setdefault(a, O(Value=None, HasFormula=a in ('D28', 'D29', 'D31', 'D40'), Locked=False))
        cell.Validation = O(Delete=lambda: ws.log.append(('dv-', a)), Add=lambda *x: ws.log.append(('dv+', a, x[3])))
        cell.Copy = lambda: None
        cell.PasteSpecial = lambda t: ws.log.append(('paste', a, t))
        if ws.protected and a not in ('B1',):
            pass
        return cell

    def Unprotect(self, p):
        assert p == c.MAT_KHAU
        self.protected = False

    def Protect(self, p, *a):
        self.protected = True

    def Activate(self):
        pass

    def Copy(self, before, after):
        n = Ws(self.wb, self.Name + ' (2)', self.cod)
        self.wb.sheets.insert(after.Index, n)

    def Delete(self):
        self.wb.sheets.remove(self)


class Wb:
    def __init__(self):
        self.sheets, self.Name, self.saved = [], 'mau.xlsm', None
        self.sheets += [Ws(self, 'A', True), Ws(self, 'B', True), Ws(self, 'Specs')]
        self.sheets += [Ws(self, n, False, 2) for n in c.TYPE_SHEET.values()]

    @property
    def Worksheets(self):
        wb = self

        class L:  # như COM: không lặp trực tiếp được, chỉ Count/Item(1..n)
            Count = len(wb.sheets)

            def __iter__(self):
                raise TypeError('COM collection: dùng Item(i)')

            def Item(self, i):
                assert i >= 1
                return wb.sheets[i - 1]

            def __call__(self, k):
                return wb.sheets[k - 1] if isinstance(k, int) else next(s for s in wb.sheets if s.Name == k)
        return L()

    def SaveAs(self, p, fmt):
        self.saved = (p, fmt)

    def Close(self, s):
        pass


wb = Wb()
xl = O(Workbooks=O(Open=lambda p, u: wb), Run=lambda m: None)
du_an = {'B5': 'ELV-2026-7341', 'B7': 'DUY TAN'}
thang = [{'ten': 'EL1-A', 'loai': 'Freight Elevator', 'cau_hinh': 'Standard', 'v': {'B9': 'EL1-A', 'D28': 'x', 'D21': 'Steel'}},
         {'ten': 'EL2', 'loai': 'Passenger Elevator', 'cau_hinh': 'Customization', 'v': {'B9': 'EL2'}, 'ghi_chu': ['note 1']}]
c.ghi_excel('mau.xlsm', '/tmp/out.xlsm', du_an, thang, excel=xl)
ten = [s.Name for s in wb.sheets]
assert ten[:3] == ['EL1-A', 'EL2', 'Specs'], ten          # sheet cũ bị xoá, sheet mới đúng thứ tự
e1 = wb.Worksheets('EL1-A')
assert e1.cells['B5'].Value == 'ELV-2026-7341' and e1.cells['B9'].Value == 'EL1-A'
assert e1.cells['D28'].Value is None                       # ô công thức không bị ghi
assert e1.cells['D21'].Value == 'Steel' and e1.cells['D23:D24'].Value == ''
assert ('dv+', 'D9', 'LTHX,LTHW') in e1.log and not any(x[0] == 'paste' for x in e1.log)  # Apply không chép Validation
assert e1.cells['D26:D34'].Locked and 'D26:D34' not in wb.Worksheets('EL2').cells  # Standard khoá, Customization không
assert wb.Worksheets('EL2').cells['A70'].Value == 'note 1' and e1.protected
assert wb.saved[1] == 52 and xl.EnableEvents is True
print('OK cod_lap')
import datetime as dt
assert c.gia_tri_excel('1000') == 1000 and c.gia_tri_excel('1.0') == '1.0' and c.gia_tri_excel(None) == ''
assert c.gia_tri_excel('09/12/2026') == dt.datetime(2026, 12, 9)
print('OK gia_tri_excel')
