"""Lập file COD nhiều thang từ COD mẫu (R9...): đọc mẫu, tạo dữ liệu từng thang như macro Apply,
ghi ra .xlsm bằng chính Excel trên máy (giữ macro, nút, danh sách xổ xuống, định dạng).

Mô phỏng macro Apply trong COD mẫu:
  - Giá trị mặc định: cột B, D (dòng 2..cuối) của sheet mẫu theo loại thang (Passenger, Freight...), bỏ D21.
  - B3 ngày, B2 cấu hình, D26 mẫu cabin, rồi điền theo mẫu cabin từ sheet Database (GetDataFromOtherSheet).
  - Danh sách xổ xuống riêng theo loại thang (TYPE_DV), khoá ô (khoa_o), bảo vệ sheet bằng mật khẩu mẫu.
Không chạy macro Apply vì nó bật MsgBox làm Excel đứng chờ.
"""
import datetime as dt, json, re, warnings, zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

import openpyxl
from openpyxl.utils import range_boundaries, get_column_letter

warnings.filterwarnings('ignore', module='openpyxl')
MAT_KHAU = '123456'  # mật khẩu bảo vệ sheet trong macro của COD mẫu
TYPE_SHEET = {'Passenger Elevator': 'Passenger', 'Freight Elevator': 'Freight', 'Observation Elevator': 'Observation',
              'Firefighter Elevator': 'Firefighter', 'Home Elevator': 'Home', 'Car Elevator': 'Car',
              'Dumbwaiter Elevator': 'Dumbwaiter'}
# Trích từ macro Apply (COD mẫu): danh sách xổ xuống riêng theo loại thang
_PO = {'D18': 'EN 81-1 with China certificate,EN 81-20/50 with China certificate,EN 81-20/50 with CE certificate',
       'B18': '2 Panels Center Opening,2 Panels Side Opening,4 Panels Center Opening', 'D9': 'MLVEL-RMR,MLVEL-RML',
       'B11': 'Machine Room,Machine Roomless', 'B12': 'Rear,Left,Right', 'B14': '1.0,1.5,1.75,2.0,2.5,3.0'}
TYPE_DV = {
    'Firefighter Elevator': dict(_PO, D18='EN 81-72 with China certificate,EN 81-72 with CE certificate'),
    'Freight Elevator': dict(_PO, B18='2 Panels Center Opening,2 Panels Side Opening,4 Panels Center Opening,6 Panels Center Opening',
                             D9='LTHX,LTHW', B14='0.5,1.0'),
    'Passenger Elevator': _PO, 'Observation Elevator': _PO,
    'Home Elevator': dict(_PO, D18='QCVN 32', D9='HOMI', B11='Machine Roomless', B14='0.3,0.4,0.63'),
    'Car Elevator': dict(_PO, D18='EN 81-1 with China certificate', B18='4 Panels Center Opening,6 Panels Center Opening',
                         D9='LTHX CAR,LTHW CAR', B12='Left,Right', B14='0.5,1.0'),
    'Dumbwaiter Elevator': dict(_PO, D18='Standard', B18='Window,Floor', D9='LTC', B11='Machine Roomless', B14='0.4'),
}
# GetDataFromOtherSheet: ô COD <- cột sheet Database
DB_MAP = {'B31': 'E', 'B32': 'F', 'B37': 'V', 'B38': 'V', 'D27': 'G', 'D30': 'J', 'D37': 'W', 'D38': 'W',
          'B42': 'L', 'B43': 'M', 'D42': 'T', 'D43': 'U'}
APPLY_DA_BIET = {'30dff0324a357ed3c5b777eb00a86e71971717af': 'R9'}  # dấu vân tay macro Apply đã kiểm
THU_MUC_MAU = r'C:\Users\Win\OneDrive\00. Project\Phuong_An\02_San_pham\COD_Template'


def mau_moi_nhat(thu_muc=THU_MUC_MAU):
    """File COD mẫu có số R lớn nhất (COD_Template_Official_R9.xlsm, ..._R10.xlsm). None nếu không có."""
    ds = [p for p in Path(thu_muc).glob('*.xlsm') if not p.name.startswith('~$')] if Path(thu_muc).is_dir() else []
    so_r = lambda p: int(m.group(1)) if (m := re.search(r'_R(\d+)', p.stem, re.I)) else -1
    return str(max(ds, key=lambda p: (so_r(p), p.stat().st_mtime))) if ds else None


def doc_macro(path):
    """(danh sách xổ xuống theo loại đọc từ macro Apply, cảnh báo nếu macro khác bản đã kiểm). Không có oletools: (None, None)."""
    try:
        import hashlib
        from oletools.olevba import VBA_Parser
        src = next(code for _, _, _, code in VBA_Parser(str(path)).extract_macros() if 'Sub Apply()' in code)
    except Exception:
        return None, None
    a = src[src.index('Sub Apply()'):]
    a = a[:a.index('End Sub')]
    dv, cur, addr = {}, [], None
    for line in a.splitlines():
        if re.search(r'\b(?:ElseIf|If)\s+elevatorType\s*=', line) and '<>' not in line:
            cur = re.findall(r'elevatorType\s*=\s*"([^"]+)"', line)
        elif re.match(r'\s*End If', line):
            cur = []
        if m := re.search(r'With Range\("([A-Z]+\d+)"\)\.Validation', line):
            addr = m.group(1)
        if (m := re.search(r'Formula1:="([^"]*)"', line)) and addr:
            for t in cur:
                dv.setdefault(t, {})[addr] = m.group(1)
    vt = hashlib.sha1(re.sub(r'\s+', '', a).encode()).hexdigest()
    canh_bao = None if vt in APPLY_DA_BIET else (
        'Macro Apply trong COD mẫu này khác bản R9 đã kiểm: danh sách xổ xuống đã đọc theo mẫu mới, '
        'nhưng phần khoá ô vẫn theo R9. Mở file COD xuất ra kiểm lại, hoặc nhờ Claude cập nhật phần mềm.')
    return dv or None, canh_bao


DU_AN = {'B5': 'Mã dự án (Project No.)', 'B7': 'Tên dự án', 'B8': 'Địa chỉ dự án', 'D4': 'Khách hàng',
         'D7': 'Loại khách hàng', 'B4': 'Nhân viên kinh doanh', 'D5': 'Vị trí dự án'}
GHI_CHU = [f'A{r}' for r in range(70, 80)]


def khoa_o(loai, cau_hinh):
    """Các vùng macro Apply khoá lại (Locked) trước khi bảo vệ sheet."""
    k = []
    if cau_hinh == 'Standard':
        k += ['B10', 'B16:B18', 'B35', 'B37:B40', 'D17:D18', 'B42:B44', 'D26:D34', 'D37:D39', 'D42:D44', 'D35']
    if loai in ('Home Elevator', 'Dumbwaiter Elevator', 'Car Elevator'):
        k.append('D18')
    if loai not in ('Freight Elevator', 'Car Elevator'):
        k += ['B68', 'D68']
    if loai == 'Firefighter Elevator':
        k += ['D32', 'B42', 'D42']
    if loai == 'Dumbwaiter Elevator':
        k += ['B42:B44', 'B33:B35', 'D32:D35', 'D29']
    if loai == 'Home Elevator':
        k.append('B35')
    return k + ['D46', 'D26', 'A1', 'D1', 'D28:D29', 'D31', 'B31:B32', 'D23:D24', 'D40', 'E37:F37', 'E38:I40']


def bi_khoa(addr, loai, cau_hinh):
    c, r = re.match(r'([A-Z]+)(\d+)', addr).groups()
    for v in khoa_o(loai, cau_hinh):
        a, b = (v.split(':') + [v])[:2]
        c1, r1 = re.match(r'([A-Z]+)(\d+)', a).groups()
        c2, r2 = re.match(r'([A-Z]+)(\d+)', b).groups()
        if c1 <= c <= c2 and int(r1) <= int(r) <= int(r2):
            return True
    return False


def la_cod(ws):
    return str(ws['B1'].value or '').startswith('CONTRACT ORDERING')


def _x14_dv(path, sheet_name):
    """Danh sách xổ xuống dạng x14 (tham chiếu sheet khác) mà openpyxl bỏ qua: {ô: công thức}."""
    z = zipfile.ZipFile(path)
    ns = {'m': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main',
          'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'}
    wb = ET.fromstring(z.read('xl/workbook.xml'))
    rid = next(s.get(f'{{{ns["r"]}}}id') for s in wb.find('m:sheets', ns) if s.get('name') == sheet_name)
    rels = ET.fromstring(z.read('xl/_rels/workbook.xml.rels'))
    target = next(r.get('Target') for r in rels if r.get('Id') == rid).lstrip('/')
    xml = z.read(target if target.startswith('xl/') else 'xl/' + target).decode('utf-8')
    out = {}
    for blk in re.findall(r'<x14:dataValidation\b.*?</x14:dataValidation>', xml, re.S):
        f = re.search(r'<x14:formula1>\s*<xm:f>(.*?)</xm:f>', blk, re.S)
        sq = re.search(r'<xm:sqref>(.*?)</xm:sqref>', blk)
        if f and sq:
            for rng in sq.group(1).split():
                for c in _o(rng):
                    out[c] = f.group(1).replace('&amp;', '&').replace('&quot;', '"')
    return out


def _o(rng):
    """Vùng 'B46:B53' -> từng ô."""
    c1, r1, c2, r2 = range_boundaries(rng)
    return [f'{get_column_letter(c)}{r}' for r in range(r1, r2 + 1) for c in range(c1, c2 + 1)]


def _gia_tri(wb, ws, f):
    """Công thức danh sách -> các lựa chọn. Hỗ trợ "a,b,c", vùng ô (cùng sheet / sheet khác), tên định nghĩa."""
    f = str(f or '').strip().lstrip('=')
    if f.startswith('"'):
        return [x.strip() for x in f.strip('"').split(',') if x.strip()]
    if f in wb.defined_names:
        f = wb.defined_names[f].attr_text
    m = re.fullmatch(r"(?:'?([^'!]+)'?!)?(\$?[A-Z]+\$?\d+(?::\$?[A-Z]+\$?\d+)?)", f)
    if not m:
        return []  # INDIRECT/OFFSET...: để nhập tự do
    sh = wb[m.group(1)] if m.group(1) else ws
    c1, r1, c2, r2 = range_boundaries(m.group(2).replace('$', ''))
    out = []
    for row in sh.iter_rows(min_row=r1, max_row=r2, min_col=c1, max_col=c2, values_only=True):
        for v in row:
            if v not in (None, '') and str(v) not in out:
                out.append(str(v))
    return out


def doc_mau(path):
    """Đọc COD mẫu -> dict: loại thang, cấu hình, mẫu cabin theo loại, các trường (nhãn, mặc định, lựa chọn) theo loại."""
    path = str(path)
    wf = openpyxl.load_workbook(path)                  # để biết ô công thức
    wv = openpyxl.load_workbook(path, data_only=True)  # giá trị
    tmp = wv['TempData']
    loai = [str(tmp.cell(r, 1).value) for r in range(2, 20) if tmp.cell(r, 1).value]
    cau_hinh = [str(tmp.cell(r, 2).value) for r in range(2, 20) if tmp.cell(r, 2).value]
    db = []
    for row in wv['Database'].iter_rows(min_row=3):
        if row[1].value and row[3].value:
            db.append({'type': str(row[1].value), 'config': str(row[2].value or ''), 'model': str(row[3].value),
                       **{get_column_letter(c.column): c.value for c in row if c.value is not None}})
    base = next(ws for ws in wf.worksheets if ws.sheet_state == 'visible' and la_cod(ws))
    cong_thuc = {c.coordinate for row in base.iter_rows(max_col=4) for c in row if c.data_type == 'f'}
    type_dv, canh_bao = doc_macro(path)
    type_dv = type_dv or TYPE_DV
    # Danh sách xổ xuống: của chính sheet COD (Apply chỉ chép giá trị từ sheet loại thang, không chép Validation),
    # trừ các ô macro Apply đặt riêng theo loại thang (type_dv)
    goc = 'Main' if 'Main' in wf.sheetnames else base.title
    dv_goc = {}
    for d in wf[goc].data_validations.dataValidation:
        if d.type == 'list':
            for r in d.sqref.ranges:
                for c in _o(r.coord):
                    dv_goc[c] = d.formula1
    dv_goc.update(_x14_dv(path, goc))
    truong = {}
    for lt in loai:
        if TYPE_SHEET.get(lt) not in wv.sheetnames:
            continue
        ws = wv[TYPE_SHEET[lt]]
        dv = {**dv_goc, **{a: f'"{v}"' for a, v in type_dv.get(lt, {}).items()}}
        ds, muc = [], 'THÔNG TIN COD'
        for r in range(2, 69):
            tieu_de = lambda x: isinstance(x, str) and '/' in x and x.split('/')[0].strip().isupper()
            a = ws.cell(r, 1).value
            if tieu_de(a) and ws.cell(r, 2).value is None:
                muc = a.split('/')[-1].strip().split('  ')[0].strip() or a
                continue
            for col in (1, 3):
                nhan = ws.cell(r, col).value
                if not nhan or not str(nhan).strip() or tieu_de(nhan):
                    continue
                addr = f'{get_column_letter(col + 1)}{r}'
                lines = [x.strip() for x in str(nhan).split('\n') if x.strip()]
                ds.append({'addr': addr, 'muc': muc, 'nhan': lines[-1] if len(lines) > 1 else lines[0],
                           'en': lines[0], 'mac_dinh': ws.cell(r, col + 1).value, 'cong_thuc': addr in cong_thuc,
                           'chon': _gia_tri(wv, wv[goc], dv[addr]) if addr in dv else []})
        truong[lt] = ds
    return {'path': path, 'loai': loai, 'cau_hinh': cau_hinh, 'db': db, 'truong': truong,
            'type_dv': type_dv, 'canh_bao': canh_bao}


def mau_cabin(mau, loai):
    return list(dict.fromkeys(d['model'] for d in mau['db'] if d['type'] == loai))


def ap_cabin(mau, t, model):
    """Như GetDataFromOtherSheet: điền các ô theo mẫu cabin."""
    t['v']['D26'] = model
    d = next((d for d in mau['db'] if d['model'] == model), None)
    if d:
        for addr, col in DB_MAP.items():
            t['v'][addr] = d.get(col)


def thang_moi(mau, loai, cau_hinh='Standard', model=None, ten='L1'):
    """Dữ liệu 1 thang như sau khi bấm Apply."""
    t = {'ten': ten, 'loai': loai, 'cau_hinh': cau_hinh, 'v': {}}
    for f in mau['truong'][loai]:
        if not f['cong_thuc'] and f['addr'] != 'D21':
            t['v'][f['addr']] = f['mac_dinh']
    t['v'].update({'B2': cau_hinh, 'B3': dt.date.today().strftime('%d/%m/%Y'), 'B9': ten, 'B10': loai})
    ap_cabin(mau, t, model or (mau_cabin(mau, loai) or [''])[0])
    return t


def ten_sheet(s, da_co):
    s = re.sub(r'[\[\]:*?/\\]', '-', str(s or 'Thang')).strip("'")[:31] or 'Thang'
    goc, i = s, 2
    while s.lower() in {x.lower() for x in da_co}:
        s = f'{goc[:28]}({i})'
        i += 1
    return s


def gia_tri_excel(val):
    """Chuỗi số nguyên -> số; 'dd/mm/yyyy' -> datetime (tránh Excel hiểu nhầm tháng/ngày); None -> ''."""
    if val is None:
        return ''
    if isinstance(val, str):
        s = val.strip()
        if re.fullmatch(r'\d{1,9}', s):
            return int(s)
        if m := re.fullmatch(r'(\d{1,2})/(\d{1,2})/(\d{4})', s):
            return dt.datetime(int(m.group(3)), int(m.group(2)), int(m.group(1)))
    return val


def kiem_tra_excel():
    """Kiểm tra máy gọi được COM và mở được Excel không. Trả chuỗi kết quả (để hiện cho anh / CI đọc)."""
    import traceback
    dong = []
    try:
        import pythoncom, win32com.client
        pythoncom.CoInitialize()
        win32com.client.Dispatch('Scripting.Dictionary')
        dong.append('COM: OK')
        try:
            xl = win32com.client.DispatchEx('Excel.Application')
            dong.append(f'Excel: OK (phiên bản {xl.Version})')
            xl.Quit()
        except Exception as e:
            dong.append(f'Excel: KHÔNG MỞ ĐƯỢC qua COM: {e}')
    except Exception:
        dong.append('COM: LỖI\n' + traceback.format_exc())
    return '\n'.join(dong)


def ghi_excel(mau_path, out_path, du_an, thang, excel=None, type_dv=None):
    """Mở COD mẫu bằng Excel, chép sheet thang cho từng thang, điền dữ liệu, xoá sheet thang cũ, lưu .xlsm.
    excel: đối tượng Excel.Application (để test); mặc định mở Excel thật qua pywin32."""
    own = excel is None
    if own:
        import pythoncom, win32com.client
        pythoncom.CoInitialize()  # gọi từ luồng phụ của giao diện
        excel = win32com.client.DispatchEx('Excel.Application')
    excel.Visible = False
    excel.DisplayAlerts = False
    excel.EnableEvents = False  # tránh Worksheet_Change tự bảo vệ sheet giữa chừng
    excel.AutomationSecurity = 1  # cho phép macro của file này
    wb, buoc = None, 'mở Excel'
    try:
        buoc = 'mở COD mẫu'
        wb = excel.Workbooks.Open(str(Path(mau_path).resolve()), 0)
        buoc = 'tìm sheet thang'
        ds = wb.Worksheets  # COM đánh số từ 1: không dùng for ... in (pywin32 gọi Item(0) -> lỗi BADINDEX)
        tat_ca = [ds.Item(i) for i in range(1, ds.Count + 1)]
        cu = [ws for ws in tat_ca if ws.Visible == -1 and str(ws.Range('B1').Value or '').startswith('CONTRACT ORDERING')]
        if not cu:
            raise ValueError('COD mẫu không có sheet thang nào (ô B1 = CONTRACT ORDERING DATA)')
        for i, ws in enumerate(cu):  # đổi tên trước để tên mới không trùng
            ws.Unprotect(MAT_KHAU)
            ws.Name = f'zz_cu_{i}'
        base, sau, ten_da_co = cu[0], cu[-1], []
        for t in thang:
            buoc = f'tạo sheet thang {t["ten"]}'
            base.Copy(None, sau)
            ws = wb.Worksheets(sau.Index + 1)
            sau = ws
            ws.Name = ten = ten_sheet(t['ten'], ten_da_co)
            ten_da_co.append(ten)
            ws.Unprotect(MAT_KHAU)
            ws.Activate()
            for addr, f in (type_dv or TYPE_DV).get(t['loai'], {}).items():
                v = ws.Range(addr).Validation
                v.Delete()
                v.Add(3, 1, 1, f)  # xlValidateList, xlValidAlertStop, xlBetween
            ws.Cells.Locked = False
            for r in khoa_o(t['loai'], t['cau_hinh']):
                ws.Range(r).Locked = True
            gia_tri = {**t['v'], **du_an}
            for addr, val in gia_tri.items():
                if addr != 'D21' and not ws.Range(addr).HasFormula:
                    ws.Range(addr).Value = gia_tri_excel(val)
            for i, dong in enumerate(t.get('ghi_chu', [])[:len(GHI_CHU)]):
                ws.Range(GHI_CHU[i]).Value = dong
            if gia_tri.get('D21'):
                ws.Range('D21').Value = gia_tri['D21']
                if gia_tri['D21'] in ('Concrete', 'Concrete at floor and middle beam', 'Steel'):
                    ws.Range('D23:D24').Value = ''  # như Worksheet_Change của mẫu
            ws.Protect(MAT_KHAU, False, True, True, False, True, True, False, True, True)
        buoc = 'xoá sheet thang cũ và lưu file'
        for ws in cu:
            ws.Delete()
        try:
            excel.Run(f"'{wb.Name}'!SubClearSpecs")  # xoá Specs của dự án cũ (macro không có MsgBox)
        except Exception:
            pass
        wb.Worksheets(1).Activate()
        Path(out_path).parent.mkdir(parents=True, exist_ok=True)
        wb.SaveAs(str(Path(out_path).resolve()), 52)  # xlOpenXMLWorkbookMacroEnabled
    except Exception as e:
        raise RuntimeError(f'Lỗi khi {buoc}: {e}') from e
    finally:
        if wb is not None:
            wb.Close(False)
        excel.EnableEvents = True
        if own:
            excel.Quit()
    return out_path


def duong_dan_cod(goc, du_an, hom_nay=None):
    """Phuong_An/04_Du_an/<Mã DA>_<Tên>/01_Input/YYYYMMDD_COD_<Mã DA>_vN.xlsm (dùng lại thư mục đã có mã đó)."""
    hom_nay = hom_nay or dt.date.today()
    ma = str(du_an.get('B5') or 'CHUA-CO-MA').strip()
    ten = re.sub(r'[\\/:*?"<>|]', '_', f'{ma}_{du_an.get("B7") or ""}'.strip('_'))
    da = Path(goc) / '04_Du_an' / ten
    if (Path(goc) / '04_Du_an').exists():
        da = next((d for d in sorted((Path(goc) / '04_Du_an').glob(f'{ma}_*')) if d.is_dir()), da)
    stem, n = f'{hom_nay:%Y%m%d}_COD_{ma}_v', 1
    while (da / '01_Input' / f'{stem}{n}.xlsm').exists():
        n += 1
    return da / '01_Input' / f'{stem}{n}.xlsm'


def luu_du_an(path, mau_path, du_an, thang):
    Path(path).write_text(json.dumps({'mau': str(mau_path), 'du_an': du_an, 'thang': thang},
                                     ensure_ascii=False, indent=1, default=str), encoding='utf-8')


def mo_du_an(path):
    return json.loads(Path(path).read_text(encoding='utf-8'))
