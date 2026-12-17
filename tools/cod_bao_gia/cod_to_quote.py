"""COD Linvol (.xlsm) -> file báo giá Midea (.xlsx)

    python cod_to_quote.py "ELV-xxxx - COD ....xlsm"  [-o BaoGia.xlsx] [--so-bg HCM-MD-081226/1]

Lấy từ COD: thông tin dự án, danh sách thang, thông số kỹ thuật, giá lắp đặt (bảng InstallationCost).
Cần nhập tay sau khi xuất (ô VÀNG, sheet "Tính giá"): giá thiết bị Linvol, % lợi nhuận PPP.
"""
import argparse, datetime as dt, json, re, shutil, subprocess, sys, tempfile
from copy import copy
from pathlib import Path

import warnings
import openpyxl
warnings.filterwarnings("ignore", module="openpyxl")
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L

HERE = Path(__file__).parent
TEMPLATE = HERE / 'mau_bao_gia.xlsx'
IMG_DIR = HERE / 'anh'                       # ảnh đóng gói sẵn
ANH_MAY = Path(r'C:\Users\Win\OneDrive\00. Project\Phuong_An\02_San_pham\Anh_thang')  # ảnh anh tự thêm/cập nhật, ưu tiên


def anh(code):
    """Đường dẫn ảnh <code>.png: thư mục ảnh trên máy trước, rồi ảnh đóng gói."""
    for d in (ANH_MAY, IMG_DIR):
        f = Path(d) / f'{code}.png'
        if f.exists():
            return f
    return IMG_DIR / f'{code}.png'
VAL_W = 26  # độ rộng cột giá trị sheet Technical
CATALOG_LINK = 'https://drive.google.com/file/d/1TW9Ve28kkQzNkSULXE0lfhDbWcMfMgK4/view?usp=sharing'

# ---------------------------------------------------------------- dịch giá trị COD
STS = 'Thép Inox sọc nhuyễn\n不锈钢拉丝面\nHairline Stainless Steel'
YES, NO = 'Có\n有/Yes', 'Không\n不/No'
TR = {
    'STS-HL': STS,
    'Powder coated steel (RAL7032)': 'Thép sơn tĩnh điện màu RAL7032\n静电喷涂钢板（RAL7032 色）\nPowder coated steel plate RAL7032',
    'Marble': 'Đá cẩm thạch\n大理石/Marble',
    'Steel': 'Thép tấm gân\n花纹钢板/Steel Checkered Plate',
    'Steel checkered plate': 'Thép tấm gân\n花纹钢板/Steel Checkered Plate',
    'Yes': YES, 'None': NO, 'No': NO,
    'Simplex': 'Điều khiển đơn\n单梯控制/Simplex',
    'Duplex': 'Điều khiển nhóm 2 thang\n并联控制/Duplex',
    '2 Panels Center Opening': 'Cửa mở giữa 2 cánh\n两面板中分式开门/2 Panels Center Opening',
    '4 Panels Center Opening': 'Cửa mở giữa 4 cánh\n四面板中分式开门/4 Panels Center Opening',
    '2 Panels Side Opening': 'Cửa mở lùa 2 cánh\n两面板旁开式开门/2 Panels Side Opening',
    'Single': 'Mở 1 phía\n单向开门/Single',
    'Through': 'Mở 2 phía\n贯通门/Through',
    'Light Curtain': 'Màn quang\n光幕/Light Curtain',
    'Narrow Jamb': 'Khung bảng hẹp\n窄门框/Narrow Jamb',
    'Wide Jamb': 'Khung bảng rộng\n宽门框/Wide Jamb',
    'Machine Room': 'Có phòng máy\n有机房/Machine Room',
    'Machine Roomless': 'Không phòng máy\n无机房/Machine Roomless',
    'Integrated Type (Steel)': 'Trần liền khối bằng thép\n一体式吊顶/Integrated Type (Steel)',
    'H=0, LED Light': 'Đèn LED\nLED灯/LED Light',
    'H=0, Fast blowing industrial fan': 'Quạt thổi công nghiệp\n工业风扇/Industrial fan',
    'Rubber': 'Cao su\n橡胶/Rubber',
    '03 pcs At Three Walls': '3 cái tường sau và bên\n3个在三面墙/3 pcs At Three Walls',
    '02 pcs At Side Wall': '2 cái tường bên\n2个在侧墙/2 pcs at Side Wall',
    'English': 'Tiếng Anh\n英语/English',
    'Network Cable': 'Dây cáp mạng\n网线/Network Cable',
    'Left': 'Bên trái\n左侧/Left', 'Right': 'Bên phải\n右侧/Right', 'Rear': 'Phía sau\n后侧/Rear',
}
TYPE_TR = {
    ('Firefighter Elevator', None): 'Thang máy chữa cháy\n消防电梯\nFirefighter Elevator',
    ('Passenger Elevator', 'Machine Room'): 'Thang tải người, có phòng máy\n有机房客梯\nPassenger elevator with machine room',
    ('Passenger Elevator', 'Machine Roomless'): 'Thang tải người, không phòng máy\n无机房客梯\nPassenger elevator without machine room',
    ('Freight Elevator', 'Machine Room'): 'Thang tải hàng, có phòng máy\n有机房货梯\nFreight elevator with machine room',
    ('Freight Elevator', 'Machine Roomless'): 'Thang tải hàng, không phòng máy\n无机房货梯\nFreight elevator without machine room',
}
CHUA_DICH = set()  # giá trị COD chưa có trong TR -> in ra để bổ sung


def tr(v):
    if v in (None, ''):
        return ''
    if isinstance(v, (int, float)):
        return v
    v = v.strip()
    if v in TR:
        return TR[v]
    if re.search(r'[A-Za-z]{3}', v) and not re.fullmatch(r'[A-Z]{1,5}[-\d][\w-]*', v):
        CHUA_DICH.add(v)
    return v


def num(v):
    try:
        f = float(str(v).replace(',', '.'))
        return int(f) if f.is_integer() else f
    except (TypeError, ValueError):
        return v


# ---------------------------------------------------------------- đọc COD
def key(label):
    return re.split(r'\n|  |[一-鿿]', str(label).strip())[0].strip()


def mo_file(path):
    """Mở .xlsx/.xlsm, hoặc .json do Văn phòng 3D trích từ Excel:
    {"sheets": [{"name", "hidden", "rows": [[giá trị ô, ...], ...]}]}."""
    if str(path).lower().endswith('.json'):
        wb = openpyxl.Workbook()
        wb.remove(wb.active)
        for sh in json.load(open(path, encoding='utf-8'))['sheets']:
            ws = wb.create_sheet(sh['name'][:31])
            ws.sheet_state = 'hidden' if sh.get('hidden') else 'visible'
            for r in sh['rows']:  # SheetJS giữ \r\n, openpyxl đọc xlsm ra \n
                ws.append([v.replace('\r\n', '\n') if isinstance(v, str) else v for v in r])
        return wb
    return openpyxl.load_workbook(path, data_only=True)


def read_cod(path):
    wb = mo_file(path)
    lifts = []
    for ws in wb.worksheets:
        if ws.sheet_state != 'visible' or not str(ws['B1'].value or '').startswith('CONTRACT ORDERING'):
            continue
        d, rows, sec = {}, {}, None
        for r in range(1, ws.max_row + 1):
            a = ws.cell(r, 1).value
            if isinstance(a, str) and a.isupper() and '/' in a:          # tiêu đề nhóm
                sec = a.split('/')[0].strip()
                continue
            for c in (1, 3):
                lab = ws.cell(r, c).value
                if lab and str(lab).strip():
                    k = key(lab)
                    d[k] = ws.cell(r, c + 1).value
                    rows.setdefault(sec, []).append((str(lab).strip(), k))
        d['_sections'] = rows
        lifts.append(d)
    if not lifts:
        sys.exit('Không tìm thấy sheet COD nào (ô B1 phải là "CONTRACT ORDERING DATA").')
    return lifts, install_table(wb)


def install_table(wb):
    """Đọc bảng InstallationCost (TABLE 1: giá/thang, TABLE 2: giá/điểm dừng thêm)."""
    if 'InstallationCost' not in wb.sheetnames:
        return [], []
    ws = wb['InstallationCost']
    t1, t2, cur, model = [], [], None, None
    for r in range(1, ws.max_row + 1):
        b = ws.cell(r, 2).value
        if b == 'TABLE 1':
            cur = t1
        elif b == 'TABLE 2':
            cur = t2
        elif cur is not None and isinstance(b, (int, float)):
            model = ws.cell(r, 4).value or model
            cap, cond, price = ws.cell(r, 5).value, ws.cell(r, 7).value, ws.cell(r, 8).value
            if isinstance(cap, (int, float)) and isinstance(price, (int, float)) and cond:
                cur.append((str(model).strip(), cap, str(cond).replace(' ', ''), price))
    return t1, t2


def install_cost(tables, model, load, stops):
    t1, t2 = tables
    model = str(model).split('(')[0].strip()
    caps = sorted({c for m, c, *_ in t1 if m == model and c >= load})
    if not caps:
        return None
    cap = caps[0]

    def ok(cond, n):
        op, lim = re.match(r'([<>]=?)(\d+)', cond).groups()
        return {'<=': n <= int(lim), '<': n < int(lim), '>': n > int(lim), '>=': n >= int(lim)}[op]

    rows = [(c, p) for m, cp, c, p in t1 if m == model and cp == cap]
    base = next((p for c, p in rows if ok(c, stops)), max(p for c, p in rows))
    extra = 0
    for m, cp, c, p in t2:                      # mỗi điểm dừng trên 5
        if m == model and cp == cap and stops > 5:
            lim = int(re.sub(r'\D', '', c))
            n = max(0, min(stops, lim) - 5) if c.startswith('<') else max(0, stops - max(lim, 5))
            extra += n * p
    return base + extra


# ---------------------------------------------------------------- tiện ích sheet
def unmerge_from(ws, row):
    for m in list(ws.merged_cells.ranges):
        if m.min_row >= row:
            ws.unmerge_cells(str(m))


def clear(ws, r0, r1, c0, c1):
    """Xoá nội dung + định dạng, bỏ ẩn dòng và ngắt trang cũ của mẫu."""
    from openpyxl.worksheet.pagebreak import RowBreak
    ws.row_breaks = RowBreak()
    for r in range(r0, r1 + 1):
        if r in ws.row_dimensions:
            ws.row_dimensions[r].hidden = False
    for row in ws.iter_rows(min_row=r0, max_row=r1, min_col=c0, max_col=c1):
        for c in row:
            c.value = None
            c.style = 'Normal'


def snap(cell):
    return dict(font=copy(cell.font), fill=copy(cell.fill), border=copy(cell.border),
                alignment=copy(cell.alignment), number_format=cell.number_format)


def put(cell, value, st=None):
    cell.value = value
    for k, v in (st or {}).items():
        setattr(cell, k, copy(v))


def lines(text, width):
    """Số dòng sau khi Excel tự xuống dòng (chữ Hán tính 2 ký tự)."""
    cpl = max(width * 1.05, 1)
    return sum(max(1, -(-sum(2 if '\u4e00' <= ch <= '\u9fff' else 1 for ch in ln) // int(cpl)))
               for ln in str(text).split('\n'))


def height(label, vals, lab_w, val_w, per_line=13.5):
    n = max([lines(label, lab_w)] + [lines(v, val_w) for v in vals if v not in (None, '')])
    return n * per_line + 4


# ---------------------------------------------------------------- các sheet
def fill_letter(wb, info, so_bg, today):
    ws = wb['Thư']
    ws['E8'] = so_bg
    ws['E9'] = today.strftime('%d/%m/%Y')
    ws['E12'] = info['project']
    ws['E13'] = info['address']


def build_r1(wb, lifts):
    ws = wb['R1 List']
    row_st = {c: snap(ws.cell(13, c)) for c in range(3, 12)}
    tot_st = {(r, c): snap(ws.cell(r, c)) for r in (18, 19, 20) for c in range(3, 12)}
    tot_txt = [ws[f'C{r}'].value for r in (18, 19, 20)]
    h_row, h_tot = ws.row_dimensions[13].height, ws.row_dimensions[18].height
    unmerge_from(ws, 13)
    clear(ws, 13, 60, 3, 40)
    n = len(lifts)
    for i, e in enumerate(lifts):
        r = 13 + i
        vals = [i + 1, e['no'], e['model'], e['type_tr'], e['desc'], 'Trung Quốc\n中国\nChina', e['qty'],
                f"='Tính giá'!O{16 + i}", f'=J{r}*I{r}']
        for c, v in zip(range(3, 12), vals):
            put(ws.cell(r, c), v, row_st[c])
        ws.row_dimensions[r].height = max(h_row or 0, 44)
    t = 13 + n
    for k, r0 in enumerate((18, 19, 20)):
        r = t + k
        for c in range(3, 12):
            put(ws.cell(r, c), None, tot_st[(r0, c)])
        ws[f'C{r}'] = tot_txt[k]
        ws.merge_cells(f'C{r}:H{r}')
        ws.merge_cells(f'J{r}:K{r}')
        ws.row_dimensions[r].height = h_tot
    ws.merge_cells(f'I{t}:I{t + 2}')
    ws[f'I{t}'] = f'=SUM(I13:I{t - 1})'
    ws[f'J{t}'] = f'=SUM(K13:K{t - 1})'
    ws[f'C{t + 1}'] = 'VAT'
    ws[f'J{t + 2}'] = f'=J{t}+J{t + 1}'
    ws.print_area = f'B2:L{t + 3}'
    return t + 1


def build_technical(wb, lifts, year):
    ws = wb['Technical']
    st_sec, st_lab, st_val = snap(ws['C12']), snap(ws['C13']), snap(ws['D13'])
    st_val.update(alignment=Alignment(horizontal='center', vertical='center', wrap_text=True))
    unmerge_from(ws, 12)
    clear(ws, 12, 200, 3, 40)
    n = len(lifts)
    last_col = 3 + n
    for j in range(n):
        ws.column_dimensions[L(4 + j)].width = VAL_W
    for j in range(n, 12):
        ws.column_dimensions[L(4 + n + j)].width = 9

    g = lambda e, k: e['raw'].get(k)
    spec = [
        ('A. THÔNG TIN TỔNG QUÁT/概况信息/General Information', None),
        ('Mã số thang\n电梯编号/Elevator No.', lambda e: e['no']),
        ('Loại thang\n电梯类型/Elevator Type', lambda e: e['type_tr']),
        ('Ký hiệu Thang\n电梯型号/Elevator Model', lambda e: e['model']),
        ('Nhãn hiệu\n品牌/Brand', lambda e: 'Linvol'),
        ('Tiêu chuẩn\n标准代码 /Standard Code', lambda e: g(e, 'Standard Code')),
        ('Xuất xứ\n产地/Origin', lambda e: 'Trung Quốc\n中国/China'),
        ('Số lượng\n数量/Quantity', lambda e: e['qty']),
        ('Tải trọng (kg)\n额定载重(公斤)/Rated Load', lambda e: e['load']),
        ('Tốc độ (m/s)\n额定速度(米/秒)/Rated Speed', lambda e: num(g(e, 'Rated Speed (m/s)'))),
        ('Điều khiển\n操作控制/Operation Control', lambda e: tr(g(e, 'Operation Control'))),
        ('Kiểu phòng máy\n机房类型/Machine Room Type', lambda e: tr(g(e, 'Machine Room Type'))),
        ('Loại cửa\n门类型/Door Type', lambda e: tr(g(e, 'Door Type'))),
        ('Số tầng/Số điểm dừng/Số cửa\n楼层/停靠站/门数\nFloors/Stops/Doors', lambda e: e['fsd']),
        ('Kiểu cửa ra vào\n入口类型/Type Of Entrances', lambda e: tr(g(e, 'Type Of Entrances'))),
        ('Tầng phục vụ phía trước\n前服务楼层/Service Floor at Front', lambda e: g(e, 'Service Floor at Front')),
        ('Tầng phục vụ phía sau\n后服务楼层/Service Floor at Rear', lambda e: g(e, 'Service Floor at Rear')),
        ('Nguồn điện động lực\n主电源/Main Power', lambda e: str(g(e, 'Main Power Voltage') or '').replace('Phasese', 'Phases')),
        ('Nguồn điện chiếu sáng\n照明电源/Lighting Power', lambda e: g(e, 'Lighting Power')),
        ('Loại cáp kéo\n牵引钢丝绳种类/Traction Rope', lambda e: 'Cáp tròn\n圆形钢丝绳/Round Steel Wire Rope'),
        ('B. HỐ THANG & PHÒNG MÁY/井道与机房/Hoistways & Machine Room', None),
        ('Chiều rộng hố thang (mm)\n井道宽度(毫米)/Shaft Width', lambda e: num(g(e, 'Shaft Width (mm)'))),
        ('Chiều sâu hố thang (mm)\n井道深度(毫米)/Shaft Depth', lambda e: num(g(e, 'Shaft Depth (mm)'))),
        ('Chiều sâu hố Pit (mm)\n底坑深度(毫米)/Pit Depth', lambda e: num(g(e, 'Pit Depth (mm)'))),
        ('Chiều cao tầng trên cùng (mm)\n顶层高度(毫米)/Overhead Height', lambda e: num(g(e, 'Overhead Height (mm)'))),
        ('Chiều cao hành trình (mm)\n行程高度(毫米)/Travel Height', lambda e: num(g(e, 'Travel Height (mm)'))),
        ('Chiều cao phòng máy (mm)\n机房高度(毫米)/Machine Room Height', lambda e: num(g(e, 'Machine Room Height (mm)'))),
        ('C. BUỒNG THANG MÁY/轿厢/Cabin', None),
        ('Chiều rộng cabin (mm)\n轿厢内部宽度(毫米)/Car Inside Width', lambda e: num(g(e, 'Car Inside Width (mm)'))),
        ('Chiều sâu cabin (mm)\n轿厢内部深度(毫米)/Car Inside Depth', lambda e: num(g(e, 'Car Inside Depth (mm)'))),
        ('Tổng chiều cao Car (mm)\n轿厢总高度(毫米)/Total cabin height', lambda e: num(g(e, 'Total cabin height(mm)'))),
        ('Chiều rộng cửa (mm)\n门宽度(毫米)/Door Width', lambda e: num(g(e, 'Door Width (mm)'))),
        ('Chiều cao cửa (mm)\n门高度(毫米)/Door Height', lambda e: num(g(e, 'Door Height (mm)'))),
        ('Mẫu cabin\n轿厢型号/Car Model', lambda e: g(e, 'Car Model')),
        ('Loại trần\n吊顶类型/Ceiling Type', lambda e: tr(g(e, 'Ceiling Type'))),
        ('Vật liệu trần cabin\n吊顶材料/Ceiling Material', lambda e: tr(g(e, 'Ceiling Material'))),
        ('Chiếu sáng / thông gió trần\n吊顶规格/Ceiling Specification', lambda e: tr(g(e, 'Ceiling Specification'))),
        ('Vật liệu vách cabin\n轿厢壁材料/Car Wall Material', lambda e: tr(g(e, 'Car Wall Material'))),
        ('Vật liệu cửa cabin\n轿厢门材料/Car Door Material', lambda e: tr(g(e, 'Car door Material'))),
        ('Mẫu sàn cabin\n轿厢地板类型/Car Floor Type', lambda e: tr(g(e, 'Car Floor Type'))),
        ('Vật liệu sàn cabin\n轿厢地板材料/Car Floor Material', lambda e: tr(g(e, 'Car Floor Material'))),
        ('Loại tay vịn\n扶手类型(型号)/Handrail Type(Model)', lambda e: g(e, 'Handrail Type (Model)')),
        ('Số lượng tay vịn\n扶手数量/Quantity of Handrail', lambda e: tr(g(e, 'Quantity of Handrail'))),
        ('Giảm chấn vách cabin\n防撞条/Bumper', lambda e: bumper(e)),
        ('Cửa thoát hiểm nóc cabin\n活板门/Trap Door', lambda e: tr(g(e, 'Trap Door'))),
        ('Cảm biến cửa cabin\n门安全保护/Safety door protection', lambda e: tr(g(e, 'Safety door protection'))),
        ('D. CỬA TẦNG/层门/Landing Door', None),
        ('Vật liệu cửa tầng của tầng chính\n主楼层层门材料\nLanding Door Material For Main Floor', lambda e: tr(g(e, 'Landing Door Material For Main Floor'))),
        ('Vật liệu cửa tầng của tầng khác\n其他楼层层门材料\nLanding Door Material For Other Floors', lambda e: tr(g(e, 'Landing Door Material For Other Floors'))),
        ('Loại bao che tầng chính\n主楼层门套类型/Main Floor Jamb Type', lambda e: tr(g(e, 'Main Floor Jamb Type'))),
        ('Loại bao che tầng khác\n其他楼层门套类型/Other Floors Jamb Type', lambda e: tr(g(e, 'Other Floors Jamb Type'))),
        ('Vật liệu bao che tầng chính\n主楼层门套材料\nMain Floor Jamb Material', lambda e: tr(g(e, 'Main Floor Jamb Material'))),
        ('Vật liệu bao che tầng khác\n其他楼层门套材料\nOther Floors Jamb Material', lambda e: tr(g(e, 'Other Floors Jamb Material'))),
        ('Cửa tầng chống cháy\n防火层门/Fireproof Landing Door', lambda e: g(e, 'Fireproof Landing Door')),
        ('E. HỆ ĐIỀU KHIỂN/控制系统/Control System', None),
        ('Bộ điều khiển\n控制系统/Controller', lambda e: 'Biến đổi điện áp – Biến đổi tần số\n变压变频控制/VVVF'),
        ('Động cơ\n电动机/Machine', lambda e: 'Động cơ không hộp số\n无齿轮曳引机/Gearless Traction Machine'),
        ('Bảng điều khiển cabin COP\n轿厢操纵盘/Car Operation Panel', lambda e: g(e, 'COP (Car Operation Panel)')),
        ('Vật liệu COP\nCOP 材料/COP Material', lambda e: tr(g(e, 'COP Material'))),
        ('Bảng gọi tầng LOP\n层站操作盘/Landing Operation Panel', lambda e: g(e, 'LOP (Landing Operation Panel)')),
        ('Vật liệu LOP\nLOP 材料/LOP Material', lambda e: tr(g(e, 'LOP Material'))),
        ('Ngôn ngữ hiển thị\n语言/Language', lambda e: tr(g(e, 'Language'))),
    ]
    # Nhóm F, G, H: lấy nguyên các mục COD có chọn ở ít nhất 1 thang
    for sec, title, blank in (('OPTIONAL FUNCTIONS', 'F. CHỨC NĂNG TÙY CHỌN/可选功能/Optional Functions', NO),
                              ('OTHER OPTIONS', 'G. LỰA CHỌN KHÁC/其他要求/Other Options', ''),
                              ('OTHER REQUIREMENTS', 'H. CÁC YÊU CẦU PHÁT SINH KHÁC/其他要求/Other Requirements', '')):
        items = [(lab, k) for lab, k in lifts[0]['raw']['_sections'].get(sec, [])
                 if any(str(e['raw'].get(k) or '').strip() for e in lifts)]
        if items:
            spec.append((title, None))
            for lab, k in items:
                spec.append((lab, lambda e, k=k, b=blank: tr(e['raw'].get(k)) or b))

    r = 12
    for lab, fn in spec:
        if fn is None:
            put(ws.cell(r, 3), lab, st_sec)
            ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=last_col)
            ws.row_dimensions[r].height = 18
        else:
            vals = [fn(e) for e in lifts]
            if all(v in (None, '') for v in vals):
                continue                                   # bỏ dòng trống ở mọi thang
            put(ws.cell(r, 3), lab, st_lab)
            for j, v in enumerate(vals):
                put(ws.cell(r, 4 + j), v, st_val)
            ws.row_dimensions[r].height = height(lab, vals, ws.column_dimensions['C'].width, VAL_W)
        r += 1
    r += 1
    put(ws.cell(r, 3), f'TẤT CẢ THIẾT BỊ THANG MÁY ĐƯỢC SẢN XUẤT ĐỒNG BỘ, MỚI 100%, NĂM SẢN XUẤT {year} HOẶC MỚI HƠN BỞI NHÀ MÁY LINVOL.',
        dict(font=Font(bold=True)))
    put(ws.cell(r + 2, 3), 'Link Catalogue:', dict(font=Font(bold=True)))
    ws.cell(r + 2, 4).value = CATALOG_LINK
    ws.cell(r + 2, 4).hyperlink = CATALOG_LINK
    ws.cell(r + 2, 4).font = Font(color='0563C1', underline='single')
    ws.print_area = f'B2:{L(last_col + 1)}{r + 3}'


def bumper(e):
    t = e['raw'].get('Bumper')
    if t in (None, '', 'None'):
        return ''
    q = e['raw'].get('Number of Bumper') or ''
    return f'{tr(t)}:\n{q}'.strip()


def build_pricing(wb, lifts, after='R1 List'):
    if 'Tính giá' in wb.sheetnames:
        del wb['Tính giá']
    ws = wb.create_sheet('Tính giá', index=wb.sheetnames.index(after) + 1)
    YEL, BLU = PatternFill('solid', fgColor='FFF2CC'), PatternFill('solid', fgColor='DDEBF7')
    GRN, ORG = PatternFill('solid', fgColor='E2EFDA'), PatternFill('solid', fgColor='FCE4D6')
    HDR = PatternFill('solid', fgColor='1F4E78')
    thin = Side(style='thin', color='999999')
    BOX = Border(left=thin, right=thin, top=thin, bottom=thin)
    NUM, PCT = '#,##0', '0.0%'
    CEN = Alignment(horizontal='center', vertical='center', wrap_text=True)

    def cell(ref, v, fmt=None, fill=None, bold=False, align=None, white=False):
        c = ws[ref]
        c.value, c.border = v, BOX
        if fmt: c.number_format = fmt
        if fill: c.fill = fill
        if bold or white: c.font = Font(bold=True, color='FFFFFF' if white else None)
        if align: c.alignment = align
        return c

    def hdr(ref, v):
        cell(ref, v, fill=HDR, white=True, align=CEN)

    ws['A1'] = 'BẢNG TÍNH GIÁ NỘI BỘ – THANG MÁY LINVOL (KHÔNG GỬI KHÁCH)'
    ws['A1'].font = Font(bold=True, size=14, color='1F4E78')
    ws['A2'] = '=Thư!D12&Thư!E12&"   |   "&Thư!D8&Thư!E8'
    ws['A2'].font = Font(italic=True)
    ws['A3'] = 'Chú thích:  ô VÀNG = nhập tay  |  XANH DƯƠNG = giá vốn  |  XANH LÁ = giá chào khách  |  CAM = lợi nhuận PPP'
    ws['A3'].font = Font(italic=True, color='808080')

    ws['A5'] = '1. THÔNG SỐ ĐẦU VÀO'; ws['A5'].font = Font(bold=True, size=12)
    for i, (lab, v, f) in enumerate([
            ('% Lợi nhuận PPP cộng trên giá THIẾT BỊ', 0.10, PCT),
            ('% Lợi nhuận PPP cộng trên giá LẮP ĐẶT', 0.10, PCT),
            ('Chi phí xuống hàng (cả dự án)', 10_000_000, NUM),
            ('Chi phí quản lý (cả dự án)', 8_000_000, NUM),
            ('VAT thiết bị', 0.08, '0%'),
            ('VAT lắp đặt', 0.08, '0%')]):
        r = 6 + i
        ws.merge_cells(f'A{r}:D{r}')
        cell(f'A{r}', lab)
        cell(f'E{r}', v, f, YEL, bold=True)
    PT, PL, XH, QL, VT, VL = '$E$6', '$E$7', '$E$8', '$E$9', '$E$10', '$E$11'

    ws['A13'] = '2. CHI TIẾT TỪNG THANG (đơn giá / 1 thang, trước VAT)'; ws['A13'].font = Font(bold=True, size=12)
    for rng, t, f in [('A14:E14', 'THANG', None), ('F14:I14', 'GIÁ VỐN / THANG', BLU),
                      ('J14:K14', '% LỢI NHUẬN', YEL), ('L14:O14', 'GIÁ CHÀO / THANG', GRN),
                      ('P14:S14', 'THÀNH TIỀN (× số lượng)', ORG)]:
        ws.merge_cells(rng)
        cell(rng.split(':')[0], t, fill=f, bold=True, align=CEN)
    for j, h in enumerate(['STT', 'Mã thang', 'Loại thang', 'Model', 'SL',
                           'Thiết bị\n(Linvol)', 'Lắp đặt\n(bên thứ 3)', 'Chi phí khác\nphân bổ', 'Tổng vốn\n/thang',
                           'LN\nthiết bị', 'LN\nlắp đặt', 'Thiết bị', 'Lắp đặt', 'Chi phí khác', 'ĐƠN GIÁ CHÀO',
                           'Tổng vốn', 'Tổng chào', 'LỢI NHUẬN PPP', '% LN/\ngiá chào'], 1):
        hdr(f'{L(j)}15', h)
    ws.row_dimensions[15].height = 32

    first, n = 16, len(lifts)
    last = first + n - 1
    qty_total = f'SUM($E${first}:$E${last})'
    for k, e in enumerate(lifts):
        r = first + k
        cell(f'A{r}', k + 1, align=CEN)
        cell(f'B{r}', e['no'])
        cell(f'C{r}', e['type_tr'].split('\n')[0])
        cell(f'D{r}', e['model'])
        cell(f'E{r}', e['qty'], align=CEN)
        cell(f'F{r}', e.get('price'), NUM, YEL)
        cell(f'G{r}', e['install'], NUM, YEL)
        cell(f'H{r}', f'=({XH}+{QL})/{qty_total}', NUM, BLU)
        cell(f'I{r}', f'=F{r}+G{r}+H{r}', NUM, BLU, bold=True)
        cell(f'J{r}', f'={PT}', PCT, YEL)
        cell(f'K{r}', f'={PL}', PCT, YEL)
        cell(f'L{r}', f'=ROUND(F{r}*(1+J{r}),-3)', NUM, GRN)
        cell(f'M{r}', f'=ROUND(G{r}*(1+K{r}),-3)', NUM, GRN)
        cell(f'N{r}', f'=ROUND(H{r},-3)', NUM, GRN)
        cell(f'O{r}', f'=L{r}+M{r}+N{r}', NUM, GRN, bold=True)
        cell(f'P{r}', f'=I{r}*E{r}', NUM, BLU)
        cell(f'Q{r}', f'=O{r}*E{r}', NUM, GRN)
        cell(f'R{r}', f'=Q{r}-P{r}', NUM, ORG, bold=True)
        cell(f'S{r}', f'=IF(Q{r}=0,0,R{r}/Q{r})', PCT, ORG)
    t = last + 1
    ws.merge_cells(f'A{t}:D{t}')
    cell(f'A{t}', 'TỔNG', bold=True, align=CEN)
    cell(f'E{t}', f'=SUM(E{first}:E{last})', bold=True, align=CEN)
    for col in 'PQR':
        cell(f'{col}{t}', f'=SUM({col}{first}:{col}{last})', NUM, ORG if col == 'R' else None, bold=True)
    cell(f'S{t}', f'=IF(Q{t}=0,0,R{t}/Q{t})', PCT, ORG, bold=True)

    h = t + 2
    ws[f'A{h}'] = '3. TỔNG HỢP DỰ ÁN (trước VAT)'; ws[f'A{h}'].font = Font(bold=True, size=12)
    h += 1
    ws.merge_cells(f'A{h}:E{h}')
    for col, x in zip('AFGHI', ['Hạng mục', 'Giá vốn', 'Giá chào khách', 'Lợi nhuận PPP', '% LN / giá chào']):
        hdr(f'{col}{h}', x)
    rng = lambda c: f'{c}{first}:{c}{last}'
    top = h + 1
    for i, (lab, cv, cc) in enumerate([('Thiết bị (Linvol)', 'F', 'L'), ('Lắp đặt (bên thứ 3)', 'G', 'M'),
                                       ('Chi phí khác (xuống hàng + quản lý)', 'H', 'N')]):
        r = top + i
        ws.merge_cells(f'A{r}:E{r}'); cell(f'A{r}', lab)
        cell(f'F{r}', f'=SUMPRODUCT({rng(cv)},{rng("E")})', NUM, BLU)
        cell(f'G{r}', f'=SUMPRODUCT({rng(cc)},{rng("E")})', NUM, GRN)
        cell(f'H{r}', f'=G{r}-F{r}', NUM, ORG)
        cell(f'I{r}', f'=IF(G{r}=0,0,H{r}/G{r})', PCT, ORG)
    tot = top + 3
    ws.merge_cells(f'A{tot}:E{tot}'); cell(f'A{tot}', 'TỔNG CỘNG TRƯỚC VAT', bold=True)
    for col, f in (('F', BLU), ('G', GRN), ('H', ORG)):
        cell(f'{col}{tot}', f'=SUM({col}{top}:{col}{top + 2})', NUM, f, bold=True)
    cell(f'I{tot}', f'=IF(G{tot}=0,0,H{tot}/G{tot})', PCT, ORG, bold=True)
    v1, v2, after_vat = tot + 1, tot + 2, tot + 3
    ws.merge_cells(f'A{v1}:E{v1}'); cell(f'A{v1}', f'="VAT thiết bị "&TEXT({VT},"0%")')
    cell(f'G{v1}', f'=ROUND(G{top}*{VT},0)', NUM, GRN)
    ws.merge_cells(f'A{v2}:E{v2}'); cell(f'A{v2}', f'="VAT lắp đặt + chi phí khác "&TEXT({VL},"0%")')
    cell(f'G{v2}', f'=ROUND((G{top + 1}+G{top + 2})*{VL},0)', NUM, GRN)
    ws.merge_cells(f'A{after_vat}:E{after_vat}'); cell(f'A{after_vat}', 'TỔNG CỘNG SAU VAT', bold=True)
    cell(f'G{after_vat}', f'=G{tot}+G{v1}+G{v2}', NUM, GRN, bold=True)

    r = after_vat + 2
    ws[f'A{r}'] = 'Ghi chú:'; ws[f'A{r}'].font = Font(bold=True)
    for i, s in enumerate([
            '- Cột F (giá thiết bị Linvol): NHẬP theo báo giá Linvol. Đang để trống.',
            '- Cột G (lắp đặt): tự điền từ bảng InstallationCost trong file COD, có thể gõ đè bằng giá bên thứ 3.',
            '- Cột J, K mặc định lấy % ở mục 1, có thể gõ đè từng thang.',
            '- Chi phí khác chia đều theo tổng số thang, cộng vào giá chào (không cộng lợi nhuận).',
            '- Đơn giá chào (cột O) tự chuyển sang sheet R1 List gửi khách.']):
        ws[f'A{r + 1 + i}'] = s
    for j, w in enumerate([5, 10, 30, 18, 13, 14, 14, 13, 15, 8, 8, 14, 14, 13, 16, 16, 16, 16, 8], 1):
        ws.column_dimensions[L(j)].width = w
    ws.freeze_panes = 'F16'
    ws.sheet_view.zoomScale = 85
    ws.sheet_properties.tabColor = 'C00000'
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    return f'G{v1}', f'G{v2}'


def build_images(wb, lifts):
    """Sheet ẢNH: mỗi nhóm thang 1 khối gồm cabin, COP, LOP, tay vịn, trần, sàn, đèn báo tầng (lấy từ thư mục anh/)."""
    from openpyxl.worksheet.pagebreak import Break, RowBreak
    ws = wb['ẢNH']
    ws._images = [im for im in ws._images if im.anchor._from.row < 6]   # giữ logo
    unmerge_from(ws, 6)
    clear(ws, 6, 400, 1, 31)
    ws['B7'] = 'HÌNH ẢNH THAM KHẢO THANG MÁY\n参考图片/ Reference Images'
    ws['B7'].font = Font(bold=True, size=14)
    ws['B7'].alignment = Alignment(horizontal='center', wrap_text=True)
    ws.merge_cells('B7:F7')
    for c in 'BCDEF':
        ws.column_dimensions[c].width = 26
    ws.row_dimensions[7].height = 36
    ROW_PX, PAGE_ROWS = 20, 62          # dòng cao 15pt = 20px; ~62 dòng / trang A4
    for rr in range(12, 400):
        ws.row_dimensions[rr].height = 15
    missing, r, page_top = [], 12, 1
    for e in lifts:
        raw = e['raw']
        items = [('Cabin', raw.get('Car Model')),
                 ('COP', raw.get('COP (Car Operation Panel)')),
                 ('LOP', raw.get('LOP (Landing Operation Panel)')),
                 ('Tay vịn', raw.get('Handrail Type (Model)')),
                 ('Trần', raw.get('Ceiling Type')),
                 ('Sàn', raw.get('Car Floor Type')),
                 ('Đèn báo tầng', raw.get('Hall Lantern Type'))]
        items = [(lab, (re.findall(r'[A-Z]{1,4}-?\d+[A-Z]*', str(v).upper()) or [None])[0] if v else None) for lab, v in items]
        if 'checkered' in str(raw.get('Car Floor Type', '')).lower() or raw.get('Car Floor Material') == 'Steel':
            items.append(('Sàn', 'SAN_THEP_GAN'))
        if 'Freight' in str(raw.get('Elevator Type')):
            items.append(('Cửa tầng', 'CUA_TANG_HANG'))
        # xếp ảnh vào các hàng, mỗi hàng 5 cột (B..F); cabin ngang chiếm 2 cột
        rows, cur, used = [], [], 0
        for lab, code in items:
            if not code:
                continue
            f = anh(code)
            img = XLImage(str(f)) if f.exists() else None
            span = 2 if lab == 'Cabin' and img and img.width > img.height else 1
            if img:
                maxw, maxh = (360, 240) if span == 2 else (175, 240)
                k = min(maxw / img.width, maxh / img.height)
                img.width, img.height = int(img.width * k), int(img.height * k)
            else:
                missing.append(code)
            if used + span > 5:
                rows.append(cur); cur, used = [], 0
            cur.append((lab, code, img, span)); used += span
        rows.append(cur)
        heights = [max([i.height for _, _, i, _ in row if i] + [ROW_PX]) // ROW_PX + 2 for row in rows]
        block = 2 + sum(heights) + 2
        if r - page_top + block > PAGE_ROWS and r > 12:          # sang trang mới
            ws.row_breaks.append(Break(id=r - 1))
            page_top = r
        ws.cell(r, 2, f"{e['no']} – {e['type_tr'].split(chr(10))[0]} ({e['model']}, {e['load']}kg)").font = \
            Font(bold=True, size=12, color='1F4E78')
        r += 1
        for row, h in zip(rows, heights):
            col = 2
            for lab, code, img, span in row:
                ws.cell(r, col, f'{lab}: {code}').font = Font(bold=True)
                if img:
                    ws.add_image(img, f'{L(col)}{r + 1}')
                else:
                    ws.cell(r + 1, col, '(chưa có ảnh trong catalogue)').font = Font(italic=True, color='C00000')
                col += span
            r += h
        r += 2
    ws.print_area = f'B2:F{r}'
    return sorted(set(missing))


# ---------------------------------------------------------------- main
def lift_info(raw):
    typ, mr = raw.get('Elevator Type'), raw.get('Machine Room Type')
    type_tr = TYPE_TR.get((typ, None)) or TYPE_TR.get((typ, mr)) or str(typ)
    load = num(raw.get('Rated Load (kg)'))
    speed = str(num(raw.get('Rated Speed (m/s)'))).replace('.', ',')
    fsd = f"{raw.get('Floors')}/{raw.get('Stops')}/{raw.get('Doors')}"
    return dict(raw=raw, no=raw.get('Elevator No.'), model=raw.get('Elevator Model'), type_tr=type_tr,
                qty=num(raw.get('Quantity of elevator')), load=load, fsd=fsd,
                desc=(f'Tải trọng/载重量/Rated Load: {load}kg\nTốc độ/速度/Rated Speed: {speed}m/s\n'
                      f'Tầng/Dừng/Cửa 层/站/门 F/S/D: {fsd}'))


def ma_key(ma):
    return re.sub(r'\s+', '', str(ma)).upper()


def parse_gia(s):
    """'EL1-A=956700000,EL1-C, EL1-D=642200000' -> {'EL1-A': 956700000, 'EL1-C,EL1-D': 642200000}.
    Mã thang trong COD có thể chứa dấu phẩy, nên chỉ tách tại dấu phẩy đứng sau một con số."""
    return {ma_key(m): int(g) for m, g in re.findall(r'\s*([^=]+?)\s*=\s*(\d+)\s*(?:,|$)', s)}


def doc_bang_gia(path, ma_da):
    """Đọc file giá sếp (cột Date, project no, Project name, Model, Load, Floor, Qty, Price(vnd)),
    lấy các dòng của dự án ma_da ở ngày mới nhất."""
    p = Path(path)
    if p.suffix.lower() == '.xls':  # openpyxl không đọc .xls
        try:
            import xlrd
            sh = xlrd.open_workbook(str(p)).sheet_by_index(0)
            rows = [[v if v != '' else None for v in sh.row_values(i)] for i in range(sh.nrows)]
        except ImportError:  # không có xlrd: đổi sang .xlsx bằng LibreOffice
            tmp = Path(tempfile.mkdtemp())
            subprocess.run(['soffice', '--headless', '--convert-to', 'xlsx', '--outdir', str(tmp), str(p)],
                           check=True, capture_output=True)
            p = tmp / (p.stem + '.xlsx')
    if p.suffix.lower() != '.xls':
        wb = mo_file(p)
        rows = list(next(w for w in wb.worksheets if w.sheet_state == 'visible').iter_rows(values_only=True))
    h = [str(x or '').strip().lower() for x in rows[0]]
    c = {k: h.index(k) for k in ('date', 'project no', 'project name', 'model', 'load', 'floor', 'qty', 'price(vnd)')}
    out = []
    for r in rows[1:]:
        if str(r[c['project no']] or '').strip().upper() != str(ma_da).strip().upper() or not r[c['price(vnd)']]:
            continue
        out.append(dict(date=r[c['date']], ten=str(r[c['project name']]), model=str(r[c['model']]).strip().upper(),
                        load=int(re.search(r'\d+', str(r[c['load']])).group()), floor=str(r[c['floor']]).strip(), qty=num(r[c['qty']]),
                        gia=int(r[c['price(vnd)']]),
                        vat=any('include vat' in str(v).lower() for v in r)))
    if not out:
        return []
    ngay = lambda x: num(x['date']) if isinstance(num(x['date']), (int, float)) else 0
    moi = max(map(ngay, out))
    return [x for x in out if ngay(x) == moi]


def ghep_gia(lifts, bang):
    """Gán giá cho từng thang COD theo model + tải + tầng/dừng/cửa; trùng thì ưu tiên dòng có mã thang trong tên.
    Trả danh sách cảnh báo."""
    canh_bao, dung = [], set()
    for e in lifts:
        ung = [i for i, x in enumerate(bang) if x['model'] == str(e['model']).upper()
               and x['load'] == int(num(e['load']) or 0) and x['floor'] == str(e['fsd'])]
        if len({bang[i]['gia'] for i in ung}) > 1:
            ung = [i for i in ung if any(t and t in ma_key(bang[i]['ten']) for t in ma_key(e['no']).split(','))] or ung
        if len({bang[i]['gia'] for i in ung}) == 1:
            e['price'] = bang[ung[0]]['gia']
            dung.update(ung)
        else:
            canh_bao.append(f'{e["no"]} ({e["model"]} {e["load"]}kg {e["fsd"]}): '
                            + ('không có dòng giá khớp' if not ung else 'nhiều giá khác nhau, nhập tay'))
    canh_bao += [f'Dòng giá không dùng: {x["ten"]} {x["model"]} {x["load"]}kg {x["floor"]} = {x["gia"]:,}'
                 for i, x in enumerate(bang) if i not in dung]
    return canh_bao


PHUONG_AN = r'C:\Users\Win\OneDrive\00. Project\Phuong_An'


def phuong_an_path(root, cod, ma, ten, today):
    """Tạo 04_Du_an/<Mã DA>_<Tên>/{01_Input,02_Checking,03_Output}, chép COD vào 01_Input, trả đường dẫn _vN kế tiếp."""
    da = Path(root) / '04_Du_an' / re.sub(r'[\\/:*?"<>|]', '_', f'{ma or "CHUA-CO-MA"}_{ten}')
    if ma:  # thư mục dự án đã có (tên có thể khác) thì dùng lại
        da = next((d for d in sorted(da.parent.glob(f'{ma}_*')) if d.is_dir()), da)
    for d in ('01_Input', '02_Checking', '03_Output'):
        (da / d).mkdir(parents=True, exist_ok=True)
    if not (da / '01_Input' / Path(cod).name).exists():
        shutil.copy2(cod, da / '01_Input')
    stem = f'{today:%Y%m%d}_Bao-gia-thang-may_{ma or "CHUA-CO-MA"}_v'
    n = 1
    while (da / '03_Output' / f'{stem}{n}.xlsx').exists():
        n += 1
    return da / '03_Output' / f'{stem}{n}.xlsx'


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('cod')
    ap.add_argument('-o', '--out', help='Nơi lưu. Mặc định: cùng thư mục với file COD')
    ap.add_argument('--so-bg', help='Số báo giá, mặc định HCM-MD-<ddmmyy>/1')
    ap.add_argument('--gia', default='', help='Giá thiết bị Linvol/thang: "FF1-FF4=541700000,P5=329500000"')
    ap.add_argument('--loi-nhuan', type=float, help='%% lợi nhuận PPP, vd 10')
    ap.add_argument('--lap-dat-trong', action='store_true', help='Không tra giá lắp đặt từ COD, để trống cho nhập tay')
    ap.add_argument('--bang-gia', help='File giá sếp (.xls/.xlsx): tự lấy giá theo Project No. của COD, ngày mới nhất')
    ap.add_argument('--tru-vat', type=float, metavar='VAT', help='Giá trong bảng đã gồm VAT: chia (1+VAT/100), vd 8')
    ap.add_argument('--template', default=TEMPLATE)
    ap.add_argument('--phuong-an', nargs='?', const=PHUONG_AN, metavar='GOC',
                    help=f'Lưu vào <GOC>\\04_Du_an\\<Mã DA>_<Tên>\\03_Output (mặc định GOC: {PHUONG_AN})')
    a = ap.parse_args(argv)

    today = dt.date.today()
    raws, tables = read_cod(a.cod)
    lifts = [lift_info(r) for r in raws]
    canh_bao = []
    for e in lifts:  # COD để trống số lượng: tính 1 thang và báo để kiểm lại
        if not e['qty']:
            e['qty'] = 1
            canh_bao.append(f'{e["no"]}: COD chưa có số lượng thang, đang tính 1 thang. Kiểm lại COD.')
    gia = parse_gia(a.gia)
    for e in lifts:
        e['price'] = gia.pop(ma_key(e['no']), None)
    if gia:
        sys.exit(f'--gia: không có mã thang {", ".join(gia)} trong COD')
    if a.bang_gia:
        bang = doc_bang_gia(a.bang_gia, raws[0].get('Project No.'))
        if not bang:
            canh_bao.append(f'Bảng giá không có dự án {raws[0].get("Project No.")}')
        con = [e for e in lifts if not e['price']]  # --gia (nếu có) được ưu tiên
        canh_bao += ghep_gia(con, bang)
        if any(x['vat'] for x in bang) and not a.tru_vat:
            canh_bao.append('Bảng giá ghi "include VAT" nhưng chưa dùng --tru-vat: giá đang để nguyên')
    if a.tru_vat:
        for e in lifts:
            if e['price']:
                e['price'] = round(e['price'] / (1 + a.tru_vat / 100))
    for e in lifts:
        e['install'] = None if a.lap_dat_trong else install_cost(tables, e['model'], e['load'], num(e['raw'].get('Stops')) or 0)
    info = dict(project=raws[0].get('Project Name'), address=raws[0].get('Project Address'))
    so_bg = a.so_bg or f'HCM-MD-{today:%d%m%y}/1'

    wb = openpyxl.load_workbook(a.template)
    fill_letter(wb, info, so_bg, today)
    vat_row = build_r1(wb, lifts)
    build_technical(wb, lifts, today.year)
    v1, v2 = build_pricing(wb, lifts)
    if a.loi_nhuan is not None:
        wb['Tính giá']['E6'] = wb['Tính giá']['E7'] = a.loi_nhuan / 100
    wb['R1 List'][f'J{vat_row}'] = f"='Tính giá'!{v1}+'Tính giá'!{v2}"
    types = {str(e['raw'].get('Elevator Type')) for e in lifts}
    if not types & {'Passenger Elevator', 'Firefighter Elevator'} and 'P' in wb.sheetnames:
        del wb['P']
    if 'Freight Elevator' not in types and 'F' in wb.sheetnames:
        del wb['F']
    missing = build_images(wb, lifts)
    wb.active = 0
    wb.calculation.fullCalcOnLoad = True

    safe = re.sub(r'[\\/:*?"<>|]', '_', str(info['project']))
    if a.phuong_an:
        out = phuong_an_path(a.phuong_an, a.cod, raws[0].get('Project No.'), safe, today)
    else:
        out = Path(a.out) if a.out else Path(a.cod).resolve().parent / f'BG-LINVOL-{safe}-{today:%d%m%y}.xlsx'  # cạnh file COD
    wb.save(out)

    print(f'Đã tạo: {out.resolve()}')
    print(f'  {len(lifts)} nhóm thang, {sum(e["qty"] for e in lifts)} thang')
    for e in lifts:
        ins = f'{e["install"]:,.0f}' if e['install'] else ('để trống – nhập tay' if a.lap_dat_trong else 'KHÔNG TRA ĐƯỢC – nhập tay')
        tb = f'{e["price"]:,.0f}' if e['price'] else 'CHƯA CÓ'
        print(f'  - {e["no"] or "?":<10} {e["model"] or "CHƯA CÓ KÝ HIỆU":<12} {e["load"]}kg  SL {e["qty"]}  thiết bị: {tb}  lắp đặt: {ins}')
    if any(not e['price'] for e in lifts):
        print('VIỆC CÒN LẠI: nhập giá thiết bị Linvol (cột F, sheet "Tính giá") và kiểm tra % lợi nhuận.')
    for x in canh_bao:
        print('CẢNH BÁO:', x)
    if missing:
        print(f'Chưa có ảnh (lưu <MÃ>.png vào {ANH_MAY} rồi chạy lại):', ', '.join(missing))
    if CHUA_DICH:
        print('Giá trị COD chưa có bản dịch (đang để nguyên tiếng Anh, thêm vào TR nếu cần):')
        for v in sorted(CHUA_DICH):
            print('   ', repr(v))


if __name__ == '__main__':
    main()
