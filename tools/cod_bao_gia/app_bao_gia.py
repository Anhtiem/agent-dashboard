"""Phần mềm báo giá thang Linvol: tab Báo giá (COD + file giá sếp -> báo giá), tab Lập COD (tạo COD nhiều thang).

Chạy: python app_bao_gia.py   (bản .exe: BaoGiaThang.exe, build bằng build_exe.bat hoặc GitHub Actions)
"""
import contextlib, io, json, os, re, threading, traceback
from pathlib import Path

import cod_to_quote

CAI_DAT = Path.home() / '.bao_gia_thang.json'
VAT = {'Nhập nguyên số': None, 'Chia 1,08 (VAT 8%)': 8, 'Chia 1,10 (VAT 10%)': 10}


def chay(cod, bang_gia='', loi_nhuan='10', lap_dat_trong=True, vat='Nhập nguyên số', phuong_an=True, goc=''):
    """Gọi cod_to_quote.main, trả (ok, nhật ký, đường dẫn file). Tách khỏi giao diện để test được."""
    argv = [cod, '--loi-nhuan', str(loi_nhuan).replace(',', '.') or '10']
    if bang_gia:
        argv += ['--bang-gia', bang_gia]
    if lap_dat_trong:
        argv.append('--lap-dat-trong')
    if VAT.get(vat):
        argv += ['--tru-vat', str(VAT[vat])]
    if phuong_an:
        argv += ['--phuong-an', goc or cod_to_quote.PHUONG_AN]
    buf = io.StringIO()
    try:
        with contextlib.redirect_stdout(buf), contextlib.redirect_stderr(buf):
            cod_to_quote.CHUA_DICH.clear()
            cod_to_quote.main(argv)
    except SystemExit as e:
        return False, buf.getvalue() + f'\nLỖI: {e}', None
    except FileNotFoundError as e:
        return False, buf.getvalue() + f'\nLỖI: không tìm thấy file {e.filename}', None
    except PermissionError as e:
        return False, buf.getvalue() + f'\nLỖI: không ghi/đọc được {e.filename} (file đang mở trong Excel?)', None
    except Exception:
        return False, buf.getvalue() + '\nLỖI:\n' + traceback.format_exc(limit=3), None
    m = re.search(r'Đã tạo: (.+)', buf.getvalue())
    return True, buf.getvalue(), m and m.group(1).strip()


def giao_dien():
    import tkinter as tk
    from tkinter import filedialog, ttk

    cd = json.loads(CAI_DAT.read_text(encoding='utf-8')) if CAI_DAT.exists() else {}
    root = tk.Tk()
    root.title('Báo giá thang Linvol')
    root.geometry('1280x820')
    nb = ttk.Notebook(root)
    nb.pack(fill='both', expand=True)
    f = ttk.Frame(nb, padding=12)
    nb.add(f, text='  Báo giá  ')
    luu_cd = lambda: CAI_DAT.write_text(json.dumps(cd, ensure_ascii=False), encoding='utf-8')
    tab_cod = ttk.Frame(nb)
    nb.add(tab_cod, text='  Lập COD  ')
    import app_lap_cod
    app_lap_cod.tab_lap_cod(tab_cod, cd, luu_cd)
    f.columnconfigure(1, weight=1)

    v = dict(cod=tk.StringVar(value=cd.get('cod', '')), bang_gia=tk.StringVar(value=cd.get('bang_gia', '')),
             loi_nhuan=tk.StringVar(value=cd.get('loi_nhuan', '10')),
             lap_dat_trong=tk.BooleanVar(value=cd.get('lap_dat_trong', True)),
             vat=tk.StringVar(value=cd.get('vat', 'Nhập nguyên số')),
             phuong_an=tk.BooleanVar(value=cd.get('phuong_an', True)),
             goc=tk.StringVar(value=cd.get('goc', cod_to_quote.PHUONG_AN)))

    def chon(key, thu_muc=False, loai=()):
        def _():
            p = filedialog.askdirectory() if thu_muc else filedialog.askopenfilename(filetypes=loai)
            if p:
                v[key].set(os.path.normpath(p))
        return _

    excel = [('Excel', '*.xlsm *.xlsx *.xls'), ('Tất cả', '*.*')]
    hang = [('File COD (.xlsm)', 'cod', chon('cod', loai=excel)),
            ('File giá sếp (.xls) – bỏ trống nếu chưa có', 'bang_gia', chon('bang_gia', loai=excel)),
            ('Thư mục Phương An', 'goc', chon('goc', thu_muc=True))]
    for i, (nhan, key, cmd) in enumerate(hang):
        ttk.Label(f, text=nhan).grid(row=i, column=0, sticky='w', pady=4)
        ttk.Entry(f, textvariable=v[key]).grid(row=i, column=1, sticky='ew', padx=6)
        ttk.Button(f, text='Chọn…', command=cmd).grid(row=i, column=2)

    r = len(hang)
    ttk.Label(f, text='% lợi nhuận PPP').grid(row=r, column=0, sticky='w', pady=4)
    ttk.Entry(f, textvariable=v['loi_nhuan'], width=8).grid(row=r, column=1, sticky='w', padx=6)
    ttk.Label(f, text='Giá sếp đã gồm VAT').grid(row=r + 1, column=0, sticky='w', pady=4)
    ttk.Combobox(f, textvariable=v['vat'], values=list(VAT), state='readonly', width=24).grid(
        row=r + 1, column=1, sticky='w', padx=6)
    ttk.Checkbutton(f, text='Để trống giá lắp đặt (tự nhập trong sheet "Tính giá")',
                    variable=v['lap_dat_trong']).grid(row=r + 2, column=0, columnspan=3, sticky='w')
    ttk.Checkbutton(f, text=r'Lưu vào Phương An\04_Du_an\<Mã DA>_<Tên>\03_Output (bỏ tick: lưu cạnh file COD)',
                    variable=v['phuong_an']).grid(row=r + 3, column=0, columnspan=3, sticky='w')

    nut = ttk.Frame(f)
    nut.grid(row=r + 4, column=0, columnspan=3, sticky='w', pady=10)
    b_tao = ttk.Button(nut, text='Tạo báo giá')
    b_mo = ttk.Button(nut, text='Mở file', state='disabled')
    b_tm = ttk.Button(nut, text='Mở thư mục', state='disabled')
    for b in (b_tao, b_mo, b_tm):
        b.pack(side='left', padx=(0, 8))

    log = tk.Text(f, wrap='word', height=18, font=('Consolas', 10))
    log.grid(row=r + 5, column=0, columnspan=3, sticky='nsew')
    f.rowconfigure(r + 5, weight=1)
    ket_qua = {}

    def xong(ok, text, out):
        log.delete('1.0', 'end')
        log.insert('end', text)
        b_tao.config(state='normal', text='Tạo báo giá')
        ket_qua['out'] = out
        for b in (b_mo, b_tm):
            b.config(state='normal' if ok and out else 'disabled')

    def tao():
        cfg = {k: x.get() for k, x in v.items()}
        if not cfg['cod']:
            xong(False, 'Chọn file COD trước.', None)
            return
        cd.update(cfg)
        luu_cd()
        b_tao.config(state='disabled', text='Đang tạo…')
        threading.Thread(target=lambda: (res := chay(**cfg), root.after(0, xong, *res)), daemon=True).start()

    b_tao.config(command=tao)
    b_mo.config(command=lambda: os.startfile(ket_qua['out']))
    b_tm.config(command=lambda: os.startfile(Path(ket_qua['out']).parent))
    if os.environ.get('BAOGIA_THU'):  # CI: mở cửa sổ, tạo báo giá thử từ COD mẫu nếu có, rồi đóng
        root.after(1500, root.destroy)
    root.mainloop()


if __name__ == '__main__':
    if os.environ.get('BAOGIA_KIEMTRA'):
        import cod_lap
        Path(os.environ['BAOGIA_KIEMTRA']).write_text(cod_lap.kiem_tra_excel(), encoding='utf-8')
    else:
        giao_dien()
