"""Tab "Lập COD": chọn COD mẫu (tự lấy bản R mới nhất), nhập dự án, thêm nhiều thang, chọn có hình, xuất .xlsm."""
import os, re, threading, traceback
from pathlib import Path

import cod_lap as C
import goi_y as G
from cod_to_quote import ANH_MAY, PHUONG_AN, anh

DAU = {'B2', 'B9', 'B10', 'D8', 'D26'}  # các ô nằm ở phần đầu của thang, không lặp trong form


def tim_anh(val):
    """Ảnh trong anh/ cho một giá trị: đúng tên, hoặc mã đầu tiên (AQY-03 (Mirror) -> AQY-03)."""
    if not val:
        return None
    s = str(val).strip()
    for k in [s] + re.findall(r'[A-Z]{1,4}-?\d+[A-Z]*', s.upper()):
        p = anh(k)
        if p.exists():
            return p
    return None


def tab_lap_cod(parent, cd, luu_cd):
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk
    from PIL import Image, ImageTk

    st = {'mau': None, 'thang': [], 'cur': None, 'out': None}
    f = ttk.Frame(parent, padding=8)
    f.pack(fill='both', expand=True)

    # --- COD mẫu ---
    hang = ttk.Frame(f)
    hang.pack(fill='x')
    v_mau = tk.StringVar(value=cd.get('cod_mau') or C.mau_moi_nhat() or '')
    ttk.Label(hang, text='COD mẫu').pack(side='left')
    ttk.Entry(hang, textvariable=v_mau).pack(side='left', fill='x', expand=True, padx=4)
    ttk.Button(hang, text='Chọn…', command=lambda: (p := filedialog.askopenfilename(
        filetypes=[('COD', '*.xlsm')])) and (v_mau.set(os.path.normpath(p)), doc_mau())).pack(side='left')
    ttk.Button(hang, text='Lấy bản mới nhất', command=lambda: lay_moi_nhat()).pack(side='left', padx=4)
    ttk.Button(hang, text='Mở dự án…', command=lambda: mo()).pack(side='left')
    ttk.Button(hang, text='Lưu dự án…', command=lambda: luu()).pack(side='left', padx=4)
    tb = ttk.Label(f, text='', foreground='#b5470b', wraplength=1100)
    tb.pack(fill='x')

    # --- dự án ---
    fda = ttk.LabelFrame(f, text='Dự án (ghi vào mọi sheet thang)', padding=6)
    fda.pack(fill='x', pady=4)
    v_da = {a: tk.StringVar() for a in C.DU_AN}
    for i, (a, nhan) in enumerate(C.DU_AN.items()):
        ttk.Label(fda, text=nhan).grid(row=i // 3, column=(i % 3) * 2, sticky='w', padx=(0, 4))
        w = ttk.Combobox(fda, textvariable=v_da[a], width=30) if a == 'D7' else ttk.Entry(fda, textvariable=v_da[a], width=32)
        w.grid(row=i // 3, column=(i % 3) * 2 + 1, sticky='w', padx=(0, 12), pady=2)
        if a == 'D7':
            cb_kh = w

    # --- thân: danh sách thang | form | ảnh ---
    than = ttk.PanedWindow(f, orient='horizontal')
    than.pack(fill='both', expand=True)
    trai = ttk.Frame(than, padding=4)
    giua = ttk.Frame(than, padding=4)
    phai = ttk.Frame(than, padding=4, width=300)
    than.add(trai, weight=1)
    than.add(giua, weight=4)
    than.add(phai, weight=2)

    lb = tk.Listbox(trai, exportselection=False, height=18)
    lb.pack(fill='both', expand=True)
    nut = ttk.Frame(trai)
    nut.pack(fill='x', pady=4)
    for txt, cmd in [('+ Thêm', lambda: them()), ('Nhân bản', lambda: nhan_ban()), ('Xoá', lambda: xoa())]:
        ttk.Button(nut, text=txt, command=cmd, width=9).pack(side='left', padx=1)

    dau = ttk.Frame(giua)
    dau.pack(fill='x')
    v_ten, v_sl, v_loai, v_ch, v_cab = (tk.StringVar() for _ in range(5))
    o = [('Mã thang', ttk.Entry(dau, textvariable=v_ten, width=14)), ('SL', ttk.Entry(dau, textvariable=v_sl, width=5)),
         ('Loại thang', ttk.Combobox(dau, textvariable=v_loai, state='readonly', width=20)),
         ('Cấu hình', ttk.Combobox(dau, textvariable=v_ch, state='readonly', width=13)),
         ('Mẫu cabin', ttk.Combobox(dau, textvariable=v_cab, state='readonly', width=16))]
    for i, (nhan, w) in enumerate(o):
        ttk.Label(dau, text=nhan).grid(row=0, column=i, sticky='w')
        w.grid(row=1, column=i, sticky='w', padx=(0, 6))
    cb_loai, cb_ch, cb_cab = o[2][1], o[3][1], o[4][1]

    khung = ttk.Frame(giua)
    khung.pack(fill='both', expand=True, pady=(6, 0))
    cv = tk.Canvas(khung, highlightthickness=0)
    sb = ttk.Scrollbar(khung, orient='vertical', command=cv.yview)
    form = ttk.Frame(cv)
    form.bind('<Configure>', lambda e: cv.configure(scrollregion=cv.bbox('all')))
    cv.create_window((0, 0), window=form, anchor='nw')
    cv.configure(yscrollcommand=sb.set)
    cv.pack(side='left', fill='both', expand=True)
    sb.pack(side='right', fill='y')
    cv.bind_all('<MouseWheel>', lambda e: cv.yview_scroll(int(-e.delta / 120), 'units'))

    anh_lbl = ttk.Label(phai, text='Ảnh mẫu', anchor='center')
    anh_lbl.pack(fill='both', expand=True)
    anh_cap = ttk.Label(phai, text='', wraplength=280, justify='center')
    anh_cap.pack(fill='x')

    # --- cập nhật ảnh nhanh: dán (Win+Shift+S rồi bấm Dán), chọn file, hoặc tách cả catalogue PDF ---
    nut_anh = ttk.Frame(phai)
    nut_anh.pack(fill='x', pady=(4, 0))

    def ma_anh():
        val = str(st.get('anh_val') or '').strip()
        m = re.findall(r'[A-Z]{1,4}-?\d+[A-Z]*', val.upper())
        return m[0] if m else re.sub(r'[\\/:*?"<>|]', '_', val)

    def luu_anh(im):
        ma = ma_anh()
        if not ma:
            return messagebox.showinfo('Ảnh', 'Bấm vào một ô (mẫu cabin, COP, LOP...) trước.')
        ANH_MAY.mkdir(parents=True, exist_ok=True)
        im.convert('RGB').save(ANH_MAY / f'{ma}.png')
        xem_anh(st['anh_val'], st.get('anh_nhan', ''))

    def dan_anh():
        from PIL import ImageGrab
        im = ImageGrab.grabclipboard()
        if isinstance(im, list) and im:       # copy file ảnh trong Explorer
            im = Image.open(im[0])
        if not isinstance(im, Image.Image):
            return messagebox.showinfo('Ảnh', 'Clipboard chưa có ảnh. Bấm Win+Shift+S, khoanh vùng ảnh rồi bấm Dán.')
        luu_anh(im)

    def chon_anh():
        p = filedialog.askopenfilename(filetypes=[('Ảnh', '*.png *.jpg *.jpeg *.bmp *.webp')])
        if p:
            luu_anh(Image.open(p))

    def tu_catalogue():
        pdfs = filedialog.askopenfilenames(title='Chọn catalogue PDF', filetypes=[('PDF', '*.pdf')])
        if not pdfs:
            return
        anh_cap.config(text='Đang tách ảnh từ catalogue...')

        def chay():
            import tach_anh_catalog as T
            try:
                chi = T.ma_trong_mau(st['mau']) if st.get('mau') else None
                n = [m for p in pdfs for m in T.tach(p, ANH_MAY, chi)]
                msg = f'Đã thêm {len(n)} ảnh mới vào {ANH_MAY}' + (':\n' + ', '.join(sorted(n)) if n else
                                                                    '\n(ảnh đã có không bị ghi đè)')
            except Exception as e:
                msg = f'Lỗi tách ảnh: {e}'
            f.after(0, lambda: (messagebox.showinfo('Catalogue', msg), xem_anh(st.get('anh_val'), st.get('anh_nhan', ''))))
        threading.Thread(target=chay, daemon=True).start()

    for txt, cmd in [('Dán ảnh', dan_anh), ('Chọn ảnh…', chon_anh), ('Từ catalogue…', tu_catalogue),
                     ('Thư mục', lambda: (ANH_MAY.mkdir(parents=True, exist_ok=True), os.startfile(ANH_MAY)))]:
        ttk.Button(nut_anh, text=txt, command=cmd).pack(side='left', padx=1)

    def xem_anh(val, nhan=''):
        st['anh_val'], st['anh_nhan'] = val, nhan
        p = tim_anh(val)
        if p:
            im = Image.open(p)
            im.thumbnail((300, 420))
            anh_lbl.img = ImageTk.PhotoImage(im)
            anh_lbl.config(image=anh_lbl.img, text='')
        else:
            anh_lbl.config(image='', text='(chưa có ảnh)')
            anh_lbl.img = None
        anh_cap.config(text=f'{nhan}: {val}' if val else nhan)

    # --- cuối: xuất ---
    cuoi = ttk.Frame(f)
    cuoi.pack(fill='x', pady=6)
    v_goc = tk.StringVar(value=cd.get('goc', PHUONG_AN))
    ttk.Label(cuoi, text='Thư mục Phương An').pack(side='left')
    ttk.Entry(cuoi, textvariable=v_goc, width=50).pack(side='left', padx=4)
    b_xuat = ttk.Button(cuoi, text='Xuất file COD', command=lambda: xuat())
    b_xuat.pack(side='left', padx=6)
    b_mo = ttk.Button(cuoi, text='Mở file', state='disabled', command=lambda: os.startfile(st['out']))
    b_mo.pack(side='left')
    ttk.Button(cuoi, text='Kiểm tra Excel', command=lambda: messagebox.showinfo('Kiểm tra Excel', C.kiem_tra_excel())
               ).pack(side='left', padx=6)
    trang_thai = ttk.Label(cuoi, text='')
    trang_thai.pack(side='left', padx=8)

    # --- logic ---
    def thang():
        return st['thang'][st['cur']] if st['cur'] is not None else None

    def ve_ds():
        lb.delete(0, 'end')
        for t in st['thang']:
            lb.insert('end', f"{t['ten']}  ·  {t['loai'].replace(' Elevator', '')}  ·  SL {t['v'].get('D8') or '?'}")
        if st['cur'] is not None:
            lb.selection_set(st['cur'])

    dang_ve = [False]

    def ve_form():
        dang_ve[0] = True
        for w in form.winfo_children():
            w.destroy()
        t = thang()
        if not t:
            dang_ve[0] = False
            return
        v_ten.set(t['ten'])
        v_sl.set(t['v'].get('D8') or '')
        v_loai.set(t['loai'])
        v_ch.set(t['cau_hinh'])
        cb_cab['values'] = C.mau_cabin(st['mau'], t['loai'])
        v_cab.set(t['v'].get('D26') or '')
        # --- gợi ý theo catalogue Midea: chọn 1 dòng rồi Áp dụng; vẫn sửa tay được mọi ô ---
        vars_, chon = {}, {fd['addr']: fd['chon'] for fd in st['mau']['truong'][t['loai']]}
        gy = ttk.LabelFrame(form, text='Gợi ý theo catalogue Midea: chọn phương án rồi Áp dụng (vẫn sửa tay được)', padding=4)
        gy.grid(row=0, column=0, columnspan=2, sticky='we', pady=(0, 6))
        v_gy = tk.StringVar()
        cb_gy = ttk.Combobox(gy, textvariable=v_gy, state='readonly', width=62)
        cb_gy.grid(row=0, column=1, sticky='w')
        lb_gy = ttk.Label(gy, text='', foreground='#C00000', wraplength=520, justify='left')
        lb_gy.grid(row=1, column=0, columnspan=2, sticky='w')
        gy_ds = []
        bang = G.doc()

        def lam_moi_gy(*_):
            ds, note = G.loc(bang, t['loai'], t['v'])
            gy_ds[:] = ds
            cb_gy['values'] = [G.nhan(r, t['v']) for r in ds]
            if v_gy.get() not in cb_gy['values']:
                v_gy.set(cb_gy['values'][0] if ds else '')
            canh = G.kiem_tra(ds[0], t['v']) if len(ds) == 1 else []
            lb_gy.config(text='\n'.join(note + [f'{len(ds)} phương án, chọn thêm tải trọng/tốc độ/đối trọng để thu hẹp.'
                                                 if len(ds) > 1 else ''] + canh).strip())

        def ap_gy():
            if v_gy.get() in cb_gy['values']:
                r = gy_ds[list(cb_gy['values']).index(v_gy.get())]
                for a, x in G.gia_tri(r, t['v'], chon).items():
                    if a in vars_:
                        vars_[a].set(x)
                lam_moi_gy()

        ttk.Button(gy, text='Áp dụng', command=ap_gy).grid(row=0, column=0, padx=(0, 4))
        truoc = {a: t['v'].get(a) for a in G.TANG}
        dong_bo = [False]

        def doi_o(a):
            if a in G.TANG and not dong_bo[0]:
                dong_bo[0] = True
                for b, x in G.dong_bo_tang(t['v'], a, truoc[a]).items():
                    if b in vars_:
                        vars_[b].set(x)
                        truoc[b] = x
                truoc[a] = t['v'].get(a)
                dong_bo[0] = False
            if a in ('D9', 'B11', 'B12', 'B13', 'B14', 'D13', 'D18', 'B20', 'B21', 'B22', 'B23'):
                lam_moi_gy()

        muc, r = None, 1
        for fd in st['mau']['truong'][t['loai']]:
            a = fd['addr']
            if a in DAU or a in C.DU_AN:
                continue
            if fd['muc'] != muc:
                muc = fd['muc']
                ttk.Label(form, text=muc, font=('Segoe UI', 10, 'bold')).grid(row=r, column=0, columnspan=2, sticky='w', pady=(8, 2))
                r += 1
            ttk.Label(form, text=fd['nhan'], width=30).grid(row=r, column=0, sticky='w')
            var = tk.StringVar(value='' if t['v'].get(a) is None else str(t['v'].get(a)))
            khoa = fd['cong_thuc'] or C.bi_khoa(a, t['loai'], t['cau_hinh'])
            if fd['chon']:
                w = ttk.Combobox(form, textvariable=var, values=fd['chon'], width=32,
                                 state='disabled' if khoa else 'normal')
            else:
                w = ttk.Entry(form, textvariable=var, width=34, state='disabled' if khoa else 'normal')
            if fd['cong_thuc']:
                var.set('(công thức Excel tự tính)')
            w.grid(row=r, column=1, sticky='w', pady=1)
            if not fd['cong_thuc']:
                vars_[a] = var
                var.trace_add('write', lambda *_, a=a, var=var, n=fd['nhan']: (
                    t['v'].__setitem__(a, var.get()), xem_anh(var.get(), n), doi_o(a)))
            w.bind('<FocusIn>', lambda e, var=var, n=fd['nhan']: xem_anh(var.get(), n))
            r += 1
        ttk.Label(form, text='GHI CHÚ (mỗi dòng 1 ô, tối đa 10)', font=('Segoe UI', 10, 'bold')).grid(
            row=r, column=0, columnspan=2, sticky='w', pady=(8, 2))
        gc = tk.Text(form, height=5, width=70)
        gc.insert('1.0', '\n'.join(t.get('ghi_chu', [])))
        gc.grid(row=r + 1, column=0, columnspan=2, sticky='w')
        gc.bind('<KeyRelease>', lambda e: t.__setitem__('ghi_chu', [x for x in gc.get('1.0', 'end').split('\n') if x.strip()]))
        lam_moi_gy()
        xem_anh(t['v'].get('D26'), 'Mẫu cabin')
        cv.yview_moveto(0)
        dang_ve[0] = False

    def chon_thang(i):
        st['cur'] = i
        ve_ds()
        ve_form()

    lb.bind('<<ListboxSelect>>', lambda e: lb.curselection() and chon_thang(lb.curselection()[0]))

    def doi_dau(*_):
        t = thang()
        if not t or dang_ve[0]:
            return
        t['ten'] = v_ten.get().strip()
        t['v']['B9'] = t['ten']
        t['v']['D8'] = v_sl.get().strip()
        ve_ds()

    v_ten.trace_add('write', doi_dau)
    v_sl.trace_add('write', doi_dau)

    def doi_loai(_=None):
        t = thang()
        if t and v_loai.get() != t['loai']:  # loại khác: lấy lại mặc định như bấm Apply
            moi = C.thang_moi(st['mau'], v_loai.get(), t['cau_hinh'], None, t['ten'])
            moi['v']['D8'] = t['v'].get('D8')
            st['thang'][st['cur']] = moi
            ve_ds()
            ve_form()

    def doi_ch(_=None):
        t = thang()
        if t:
            t['cau_hinh'] = t['v']['B2'] = v_ch.get()
            ve_form()

    def doi_cab(_=None):
        t = thang()
        if t:
            C.ap_cabin(st['mau'], t, v_cab.get())
            ve_form()

    cb_loai.bind('<<ComboboxSelected>>', doi_loai)
    cb_ch.bind('<<ComboboxSelected>>', doi_ch)
    cb_cab.bind('<<ComboboxSelected>>', doi_cab)

    def them():
        if not st['mau']:
            return
        loai = thang()['loai'] if thang() else st['mau']['loai'][0]
        st['thang'].append(C.thang_moi(st['mau'], loai, 'Standard', None, f'L{len(st["thang"]) + 1}'))
        chon_thang(len(st['thang']) - 1)

    def nhan_ban():
        t = thang()
        if t:
            import copy
            n = copy.deepcopy(t)
            n['ten'] = n['v']['B9'] = t['ten'] + '-2'
            st['thang'].insert(st['cur'] + 1, n)
            chon_thang(st['cur'] + 1)

    def xoa():
        if thang() and messagebox.askyesno('Xoá thang', f'Xoá thang {thang()["ten"]}?'):
            st['thang'].pop(st['cur'])
            st['cur'] = min(st['cur'], len(st['thang']) - 1) if st['thang'] else None
            ve_ds()
            ve_form()

    def doc_mau(giu=False):
        p = v_mau.get().strip()
        if not p or not Path(p).exists():
            tb.config(text=f'Chưa có COD mẫu. Đặt file COD_Template_Official_Rxx.xlsm vào {C.THU_MUC_MAU} '
                           'hoặc bấm Chọn…')
            return
        tb.config(text='Đang đọc COD mẫu…')
        f.update_idletasks()
        try:
            st['mau'] = C.doc_mau(p)
        except Exception as e:
            tb.config(text=f'Không đọc được COD mẫu: {e}')
            return
        cd['cod_mau'] = p
        luu_cd()
        tb.config(text=(st['mau']['canh_bao'] or f'COD mẫu: {Path(p).name}'))
        cb_loai['values'] = st['mau']['loai']
        cb_ch['values'] = st['mau']['cau_hinh']
        kh = next((x['chon'] for x in st['mau']['truong'][st['mau']['loai'][0]] if x['addr'] == 'D7'), [])
        cb_kh['values'] = kh
        if not giu:
            st['thang'], st['cur'] = [], None
            them()

    def lay_moi_nhat():
        p = C.mau_moi_nhat()
        if p:
            v_mau.set(p)
            doc_mau(giu=True)
        else:
            tb.config(text=f'Không thấy file COD mẫu trong {C.THU_MUC_MAU}')

    def du_an():
        return {a: v.get().strip() for a, v in v_da.items() if v.get().strip()}

    def luu():
        p = filedialog.asksaveasfilename(defaultextension='.json', filetypes=[('Dự án COD', '*.json')],
                                         initialfile=f"COD_{du_an().get('B5', 'du_an')}.json")
        if p:
            C.luu_du_an(p, v_mau.get(), du_an(), st['thang'])
            trang_thai.config(text=f'Đã lưu {Path(p).name}')

    def mo():
        p = filedialog.askopenfilename(filetypes=[('Dự án COD', '*.json')])
        if not p:
            return
        d = C.mo_du_an(p)
        if not st['mau']:
            doc_mau(giu=True)
        for a, v in v_da.items():
            v.set(d['du_an'].get(a, ''))
        st['thang'] = d['thang']
        chon_thang(0 if st['thang'] else None)

    def xuat():
        if not st['mau'] or not st['thang']:
            return
        ten = [t['ten'] for t in st['thang']]
        if len({x.lower() for x in ten}) < len(ten) or not all(ten):
            messagebox.showwarning('Mã thang', 'Mã thang phải có và không trùng nhau (mỗi thang là 1 sheet).')
            return
        cd['goc'] = v_goc.get().strip()
        luu_cd()
        out = C.duong_dan_cod(v_goc.get().strip() or PHUONG_AN, du_an())
        b_xuat.config(state='disabled')
        trang_thai.config(text='Đang mở Excel và tạo COD… (vài chục giây)')

        def chay():
            try:
                C.ghi_excel(st['mau']['path'], out, du_an(), st['thang'], type_dv=st['mau']['type_dv'])
                C.luu_du_an(Path(out).with_suffix('.json'), st['mau']['path'], du_an(), st['thang'])
                kq = (True, f'Đã tạo: {out}')
            except ImportError as e:
                kq = (False, f'Không gọi được Excel (thiếu thư viện COM trong phần mềm): {e}\n{traceback.format_exc(limit=3)}')
            except Exception as e:
                kq = (False, f'Lỗi: {e}\n{traceback.format_exc(limit=2)}')
            f.after(0, xong, *kq)

        def xong(ok, msg):
            b_xuat.config(state='normal')
            trang_thai.config(text=msg.split('\n')[0])
            st['out'] = str(out) if ok else None
            b_mo.config(state='normal' if ok else 'disabled')
            if not ok:
                messagebox.showerror('Xuất COD', msg)

        threading.Thread(target=chay, daemon=True).start()

    f.after(100, doc_mau)
    return f
