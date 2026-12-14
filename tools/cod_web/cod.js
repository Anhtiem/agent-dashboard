/* Lập COD thang máy trong trình duyệt: đọc COD mẫu (.xlsm), ghi COD nhiều thang mà không cần Excel.
   Sửa thẳng XML trong file .xlsm nên giữ nguyên macro, nút bấm, danh sách xổ xuống, khoá sheet.
   Chạy được cả trong Node (test) khi truyền JSZip, DOMParser, XMLSerializer vào COD.init. */
(function (root) {
  'use strict';
  let JSZip, DOMP, XMLS;
  const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  const NSR = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const NSX14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
  const NSXM = 'http://schemas.microsoft.com/office/excel/2006/main';
  const DV_EXT = '{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}';

  const TYPE_SHEET = {'Passenger Elevator': 'Passenger', 'Freight Elevator': 'Freight', 'Observation Elevator': 'Observation',
    'Firefighter Elevator': 'Firefighter', 'Home Elevator': 'Home', 'Car Elevator': 'Car', 'Dumbwaiter Elevator': 'Dumbwaiter'};
  // Trích từ macro Apply của COD mẫu R9: danh sách xổ xuống riêng theo loại thang
  const PO = {D18: 'EN 81-1 with China certificate,EN 81-20/50 with China certificate,EN 81-20/50 with CE certificate',
    B18: '2 Panels Center Opening,2 Panels Side Opening,4 Panels Center Opening', D9: 'MLVEL-RMR,MLVEL-RML',
    B11: 'Machine Room,Machine Roomless', B12: 'Rear,Left,Right', B14: '1.0,1.5,1.75,2.0,2.5,3.0'};
  const TYPE_DV = {
    'Firefighter Elevator': {...PO, D18: 'EN 81-72 with China certificate,EN 81-72 with CE certificate'},
    'Freight Elevator': {...PO, B18: '2 Panels Center Opening,2 Panels Side Opening,4 Panels Center Opening,6 Panels Center Opening', D9: 'LTHX,LTHW', B14: '0.5,1.0'},
    'Passenger Elevator': PO, 'Observation Elevator': PO,
    'Home Elevator': {...PO, D18: 'QCVN 32', D9: 'HOMI', B11: 'Machine Roomless', B14: '0.3,0.4,0.63'},
    'Car Elevator': {...PO, D18: 'EN 81-1 with China certificate', B18: '4 Panels Center Opening,6 Panels Center Opening', D9: 'LTHX CAR,LTHW CAR', B12: 'Left,Right', B14: '0.5,1.0'},
    'Dumbwaiter Elevator': {...PO, D18: 'Standard', B18: 'Window,Floor', D9: 'LTC', B11: 'Machine Roomless', B14: '0.4'}};
  // GetDataFromOtherSheet: ô COD <- cột sheet Database theo mẫu cabin
  const DB_MAP = {B31: 'E', B32: 'F', B37: 'V', B38: 'V', D27: 'G', D30: 'J', D37: 'W', D38: 'W', B42: 'L', B43: 'M', D42: 'T', D43: 'U'};
  const DU_AN = {B5: 'Mã dự án (Project No.)', B7: 'Tên dự án', B8: 'Địa chỉ dự án', D4: 'Khách hàng',
    D7: 'Loại khách hàng', B4: 'Nhân viên kinh doanh', D5: 'Vị trí dự án'};
  const GHI_CHU = Array.from({length: 10}, (_, i) => 'A' + (70 + i));
  const VBA_DA_KIEM = {'7f6b1a5ef7020df5729488859c3f2c93df077d4d': 'R9'};
  const VUNG_APPLY = [2, 2, 4, 68];   // B2:D68: vùng Apply dán danh sách xổ xuống từ sheet mẫu loại thang

  // ---------- ô, vùng ----------
  const colNum = s => [...s].reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0);
  const colStr = n => { let s = ''; while (n) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = (n - m - 1) / 26; } return s; };
  const parseA = a => { const m = /^\$?([A-Z]+)\$?(\d+)$/.exec(a); return [colNum(m[1]), +m[2]]; };
  const rect = s => { const [a, b = a] = s.split(':'); const [c1, r1] = parseA(a), [c2, r2] = parseA(b); return [c1, r1, c2, r2]; };
  function cellsOf(sqref) {          // vùng -> danh sách ô; vùng quá lớn giữ nguyên chuỗi
    const out = [];
    for (const p of sqref.trim().split(/\s+/)) {
      const [c1, r1, c2, r2] = rect(p);
      if ((c2 - c1 + 1) * (r2 - r1 + 1) > 5000) { out.push(p); continue; }
      for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) out.push(colStr(c) + r);
    }
    return out;
  }
  const inRect = (a, [c1, r1, c2, r2]) => { if (a.includes(':')) return false; const [c, r] = parseA(a); return c >= c1 && c <= c2 && r >= r1 && r <= r2; };

  function khoaO(loai, ch) {
    const k = [];
    if (ch === 'Standard') k.push('B10', 'B16:B18', 'B35', 'B37:B40', 'D17:D18', 'B42:B44', 'D26:D34', 'D37:D39', 'D42:D44', 'D35');
    if (['Home Elevator', 'Dumbwaiter Elevator', 'Car Elevator'].includes(loai)) k.push('D18');
    if (!['Freight Elevator', 'Car Elevator'].includes(loai)) k.push('B68', 'D68');
    if (loai === 'Firefighter Elevator') k.push('D32', 'B42', 'D42');
    if (loai === 'Dumbwaiter Elevator') k.push('B42:B44', 'B33:B35', 'D32:D35', 'D29');
    if (loai === 'Home Elevator') k.push('B35');
    return k.concat(['D46', 'D26', 'A1', 'D1', 'D28:D29', 'D31', 'B31:B32', 'D23:D24', 'D40', 'E37:F37', 'E38:I40']);
  }
  const biKhoa = (a, loai, ch) => khoaO(loai, ch).some(v => inRect(a, rect(v)));

  // ---------- đọc gói xlsx ----------
  const xml = s => new DOMP().parseFromString(s, 'application/xml');
  const ser = d => new XMLS().serializeToString(d);
  const kids = (el, name, ns = NS) => Array.from(el.childNodes).filter(n => n.nodeType === 1 && n.localName === name && n.namespaceURI === ns);
  const kid = (el, name, ns) => kids(el, name, ns)[0];
  const all = (el, name, ns = NS) => Array.from(el.getElementsByTagNameNS(ns, name));
  const txt = el => el ? el.textContent : '';

  async function goi(buf) {
    const zip = await JSZip.loadAsync(buf);
    const wbDoc = xml(await zip.file('xl/workbook.xml').async('string'));
    const rels = xml(await zip.file('xl/_rels/workbook.xml.rels').async('string'));
    const tgt = {};
    for (const r of Array.from(rels.documentElement.childNodes).filter(n => n.nodeType === 1))
      tgt[r.getAttribute('Id')] = 'xl/' + r.getAttribute('Target').replace(/^\/?xl\//, '').replace(/^\//, '');
    const sheets = all(wbDoc, 'sheet').map(s => ({name: s.getAttribute('name'), state: s.getAttribute('state') || 'visible',
      path: tgt[s.getAttributeNS(NSR, 'id')], el: s}));
    const ssf = zip.file('xl/sharedStrings.xml');
    const ss = ssf ? all(xml(await ssf.async('string')), 'si').map(si => all(si, 't').map(txt).join('')) : [];
    const names = {};
    for (const d of all(wbDoc, 'definedName')) if (!d.hasAttribute('localSheetId')) names[d.getAttribute('name')] = txt(d);
    return {zip, wbDoc, sheets, ss, names};
  }

  function docSheet(g, doc) {        // {ô: {v, f}}
    const out = {};
    for (const c of all(doc, 'c')) {
      const t = c.getAttribute('t'), v = kid(c, 'v'), f = kid(c, 'f');
      let val = v ? txt(v) : null;
      if (t === 's' && val !== null) val = g.ss[+val];
      else if (t === 'inlineStr') val = all(c, 't').map(txt).join('');
      else if (t === 'b') val = val === '1';
      else if (val !== null && t !== 'str' && t !== 'e' && val !== '' && !isNaN(val)) val = +val;
      out[c.getAttribute('r')] = {v: val, f: !!f};
    }
    return out;
  }

  async function sheetDoc(g, name) {
    const s = g.sheets.find(x => x.name === name);
    return s ? xml(await g.zip.file(s.path).async('string')) : null;
  }

  function dvMap(doc) {             // {ô đầu vùng: công thức danh sách} từ DV thường và x14
    const out = {};
    for (const d of all(doc, 'dataValidation')) if (d.getAttribute('type') === 'list')
      for (const p of (d.getAttribute('sqref') || '').split(/\s+/)) if (p) out[p.split(':')[0]] = txt(kid(d, 'formula1'));
    for (const d of all(doc, 'dataValidation', NSX14)) {
      const f = all(d, 'f', NSXM)[0], sq = all(d, 'sqref', NSXM)[0];
      if (f && sq) for (const p of txt(sq).split(/\s+/)) if (p) out[p.split(':')[0]] = txt(f);
    }
    return out;
  }

  async function giaTri(g, cache, sheetName, f) {   // công thức danh sách -> các lựa chọn
    f = String(f || '').trim().replace(/^=/, '');
    if (f.startsWith('"')) return f.replace(/^"|"$/g, '').split(',').map(x => x.trim()).filter(Boolean);
    if (g.names[f]) f = g.names[f];
    const m = /^(?:'?([^'!]+)'?!)?(\$?[A-Z]+\$?\d+(?::\$?[A-Z]+\$?\d+)?)$/.exec(f);
    if (!m) return [];
    const sh = m[1] || sheetName;
    if (!cache[sh]) { const d = await sheetDoc(g, sh); cache[sh] = d ? docSheet(g, d) : {}; }
    const [c1, r1, c2, r2] = rect(m[2].replace(/\$/g, '')), out = [];
    for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) {
      const v = cache[sh][colStr(c) + r];
      if (v && v.v !== null && v.v !== '' && !out.includes(String(v.v))) out.push(String(v.v));
    }
    return out;
  }

  async function sha1(u8) {
    const c = root.crypto && root.crypto.subtle ? root.crypto.subtle : require('crypto').webcrypto.subtle;
    return Array.from(new Uint8Array(await c.digest('SHA-1', u8))).map(b => b.toString(16).padStart(2, '0')).join('');
  }

  // ---------- đọc COD mẫu ----------
  async function docMau(buf) {
    const g = await goi(buf), cache = {};
    const val = async n => cache[n] || (cache[n] = docSheet(g, await sheetDoc(g, n)));
    const tmp = await val('TempData');
    const cot = c => { const o = []; for (let r = 2; r < 20; r++) { const v = tmp[c + r]; if (v && v.v) o.push(String(v.v)); } return o; };
    const loai = cot('A'), cauHinh = cot('B');
    const dbv = await val('Database'), db = [];
    for (let r = 3; r < 2000; r++) {
      const b = dbv['B' + r], d = dbv['D' + r];
      if (!b && !d && r > 200) break;
      if (b && b.v && d && d.v) {
        const row = {type: String(b.v), config: String((dbv['C' + r] || {}).v || ''), model: String(d.v)};
        for (let c = 1; c <= 40; c++) { const x = dbv[colStr(c) + r]; if (x && x.v !== null) row[colStr(c)] = x.v; }
        db.push(row);
      }
    }
    const slots = [];
    for (const s of g.sheets) if (s.state === 'visible') {
      const v = await val(s.name);
      if (String((v.B1 || {}).v || '').startsWith('CONTRACT ORDERING')) slots.push(s.name);
    }
    if (!slots.length) throw new Error('COD mẫu không có sheet thang nào (ô B1 = CONTRACT ORDERING DATA)');
    const base = await val(slots[0]);
    const congThuc = new Set(Object.keys(base).filter(a => base[a].f));
    const vba = g.zip.file('xl/vbaProject.bin');
    const vt = vba ? await sha1(await vba.async('uint8array')) : '';
    const canhBao = VBA_DA_KIEM[vt] ? '' : 'Macro trong COD mẫu này khác bản R9 đã kiểm: danh sách xổ xuống và khoá ô đang theo R9. Mở file xuất ra kiểm lại, hoặc nhờ Claude cập nhật.';
    const tieuDe = x => typeof x === 'string' && x.includes('/') && x.split('/')[0].trim() === x.split('/')[0].trim().toUpperCase() && /[A-Z]/.test(x.split('/')[0]);
    const truong = {};
    for (const lt of loai) {
      const sn = TYPE_SHEET[lt];
      if (!g.sheets.some(s => s.name === sn)) continue;
      const ws = await val(sn), dv = dvMap(await sheetDoc(g, sn));
      for (const [a, v] of Object.entries(TYPE_DV[lt] || {})) dv[a] = `"${v}"`;
      const ds = []; let muc = 'THÔNG TIN COD';
      const gv = a => (ws[a] || {}).v ?? null;
      for (let r = 2; r < 69; r++) {
        const a = gv('A' + r);
        if (tieuDe(a) && gv('B' + r) === null) { muc = a.split('/').pop().trim().split('  ')[0].trim() || a; continue; }
        for (const col of ['A', 'C']) {
          const nhan = gv(col + r);
          if (!nhan || !String(nhan).trim() || tieuDe(nhan)) continue;
          const addr = colStr(colNum(col) + 1) + r;
          const lines = String(nhan).split('\n').map(x => x.trim()).filter(Boolean);
          ds.push({addr, muc, nhan: lines.length > 1 ? lines[lines.length - 1] : lines[0], en: lines[0],
            mac_dinh: gv(addr), cong_thuc: congThuc.has(addr), chon: dv[addr] ? await giaTri(g, cache, sn, dv[addr]) : []});
        }
      }
      truong[lt] = ds;
    }
    return {loai, cau_hinh: cauHinh, db, truong, slots, canh_bao: canhBao};
  }

  const mauCabin = (mau, loai) => [...new Set(mau.db.filter(d => d.type === loai).map(d => d.model))];
  function apCabin(mau, t, model) {
    t.v.D26 = model;
    const d = mau.db.find(x => x.model === model);
    if (d) for (const [a, c] of Object.entries(DB_MAP)) t.v[a] = d[c] ?? null;
  }
  function homNay() { const d = new Date(); return `${String(d.getDate()).padStart(2, '0')}/${String(d.getMonth() + 1).padStart(2, '0')}/${d.getFullYear()}`; }
  function thangMoi(mau, loai, ch = 'Standard', model = null, ten = 'L1') {
    const t = {ten, loai, cau_hinh: ch, v: {}, ghi_chu: []};
    for (const f of mau.truong[loai]) if (!f.cong_thuc && f.addr !== 'D21') t.v[f.addr] = f.mac_dinh;
    Object.assign(t.v, {B2: ch, B3: homNay(), B9: ten, B10: loai});
    apCabin(mau, t, model || mauCabin(mau, loai)[0] || '');
    return t;
  }

  // ---------- ghi ----------
  function excelVal(v) {            // chuỗi số -> số, dd/mm/yyyy -> số ngày Excel
    if (v === null || v === undefined) return '';
    if (typeof v === 'string') {
      const s = v.trim();
      if (/^\d{1,9}$/.test(s)) return +s;
      const m = /^(\d{1,2})\/(\d{1,2})\/(\d{4})$/.exec(s);
      if (m) return (Date.UTC(+m[3], +m[2] - 1, +m[1]) - Date.UTC(1899, 11, 30)) / 864e5;
    }
    return v;
  }

  function oCell(doc, addr) {      // tìm/tạo <c r=addr> đúng thứ tự
    const sd = all(doc, 'sheetData')[0];
    const [c, r] = parseA(addr);
    let row = kids(sd, 'row').find(x => +x.getAttribute('r') === r);
    if (!row) {
      row = doc.createElementNS(NS, 'row'); row.setAttribute('r', r);
      const nx = kids(sd, 'row').find(x => +x.getAttribute('r') > r);
      sd.insertBefore(row, nx || null);
    }
    let cell = kids(row, 'c').find(x => x.getAttribute('r') === addr);
    if (!cell) {
      cell = doc.createElementNS(NS, 'c'); cell.setAttribute('r', addr);
      const st = row.getAttribute('s'); if (st && row.getAttribute('customFormat') === '1') cell.setAttribute('s', st);
      const nx = kids(row, 'c').find(x => parseA(x.getAttribute('r'))[0] > c);
      row.insertBefore(cell, nx || null);
      row.removeAttribute('spans');
    }
    return cell;
  }

  function datO(doc, addr, v) {
    const c = oCell(doc, addr);
    if (kid(c, 'f')) return;
    for (const n of Array.from(c.childNodes)) c.removeChild(n);
    c.removeAttribute('t');
    v = excelVal(v);
    if (v === '' ) return;
    if (typeof v === 'number') { const e = doc.createElementNS(NS, 'v'); e.textContent = String(v); c.appendChild(e); return; }
    c.setAttribute('t', 'inlineStr');
    const is = doc.createElementNS(NS, 'is'), t = doc.createElementNS(NS, 't');
    t.setAttributeNS('http://www.w3.org/XML/1998/namespace', 'xml:space', 'preserve'); t.textContent = String(v); is.appendChild(t); c.appendChild(is);
  }

  // ô khoá / mở: nhân bản kiểu ô (xf) với protection locked
  function kieuKhoa(styles) {
    const xfs = all(styles, 'cellXfs')[0], cache = {};
    return (s, khoa) => {
      const k = `${s || 0}|${khoa}`;
      if (cache[k] !== undefined) return cache[k];
      const goc = kids(xfs, 'xf')[+s || 0], x = goc.cloneNode(true);
      for (const p of kids(x, 'protection')) x.removeChild(p);
      x.setAttribute('applyProtection', '1');
      if (!khoa) { const p = styles.createElementNS(NS, 'protection'); p.setAttribute('locked', '0'); x.insertBefore(p, kid(x, 'extLst') || null); }
      xfs.appendChild(x);
      xfs.setAttribute('count', kids(xfs, 'xf').length);
      return (cache[k] = kids(xfs, 'xf').length - 1);
    };
  }

  function dvChuyen(tDoc, nguon, loai) {
    // DV trong B2:D68 lấy theo sheet mẫu loại thang (như Apply dán Validation), ngoài vùng giữ của sheet thang
    const loc = (sq, trong) => cellsOf(sq).filter(a => inRect(a, VUNG_APPLY) === trong).join(' ');
    const goc = all(tDoc, 'dataValidations')[0];
    // DV thường
    for (const d of all(tDoc, 'dataValidation')) { const s = loc(d.getAttribute('sqref'), false); s ? d.setAttribute('sqref', s) : d.parentNode.removeChild(d); }
    for (const d of all(nguon, 'dataValidation')) {
      const s = loc(d.getAttribute('sqref'), true); if (!s) continue;
      const n = tDoc.importNode(d, true); n.setAttribute('sqref', s); n.removeAttributeNS('http://schemas.microsoft.com/office/spreadsheetml/2014/revision', 'uid'); goc.appendChild(n);
    }
    // DV x14 (danh sách tham chiếu sheet khác)
    const x14 = el => { const e = all(el, 'ext').find(x => x.getAttribute('uri') === DV_EXT); return e ? all(e, 'dataValidations', NSX14)[0] : null; };
    let tx = x14(tDoc);
    if (tx) for (const d of all(tx, 'dataValidation', NSX14)) {
      const sq = all(d, 'sqref', NSXM)[0], s = loc(txt(sq), false); s ? (sq.textContent = s) : tx.removeChild(d);
    }
    const nx = x14(nguon);
    if (nx && tx) for (const d of all(nx, 'dataValidation', NSX14)) {
      const s = loc(txt(all(d, 'sqref', NSXM)[0]), true); if (!s) continue;
      const n = tDoc.importNode(d, true); all(n, 'sqref', NSXM)[0].textContent = s; tx.appendChild(n);
    }
    // danh sách riêng theo loại thang (macro Apply)
    for (const [a, f] of Object.entries(TYPE_DV[loai] || {})) {
      for (const d of all(tDoc, 'dataValidation')) { const s = cellsOf(d.getAttribute('sqref')).filter(x => x !== a).join(' '); s ? d.setAttribute('sqref', s) : d.parentNode.removeChild(d); }
      if (tx) for (const d of all(tx, 'dataValidation', NSX14)) { const sq = all(d, 'sqref', NSXM)[0], s = cellsOf(txt(sq)).filter(x => x !== a).join(' '); s ? (sq.textContent = s) : tx.removeChild(d); }
      const d = tDoc.createElementNS(NS, 'dataValidation');
      for (const [k, v] of [['type', 'list'], ['allowBlank', '1'], ['showInputMessage', '1'], ['showErrorMessage', '1'], ['sqref', a]]) d.setAttribute(k, v);
      const f1 = tDoc.createElementNS(NS, 'formula1'); f1.textContent = `"${f}"`; d.appendChild(f1); goc.appendChild(d);
    }
    goc.setAttribute('count', kids(goc, 'dataValidation').length);
    if (tx) tx.setAttribute('count', kids(tx, 'dataValidation', NSX14).length);
  }

  function tenSheet(s, daCo) {
    s = String(s || 'Thang').replace(/[\[\]:*?\/\\]/g, '-').replace(/^'+|'+$/g, '').slice(0, 31) || 'Thang';
    let goc = s, i = 2;
    while (daCo.some(x => x.toLowerCase() === s.toLowerCase())) s = `${goc.slice(0, 28)}(${i++})`;
    return s;
  }
  const esc = s => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const quoteName = n => `'${n.replace(/'/g, "''")}'`;

  async function ghiCOD(buf, duAn, thang, mau) {
    const g = await goi(buf);
    const slots = mau ? mau.slots : null;
    const cod = [];
    for (const s of g.sheets) if (s.state === 'visible') {
      const d = await sheetDoc(g, s.name), v = docSheet(g, d);
      if (String((v.B1 || {}).v || '').startsWith('CONTRACT ORDERING')) cod.push({s, d});
    }
    if (thang.length > cod.length) throw new Error(`COD mẫu có ${cod.length} sheet thang: tối đa ${cod.length} thang mỗi file. Tách thành nhiều file.`);
    // thang 1 vào sheet "Main" (sheet Price tham chiếu), thang 2 vào "Main (2)"...
    const so = n => +((/\((\d+)\)\s*$/.exec(n) || [0, 1])[1]);
    cod.sort((a, b) => so(a.s.name) - so(b.s.name));
    const stylesF = 'xl/styles.xml', styles = xml(await g.zip.file(stylesF).async('string')), kieu = kieuKhoa(styles);
    const doi = [], daCo = g.sheets.filter(s => !cod.some(c => c.s === s)).map(s => s.name);
    for (let i = 0; i < cod.length; i++) {
      const {s, d} = cod[i], t = thang[i];
      if (!t) { s.el.setAttribute('state', 'hidden'); for (const v of all(d, 'sheetView')) v.removeAttribute('tabSelected'); g.zip.file(s.path, ser(d)); continue; }
      const nguon = await sheetDoc(g, TYPE_SHEET[t.loai]);
      dvChuyen(d, nguon, t.loai);
      const gt = {...t.v, ...duAn};
      for (const [a, v] of Object.entries(gt)) if (a !== 'D21' && /^[A-Z]+\d+$/.test(a)) datO(d, a, v);
      (t.ghi_chu || []).slice(0, GHI_CHU.length).forEach((x, j) => datO(d, GHI_CHU[j], x));
      if (gt.D21) { datO(d, 'D21', gt.D21); if (['Concrete', 'Concrete at floor and middle beam', 'Steel'].includes(gt.D21)) { datO(d, 'D23', ''); datO(d, 'D24', ''); } }
      // khoá ô như Apply: mở hết rồi khoá các vùng
      for (let r = 2; r <= 68; r++) for (const c of ['B', 'D']) oCell(d, c + r);
      for (const c of all(d, 'c')) c.setAttribute('s', kieu(c.getAttribute('s'), biKhoa(c.getAttribute('r'), t.loai, t.cau_hinh)));
      for (const c of all(d, 'col')) c.setAttribute('style', kieu(c.getAttribute('style'), false));
      for (const v of all(d, 'sheetView')) i === 0 ? v.setAttribute('tabSelected', '1') : v.removeAttribute('tabSelected');
      const ten = tenSheet(t.ten, daCo); daCo.push(ten);
      doi.push([s.name, ten]); s.el.setAttribute('name', ten);
      g.zip.file(s.path, ser(d));
    }
    g.zip.file(stylesF, ser(styles));
    // đổi tên sheet: sửa tham chiếu trong công thức, tên định nghĩa
    const thay = str => doi.reduce((x, [cu, moi]) => x
      .replace(new RegExp(`'${esc(cu.replace(/'/g, "''"))}'!`, 'g'), `${quoteName(moi)}!`)
      .replace(new RegExp(`(^|[^A-Za-z0-9_.'])${esc(cu)}!`, 'g'), `$1${quoteName(moi)}!`), str);
    for (const dn of all(g.wbDoc, 'definedName')) dn.textContent = thay(dn.textContent);
    // xếp lại thứ tự tab: các sheet thang theo thứ tự thang, sheet ẩn sau; sửa localSheetId theo vị trí mới
    const viTri = cod.map(c => g.sheets.indexOf(c.s)).sort((a, b) => a - b);
    const moi = g.sheets.slice();
    cod.forEach((c, i) => { moi[viTri[i]] = c.s; });
    const map = g.sheets.map(s => moi.indexOf(s));
    const cha = g.sheets[0].el.parentNode;
    for (const s of moi) cha.appendChild(s.el);
    for (const dn of all(g.wbDoc, 'definedName')) if (dn.hasAttribute('localSheetId')) dn.setAttribute('localSheetId', map[+dn.getAttribute('localSheetId')]);
    for (const v of all(g.wbDoc, 'workbookView')) { v.setAttribute('activeTab', viTri[0]); v.setAttribute('firstSheet', '0'); }
    let cp = all(g.wbDoc, 'calcPr')[0];
    if (cp) cp.setAttribute('fullCalcOnLoad', '1');
    g.zip.file('xl/workbook.xml', ser(g.wbDoc));
    for (const s of g.sheets) {
      const f = g.zip.file(s.path); if (!f) continue;
      const str = await f.async('string'), moi = thay(str);
      if (moi !== str) g.zip.file(s.path, moi);
    }
    const app = g.zip.file('docProps/app.xml');
    if (app) { let a = await app.async('string'); for (const [cu, moi] of doi) a = a.replace(`<vt:lpstr>${cu}</vt:lpstr>`, `<vt:lpstr>${moi.replace(/&/g, '&amp;').replace(/</g, '&lt;')}</vt:lpstr>`); g.zip.file('docProps/app.xml', a); }
    if (g.zip.file('xl/calcChain.xml')) {      // calcChain cũ có thể lệch: bỏ, Excel tự dựng lại
      g.zip.remove('xl/calcChain.xml');
      const ct = await g.zip.file('[Content_Types].xml').async('string');
      g.zip.file('[Content_Types].xml', ct.replace(/<Override[^>]*PartName="\/xl\/calcChain.xml"[^>]*\/>/, ''));
      const r = await g.zip.file('xl/_rels/workbook.xml.rels').async('string');
      g.zip.file('xl/_rels/workbook.xml.rels', r.replace(/<Relationship[^>]*Target="calcChain.xml"[^>]*\/>/, ''));
    }
    return g.zip.generateAsync({type: 'uint8array', compression: 'DEFLATE', mimeType: 'application/vnd.ms-excel.sheet.macroEnabled.12'});
  }

  const COD = {init(o) { JSZip = o.JSZip; DOMP = o.DOMParser; XMLS = o.XMLSerializer; return COD; },
    docMau, ghiCOD, thangMoi, apCabin, mauCabin, khoaO, biKhoa, excelVal, cellsOf, tenSheet,
    TYPE_SHEET, TYPE_DV, DB_MAP, DU_AN, GHI_CHU};
  if (typeof module !== 'undefined') module.exports = COD; else root.COD = COD;
  if (root.JSZip && root.DOMParser) COD.init({JSZip: root.JSZip, DOMParser: root.DOMParser, XMLSerializer: root.XMLSerializer});
})(typeof globalThis !== 'undefined' ? globalThis : this);
