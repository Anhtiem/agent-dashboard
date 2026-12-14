/* Gợi ý thông số theo catalogue Midea/Linvol (bản JS của cod_bao_gia/goi_y.py, dữ liệu thong_so_midea.csv). */
(function (root) {
  'use strict';
  const DUNG_BANG = {'Firefighter Elevator': 'Passenger Elevator'};
  const KIEU_CUA = {C2: '2 Panels Center Opening', '2PCO': '2 Panels Center Opening', S2: '2 Panels Side Opening',
    '2PSO': '2 Panels Side Opening', C4: '4 Panels Center Opening', '4PCO': '4 Panels Center Opening', C6: '6 Panels Center Opening'};
  const TANG = ['D10', 'D11', 'D12'];   // số tầng = số điểm dừng = số cửa
  const O = {'Ký hiệu': 'D9', 'Phòng máy': 'B11', 'Đối trọng': 'B12', 'Tải trọng': 'B13', 'Tốc độ': 'B14', 'Kiểu cửa ra vào': 'D13'};

  function csv(s) {                   // CSV có ngoặc kép -> [{cột: giá trị}]
    const rows = [[]]; let f = '', q = false;
    s = s.replace(/^﻿/, '');
    for (let i = 0; i < s.length; i++) {
      const c = s[i];
      if (q) { if (c === '"' && s[i + 1] === '"') { f += '"'; i++; } else if (c === '"') q = false; else f += c; }
      else if (c === '"') q = true;
      else if (c === ',') { rows[rows.length - 1].push(f); f = ''; }
      else if (c === '\n') { rows[rows.length - 1].push(f.replace(/\r$/, '')); f = ''; rows.push([]); }
      else f += c;
    }
    if (f || rows[rows.length - 1].length) rows[rows.length - 1].push(f);
    const [h, ...d] = rows.filter(r => r.length > 1);
    return d.map(r => Object.fromEntries(h.map((k, i) => [k, r[i] ?? ''])));
  }
  const so = x => { const n = parseFloat(String(x ?? '').replace(',', '.')); return isNaN(n) ? null : n; };

  function loc(bang, loai, v) {
    const lb = DUNG_BANG[loai] || loai;
    let ds = bang.filter(r => r.loai === lb);
    if (!ds.length) return [[], [`Catalogue chưa có bảng thông số cho ${loai}: tự nhập kích thước.`]];
    const note = lb !== loai ? [`${loai}: dùng bảng ${lb}.`] : [];
    const cwt = {Rear: 'Rear', Left: 'Side', Right: 'Side'}[v.B12 || ''];
    const ls = [['Ký hiệu', v.D9, (r, x) => r.model === x], ['Phòng máy', v.B11, (r, x) => r.phong_may === x],
      ['Đối trọng', cwt, (r, x) => r.doi_trong === x], ['Tải trọng', so(v.B13), (r, x) => so(r.tai) === x],
      ['Tốc độ', so(v.B14), (r, x) => r.toc_do.split(';').map(so).includes(x)], ['Kiểu cửa ra vào', v.D13, (r, x) => r.mo_cua === x]];
    for (const [ten, x, ok] of ls) {
      if (x == null || x === '') continue;
      const con = ds.filter(r => ok(r, x));
      if (con.length) ds = con;
      else note.push(`Catalogue không có ${ten} = ${v[O[ten]] || x} cho lựa chọn này: bỏ qua điều kiện đó.`);
    }
    return [ds.slice().sort((a, b) => !!a.bien_the - !!b.bien_the), note];   // bản tiêu chuẩn trước biến thể
  }
  const en811 = (r, v) => { const e = String(v.D18 || '').startsWith('EN 81-1 '); return [e ? r.oh_en811 || r.oh : r.oh, e ? r.pit_en811 || r.pit : r.pit]; };

  function nhan(r, v = {}) {
    const [oh, pit] = en811(r, v);
    const dt = {Side: 'ĐT hông', Rear: 'ĐT sau'}[r.doi_trong];
    return `${r.model} ${dt} ${r.tai}kg${r.nguoi ? ` ${r.nguoi} người` : ''} ${r.toc_do.replace(/;/g, '/')}m/s` +
      `${r.mo_cua === 'Through' ? ' · 2 cửa thông' : ''}${r.bien_the ? ` · ${r.bien_the}` : ''} | cabin ${r.cabin}` +
      ` | cửa ${r.kieu_cua} ${r.cua} | hố ${r.ho} | OH ${oh} | pit ${pit}`;
  }

  function giaTri(r, v, chon = {}) {
    const [cw, cd, ch] = r.cabin.split('x'), [dw, dh] = r.cua.split('x'), [sw, sd] = r.ho.split('x'), [oh, pit] = en811(r, v);
    const out = {B26: cw, B27: cd, B28: ch, B29: dw, B30: dh, B20: sw, B21: sd, B23: oh, B22: pit,
      B13: r.tai, D9: r.model, B11: r.phong_may, D13: r.mo_cua};
    const sp = r.toc_do.split(';');
    if (sp.length === 1) out.B14 = sp[0];
    if (r.doi_trong === 'Rear') out.B12 = 'Rear'; else if (!['Left', 'Right'].includes(v.B12)) out.B12 = 'Left';
    if (KIEU_CUA[r.kieu_cua]) out.B18 = KIEU_CUA[r.kieu_cua];
    return Object.fromEntries(Object.entries(out).filter(([a, x]) => !(chon[a] || []).length || chon[a].map(String).includes(String(x))));
  }

  function kiemTra(r, v) {
    const [oh, pit] = en811(r, v), [sw, sd] = r.ho.split('x');
    return [['B20', 'Rộng hố', sw], ['B21', 'Sâu hố', sd], ['B23', 'OH', oh], ['B22', 'Pit', pit]]
      .filter(([a, , can]) => so(v[a]) !== null && so(can) && so(v[a]) < so(can))
      .map(([a, ten, can]) => `${ten} ${Math.trunc(so(v[a]))} < ${can} theo catalogue`);
  }

  function dongBoTang(v, addr, cu) {  // nhập 1 trong 3 ô: 2 ô kia theo, trừ ô đã nhập khác
    const moi = String(v[addr] ?? '').trim(), c = String(cu ?? '').trim();
    return Object.fromEntries(TANG.filter(a => a !== addr && ['', c].includes(String(v[a] ?? '').trim())).map(a => [a, moi]));
  }

  const GY = {csv, loc, nhan, giaTri, kiemTra, dongBoTang, TANG};
  if (typeof module !== 'undefined') module.exports = GY; else root.GY = GY;
})(typeof globalThis !== 'undefined' ? globalThis : this);
