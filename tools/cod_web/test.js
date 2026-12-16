// node test.js [COD_mau.xlsm] — kiểm gợi ý Midea; nếu có COD mẫu thì kiểm luôn ghi COD.
const fs = require('fs'), assert = require('assert'), path = require('path');
const GY = require('./goi_y.js');
const b = GY.csv(fs.readFileSync(path.join(__dirname, '../cod_bao_gia/thong_so_midea.csv'), 'utf8'));
let [ds, note] = GY.loc(b, 'Passenger Elevator', {B11: 'Machine Room', B12: 'Left', B13: '1000', B14: '1.5'});
assert(ds.length === 1 && ds[0].ho === '2300x1800' && ds[0].oh === '4300');
const g = GY.giaTri(ds[0], {D18: 'EN 81-1 with China certificate'});
assert(g.B23 === '3900' && g.B26 === '1600' && g.B18 === '2 Panels Center Opening' && g.B12 === 'Left');
assert.deepStrictEqual(GY.kiemTra(ds[0], {B20: '2200', B21: '1800'}), ['Rộng hố 2200 < 2300 theo catalogue']);
[ds] = GY.loc(b, 'Freight Elevator', {B13: '3000', D13: 'Through', B11: 'Machine Roomless'});
assert(ds.length === 1 && ds[0].ho === '3500x3150');
[ds, note] = GY.loc(b, 'Passenger Elevator', {B13: '630', D13: 'Through'});
assert(ds.length && note.length);
assert.deepStrictEqual(GY.loc(b, 'Observation Elevator', {})[0], []);
assert(GY.loc(b, 'Home Elevator', {B13: '320', B12: 'Rear'})[0].length === 4);
assert.deepStrictEqual(GY.dongBoTang({D10: '8', D11: '', D12: '5'}, 'D10', '5'), {D11: '8', D12: '8'});
assert.deepStrictEqual(GY.dongBoTang({D10: '8', D11: '', D12: '6'}, 'D10', '5'), {D11: '8'});
console.log('OK goi_y.js', b.length, 'dòng');

const mau = process.argv[2];
if (mau) (async () => {
  const JSZip = require('jszip'), {DOMParser, XMLSerializer} = require('@xmldom/xmldom');
  const COD = require('./cod.js').init({JSZip, DOMParser, XMLSerializer});
  const buf = fs.readFileSync(mau), m = await COD.docMau(buf);
  // danh sách xổ xuống phải đúng sheet Main của COD mẫu (Apply không chép Validation), trừ ô theo loại thang
  const ch = (lt, a) => m.truong[lt].find(f => f.addr === a).chon;
  assert.deepStrictEqual(ch('Passenger Elevator', 'B58'), ['Cable', 'Air conditioner & cable', 'None']);
  assert.deepStrictEqual(ch('Passenger Elevator', 'D39'), ['None', 'E30', 'E120']);
  assert.deepStrictEqual(ch('Freight Elevator', 'D9'), ['LTHX', 'LTHW']);
  const t1 = COD.thangMoi(m, 'Freight Elevator', 'Standard', null, 'EL1-A'); t1.v.B13 = '3000'; t1.v.D21 = 'Steel';
  const t2 = COD.thangMoi(m, 'Passenger Elevator', 'Customization', null, 'EL2');
  const z = await JSZip.loadAsync(await COD.ghiCOD(buf, {B5: 'ELV-1'}, [t1, t2], m));
  const wb = await z.file('xl/workbook.xml').async('string');
  assert(/name="EL1-A"/.test(wb) && /name="EL2"/.test(wb) && z.file('xl/vbaProject.bin'));
  const rid = /name="EL1-A" sheetId="\d+"(?: state="\w+")? r:id="(rId\d+)"/.exec(wb)[1];
  const rels = await z.file('xl/_rels/workbook.xml.rels').async('string');
  const sx = await z.file('xl/' + new RegExp(`Id="${rid}"[^>]*Target="([^"]+)"`).exec(rels)[1]).async('string');
  assert(/sqref="[^"]*\bB58\b[^"]*"[^>]*>\s*<formula1>"Cable, Air conditioner &amp; cable, None"/.test(sx) || /<formula1>"Cable, Air conditioner &amp; cable, None"<\/formula1>/.test(sx), 'B58 mất danh sách gốc');
  assert(/<formula1>"LTHX,LTHW"<\/formula1>/.test(sx), 'D9 freight');
  // nhiều thang hơn số sheet trong mẫu: sheet được nhân bản, có đủ tên, Print_Area, combo riêng
  const n = m.slots.length + 3, ds = Array.from({length: n}, (_, i) => COD.thangMoi(m, 'Passenger Elevator', 'Standard', null, 'T' + (i + 1)));
  const z2 = await JSZip.loadAsync(await COD.ghiCOD(buf, {B5: 'ELV-2'}, ds, m));
  const wb2 = await z2.file('xl/workbook.xml').async('string');
  for (let i = 1; i <= n; i++) assert(new RegExp(`name="T${i}"`).test(wb2), 'thiếu sheet T' + i);
  assert.strictEqual((wb2.match(/_xlnm.Print_Area/g) || []).length, (wb.match(/_xlnm.Print_Area/g) || []).length + 3);
  const ids = new Set(); let trung = 0;
  for (const f of Object.keys(z2.files).filter(f => f.endsWith('.vml')))
    for (const [, x] of (await z2.file(f).async('string')).matchAll(/o:spid="_x0000_s(\d+)"/g)) ids.has(x) ? trung++ : ids.add(x);
  assert.strictEqual(trung, 0, 'shape id trùng');
  console.log('OK cod.js', n, 'thang');
})().catch(e => { console.error(e); process.exit(1); });
