// รัน: node tests/workfile.test.js — บัตรประจำตัวของไฟล์ การปฏิเสธไฟล์ผิด และเรื่องที่ควรดูก่อนปิดงาน
const assert = require('assert');
const R = require('../js/registry.js'), W = require('../js/workfile.js'), Book = require('../js/book.js');
require('../standards/iso27001-2022.js');
// มาตรฐานสมมติ: เลขข้อซ้ำกับ 27001 และมีส่วนที่เลือก N/A ได้
R.add({ id: 'demo-2030', label: 'DEMO', fileTag: 'DEMO', sections: [
  { id: 'clause', sheet: 'Checklist', groups: [{ code: '5', items: [{ no: '5.1', ask: 'x', look: [] }] }] },
  { id: 'annex', applicability: true, sheet: 'Annex', groups: [{ code: 'A.5', items: [{ no: 'A.5.1', ask: 'y', look: [] }] }] }] });
const std = R.get('iso27001-2022'), NOW = '2026-12-26T04:00:00.000Z';
const copy = o => JSON.parse(JSON.stringify(o));
const code = fn => { try { fn(); } catch (e) { return e.code || 'ERR ' + e.message; } return 'ok'; };

assert.equal(std.items.size, 123);
assert.deepEqual(std.sections.map(x => x.groups.map(g => g.items.length)), [[4, 3, 5, 7, 3, 6, 2], [37, 8, 14, 34]]);
const st = W.create(std.id);
st.info = { org: 'บริษัท ตัวอย่าง จำกัด', from: '2026-12-01' };
st.items['iso27001-2022:4.1'] = { result: 'minor', evidence: 'บรรทัด 1\nบรรทัด 2 😀 _x000A_', orgText: 'ก'.repeat(50000) };
st.items['iso27001-2022:A.5.1'] = { use: 'yes', useReason: 'ความเสี่ยง R-1', impl: 'done', result: 'conform' };
assert([...std.items.values()].every(i => i.ask && i.look.length >= 2));       // ทุกข้อต้องมีคำถามและตัวอย่าง
assert.equal(new Set([...std.items.values()].map(i => i.ask)).size, 123);
st.controls.push({ id: 'C-01', name: 'ทบทวนสิทธิ์', refs: ['iso27001-2022:A.5.1', 'iso27001-2022:A.8.2'] }, { id: 'C-02', name: 'กฎเฉพาะองค์กร', refs: [], result: 'conform' });
st.findings.push({ no: 'F-01', item: 'iso27001-2022:4.1', level: 'minor', what: 'ทดสอบ' });
const good = W.pack(st, 'test', NOW);

// ไป-กลับผ่านแถวใน Excel ได้ข้อมูลเดิม และไม่มีช่องไหนยาวเกินที่ Excel รับ
const rows = W.toRows(good);
assert(rows.every(r => r[1].length <= 32767) && rows.length > 9);
assert.deepEqual(W.check(W.fromRows(rows), R), st);

// บัตรประจำตัว
const bad = f => { const x = copy(good); f(x); return code(() => W.check(x, R)); };
assert.equal(bad(() => {}), 'ok');
assert.equal(bad(x => delete x.app), 'foreign');
assert.equal(bad(x => x.app = 'other'), 'foreign');
assert.equal(bad(x => x.schema = 4), 'newer');
assert.equal(bad(x => x.standard = 'iso9001-2015'), 'unsupported');
assert.equal(bad(x => x.standard = 'constructor'), 'unsupported');
assert.equal(bad(x => delete x.standard), 'damaged');
assert.equal(bad(x => x.standard = 'demo-2030'), 'damaged');          // เลขข้อของ 27001 ต้องไม่ไปลงมาตรฐานอื่น
assert.equal(bad(x => x.engagement = 'abc'), 'damaged');
assert.equal(bad(x => x.items['iso27001-2022:4.9'] = {}), 'damaged');
assert.equal(bad(x => x.items['iso27001-2022:4.1'].result = 'na'), 'damaged');  // N/A ไม่ใช่ผลที่เลือกเอง
assert.equal(bad(x => x.items['iso27001-2022:4.1'].use = 'no'), 'damaged');    // clause เลือกไม่ใช้ไม่ได้
assert.equal(bad(x => x.items['iso27001-2022:A.5.1'].use = 'maybe'), 'damaged');
assert.equal(bad(x => x.items['iso27001-2022:A.5.1'].impl = 'x'), 'damaged');
assert.equal(bad(x => x.schema = 2), 'ok');                                    // ไฟล์ beta.2
assert.equal(bad(x => x.controls[0].refs.push('iso27001-2022:4.1')), 'damaged');
assert.equal(bad(x => x.controls[0].refs.push('iso27001-2022:A.5.38')), 'damaged');
assert.equal(bad(x => x.controls[0].refs.push('iso27001-2022:A.5.1')), 'damaged');
assert.equal(bad(x => x.controls[1].id = 'C-01'), 'damaged');
assert.equal(bad(x => delete x.controls), 'damaged');
assert.equal(bad(x => x.findings[0].item = 'C-02'), 'ok');
assert.equal(bad(x => x.findings[0].item = 'C-09'), 'damaged');
// ไฟล์ beta.1 (โครงสร้างเวอร์ชัน 1) ไม่มี control ยังเปิดได้
assert.equal(bad(x => { x.schema = 1; delete x.controls; delete x.items['iso27001-2022:A.5.1']; }), 'ok')
assert.equal(bad(x => x.items['iso27001-2022:4.1'].result = 'toString'), 'damaged');
assert.equal(bad(x => x.items['iso27001-2022:4.1'].date = '26/12/2569'), 'damaged');
assert.equal(bad(x => x.items['iso27001-2022:4.1'].note = 5), 'damaged');
assert.equal(bad(x => x.findings.push(copy(x.findings[0]))), 'damaged');
assert.equal(code(() => W.check(null, R)), 'foreign');
assert.equal(code(() => W.parseJson('{"app":')), 'foreign');

// Excel ที่ข้อมูลฝังไม่ครบหรือถูกแก้
const cut = f => { const x = copy(rows); f(x); return code(() => W.fromRows(x)); };
assert.equal(cut(x => x.pop()), 'damaged');
assert.equal(cut(x => x[8][1] = x[8][1].replace(/.$/, c => c === 'A' ? 'B' : 'A')), 'damaged');
assert.equal(cut(x => x[3][1] = 'demo-2030'), 'damaged');
assert.equal(cut(x => x.shift()), 'foreign');

// 5.1 กับ A.5.1 ไม่ชนกัน และ N/A มาจากการเลือก "ไม่ใช้"
const d = W.create('demo-2030'), demo = R.get('demo-2030');
d.items = { 'demo-2030:5.1': { result: 'conform' }, 'demo-2030:A.5.1': { use: 'no', result: 'major' } };
assert.deepEqual(W.check(W.pack(d, 't', NOW), R).items, d.items);
assert.equal(W.status(demo.items.get('demo-2030:A.5.1'), d.items['demo-2030:A.5.1']), 'na');

// เรื่องที่ควรแก้
const fix = (s, m = std) => W.review(s, m).filter(i => i.kind === 'fix').map(i => i.text);
const has = (s, part, m) => fix(s, m).some(t => t.includes(part));
assert.deepEqual(fix(st), []);
assert(has(d, 'A.5.1: เลือกไม่ใช้ แต่ยังไม่มีเหตุผล', demo));
d.controls.push({ id: 'C-01', refs: ['demo-2030:A.5.1'] }); assert(has(d, 'ยังมี control ผูกอยู่', demo));
const s2 = copy(st); s2.controls[0].refs = []; assert(has(s2, 'A.5.1: เลือกใช้ แต่ยังไม่มี control รองรับ'));
s2.items['iso27001-2022:A.5.1'].impl = 'none'; assert(has(s2, 'A.5.1: ยังไม่ได้ทำ แต่ผลเป็นสอดคล้อง'));
s2.items['iso27001-2022:A.5.2'] = { use: 'yes' }; assert(W.review(s2, std).some(i => i.text.includes('เลือกใช้แต่ยังไม่มีเหตุผล 1 ข้อ (เริ่มที่ A.5.2)')));
s2.items['iso27001-2022:4.2'] = { result: 'skip' }; assert(has(s2, '4.2: ไม่อยู่ในรอบนี้ แต่ยังไม่มีเหตุผล'));
s2.findings[0].level = 'major'; assert(has(s2, '4.1: มี finding ระดับ Major NC')); assert(has(s2, '4.1: ผลเป็น Minor NC แต่ยังไม่มี finding'));
assert(W.review(s2, std).some(i => i.text.includes('C-01: ไม่ผูกกับข้อใด และยังไม่ได้ให้ผล')));
// ไม่ตรวจข้าม: จำนวนข้อที่ยังไม่มีคำตอบต้องรวมกันครบทุกข้อ
const left = W.review(W.create(std.id), std).map(i => /ยังไม่มีคำตอบ (\d+)/.exec(i.text)).filter(Boolean).reduce((n, m) => n + +m[1], 0);
assert.equal(left, 123);
assert.equal(W.nextNo(st.findings), 'F-02'); assert.equal(W.nextNo([]), 'F-01'); assert.equal(W.nextControl(st.controls), 'C-03');

// sheet สรุป: คอลัมน์ Checklist, Annex A, control ที่ไม่ผูก
const book = Book.layout(st, std, good), sum = book.find(s => s.name === 'สรุป').rows, tot = sum.find(r => r[0] && r[0].v === 'รวม');
assert.deepEqual(tot.slice(1).map(c => c.v), [30, 93, 1]);
assert.deepEqual(sum[3].slice(1).map(c => c.v), [29, 92, 0]);
// เทียบกับแถวที่สร้างเอง (จำลองการอ่านกลับ)
const X = require('../js/xlsx.js'), asRead = b => new Map(b.map(s => [s.name, s.rows.map(r => r.map(c => c && c.v !== undefined && c.v !== '' ? X.clean(c.v) : null))]));
assert.deepEqual(Book.diff(st, std, asRead(book)), []);
const ed = asRead(book); ed.get('Annex A')[4][2] = 'ไม่ใช้';
assert.deepEqual(Book.diff(st, std, ed).map(x => [x.where, x.app, x.excel]), [['Annex A A.5.1', 'ใช้', 'ไม่ใช้']]);
console.log('workfile: ผ่านทั้งหมด');
