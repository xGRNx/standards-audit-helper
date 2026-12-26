// รัน: node tests/questionpack.test.js — อ่านชุดคำถาม ปฏิเสธไฟล์ผิด และไม่มีเนื้อหาหลุดไปในไฟล์งาน
const assert = require('assert');
const R = require('../js/registry.js'), W = require('../js/workfile.js'), Q = require('../js/questionpack.js'), Book = require('../js/book.js');
require('../standards/iso27001-2022.js');
const std = R.get('iso27001-2022'), K = n => 'iso27001-2022:' + n;
const make = () => new Map(Q.template(std).map(s => [s.name, s.rows.map(r => r.map(c => c.v || null))]));
const err = (m, s = std) => { try { Q.parse(m, s); } catch (e) { return e.message; } return 'ok'; };

const m = make(), rows = m.get('ชุดคำถาม');
assert.equal(rows.length, 6 + 123);
assert(err(m).includes('ยังไม่มีคำถามที่ใช้ได้'));                         // แม่แบบเปล่า
rows[2][1] = 'ชุดลับ'; rows[3][1] = '1.0';
const at = no => rows.findIndex(r => r[0] === no);
rows[at('A.6.3')][1] = 'คำถามลับหนึ่ง'; rows[at('A.6.3')][3] = 'จุดพลาดลับ';
rows.push(['A.6.3', 'คำถามลับสอง', null, null], ['A.6.99', 'x', null, null], [null, 'y', null, null], [6.2, 'เลขเป็นตัวเลข', null, null]);
const p = Q.parse(m, std);
assert.equal(p.name, 'ชุดลับ'); assert.equal(p.rev, '1.0'); assert.equal(p.count, 2);
assert.equal(p.items.get(K('A.6.3')).ask, 'คำถามลับหนึ่ง\nคำถามลับสอง');
assert.equal(p.items.get(K('6.2')).ask, 'เลขเป็นตัวเลข');
assert.deepEqual(p.problems, ['แถว 131: ไม่รู้จักเลขข้อ "A.6.99"', 'แถว 132: มีข้อความแต่ไม่มีเลขข้อ']);

const other = new Map(m); other.set('_pack', m.get('_pack').map(r => r[0] === 'standard' ? ['standard', 'iso9001-2015'] : r));
assert(err(other).includes('iso9001-2015'));
const none = new Map(m); none.delete('_pack'); assert(err(none).includes('ไม่ใช่ชุดคำถาม'));
const st = W.create(std.id), book = Book.layout(st, std, W.pack(st, 't', '2026-12-26T00:00:00.000Z'));
assert(err(new Map(book.map(s => [s.name, s.rows.map(r => r.map(c => c.v))]))).includes('เป็นไฟล์งาน'));
assert.throws(() => Book.extract(m), /เป็นชุดคำถาม/);

// ถ้ามีใครเผลอเอาชุดคำถามไปใส่ใน state ไฟล์งานต้องไม่พาไปด้วย และตัวตรวจต้องไม่รับช่องที่ไม่รู้จัก
st.pack = p; const out = JSON.stringify(W.pack(st, 't', '2026-12-26T00:00:00.000Z'));
assert(!/ลับ/.test(out)); assert.deepEqual(Object.keys(JSON.parse(out)).sort(), ['app', 'appVersion', 'controls', 'engagement', 'findings', 'info', 'items', 'savedAt', 'schema', 'standard']);
const bad = W.create(std.id); bad.items[K('A.6.3')] = { ask: 'ลับ' };
assert.throws(() => W.check(W.pack(bad, 't', ''), R), /ไม่รู้จักช่อง ask/);
console.log('questionpack: ผ่านทั้งหมด');
