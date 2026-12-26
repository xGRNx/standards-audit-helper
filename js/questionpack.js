/*
 * questionpack.js — ชุดคำถามของผู้ใช้ (Excel) เปิดมาดูประกอบเท่านั้น
 *
 * ชุดคำถามไม่ใช่ส่วนหนึ่งของไฟล์งาน: ไม่มีฟังก์ชันใดในไฟล์นี้รับหรือคืน state ของงาน
 * และ WorkFile.pack() ไม่รู้จักชุดคำถาม จึงไม่มีเนื้อหาหรือชื่อชุดติดไปในไฟล์ที่บันทึก
 */
'use strict';

const QuestionPack = (() => {
  const W = typeof module !== 'undefined' ? require('./workfile.js') : WorkFile;
  const MARK = 'QUESTIONPACK', SCHEMA = 'v1', SHEET = 'ชุดคำถาม', DATA = '_pack', MAXROWS = 5000;
  const COLS = [['no', 'เลขข้อ', 17], ['ask', 'คำถามเชิงลึก', 56], ['look', 'หลักฐานที่ควรขอ', 46], ['trap', 'จุดที่มักพลาด', 46]];
  const TEXT = COLS.slice(1).map(c => c[0]);
  const NAME = 'ชื่อชุดคำถาม', REV = 'รุ่น';
  const norm = v => String(v ?? '').replace(/\r\n?/g, '\n').trim();
  const fail = msg => { throw new W.FileError('pack', msg); };

  /** แม่แบบเปล่า มีเลขข้อครบทุกข้อของมาตรฐานนั้น */
  function template(std) {
    const items = [...std.items.values()];
    return [{ name: SHEET, cols: COLS.map(c => c[2]), freeze: 6, heights: { 1: 24, 2: 44, 6: 22 }, merges: ['A1:D1', 'A2:D2', 'B3:D3', 'B4:D4'], filter: `A6:D${6 + items.length}`,
      rows: [[{ v: 'ชุดคำถาม · ' + std.label, s: 'title' }],
        [{ v: 'เขียนด้วยถ้อยคำของตัวเอง ห้ามคัดข้อความจากมาตรฐาน หนึ่งข้อใส่ได้หลายบรรทัดหรือหลายแถว (ใช้เลขข้อซ้ำได้) ข้อที่ไม่มีคำถามปล่อยว่างไว้ ไฟล์นี้ไม่ได้เข้ารหัส ใครได้ไฟล์ไปก็อ่านได้', s: 'warn' }],
        [{ v: NAME, s: 'label' }, ...TEXT.map(() => ({ v: '', s: 'cell' }))], [{ v: REV, s: 'label' }, ...TEXT.map(() => ({ v: '', s: 'cell' }))], [], COLS.map(c => ({ v: c[1], s: 'head' })),
        ...items.map(i => [{ v: i.no, s: 'key' }, ...TEXT.map(() => ({ v: '', s: 'cell' }))])] },
    { name: DATA, hidden: true, cols: [16, 60], rows: [[MARK, 'ห้ามแก้หรือลบ sheet นี้ แอปใช้ดูว่าชุดคำถามเป็นของมาตรฐานใด'], ['app', W.APP_ID], ['schema', SCHEMA], ['standard', std.id]].map(r => r.map(v => ({ v }))) }];
  }

  /** อ่านชุดคำถาม คืน { name, rev, items: Map key → {ask, look, trap}, count, problems[] } */
  function parse(sheets, std) {
    const all = [...sheets.values()], id = all.find(r => r[0] && r[0][0] === MARK);
    if (!id) fail(all.some(r => r[0] && r[0][0] === W.MARK) ? 'ไฟล์นี้เป็นไฟล์งาน ไม่ใช่ชุดคำถาม ให้ใช้ปุ่ม "เปิดไฟล์งาน"' : 'ไฟล์นี้ไม่ใช่ชุดคำถามของแอปนี้ ให้เริ่มจากแม่แบบที่แอปสร้างให้');
    const m = new Map(id.map(r => [norm(r[0]), norm(r[1])]));
    if (m.get('app') !== W.APP_ID) fail('ไฟล์นี้ไม่ใช่ชุดคำถามของแอปนี้');
    if (m.get('schema') !== SCHEMA) fail('ชุดคำถามนี้สร้างจากแอปคนละรุ่น กรุณาใช้แอปรุ่นล่าสุด');
    if (m.get('standard') !== std.id) fail(`ชุดคำถามนี้เป็นของ "${(m.get('standard') || 'ไม่ระบุ').slice(0, 60)}" แต่งานที่เปิดอยู่เป็น ${std.label}`);
    const rows = sheets.get(SHEET), h = rows ? rows.findIndex(r => norm(r[0]) === COLS[0][1]) : -1;
    if (h < 0) fail(`ไม่พบ sheet "${SHEET}" หรือหัวตาราง "${COLS[0][1]}"`);
    const at = Object.fromEntries(COLS.map(([k, l]) => [k, rows[h].findIndex(x => norm(x) === l)]));
    const lost = COLS.filter(([k]) => at[k] < 0).map(c => c[1]);
    if (lost.length) fail('ไม่พบคอลัมน์ ' + lost.join(', '));
    if (rows.length > MAXROWS) fail(`ชุดคำถามมีเกิน ${MAXROWS} แถว`);
    const head = l => { const r = rows.slice(0, h).find(x => norm(x[0]) === l); return r ? norm(r[1]) : ''; };
    const items = new Map(), problems = [];
    rows.slice(h + 1).forEach((r, i) => {
      const no = norm(r[at.no]), o = Object.fromEntries(TEXT.map(k => [k, norm(r[at[k]])]));
      if (!TEXT.some(k => o[k])) return;
      const row = h + 2 + i, key = std.id + ':' + no;
      if (!no) { problems.push(`แถว ${row}: มีข้อความแต่ไม่มีเลขข้อ`); return; }
      if (!std.items.has(key)) { problems.push(`แถว ${row}: ไม่รู้จักเลขข้อ "${no.slice(0, 30)}"`); return; }
      const old = items.get(key);
      items.set(key, old ? Object.fromEntries(TEXT.map(k => [k, [old[k], o[k]].filter(Boolean).join('\n')])) : o);
    });
    if (!items.size) fail('ชุดคำถามนี้ยังไม่มีคำถามที่ใช้ได้' + (problems.length ? ` (${problems[0]})` : ''));
    return { name: head(NAME) || 'ไม่มีชื่อ', rev: head(REV), items, count: items.size, problems };
  }
  return { template, parse };
})();

if (typeof module !== 'undefined') module.exports = QuestionPack;
