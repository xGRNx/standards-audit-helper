/*
 * book.js — จัดหน้า Excel จากไฟล์งาน และเทียบช่องที่คนเห็นกับข้อมูลที่ฝังไว้
 *   แอปอ่านงานจาก sheet ที่ซ่อนเสมอ ส่วน diff() ใช้บอกผู้ใช้ว่ามีใครแก้ในช่อง Excel โดยตรงหรือไม่
 */
'use strict';

const Book = (() => {
  const W = typeof module !== 'undefined' ? require('./workfile.js') : WorkFile;
  const X = typeof module !== 'undefined' ? require('./xlsx.js') : Xlsx;
  const NAMES = { info: 'ข้อมูลงานตรวจ', ctrl: 'Controls', find: 'Findings', sum: 'สรุป', data: '_workfile' };
  const INFO = [['org', 'องค์กร'], ['title', 'ชื่องานตรวจ'], ['scope', 'ขอบเขต'], ['from', 'วันที่เริ่มตรวจ', 'd'], ['to', 'วันที่ตรวจเสร็จ', 'd'], ['lead', 'Lead auditor'], ['team', 'ทีมผู้ตรวจ']];
  // [ช่อง, หัวคอลัมน์, กว้าง, หัวคอลัมน์ในรุ่นก่อน]
  const AUDIT = [['auditor', 'ผู้ตรวจ', 16], ['date', 'วันที่ตรวจ', 15], ['result', 'ผล', 15], ['skipReason', 'เหตุผลที่ไม่อยู่ในรอบนี้', 24], ['evidence', 'หลักฐาน', 38], ['note', 'Note', 28]];
  const ORG = ['orgText', 'เกณฑ์ขององค์กร', 34, 'ข้อความขององค์กร'];
  const CHECK = [['no', 'เลขข้อ', 11], ['ask', 'คำอธิบาย (ผู้ทำแอปเขียนเอง)', 42], ORG, ...AUDIT];
  const ANNEX = [['no', 'เลขข้อ', 11], ['ask', 'คำอธิบาย (ผู้ทำแอปเขียนเอง)', 42], ['use', 'ใช้ / ไม่ใช้', 15], ['useReason', 'เหตุผลที่ใช้หรือไม่ใช้', 28], ['impl', 'การนำไปใช้', 17], ['controls', 'Control ขององค์กร', 36], ORG, ...AUDIT];
  const CTRL = [['id', 'รหัส', 8], ['name', 'Control ขององค์กร', 40], ['doc', 'เอกสารอ้างอิง', 24], ['owner', 'เจ้าของ', 18], ['refs', 'ข้อที่ผูก', 24], ...AUDIT];
  const FIND = [['no', 'รหัส', 8], ['item', 'เลขข้อ / control', 18, 'เลขข้อ'], ['level', 'ระดับ', 13], ['what', 'สิ่งที่พบ', 46], ['evidence', 'หลักฐาน', 38], ['loc', 'ตำแหน่งในเอกสาร', 28], ['unit', 'หน่วยงาน', 18]];
  const WARN = 'ไฟล์นี้เปิดกลับในแอปได้ เพราะมีข้อมูลงานทั้งหมดอยู่ใน sheet ที่ซ่อนไว้ (_workfile) ถ้าต้องการแก้ ให้แก้ในแอป ค่าที่แก้ใน Excel จะไม่ถูกนำเข้า และให้พิจารณาก่อนส่งไฟล์นี้ให้คนนอกองค์กร';
  const LINKED = 'ดูผลตามข้อที่ผูก';

  const label = s => s ? W.STATUS[s] : W.UNCHECKED;
  const keysOf = (s, std) => s.groups.flatMap(g => g.items.map(i => std.items.get(std.id + ':' + i.no)));
  const sectionRows = (s, st, std) => keysOf(s, std).map(it => {
    const v = st.items[it.key] || {};
    return { ...v, no: it.no, ask: it.ask, use: { yes: 'ใช้', no: 'ไม่ใช้' }[v.use] || '', impl: v.use === 'no' ? '' : W.IMPL[v.impl] || '', result: label(W.status(it, v)),
      controls: s.applicability ? W.controlsOf(st, it.key).map(c => `${c.id} ${c.name || ''}`.trim()).join('\n') : '' };
  });
  const ctrlRows = (st, std) => st.controls.map(c => c.refs.length
    ? { id: c.id, name: c.name, doc: c.doc, owner: c.owner, refs: c.refs.map(k => std.items.get(k).no).join(', '), result: LINKED }
    : { ...c, refs: '', result: label(c.result) });
  const findRows = (st, std) => st.findings.map(f => ({ ...f, item: W.targetName(std, f.item), level: f.level ? W.RESULTS[f.level] : '' }));

  /** ตารางทั้งหมดในไฟล์: [ชื่อ sheet, หัวข้อ, คอลัมน์, แถว, คอลัมน์ที่ใส่สี, มีตั้งแต่โครงสร้างเวอร์ชัน] */
  function tables(st, std) {
    return [...std.sections.map(s => [s.sheet, s.label, s.applicability ? ANNEX : CHECK, sectionRows(s, st, std), 'result', s.applicability ? 2 : 1]),
      ...(std.sections.some(s => s.applicability) ? [[NAMES.ctrl, 'Control ขององค์กร', CTRL, ctrlRows(st, std), 'result', 2]] : []),
      [NAMES.find, 'Findings', FIND, findRows(st, std), 'level', 1]];
  }
  function table(name, title, cols, rows, colorKey) {
    const last = X.col(cols.length - 1), end = Math.max(5, 4 + rows.length);
    const ci = X.col(cols.findIndex(c => c[0] === colorKey));
    return { name, cols: cols.map(c => c[2]), freeze: 4, filter: `A4:${last}${end}`, merges: [`A1:${last}1`, `A2:${last}2`], heights: { 1: 24, 2: 30, 4: 22 },
      color: { ref: `${ci}5:${ci}${end}`, map: W.RESULTS },
      rows: [[{ v: title, s: 'title' }], [{ v: WARN, s: 'warn' }], [], cols.map(c => ({ v: c[1], s: 'head' })),
        ...rows.map(r => cols.map(([k], i) => k === 'date' ? { v: r[k], t: 'd', s: 'date' } : { v: r[k], s: i === 0 ? 'key' : 'cell' }))] };
  }

  function layout(st, std, packed) {
    const info = { name: NAMES.info, cols: [22, 86], portrait: true, merges: ['A1:B1', 'A2:B2'], heights: { 1: 24, 2: 42 },
      rows: [[{ v: 'Internal audit', s: 'title' }], [{ v: WARN, s: 'warn' }], [], [{ v: 'มาตรฐาน', s: 'label' }, { v: std.label, s: 'cell' }],
        ...INFO.map(([k, l, t]) => [{ v: l, s: 'label' }, t ? { v: st.info[k], t, s: 'date' } : { v: st.info[k], s: 'cell' }]),
        [{ v: 'บันทึกเมื่อ', s: 'label' }, { v: localTime(packed.savedAt), s: 'cell' }], [{ v: 'สร้างด้วย', s: 'label' }, { v: 'Standards Audit Helper v' + packed.appVersion + ' · xGRNx', s: 'cell' }], [],
        [{ v: 'เครื่องมือนี้ไม่เกี่ยวข้องและไม่ได้รับการรับรองจาก International Organization for Standardization (ISO)', s: 'def' }]] };
    const ts = tables(st, std);
    const data = { name: NAMES.data, hidden: true, cols: [16, 80], rows: W.toRows(packed).map(r => r.map(v => ({ v }))) };
    return [info, ...ts.map(t => table(t[0], `${t[1]} · ${std.label}`, t[2], t[3], t[4])), summary(ts, std), data];
  }

  /** สรุปเป็นสูตรนับจากแต่ละ sheet พร้อมผลที่คำนวณไว้แล้ว */
  function summary(ts, std) {
    const main = ts.filter(t => t[4] === 'result'), find = ts.find(t => t[0] === NAMES.find);
    const res = [W.UNCHECKED, ...Object.values(W.RESULTS), ...(std.sections.some(s => s.applicability) ? [W.STATUS.na] : [])];
    const range = t => { const c = X.col(t[2].findIndex(x => x[0] === t[4])); return `'${t[0]}'!$${c}$5:$${c}$${Math.max(5, 4 + t[3].length)}`; };
    const cnt = (t, x) => t[3].filter(r => r[t[4]] === x).length;
    const f = (formula, v, s = 'num') => ({ t: 'f', f: formula, v, s });
    const tot = 4 + res.length;
    return { name: NAMES.sum, cols: [30, ...main.map(() => 18)], portrait: true, heights: { 1: 24, 3: 34 },
      rows: [[{ v: 'สรุป · ' + std.label, s: 'title' }], [], [{ v: 'ผลประเมิน', s: 'head' }, ...main.map(t => ({ v: t[0] === NAMES.ctrl ? 'Control ที่ไม่ผูกข้อใด' : t[1], s: 'head' }))],
        ...res.map((x, i) => [{ v: x, s: 'cell' }, ...main.map(t => f(`COUNTIF(${range(t)},$A${4 + i})`, cnt(t, x)))]),
        [{ v: 'รวม', s: 'key' }, ...main.map((t, j) => { const c = X.col(j + 1); return f(`SUM(${c}4:${c}${tot - 1})`, res.reduce((n, x) => n + cnt(t, x), 0)); })],
        [{ v: 'มีคำตอบแล้ว', s: 'key' }, ...main.map((t, j) => { const c = X.col(j + 1), n = res.reduce((a, x) => a + cnt(t, x), 0); return f(`IF(${c}${tot}=0,0,1-${c}4/${c}${tot})`, n ? 1 - cnt(t, W.UNCHECKED) / n : 0, 'pct'); })], [],
        [{ v: 'Findings', s: 'head' }, { v: 'จำนวน', s: 'head' }],
        ...W.LEVELS.map((x, i) => [{ v: W.RESULTS[x], s: 'cell' }, f(`COUNTIF(${range(find)},$A${tot + 4 + i})`, cnt(find, W.RESULTS[x]))])] };
  }
  function localTime(iso) {
    const d = new Date(iso), p = x => String(x).padStart(2, '0');
    return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())} ${p(d.getHours())}:${p(d.getMinutes())}`;
  }

  const norm = v => String(v ?? '').replace(/\r\n?/g, '\n').trim();
  const asDate = v => typeof v === 'number' ? X.toISO(v) : norm(v);

  /** ขอข้อมูลงานจาก Excel ที่อ่านแล้ว */
  function extract(sheets) {
    for (const rows of sheets.values()) {
      const mark = rows[0] && rows[0][0];
      if (mark === W.MARK) return W.fromRows(rows);
      if (mark === 'QUESTIONPACK') throw new W.FileError('foreign', 'ไฟล์นี้เป็นชุดคำถาม ไม่ใช่ไฟล์งาน ให้เปิดงานก่อน แล้วกด "โหลดชุดคำถาม"');
    }
    throw new W.FileError('foreign', 'Excel ไฟล์นี้ไม่มีข้อมูลงานฝังอยู่ จึงเปิดในแอปไม่ได้ อาจเป็นไฟล์จากที่อื่น หรือ sheet ที่ซ่อนไว้ (_workfile) ถูกลบ');
  }

  /**
   * เทียบช่องที่คนเห็นกับข้อมูลที่ฝังไว้ จับคู่ด้วยเลขข้อหรือรหัส ไม่ใช่ลำดับแถว จึงเรียงหรือกรองใน Excel ได้
   * schema = เวอร์ชันโครงสร้างของไฟล์ ไฟล์รุ่นเก่าไม่มีบาง sheet และบางคอลัมน์ จึงไม่นับเป็นความต่าง
   */
  function diff(st, std, sheets, schema = W.SCHEMA) {
    const out = [], add = (where, colName, app, excel) => out.push({ where, col: colName, app, excel });
    const info = sheets.get(NAMES.info);
    if (!info) add(NAMES.info, '', 'มี sheet นี้', 'ไม่พบ sheet');
    else for (const [k, l, t] of INFO) {
      const row = info.find(r => norm(r[0]) === l), got = row ? (t ? asDate(row[1]) : norm(row[1])) : null, want = norm(X.clean(st.info[k]));
      if (got !== want) add(NAMES.info, l, want, got === null ? 'ไม่พบแถว' : got);
    }
    for (const [name, , cols, rows, , since] of tables(st, std)) {
      if (since > schema) continue;
      const sh = sheets.get(name), h = sh ? sh.findIndex(r => norm(r[0]) === cols[0][1]) : -1;
      if (h < 0) { add(name, '', 'มีตารางนี้', 'ไม่พบ sheet หรือหัวตาราง'); continue; }
      const find = l => sh[h].findIndex(x => norm(x) === l);
      const at = Object.fromEntries(cols.map(([k, l, , old]) => { const i = find(l); return [k, i < 0 && old ? find(old) : i]; }));
      const seen = new Map(), extra = [], id = cols[0][0];
      for (const r of sh.slice(h + 1)) {
        const key = norm(r[0]);
        if (key && !seen.has(key)) seen.set(key, r); else if (r.some(v => norm(v))) extra.push(r);
      }
      for (const r of rows) {
        const got = seen.get(r[id]); seen.delete(r[id]);
        if (!got) { add(`${name} ${r[id]}`, '', 'มีแถวนี้', 'ไม่พบแถว'); continue; }
        for (const [k, l] of cols.slice(1)) {
          if (k === 'ask') continue;                                   // คำอธิบายของแอป เปลี่ยนได้ตามรุ่น
          if (at[k] < 0 && schema < W.SCHEMA) continue;
          const g = at[k] < 0 ? null : k === 'date' ? asDate(got[at[k]]) : norm(got[at[k]]), w = norm(X.clean(r[k]));
          if (g !== w) add(`${name} ${r[id]}`, l, w, g === null ? 'ไม่พบคอลัมน์' : g);
        }
      }
      for (const [k] of seen) add(`${name} ${k.slice(0, 40)}`, '', 'ไม่มีแถวนี้', 'มีแถวเพิ่มใน Excel');
      for (const r of extra) add(name, '', 'ไม่มีแถวนี้', 'มีแถวเพิ่มที่ซ้ำหรือไม่มีรหัส: ' + r.map(norm).filter(Boolean).join(' · ').slice(0, 80));
    }
    return out;
  }
  return { layout, extract, diff, NAMES };
})();

if (typeof module !== 'undefined') module.exports = Book;
