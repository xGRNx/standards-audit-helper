/*
 * workfile.js — โครงสร้างไฟล์งาน บัตรประจำตัวของไฟล์ และการตรวจก่อนเปิด
 *
 * กฎหลัก: แอปไม่เดา ถ้าระบุไม่ได้แน่ชัดว่าไฟล์เป็นของแอปนี้และเป็นมาตรฐานใด จะไม่เปิด
 *
 * APP_ID เป็นรหัสถาวร ไม่ผูกกับชื่อ repo หรือชื่อแอป ห้ามเปลี่ยน ไม่เช่นนั้นไฟล์เก่าจะเปิดไม่ได้
 */
'use strict';

const WorkFile = (() => {
  const APP_ID = 'xgrnx-p05-internal-audit', SCHEMA = 3, MARK = 'WORKFILE';
  const INFO = ['org', 'title', 'scope', 'from', 'to', 'lead', 'team'];
  const AUDIT = ['result', 'skipReason', 'auditor', 'date', 'evidence', 'note'];
  const ITEM = ['orgText', 'use', 'useReason', 'impl', ...AUDIT];
  const CONTROL = ['id', 'name', 'doc', 'owner', ...AUDIT];
  const FINDING = ['no', 'item', 'level', 'what', 'evidence', 'loc', 'unit'];
  const RESULTS = { conform: 'สอดคล้อง', ofi: 'OFI', minor: 'Minor NC', major: 'Major NC', skip: 'ไม่อยู่ในรอบนี้' };
  const IMPL = { done: 'นำไปใช้แล้ว', partial: 'บางส่วน', none: 'ยังไม่ได้ทำ' };
  const STATUS = { ...RESULTS, na: 'ไม่ใช้ (N/A)' };   // na มาจากการเลือก "ไม่ใช้" ไม่ใช่ผลที่กดเลือกเอง
  const LEVELS = ['ofi', 'minor', 'major'];
  const UNCHECKED = 'ยังไม่ตรวจ';
  const CHUNK = 30000;                       // Excel เก็บได้ไม่เกิน 32,767 ตัวอักษรต่อช่อง

  class FileError extends Error { constructor(code, msg) { super(msg); this.code = code; } }
  const fail = (code, msg) => { throw new FileError(code, msg); };
  const damaged = why => fail('damaged', 'ไฟล์นี้เสียหายหรือข้อมูลไม่ครบ จึงไม่เปิด (' + why + ')');
  const isObj = o => !!o && typeof o === 'object' && !Array.isArray(o);
  const own = (o, k) => Object.prototype.hasOwnProperty.call(o, k);

  function newId() {
    return [...crypto.getRandomValues(new Uint8Array(16))].map(b => b.toString(16).padStart(2, '0')).join('');
  }
  function create(standardId) {
    return { standard: standardId, engagement: newId(), info: {}, items: {}, controls: [], findings: [] };
  }

  /** ข้อมูลที่จะบันทึก = บัตรประจำตัว + เนื้องาน */
  function pack(state, appVersion, now) {
    return { app: APP_ID, schema: SCHEMA, standard: state.standard, engagement: state.engagement,
      savedAt: now, appVersion, info: state.info, items: state.items, controls: state.controls, findings: state.findings };
  }

  function pickStrings(src, keys, where) {
    if (!isObj(src)) damaged(where);
    const o = {};
    for (const [k, v] of Object.entries(src)) {
      if (!keys.includes(k)) damaged(`${where}: ไม่รู้จักช่อง ${k}`);
      if (typeof v !== 'string') damaged(`${where}: ช่อง ${k}`);
      if (v !== '') o[k] = v;
    }
    return o;
  }
  const okDate = d => !d || (/^\d{4}-\d{2}-\d{2}$/.test(d) && !isNaN(Date.parse(d)));

  /** ตรวจบัตรประจำตัวก่อน แล้วจึงตรวจเนื้องาน คืน state ใหม่ที่มีเฉพาะข้อมูลที่รู้จัก */
  function check(raw, registry) {
    if (!isObj(raw) || raw.app !== APP_ID) fail('foreign', 'ไฟล์นี้ไม่ใช่ไฟล์งานของแอปนี้ เพราะไม่มีข้อมูลระบุตัวไฟล์');
    if (!Number.isInteger(raw.schema) || raw.schema < 1) damaged('เวอร์ชันโครงสร้าง');
    if (raw.schema > SCHEMA) fail('newer', 'ไฟล์นี้สร้างจากแอปรุ่นใหม่กว่า กรุณาเปิดด้วยแอปรุ่นล่าสุด');
    if (typeof raw.standard !== 'string' || !raw.standard) damaged('ไม่ระบุมาตรฐาน');
    const std = registry.get(raw.standard);
    if (!std) fail('unsupported', `ไฟล์นี้เป็นงานของมาตรฐาน "${raw.standard.slice(0, 60)}" ซึ่งแอปรุ่นนี้ยังไม่รองรับ`);
    if (!/^[0-9a-f]{32}$/.test(raw.engagement)) damaged('รหัสงานตรวจ');

    const state = { standard: std.id, engagement: raw.engagement, info: pickStrings(raw.info, INFO, 'ข้อมูลงานตรวจ'), items: {}, controls: [], findings: [] };
    if (!okDate(state.info.from) || !okDate(state.info.to)) damaged('วันที่ของงานตรวจ');
    if (!isObj(raw.items)) damaged('checklist');
    for (const [key, v] of Object.entries(raw.items)) {
      const it = std.items.get(key);
      if (!it) damaged(`เลขข้อ ${key.slice(0, 60)} ไม่อยู่ใน ${std.label}`);
      const o = pickStrings(v, ITEM, 'ข้อ ' + it.no);
      if (o.result && !own(RESULTS, o.result)) damaged(`ผลประเมินข้อ ${it.no}`);
      if ((o.use || o.useReason || o.impl) && !it.section.applicability) damaged(`การเลือกใช้ข้อ ${it.no}`);
      if (o.impl && !own(IMPL, o.impl)) damaged(`สถานะการนำไปใช้ข้อ ${it.no}`);
      if (o.use && !['yes', 'no'].includes(o.use)) damaged(`การเลือกใช้ข้อ ${it.no}`);
      if (!okDate(o.date)) damaged(`วันที่ข้อ ${it.no}`);
      if (Object.keys(o).length) state.items[key] = o;
    }
    // ไฟล์จาก beta.1 (โครงสร้างเวอร์ชัน 1) ยังไม่มี control
    const controls = raw.schema === 1 ? [] : raw.controls;
    if (!Array.isArray(controls)) damaged('ทะเบียน control');
    const ids = new Set();
    for (const c of controls) {
      if (!isObj(c)) damaged('control');
      const { refs, ...rest } = c, o = pickStrings(rest, CONTROL, 'control');
      if (!/^C-\d{2,}$/.test(o.id || '') || ids.has(o.id)) damaged('รหัส control');
      ids.add(o.id);
      if (!Array.isArray(refs) || new Set(refs).size !== refs.length || !refs.every(k => std.items.has(k) && std.items.get(k).section.applicability)) damaged(`เลขข้อที่ผูกกับ ${o.id}`);
      if (o.result && !own(RESULTS, o.result)) damaged(`ผลประเมินของ ${o.id}`);
      if (!okDate(o.date)) damaged(`วันที่ของ ${o.id}`);
      state.controls.push({ ...o, refs: [...refs] });
    }
    if (!Array.isArray(raw.findings)) damaged('findings');
    const seen = new Set();
    for (const f of raw.findings) {
      const o = pickStrings(f, FINDING, 'finding');
      if (!/^F-\d{2,}$/.test(o.no || '') || seen.has(o.no)) damaged('รหัส finding');
      seen.add(o.no);
      if (o.item && !std.items.has(o.item) && !ids.has(o.item)) damaged(`เลขข้อของ ${o.no}`);
      if (o.level && !LEVELS.includes(o.level)) damaged(`ระดับของ ${o.no}`);
      state.findings.push(o);
    }
    return state;
  }

  // ---------- ฝังลง sheet ----------
  function crc32(bytes) {
    let c = ~0;
    for (const b of bytes) { c ^= b; for (let k = 0; k < 8; k++) c = (c >>> 1) ^ (0xEDB88320 & -(c & 1)); }
    return ((~c) >>> 0).toString(16).padStart(8, '0');
  }
  /** คืนรายการ [ชื่อ, ค่า] ทีละแถว เนื้องานเป็น base64 เพื่อไม่ให้โปรแกรมตารางแปลงตัวอักษรหรือขึ้นบรรทัด */
  function toRows(packed) {
    const bytes = new TextEncoder().encode(JSON.stringify(packed));
    let bin = '';
    for (let i = 0; i < bytes.length; i += 8192) bin += String.fromCharCode(...bytes.subarray(i, i + 8192));
    const b64 = btoa(bin), parts = [];
    for (let i = 0; i < b64.length; i += CHUNK) parts.push(b64.slice(i, i + CHUNK));
    return [[MARK, 'ห้ามแก้หรือลบ sheet นี้ แอปใช้เปิดงานกลับมาทำต่อ'], ['app', packed.app], ['schema', 'v' + packed.schema],
      ['standard', packed.standard], ['engagement', 'id-' + packed.engagement], ['savedAt', packed.savedAt],
      ['crc32', 'crc-' + crc32(bytes)], ['parts', 'n-' + parts.length], ...parts.map((p, i) => ['data-' + (i + 1), 'd:' + p])];
  }
  function fromRows(rows) {
    const m = new Map(rows.filter(r => r[0] !== null && r[0] !== undefined).map(([k, v]) => [String(k), String(v ?? '')]));
    if (!m.has(MARK) || m.get('app') !== APP_ID) fail('foreign', 'Excel ไฟล์นี้ไม่ใช่ไฟล์งานของแอปนี้ เพราะไม่มีข้อมูลงานฝังอยู่');
    const n = Number((m.get('parts') || '').replace('n-', ''));
    if (!Number.isInteger(n) || n < 1) damaged('จำนวนส่วนของข้อมูล');
    let b64 = '';
    for (let i = 1; i <= n; i++) {
      const p = m.get('data-' + i);
      if (!p || !p.startsWith('d:')) damaged(`ข้อมูลส่วนที่ ${i} จาก ${n}`);
      b64 += p.slice(2);
    }
    let bytes, raw;
    try { bytes = Uint8Array.from(atob(b64), c => c.charCodeAt(0)); } catch { damaged('ถอดรหัสข้อมูลไม่ได้'); }
    if ('crc-' + crc32(bytes) !== m.get('crc32')) damaged('ค่าตรวจสอบไม่ตรง');
    try { raw = JSON.parse(new TextDecoder().decode(bytes)); } catch { damaged('อ่านข้อมูลไม่ได้'); }
    // บัตรที่คนมองเห็นต้องตรงกับบัตรในเนื้อข้อมูล
    if (raw.standard !== m.get('standard') || 'id-' + raw.engagement !== m.get('engagement') || 'v' + raw.schema !== m.get('schema')) damaged('ข้อมูลระบุตัวไฟล์ไม่ตรงกัน');
    return raw;
  }
  function parseJson(text) {
    let raw;
    try { raw = JSON.parse(text); } catch { fail('foreign', 'อ่านไฟล์ JSON นี้ไม่ได้ ไฟล์อาจไม่ครบหรือไม่ใช่ไฟล์งานของแอปนี้'); }
    return raw;
  }

  function next(prefix, list, key) {
    const max = list.reduce((m, x) => Math.max(m, Number(x[key].slice(prefix.length))), 0);
    return prefix + String(max + 1).padStart(2, '0');
  }
  const nextNo = findings => next('F-', findings, 'no');
  const nextControl = controls => next('C-', controls, 'id');

  /** สถานะที่ใช้นับและแสดง: '' = ยังไม่มีคำตอบ */
  const status = (it, v) => it.section.applicability && v && v.use === 'no' ? 'na' : (v && v.result) || '';
  const controlsOf = (state, key) => state.controls.filter(c => c.refs.includes(key));
  /** ชื่อสั้นของสิ่งที่ finding อ้างถึง: เลขข้อ หรือรหัส control */
  const targetName = (std, id) => std.items.has(id) ? std.items.get(id).no : id || '';

  /** เรื่องที่ควรดูก่อนปิดงาน: คืน [{ kind, text, tab?, item?, control?, finding? }] */
  function review(state, std) {
    const out = [], add = (kind, text, at = {}) => out.push({ kind, text, ...at });
    for (const [k, label] of [['org', 'ชื่อองค์กร'], ['scope', 'ขอบเขต'], ['from', 'วันที่เริ่มตรวจ'], ['to', 'วันที่ตรวจเสร็จ'], ['lead', ' lead auditor']])
      if (!state.info[k]) add('todo', 'ยังไม่ได้กรอก' + label, { tab: 'info' });
    if (state.info.from && state.info.to && state.info.from > state.info.to) add('fix', 'วันที่เริ่มตรวจอยู่หลังวันที่ตรวจเสร็จ', { tab: 'info' });

    /** ตรวจผลหนึ่งรายการ ใช้ร่วมกันทั้งเลขข้อและ control ที่ไม่ผูกกับข้อใด */
    function audit(name, id, v, st, at) {
      const fs = state.findings.filter(f => f.item === id);
      if (st === 'na') { if (fs.length) add('fix', `${name}: เลือกไม่ใช้ แต่มี finding อยู่`, at); return; }
      if (st === 'skip') {
        if (!v.skipReason) add('fix', `${name}: ไม่อยู่ในรอบนี้ แต่ยังไม่มีเหตุผล`, at);
        if (fs.length) add('fix', `${name}: ไม่อยู่ในรอบนี้ แต่มี finding อยู่`, at);
        return;
      }
      if (st) {
        if (!v.auditor || !v.date) add('todo', `${name}: ยังไม่ระบุ${[!v.auditor && 'ผู้ตรวจ', !v.date && 'วันที่ตรวจ'].filter(Boolean).join('และ')}`, at);
        if (!v.evidence) add('todo', `${name}: ให้ผลแล้วแต่ยังไม่มีหลักฐาน`, at);
        if (LEVELS.includes(st) && !fs.some(f => f.level === st)) add('fix', `${name}: ผลเป็น ${RESULTS[st]} แต่ยังไม่มี finding ระดับนี้`, at);
        const top = Math.max(-1, ...fs.map(f => LEVELS.indexOf(f.level)));
        if (top > LEVELS.indexOf(st)) add('fix', `${name}: มี finding ระดับ ${RESULTS[LEVELS[top]]} แต่ผลเป็น ${RESULTS[st]}`, at);
      }
    }
    for (const s of std.sections) for (const g of s.groups) {
      const blank = [], noReason = [], noImpl = [];
      for (const x of g.items) {
        const it = std.items.get(std.id + ':' + x.no), v = state.items[it.key] || {}, st = status(it, v), at = { item: it.key }, name = 'ข้อ ' + it.no;
        if (!st) blank.push(it);
        if (s.applicability) {
          const n = controlsOf(state, it.key).length;
          if (v.use === 'no' && !v.useReason) add('fix', `${name}: เลือกไม่ใช้ แต่ยังไม่มีเหตุผล`, at);
          if (v.use === 'no' && n) add('fix', `${name}: เลือกไม่ใช้ แต่ยังมี control ผูกอยู่`, at);
          if (v.use === 'yes' && !n && !['minor', 'major'].includes(st)) add('fix', `${name}: เลือกใช้ แต่ยังไม่มี control รองรับ`, at);
          if (v.use === 'yes' && !v.useReason) noReason.push(it);
          if (v.use === 'yes' && !v.impl) noImpl.push(it);
          if (v.use === 'yes' && v.impl === 'none' && st === 'conform') add('fix', `${name}: ยังไม่ได้ทำ แต่ผลเป็นสอดคล้อง`, at);
          if (!v.use && (v.result || n)) add('todo', `${name}: ยังไม่เลือกว่าใช้หรือไม่ใช้`, at);
        }
        audit(name, it.key, v, st, at);
      }
      if (noReason.length) add('todo', `ข้อ ${g.code}: เลือกใช้แต่ยังไม่มีเหตุผล ${noReason.length} ข้อ (เริ่มที่ ${noReason[0].no})`, { item: noReason[0].key });
      if (noImpl.length) add('todo', `ข้อ ${g.code}: เลือกใช้แต่ยังไม่บอกว่านำไปใช้แล้วหรือยัง ${noImpl.length} ข้อ (เริ่มที่ ${noImpl[0].no})`, { item: noImpl[0].key });
      if (blank.length) add('todo', `ข้อ ${g.code}: ยังไม่มีคำตอบ ${blank.length} จาก ${g.items.length} ข้อ (เริ่มที่ ${blank[0].no})`, { item: blank[0].key });
    }
    for (const c of state.controls) {
      const at = { control: c.id };
      if (!c.name) add('todo', `${c.id}: ยังไม่มีชื่อ control`, at);
      if (c.refs.length) continue;                 // ผูกแล้ว ให้ผลที่เลขข้อ
      if (!c.result) add('todo', `${c.id}: ไม่ผูกกับข้อใด และยังไม่ได้ให้ผล`, at);
      audit(c.id, c.id, c, c.result || '', at);
    }
    for (const f of state.findings) {
      const miss = [['item', 'เลขข้อ'], ['level', 'ระดับ'], ['what', 'สิ่งที่พบ'], ['evidence', 'หลักฐาน'], ['loc', 'ตำแหน่งในเอกสาร']].filter(([k]) => !f[k]).map(x => x[1]);
      if (miss.length) add('todo', `${f.no}: ยังไม่ระบุ${miss.join(', ')}`, { finding: f.no });
    }
    return out;
  }

  return { APP_ID, SCHEMA, MARK, RESULTS, IMPL, STATUS, LEVELS, UNCHECKED, FileError, create, pack, check, toRows, fromRows, parseJson, nextNo, nextControl, status, controlsOf, targetName, review };
})();

if (typeof module !== 'undefined') module.exports = WorkFile;
