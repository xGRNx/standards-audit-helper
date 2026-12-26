/*
 * app.js — หน้าจอ
 *
 * ข้อมูลทั้งหมดอยู่ในหน่วยความจำของแท็บนี้เท่านั้น ไม่ใช้ localStorage / sessionStorage / IndexedDB / cookie
 * และไม่มีการเรียก network ผู้ใช้เก็บงานเองด้วย "บันทึกเป็น Excel" หรือ "บันทึกเป็น JSON"
 */
'use strict';

(() => {
  const VERSION = '0.1.0-beta.3', MAXLEN = 20000;
  const XLSX_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
  const { RESULTS, STATUS, LEVELS, IMPL } = WorkFile;
  let st = null, std = null, dirty = false, saved = false, tab = 'start', group = {}, busy = false;
  let pack = null;                             // ชุดคำถามที่เปิดมาดู อยู่นอก st เสมอ จึงไม่ถูกบันทึก

  // ---------------- DOM ----------------
  function h(tag, props, ...kids) {
    const el = document.createElement(tag);
    for (const [k, v] of Object.entries(props || {})) {
      if (v === null || v === undefined || v === false) continue;
      if (k === 'class') el.className = v;
      else if (k.startsWith('on')) el.addEventListener(k.slice(2), v);
      else if (['value', 'checked', 'open'].includes(k)) el[k] = v;
      else el.setAttribute(k, v === true ? '' : v);
    }
    el.append(...kids.flat(Infinity).filter(x => x !== null && x !== undefined && x !== false));
    return el;
  }
  const $ = s => document.querySelector(s);
  function toast(msg) { const el = h('div', { class: 'toast' }, msg); $('#toasts').replaceChildren(el); setTimeout(() => el.remove(), 6000); }
  /** กล่องถาม: buttons = [[ค่า, ข้อความ, class]] คืนค่าที่เลือก (กด Esc = null) */
  function ask(title, body, buttons) {
    return new Promise(done => {
      const d = $('#dlg'); let ans = null;
      d.replaceChildren(h('h2', { id: 'dlgTitle' }, title), ...[body].flat(),
        h('div', { class: 'row' }, buttons.map(([v, t, c]) => h('button', { class: 'btn ' + (c || ''), onclick: () => { ans = v; d.close(); } }, t))));
      d.addEventListener('close', () => done(ans), { once: true });
      d.showModal();
    });
  }
  const tell = (title, text) => ask(title, h('p', {}, text), [[true, 'ปิด', 'primary']]);

  // ---------------- ข้อมูล ----------------
  const today = () => { const d = new Date(), p = x => String(x).padStart(2, '0'); return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())}`; };
  function put(obj, k, v) { if (v) obj[k] = v; else delete obj[k]; touch(); }
  const val = key => st.items[key] || {};
  function setItem(key, k, v) {
    const o = st.items[key] || (st.items[key] = {});
    put(o, k, v);
    if (!Object.keys(o).length) delete st.items[key];
  }
  /** อ่านค่าล่าสุดของข้อทุกครั้งที่เรียก (setItem อาจสร้าง object ใหม่) */
  const live = key => new Proxy({}, { get: (_, k) => val(key)[k] });
  const people = () => [...new Set([st.info.lead, ...(st.info.team || '').split(/[\n,]/), ...Object.values(st.items).map(v => v.auditor), ...st.controls.map(c => c.auditor)].map(s => (s || '').trim()).filter(Boolean))];
  const keysOf = g => g.items.map(i => std.id + ':' + i.no);
  const statusOf = key => WorkFile.status(std.items.get(key), st.items[key]);
  const doneIn = keys => keys.filter(statusOf).length;
  function touch() { dirty = true; header(); }

  function header() {
    const on = !!st;
    $('#tabs').hidden = !on; $('#btnJson').hidden = !on; $('#btnXlsx').hidden = !on;
    if (!on) return;
    $('#stdName').textContent = std.label + (st.info.org ? ' · ' + st.info.org : '');
    const keys = [...std.items.keys()];
    $('#status').replaceChildren(h('span', { class: dirty ? 'dirty' : 'clean' }, dirty ? 'มีงานที่ยังไม่ได้บันทึก' : saved ? 'บันทึกแล้ว' : 'ยังไม่มีการแก้ไข'), ` · มีคำตอบแล้ว ${doneIn(keys)}/${keys.length} ข้อ`);
    document.title = (dirty ? '• ' : '') + (st.info.title || st.info.org || std.label) + ' — Standards Audit Helper';
  }

  // ---------------- ช่องกรอก ----------------
  function field(label, input, { hint, wide } = {}) {
    return h('label', { class: 'field' + (wide ? ' wide' : '') }, h('span', { class: 'lbl' }, label, hint && h('span', { class: 'hint' }, ' ' + hint)), input);
  }
  const text = (v, set, p = {}) => h('input', { type: 'text', maxlength: MAXLEN, value: v || '', oninput: e => set(e.target.value), ...p });
  const area = (v, set, p = {}) => h('textarea', { rows: 2, maxlength: MAXLEN, value: v || '', oninput: e => set(e.target.value), ...p });
  const date = (v, set) => h('input', { type: 'date', min: '2000-01-01', max: '2099-12-31', value: v || '', onchange: e => set(e.target.validity.valid ? e.target.value : '') });
  function seg(legend, name, options, value, set) {
    return h('fieldset', { class: 'field wide' }, h('legend', { class: 'lbl' }, legend),
      h('div', { class: 'seg' }, options.map(([v, t]) => h('label', { class: v }, h('input', { type: 'radio', name, value: v, checked: v === (value || ''), onchange: () => set(v) }), h('span', {}, t)))));
  }

  // ---------------- หน้า ----------------
  const sectionTab = s => 's:' + s.id;
  const mapped = () => std.sections.some(s => s.applicability);
  function tabs() {
    const t = [['info', 'ข้อมูลงานตรวจ'], ...std.sections.map(s => [sectionTab(s), s.label]), ...(mapped() ? [['ctrl', 'Controls']] : []), ['find', 'Findings'], ['review', 'ตรวจทาน']];
    return t.map(([k, l], i) => [k, `${i + 1}. ${l}`]);
  }
  function go(t, focus) {
    tab = t;
    if (std) $('#tabs').replaceChildren(...tabs().map(([k, l]) => h('button', { 'aria-current': k === t ? 'page' : null, onclick: () => go(k) }, l)));
    const page = t.startsWith('s:') ? sectionPage(std.sections.find(s => sectionTab(s) === t)) : PAGES[t]();
    $('#main').replaceChildren(...[page].flat(Infinity).filter(Boolean));
    header();
    const at = focus && document.getElementById(focus);
    if (at) {
      if (at.build) { at.build(); at.open = true; }
      at.scrollIntoView();
      const f = at.querySelector('input, textarea, select'); if (f) f.focus({ preventScroll: true });
    } else { scrollTo(0, 0); const hd = $('#main h1, #main h2'); if (hd && t !== 'start') { hd.tabIndex = -1; hd.focus({ preventScroll: true }); } }
  }
  const idOf = key => 'item-' + key.split(':')[1];
  function goItem(key) {
    const it = std.items.get(key);
    group[it.section.id] = it.section.groups.indexOf(it.group);
    go(sectionTab(it.section), idOf(key));
  }
  const goTarget = id => std.items.has(id) ? goItem(id) : go('ctrl', id);

  const PAGES = {
    start: () => [
      h('h1', {}, 'เริ่มงานตรวจภายใน'),
      h('p', { class: 'muted' }, 'สำหรับทีมในองค์กรที่ตรวจระบบบริหารของตัวเองก่อน certification body (CB) เข้าตรวจ'),
      h('div', { class: 'start' },
        Registry.list().map(s => h('section', { class: 'card' }, h('h2', {}, s.label),
          h('p', {}, s.sections.map(x => `${x.label} (${x.groups.reduce((n, g) => n + g.items.length, 0)} ข้อ)`).join(' และ ')),
          h('p', { class: 'muted small' }, 'หนึ่งไฟล์งานใช้ได้กับหนึ่งมาตรฐาน เปลี่ยนภายหลังไม่ได้'),
          h('button', { class: 'btn primary', onclick: () => start(s.id) }, 'เริ่มงานใหม่'))),
        h('section', { class: 'card' }, h('h2', {}, 'ทำต่อจากไฟล์เดิม'), h('p', {}, 'เปิด Excel หรือ JSON ที่บันทึกจากแอปนี้'),
          h('p', { class: 'muted small' }, 'แอปเลือกมาตรฐานให้เองจากข้อมูลในไฟล์'),
          h('button', { class: 'btn', onclick: () => $('#file').click() }, 'เลือกไฟล์งาน'))),
      h('ul', { class: 'notes' },
        h('li', {}, 'แอปแสดงเฉพาะเลขข้อกับคำถามที่ผู้ทำแอปเขียนเอง ไม่ใช่ข้อความของมาตรฐาน ต้องมีมาตรฐานฉบับจริงประกอบการตรวจ'),
        h('li', {}, 'แอปไม่เก็บข้อมูล ปิดแท็บแล้วงานหาย ให้บันทึกเป็นไฟล์ก่อนปิดทุกครั้ง'),
        h('li', {}, 'รุ่นทดลอง: ให้ลองด้วยข้อมูลสมมติก่อนใช้กับงานจริง'))],

    info: () => {
      const f = (k, label, make, o) => field(label, make(st.info[k], v => put(st.info, k, v)), o);
      return [h('h2', {}, 'ข้อมูลงานตรวจ'), h('div', { class: 'card grid' },
        f('org', 'องค์กร', text), f('title', 'ชื่องานตรวจ', text, { hint: 'เช่น รอบที่ 1/2570' }),
        f('scope', 'ขอบเขต', area, { wide: true, hint: 'หน่วยงาน สถานที่ หรือระบบที่ตรวจครั้งนี้' }),
        f('from', 'วันที่เริ่มตรวจ', date), f('to', 'วันที่ตรวจเสร็จ', date),
        f('lead', 'Lead auditor', text), f('team', 'ทีมผู้ตรวจ', area, { hint: 'บรรทัดละ 1 คน' })),
      h('div', { class: 'pager' }, h('span'), h('button', { class: 'btn primary', onclick: () => go(sectionTab(std.sections[0])) }, 'ไปที่ ' + std.sections[0].label))];
    },

    ctrl: () => {
      const free = st.controls.filter(c => !c.refs.length), linked = st.controls.filter(c => c.refs.length);
      const make = h('button', { class: 'btn primary', onclick: async () => { const c = await editControl(); if (c) go('ctrl', c.id); } }, 'เพิ่ม control');
      return [h('div', { class: 'fhead' }, h('h2', {}, `Control ขององค์กร (${st.controls.length})`), st.controls.length ? make : null),
        peopleList(),
        st.controls.length ? [
          free.length ? [h('h3', {}, `ไม่ผูกกับข้อใด (${free.length})`), h('p', { class: 'muted' }, 'control ที่องค์กรตั้งเอง ให้ผลที่นี่ เพราะไม่มีเลขข้อให้ไล่ตรวจ'), free.map(controlCard)] : null,
          linked.length ? [h('h3', {}, `ผูกกับเลขข้อแล้ว (${linked.length})`), h('p', { class: 'muted' }, 'ให้ผลที่เลขข้อแต่ละข้อ'), linked.map(controlCard)] : null]
          : h('div', { class: 'card empty' }, h('p', {}, 'ยังไม่มี control'), h('p', { class: 'muted' }, 'เพิ่มจากแต่ละข้อได้เลย ส่วนหน้านี้ใช้เพิ่ม control ที่องค์กรตั้งเองและไม่ผูกกับข้อใด'), make)];
    },

    find: () => [h('div', { class: 'fhead' }, h('h2', {}, `Findings (${st.findings.length})`), st.findings.length ? h('button', { class: 'btn primary', onclick: () => addFinding() }, 'เพิ่ม finding') : null),
      h('details', { class: 'card' }, h('summary', {}, 'แนวแบ่งระดับที่แอปใช้'), h('dl', { class: 'levels' },
        h('dt', {}, 'Major NC'), h('dd', {}, 'เรื่องนั้นขาดไปทั้งเรื่อง หรือระบบล้มเหลวจนเชื่อผลไม่ได้'),
        h('dt', {}, 'Minor NC'), h('dd', {}, 'มีระบบอยู่แล้ว แต่หลุดเป็นบางจุด'),
        h('dt', {}, 'OFI'), h('dd', {}, 'ยังไม่ผิด แต่ทำให้ดีขึ้นได้')),
        h('p', { class: 'small muted' }, 'เป็นแนวที่ผู้ทำแอปเขียนไว้ ถ้าองค์กรหรือ CB มีเกณฑ์ของตัวเอง ให้ใช้เกณฑ์นั้น')),
      st.findings.length ? st.findings.map(findingCard) : h('div', { class: 'card empty' }, h('p', {}, 'ยังไม่มี finding'), h('p', { class: 'muted' }, 'เพิ่มได้จากหน้านี้ หรือจากแต่ละข้อที่ตรวจ'), h('button', { class: 'btn primary', onclick: () => addFinding() }, 'เพิ่ม finding'))],

    review: () => {
      const cols = Object.entries(STATUS).filter(([k]) => k !== 'na' || mapped());
      const row = (name, list) => h('tr', {}, h('th', { scope: 'row' }, name), cols.map(([k]) => h('td', {}, String(list.filter(x => x === k).length))), h('td', {}, String(list.filter(x => !x).length)), h('td', {}, String(list.length)));
      const free = st.controls.filter(c => !c.refs.length).map(c => c.result || '');
      const list = WorkFile.review(st, std), fix = list.filter(i => i.kind === 'fix'), todo = list.filter(i => i.kind === 'todo');
      const jump = i => i.item ? goItem(i.item) : i.control ? go('ctrl', i.control) : i.finding ? go('find', i.finding) : go(i.tab);
      const ul = (xs, c) => h('ul', { class: 'issues' }, xs.map(i => h('li', {}, h('button', { class: c, onclick: () => jump(i) }, i.text))));
      return [h('h2', {}, 'ตรวจทาน'),
        h('div', { class: 'card tw' }, h('table', {}, h('caption', {}, 'ผลประเมิน'),
          h('thead', {}, h('tr', {}, h('th', { scope: 'col' }, 'ข้อ'), cols.map(([, l]) => h('th', { scope: 'col' }, l)), h('th', { scope: 'col' }, WorkFile.UNCHECKED), h('th', { scope: 'col' }, 'รวม'))),
          h('tbody', {}, std.sections.flatMap(s => s.groups.map(g => row(g.code, keysOf(g).map(statusOf)))), free.length ? row('Control ที่ไม่ผูกข้อใด', free) : null),
          h('tfoot', {}, row('รวม', [...[...std.items.keys()].map(statusOf), ...free]))),
          h('p', {}, 'Findings: ', LEVELS.map(l => [h('span', { class: 'pill ' + l }, `${RESULTS[l]} ${st.findings.filter(f => f.level === l).length}`), ' ']))),
        h('section', { class: 'card' }, h('h3', {}, `ควรแก้ก่อนปิดงาน (${fix.length})`), fix.length ? ul(fix, 'fix') : h('p', { class: 'muted' }, 'ไม่พบข้อมูลที่ขัดกัน')),
        h('section', { class: 'card' }, h('h3', {}, `ยังไม่ครบ (${todo.length})`), todo.length ? ul(todo) : h('p', { class: 'muted' }, 'กรอกครบแล้ว'))];
    },
  };
  const peopleList = () => h('datalist', { id: 'people' }, people().map(p => h('option', { value: p })));

  // ---------------- หน้าของแต่ละส่วนในมาตรฐาน ----------------
  function sectionPage(s) {
    const gi = group[s.id] || 0, g = s.groups[gi], pageKeys = keysOf(g), all = s.groups.flatMap(keysOf);
    const goGroup = i => { group[s.id] = i; go(sectionTab(s)); };
    const nav = h('nav', { class: 'clauses', 'aria-label': 'เลือกข้อ' });
    const drawNav = () => {
      const left = all.filter(k => !statusOf(k));
      const from = all.indexOf(pageKeys[0]), next = left.find(k => all.indexOf(k) >= from) || left[0];
      nav.replaceChildren(...s.groups.map((x, i) => { const ks = keysOf(x), n = doneIn(ks); return h('button', { class: n === ks.length ? 'full' : '', 'aria-current': i === gi ? 'true' : null, onclick: () => goGroup(i) }, h('b', {}, x.code), h('span', {}, `${n}/${ks.length} ข้อ`)); }),
        next ? h('button', { class: 'next', onclick: () => goItem(next) }, h('b', {}, 'ไป ' + std.items.get(next).no), h('span', {}, 'ข้อถัดไปที่ยังไม่มีคำตอบ')) : '');
    };
    drawNav();
    const free = s.applicability ? st.controls.filter(c => !c.refs.length) : [];
    return [h('h2', {}, `${s.label} · ข้อ ${g.code}`), nav, packBar(), peopleList(),
h('p', { class: 'muted small' }, 'คำถามเป็นจุดเริ่มต้น ไม่ครอบคลุมทุกเรื่องของข้อนั้น ให้เทียบกับมาตรฐานฉบับจริง และถ้าจะลองทำกับระบบหรือสถานที่จริง ต้องขออนุญาตเจ้าของก่อน'),
      pageKeys.map(k => s.applicability ? annexCard(std.items.get(k), drawNav) : clauseCard(std.items.get(k), drawNav)),
      h('div', { class: 'pager' },
        gi > 0 ? h('button', { class: 'btn', onclick: () => goGroup(gi - 1) }, 'ข้อ ' + s.groups[gi - 1].code) : h('span'),
        gi < s.groups.length - 1 ? h('button', { class: 'btn primary', onclick: () => goGroup(gi + 1) }, 'ข้อ ' + s.groups[gi + 1].code)
          : s.applicability ? h('button', { class: 'btn primary', onclick: () => go('ctrl') }, free.length ? `ตรวจ control ที่ไม่ผูกข้อใด (${free.length})` : 'ไปที่ Controls')
            : (() => { const n = std.sections[std.sections.indexOf(s) + 1]; return h('button', { class: 'btn primary', onclick: () => go(n ? sectionTab(n) : 'find') }, 'ไปที่ ' + (n ? n.label : 'Findings')); })())];
  }

  /** ผล หลักฐาน ผู้ตรวจ วันที่ note และ finding: ใช้ร่วมกันทั้งเลขข้อและ control ที่ไม่ผูกข้อใด */
  function auditFields(id, name, v, set, changed) {
    const day = date(v.date, set('date'));
    const why = field('เหตุผลที่ไม่อยู่ในรอบนี้', area(v.skipReason, set('skipReason')), { wide: true, hint: 'เช่น ตรวจแล้วรอบก่อนเมื่อใด หรือวางแผนไว้รอบไหน' });
    why.hidden = v.result !== 'skip';
    return [
      seg('ผล', 'r-' + id, [['', WorkFile.UNCHECKED], ...Object.entries(RESULTS)], v.result, x => { set('result')(x); why.hidden = x !== 'skip'; changed(); }),
      why,
      field('หลักฐาน', area(v.evidence, set('evidence'), { 'data-evidence': id }), { wide: true, hint: 'ชื่อเอกสาร ผู้ให้สัมภาษณ์ หรือสิ่งที่เห็น พร้อมตำแหน่งที่ค้นเจอได้' }),
      field('ผู้ตรวจ', text(v.auditor, set('auditor'), { list: 'people' })),
      field('วันที่ตรวจ', h('span', { class: 'dates' }, day, h('button', { type: 'button', class: 'btn small', onclick: e => { e.preventDefault(); day.value = today(); set('date')(day.value); } }, 'วันนี้'))),
      field('Note', area(v.note, set('note')), { wide: true }),
      h('div', { class: 'linked' }, st.findings.filter(f => f.item === id).map(f => h('button', { class: 'pill ' + (f.level || ''), onclick: () => go('find', f.no) }, `${f.no} ${RESULTS[f.level] || 'ยังไม่ระบุระดับ'}`)),
        h('button', { class: 'btn small', onclick: () => addFinding(id, v.result) }, `เพิ่ม finding ของ ${name}`))];
  }
  const criteria = (it, v) => field('เกณฑ์ขององค์กร', area(v.orgText, x => setItem(it.key, 'orgText', x)), { wide: true, hint: 'นโยบายหรือวิธีปฏิบัติขององค์กรเอง ไม่คัดข้อความจากมาตรฐาน' });
  const prompts = it => [it.ask ? h('p', { class: 'ask' }, it.ask) : null,
    it.look ? h('details', {}, h('summary', {}, 'ตัวอย่างสิ่งที่อาจขอดู'), h('ul', {}, it.look.map(x => h('li', {}, x)))) : null, packBox(it.key)];

  function clauseCard(it, onResult) {
    return h('article', { class: 'card item', id: idOf(it.key), 'aria-label': 'ข้อ ' + it.no }, h('div', { class: 'no' }, it.no), h('div', {}, prompts(it),
      h('div', { class: 'grid' }, criteria(it, val(it.key)), auditFields(it.key, 'ข้อนี้', live(it.key), k => x => setItem(it.key, k, x), onResult))));
  }

  /** หนึ่งข้อของ Annex A: เลือกว่าใช้หรือไม่ใช้ → ชี้ไปที่ control ขององค์กร → ให้ผลของข้อนี้เอง */
  function annexCard(it, onResult) {
    const box = h('details', { class: 'card annex', id: idOf(it.key), 'aria-label': 'ข้อ ' + it.no }), head = h('summary', {}), body = h('div', { class: 'grid' });
    let built = false;
    const drawHead = () => {
      const s = statusOf(it.key), v = val(it.key), cs = WorkFile.controlsOf(st, it.key);
      head.replaceChildren(h('span', { class: 'no' }, it.no), h('span', { class: 'sum' }, v.use === 'no' ? v.useReason || 'ยังไม่มีเหตุผล' : cs.map(c => c.name || c.id).join(', ') || (v.use ? 'ยังไม่มี control รองรับ' : it.ask || '')),
        pack && pack.items.has(it.key) ? h('span', { class: 'pill' }, 'มีคำถาม') : '', h('span', { class: 'pill ' + s }, s ? STATUS[s] : WorkFile.UNCHECKED));
    };
    const changed = () => { drawHead(); onResult(); };
    const drawBody = () => {
      const v = val(it.key), set = k => x => { setItem(it.key, k, x); drawHead(); }, used = v.use !== 'no';
      body.replaceChildren(...[prompts(it).some(Boolean) ? h('div', { class: 'wide' }, prompts(it)) : null,
        seg('ข้อนี้องค์กรใช้หรือไม่', 'u-' + it.key, [['', 'ยังไม่เลือก'], ['yes', 'ใช้'], ['no', 'ไม่ใช้']], v.use, x => { setItem(it.key, 'use', x); changed(); drawBody(); const on = body.querySelector(`input[name="u-${it.key}"]:checked`); if (on) on.focus(); }),
        field('เหตุผลที่ใช้หรือไม่ใช้', area(v.useReason, set('useReason')), { wide: true, hint: 'ต้องมีทั้งข้อที่ใช้และไม่ใช้ เช่น มาจากความเสี่ยงใด หรือทำไมไม่เกี่ยวกับองค์กร' }),
        used ? seg('นำไปใช้แล้วหรือยัง', 'm-' + it.key, [['', 'ยังไม่ระบุ'], ...Object.entries(IMPL)], v.impl, set('impl')) : null,
        used || WorkFile.controlsOf(st, it.key).length ? controlPicker(it, () => { changed(); drawBody(); }) : null,
        ...(used ? [criteria(it, v), ...auditFields(it.key, 'ข้อนี้', live(it.key), set, changed)] : [])].filter(Boolean));
    };
    box.append(head, body);
    box.addEventListener('toggle', () => { if (box.open && !built) { built = true; drawBody(); } });
    box.build = () => { if (!built) { built = true; drawBody(); } };
    drawHead();
    return box;
  }

  function controlPicker(it, redraw) {
    const copyOf = k => `(จากข้อ ${std.items.get(k).no}) ${val(k).evidence}`;
    const linked = WorkFile.controlsOf(st, it.key), rest = st.controls.filter(c => !linked.includes(c));
    const pick = h('select', { 'aria-label': 'เลือก control ที่มีอยู่', onchange: e => { const c = st.controls.find(x => x.id === e.target.value); if (c) { c.refs.push(it.key); sortRefs(c); touch(); redraw(); } } },
      h('option', { value: '' }, 'เลือก control ที่มีอยู่'), rest.map(c => h('option', { value: c.id }, `${c.id} ${c.name || ''}`)));
    // หลักฐานของข้ออื่นที่ใช้ control เดียวกัน: ให้คัดลอกมาใช้ได้ แต่ผลต้องให้เองทุกข้อ
    const shared = [...new Set(linked.flatMap(c => c.refs))].filter(k => k !== it.key && val(k).evidence
      && !val(k).evidence.includes(`(จากข้อ ${it.no})`) && !(val(it.key).evidence || '').includes(copyOf(k)));
    return h('fieldset', { class: 'field wide' }, h('legend', { class: 'lbl' }, 'Control ขององค์กรที่ตอบข้อนี้'),
      linked.map(c => h('div', { class: 'ctl' }, h('span', {}, h('b', {}, `${c.id} ${c.name || 'ยังไม่มีชื่อ'}`), h('span', { class: 'hint' }, [c.doc, c.owner && 'เจ้าของ: ' + c.owner].filter(Boolean).map(x => ' · ' + x).join(''))),
        h('span', { class: 'acts' }, h('button', { type: 'button', class: 'btn small', 'aria-label': 'แก้ ' + c.id, onclick: async () => { if (await editControl(c)) redraw(); } }, 'แก้'),
          h('button', { type: 'button', class: 'btn small', 'aria-label': `เลิกผูก ${c.id} กับข้อ ${it.no}`, onclick: () => { c.refs.splice(c.refs.indexOf(it.key), 1); touch(); redraw(); } }, 'เลิกผูก')))),
      h('div', { class: 'addctl' }, rest.length ? pick : null, h('button', { type: 'button', class: 'btn', onclick: async () => { if (await editControl(null, [it.key])) redraw(); } }, 'สร้าง control ใหม่')),
      shared.map(k => h('div', { class: 'reuse' }, h('span', {}, `ข้อ ${std.items.get(k).no} ใช้ control เดียวกันและมีหลักฐานแล้ว`),
        h('button', { type: 'button', class: 'btn small', onclick: () => {
          const src = copyOf(k), now = val(it.key).evidence || '';
          setItem(it.key, 'evidence', [now, src].filter(Boolean).join('\n').slice(0, MAXLEN)); redraw(); toast('คัดลอกหลักฐานมาแล้ว ผลของข้อนี้ยังต้องให้เอง');
        } }, 'ใช้หลักฐานนี้ด้วย'))));
  }

  const order = k => [...std.items.keys()].indexOf(k);
  const sortRefs = c => c.refs.sort((a, b) => order(a) - order(b));
  /** กล่องเพิ่มหรือแก้ control คืน control หรือ null ถ้ายกเลิก */
  async function editControl(c, refs = []) {
    const d = c ? { name: c.name, doc: c.doc, owner: c.owner } : {};
    const inp = k => text(d[k], x => { d[k] = x; });
    const ok = await ask(c ? 'แก้ ' + c.id : 'สร้าง control ใหม่', h('div', { class: 'grid' }, field('ชื่อ control', inp('name'), { wide: true, hint: 'ใช้คำที่องค์กรเรียกเอง' }), field('เอกสารอ้างอิง', inp('doc')), field('เจ้าของ', inp('owner'))), [[false, 'ยกเลิก'], [true, 'บันทึก', 'primary']]);
    if (!ok) return null;
    if (!(d.name || '').trim()) { toast('ยังไม่ได้ใส่ชื่อ control จึงไม่ได้บันทึก'); return null; }
    if (!c) { c = { id: WorkFile.nextControl(st.controls), refs: [...refs] }; st.controls.push(c); }
    for (const k of ['name', 'doc', 'owner']) if ((d[k] || '').trim()) c[k] = d[k].trim(); else delete c[k];
    touch();
    return c;
  }
  function controlCard(c) {
    const free = !c.refs.length, annex = [...std.items.values()].filter(i => i.section.applicability && !c.refs.includes(i.key));
    const add = h('select', { 'aria-label': `ผูก ${c.id} กับเลขข้อ`, onchange: e => { if (e.target.value) { c.refs.push(e.target.value); sortRefs(c); touch(); go('ctrl', c.id); } } }, h('option', { value: '' }, 'ผูกกับเลขข้อ'), annex.map(i => h('option', { value: i.key }, i.no)));
    return h('article', { class: 'card', id: c.id, 'aria-label': c.id },
      h('div', { class: 'fhead' }, h('h3', {}, `${c.id} ${c.name || 'ยังไม่มีชื่อ'}`), h('span', { class: 'acts' },
        h('button', { class: 'btn small', 'aria-label': 'แก้ ' + c.id, onclick: async () => { if (await editControl(c)) go('ctrl', c.id); } }, 'แก้'),
        h('button', { class: 'btn small danger', 'aria-label': 'ลบ ' + c.id, onclick: async () => {
          const fs = st.findings.filter(f => f.item === c.id);
          if (!await ask(`ลบ ${c.id} ไหม`, h('p', {}, `ลบแล้วเรียกคืนในแอปไม่ได้${c.refs.length ? ` และจะหลุดจาก ${c.refs.length} ข้อที่ผูกไว้` : ''}${fs.length ? ` ส่วน ${fs.map(f => f.no).join(', ')} จะไม่มีรายการอ้างอิง` : ''}`), [[false, 'ไม่ลบ'], [true, 'ลบ', 'danger']])) return;
          st.controls.splice(st.controls.indexOf(c), 1); fs.forEach(f => delete f.item); touch(); go('ctrl');
        } }, 'ลบ'))),
      h('p', { class: 'muted' }, [c.doc, c.owner && 'เจ้าของ: ' + c.owner].filter(Boolean).join(' · ') || 'ยังไม่ระบุเอกสารและเจ้าของ'),
      h('div', { class: 'refs' }, c.refs.map(k => h('button', { class: 'pill ' + statusOf(k), onclick: () => goItem(k) }, std.items.get(k).no)), add),
      free ? h('div', { class: 'grid' }, auditFields(c.id, 'control นี้', c, k => x => put(c, k, x), () => {})) : null);
  }

  function addFinding(id, result) {
    const f = { no: WorkFile.nextNo(st.findings) };
    if (id) f.item = id;
    if (LEVELS.includes(result)) f.level = result;
    st.findings.push(f); touch(); go('find', f.no);
  }
  function findingCard(f) {
    const set = k => x => put(f, k, x), opt = (v, l) => h('option', { value: v, selected: f.item === v }, l);
    return h('article', { class: 'card', id: f.no, 'aria-label': f.no },
      h('div', { class: 'fhead' }, h('h3', {}, f.no), h('span', { class: 'acts' }, f.item ? h('button', { class: 'btn small', onclick: () => goTarget(f.item) }, 'ดู ' + WorkFile.targetName(std, f.item)) : null,
        h('button', { class: 'btn small danger', 'aria-label': 'ลบ ' + f.no, onclick: async () => {
          if (await ask(`ลบ ${f.no} ไหม`, h('p', {}, 'ลบแล้วเรียกคืนในแอปไม่ได้'), [[false, 'ไม่ลบ'], [true, 'ลบ', 'danger']])) { st.findings.splice(st.findings.indexOf(f), 1); touch(); go('find'); }
        } }, 'ลบ'))),
      h('div', { class: 'grid' },
        field('เลขข้อหรือ control', h('select', { onchange: e => { set('item')(e.target.value); go('find', f.no); } }, h('option', { value: '' }, 'เลือกเลขข้อ'),
          std.sections.map(s => h('optgroup', { label: s.label }, s.groups.flatMap(keysOf).map(k => opt(k, std.items.get(k).no)))),
          st.controls.some(c => !c.refs.length || c.id === f.item) ? h('optgroup', { label: 'Control ที่ไม่ผูกข้อใด' }, st.controls.filter(c => !c.refs.length || c.id === f.item).map(c => opt(c.id, `${c.id} ${c.name || ''}`))) : null)),
        field('หน่วยงาน', text(f.unit, set('unit'))),
        seg('ระดับ', 'l-' + f.no, LEVELS.map(l => [l, RESULTS[l]]), f.level, set('level')),
        field('สิ่งที่พบ', area(f.what, set('what')), { wide: true, hint: 'เขียนสิ่งที่เห็นจริง และเกณฑ์ที่ไม่เป็นไปตาม' }),
        field('หลักฐาน', area(f.evidence, set('evidence')), { wide: true }),
        field('ตำแหน่งในเอกสาร', text(f.loc, set('loc')), { wide: true, hint: 'ชื่อไฟล์ หน้า หัวข้อ หรือข้อความที่ใช้ Ctrl+F หาเจอ' })));
  }

  // ---------------- ชุดคำถาม: เปิดมาดูประกอบ ไม่เก็บลงไฟล์งาน ----------------
  function packBar() {
    return h('div', { class: 'packbar' }, pack
      ? [h('span', {}, h('b', {}, `ชุดคำถาม: ${pack.name}`), pack.rev ? ` รุ่น ${pack.rev}` : '', ` · มีคำถาม ${pack.count} ข้อ · ไม่ถูกบันทึกลงไฟล์งาน`),
        h('span', { class: 'acts' }, h('button', { class: 'btn small', onclick: () => $('#packFile').click() }, 'เปลี่ยนชุด'), h('button', { class: 'btn small', onclick: () => { pack = null; go(tab); } }, 'ซ่อนชุดคำถาม'))]
      : [h('span', { class: 'muted' }, 'มีชุดคำถามของตัวเองไหม เปิดมาดูประกอบได้ โดยไม่ถูกบันทึกลงไฟล์งาน'),
        h('span', { class: 'acts' }, h('button', { class: 'btn small', onclick: () => $('#packFile').click() }, 'โหลดชุดคำถาม'), h('button', { class: 'btn small', onclick: packTemplate }, 'สร้างแม่แบบ Excel'))]);
  }
  function packBox(key) {
    const q = pack && pack.items.get(key);
    if (!q) return null;
    const part = (l, s) => s ? [h('dt', {}, l), h('dd', {}, s)] : null;
    return h('dl', { class: 'pack' }, part('คำถามเชิงลึก', q.ask), part('หลักฐานที่ควรขอ', q.look), part('จุดที่มักพลาด', q.trap));
  }
  async function packTemplate() {
    try { saveAs(await Xlsx.build(QuestionPack.template(std)), XLSX_TYPE, `QuestionPack_${std.fileTag}.xlsx`); toast('สร้างแม่แบบแล้ว กรอกใน Excel แล้วกลับมากดโหลดชุดคำถาม'); }
    catch (e) { console.error(e); await tell('สร้างแม่แบบไม่สำเร็จ', e.message); }
  }
  async function loadPack(file) {
    try {
      const buf = await file.arrayBuffer(), b = new Uint8Array(buf);
      if (b[0] !== 0x50 || b[1] !== 0x4B) throw new WorkFile.FileError('pack', 'ชุดคำถามต้องเป็นไฟล์ .xlsx ที่ไม่ใส่รหัสผ่าน');
      let sheets;
      try { sheets = await Xlsx.read(buf); } catch { throw new WorkFile.FileError('pack', 'อ่านไฟล์ Excel นี้ไม่ได้ ไฟล์อาจเสียหาย'); }
      const p = QuestionPack.parse(sheets, std);
      if (p.problems.length && !await ask('มีบางแถวที่ใช้ไม่ได้', [h('p', {}, `ใช้ได้ ${p.count} ข้อ และข้าม ${p.problems.length} แถว`), h('ul', {}, p.problems.slice(0, 20).map(x => h('li', {}, x))), p.problems.length > 20 ? h('p', { class: 'muted' }, 'แสดง 20 แถวแรก') : h('span')], [[false, 'ยกเลิก'], [true, 'ใช้เฉพาะที่ใช้ได้', 'primary']])) return;
      pack = p; go(tab); toast(`โหลดชุดคำถามแล้ว ${p.count} ข้อ`);
    } catch (e) {
      if (!(e instanceof WorkFile.FileError)) console.error(e);
      await tell('โหลดชุดคำถามไม่ได้', e.message);
    }
  }

  // ---------------- เปิด / บันทึก ----------------
  async function okToLeave() {
    return !dirty || await ask('ยังมีงานที่ไม่ได้บันทึก', h('p', {}, 'ถ้าไปต่อ สิ่งที่กรอกหลังบันทึกครั้งล่าสุดจะหาย'), [[false, 'กลับไปบันทึกก่อน', 'primary'], [true, 'ทิ้งงานนี้', 'danger']]);
  }
  function load(state) {
    if (pack && std && std.id !== state.standard) pack = null;       // ชุดคำถามใช้ได้กับมาตรฐานเดียว
    st = state; std = Registry.get(state.standard); dirty = false; saved = false; group = {};
  }
  async function start(id) { if (await okToLeave()) { load(WorkFile.create(id)); go('info'); } }

  function diffTable(d) {
    return [h('p', {}, `มี ${d.length} จุดในตาราง Excel ที่ไม่ตรงกับข้อมูลที่แอปบันทึกไว้ แอปรุ่นนี้ไม่นำค่าที่แก้ใน Excel เข้ามา ถ้าต้องการใช้ ให้จดไว้แล้วกรอกในแอป`),
      h('div', { class: 'tw' }, h('table', { class: 'diff' }, h('thead', {}, h('tr', {}, ['ตำแหน่ง', 'ในแอป', 'ใน Excel'].map(x => h('th', { scope: 'col' }, x)))),
        h('tbody', {}, d.slice(0, 50).map(x => h('tr', {}, h('td', {}, x.where + (x.col ? ' · ' + x.col : '')), ...[x.app, x.excel].map(v => h('td', {}, v ? (v.length > 200 ? v.slice(0, 200) + '…' : v) : '(ว่าง)'))))))),
      d.length > 50 ? h('p', { class: 'muted' }, `แสดง 50 จุดแรกจาก ${d.length} จุด`) : null].filter(Boolean);
  }
  async function openFile(file) {
    if (busy) return;
    busy = true;
    try {
      const buf = await file.arrayBuffer(), b = new Uint8Array(buf);
      let raw, d = [], sheets = null;
      if (b[0] === 0xD0 && b[1] === 0xCF) throw new WorkFile.FileError('foreign', 'เปิดไฟล์นี้ไม่ได้ อาจเป็น Excel ที่ใส่รหัสผ่านหรือเป็นไฟล์ .xls รุ่นเก่า');
      if (b[0] === 0x50 && b[1] === 0x4B) {
        try { sheets = await Xlsx.read(buf); } catch { throw new WorkFile.FileError('damaged', 'อ่านไฟล์ Excel นี้ไม่ได้ ไฟล์อาจเสียหาย'); }
        raw = Book.extract(sheets);
      } else raw = WorkFile.parseJson(new TextDecoder().decode(b));
      const state = WorkFile.check(raw, Registry);
      if (sheets) d = Book.diff(state, Registry.get(state.standard), sheets, raw.schema);
      if (d.length && !await ask('มีการแก้ใน Excel โดยตรง', diffTable(d), [[false, 'ยกเลิก'], [true, 'เปิดด้วยข้อมูลจากแอป', 'primary']])) return;
      if (!await okToLeave()) return;
      load(state); go(sectionTab(std.sections[0])); toast(`เปิดงาน ${std.label} แล้ว`);
    } catch (e) {
      if (!(e instanceof WorkFile.FileError)) console.error(e);
      await tell('เปิดไฟล์นี้ไม่ได้', e instanceof WorkFile.FileError ? e.message : 'เกิดข้อผิดพลาดที่ไม่คาดไว้: ' + e.message);
    } finally { busy = false; }
  }

  function saveAs(data, type, name) {
    const url = URL.createObjectURL(new Blob([data], { type }));
    h('a', { href: url, download: name }).click();
    setTimeout(() => URL.revokeObjectURL(url), 30000);
  }
  const download = (data, type, ext) => saveAs(data, type, `InternalAudit_${std.fileTag}_${today()}.${ext}`);
  async function save(kind) {
    if (busy) return;
    busy = true;
    try {
      const packed = WorkFile.pack(st, VERSION, new Date().toISOString()), before = JSON.stringify(packed);
      if (kind === 'json') download(JSON.stringify(packed, null, 1), 'application/json', 'json');
      else {
        const bytes = await Xlsx.build(Book.layout(st, std, packed));
        // อ่านไฟล์ที่เพิ่งสร้างกลับมาเทียบก่อนให้ดาวน์โหลด
        const sheets = await Xlsx.read(bytes), back = Book.extract(sheets), d = Book.diff(WorkFile.check(back, Registry), std, sheets);
        if (JSON.stringify(back) !== before || d.length) throw new Error('ไฟล์ที่สร้างไม่ตรงกับงานในแอป' + (d[0] ? ` (${d[0].where} ${d[0].col})` : ''));
        download(bytes, XLSX_TYPE, 'xlsx');
      }
      if (JSON.stringify({ ...WorkFile.pack(st, VERSION, packed.savedAt) }) === before) dirty = false;
      saved = true; header(); toast('ส่งไฟล์ให้เบราว์เซอร์ดาวน์โหลดแล้ว ตรวจในโฟลเดอร์ดาวน์โหลดก่อนปิดแท็บ');
    } catch (e) { console.error(e); await tell('บันทึกไม่สำเร็จ', `${e.message} งานยังอยู่ในหน้านี้ ลองบันทึกเป็น${kind === 'json' ? ' Excel' : ' JSON'} แทน`); }
    finally { busy = false; }
  }

  $('#btnOpen').addEventListener('click', () => $('#file').click());
  $('#file').addEventListener('change', e => { const f = e.target.files[0]; e.target.value = ''; if (f) openFile(f); });
  $('#packFile').addEventListener('change', e => { const f = e.target.files[0]; e.target.value = ''; if (f && std) loadPack(f); });
  $('#btnJson').addEventListener('click', () => save('json'));
  $('#btnXlsx').addEventListener('click', () => save('xlsx'));
  addEventListener('beforeunload', e => { if (dirty) { e.preventDefault(); e.returnValue = ''; } });
  $('#ver').textContent = 'v' + VERSION;
  go('start');
})();
