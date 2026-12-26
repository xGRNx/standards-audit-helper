/*
 * xlsx.js — สร้างและอ่าน .xlsx ด้วย JSZip โดยไม่ใช้ template
 *   ส่วนอ่านปรับมาจาก xlsx-engine.js ของ sec-itaudit-form-2026
 *   เซลล์ = { v, s, t }   s = ชื่อ style, t = 'd' (วันที่ ISO) | 'n' (ตัวเลข) | 'f' (สูตร f พร้อมผล v) | ไม่ระบุ = ข้อความ
 */
'use strict';

const Xlsx = (() => {
  const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  const NSR = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
  const EPOCH = Date.UTC(1899, 11, 30), MAX = 32000;
  const col = n => (n >= 26 ? col(Math.floor(n / 26) - 1) : '') + String.fromCharCode(65 + n % 26);
  const toSerial = iso => Math.round((Date.parse(iso + 'T00:00:00Z') - EPOCH) / 86400000);
  const toISO = n => new Date(EPOCH + Math.round(n) * 86400000).toISOString().slice(0, 10);

  /** ข้อความที่จะแสดงในช่อง: ตัดอักขระที่ XML ไม่รับ และตัดให้ไม่เกินที่ Excel รับได้ (ข้อมูลเต็มอยู่ใน sheet ที่ซ่อน) */
  function clean(s) {
    s = String(s ?? '').replace(/\r\n?/g, '\n').replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/g, '')
      .replace(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g, '');
    return s.length > MAX ? s.slice(0, MAX) + '… (ตัดเฉพาะที่แสดงใน Excel)' : s;
  }
  const xml = s => clean(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  // Excel อ่าน _x000A_ เป็นรหัสอักขระ จึงต้องกันข้อความที่บังเอิญหน้าตาแบบนี้
  const cellText = s => xml(s).replace(/_x([0-9A-Fa-f]{4})_/g, '_x005F_x$1_');
  const uncell = s => s.replace(/_x([0-9A-Fa-f]{4})_/g, (_, h) => String.fromCharCode(parseInt(h, 16)));

  // ---------- styles ----------
  const FONTS = ['<sz val="10"/>', '<b/><sz val="14"/>', '<b/><sz val="10"/><color rgb="FFFFFFFF"/>', '<b/><sz val="10"/>', '<sz val="9"/><color rgb="FF7A4E00"/>'];
  const FILLS = ['<patternFill patternType="none"/>', '<patternFill patternType="gray125"/>',
    ...['FF14532D', 'FFFDF1DC', 'FFF1F5F2'].map(c => `<patternFill patternType="solid"><fgColor rgb="${c}"/></patternFill>`)];
  //            font fill border numFmt align
  const STYLES = { def: [0, 0, 0, 0, ''], title: [1, 0, 0, 0, 'vertical="center"'], warn: [4, 3, 0, 0, 'vertical="center" wrapText="1"'],
    head: [2, 2, 1, 0, 'vertical="center" wrapText="1"'], cell: [0, 0, 1, 0, 'vertical="top" wrapText="1"'],
    key: [3, 0, 1, 0, 'vertical="top"'], date: [0, 0, 1, 164, 'vertical="top" horizontal="left"'], label: [3, 4, 1, 0, 'vertical="top" wrapText="1"'],
    num: [0, 0, 1, 0, 'vertical="top" horizontal="right"'], pct: [0, 0, 1, 9, 'vertical="top" horizontal="right"'] };
  const SID = Object.fromEntries(Object.keys(STYLES).map((k, i) => [k, i]));
  const DXF = [['conform', 'FF155C34', 'FFE6F4EC'], ['ofi', 'FF0F4C75', 'FFE3EFF7'], ['minor', 'FF744A00', 'FFFDF1DC'], ['major', 'FF8F1D17', 'FFFBE7E5']];
  function stylesXml() {
    const side = ['left', 'right', 'top', 'bottom'].map(s => `<${s} style="thin"><color rgb="FFCBD5CE"/></${s}>`).join('');
    return HEAD + `<styleSheet xmlns="${NS}"><numFmts count="1"><numFmt numFmtId="164" formatCode="yyyy\\-mm\\-dd"/></numFmts>`
      + `<fonts count="${FONTS.length}">${FONTS.map(f => `<font>${f.replace(/(<sz[^>]*>)/, '$1')}<name val="Tahoma"/><family val="2"/></font>`).join('')}</fonts>`
      + `<fills count="${FILLS.length}">${FILLS.map(f => `<fill>${f}</fill>`).join('')}</fills>`
      + `<borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border><border>${side}<diagonal/></border></borders>`
      + `<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="${Object.keys(STYLES).length}">`
      + Object.values(STYLES).map(([f, l, b, n, a]) => `<xf numFmtId="${n}" fontId="${f}" fillId="${l}" borderId="${b}" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyNumberFormat="1" applyAlignment="1"><alignment ${a}/></xf>`).join('')
      + `</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles><dxfs count="${DXF.length}">`
      + DXF.map(([, c, bg]) => `<dxf><font><color rgb="${c}"/></font><fill><patternFill patternType="solid"><fgColor rgb="${bg}"/><bgColor rgb="${bg}"/></patternFill></fill></dxf>`).join('')
      + '</dxfs></styleSheet>';
  }

  function cellXml(c, ref) {
    const s = ` s="${SID[c.s || 'def']}"`;
    if (c.t === 'f') return `<c r="${ref}"${s}><f>${xml(c.f)}</f><v>${c.v}</v></c>`;
    if (c.t === 'n') return `<c r="${ref}"${s}><v>${c.v}</v></c>`;
    if (c.v === '' || c.v === null || c.v === undefined) return `<c r="${ref}"${s}/>`;
    if (c.t === 'd') return `<c r="${ref}"${s}><v>${toSerial(c.v)}</v></c>`;
    return `<c r="${ref}"${s} t="inlineStr"><is><t xml:space="preserve">${cellText(c.v)}</t></is></c>`;
  }
  /** sheet = { name, cols[], rows[][], heights{แถว:pt}, freeze(แถวหัว), filter(ref), merges[], color:{ref, map}, hidden } */
  function sheetXml(sh, active) {
    const rows = sh.rows.map((r, i) => {
      const ht = sh.heights && sh.heights[i + 1];
      return `<row r="${i + 1}"${ht ? ` ht="${ht}" customHeight="1"` : ''}>${r.map((c, j) => c ? cellXml(c, col(j) + (i + 1)) : '').join('')}</row>`;
    }).join('');
    const pane = sh.freeze ? `<pane ySplit="${sh.freeze}" topLeftCell="A${sh.freeze + 1}" activePane="bottomLeft" state="frozen"/>` : '';
    const cf = sh.color ? `<conditionalFormatting sqref="${sh.color.ref}">${DXF.map(([k], i) => sh.color.map[k]
      ? `<cfRule type="cellIs" dxfId="${i}" priority="${i + 1}" operator="equal"><formula>"${xml(sh.color.map[k])}"</formula></cfRule>` : '').join('')}</conditionalFormatting>` : '';
    return HEAD + `<worksheet xmlns="${NS}"><sheetPr><pageSetUpPr fitToPage="1"/></sheetPr><sheetViews><sheetView${active ? ' tabSelected="1"' : ''} showGridLines="0" workbookViewId="0">${pane}</sheetView></sheetViews>`
      + `<sheetFormatPr defaultRowHeight="15"/><cols>${sh.cols.map((w, i) => `<col min="${i + 1}" max="${i + 1}" width="${w}" customWidth="1"/>`).join('')}</cols>`
      + `<sheetData>${rows}</sheetData>${sh.filter ? `<autoFilter ref="${sh.filter}"/>` : ''}`
      + (sh.merges ? `<mergeCells count="${sh.merges.length}">${sh.merges.map(m => `<mergeCell ref="${m}"/>`).join('')}</mergeCells>` : '') + cf
      + `<pageMargins left="0.4" right="0.4" top="0.5" bottom="0.6" header="0.3" footer="0.3"/><pageSetup paperSize="9" orientation="${sh.portrait ? 'portrait' : 'landscape'}" fitToHeight="0"/>`
      + `<headerFooter><oddFooter>&amp;L&amp;A&amp;R&amp;P / &amp;N</oddFooter></headerFooter>`
      + `<ignoredErrors><ignoredError sqref="A1:${col(sh.cols.length - 1)}${sh.rows.length}" numberStoredAsText="1"/></ignoredErrors></worksheet>`;
  }

  async function build(sheets) {
    const zip = new JSZip(), put = (p, s) => zip.file(p, s, { createFolders: false });
    const CT = 'application/vnd.openxmlformats-officedocument.spreadsheetml.';
    put('[Content_Types].xml', HEAD + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
      + `<Override PartName="/xl/workbook.xml" ContentType="${CT}sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="${CT}styles+xml"/>`
      + sheets.map((_, i) => `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="${CT}worksheet+xml"/>`).join('') + '</Types>');
    const REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
    put('_rels/.rels', HEAD + `<Relationships xmlns="${REL}"><Relationship Id="rId1" Type="${NSR}/officeDocument" Target="xl/workbook.xml"/></Relationships>`);
    put('xl/_rels/workbook.xml.rels', HEAD + `<Relationships xmlns="${REL}">${sheets.map((_, i) => `<Relationship Id="rId${i + 1}" Type="${NSR}/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`).join('')}<Relationship Id="rId${sheets.length + 1}" Type="${NSR}/styles" Target="styles.xml"/></Relationships>`);
    const names = sheets.map((s, i) => s.freeze ? `<definedName name="_xlnm.Print_Titles" localSheetId="${i}">'${xml(s.name)}'!$${s.freeze}:$${s.freeze}</definedName>` : '').join('');
    put('xl/workbook.xml', HEAD + `<workbook xmlns="${NS}" xmlns:r="${NSR}"><bookViews><workbookView activeTab="0"/></bookViews><sheets>${sheets.map((s, i) => `<sheet name="${xml(s.name)}" sheetId="${i + 1}"${s.hidden ? ' state="hidden"' : ''} r:id="rId${i + 1}"/>`).join('')}</sheets>${names ? `<definedNames>${names}</definedNames>` : ''}<calcPr fullCalcOnLoad="1"/></workbook>`);
    put('xl/styles.xml', stylesXml());
    sheets.forEach((s, i) => put(`xl/worksheets/sheet${i + 1}.xml`, sheetXml(s, i === 0)));
    return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
  }

  // ---------- อ่าน ----------
  function textOf(si) {
    let s = '';
    for (const ch of si.childNodes) {
      if (ch.localName === 't') s += ch.textContent;
      else if (ch.localName === 'r') for (const t of ch.childNodes) if (t.localName === 't') s += t.textContent;
    }
    return uncell(s);
  }
  /** คืน Map ชื่อ sheet → แถว[][] ของค่าในช่อง (null = ว่าง) */
  async function read(buffer) {
    const zip = await JSZip.loadAsync(buffer, { createFolders: false });
    const doc = async p => zip.file(p) ? new DOMParser().parseFromString(await zip.file(p).async('string'), 'application/xml') : null;
    const wb = await doc('xl/workbook.xml'), rel = await doc('xl/_rels/workbook.xml.rels');
    if (!wb || !rel) throw new Error('ไม่ใช่ไฟล์ .xlsx');
    const target = {};
    for (const r of rel.getElementsByTagName('Relationship')) target[r.getAttribute('Id')] = r.getAttribute('Target');
    const sst = [], ss = await doc('xl/sharedStrings.xml');
    if (ss) for (const si of ss.getElementsByTagNameNS(NS, 'si')) sst.push(textOf(si));
    const out = new Map();
    for (const s of wb.getElementsByTagNameNS(NS, 'sheet')) {
      const t = target[s.getAttributeNS(NSR, 'id')];
      const sheet = t && await doc(t.startsWith('/') ? t.slice(1) : 'xl/' + t.replace(/^\.\//, ''));
      if (!sheet) continue;
      const rows = [];
      for (const c of sheet.getElementsByTagNameNS(NS, 'c')) {
        const m = /^([A-Z]+)(\d+)$/.exec(c.getAttribute('r') || '');
        if (!m) continue;
        let j = 0; for (const ch of m[1]) j = j * 26 + ch.charCodeAt(0) - 64;
        const ty = c.getAttribute('t'); let v = null;
        for (const ch of c.childNodes) {
          if (ch.localName === 'is') v = textOf(ch);
          else if (ch.localName === 'v') { const raw = ch.textContent; v = ty === 's' ? sst[Number(raw)] ?? null : ty === 'str' || ty === 'e' ? raw : ty === 'b' ? raw === '1' : raw === '' ? null : Number(raw); }
        }
        (rows[m[2] - 1] = rows[m[2] - 1] || [])[j - 1] = v;
      }
      out.set(s.getAttribute('name'), Array.from(rows, r => Array.from(r || [], v => v === undefined ? null : v)));
    }
    return out;
  }
  return { build, read, clean, col, toISO };
})();

if (typeof module !== 'undefined') module.exports = Xlsx;
