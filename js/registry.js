/*
 * registry.js — ทะเบียนมาตรฐานที่แอปรองรับ
 *
 * แต่ละมาตรฐานเป็นไฟล์ของตัวเองใน standards/ และประกาศเองว่ามีส่วนไหนบ้าง (sections)
 * แอปแสดงเฉพาะส่วนที่ประกาศไว้ จึงไม่มีโค้ดแบบ "ถ้าเป็นมาตรฐาน X ให้ซ่อน Y"
 *
 *   sections[]  = { id, label, sheet, applicability, groups[] }
 *                 sheet         = ชื่อ sheet ใน Excel
 *                 applicability = ต้องเลือกว่าใช้หรือไม่ใช้ และผูกกับ control ขององค์กรได้ (เช่น Annex A)
 *   groups[]    = { code, items[] }
 *   items[]     = { no, ask?, look[]? }                no = เลขข้อ, ask/look = ข้อความที่ผู้ทำแอปเขียนเอง
 */
'use strict';

const Registry = (() => {
  const all = new Map();
  function add(std) {
    if (all.has(std.id)) throw new Error('มาตรฐานซ้ำ: ' + std.id);
    const items = new Map();
    for (const s of std.sections) for (const g of s.groups) for (const it of g.items) {
      const key = std.id + ':' + it.no;
      if (items.has(key)) throw new Error('เลขข้อซ้ำ: ' + key);
      items.set(key, { ...it, key, section: s, group: g });
    }
    all.set(std.id, { ...std, items });
  }
  return { add, get: id => all.get(id) || null, list: () => [...all.values()] };
})();

if (typeof module !== 'undefined') module.exports = Registry;
