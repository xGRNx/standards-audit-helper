# Changelog

## 0.1.0-beta.3 — 2026-12-26

รุ่นแรกที่เผยแพร่ beta.1 และ beta.2 เป็นรุ่นทดสอบที่ไม่ได้เผยแพร่ / First public version. beta.1 and beta.2 were test versions and were not published.

### ไทย
- เพิ่มคำถามพื้นฐานและตัวอย่างสิ่งที่อาจขอดูของ Annex A ครบ 93 ข้อ เขียนขึ้นเองจากสถานการณ์ที่ผู้ตรวจเจอ
- เขียนคำถามของ clause ใหม่ 15 ข้อ ให้ตรงประเด็นและอ่านง่ายขึ้น
- Annex A: บอกได้ว่านำไปใช้แล้วหรือยัง และเตือนเมื่อเลือกใช้แต่ไม่มีเหตุผล
- ไฟล์งานจาก beta.1 และ beta.2 เปิดได้ตามปกติ แต่ไฟล์จากรุ่นนี้เปิดในรุ่นก่อนไม่ได้

### English
- Added prompts and examples of what to ask for on all 93 Annex A items, written from situations auditors meet
- Rewrote 15 clause prompts to be clearer and more to the point
- Annex A: record whether each item is implemented, and get a reminder when an applicable item has no reason
- Files from beta.1 and beta.2 still open, but files from this version do not open in earlier ones

## 0.1.0-beta.2 — 2026-12-26

### ไทย
- เพิ่ม Annex A ครบ 93 ข้อ เดินตามเลขข้อ เลือกว่าใช้หรือไม่ใช้ แล้วชี้ไปที่ control ขององค์กร (รุ่นนี้มีเฉพาะเลขข้อ ยังไม่มีคำถามพื้นฐาน)
- เพิ่มทะเบียน control ขององค์กร หนึ่ง control ผูกได้หลายข้อ ใช้หลักฐานร่วมกันได้ แต่ให้ผลแยกทีละข้อ
- control ที่องค์กรตั้งเองและไม่ผูกกับข้อใด มีที่ให้ผลของตัวเอง
- เพิ่มผล "ไม่อยู่ในรอบนี้" ซึ่งต้องมีเหตุผล
- เปิดชุดคำถามของตัวเองจาก Excel มาดูประกอบได้ โดยไม่ถูกบันทึกลงไฟล์งาน
- เปลี่ยนช่อง "ข้อความขององค์กร" เป็น "เกณฑ์ขององค์กร"
- ไฟล์งานจาก beta.1 เปิดได้ตามปกติ แต่ไฟล์จากรุ่นนี้เปิดใน beta.1 ไม่ได้

### English
- Added all 93 Annex A items. Work through them by number, mark each as applicable or not, and point to your own controls (numbers only in this version, no built-in prompts yet)
- Added a register of your organization's controls. One control can cover several items and share its evidence, but every item gets its own result
- Controls that map to no Annex A item have their own place for a result
- Added a "not in this round" result, which needs a reason
- Open your own question pack from Excel for reference. It is never saved into the audit file
- Renamed the organization text field to "organization's criteria"
- Files from beta.1 still open, but files from this version do not open in beta.1

## 0.1.0-beta.1 — 2026-12-26

### ไทย
รุ่นทดลองรุ่นแรก ให้ลองด้วยข้อมูลสมมติก่อนใช้กับงานจริง
- Checklist ของ ISO/IEC 27001:2022 clause 4–10 รวม 30 ข้อ แสดงเฉพาะเลขข้อกับคำถามที่เขียนเอง
- ให้ผลได้ 4 แบบ: สอดคล้อง, OFI, Minor NC, Major NC และเพิ่ม finding จากแต่ละข้อได้
- บันทึกเป็น Excel แล้วเปิดกลับมาทำต่อได้ โดยไม่ต้องเก็บ JSON
- ทุกไฟล์ระบุมาตรฐานและฉบับปีไว้ ถ้าไม่ใช่ไฟล์ของแอปหรือข้อมูลไม่ครบจะไม่เปิด
- เตือนเมื่อมีคนแก้ในตาราง Excel โดยตรง
- หน้าตรวจทานบอกข้อมูลที่ขัดกันหรือยังไม่ครบ

### English
First beta. Please try it with made-up data before using it for real work.
- Checklist for ISO/IEC 27001:2022 clauses 4–10 (30 items), showing clause numbers with originally written prompts only
- Four results: conforming, OFI, minor NC and major NC, with findings linked to each item
- Save as Excel and open it again to continue, with no separate JSON needed
- Every file records its standard and edition. Files from elsewhere, or with missing data, are not opened
- Warns when someone has edited the Excel tables directly
- Review page lists conflicting and missing information
- The interface is in Thai only for now
