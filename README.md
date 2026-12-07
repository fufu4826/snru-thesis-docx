# snru-thesis-docx

สกิลสำหรับ AI agent ที่สร้างเล่มโครงงานคอมพิวเตอร์ของ**มหาวิทยาลัยราชภัฏสกลนคร** (คณะวิทยาศาสตร์และเทคโนโลยี) ออกมาเป็นไฟล์ Word และ PDF ที่จัดหน้าเหมือนกัน รูปแบบเล่มวัดจากเล่มที่อาจารย์ที่ปรึกษาอนุมัติจริงและคู่มือการจัดทำโครงงานของคณะ

> ถ้าเป็นมหาวิทยาลัยอื่น หรืออยากได้ผู้ช่วยทำวิจัยครบวงจร ใช้ [thai-thesis-kit](https://github.com/fufu4826/thai-thesis-kit) แทน สกิลนั้นใช้สคริปต์ชุดเดียวกันนี้ แต่ตั้งค่าตามแต่ละมหาวิทยาลัยได้

## ทำอะไรได้บ้าง

- สัมภาษณ์ผู้ใช้ก่อนเริ่ม และทำเล่มเป็น 3 รอบตามที่ส่งจริง คือ เค้าโครง, บทที่ 1-3 และเล่มสมบูรณ์
- สร้างปก ปกในไทยและอังกฤษ หน้าอนุมัติ บทคัดย่อ กิตติกรรมประกาศ สารบัญทั้งสามแบบ บทที่ 1-5 บรรณานุกรม APA ภาคผนวก และประวัติผู้จัดทำ
- `finalize_thesis.py` ใช้ Word ทำ 4 อย่าง: แก้บรรทัดภาษาไทยที่ตัวอักษรถูกยืดห่าง, ใส่หน้า "(ต่อ)", เติมเลขหน้าจริงในสารบัญ และ export PDF แบบฝังฟอนต์
- `check_thesis.py` ตรวจกฎจากคู่มือ 15 ข้อ เช่น ฟอนต์, ขนาด, ตัวหนา, ระยะขอบ, บรรทัดว่าง และเลขหน้า

## ติดตั้ง

Claude Code:
```
git clone https://github.com/fufu4826/snru-thesis-docx ~/.claude/skills/snru-thesis-docx
```

สิ่งที่ต้องมี:
- Windows ที่ติดตั้ง Microsoft Word
- ฟอนต์ TH SarabunPSK
- Python พร้อมแพ็กเกจ `python-docx lxml pymupdf fonttools pillow`

## ใช้งาน

```
python scripts/build_thesis.py content.json thesis.docx
python scripts/finalize_thesis.py thesis.docx --pdf thesis.pdf
python scripts/check_thesis.py thesis.docx thesis.pdf
```

รายละเอียดอยู่ใน [SKILL.md](SKILL.md), [references/content-schema.md](references/content-schema.md) และ [references/format-spec.md](references/format-spec.md)

## หมายเหตุ

- โลโก้ใน `assets/snru_logo.png` เป็นของมหาวิทยาลัยราชภัฏสกลนคร
- ผลลัพธ์ยังต้องให้อาจารย์ที่ปรึกษาตรวจทุกครั้ง

## License

MIT
