MYSTICAL BEASTS ALLIANCE — MAGIZOOLOGY AMBER & GOLD

การติดตั้ง
1. สำรอง index.html เดิมใน repository ก่อน
2. นำ index.html ในชุดนี้ไปแทนไฟล์เดิม แล้ว Commit / Push ไปยัง GitHub Pages
3. ไม่ต้องนำ Code.gs ไป Deploy ใหม่ หากต้องการเปลี่ยนเฉพาะธีม
4. ภาพประกอบฝังอยู่ใน HTML แล้ว ไม่ต้องอัปโหลดไฟล์รูปเพิ่ม

การเปลี่ยนแปลง
- ปรับ CSS ทุกหน้าสู่โทน espresso / amber / gold, ปรับ typography, cards, forms, modal, doors, fermentation, encyclopedia, admin และ controls
- ปรับหน้า Home ให้ใช้ส่วนภาพสัตว์และป่าจากภาพอ้างอิง โดยไม่ใช้ข้อความตารางเรียน
- ลบลิงก์ styles.css เดิมที่ไม่มีไฟล์ดังกล่าวอยู่ในไฟล์ RAR; CSS ที่ใช้ทั้งหมดอยู่ใน index.html
- ปรับการจัดวางหน้าจอมือถือและเมนูให้มองเห็นครบ
- JavaScript เดิมทั้งหมดและไฟล์อื่นเดิมทุกไฟล์ไม่เปลี่ยนแปลง

การทดสอบ
- Chromium 1440x1000 และ 390x844 โดยจำลองผลตอบกลับ CSV ของ Google Sheets
- เปิด 10 หน้าหลัก, TEAM/VIVARIUM gates และ target picker ได้ ไม่พบ JavaScript error หรือ horizontal page overflow
- ไม่มีการส่ง POST ไปยังระบบจริง ยังไม่ได้ทดสอบสิทธิ์ / การบันทึกใน Deployment จริง
- ฟอนต์ Google Fonts เป็นทรัพยากรออนไลน์ มีฟอนต์สำรองหากโหลดไม่ได้
- ธีมนี้ไม่ได้แก้ข้อผิดพลาดเดิมด้านธุรกรรมฐานข้อมูลและความปลอดภัย Admin
