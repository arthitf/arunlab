# ระบบตรวจอัตโนมัติ (tools/check_repo.py)

รันเอง: `python tools/check_repo.py` · CI รันให้ทุกครั้งที่ push / เปิด PR (Repo checks)
ตรวจก่อน push ในเครื่อง (ไม่บังคับ): `git config core.hooksPath tools/hooks`

| กฎ | กันความผิดพลาดที่เคยเกิด |
|---|---|
| เลขรุ่น | เลขรุ่นไม่ตรงกันระหว่างโปรแกรม, version_info.txt, setup.iss, README, คู่มือ, ประวัติรุ่น |
| หน้าเว็บ | แก้คู่มือแล้วลืมรัน tools/build_site.py |
| ลิงก์ในเว็บ | ลิงก์/รูปในเว็บและคู่มือชี้ไปไฟล์ที่ไม่มี |
| Microsoft Store | ลิงก์ Store หายจากกล่องดาวน์โหลดหรือหน้าแรก |
| เครื่องหมายการค้า | ใช้ "OpenThai" เป็นชื่อโปรแกรมเรา (เป็นเครื่องหมายการค้าของ iApp) |
| คำที่ใช้ | ใช้ "เลขเฉพาะ" (ยกเว้นบรรทัดที่ติด `term-ok` เช่นรายชื่อหัวคอลัมน์ที่ต้องจับคู่) |
| ข้อมูลส่วนบุคคล | เลข 13 หลักที่ผ่านหลักตรวจสอบ, เบอร์มือถือ, อีเมลเต็มในหน้าเว็บ |
| ข้อมูลแฝงในไฟล์/รูป | Office/PDF มี Title/Company/Last saved by; รูปมี EXIF/ข้อความแฝง |
| ภาพหน้า Store | ภาพเล็กกว่า 1366×768 |
| Python | ตัวแปรที่ไม่ได้ประกาศ (เช่น ใช้ `e` ใน lambda หลังจบ except) |
| ข้อความบน Windows CI | print ภาษาไทยในสคริปต์ที่รันบน Windows CI (console cp1252 พัง) |
| GitHub Actions | YAML พัง, ขาดขั้นตอน selftest / ติดตั้ง MSIX จริง |
| MSIX Identity | ชื่อ Identity/Publisher ไม่ตรง Partner Center, manifest ผิด, เลขรุ่นไม่ใช่ 4 ส่วน |
| MSIX payload | ลืมลบ [Content_Types].xml (MakeAppx 0x8007007b) |

เจอความผิดพลาดใหม่ → เพิ่มฟังก์ชัน `check_*` พร้อมบรรทัด "ที่มา:" แล้วใส่ใน `CHECKS`
