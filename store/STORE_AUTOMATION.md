# ส่งรุ่นใหม่ขึ้น Microsoft Store อัตโนมัติ

เมื่อแก้เลขรุ่นของโปรแกรมแล้วรวมเข้า main ระบบจะ build และออก Release ให้ตามเดิม
งาน `store` ใน workflow ของแต่ละโปรแกรม (build.yml, build-transcribe.yml, build-merge.yml) จะส่งไฟล์ .msix ของรุ่นนั้นขึ้น Partner Center ต่อให้เอง ไม่ต้องลากไฟล์เอง

| โปรแกรม | Store ID |
| --- | --- |
| Arunlab Merge | 9NL2BDWVLC0W |
| Arunlab OCR | 9NMNVVN8QCGR |
| Arunlab Transcribe | 9NR1QRKDP043 |

- ค่าเริ่มต้น: ระบบสร้างรอบอัปเดตแบบร่าง (draft) พร้อมไฟล์ใหม่ แล้วรอให้กด Submit for certification เองใน Partner Center
- ถ้าต้องการให้ส่งตรวจเลย ให้ตั้ง Variable `STORE_AUTO_SUBMIT` = `true` (GitHub → Settings → Secrets and variables → Actions → Variables)
- ถ้ายังไม่ได้ตั้ง Secrets ระบบจะข้ามขั้นนี้ ไม่ทำให้ build ล้ม
- ข้อจำกัดของ Microsoft: ใช้ได้กับแอปฟรี และแอปต้องเคยผ่านการตรวจขึ้น Store แล้วอย่างน้อย 1 ครั้ง

## ตั้งค่าครั้งเดียว

### 1. ผูก Microsoft Entra ID กับบัญชี Partner Center
บัญชี Partner Center ตอนนี้เข้าด้วยบัญชี Microsoft ส่วนตัว และยังไม่มี Entra ID (tenant) ผูกไว้
1. Partner Center → ⚙ Account settings → **Tenants** → **Create Microsoft Entra ID**
2. หน้า signup.microsoft.com จะให้กรอกชื่อ อีเมล ชื่อโดเมน (เช่น `arunlab.onmicrosoft.com`) และตั้งชื่อผู้ใช้กับรหัสผ่านของผู้ดูแล (global admin) — ฟรี ไม่มีค่าใช้จ่าย
3. กลับมา Partner Center แล้วเข้าระบบด้วยบัญชีผู้ดูแลที่เพิ่งสร้าง เพื่อยืนยันการผูก

### 2. สร้างแอปสำหรับ GitHub Actions
1. Partner Center → Account settings → **User management** → แท็บ **Microsoft Entra applications** → **Create Microsoft Entra application**
2. ตั้งชื่อ เช่น `arunlab-github-actions` เลือกบทบาท **Manager** (หรือ Developer) แล้วบันทึก
3. ในหน้าของแอปนั้นจะเห็น **Tenant ID** และ **Client ID** กด **Add new key** แล้วคัดลอก **Key** (Client secret) เก็บไว้ทันที — หน้าเว็บแสดงค่านี้ครั้งเดียว
4. **Seller ID** อยู่ที่ Account settings → Legal info (หรือ Account settings → Organization profile)

### 3. ใส่ค่าใน GitHub
GitHub → repo arthitf/arunlab → Settings → Secrets and variables → Actions → **New repository secret** ใส่ 4 ค่า

| ชื่อ Secret | ค่า |
| --- | --- |
| `PARTNER_CENTER_TENANT_ID` | Tenant ID |
| `PARTNER_CENTER_SELLER_ID` | Seller ID |
| `PARTNER_CENTER_CLIENT_ID` | Client ID |
| `PARTNER_CENTER_CLIENT_SECRET` | Key (Client secret) |

### 4. ทดสอบการเชื่อมต่อ
GitHub → Actions → **Check Microsoft Store connection** → Run workflow
ถ้าขึ้นรายชื่อแอปทั้ง 3 ตัว แปลว่าใช้ได้ (ขั้นนี้อ่านอย่างเดียว ไม่ส่งอะไรขึ้น Store)

## หมายเหตุความปลอดภัย
- Client secret ใช้แก้ไขรายการแอปใน Partner Center ได้ เก็บไว้ใน GitHub Secrets เท่านั้น อย่าใส่ในไฟล์ใน repo
- Key มีวันหมดอายุ (ปกติ 1–2 ปี) หมดอายุแล้วสร้างใหม่ในหน้าเดิม แล้วแก้ Secret `PARTNER_CENTER_CLIENT_SECRET`
- ถ้าเลิกใช้ ลบแอปในหน้า Microsoft Entra applications ได้ทันที
