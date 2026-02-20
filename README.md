# 🛡️ Ransomware Simulation — Web Control Panel
## [TRAINING ONLY] เข้าถึงได้เฉพาะ localhost

---

## 📁 โครงสร้างไฟล์

```
ransomware_web/
├── app.py               ← Flask Server (รันตัวนี้)
├── requirements.txt
└── templates/
    └── index.html       ← หน้า Control Panel
```

---

## 🚀 วิธีติดตั้งและรัน

### 1. ติดตั้ง Python (ถ้ายังไม่มี)
https://www.python.org/downloads/

### 2. ติดตั้ง Flask
```bash
pip install flask
```
หรือ
```bash
pip install -r requirements.txt
```

### 3. รัน Server
```bash
python app.py
```

### 4. เปิดเบราว์เซอร์
```
http://localhost:5000
```

---

## 🖥️ วิธีใช้งาน Control Panel

1. **กำหนด Target Folder** — ใส่ path โฟลเดอร์ที่ต้องการใช้จำลอง
2. **Generate Dummy Files** — สร้างไฟล์ปลอม 17 ไฟล์ ใน 5 โฟลเดอร์
3. **Simulate Encrypt** — เปลี่ยนนามสกุลเป็น `.CRYPTD` + สร้าง README ปลอม
4. **ให้ทีม Incident Response ทดสอบ**
5. **Restore Files** — กู้คืนไฟล์ทั้งหมดกลับมา

Log ทุกขั้นตอนแสดงแบบ Real-time ในหน้าเว็บ

---

## 🔒 Security

- Server bind เฉพาะ `127.0.0.1` — ไม่มีทางเข้าถึงจากภายนอกได้
- มี middleware ตรวจสอบ IP ทุก Request — reject ทันทีหาก IP ไม่ใช่ localhost
- ไม่มีการ Authentication เพิ่มเติม (ออกแบบสำหรับ localhost เท่านั้น)

---

## ⚠️ ข้อควรระวัง

- ตรวจสอบ Target Folder ให้ถูกต้องก่อนกด Simulate Encrypt ทุกครั้ง
- ไม่มีการเข้ารหัสจริง — แค่เปลี่ยนนามสกุลไฟล์
- กู้คืนได้ 100% ด้วยปุ่ม Restore Files
