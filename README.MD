# 📊 โปรแกรมบัญชีรายรับรายจ่าย (Python + Tkinter)

โปรแกรมบันทึกรายรับ-รายจ่ายฉบับย่อ พัฒนาโดย **tana-pixel**  
สร้างขึ้นเพื่อใช้บันทึกข้อมูลการเงินส่วนตัว และสามารถสรุปรายงานออกมาเป็น **Excel** หรือ **PDF**  
รวมถึงมีกราฟแสดงผลทั้งรายวันและรายเดือน

## 📸 Screenshot ตัวอย่างโปรแกรม

### หน้าแรกโปรแกรม
![หน้าแรกโปรแกรม](screenshot1.png)

### เพิ่มรายการรายรับ-รายจ่าย
![เพิ่มรายการ](screenshot2.png)

### แสดงกราฟสรุป
![กราฟสรุป](screenshot3.png)

### เพิ่มรายการรายรับ-รายจ่าย
![เพิ่มรายการ](screenshot4.png)

### แสดงกราฟสรุป
![กราฟสรุป](screenshot5.png)


---

## ✨ ฟีเจอร์ (Features)

- ✅ เพิ่ม / ลบ / แก้ไข รายการ รายรับ-รายจ่าย  
- ✅ แสดงยอดคงเหลือรวมแบบเรียลไทม์  
- ✅ แสดงกราฟสรุปรายรับ-รายจ่าย  
- ✅ แสดงกราฟสรุปรายเดือน  
- ✅ ส่งออกไฟล์ **Excel (.xlsx)**  
- ✅ ส่งออกไฟล์ **PDF (.pdf)**  

---

## 🛠️ เทคโนโลยีที่ใช้ (Tech Stack)

- **Python** (3.x)
- **Tkinter** (GUI)
- **SQLite** (Database)
- **tkcalendar** (เลือกวันที่)
- **matplotlib** (สร้างกราฟ)
- **openpyxl** (ส่งออก Excel)
- **reportlab** (ส่งออก PDF)

---

## ⚙️ วิธีติดตั้งและใช้งาน (Installation)

```bash
# 1. โคลนโปรเจกต์
git clone https://github.com/tana-pixel/finance-tracker-tkinter.git

# 2. เข้าไปในโฟลเดอร์โปรเจกต์
cd finance-tracker-tkinter

# 3. ติดตั้ง dependencies
pip install -r requirements.txt

# 4. รันโปรแกรม
python finance.py
