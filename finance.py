import tkinter as tk
from tkinter import ttk, messagebox
from tkcalendar import DateEntry
import sqlite3
import matplotlib.pyplot as plt
from openpyxl import Workbook
from reportlab.lib.pagesizes import A4
from reportlab.pdfgen import canvas
from datetime import datetime
import matplotlib
matplotlib.rcParams['font.family'] = 'Tahoma'   # หรือ 'TH SaraNbun ew'

# ---------------- UI Root ----------------
root = tk.Tk()
root.geometry("1000x550")
root.title("โปรแกรมบัญชีรายรับรายจ่าย ฉบับย่อ  By tana pittayatanadol [tana.pittayatanadol@gmail.com]")

# ---------------- Database ----------------
conn = sqlite3.connect("finance.db")
c = conn.cursor()
c.execute("""CREATE TABLE IF NOT EXISTS transactions (
                id INTEGER PRIMARY KEY,
                date TEXT,
                type TEXT,
                amount REAL,
                description TEXT
            )""")
conn.commit()

# ---------------- Variables ----------------
date_var = tk.StringVar()
type_var = tk.StringVar(value="รายรับ")
amount_var = tk.StringVar()
desc_var = tk.StringVar()
balance_var = tk.StringVar(value="0.00 บาท")

# ---------------- Functions ----------------
def add_transaction():
    t_date = date_var.get()
    t_type = type_var.get()
    t_amount = amount_var.get().strip()
    t_desc = desc_var.get()

    try:
        amount_value = float(t_amount.replace(",", ""))
    except ValueError:
        messagebox.showerror("Error", "กรุณากรอกจำนวนเงินที่ถูกต้อง")
        return

    c.execute("INSERT INTO transactions (date, type, amount, description) VALUES (?, ?, ?, ?)",
              (t_date, t_type, amount_value, t_desc))
    conn.commit()

    amount_var.set("")
    desc_var.set("")
    load_data()

def load_data():
    for row in tree.get_children():
        tree.delete(row)

    c.execute("SELECT * FROM transactions ORDER BY id")
    rows = c.fetchall()
    balance = 0
    for r in rows:
        tree.insert("", "end", values=r[1:])
        if r[2] == "รายรับ":
            balance += float(r[3])
        else:
            balance -= float(r[3])
    balance_var.set(f"{balance:.2f} บาท")

def delete_transaction():
    selected_item = tree.selection()
    if not selected_item:
        messagebox.showwarning("Warning", "กรุณาเลือกข้อมูลที่ต้องการลบ")
        return

    values = tree.item(selected_item)["values"]
    t_date, t_type, t_amount, t_desc = values

    c.execute("DELETE FROM transactions WHERE date=? AND type=? AND amount=? AND description=?",
              (t_date, t_type, t_amount, t_desc))
    conn.commit()
    load_data()
    messagebox.showinfo("Info", "ลบข้อมูลเรียบร้อยแล้ว")

def edit_transaction():
    selected_item = tree.selection()
    if not selected_item:
        messagebox.showwarning("Warning", "กรุณาเลือกข้อมูลที่ต้องการแก้ไข")
        return

    values = tree.item(selected_item)["values"]
    t_date, t_type, t_amount, t_desc = values

    date_var.set(t_date)
    type_var.set(t_type)
    amount_var.set(str(t_amount))
    desc_var.set(t_desc)

    c.execute("DELETE FROM transactions WHERE date=? AND type=? AND amount=? AND description=?",
              (t_date, t_type, t_amount, t_desc))
    conn.commit()
    load_data()
    messagebox.showinfo("Info", "แก้ไขข้อมูลแล้ว กดบันทึกใหม่เพื่อยืนยัน")

def show_graph():
    c.execute("SELECT type, SUM(amount) FROM transactions GROUP BY type")
    data = c.fetchall()
    if not data:
        messagebox.showinfo("Info", "ยังไม่มีข้อมูลสำหรับสร้างกราฟ")
        return

    labels = [d[0] for d in data]
    amounts = [d[1] for d in data]

    plt.figure(figsize=(6,6))
    plt.pie(amounts, labels=labels, autopct="%1.1f%%", startangle=90)
    plt.title("สรุปรายรับ-รายจ่าย")
    plt.show()

def show_graph_monthly():
    c.execute("SELECT strftime('%Y-%m', date) as month, type, SUM(amount) FROM transactions GROUP BY month, type")
    data = c.fetchall()
    if not data:
        messagebox.showinfo("Info", "ยังไม่มีข้อมูลสำหรับสร้างกราฟ")
        return

    months = sorted(list(set([d[0] for d in data])))
    income = []
    expense = []

    for m in months:
        inc = 0
        exp = 0
        for d in data:
            if d[0] == m:
                if d[1] == "รายรับ":
                    inc = d[2]
                else:
                    exp = d[2]
        income.append(inc)
        expense.append(exp)

    x = range(len(months))
    plt.figure(figsize=(8,5))
    plt.bar(x, income, width=0.4, label="รายรับ", color='green')
    plt.bar([i+0.4 for i in x], expense, width=0.4, label="รายจ่าย", color='red')
    plt.xticks([i+0.2 for i in x], months, rotation=45)
    plt.ylabel("จำนวนเงิน (บาท)")
    plt.title("สรุปรายรับ-รายจ่ายรายเดือน")
    plt.legend()
    plt.tight_layout()
    plt.show()

def export_to_excel():
    c.execute("SELECT * FROM transactions ORDER BY id")
    rows = c.fetchall()
    if not rows:
        messagebox.showinfo("Info", "ยังไม่มีข้อมูลสำหรับส่งออก")
        return

    wb = Workbook()
    ws = wb.active
    ws.title = "รายงานบัญชี"
    ws.append(["วันที่", "ประเภท", "จำนวนเงิน", "รายละเอียด"])

    for r in rows:
        ws.append([r[1], r[2], r[3], r[4]])

    filename = f"รายงานบัญชี_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    wb.save(filename)
    messagebox.showinfo("Success", f"บันทึกไฟล์ Excel เรียบร้อย: {filename}")

def export_to_pdf():
    c.execute("SELECT * FROM transactions ORDER BY id")
    rows = c.fetchall()
    if not rows:
        messagebox.showinfo("Info", "ยังไม่มีข้อมูลสำหรับส่งออก")
        return

    filename = f"รายงานบัญชี_{datetime.now().strftime('%Y%m%d_%H%M%S')}.pdf"
    pdf = canvas.Canvas(filename, pagesize=A4)
    pdf.setFont("Helvetica", 12)
    pdf.drawString(50, 800, "รายงานบัญชีรายรับ-รายจ่าย")

    y = 770
    pdf.drawString(50, y, "วันที่")
    pdf.drawString(150, y, "ประเภท")
    pdf.drawString(250, y, "จำนวนเงิน")
    pdf.drawString(350, y, "รายละเอียด")

    for r in rows:
        y -= 20
        pdf.drawString(50, y, r[1])
        pdf.drawString(150, y, r[2])
        pdf.drawString(250, y, str(r[3]))
        pdf.drawString(350, y, r[4])
        if y < 50:
            pdf.showPage()
            y = 800

    pdf.save()
    messagebox.showinfo("Success", f"บันทึกไฟล์ PDF เรียบร้อย: {filename}")

# ---------------- UI Layout ----------------
frame = tk.Frame(root)
frame.pack(pady=10, padx=10, fill="x")

tk.Label(frame, text="วันที่:").grid(row=0, column=0, padx=5)
date_entry = DateEntry(frame, textvariable=date_var, date_pattern='yyyy-mm-dd', width=12)
date_entry.grid(row=0, column=1, padx=5)

tk.Label(frame, text="ประเภท:").grid(row=0, column=2, padx=5)
ttk.Combobox(frame, textvariable=type_var, values=["รายรับ", "รายจ่าย"], width=10).grid(row=0, column=3, padx=5)

tk.Label(frame, text="จำนวนเงิน:").grid(row=0, column=4, padx=5)
tk.Entry(frame, textvariable=amount_var, width=15).grid(row=0, column=5, padx=5)

tk.Label(frame, text="รายละเอียด:").grid(row=0, column=6, padx=5)
tk.Entry(frame, textvariable=desc_var, width=25).grid(row=0, column=7, padx=5)

tk.Button(frame, text="บันทึก", command=add_transaction, bg="#4CAF50", fg="white").grid(row=0, column=8, padx=5)
tk.Button(frame, text="แก้ไข", command=edit_transaction, bg="#FFC107", fg="black").grid(row=0, column=9, padx=5)
tk.Button(frame, text="ลบ", command=delete_transaction, bg="#F44336", fg="white").grid(row=0, column=10, padx=5)

columns = ("date", "type", "amount", "desc")
tree = ttk.Treeview(root, columns=columns, show="headings", height=15)
tree.heading("date", text="วันที่")
tree.heading("type", text="ประเภท")
tree.heading("amount", text="จำนวนเงิน")
tree.heading("desc", text="รายละเอียด")
tree.column("date", width=100)
tree.column("type", width=100)
tree.column("amount", width=100)
tree.column("desc", width=400)
tree.pack(pady=10, padx=10, fill="x")

tk.Label(root, text="ยอดคงเหลือ:", font=("Arial", 12, "bold")).pack()
tk.Label(root, textvariable=balance_var, font=("Arial", 16, "bold"), fg="blue").pack()

btn_frame = tk.Frame(root)
btn_frame.pack(pady=10)
tk.Button(btn_frame, text="ดูกราฟสรุป", command=show_graph, bg="#2196F3", fg="white", width=15).grid(row=0, column=0, padx=5)
tk.Button(btn_frame, text="ดูกราฟรายเดือน", command=show_graph_monthly, bg="#9C27B0", fg="white", width=15).grid(row=0, column=1, padx=5)
tk.Button(btn_frame, text="ส่งออก Excel", command=export_to_excel, bg="#009688", fg="white", width=15).grid(row=0, column=2, padx=5)
tk.Button(btn_frame, text="ส่งออก PDF", command=export_to_pdf, bg="#795548", fg="white", width=15).grid(row=0, column=3, padx=5)

load_data()
root.mainloop()
