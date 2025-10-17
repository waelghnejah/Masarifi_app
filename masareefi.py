import tkinter as tk
from tkinter import messagebox
from datetime import datetime
import csv, os
from openpyxl import Workbook
from openpyxl.styles import Font
from collections import defaultdict
import matplotlib.pyplot as plt

root = tk.Tk()
root.title("مصاريفي – Wael_Liza Edition")
root.geometry("800x600")

YELLOW = "#FFD700"
WHITE = "#FFFFFF"
BLACK = "#000000"
FILENAME = "masareefi_log.csv"
purchases = []
def load_data():
    if os.path.exists(FILENAME):
        with open(FILENAME, newline="", encoding="utf-8") as f:
            reader = csv.DictReader(f)
            for row in reader:
                purchases.append({
                    "date": datetime.strptime(row["date"], "%Y-%m-%d").date(),
                    "month": row["month"],
                    "year": int(row["year"]),
                    "item": row["item"],
                    "qty_text": row["qty_text"],
                    "units": int(row["units"]),
                    "price": float(row["price"]),
                    "total": float(row["total"])
                })

def save_data():
    with open(FILENAME, "w", newline="", encoding="utf-8") as f:
        fieldnames = ["date","month","year","item","qty_text","units","price","total"]
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        writer.writeheader()
        for p in purchases:
            writer.writerow(p)
def show_popup(msg, title="معلومة"):
    popup = tk.Toplevel(root)
    popup.configure(bg=YELLOW)
    popup.title(title)
    tk.Label(popup, text=msg, bg=YELLOW, fg=BLACK).pack(padx=20, pady=20)
    tk.Button(popup, text="موافق", command=popup.destroy,
              bg=WHITE, fg=BLACK, activebackground=YELLOW).pack(pady=10)
def add_purchase():
    item = entry_item.get()
    qty_text = entry_qty.get().strip()
    if not qty_text:
        show_popup("يرجى إدخال الكمية مع وحدة القياس", "تنبيه")
        return

    try:
        units = int(''.join(filter(str.isdigit, qty_text.split()[0])))
        price = float(entry_price.get())
    except ValueError:
        show_popup("الكمية يجب أن تبدأ برقم والسعر يجب أن يكون رقمًا", "خطأ")
        return


    total = units * price
    today = datetime.now()
    entry = {
        "date": today.date(),
        "month": today.strftime("%Y-%m"),
        "year": today.year,
        "item": item,
        "qty_text": qty_text,
        "units": units,
        "price": price,
        "total": total
    }
    purchases.append(entry)
    save_data()

    last_entry_label.config(text=f"✅ {item} {qty_text} بسعر {total:.0f} ل.س")

    entry_item.delete(0, tk.END)
    entry_qty.delete(0, tk.END)
    entry_price.delete(0, tk.END)
def show_item_report():
    def generate_report():
        item_name = entry_item_name.get()
        if not item_name:
            show_popup("يرجى إدخال اسم المادة", "تنبيه")
            return

        month = datetime.now().strftime("%Y-%m")
        total_units = 0
        total_cost = 0

        for p in purchases:
            if p["month"] == month and p["item"] == item_name:
                total_units += p["units"]
                total_cost += p["total"]

        if total_units == 0:
            show_popup(f"لا يوجد مشتريات لمادة '{item_name}' هذا الشهر.", "نتيجة")
        else:
            show_popup(f"📦 المادة: {item_name}\n📅 الشهر: {month}\n🔢 الكمية: {total_units}\n💰 التكلفة: {total_cost} ل.س", "تقرير المادة")

    def export_report():
        item_name = entry_item_name.get()
        if not item_name:
            show_popup("يرجى إدخال اسم المادة أولاً", "تنبيه")
            return

        month = datetime.now().strftime("%Y-%m")
        total_units = 0
        total_cost = 0

        for p in purchases:
            if p["month"] == month and p["item"] == item_name:
                total_units += p["units"]
                total_cost += p["total"]

        if total_units == 0:
            show_popup(f"لا يوجد مشتريات لمادة '{item_name}' هذا الشهر.", "نتيجة")
            return

        wb = Workbook()
        ws = wb.active
        ws.title = "تقرير مادة"
        ws.append(["المادة", "الشهر", "إجمالي الكمية", "إجمالي التكلفة"])
        ws.append([item_name, month, total_units, total_cost])
        for cell in ws[1]:
            cell.font = Font(bold=True)

        filename = f"{item_name}_{month}.xlsx"
        try:
            wb.save(filename)
            show_popup(f"✅ تم حفظ الملف باسم '{filename}'\n📂 سيتم فتحه الآن...", "نجاح")
            os.startfile(filename)
        except Exception as e:
            show_popup(f"حدث خطأ أثناء الحفظ:\n{e}", "خطأ")

    report_win = tk.Toplevel(root)
    report_win.title("تقرير مادة")
    report_win.configure(bg=YELLOW)

    tk.Label(report_win, text="أدخل اسم المادة:", bg=YELLOW, fg=BLACK).pack(pady=10)
    entry_item_name = tk.Entry(report_win, width=30, bg=WHITE, fg=BLACK)
    entry_item_name.pack(pady=5)

    tk.Button(report_win, text="عرض التقرير", command=generate_report,
              bg=WHITE, fg=BLACK, activebackground=YELLOW).pack(pady=5)

    tk.Button(report_win, text="📤 تصدير إلى Excel", command=export_report,
              bg=WHITE, fg=BLACK, activebackground=YELLOW).pack(pady=5)
    
def show_all_items():
    materials = [
        "بنزين", "اجبان", "حلويات", "موالح", "خضرة", "تصليح موتور", "زيت موتور", "اكسسوارات موتور",
        "خبز", "مدرسة", "مصروف ولاد", "واجبات", "اكلات طيبة", "فواتير كهرباء", "فواتير ماء",
        "فواتير هاتف", "رصيد موبايل", "مصروف سفر", "متفرقات", "البسة", "مصروف غالي"
    ]

    win = tk.Toplevel(root)
    win.title("📋 جدول المواد")
    win.configure(bg=YELLOW)

    tk.Label(win, text="اختر مادة لإدراجها:", bg=YELLOW, fg=BLACK, font=("Arial", 12)).pack(pady=10)

    for mat in materials:
        tk.Button(win, text=mat, command=lambda m=mat: insert_material(m, win),
                  bg=WHITE, fg=BLACK, activebackground=YELLOW, width=30).pack(pady=2)

def insert_material(name, window):
    entry_item.delete(0, tk.END)
    entry_item.insert(0, name)
    window.destroy()  # يغلق النافذة تلقائيًا

def show_monthly_stats():
    monthly_totals = defaultdict(float)
    for p in purchases:
        monthly_totals[p["month"]] += p["total"]

    if not monthly_totals:
        show_popup("لا يوجد بيانات لعرض الإحصائيات.", "تنبيه")
        return

    months = sorted(monthly_totals.keys())
    totals = [monthly_totals[m] for m in months]

    plt.figure(figsize=(8, 4))
    plt.bar(months, totals, color="#FFD700")
    plt.title(" المصاريف الشهرية")
    plt.xlabel("الشهر")
    plt.ylabel("إجمالي المصاريف (ل.س)")
    plt.xticks(rotation=45)
    plt.tight_layout()
    plt.show()
def show_monthly_summary():
    monthly_totals = defaultdict(float)
    for p in purchases:
        monthly_totals[p["month"]] += p["total"]

    win = tk.Toplevel(root)
    win.title("📊 إحصائيات شهرية")
    win.configure(bg=YELLOW)

    text = tk.Text(win, width=50, height=20, bg=WHITE, fg=BLACK)
    text.pack(padx=10, pady=10)

    if not monthly_totals:
        text.insert(tk.END, "لا يوجد بيانات لعرض الإحصائيات.\n")
        return

    text.insert(tk.END, "📊 إجمالي المصاريف لكل شهر:\n\n")
    for month in sorted(monthly_totals.keys()):
        total = monthly_totals[month]
        text.insert(tk.END, f"- {month}: {total:.0f} ل.س\n")
        
def show_yearly_stats():
    yearly_totals = defaultdict(float)
    for p in purchases:
        yearly_totals[p["year"]] += p["total"]

    if not yearly_totals:
        show_popup("لا يوجد بيانات لعرض الإحصائيات.", "تنبيه")
        return

    years = sorted(yearly_totals.keys())
    totals = [yearly_totals[y] for y in years]

    plt.figure(figsize=(6, 4))
    plt.bar(years, totals, color="#FFA500")
    plt.title(" المصاريف السنوية")
    plt.xlabel("السنة")
    plt.ylabel("إجمالي المصاريف (ل.س)")
    plt.tight_layout()
    plt.show()
def clear_all_data():
    answer = messagebox.askyesno("تحذير", "⚠️ سيتم مسح جميع بياناتك! هل أنت متأكد؟")
    if answer:
        global purchases
        purchases = []
        save_data()  # إذا عندك دالة حفظ، فرّغ الملف
        show_popup("تم مسح جميع البيانات بنجاح.", "تم")

#def show_monthly_stats():
 #   show_popup("📊 ميزة الإحصائيات قيد التطوير! قريبًا ستظهر رسوم بيانية ومقارنات بين الأشهر.", "إحصائيات")
def share_monthly_summary_whatsapp():
    show_popup("📤 ميزة المشاركة عبر واتساب قيد التطوير! قريبًا سترسل ملخص الشهر بضغطة واحدة.", "مشاركة")
main_frame = tk.Frame(root, bg=YELLOW)
main_frame.pack(side="left", fill="both", expand=True, padx=10, pady=10)

tk.Label(main_frame, text="اسم الغرض:", bg=YELLOW, fg=BLACK).grid(row=0, column=0, sticky="w")
entry_item = tk.Entry(main_frame, width=30, bg=WHITE, fg=BLACK)
entry_item.grid(row=0, column=1)

tk.Label(main_frame, text="الكمية (مع وحدة القياس):", bg=YELLOW, fg=BLACK).grid(row=1, column=0, sticky="w")
entry_qty = tk.Entry(main_frame, width=30, bg=WHITE, fg=BLACK)
entry_qty.grid(row=1, column=1)

tk.Label(main_frame, text="السعر للوحدة:", bg=YELLOW, fg=BLACK).grid(row=2, column=0, sticky="w")
entry_price = tk.Entry(main_frame, width=30, bg=WHITE, fg=BLACK)
entry_price.grid(row=2, column=1)

tk.Button(main_frame, text="📊 إحصائيات شهرية", command=show_monthly_summary,
          bg=WHITE, fg=BLACK, activebackground=YELLOW).grid(row=7, column=0, columnspan=2, pady=10, sticky="ew")
# إطار جانبي على يمين النافذة
side_frame = tk.Frame(root, bg=YELLOW)
side_frame.pack(side="right", fill="y", padx=10, pady=10)

# أزرار الوظائف العلوية داخل side_frame
# إطار جانبي على يمين النافذة
side_frame = tk.Frame(root, bg=YELLOW)
side_frame.pack(side="right", fill="y", padx=10, pady=10)

# أزرار الوظائف العلوية داخل side_frame
tk.Button(side_frame, text="📊 ادخل المادة", command=show_item_report,
          bg=WHITE, fg=BLACK, activebackground=YELLOW).pack(pady=10, fill="x")

tk.Button(side_frame, text="📋 جدول المواد", command=show_all_items,
          bg=WHITE, fg=BLACK, activebackground=YELLOW).pack(pady=10, fill="x")

tk.Button(side_frame, text="➕ إضافة عملية شراء", command=add_purchase,
          bg=WHITE, fg=BLACK, activebackground=YELLOW).pack(pady=10, fill="x")

# إطار سفلي داخل side_frame
bottom_frame = tk.Frame(side_frame, bg=YELLOW)
bottom_frame.pack(side="bottom", fill="x", pady=20)

# أزرار التحكم داخل bottom_frame
tk.Button(bottom_frame, text="🗑️ مسح البيانات", command=clear_all_data,
          bg="#FFDD00", fg=BLACK, activebackground="#FFAA00").pack(pady=5, fill="x")

def confirm_exit():
    if messagebox.askyesno("خروج", "هل تريد إنهاء البرنامج؟"):
        root.destroy()

tk.Button(bottom_frame, text="🚪 خروج", command=confirm_exit,
          bg=WHITE, fg=BLACK, activebackground=YELLOW).pack(pady=5, fill="x")
# زر جدول المواد
tk.Button(main_frame, text="📤 مشاركة عبر واتساب", command=share_monthly_summary_whatsapp,
          bg=WHITE, fg=BLACK, activebackground=YELLOW).grid(row=10, column=0, columnspan=2, pady=10, sticky="ew")
last_entry_label = tk.Label(main_frame, text="", bg=YELLOW, fg=BLACK, font=("Arial", 12))
last_entry_label.grid(row=7, column=0, columnspan=2, pady=5)

tk.Button(main_frame, text="📈 رسم شهري", command=show_monthly_stats,
          bg=WHITE, fg=BLACK, activebackground=YELLOW).grid(row=8, column=0, columnspan=2, pady=5, sticky="ew")

tk.Button(main_frame, text="📉 رسم سنوي", command=show_yearly_stats,
          bg=WHITE, fg=BLACK, activebackground=YELLOW).grid(row=9, column=0, columnspan=2, pady=5, sticky="ew")
load_data()
root.mainloop()
