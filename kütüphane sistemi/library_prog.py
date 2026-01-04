import sys
import os
import tkinter as tk
from tkinter import messagebox
from tkinter.ttk import Treeview, Notebook, Combobox
from openpyxl import Workbook, load_workbook
from datetime import datetime

def base_path():
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(__file__)

BASE_DIR = base_path()
def p(path_part):
    return os.path.join(BASE_DIR, path_part)

def ensure_files():
    if not os.path.exists(p("kitaplar.xlsx")):
        wb = Workbook()
        ws = wb.active
        ws.title = "Kitaplar"
        ws.append(["ID", "Kitap ID", "Kitap Adı", "Yazar", "Adet"])
        wb.save(p("kitaplar.xlsx"))
    if not os.path.exists(p("ogrenciler.xlsx")):
        wb = Workbook()
        ws = wb.active
        ws.title = "Öğrenciler"
        ws.append(["ID", "Öğrenci No", "Ad Soyad", "Sınıf"])
        wb.save(p("ogrenciler.xlsx"))
    if not os.path.exists(p("odunc.xlsx")):
        wb = Workbook()
        ws = wb.active
        ws.title = "Transactions"
        ws.append(["ID", "Kitap ID", "Öğrenci No", "Aldığı Tarih", "Durum", "Teslim Tarihi"])
        wb.save(p("odunc.xlsx"))
    classes = ["1A.xlsx", "2A.xlsx", "3A.xlsx", "4A.xlsx"]
    for c in classes:
        fp = p(c)
        if not os.path.exists(fp):
            wb = Workbook()
            ws = wb.active
            ws.title = "Transactions"
            ws.append(["Tür", "Kitap ID", "Kitap Adı", "Öğrenci No", "Öğrenci Adı", "Sınıf", "Tarih"])
            ws2 = wb.create_sheet("Students")
            ws2.append(["Öğrenci No", "Ad Soyad", "Sınıf", "Son Kitap ID", "Son Kitap Adı", "Durum", "Son Tarih"])
            wb.save(fp)

ensure_files()

undo_stack = []

root = tk.Tk()
root.title("İlkokul Kütüphane Sistemi")
try:
    root.state("zoomed")
except:
    root.geometry("1300x800")

def now_str():
    return datetime.now().strftime("%d.%m.%Y  |  %H:%M:%S")

time_label = tk.Label(root, font=("Arial",18,"bold"))
time_label.pack(pady=6)
def tick():
    time_label.config(text=now_str())
    root.after(1000, tick)
tick()

notebook = Notebook(root)
notebook.pack(fill="both", expand=True)

bottom = tk.Frame(root)
bottom.pack(fill="both", expand=True)

def make_table(frame, cols, title):
    lbl = tk.Label(frame, text=title, font=("Arial",14,"bold"))
    lbl.pack()
    tv = Treeview(frame, columns=cols, show="headings", height=10)
    tv.pack(fill="both", expand=True, padx=6, pady=6)
    for c in cols:
        tv.heading(c, text=c)
        tv.column(c, width=140, anchor="center")
    return tv

left = tk.Frame(bottom)
right = tk.Frame(bottom)
left.pack(side="left", fill="both", expand=True)
right.pack(side="right", fill="both", expand=True)

f1 = tk.Frame(left)
f2 = tk.Frame(left)
f3 = tk.Frame(right)
f4 = tk.Frame(right)
f1.pack(fill="both", expand=True)
f2.pack(fill="both", expand=True)
f3.pack(fill="both", expand=True)
f4.pack(fill="both", expand=True)

students_tv = make_table(f1, ["ID","Öğrenci No","Ad Soyad","Sınıf"], "ÖĞRENCİLER")
books_tv = make_table(f2, ["ID","Kitap ID","Kitap Adı","Yazar","Adet"], "KİTAPLAR")
loans_tv = make_table(f3, ["ID","Kitap ID","Öğrenci No","Aldığı Tarih"], "ÖDÜNÇ VERİLEN")
returns_tv = make_table(f4, ["ID","Kitap ID","Öğrenci No","Teslim Tarihi"], "TESLİM EDİLEN")

def refresh_tables():
    for x in students_tv.get_children(): students_tv.delete(x)
    for x in books_tv.get_children(): books_tv.delete(x)
    for x in loans_tv.get_children(): loans_tv.delete(x)
    for x in returns_tv.get_children(): returns_tv.delete(x)
    wb = load_workbook(p("ogrenciler.xlsx"))
    for r in wb.active.iter_rows(min_row=2, values_only=True):
        students_tv.insert("", "end", values=r)
    wb = load_workbook(p("kitaplar.xlsx"))
    for r in wb.active.iter_rows(min_row=2, values_only=True):
        books_tv.insert("", "end", values=r)
    wb = load_workbook(p("odunc.xlsx"))
    for r in wb.active.iter_rows(min_row=2, values_only=True):
        if r[4] == "Ödünç":
            loans_tv.insert("", "end", values=(r[0], r[1], r[2], r[3]))
        if r[4] == "Teslim":
            returns_tv.insert("", "end", values=(r[0], r[1], r[2], r[5]))

refresh_tables()

tab_book = tk.Frame(notebook)
tab_student = tk.Frame(notebook)
tab_loan = tk.Frame(notebook)
notebook.add(tab_book, text="Kitap Ekle")
notebook.add(tab_student, text="Öğrenci Ekle")
notebook.add(tab_loan, text="Ödünç / Teslim")

tk.Label(tab_book, text="Kitap Adı:", font=("Arial",14)).pack(pady=4)
entry_book_name = tk.Entry(tab_book, font=("Arial",14))
entry_book_name.pack(fill="x", padx=30)
tk.Label(tab_book, text="Yazar:", font=("Arial",14)).pack(pady=4)
entry_book_author = tk.Entry(tab_book, font=("Arial",14))
entry_book_author.pack(fill="x", padx=30)
tk.Label(tab_book, text="Adet:", font=("Arial",14)).pack(pady=4)
entry_book_count = tk.Entry(tab_book, font=("Arial",14))
entry_book_count.pack(fill="x", padx=30)

def add_book():
    name = entry_book_name.get().strip()
    author = entry_book_author.get().strip()
    count = entry_book_count.get().strip()
    if not name or not author or not count:
        messagebox.showerror("Hata","Tüm alanları doldurun")
        return
    try:
        count = int(count)
    except:
        messagebox.showerror("Hata","Adet sayı olmalı")
        return
    wb = load_workbook(p("kitaplar.xlsx"))
    ws = wb.active
    new_row = ws.max_row + 1
    new_id = new_row - 1
    ws.append([new_id, str(new_id), name, author, count])
    wb.save(p("kitaplar.xlsx"))
    undo_stack.append(("add_book", {"id": new_id}))
    entry_book_name.delete(0,"end")
    entry_book_author.delete(0,"end")
    entry_book_count.delete(0,"end")
    refresh_tables()
    messagebox.showinfo("Tamam","Kitap eklendi")

tk.Button(tab_book, text="Kaydet", font=("Arial",16), bg="lightgreen", command=add_book, height=2).pack(pady=12)

tk.Label(tab_student, text="Öğrenci No (zorunlu):", font=("Arial",14)).pack(pady=4)
entry_st_no = tk.Entry(tab_student, font=("Arial",14))
entry_st_no.pack(fill="x", padx=30)
tk.Label(tab_student, text="Ad Soyad:", font=("Arial",14)).pack(pady=4)
entry_st_name = tk.Entry(tab_student, font=("Arial",14))
entry_st_name.pack(fill="x", padx=30)
tk.Label(tab_student, text="Sınıf (ör: 1A):", font=("Arial",14)).pack(pady=4)
entry_st_class = Combobox(tab_student, values=["1A","2A","3A","4A"], font=("Arial",14))
entry_st_class.pack(fill="x", padx=30)

def add_student():
    no = entry_st_no.get().strip()
    name = entry_st_name.get().strip()
    cls = entry_st_class.get().strip()
    if not no or not name or not cls:
        messagebox.showerror("Hata","Tüm alanları doldurun")
        return
    wb = load_workbook(p("ogrenciler.xlsx"))
    ws = wb.active
    for r in ws.iter_rows(min_row=2, values_only=True):
        if str(r[1]) == no:
            messagebox.showerror("Hata","Bu öğrenci numarası kayıtlı")
            return
    new_row = ws.max_row + 1
    new_id = new_row - 1
    ws.append([new_id, no, name, cls])
    wb.save(p("ogrenciler.xlsx"))
    class_file = p(f"{cls}.xlsx")
    wb2 = load_workbook(class_file)
    ws_students = wb2["Students"]
    exists = False
    for r in ws_students.iter_rows(min_row=2, values_only=True):
        if str(r[0]) == no:
            exists = True
            break
    if not exists:
        ws_students.append([no, name, cls, "", "", "",""])
    wb2.save(class_file)
    undo_stack.append(("add_student", {"id": new_id, "no": no, "class": cls}))
    entry_st_no.delete(0,"end")
    entry_st_name.delete(0,"end")
    entry_st_class.set("")
    refresh_tables()
    messagebox.showinfo("Tamam","Öğrenci eklendi")

tk.Button(tab_student, text="Öğrenci Kaydet", font=("Arial",16), bg="lightblue", command=add_student, height=2).pack(pady=12)

tk.Label(tab_loan, text="Kitap ID:", font=("Arial",14)).pack(pady=4)
entry_loan_book = tk.Entry(tab_loan, font=("Arial",14))
entry_loan_book.pack(fill="x", padx=30)
tk.Label(tab_loan, text="Öğrenci No:", font=("Arial",14)).pack(pady=4)
entry_loan_st = tk.Entry(tab_loan, font=("Arial",14))
entry_loan_st.pack(fill="x", padx=30)

def record_class_transaction(cls, typ, kitap_id, kitap_ad, ogr_no, ogr_ad):
    fn = p(f"{cls}.xlsx")
    wb = load_workbook(fn)
    ws_tr = wb["Transactions"]
    ws_st = wb["Students"]
    tarih = datetime.now().strftime("%d.%m.%Y")
    trans_row = ws_tr.max_row + 1
    ws_tr.append([typ, kitap_id, kitap_ad, ogr_no, ogr_ad, cls, tarih])
    updated = False
    for row in ws_st.iter_rows(min_row=2):
        if str(row[0].value) == ogr_no:
            row[3].value = kitap_id if typ=="Ödünç" else ""
            row[4].value = kitap_ad if typ=="Ödünç" else ""
            row[5].value = typ if typ in ("Ödünç","Teslim") else ""
            row[6].value = tarih
            updated = True
            break
    if not updated:
        ws_st.append([ogr_no, ogr_ad, cls, kitap_id if typ=="Ödünç" else "", kitap_ad if typ=="Ödünç" else "", typ if typ in ("Ödünç","Teslim") else "", tarih])
    wb.save(fn)
    return trans_row - 1

def do_loan():
    kitap = entry_loan_book.get().strip()
    ogrno = entry_loan_st.get().strip()
    if not kitap or not ogrno:
        messagebox.showerror("Hata","Alanlar boş olamaz")
        return
    wb_o = load_workbook(p("ogrenciler.xlsx"))
    ogr = None
    for r in wb_o.active.iter_rows(min_row=2, values_only=True):
        if str(r[1]) == ogrno:
            ogr = r
            break
    if not ogr:
        messagebox.showerror("Hata","Öğrenci bulunamadı")
        return
    wb_k = load_workbook(p("kitaplar.xlsx"))
    kitap_adi = ""
    for r in wb_k.active.iter_rows(min_row=2, values_only=True):
        if str(r[1]) == kitap:
            kitap_adi = r[2]
            break
    if kitap_adi == "":
        messagebox.showerror("Hata","Kitap bulunamadı")
        return
    wb_t = load_workbook(p("odunc.xlsx"))
    ws_t = wb_t.active
    new_row = ws_t.max_row + 1
    new_id = new_row - 1
    tarih = datetime.now().strftime("%d.%m.%Y")
    ws_t.append([new_id, kitap, ogrno, tarih, "Ödünç", ""])
    wb_t.save(p("odunc.xlsx"))
    class_row = record_class_transaction(ogr[3], "Ödünç", kitap, kitap_adi, ogrno, ogr[2])
    undo_stack.append(("loan", {"odunc_id": new_id, "class": ogr[3], "class_row": class_row}))
    entry_loan_book.delete(0,"end")
    entry_loan_st.delete(0,"end")
    refresh_tables()
    messagebox.showinfo("Tamam","Ödünç verildi")

def do_return():
    kitap = entry_loan_book.get().strip()
    ogrno = entry_loan_st.get().strip()
    if not kitap or not ogrno:
        messagebox.showerror("Hata","Alanlar boş olamaz")
        return
    wb_t = load_workbook(p("odunc.xlsx"))
    ws_t = wb_t.active
    found = False
    found_row = None
    for row in ws_t.iter_rows(min_row=2):
        if str(row[1].value) == kitap and str(row[2].value) == ogrno and row[5].value == "Ödünç":
            row[5].value = "Teslim"
            tarih = datetime.now().strftime("%d.%m.%Y")
            row[6].value = tarih
            found = True
            found_row = row[0].row
            prev_id = row[0].value
            break
    if not found:
        messagebox.showerror("Hata","Bu kayıt bulunamadı")
        return
    wb_t.save(p("odunc.xlsx"))
    wb_o = load_workbook(p("ogrenciler.xlsx"))
    ogr = None
    for r in wb_o.active.iter_rows(min_row=2, values_only=True):
        if str(r[1]) == ogrno:
            ogr = r
            break
    wb_k = load_workbook(p("kitaplar.xlsx"))
    kitap_adi = ""
    for r in wb_k.active.iter_rows(min_row=2, values_only=True):
        if str(r[1]) == kitap:
            kitap_adi = r[2]
            break
    class_row = record_class_transaction(ogr[3], "Teslim", kitap, kitap_adi, ogrno, ogr[2])
    undo_stack.append(("return", {"odunc_row": found_row, "prev_id": prev_id, "class": ogr[3], "class_row": class_row}))
    entry_loan_book.delete(0,"end")
    entry_loan_st.delete(0,"end")
    refresh_tables()
    messagebox.showinfo("Tamam","Teslim alındı")

tk.Button(tab_loan, text="Ödünç Ver", font=("Arial",16), bg="orange", command=do_loan, height=2).pack(pady=8)
tk.Button(tab_loan, text="Teslim Al", font=("Arial",16), bg="lightgreen", command=do_return, height=2).pack(pady=4)

def undo_action():
    if not undo_stack:
        messagebox.showinfo("Undo", "Geri alınacak işlem yok")
        return
    top = undo_stack[-1]
    confirm = messagebox.askyesno("Emin misin?", "Son işlemi geri almak istediğine emin misin?")
    if not confirm:
        return
    typ, info = undo_stack.pop()
    if typ == "add_book":
        wb = load_workbook(p("kitaplar.xlsx"))
        ws = wb.active
        target_id = info["id"]
        remove_row = None
        for row in ws.iter_rows(min_row=2):
            if row[0].value == target_id:
                remove_row = row[0].row
        if remove_row:
            ws.delete_rows(remove_row, 1)
            wb.save(p("kitaplar.xlsx"))
    elif typ == "add_student":
        wb = load_workbook(p("ogrenciler.xlsx"))
        ws = wb.active
        target_id = info["id"]
        target_no = info["no"]
        remove_row = None
        for row in ws.iter_rows(min_row=2):
            if row[0].value == target_id and str(row[1].value) == str(target_no):
                remove_row = row[0].row
        if remove_row:
            ws.delete_rows(remove_row, 1)
            wb.save(p("ogrenciler.xlsx"))
        class_file = p(f"{info['class']}.xlsx")
        if os.path.exists(class_file):
            wb2 = load_workbook(class_file)
            ws2 = wb2["Students"]
            del_row = None
            for row in ws2.iter_rows(min_row=2):
                if str(row[0].value) == str(target_no):
                    del_row = row[0].row
                    break
            if del_row:
                ws2.delete_rows(del_row, 1)
                wb2.save(class_file)
    elif typ == "loan":
        odunc_id = info["odunc_id"]
        wb = load_workbook(p("odunc.xlsx"))
        ws = wb.active
        del_row = None
        for row in ws.iter_rows(min_row=2):
            if row[0].value == odunc_id and row[4].value == "Ödünç":
                del_row = row[0].row
        if del_row:
            ws.delete_rows(del_row, 1)
            wb.save(p("odunc.xlsx"))
        class_file = p(f"{info['class']}.xlsx")
        if os.path.exists(class_file):
            wb2 = load_workbook(class_file)
            ws_tr = wb2["Transactions"]
            for row in reversed(list(ws_tr.iter_rows(min_row=2))):
                if row[0].value == "Ödünç" and str(row[1].value) == str(info["odunc_id"]):
                    ws_tr.delete_rows(row[0].row, 1)
                    break
            wb2.save(class_file)
    elif typ == "return":
        odunc_row = info["odunc_row"]
        wb = load_workbook(p("odunc.xlsx"))
        ws = wb.active
        if odunc_row is not None:
            for row in ws.iter_rows(min_row=2):
                if row[0].row == odunc_row:
                    row[4].value = "Ödünç"
                    row[5].value = ""
                    break
            wb.save(p("odunc.xlsx"))
        class_file = p(f"{info['class']}.xlsx")
        if os.path.exists(class_file):
            wb2 = load_workbook(class_file)
            ws_tr = wb2["Transactions"]
            for row in reversed(list(ws_tr.iter_rows(min_row=2))):
                if row[0].value == "Teslim" and str(row[1].value) == str(info.get("prev_id", "")):
                    ws_tr.delete_rows(row[0].row, 1)
                    break
            wb2.save(class_file)
    refresh_tables()
    messagebox.showinfo("Undo", "İşlem geri alındı")

menu_bar = tk.Menu(root)
root.config(menu=menu_bar)
edit_menu = tk.Menu(menu_bar, tearoff=0)
menu_bar.add_cascade(label="Düzen", menu=edit_menu)
edit_menu.add_command(label="Geri Al (Undo)", command=undo_action)

refresh_tables()
root.mainloop()
