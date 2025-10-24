import os
import openpyxl
import ttkbootstrap as tb
from ttkbootstrap.constants import *
from tkinter import messagebox

# ✅ Excel file full path
file_path = "volunteer_data.xlsx"

# ✅ Create Excel file if not exists
if not os.path.exists(file_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Students"
    ws.append(["S.No", "Name", "CMS", "CNIC", "Semester", "Department"])
    wb.save(file_path)


def save_record():
    vid = entry_id.get().strip()
    name = entry_name.get().strip()
    cms = entry_cms.get().strip()
    cnic = entry_cnic.get().strip()
    semester = entry_semester.get().strip()
    dept = entry_dept.get().strip()

    # ✅ CNIC is optional now
    if not all([vid, name, cms, semester, dept]):
        messagebox.showwarning("Warning", "Please fill all required fields!")
        return

    if cnic == "":
        cnic = "---"  # optional field default value

    wb = openpyxl.load_workbook(file_path)
    ws = wb.active
    ws.append([vid, name, cms, cnic, semester, dept])
    wb.save(file_path)

    messagebox.showinfo("Saved", f"Record saved successfully in:\n{file_path}")
    clear_fields()
    load_records()


def delete_record():
    vid = entry_id.get().strip()
    name = entry_name.get().strip()
    cms = entry_cms.get().strip()

    if not (vid or name or cms):
        messagebox.showwarning("Warning", "Enter ID, Name, or CMS to delete record!")
        return

    wb = openpyxl.load_workbook(file_path)
    ws = wb.active
    found = False

    for row in ws.iter_rows(min_row=2):
        if (
            str(row[0].value) == vid
            or str(row[1].value).lower() == name.lower()
            or str(row[2].value) == cms
        ):
            ws.delete_rows(row[0].row, 1)
            found = True
            break

    wb.save(file_path)

    if found:
        messagebox.showinfo("Deleted", "Record deleted successfully!")
        clear_fields()
        load_records()
    else:
        messagebox.showerror("Error", "No record found matching ID, Name, or CMS!")


def delete_all_records():  # 💥 NEW FUNCTION
    confirm = messagebox.askyesno(
        "Confirm Delete All",
        "Are you sure you want to delete ALL records?\nThis action cannot be undone!",
    )
    if not confirm:
        return

    wb = openpyxl.load_workbook(file_path)
    ws = wb.active

    # 💥 Keep header, remove all other rows
    ws.delete_rows(2, ws.max_row)

    wb.save(file_path)

    # 💥 Clear the Treeview
    for row in tree.get_children():
        tree.delete(row)

    messagebox.showinfo("Deleted All", "All records deleted successfully!")


def search_record():
    vid = entry_id.get().strip()
    name = entry_name.get().strip()
    cms = entry_cms.get().strip()

    if not (vid or name or cms):
        messagebox.showwarning("Warning", "Enter ID, Name, or CMS to search!")
        return

    wb = openpyxl.load_workbook(file_path)
    ws = wb.active
    for row in ws.iter_rows(min_row=2):
        if (
            str(row[0].value) == vid
            or str(row[1].value).lower() == name.lower()
            or str(row[2].value) == cms
        ):
            entry_id.delete(0, END)
            entry_name.delete(0, END)
            entry_cms.delete(0, END)
            entry_cnic.delete(0, END)
            entry_semester.delete(0, END)
            entry_dept.delete(0, END)

            entry_id.insert(0, row[0].value)
            entry_name.insert(0, row[1].value)
            entry_cms.insert(0, row[2].value)
            entry_cnic.insert(0, row[3].value)
            entry_semester.insert(0, row[4].value)
            entry_dept.insert(0, row[5].value)
            return

    messagebox.showerror("Not Found", "No record found for given ID, Name, or CMS!")


def load_records():
    for row in tree.get_children():
        tree.delete(row)
    wb = openpyxl.load_workbook(file_path)
    ws = wb.active
    for row in ws.iter_rows(min_row=2, values_only=True):
        tree.insert("", END, values=row)


def clear_fields():
    entry_id.delete(0, END)
    entry_name.delete(0, END)
    entry_cms.delete(0, END)
    entry_cnic.delete(0, END)
    entry_semester.delete(0, END)
    entry_dept.delete(0, END)


# 🌟 Modern Themed Window
root = tb.Window(themename="morph")
root.title("Volunteer Record System")
root.geometry("900x600")
root.resizable(False, False)

# Title Label
tb.Label(
    root,
    text="Volunteer Record System",
    font=("Segoe UI", 20, "bold"),
    bootstyle="dark",
).pack(pady=15)

# Frame for Inputs
frame = tb.Frame(root, padding=20, bootstyle="secondary")
frame.pack(pady=10, padx=20, fill=X)

# Labels and Entry Fields
tb.Label(frame, text="S.No:", bootstyle="dark").grid(
    row=0, column=0, sticky=W, padx=10, pady=5
)
entry_id = tb.Entry(frame, width=25)
entry_id.grid(row=0, column=1, padx=10, pady=5)

tb.Label(frame, text="Name:", bootstyle="dark").grid(
    row=0, column=2, sticky=W, padx=10, pady=5
)
entry_name = tb.Entry(frame, width=25)
entry_name.grid(row=0, column=3, padx=10, pady=5)

tb.Label(frame, text="CMS:", bootstyle="dark").grid(
    row=1, column=0, sticky=W, padx=10, pady=5
)
entry_cms = tb.Entry(frame, width=25)
entry_cms.grid(row=1, column=1, padx=10, pady=5)

tb.Label(frame, text="CNIC (optional):", bootstyle="dark").grid(
    row=1, column=2, sticky=W, padx=10, pady=5
)
entry_cnic = tb.Entry(frame, width=25)
entry_cnic.grid(row=1, column=3, padx=10, pady=5)

tb.Label(frame, text="Semester:", bootstyle="dark").grid(
    row=2, column=0, sticky=W, padx=10, pady=5
)
entry_semester = tb.Entry(frame, width=25)
entry_semester.grid(row=2, column=1, padx=10, pady=5)

tb.Label(frame, text="Department:", bootstyle="dark").grid(
    row=2, column=2, sticky=W, padx=10, pady=5
)
entry_dept = tb.Entry(frame, width=25)
entry_dept.grid(row=2, column=3, padx=10, pady=5)

# Buttons Frame
btn_frame = tb.Frame(root)
btn_frame.pack(pady=10)

tb.Button(
    btn_frame, text="Save", bootstyle="success-outline", width=15, command=save_record
).grid(row=0, column=0, padx=10)
tb.Button(
    btn_frame,
    text="Delete",
    bootstyle="danger-outline",
    width=15,
    command=delete_record,
).grid(row=0, column=1, padx=10)
tb.Button(
    btn_frame,
    text="Delete All",  # 💥 New Button
    bootstyle="danger",  # Solid red button for emphasis
    width=15,
    command=delete_all_records,
).grid(row=0, column=2, padx=10)
tb.Button(
    btn_frame, text="Search", bootstyle="info-outline", width=15, command=search_record
).grid(row=0, column=3, padx=10)
tb.Button(
    btn_frame,
    text="Clear",
    bootstyle="secondary-outline",
    width=15,
    command=clear_fields,
).grid(row=0, column=4, padx=10)

# Treeview (Table)
cols = ("S.No", "Name", "CMS", "CNIC", "Semester", "Department")
tree = tb.Treeview(root, columns=cols, show="headings", bootstyle="info", height=10)

# Black bold text
style = tb.Style()
style.configure("Treeview", foreground="black", font=("Segoe UI", 10, "bold"))

for col in cols:
    tree.heading(col, text=col)
    tree.column(col, width=140)
tree.pack(padx=20, pady=10, fill=BOTH, expand=True)

load_records()
root.mainloop()
