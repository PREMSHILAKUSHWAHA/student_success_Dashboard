from tkinter import *
from tkinter import ttk
import sqlite3
import matplotlib.pyplot as plt
from openpyxl import Workbook
from tkinter import messagebox
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle
from reportlab.lib import colors
from tkcalendar import DateEntry

root = Tk()
is_dark = False
root.withdraw()
conn = sqlite3.connect("student.db")

cursor = conn.cursor()

cursor.execute("""
CREATE TABLE IF NOT EXISTS study(
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    date TEXT,
    subject TEXT,
    hours INTEGER,
    status TEXT
)
""")

conn.commit()
root.title("Student Success Dashboard")
root.state("zoomed")
left_frame = Frame(root)
left_frame.pack(side=LEFT, padx=20, pady=20, fill=Y)

right_frame = Frame(root)
right_frame.pack(side=RIGHT, padx=20, pady=20, fill=BOTH, expand=True)

heading = Label(
    left_frame,
    text="Student Success Dashboard",
    font=("Arial", 20, "bold")
)
heading.pack(pady=10)

stats_label = Label(
    left_frame,
    text="Total Records: 0 | Total Hours: 0 | Subjects: 0",
    font=("Arial", 12, "bold"),
    fg="blue"
)
stats_label.pack(pady=10)

date_label = Label(left_frame, text="Date", font=("Arial", 12))
date_label.pack()

date_entry = DateEntry(left_frame, width=27, date_pattern="dd-mm-yyyy")
date_entry.pack(pady=5)
date_entry.pack(pady=5)

subject_label = Label(left_frame, text="Subject", font=("Arial", 12))
subject_label.pack()

subject_entry = Entry(left_frame, width=30)
subject_entry.pack(pady=5)

hours_label = Label(left_frame, text="Hours Studied", font=("Arial", 12))
hours_label.pack()

hours_entry = Entry(left_frame, width=30)
hours_entry.pack(pady=5)

status_label = Label(left_frame, text="Status", font=("Arial", 12))
status_label.pack()

status_entry = Entry(left_frame, width=30)
status_entry.pack(pady=5)

search_label = Label(left_frame, text="Search Subject", font=("Arial", 12))
search_label.pack()

search_entry = Entry(left_frame, width=30)
search_entry.pack(pady=5)

def save_data():
    date = date_entry.get()
    subject = subject_entry.get()
    hours = hours_entry.get()
    status = status_entry.get()
    
    if date == "" or subject == "" or hours == "" or status == "":
      messagebox.showwarning(
        "Missing Data",
        "Please fill all fields."
      )
      return
    
    if not hours.isdigit():
       messagebox.showerror(
         "Invalid Input",
         "Hours must be a number."
       )
       return

    cursor.execute(
        "INSERT INTO study(date, subject, hours, status) VALUES (?, ?, ?, ?)",
        (date, subject, hours, status)
    )
    conn.commit()

    show_data()
   
    clear_fields()

print("Data Saved Successfully")

def show_data():

    for row in tree.get_children():
        tree.delete(row)

    cursor.execute(
        "SELECT date, subject, hours, status FROM study"
    )

    data = cursor.fetchall()

    for row in data:
        tree.insert("", END, values=row)


def show_chart():

    cursor.execute(
        "SELECT subject, SUM(hours) FROM study GROUP BY subject")

    data = cursor.fetchall()

    subjects = []
    hours = []

    for row in data:
        subjects.append(row[0])
        hours.append(row[1])

    plt.figure(figsize=(6, 4))
    plt.bar(subjects, hours)
    plt.title("Study Progress")
    plt.xlabel("Subjects")
    plt.ylabel("Hours Studied")
    plt.show()
    
def show_pie_chart():

    cursor.execute(
        "SELECT subject, SUM(hours) FROM study GROUP BY subject"
    )

    data = cursor.fetchall()

    subjects = []
    hours = []

    for row in data:
        subjects.append(row[0])
        hours.append(row[1])

    plt.figure(figsize=(6,6))
    plt.pie(
        hours,
        labels=subjects,
        autopct="%1.1f%%",
        startangle=90
    )

    plt.title("Study Time Distribution")
    plt.show()
    
def show_line_chart():

    cursor.execute(
        "SELECT date, SUM(hours) FROM study GROUP BY date"
    )

    data = cursor.fetchall()

    dates = []
    hours = []

    for row in data:
        dates.append(row[0])
        hours.append(row[1])

    plt.figure(figsize=(8,4))
    plt.plot(
        dates,
        hours,
        marker="o"
    )

    plt.title("Daily Study Hours")
    plt.xlabel("Date")
    plt.ylabel("Hours")

    plt.xticks(rotation=45)

    plt.tight_layout()

    plt.show()
    
def clear_fields():
    date_entry.delete(0, END)
    subject_entry.delete(0, END)
    hours_entry.delete(0, END)
    status_entry.delete(0, END)

def delete_record():

    selected = tree.selection()

    if not selected:
        return

    item = tree.item(selected[0])

    values = item["values"]

    cursor.execute(
        """
        DELETE FROM study
        WHERE date=? AND subject=? AND hours=? AND status=?
        """,
        (values[0], values[1], values[2], values[3])
    )

    conn.commit()

    show_data()
    
def select_record(event):

    selected = tree.focus()

    values = tree.item(selected, "values")

    if values:

        date_entry.delete(0, END)
        subject_entry.delete(0, END)
        hours_entry.delete(0, END)
        status_entry.delete(0, END)

        date_entry.insert(0, values[0])
        subject_entry.insert(0, values[1])
        hours_entry.insert(0, values[2])
        status_entry.insert(0, values[3])

def update_record():

    selected = tree.focus()

    if not selected:
        return

    old_values = tree.item(selected, "values")

    cursor.execute(
        """
        UPDATE study
        SET date=?, subject=?, hours=?, status=?
        WHERE date=? AND subject=? AND hours=? AND status=?
        """,
        (
            date_entry.get(),
            subject_entry.get(),
            hours_entry.get(),
            status_entry.get(),
            old_values[0],
            old_values[1],
            old_values[2],
            old_values[3]
        )
    )

    conn.commit()

    show_data()

    clear_fields()
    
def search_subject():

    subject = search_entry.get()

    for row in tree.get_children():
        tree.delete(row)

    cursor.execute(
        "SELECT date, subject, hours, status FROM study WHERE subject LIKE ?",
        ('%' + subject + '%',)
    )

    data = cursor.fetchall()

    for row in data:
        tree.insert("", END, values=row)
    
    update_stats()
        
def show_all():
    search_entry.delete(0, END)
    show_data()
    
def export_excel():

    wb = Workbook()
    ws = wb.active
    ws.title = "Study Data"

    ws.append(["Date", "Subject", "Hours", "Status"])

    cursor.execute("SELECT date, subject, hours, status FROM study")
    data = cursor.fetchall()

    for row in data:
        ws.append(row)

    wb.save("study_data.xlsx")

    print("Excel File Created Successfully")
    
def about_project():
    messagebox.showinfo(
        "About Project",
        "Student Success Dashboard\n\n"
        "Version: 1.0\n"
        "Developed by: Premshila Kushwaha\n\n"
        "Features:\n"
        "- Save Study Data\n"
        "- Update Records\n"
        "- Delete Records\n"
        "- Search Subject\n"
        "- Progress Chart\n"
        "- Export to Excel\n"
        "- Dashboard Statistics"
    )
    
def export_pdf():
    pdf = SimpleDocTemplate("Study_Report.pdf")

    data = [["Date", "Subject", "Hours", "Status"]]

    cursor.execute("SELECT date, subject, hours, status FROM study")
    rows = cursor.fetchall()

    for row in rows:
        data.append(list(row))

    table = Table(data)

    table.setStyle(TableStyle([
        ("BACKGROUND", (0,0), (-1,0), colors.grey),
        ("TEXTCOLOR", (0,0), (-1,0), colors.whitesmoke),
        ("GRID", (0,0), (-1,-1), 1, colors.black),
        ("BACKGROUND", (0,1), (-1,-1), colors.beige),
        ("ALIGN", (0,0), (-1,-1), "CENTER")
    ]))

    pdf.build([table])

    messagebox.showinfo(
        "Success",
        "PDF Report Created Successfully!"
    )
    
menu_bar = Menu(root)
root.config(menu=menu_bar)

file_menu = Menu(menu_bar, tearoff=0)
menu_bar.add_cascade(label="File", menu=file_menu)

file_menu.add_command(label="Export to Excel", command=export_excel)
file_menu.add_command(label="Export to PDF", command=export_pdf)
file_menu.add_separator()
file_menu.add_command(label="Exit", command=root.quit)

help_menu = Menu(menu_bar, tearoff=0)
menu_bar.add_cascade(label="Help", menu=help_menu)

help_menu.add_command(label="About", command=about_project)

    
def update_stats():

    cursor.execute("SELECT COUNT(*) FROM study")
    total_records = cursor.fetchone()[0]

    cursor.execute("SELECT IFNULL(SUM(hours),0) FROM study")
    total_hours = cursor.fetchone()[0]

    cursor.execute("SELECT COUNT(DISTINCT subject) FROM study")
    total_subjects = cursor.fetchone()[0]

    stats_label.config(
        text=f"Total Records: {total_records} | Total Hours: {total_hours} | Subjects: {total_subjects}"
    )
    
def toggle_theme():
    global is_dark

    if not is_dark:

        root.configure(bg="#2C2F33")
        left_frame.configure(bg="#2C2F33")
        right_frame.configure(bg="#2C2F33")

        heading.config(bg="#2C2F33", fg="white")
        stats_label.config(bg="#2C2F33", fg="cyan")

        date_label.config(bg="#2C2F33", fg="white")
        subject_label.config(bg="#2C2F33", fg="white")
        hours_label.config(bg="#2C2F33", fg="white")
        status_label.config(bg="#2C2F33", fg="white")
        search_label.config(bg="#2C2F33", fg="white")

        is_dark = True

    else:

        root.configure(bg="SystemButtonFace")
        left_frame.configure(bg="SystemButtonFace")
        right_frame.configure(bg="SystemButtonFace")

        heading.config(bg="SystemButtonFace", fg="black")
        stats_label.config(bg="SystemButtonFace", fg="blue")

        date_label.config(bg="SystemButtonFace", fg="black")
        subject_label.config(bg="SystemButtonFace", fg="black")
        hours_label.config(bg="SystemButtonFace", fg="black")
        status_label.config(bg="SystemButtonFace", fg="black")
        search_label.config(bg="SystemButtonFace", fg="black")

        is_dark = False

        
tree = ttk.Treeview(
    right_frame,
    columns=("Date", "Subject", "Hours", "Status"),
    show="headings",
    height=20
)

tree.heading("Date", text="Date")
tree.heading("Subject", text="Subject")
tree.heading("Hours", text="Hours")
tree.heading("Status", text="Status")


tree.pack(pady=20)

tree.bind("<<TreeviewSelect>>", select_record)

Button(
    left_frame,
    text="Save Data",
    command=save_data,
    width=20
).pack(pady=5)

Button(
    left_frame,
    text="Show Progress Chart",
    command=show_chart
).pack(pady=5)

Button(
    left_frame,
    text="Pie Chart",
    command=show_pie_chart,
    width=20
).pack(pady=5)

Button(
    left_frame,
    text="Line Chart",
    command=show_line_chart,
    width=20
).pack(pady=5)

Button(
    left_frame,
    text="Clear Fields",
    command=clear_fields
).pack(pady=5)

Button(
    left_frame,
    text="Delete Selected",
    command=delete_record
).pack(pady=5)

Button(
    left_frame,
    text="Update Selected",
    command=update_record
).pack(pady=5)

Button(
    left_frame,
    text="Search",
    command=search_subject
).pack(pady=5)

Button(
    left_frame,
    text="Show All",
    command=show_all
).pack(pady=5)

Button(
    left_frame,
    text="Export to Excel",
    command=export_excel
).pack(pady=5)

Button(
    left_frame,
    text="Export to PDF",
    command=export_pdf,
    width=20
).pack(pady=5)

Button(
    left_frame,
    text="Light / Dark Mode",
    command=toggle_theme,
    width=20
).pack(pady=5) 
show_data()

root.mainloop()