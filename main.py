from tkinter import *
from tkinter import ttk
import sqlite3
import matplotlib.pyplot as plt
from openpyxl import Workbook
from tkinter import messagebox
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle
from reportlab.lib import colors
from tkcalendar import DateEntry
import hashlib
from datetime import datetime 
from tkinter import PhotoImage

root = Tk()
logo = PhotoImage(file="logo.png")
root.iconphoto(True, logo)
logo = logo.subsample(6, 6)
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
    status TEXT)""")

conn.commit()

cursor.execute("""
CREATE TABLE IF NOT EXISTS users(
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    username TEXT UNIQUE,
    password TEXT)""")

conn.commit()

admin_password = hashlib.sha256("1234".encode()).hexdigest()

cursor.execute(
    "INSERT OR IGNORE INTO users(username, password) VALUES(?, ?)",
    ("admin", admin_password)
)

conn.commit()


root.title("Student Success Dashboard")
root.geometry("1400x850")
root.minsize(1200,750)

logo_label = Label(root, image=logo)
logo_label.pack(pady=(10, 5))

heading = Label(
    root,
    text="🎓 Student Success Dashboard",
    font=("Arial", 24, "bold"),
    fg="#1E3A8A")
heading.pack(pady=(0, 10))

time_label = Label(
    root,
    font=("Arial", 12, "bold"),
    fg="green"
)
time_label.pack(pady=2)

main_frame = Frame(root)
main_frame.pack(fill="both", expand=True, padx=15, pady=10)

left_container = Frame(main_frame)
left_container.pack(side=LEFT, fill=Y, padx=10, pady=10)

canvas = Canvas(left_container, width=420, highlightthickness=0)
scrollbar = Scrollbar(
    left_container,
    orient=VERTICAL,
    command=canvas.yview
)

canvas.pack(side=LEFT, fill=Y)
scrollbar.pack(side=RIGHT, fill=Y)

canvas.configure(yscrollcommand=scrollbar.set)

left_frame = Frame(canvas)

canvas.create_window(
    (0, 0),
    window=left_frame,
    anchor="nw"
)

left_frame.bind(
    "<Configure>",
    lambda e: canvas.configure(
        scrollregion=canvas.bbox("all")
    )
)

right_frame = Frame(
    main_frame,
    bg="white",
    bd=2,
    relief="groove")

right_frame.pack(
    side=LEFT,
    fill=BOTH,
    expand=True,
    padx=10,
    pady=10)

summary_label = Label(
    root,
    text="📊 Today's Progress",
    font=("Arial", 16, "bold"),
    fg="darkgreen"
)
summary_label.pack(pady=5)
today_summary = Label(
    root,
    text="Records: 0 | Hours: 0 | Subjects: 0",
    font=("Arial", 12),
    fg="blue"
)
today_summary.pack(pady=5)
completion_label = Label(
    root,
    text="✅ Completion: 0%",
    font=("Arial", 14, "bold"),
    fg="green")
completion_label.pack(pady=5)

progress = ttk.Progressbar(
    root,
    orient="horizontal",
    length=300,
    mode="determinate")
progress.pack(pady=10)


stats_label = Label(
    left_frame,
    text="Total Records: 0 | Total Hours: 0 | Subjects: 0",
    font=("Arial", 12, "bold"),
    fg="blue")
stats_label.pack(pady=10)

records_card = Label(
    left_frame,
    text="📚 Total Records\n0",
    font=("Arial", 12, "bold"),
    bg="#4CAF50",
    fg="white",
    width=20,
    height=2
)
records_card.pack(pady=5)

hours_card = Label(
    left_frame,
    text="⏰ Total Hours\n0",
    font=("Arial", 12, "bold"),
    bg="#2196F3",
    fg="white",
    width=20,
    height=2
)
hours_card.pack(pady=5)

subjects_card = Label(
    left_frame,
    text="📖 Subjects\n0",
    font=("Arial", 12, "bold"),
    bg="#FF9800",
    fg="white",
    width=20,
    height=2
)
subjects_card.pack(pady=5)

date_label = Label(left_frame, text="Date", font=("Arial", 12))
date_label.pack()

date_entry = DateEntry(left_frame, width=27, date_pattern="dd-mm-yyyy")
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

status_entry = ttk.Combobox(
    left_frame,
    width=27,
    state="readonly"
)

status_entry["values"] = (
    "Completed",
    "Pending",
    "Missed"
)

status_entry.current(0)

status_entry.pack(pady=5)

search_label = Label(left_frame, text="Search Subject", font=("Arial", 12))
search_label.pack()

search_entry = Entry(left_frame, width=30)
search_entry.pack(pady=5)
search_entry.bind("<KeyRelease>", search_entry)
      
def save_data():
    date = date_entry.get()
    subject = subject_entry.get()
    hours = hours_entry.get()
    status = status_entry.get()
    
    if date == "" or subject == "" or hours == "" or status == "":
      messagebox.showwarning(
        "Missing Data",
        "Please fill all the fields.")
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
    set_status("Record saved successfully.")
print("Data Saved Successfully")

def show_data():

    for row in tree.get_children():
        tree.delete(row)

    cursor.execute(
        "SELECT date, subject, hours, status FROM study"
    )

    data = cursor.fetchall()

    for index, row in enumerate(data):

        status = row[3]

        if index % 2 == 0:
            bg_tag = "evenrow"
        else:
            bg_tag = "oddrow"

        tree.insert(
            "",
            END,
            values=row,
            tags=(status, bg_tag)
        )

    update_stats()
    
def search_data(event=None):

    keyword = search_entry.get().strip()

    for row in tree.get_children():
        tree.delete(row)

    cursor.execute(
        "SELECT date, subject, hours, status FROM study WHERE subject LIKE ?",
        ("%" + keyword + "%",)
    )

    data = cursor.fetchall()

    for index, row in enumerate(data):

        status = row[3]

        if index % 2 == 0:
            bg_tag = "evenrow"
        else:
            bg_tag = "oddrow"

        tree.insert(
            "",
            END,
            values=row,
            tags=(status, bg_tag)
        )

    update_stats()
    set_status("Search completed.")
    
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
    subject_entry.delete(0, END)
    hours_entry.delete(0, END)

    date_entry.set_date(datetime.now())

    status_entry.current(0)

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
    clear_fields()

    messagebox.showinfo(
        "Success",
        "Record Deleted Successfully!")
    set_status("Record deleted successfully.")
      
def select_record(event):

    selected = tree.focus()

    values = tree.item(selected, "values")

    if values:
        date_entry.set_date(values[0])

        subject_entry.delete(0, END)
        subject_entry.insert(0, values[1])

        hours_entry.delete(0, END)
        hours_entry.insert(0, values[2])

        status_entry.set(values[3])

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
    set_status("Record updated successfully.")
    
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
    set_status("Excel exported successfully.")
    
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
class ToolTip:

    def __init__(self, widget, text):
        self.widget = widget
        self.text = text

        widget.bind("<Enter>", self.show)
        widget.bind("<Leave>", self.hide)

    def show(self, event):
        x = self.widget.winfo_rootx() + 25
        y = self.widget.winfo_rooty() + 25

        self.tip = Toplevel(self.widget)
        self.tip.wm_overrideredirect(True)
        self.tip.geometry(f"+{x}+{y}")

        Label(
            self.tip,
            text=self.text,
            bg="yellow",
            relief="solid",
            borderwidth=1,
            font=("Arial",9)
        ).pack()

    def hide(self, event):
        if hasattr(self, "tip"):
            self.tip.destroy()
                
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
        "PDF Report Created Successfully!")
    set_status("PDF exported successfully.")

menu_bar = Menu(root)
root.config(menu=menu_bar)

# File Menu
file_menu = Menu(menu_bar, tearoff=0)
menu_bar.add_cascade(label="File", menu=file_menu)
file_menu.add_command(
    label="Export to Excel",
    command=export_excel)

file_menu.add_command(
    label="Export to PDF",
    command=export_pdf)

file_menu.add_separator()

file_menu.add_command(
    label="Exit",
    command=root.quit)

view_menu = Menu(menu_bar, tearoff=0)
menu_bar.add_cascade(label="View", menu=view_menu)

view_menu.add_command(
    label="Refresh",
    command=show_data)

# Help Menu
help_menu = Menu(menu_bar, tearoff=0)
menu_bar.add_cascade(label="Help", menu=help_menu)

help_menu.add_command(
    label="About Project",
    command=about_project)
    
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
    
    records_card.config(
    text=f"📚 Total Records\n{total_records}")

    hours_card.config(
    text=f"⏰ Total Hours\n{total_hours}")

    subjects_card.config(
    text=f"📖 Subjects\n{total_subjects}")
    
    today_summary.config(
    text=f"📊 Records: {total_records} | ⏰ Hours: {total_hours} | 📚 Subjects: {total_subjects}")
    
    cursor.execute("SELECT COUNT(*) FROM study")
    total = cursor.fetchone()[0]

    cursor.execute(
    "SELECT COUNT(*) FROM study WHERE status='Completed'")
    completed = cursor.fetchone()[0]

    if total > 0:
        percentage = int((completed / total) * 100)
    else:
        percentage = 0

    completion_label.config(
        text=f"✅ Completion: {percentage}%")
    progress["value"] = percentage
        
    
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
    

    
def on_enter(event):
    event.widget.config(bg="#1565C0")

def on_leave(event):
    colors = {
        "💾 Save Data": "#4CAF50",
        "📈 Progress Chart": "#3F51B5",
        "🥧 Pie Chart": "#E91E63",
        "📈 Line Chart": "#673AB7",
        "🧹 Clear Fields": "#607D8B",
        "Delete Selected": "#F44336",
        "Update Selected": "#FF5722",
        "🔍 Search": "#2196F3",
        "Show All": "#2196F3",
        "Export to Excel": "#2196F3",
        "📄 Export PDF": "#795548",
        "🌙 Dark / Light Mode": "#212121"
    }

    text = event.widget.cget("text")

    if text in colors:
        event.widget.config(bg=colors[text])
                
def update_time():

    current_time = datetime.now().strftime("%d-%m-%Y  %I:%M:%S %p")

    time_label.config(text=current_time)

    root.after(1000, update_time)

def set_status(message):
    status_bar.config(text=message)
    
def login():

    username = username_entry.get().strip()
    password = hashlib.sha256(password_entry.get().strip().encode()).hexdigest()

    cursor.execute(
        "SELECT * FROM users WHERE username=? AND password=?",
        (username, password)
    )

    user = cursor.fetchone()

    if user:
        messagebox.showinfo("Success", "Login Successful!")
        login_window.destroy()
        root.deiconify()
    else:
        messagebox.showerror(
            "Login Failed",
            "Invalid Username or Password"
        )

def register():

    username = username_entry.get().strip()
    password = hashlib.sha256(password_entry.get().strip().encode()).hexdigest()

    if username == "" or password == "":
        messagebox.showwarning(
            "Warning",
            "Please enter Username and Password"
        )
        return

    try:

        cursor.execute(
            "INSERT INTO users(username, password) VALUES(?, ?)",
            (username, password)
        )

        conn.commit()

        messagebox.showinfo(
            "Success",
            "Registration Successful!")

    except sqlite3.IntegrityError:

        messagebox.showerror(
            "Error",
            "Username already exists!")
login_window = Toplevel(root)

login_window.title("Student Success Dashboard Login")

login_window.geometry("450x550")

login_window.resizable(False, False)

login_window.configure(bg="white")

login_logo = PhotoImage(file="logo.png")
login_logo = login_logo.subsample(8,8)

Label(
    login_window,
    image=login_logo,
    bg="white"
).pack(pady=10)

login_window.login_logo = login_logo


Label(login_window, text="Username", font=("Arial", 12)).pack(pady=10)

username_entry = Entry(login_window, width=30)
username_entry.pack()

Label(login_window, text="Password", font=("Arial", 12)).pack(pady=10)

password_entry = Entry(login_window, width=30, show="*")
password_entry.pack()
show_password = BooleanVar()

Checkbutton(
    login_window,
    text="Show Password",
    variable=show_password,
    bg="white",
    command=lambda: password_entry.config(
        show="" if show_password.get() else "*"
    )
).pack(pady=5)

def forgot_password():

    username = username_entry.get().strip()

    if username == "":
        messagebox.showwarning(
            "Warning",
            "Enter Username First"
        )
        return

    cursor.execute(
        "SELECT * FROM users WHERE username=?",
        (username,)
    )

    user = cursor.fetchone()

    if user:
        messagebox.showinfo(
            "Password Reset",
            "Contact Admin to reset password"
        )
    else:
        messagebox.showerror(
            "Error",
            "Username not found")
        
Button(
    login_window,
    text="Login",
    bg="#4CAF50",
    fg="white",
    font=("Arial",11,"bold"),
    width=18,
    command=login
).pack(pady=10)

Button(
    login_window,
    text="Register",
    bg="#2196F3",
    fg="white",
    font=("Arial",11,"bold"),
    width=18,
    command=register
).pack()
        
Button(
    login_window,
    text="Forgot Password?",
    command=forgot_password,
    fg="blue",
    bg="white",
    bd=0,
    cursor="hand2"
).pack(pady=5)

# Vertical Scrollbar
tree_scroll = Scrollbar(right_frame)
tree_scroll.pack(side=RIGHT, fill=Y)

# Treeview
tree = ttk.Treeview(
    right_frame,
    columns=("Date", "Subject", "Hours", "Status"),
    show="headings",
    height=15,
    yscrollcommand=tree_scroll.set
)

tree.heading("Date", text="Date")
tree.heading("Subject", text="Subject")
tree.heading("Hours", text="Hours")
tree.heading("Status", text="Status")

tree.column("Date", width=120)
tree.column("Subject", width=180)
tree.column("Hours", width=100, anchor="center")
tree.column("Status", width=120, anchor="center")

tree.tag_configure("Completed", background="#C8E6C9")
tree.tag_configure("Pending", background="#FFE0B2")
tree.tag_configure("Missed", background="#FFCDD2")

tree.tag_configure(
    "evenrow",
    background="#F8F9FA")

tree.tag_configure(
    "oddrow",
    background="white")

tree.pack(side=LEFT, fill=BOTH, expand=True)

tree_scroll.config(command=tree.yview)

tree.bind("<<TreeviewSelect>>", select_record)

save_btn = Button(
    left_frame,
    text="💾 Save Data",
    command=save_data,
    font=("Arial",11,"bold"),
    bg="#4CAF50",
    fg="white",
    width=20,
    cursor="hand2")
save_btn.pack(pady=5)

progress_btn = Button(
    left_frame,
    text="📈 Progress Chart",
    command=show_chart,
    font=("Arial",11,"bold"),
    bg="#3F51B5",
    fg="white",
    width=20,
    cursor="hand2")
progress_btn.pack(pady=5)

pie_btn = Button(
    left_frame,
    text="🥧 Pie Chart",
    command=show_pie_chart,
    font=("Arial",11,"bold"),
    bg="#E91E63",
    fg="white",
    width=20,
    cursor="hand2")
pie_btn.pack(pady=5)

line_btn = Button(
    left_frame,
    text="📈 Line Chart",
    command=show_line_chart,
    font=("Arial",11,"bold"),
    bg="#673AB7",
    fg="white",
    width=20,
    cursor="hand2")
line_btn.pack(pady=5)

clear_btn = Button(
    left_frame,
    text="🧹 Clear Fields",
    command=clear_fields,
    font=("Arial",11,"bold"),
    bg="#607D8B",
    fg="white",
    width=20,
    cursor="hand2")
clear_btn.pack(pady=5)

delete_btn = Button(
    left_frame,
    text="Delete Selected",
    command=delete_record,
    font=("Arial",11,"bold"),
    bg="#F44336",
    fg="white",
    width=20,
    cursor="hand2")
delete_btn.pack(pady=5)

update_btn = Button(
    left_frame,
    text="Update Selected",
    command=update_record,
    font=("Arial",11,"bold"),
    bg="#FF5722",
    fg="white",
    width=20,
    cursor="hand2")
update_btn.pack(pady=5)

search_btn = Button(
    left_frame,
    text="🔍 Search",
    command=search_subject,
    font=("Arial",11,"bold"),
    bg="#2196F3",
    fg="white",
    width=20,
    cursor="hand2")
search_btn.pack(pady=5)

showall_btn = Button(
    left_frame,
    text="Show All",
    command=show_all,
    font=("Arial",11,"bold"),
    bg="#2196F3",
    fg="white",
    width=20,
    cursor="hand2")
showall_btn.pack(pady=5)

excel_btn = Button(
    left_frame,
    text="Export to Excel",
    command=export_excel,
    font=("Arial",11,"bold"),
    bg="#2196F3",
    fg="white",
    width=20,
    cursor="hand2")
excel_btn.pack(pady=5)

pdf_btn = Button(
    left_frame,
    text="📄 Export PDF",
    command=export_pdf,
    font=("Arial",11,"bold"),
    bg="#795548",
    fg="white",
    width=20,
    cursor="hand2")
pdf_btn.pack(pady=5)

theme_btn = Button(
    left_frame,
    text="🌙 Dark / Light Mode",
    command=toggle_theme,
    font=("Arial",11,"bold"),
    bg="#212121",
    fg="white",
    width=20,
    cursor="hand2")
theme_btn.pack(pady=5)

buttons = [
    save_btn,
    progress_btn,
    pie_btn,
    line_btn,
    clear_btn,
    delete_btn,
    update_btn,
    search_btn,
    showall_btn,
    excel_btn,
    pdf_btn,
    theme_btn
]

for btn in buttons:
    btn.bind("<Enter>", on_enter)
    btn.bind("<Leave>", on_leave)
show_data()

update_time()
ToolTip(save_btn, "Save Record")

ToolTip(update_btn, "Update Record")

ToolTip(delete_btn, "Delete Record")

ToolTip(search_btn, "Search Record")

ToolTip(progress_btn, "Progress Chart")

ToolTip(excel_btn, "Export Excel")

ToolTip(pdf_btn, "Export PDF")

# Keyboard Shortcuts

root.bind("<Control-s>", lambda event: save_data())

root.bind("<Control-f>", lambda event: search_entry.focus())

root.bind("<Control-e>", lambda event: export_excel())

root.bind("<Control-p>", lambda event: export_pdf())

root.bind("<Delete>", lambda event: delete_record())

def on_closing():

    if messagebox.askokcancel(
        "Exit",
        "Do you really want to exit?"
    ):
        conn.close()
        root.destroy()

root.protocol("WM_DELETE_WINDOW", on_closing)
status_bar = Label(
    root,
    text="Ready",
    bd=1,
    relief=SUNKEN,
    anchor=W,
    font=("Arial", 10),
    bg="#E0E0E0")

status_bar.pack(side=BOTTOM, fill=X)

root.mainloop()