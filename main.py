"""
MATRIMONY MEMBER REGISTER TOOL - FINAL FIXED VERSION
Photo upload fully visible + click on photo box opens gallery
"""

import os
import shutil
import sqlite3
from datetime import date, datetime
import tkinter as tk
from tkinter import ttk, messagebox, filedialog

from PIL import Image, ImageTk
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment

# ------------------ CONSTANTS ------------------
APP_DIR = os.path.dirname(os.path.abspath(__file__))
PHOTO_DIR = os.path.join(APP_DIR, "photos")
DB_PATH = os.path.join(APP_DIR, "matrimony.db")

MAROON = "#800000"
DARK_MAROON = "#5a0000"
GOLD = "#D4AF37"
LIGHT_GOLD = "#F5E6B3"
CREAM = "#FFF8E7"
WHITE = "#FFFFFF"
TEXT_DARK = "#2B2B2B"

FONT_TITLE = ("Segoe UI", 18, "bold")
FONT_HEADER = ("Segoe UI", 12, "bold")
FONT_NORMAL = ("Segoe UI", 10)
FONT_BUTTON = ("Segoe UI", 11, "bold")
FONT_STAT_NUM = ("Segoe UI", 22, "bold")
FONT_STAT_LBL = ("Segoe UI", 10)

# ------------------ DATABASE ------------------
class Database:
    def __init__(self, db_path):
        self.conn = sqlite3.connect(db_path)
        self.conn.row_factory = sqlite3.Row
        self.create_table()

    def create_table(self):
        cur = self.conn.cursor()
        cur.execute("""
            CREATE TABLE IF NOT EXISTS members (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                username TEXT UNIQUE NOT NULL,
                full_name TEXT NOT NULL,
                age INTEGER NOT NULL,
                dob TEXT NOT NULL,
                joining_date TEXT NOT NULL,
                photo_path TEXT
            )
        """)
        self.conn.commit()

    def add_member(self, username, full_name, age, dob, joining_date, photo_path):
        cur = self.conn.cursor()
        cur.execute("""
            INSERT INTO members (username, full_name, age, dob, joining_date, photo_path)
            VALUES (?, ?, ?, ?, ?, ?)
        """, (username, full_name, age, dob, joining_date, photo_path))
        self.conn.commit()
        return cur.lastrowid

    def update_member(self, member_id, username, full_name, age, dob, joining_date, photo_path):
        cur = self.conn.cursor()
        cur.execute("""
            UPDATE members SET username=?, full_name=?, age=?, dob=?, joining_date=?, photo_path=?
            WHERE id=?
        """, (username, full_name, age, dob, joining_date, photo_path, member_id))
        self.conn.commit()

    def delete_member(self, member_id):
        cur = self.conn.cursor()
        cur.execute("DELETE FROM members WHERE id=?", (member_id,))
        self.conn.commit()

    def get_all(self):
        cur = self.conn.cursor()
        cur.execute("SELECT * FROM members ORDER BY id ASC")
        return cur.fetchall()

    def get_by_id(self, member_id):
        cur = self.conn.cursor()
        cur.execute("SELECT * FROM members WHERE id=?", (member_id,))
        return cur.fetchone()

    def get_by_username(self, username):
        cur = self.conn.cursor()
        cur.execute("SELECT * FROM members WHERE username LIKE ? ORDER BY id ASC", (f"%{username}%",))
        return cur.fetchall()

    def get_by_name(self, name):
        cur = self.conn.cursor()
        cur.execute("SELECT * FROM members WHERE full_name LIKE ? ORDER BY id ASC", (f"%{name}%",))
        return cur.fetchall()

    def get_by_joining_date(self, jdate):
        cur = self.conn.cursor()
        cur.execute("SELECT * FROM members WHERE joining_date LIKE ? ORDER BY id ASC", (f"%{jdate}%",))
        return cur.fetchall()

    def count_total(self):
        cur = self.conn.cursor()
        cur.execute("SELECT COUNT(*) FROM members")
        return cur.fetchone()[0]

    def count_today(self):
        cur = self.conn.cursor()
        today = date.today().isoformat()
        cur.execute("SELECT COUNT(*) FROM members WHERE joining_date=?", (today,))
        return cur.fetchone()[0]

    def close(self):
        self.conn.close()

# ------------------ HELPERS ------------------
def ensure_photo_dir():
    if not os.path.exists(PHOTO_DIR):
        os.makedirs(PHOTO_DIR)

def copy_photo(src_path, username):
    ensure_photo_dir()
    ext = os.path.splitext(src_path)[1].lower()
    filename = f"{username}_{datetime.now().strftime('%Y%m%d%H%M%S')}{ext}"
    dest = os.path.join(PHOTO_DIR, filename)
    try:
        shutil.copy2(src_path, dest)
        return dest
    except Exception as e:
        messagebox.showerror("Photo Error", f"Could not copy photo:\n{e}")
        return None

def make_thumbnail(path, size=(80, 80)):
    if not path or not os.path.exists(path):
        return None
    try:
        img = Image.open(path)
        img.thumbnail(size, Image.LANCZOS)
        return ImageTk.PhotoImage(img)
    except Exception:
        return None

def validate_date(s):
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y"):
        try:
            datetime.strptime(s, fmt)
            return True
        except ValueError:
            continue
    return False

def normalize_date(s):
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y"):
        try:
            return datetime.strptime(s, fmt).strftime("%Y-%m-%d")
        except ValueError:
            continue
    return s

# ------------------ MEMBER FORM (FIXED PHOTO BUTTON) ------------------
class MemberForm(tk.Toplevel):
    def __init__(self, parent, db, member=None):
        super().__init__(parent)
        self.db = db
        self.member = member
        self.result = False
        self.photo_source_path = None
        self.photo_preview = None

        self.title("Edit Member" if member else "Add New Member")
        self.resizable(False, False)
        self.configure(bg=CREAM)
        self.transient(parent)
        self.grab_set()

        self.build_ui()
        if member:
            self.populate()
        self.center_window()

    def center_window(self):
        self.update_idletasks()
        w, h = 620, 760
        x = (self.winfo_screenwidth() - w) // 2
        y = max(0, (self.winfo_screenheight() - h) // 2)
        self.geometry(f"{w}x{h}+{x}+{y}")

    def build_ui(self):
        # Header
        header = tk.Frame(self, bg=MAROON, height=55)
        header.pack(fill="x")
        header.pack_propagate(False)
        title_txt = "EDIT MEMBER / સભ્ય સંપાદિત કરો" if self.member else "ADD NEW MEMBER / નવો સભ્ય ઉમેરો"
        tk.Label(header, text=title_txt, font=FONT_HEADER, bg=MAROON, fg=GOLD).pack(expand=True)

        # FOOTER FIRST (Save/Cancel kabhi nahi katega)
        footer = tk.Frame(self, bg=CREAM, pady=10)
        footer.pack(fill="x", side="bottom")

        tk.Button(footer, text="💾 Save / સાચવો", font=FONT_BUTTON,
                  bg=MAROON, fg=GOLD, activebackground=DARK_MAROON, activeforeground=GOLD,
                  relief="flat", cursor="hand2", command=self.save)\
            .pack(side="left", padx=(30, 10), ipady=8, ipadx=25)

        tk.Button(footer, text="Cancel / રદ કરો", font=FONT_BUTTON,
                  bg="#888", fg=WHITE, activebackground="#555", activeforeground=WHITE,
                  relief="flat", cursor="hand2", command=self.destroy)\
            .pack(side="left", ipady=8, ipadx=25)

        # BODY
        body = tk.Frame(self, bg=CREAM, padx=25, pady=5)
        body.pack(fill="both", expand=True)

        self.username_var = tk.StringVar()
        self.fullname_var = tk.StringVar()
        self.age_var = tk.StringVar()
        self.dob_var = tk.StringVar()
        self.jdate_var = tk.StringVar()

        rows = [
            ("Username / વપરાશકર્તા નામ *", self.username_var),
            ("Full Name / પૂરું નામ *", self.fullname_var),
            ("Age / ઉંમર *", self.age_var),
            ("Date of Birth / જન્મ તારીખ * (YYYY-MM-DD)", self.dob_var),
            ("Membership Joining Date / સભ્યપદ તારીખ * (YYYY-MM-DD)", self.jdate_var),
        ]

        for label, var in rows:
            tk.Label(body, text=label, font=FONT_NORMAL, bg=CREAM, fg=TEXT_DARK, anchor="w")\
                .pack(fill="x", pady=(4, 1))
            tk.Entry(body, textvariable=var, font=FONT_NORMAL, relief="solid", bd=1, bg=WHITE)\
                .pack(fill="x", ipady=4)

        # PHOTO SECTION - CLEAR BUTTONS
        tk.Label(body, text="Biodata Photo / બાયોડેટા ફોટો", font=FONT_NORMAL,
                 bg=CREAM, fg=TEXT_DARK, anchor="w").pack(fill="x", pady=(8, 2))

        photo_frame = tk.Frame(body, bg=CREAM)
        photo_frame.pack(fill="x")

        # Clickable Preview Box
        self.photo_canvas = tk.Label(photo_frame, width=100, height=90,
                                     bg=WHITE, relief="solid", bd=2,
                                     text="Click Here\nTo Add Photo", fg="#888",
                                     font=FONT_NORMAL, cursor="hand2")
        self.photo_canvas.pack(side="left", padx=(0, 15))
        self.photo_canvas.bind("<Button-1>", lambda e: self.choose_photo())

        # Photo Buttons Column
        btn_col = tk.Frame(photo_frame, bg=CREAM)
        btn_col.pack(side="left", fill="x", expand=True)

        tk.Button(btn_col, text="📁 Choose Photo from Gallery", font=FONT_BUTTON,
                  bg=GOLD, fg=TEXT_DARK, activebackground=LIGHT_GOLD,
                  relief="flat", cursor="hand2", command=self.choose_photo)\
            .pack(fill="x", pady=4, ipady=10)

        tk.Button(btn_col, text="✖ Remove Photo", font=FONT_NORMAL,
                  bg="#e0c0c0", fg=TEXT_DARK, relief="flat",
                  cursor="hand2", command=self.remove_photo)\
            .pack(fill="x", pady=4, ipady=6)

    def populate(self):
        m = self.member
        self.username_var.set(m["username"])
        self.fullname_var.set(m["full_name"])
        self.age_var.set(str(m["age"]))
        self.dob_var.set(m["dob"])
        self.jdate_var.set(m["joining_date"])
        self.photo_source_path = m["photo_path"]
        self.update_photo_preview()

    def choose_photo(self):
        path = filedialog.askopenfilename(
            title="Select Biodata Photo from Gallery",
            filetypes=[("Image Files", "*.jpg *.jpeg *.png *.bmp *.gif")]
        )
        if path:
            self.photo_source_path = path
            self.update_photo_preview()

    def remove_photo(self):
        self.photo_source_path = None
        self.photo_preview = None
        self.photo_canvas.configure(image="", text="Click Here\nTo Add Photo")

    def update_photo_preview(self):
        if self.photo_source_path and os.path.exists(self.photo_source_path):
            try:
                img = Image.open(self.photo_source_path)
                img.thumbnail((90, 90), Image.LANCZOS)
                self.photo_preview = ImageTk.PhotoImage(img)
                self.photo_canvas.configure(image=self.photo_preview, text="")
            except Exception:
                self.photo_canvas.configure(image="", text="Invalid Image")
        else:
            self.photo_canvas.configure(image="", text="Click Here\nTo Add Photo")

    def save(self):
        username = self.username_var.get().strip()
        full_name = self.fullname_var.get().strip()
        age_s = self.age_var.get().strip()
        dob = self.dob_var.get().strip()
        jdate = self.jdate_var.get().strip()

        if not username or not full_name or not age_s or not dob or not jdate:
            messagebox.showwarning("Validation", "All fields marked * are required.")
            return
        if not age_s.isdigit() or not (1 <= int(age_s) <= 120):
            messagebox.showwarning("Validation", "Age must be between 1 and 120.")
            return
        if not validate_date(dob):
            messagebox.showwarning("Validation", "Date of Birth must be YYYY-MM-DD.")
            return
        if not validate_date(jdate):
            messagebox.showwarning("Validation", "Membership Joining Date must be YYYY-MM-DD.")
            return

        # Normalize dates
        dob = normalize_date(dob)
        jdate = normalize_date(jdate)
        age = int(age_s)

        if not self.member:
            existing = self.db.get_by_username(username)
            if any(r["username"].lower() == username.lower() for r in existing):
                messagebox.showwarning("Duplicate", "Username already exists.")
                return

        photo_path_final = self.photo_source_path
        if self.member:
            if self.photo_source_path == self.member["photo_path"]:
                photo_path_final = self.member["photo_path"]
            elif self.photo_source_path:
                photo_path_final = copy_photo(self.photo_source_path, username)
        else:
            if self.photo_source_path:
                photo_path_final = copy_photo(self.photo_source_path, username)

        try:
            if self.member:
                self.db.update_member(self.member["id"], username, full_name, age, dob, jdate, photo_path_final)
            else:
                self.db.add_member(username, full_name, age, dob, jdate, photo_path_final)
        except sqlite3.IntegrityError:
            messagebox.showerror("Error", "Username must be unique.")
            return
        except Exception as e:
            messagebox.showerror("Error", f"Could not save:\n{e}")
            return

        self.result = True
        self.destroy()

# ------------------ PHOTO VIEWER ------------------
class PhotoViewer(tk.Toplevel):
    def __init__(self, parent, path, title_text):
        super().__init__(parent)
        self.title(title_text)
        self.configure(bg=CREAM)
        self.geometry("520x600")
        self.resizable(False, False)

        tk.Label(self, text=title_text, font=FONT_HEADER, bg=MAROON, fg=GOLD).pack(fill="x", ipady=10)

        if not path or not os.path.exists(path):
            tk.Label(self, text="Photo not available.", font=FONT_NORMAL, bg=CREAM, fg=TEXT_DARK).pack(expand=True)
        else:
            try:
                img = Image.open(path)
                img.thumbnail((480, 480), Image.LANCZOS)
                self._photo = ImageTk.PhotoImage(img)
                tk.Label(self, image=self._photo, bg=CREAM).pack(expand=True, pady=10)
            except Exception as e:
                tk.Label(self, text=f"Could not load photo:\n{e}", font=FONT_NORMAL, bg=CREAM, fg="red").pack(expand=True)

        tk.Button(self, text="Close / બંધ કરો", font=FONT_BUTTON, bg=MAROON, fg=GOLD,
                  relief="flat", command=self.destroy).pack(pady=15, ipadx=30, ipady=8)

# ------------------ MAIN APP ------------------
class MatrimonyApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Matrimony Member Register Tool / મેટ્રિમોની સભ્ય રજિસ્ટર")
        self.geometry("1200x740")
        self.minsize(1000, 640)
        self.configure(bg=CREAM)

        ensure_photo_dir()
        self.db = Database(DB_PATH)
        self.photo_cache = {}
        self.filtered_rows = []

        self.build_ui()
        self.refresh_all()
        self.protocol("WM_DELETE_WINDOW", self.on_close)

    def build_ui(self):
        header = tk.Frame(self, bg=MAROON, height=70)
        header.pack(fill="x")
        header.pack_propagate(False)
        tk.Label(header, text="💍  MATRIMONY MEMBER REGISTER  |  મેટ્રિમોની સભ્ય રજિસ્ટર",
                 font=FONT_TITLE, bg=MAROON, fg=GOLD).pack(expand=True)

        dash = tk.Frame(self, bg=CREAM, pady=12)
        dash.pack(fill="x", padx=20)

        self.total_card = self.make_stat_card(dash, "Total Members / કુલ સભ્યો", "0")
        self.total_card.pack(side="left", padx=(0, 15))

        self.today_card = self.make_stat_card(dash, "Today's New Members / આજના નવા સભ્યો", "0")
        self.today_card.pack(side="left")

        actions = tk.Frame(self, bg=CREAM)
        actions.pack(fill="x", padx=20, pady=(0, 10))

        btn_defs = [
            ("➕ Add New Member", self.add_member, MAROON, GOLD),
            ("✏ Edit", self.edit_member, "#9b7200", WHITE),
            ("🗑 Delete", self.delete_member, "#a00000", WHITE),
            ("🖼 View Photo", self.view_photo, GOLD, TEXT_DARK),
            ("📊 Export Excel", self.export_excel, "#1b6e1b", WHITE),
        ]
        for text, cmd, bg, fg in btn_defs:
            tk.Button(actions, text=text, font=FONT_BUTTON, bg=bg, fg=fg, relief="flat",
                      cursor="hand2", activebackground=DARK_MAROON if bg == MAROON else "#888",
                      command=cmd).pack(side="left", padx=6, ipady=10, ipadx=10)

        search = tk.Frame(self, bg=LIGHT_GOLD, padx=15, pady=10)
        search.pack(fill="x", padx=20)

        tk.Label(search, text="🔍 Search by:", font=FONT_HEADER, bg=LIGHT_GOLD, fg=DARK_MAROON).pack(side="left")

        self.search_type = ttk.Combobox(search,
            values=["Username / વપરાશકર્તા", "Full Name / પૂરું નામ", "Membership Date / સભ્યપદ તારીખ"],
            state="readonly", width=26, font=FONT_NORMAL)
        self.search_type.current(0)
        self.search_type.pack(side="left", padx=10)

        self.search_var = tk.StringVar()
        self.search_entry = tk.Entry(search, textvariable=self.search_var, font=FONT_NORMAL,
                                     width=30, relief="solid", bd=1)
        self.search_entry.pack(side="left", padx=6, ipady=5)
        self.search_entry.bind("<Return>", lambda e: self.do_search())

        tk.Button(search, text="Search", font=FONT_BUTTON, bg=MAROON, fg=GOLD,
                  relief="flat", cursor="hand2", command=self.do_search)\
            .pack(side="left", padx=5, ipady=5, ipadx=15)
        tk.Button(search, text="Clear", font=FONT_BUTTON, bg="#888", fg=WHITE,
                  relief="flat", cursor="hand2", command=self.clear_search)\
            .pack(side="left", padx=5, ipady=5, ipadx=15)

        table_frame = tk.Frame(self, bg=CREAM)
        table_frame.pack(fill="both", expand=True, padx=20, pady=10)

        style = ttk.Style()
        style.theme_use("clam")
        style.configure("Custom.Treeview", background=WHITE, foreground=TEXT_DARK,
                        rowheight=90, fieldbackground=WHITE, font=FONT_NORMAL)
        style.configure("Custom.Treeview.Heading", background=MAROON, foreground=GOLD,
                        font=("Segoe UI", 10, "bold"))
        style.map("Custom.Treeview.Heading", background=[("active", DARK_MAROON)])

        columns = ("sr", "username", "full_name", "age", "dob", "jdate", "photo")
        headings = {"sr": "Sr. No.", "username": "Username", "full_name": "Full Name",
                    "age": "Age", "dob": "Date of Birth", "jdate": "Joining Date", "photo": "Biodata Photo"}
        widths = {"sr": 60, "username": 130, "full_name": 180, "age": 60,
                  "dob": 120, "jdate": 130, "photo": 110}

        self.tree = ttk.Treeview(table_frame, columns=columns, show="tree headings",
                                 style="Custom.Treeview")
        self.tree.heading("#0", text="Photo")
        self.tree.column("#0", width=100, anchor="center")
        for col in columns:
            self.tree.heading(col, text=headings[col])
            self.tree.column(col, width=widths[col], anchor="center" if col != "full_name" else "w")

        vsb = ttk.Scrollbar(table_frame, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=vsb.set)
        self.tree.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")
        self.tree.bind("<Double-1>", lambda e: self.edit_member())

        footer = tk.Frame(self, bg=MAROON, height=28)
        footer.pack(fill="x", side="bottom")
        footer.pack_propagate(False)
        self.status_var = tk.StringVar(value="Ready / તૈયાર")
        tk.Label(footer, textvariable=self.status_var, font=("Segoe UI", 9),
                 bg=MAROON, fg=GOLD).pack(side="left", padx=10)

    def make_stat_card(self, parent, label, value):
        card = tk.Frame(parent, bg=MAROON, padx=25, pady=10)
        tk.Label(card, text=label, font=FONT_STAT_LBL, bg=MAROON, fg=LIGHT_GOLD).pack(anchor="w")
        val_lbl = tk.Label(card, text=value, font=FONT_STAT_NUM, bg=MAROON, fg=GOLD)
        val_lbl.pack(anchor="w")
        card.value_label = val_lbl
        return card

    def refresh_all(self):
        self.update_counts()
        self.load_table(self.db.get_all())

    def update_counts(self):
        self.total_card.value_label.configure(text=str(self.db.count_total()))
        self.today_card.value_label.configure(text=str(self.db.count_today()))

    def load_table(self, rows):
        for iid in self.tree.get_children():
            self.tree.delete(iid)
        self.photo_cache.clear()
        self.filtered_rows = list(rows)

        for idx, r in enumerate(rows, start=1):
            thumb = make_thumbnail(r["photo_path"], (80, 80))
            if thumb:
                self.photo_cache[str(r["id"])] = thumb
            self.tree.insert("", "end", iid=str(r["id"]), text="",
                             image=thumb if thumb else "",
                             values=(idx, r["username"], r["full_name"], r["age"],
                                     r["dob"], r["joining_date"], "Yes" if thumb else "No Photo"))

        self.status_var.set(f"Showing {len(rows)} member(s)")

    def add_member(self):
        form = MemberForm(self, self.db)
        self.wait_window(form)
        if form.result:
            self.refresh_all()
            messagebox.showinfo("Success", "Member added successfully.")

    def get_selected_id(self):
        sel = self.tree.selection()
        if not sel:
            messagebox.showinfo("Select", "Please select a member row first.")
            return None
        return int(sel[0])

    def edit_member(self):
        mid = self.get_selected_id()
        if not mid:
            return
        member = self.db.get_by_id(mid)
        if not member:
            return
        form = MemberForm(self, self.db, member=member)
        self.wait_window(form)
        if form.result:
            self.refresh_all()
            messagebox.showinfo("Updated", "Member details updated.")

    def delete_member(self):
        mid = self.get_selected_id()
        if not mid:
            return
        member = self.db.get_by_id(mid)
        if not member:
            return
        if not messagebox.askyesno("Confirm Delete", f"Delete member '{member['full_name']}'?"):
            return
        if member["photo_path"] and os.path.exists(member["photo_path"]):
            try:
                os.remove(member["photo_path"])
            except Exception:
                pass
        self.db.delete_member(mid)
        self.refresh_all()
        messagebox.showinfo("Deleted", "Member deleted.")

    def view_photo(self):
        mid = self.get_selected_id()
        if not mid:
            return
        member = self.db.get_by_id(mid)
        if not member:
            return
        PhotoViewer(self, member["photo_path"],
                    f"Biodata Photo — {member['full_name']} ({member['username']})")

    def do_search(self):
        query = self.search_var.get().strip()
        if not query:
            self.load_table(self.db.get_all())
            return
        idx = self.search_type.current()
        if idx == 0:
            rows = self.db.get_by_username(query)
        elif idx == 1:
            rows = self.db.get_by_name(query)
        else:
            rows = self.db.get_by_joining_date(query)
        self.load_table(rows)
        if not rows:
            messagebox.showinfo("No Results", "No matching members found.")

    def clear_search(self):
        self.search_var.set("")
        self.load_table(self.db.get_all())

    def export_excel(self):
        rows = self.db.get_all()
        if not rows:
            messagebox.showinfo("Export", "No members to export.")
            return
        default_name = f"matrimony_members_{date.today().isoformat()}.xlsx"
        path = filedialog.asksaveasfilename(title="Save Excel File",
            defaultextension=".xlsx", initialfile=default_name,
            filetypes=[("Excel Workbook", "*.xlsx")])
        if not path:
            return
        try:
            wb = Workbook()
            ws = wb.active
            ws.title = "Matrimony Members"
            headers = ["Sr. No.", "Username", "Full Name", "Age",
                       "Date of Birth", "Membership Joining Date", "Biodata Photo Path"]
            ws.append(headers)
            header_fill = PatternFill("solid", fgColor="800000")
            header_font = Font(color="D4AF37", bold=True, size=12)
            for cell in ws[1]:
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal="center", vertical="center")
            for i, r in enumerate(rows, start=1):
                ws.append([i, r["username"], r["full_name"], r["age"],
                           r["dob"], r["joining_date"], r["photo_path"] or ""])
            widths = [8, 20, 25, 8, 15, 22, 50]
            for i, w in enumerate(widths, start=1):
                ws.column_dimensions[chr(64 + i)].width = w
            ws.append([])
            ws.append(["Total Members:", len(rows)])
            ws.append(["Members Joined Today:", self.db.count_today()])
            wb.save(path)
            messagebox.showinfo("Export Successful", f"Exported {len(rows)} member(s) to:\n{path}")
        except Exception as e:
            messagebox.showerror("Export Failed", f"Could not export:\n{e}")

    def on_close(self):
        self.db.close()
        self.destroy()

# ------------------ ENTRY POINT ------------------
def main():
    app = MatrimonyApp()
    app.mainloop()

if __name__ == "__main__":
    main()