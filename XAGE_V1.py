import calendar
import datetime
import io
import json
import os
from pathlib import Path
import queue
import threading
import time
from concurrent.futures import ThreadPoolExecutor, as_completed

import tkinter as tk
from tkinter import Canvas, IntVar, StringVar, Toplevel, filedialog, messagebox, ttk
from openpyxl import Workbook, load_workbook
from PIL import Image, ImageDraw, ImageFont, ImageTk
import requests

# --- CONFIG & ENDPOINTS ---
WEB_APP_URL = "https://script.google.com/macros/s/AKfycbx70cftSfL6Wns0-A2h8XkM58S2jL3y16RkwOPIq38pc-DLSrNJ94E39ytO6v2ciwcm/exec"

API_CNAME = "https://ez-co.tin.group/console/case/v2/action/record"
API_BILL = "https://ez-co.tin.group/console/case/v2/basic/billRepaidInfo"
API_USERINFO = "https://ez-co.tin.group/console/case/v2/userInfo"
API_DEBT = "https://ez-co.tin.group/console/case/v2/list"
API_CASE_INFO = "https://ez-co.tin.group/console/case/v2/info"
API_CONTACT = "https://ez-co.tin.group/console/case/v2/basic/contactInfo"
API_SKORLIFE = "https://collection.skorcard.app/api/contacts"
API_SKORLIFE_REPAYMENTS = "https://collection.skorcard.app/api/contacts"
DEFAULT_OUTPUT = "hasil_scraping_lengkap.xlsx"

DEFAULT_WORKERS = 4
DEFAULT_RETRIES = 3
DEFAULT_TIMEOUT = 30

def _xage_v7_save_line1(service_key, cookie_val, x_user_id="", x_country_id=""):
    """Sync admin_master cookie from XAGE V1 (Old) directly into Line 1 of shared xage_lines.json."""
    try:
        app_dir = Path(os.environ.get("APPDATA") or Path.home()) / "XAGE"
        app_dir.mkdir(parents=True, exist_ok=True)
        fp = app_dir / "xage_lines.json"
        if fp.exists():
            data = json.loads(fp.read_text(encoding="utf-8"))
        else:
            data = {
                "tin": {
                    "active_line": 1,
                    "lines": {
                        "1": {"cookie": "", "x_user_id": "18719", "x_country_id": "1"},
                        "2": {"cookie": "", "x_user_id": "", "x_country_id": ""},
                        "3": {"cookie": "", "x_user_id": "", "x_country_id": ""},
                    },
                },
                "skor": {
                    "active_line": 1,
                    "lines": {
                        "1": {"cookie": "", "x_user_id": "18719", "x_country_id": "1"},
                        "2": {"cookie": "", "x_user_id": "", "x_country_id": ""},
                        "3": {"cookie": "", "x_user_id": "", "x_country_id": ""},
                    },
                },
            }
        svc = data.setdefault(service_key, {"active_line": 1, "lines": {}})
        l1 = svc.setdefault("lines", {}).setdefault("1", {"cookie": "", "x_user_id": "18719", "x_country_id": "1"})
        l1["cookie"] = str(cookie_val or "").strip()
        if x_user_id:
            l1["x_user_id"] = str(x_user_id).strip()
        if x_country_id:
            l1["x_country_id"] = str(x_country_id).strip()
        svc["active_line"] = 1
        fp.write_text(json.dumps(data, indent=2, ensure_ascii=False), encoding="utf-8")
    except Exception:
        pass



class LoginWindow:
    """Jendela Login yang terhubung ke Google Apps Script untuk autentikasi user."""
    def __init__(self, root):
        self.root = root
        self.root.title("XAGE - Login Sistem")
        self.root.geometry("380x420")
        self.root.resizable(False, False)
        self.root.configure(bg="#0F172A")

        # Center window
        self.root.update_idletasks()
        w = self.root.winfo_width()
        h = self.root.winfo_height()
        x = (self.root.winfo_screenwidth() // 2) - (w // 2)
        y = (self.root.winfo_screenheight() // 2) - (h // 2)
        self.root.geometry(f"{w}x{h}+{x}+{y}")

        self.username_var = StringVar()
        self.password_var = StringVar()

        main_frm = tk.Frame(self.root, bg="#0F172A")
        main_frm.pack(fill="both", expand=True, padx=30, pady=30)

        tk.Label(main_frm, text="⚡ XAGE SYSTEM", bg="#0F172A", fg="white", font=("Segoe UI", 16, "bold")).pack(pady=(0, 5))
        tk.Label(main_frm, text="Silakan masuk dengan akun Anda", bg="#0F172A", fg="#94A3B8", font=("Segoe UI", 9)).pack(pady=(0, 25))

        tk.Label(main_frm, text="Username", bg="#0F172A", fg="#CBD5E1", font=("Segoe UI", 9, "bold")).pack(anchor="w", pady=(0, 4))
        self.entry_user = ttk.Entry(main_frm, textvariable=self.username_var, font=("Segoe UI", 10))
        self.entry_user.pack(fill="x", ipady=4, pady=(0, 15))
        self.entry_user.focus()

        tk.Label(main_frm, text="Password", bg="#0F172A", fg="#CBD5E1", font=("Segoe UI", 9, "bold")).pack(anchor="w", pady=(0, 4))
        self.entry_pass = ttk.Entry(main_frm, textvariable=self.password_var, show="*", font=("Segoe UI", 10))
        self.entry_pass.pack(fill="x", ipady=4, pady=(0, 25))
        self.entry_pass.bind("<Return>", lambda e: self.do_login())

        btn_login = tk.Button(main_frm, text="LOG IN", command=self.do_login, bg="#2563EB", fg="white", font=("Segoe UI", 10, "bold"), relief="flat", pady=8, cursor="hand2")
        btn_login.pack(fill="x")

        tk.Label(main_frm, text="© 2026 XAGE Collector Tool", bg="#0F172A", fg="#64748B", font=("Segoe UI", 8)).pack(side="bottom", pady=(10, 0))

    def do_login(self):
        user = self.username_var.get().strip()
        pwd = self.password_var.get().strip()

        if not user or not pwd:
            messagebox.showwarning("Peringatan", "Username dan Password wajib diisi!")
            return

        try:
            payload = {
                "action": "login",
                "username": user,
                "password": pwd
            }
            resp = requests.post(WEB_APP_URL, json=payload, timeout=15)
            res_json = resp.json()

            if res_json.get("status") == "success":
                role = res_json.get("role", "agent").lower()
                cookie = res_json.get("cookie", "")
                username = res_json.get("username", user)
                
                messagebox.showinfo("Sukses", f"Login berhasil! Selamat datang, {username} ({role})")
                self.root.destroy()
                
                # Buka Jendela Utama Aplikasi ModernApp
                main_root = tk.Tk()
                ModernApp(main_root, role=role, master_cookie=cookie, username=username)
                main_root.mainloop()
            else:
                messagebox.showerror("Gagal Login", res_json.get("message", "Username atau password salah!"))
        except Exception as e:
            messagebox.showerror("Error Koneksi", f"Gagal terhubung ke server Google Apps Script:\n{str(e)}")


class CustomDatePicker(Toplevel):
    """Pop-up Date Picker bawaan Tkinter tanpa library eksternal."""
    def __init__(self, parent, target_var):
        super().__init__(parent)
        self.target_var = target_var
        self.title("Pilih Tanggal")
        self.geometry("260x240")
        self.resizable(False, False)
        self.grab_set()
        
        self.now = datetime.date.today()
        self.year = self.now.year
        self.month = self.now.month

        hdr = tk.Frame(self, bg="#0F172A")
        hdr.pack(fill="x")
        
        btn_prev = tk.Button(hdr, text="◄", bg="#0F172A", fg="white", relief="flat", command=self.prev_month)
        btn_prev.pack(side="left", padx=5)
        
        self.lbl_month = tk.Label(hdr, text="", bg="#0F172A", fg="white", font=("Segoe UI", 9, "bold"))
        self.lbl_month.pack(side="left", expand=True)
        
        btn_next = tk.Button(hdr, text="►", bg="#0F172A", fg="white", relief="flat", command=self.next_month)
        btn_next.pack(side="right", padx=5)

        self.body = tk.Frame(self, bg="white")
        self.body.pack(fill="both", expand=True)
        self.render_calendar()

    def render_calendar(self):
        for w in self.body.winfo_children():
            w.destroy()
            
        self.lbl_month.config(text=f"{calendar.month_name[self.month]} {self.year}")
        
        days = ["Min", "Sen", "Sel", "Rab", "Kam", "Jum", "Sab"]
        for col, day in enumerate(days):
            tk.Label(self.body, text=day, bg="white", fg="#64748B", font=("Segoe UI", 8, "bold")).grid(row=0, column=col, padx=2, pady=2)
            
        cal = calendar.Calendar(firstweekday=6)
        month_days = cal.monthdayscalendar(self.year, self.month)
        
        for row_idx, week in enumerate(month_days, start=1):
            for col_idx, day in enumerate(week):
                if day != 0:
                    btn = tk.Button(
                        self.body, text=str(day), width=3, bg="#F1F5F9", relief="flat",
                        command=lambda d=day: self.select_date(d)
                    )
                    if day == self.now.day and self.month == self.now.month and self.year == self.now.year:
                        btn.config(bg="#2563EB", fg="white")
                    btn.grid(row=row_idx, column=col_idx, padx=2, pady=2)

    def prev_month(self):
        if self.month == 1:
            self.month = 12
            self.year -= 1
        else:
            self.month -= 1
        self.render_calendar()

    def next_month(self):
        if self.month == 12:
            self.month = 1
            self.year += 1
        else:
            self.month += 1
        self.render_calendar()

    def select_date(self, day):
        selected_str = f"{self.year:04d}-{self.month:02d}-{day:02d}"
        self.target_var.set(selected_str)
        self.destroy()


class MultiSelectCollectorDialog(Toplevel):
    """Pop-up dialog multi-select collector dengan checkbox, search, dan select all seperti Google Sheets."""
    def __init__(self, parent, title, collectors_list, current_selected=None):
        super().__init__(parent)
        self.title(title)
        self.geometry("380x480")
        self.resizable(False, False)
        self.grab_set()
        self.configure(bg="#F8FAFC")

        self.all_collectors = collectors_list
        self.selected_collectors = []
        
        if isinstance(current_selected, str):
            self.current_selected = [s.strip() for s in current_selected.split(",") if s.strip()]
        else:
            self.current_selected = current_selected or []

        top_frm = tk.Frame(self, bg="#F8FAFC")
        top_frm.pack(fill="x", padx=12, pady=12)

        tk.Label(top_frm, text="Cari Collector:", bg="#F8FAFC", fg="#334155", font=("Segoe UI", 9, "bold")).pack(anchor="w", pady=(0, 4))
        
        self.search_var = StringVar()
        self.search_var.trace("w", self.filter_list)
        search_entry = ttk.Entry(top_frm, textvariable=self.search_var, font=("Segoe UI", 9))
        search_entry.pack(fill="x", pady=(0, 8), ipady=2)

        btn_action_frm = tk.Frame(top_frm, bg="#F8FAFC")
        btn_action_frm.pack(fill="x")

        tk.Button(btn_action_frm, text="Select All", command=self.select_all, bg="#E2E8F0", fg="#1E293B", relief="flat", font=("Segoe UI", 8, "bold"), padx=8, pady=2, cursor="hand2").pack(side="left")
        tk.Button(btn_action_frm, text="Clear All", command=self.clear_all, bg="#E2E8F0", fg="#1E293B", relief="flat", font=("Segoe UI", 8, "bold"), padx=8, pady=2, cursor="hand2").pack(side="left", padx=6)

        canvas_outer = tk.Frame(self, bg="white", highlightbackground="#CBD5E1", highlightthickness=1)
        canvas_outer.pack(fill="both", expand=True, padx=12, pady=(0, 12))

        self.canvas = Canvas(canvas_outer, bg="white", highlightthickness=0)
        self.scrollbar = ttk.Scrollbar(canvas_outer, orient="vertical", command=self.canvas.yview)
        self.scroll_frame = tk.Frame(self.canvas, bg="white")

        self.scroll_frame.bind(
            "<Configure>",
            lambda e: self.canvas.configure(scrollregion=self.canvas.bbox("all"))
        )
        canvas_window = self.canvas.create_window((0, 0), window=self.scroll_frame, anchor="nw")
        self.canvas.bind("<Configure>", lambda e: self.canvas.itemconfig(canvas_window, width=e.width))
        self.canvas.configure(yscrollcommand=self.scrollbar.set)

        self.scrollbar.pack(side="right", fill="y")
        self.canvas.pack(side="left", fill="both", expand=True)

        bot_frm = tk.Frame(self, bg="#F8FAFC")
        bot_frm.pack(fill="x", padx=12, pady=(0, 14))

        tk.Button(bot_frm, text="OK", command=self.on_ok, bg="#2563EB", fg="white", font=("Segoe UI", 9, "bold"), relief="flat", padx=16, pady=6, cursor="hand2").pack(side="right", padx=(6, 0))
        tk.Button(bot_frm, text="Cancel", command=self.destroy, bg="#E2E8F0", fg="#334155", font=("Segoe UI", 9, "bold"), relief="flat", padx=12, pady=6, cursor="hand2").pack(side="right")

        self.vars_map = {}
        self.render_checkboxes(self.all_collectors)

    def render_checkboxes(self, items):
        for w in self.scroll_frame.winfo_children():
            w.destroy()
        self.vars_map.clear()

        for item in items:
            var = IntVar(value=1 if (item in self.current_selected or not self.current_selected) else 0)
            cb = tk.Checkbutton(self.scroll_frame, text=item, variable=var, bg="white", fg="#1E293B", font=("Segoe UI", 9), anchor="w", activebackground="white")
            cb.pack(fill="x", padx=8, pady=2)
            self.vars_map[item] = var

    def filter_list(self, *args):
        query = self.search_var.get().strip().lower()
        if not query:
            filtered = self.all_collectors
        else:
            filtered = [item for item in self.all_collectors if query in item.lower()]
        self.render_checkboxes(filtered)

    def select_all(self):
        for var in self.vars_map.values():
            var.set(1)

    def clear_all(self):
        for var in self.vars_map.values():
            var.set(0)

    def on_ok(self):
        self.selected_collectors = [item for item, var in self.vars_map.items() if var.get() == 1]
        self.destroy()


def open_zoom_window(parent_root, url, title_text):
    """Membuka jendela baru untuk melihat dan melakukan zoom bebas pada foto profil."""
    if not url or not url.startswith("http"):
        messagebox.showinfo("Informasi", "URL gambar tidak valid atau kosong.")
        return

    top = Toplevel(parent_root)
    top.title(f"Zoom Foto - {title_text}")
    top.geometry("750x750")
    top.configure(bg="#0F172A")

    tb = tk.Frame(top, bg="#1E293B", height=45)
    tb.pack(fill="x")
    tb.pack_propagate(False)

    zoom_factor = [1.0]

    canvas_frame = tk.Frame(top, bg="black")
    canvas_frame.pack(fill="both", expand=True)

    canvas = Canvas(canvas_frame, bg="black", highlightthickness=0)
    canvas.pack(fill="both", expand=True)

    orig_img = [None]
    tk_img_ref = [None]

    def draw_image():
        if orig_img[0] is None:
            return
        iw, ih = orig_img[0].size
        nw = int(iw * zoom_factor[0])
        nh = int(ih * zoom_factor[0])
        if nw < 10: nw = 10
        if nh < 10: nh = 10
        resized = orig_img[0].resize((nw, nh), Image.Resampling.LANCZOS)
        tk_img = ImageTk.PhotoImage(resized)
        tk_img_ref[0] = tk_img
        canvas.delete("all")
        canvas.create_image(canvas.winfo_width() // 2, canvas.winfo_height() // 2, image=tk_img, anchor="center")
        canvas.config(scrollregion=(0, 0, nw, nh))

    def zoom_in():
        zoom_factor[0] *= 1.25
        if zoom_factor[0] > 15.0: zoom_factor[0] = 15.0
        draw_image()

    def zoom_out():
        zoom_factor[0] /= 1.25
        if zoom_factor[0] < 0.1: zoom_factor[0] = 0.1
        draw_image()

    def reset_zoom():
        if orig_img[0]:
            cw = canvas.winfo_width() or 600
            ch = canvas.winfo_height() or 600
            iw, ih = orig_img[0].size
            zoom_factor[0] = min(cw / iw, ch / ih) * 0.8
            if zoom_factor[0] <= 0: zoom_factor[0] = 1.0
            draw_image()

    tk.Button(tb, text=" ➕ Zoom In ", command=zoom_in, bg="#334155", fg="white", relief="flat", font=("Segoe UI", 9, "bold"), cursor="hand2").pack(side="left", padx=10, pady=6)
    tk.Button(tb, text=" ➖ Zoom Out ", command=zoom_out, bg="#334155", fg="white", relief="flat", font=("Segoe UI", 9, "bold"), cursor="hand2").pack(side="left", padx=5, pady=6)
    tk.Button(tb, text=" 🔄 Reset ", command=reset_zoom, bg="#334155", fg="white", relief="flat", font=("Segoe UI", 9, "bold"), cursor="hand2").pack(side="left", padx=5, pady=6)

    def on_mw(event):
        if event.delta > 0:
            zoom_in()
        else:
            zoom_out()

    canvas.bind("<MouseWheel>", on_mw)
    canvas.bind("<Configure>", lambda e: draw_image() if orig_img[0] else None)

    def load_img():
        try:
            resp = requests.get(url, timeout=15)
            resp.raise_for_status()
            img_obj = Image.open(io.BytesIO(resp.content))
            top.after(0, lambda: init_viewer(img_obj))
        except Exception as e:
            top.after(0, lambda: messagebox.showerror("Error", f"Gagal memuat gambar: {e}"))
            top.after(0, top.destroy)

    def init_viewer(img_obj):
        orig_img[0] = img_obj
        reset_zoom()

    threading.Thread(target=load_img, daemon=True).start()


def generate_statcard_pil_image(user_data, debt_data, bill_data):
    """Membuat Statcard Gambar 'INFORMASI TAGIHAN APLIKASI AKULAKU'."""
    width = 750
    height = 840
    img = Image.new("RGB", (width, height), color="white")
    draw = ImageDraw.Draw(img)

    RED = "#E00000"
    LIGHT_RED_BG = "#FADBD8"
    GRAY_BG = "#EAECEE"
    DARK_TEXT = "#000000"

    try:
        font_title = ImageFont.truetype("arialbd.ttf", 20)
        font_sub = ImageFont.truetype("arialbd.ttf", 16)
        font_label = ImageFont.truetype("arialbd.ttf", 14)
        font_val = ImageFont.truetype("arial.ttf", 14)
        font_val_bold = ImageFont.truetype("arialbd.ttf", 14)
        font_footer = ImageFont.truetype("arial.ttf", 12)
        font_footer_bold = ImageFont.truetype("arialbd.ttf", 13)
    except IOError:
        font_title = font_sub = font_label = font_val = font_val_bold = (
            font_footer
        ) = font_footer_bold = ImageFont.load_default()

    draw.rectangle([(15, 25), (width - 15, height - 25)], outline=RED, width=3)
    draw.rectangle([(20, 30), (width - 20, height - 30)], outline=RED, width=1)

    draw.text((45, 45), "INFORMASI TAGIHAN", fill=RED, font=font_title)
    draw.text((45, 70), "APLIKASI AKULAKU", fill=RED, font=font_title)
    draw.text((45, 100), "PT Akulaku Finance Indonesia", fill=RED, font=font_sub)

    days = ["Senin", "Selasa", "Rabu", "Kamis", "Jum'at", "Sabtu", "Minggu"]
    now = datetime.datetime.now()
    day_name = days[now.weekday()]
    date_str = f"{day_name}, {now.strftime('%d/%m/%Y')}"
    draw.text((width - 220, 100), date_str, fill=RED, font=font_val_bold)

    draw.line([(45, 135), (width - 45, 135)], fill=RED, width=4)

    raw_g = user_data.get("gender")
    gender_val = (
        "Laki - Laki"
        if str(raw_g) in ("1", "Male")
        else ("Perempuan" if str(raw_g) in ("0", "2", "Female") else "-")
    )

    group_1 = [
        ("Nama Nasabah", str(user_data.get("userName") or "-")),
        ("Nomor Telepon", str(user_data.get("phoneNumber") or "-")),
        ("Jenis Kelamin", gender_val),
        ("Email", str(user_data.get("email") or "-")),
    ]

    tot_tagihan = debt_data.get(
        "shouldRepaymentAmount",
        debt_data.get("totalAmount", debt_data.get("unpaidAmount", "0")),
    )
    overdue_days = str(
        debt_data.get("overdueDays") or debt_data.get("overdueDay") or "0"
    )

    group_2 = [
        (
            "Jumlah Tagihan Overdue",
            str(
                debt_data.get("overdueCount")
                or debt_data.get("overdueDays")
                or "-"
            ),
        ),
        (
            "Jenis Produk",
            str(
                debt_data.get("productName")
                or debt_data.get("businessTypeName")
                or "Belanja cicilan"
            ),
        ),
        (
            "Tanggal Jatuh Tempo",
            str(
                debt_data.get("dueDate")
                or debt_data.get("repaymentDate")
                or "-"
            ),
        ),
    ]

    def format_rupiah(val):
        try:
            num = float(val)
            return f"Rp{num:,.0f}".replace(",", ".")
        except Exception:
            return str(val or "-")

    def format_ts(val):
        if not val or str(val) == "-":
            return "-"
        try:
            ts = int(val) / 1000.0
            dt = datetime.datetime.fromtimestamp(ts)
            return dt.strftime("%d-%m-%Y %H:%M:%S")
        except Exception:
            return str(val)

    raw_last_time = bill_data.get("lastRepayTime")
    formatted_last_time = (
        format_ts(raw_last_time) if str(raw_last_time).isdigit() else str(raw_last_time or "-")
    )

    raw_last_amt = bill_data.get("lastRepayAmount")
    formatted_last_amt = format_rupiah(raw_last_amt)

    group_3 = [
        ("Tanggal Waktu Terakhir Bayar", formatted_last_time),
        ("Jumlah Terakhir Bayar (Rp)", formatted_last_amt),
    ]

    curr_y = 155
    row_h = 28

    def render_table_rows(items, is_bold_val=True):
        nonlocal curr_y
        for label, val in items:
            draw.rectangle(
                [(45, curr_y), (370, curr_y + row_h - 2)], fill=GRAY_BG
            )
            draw.text((55, curr_y + 4), label, fill=DARK_TEXT, font=font_label)
            draw.text((355, curr_y + 4), ":", fill=DARK_TEXT, font=font_label)

            draw.rectangle(
                [(372, curr_y), (width - 45, curr_y + row_h - 2)], fill=GRAY_BG
            )
            f_val = font_val_bold if is_bold_val else font_val
            val_len = (
                draw.textlength(val, font=f_val)
                if hasattr(draw, "textlength")
                else 100
            )
            draw.text(
                (width - 55 - val_len, curr_y + 4),
                val,
                fill=DARK_TEXT,
                font=f_val,
            )
            curr_y += row_h

    render_table_rows(group_1)
    curr_y += 10

    draw.rectangle([(45, curr_y), (370, curr_y + row_h - 2)], fill=RED)
    draw.text(
        (55, curr_y + 4), "TOTAL TAGIHAN (Rp) :", fill="white", font=font_label
    )

    draw.rectangle(
        [(372, curr_y), (width - 45, curr_y + row_h - 2)],
        fill=LIGHT_RED_BG,
        outline=RED,
    )
    val_tot_str = format_rupiah(tot_tagihan)
    val_tot_len = (
        draw.textlength(val_tot_str, font=font_val_bold)
        if hasattr(draw, "textlength")
        else 100
    )
    draw.text(
        (width - 55 - val_tot_len, curr_y + 4),
        val_tot_str,
        fill=DARK_TEXT,
        font=font_val_bold,
    )
    curr_y += row_h

    draw.rectangle([(45, curr_y), (370, curr_y + row_h - 2)], fill=GRAY_BG)
    draw.text(
        (55, curr_y + 4),
        "hari keterlambatan (Hari)",
        fill=RED,
        font=font_label,
    )
    draw.text((355, curr_y + 4), ":", fill=RED, font=font_label)

    draw.rectangle(
        [(372, curr_y), (width - 45, curr_y + row_h - 2)], fill=GRAY_BG
    )
    val_ov_len = (
        draw.textlength(overdue_days, font=font_val_bold)
        if hasattr(draw, "textlength")
        else 100
    )
    draw.text(
        (width - 55 - val_ov_len, curr_y + 4),
        overdue_days,
        fill=RED,
        font=font_val_bold,
    )
    curr_y += row_h + 15

    render_table_rows(group_2)
    curr_y += 15

    render_table_rows(group_3)
    curr_y += 35

    draw.text(
        (45, curr_y),
        "Akulaku Finance (Kantor Pusat)",
        fill=RED,
        font=font_footer_bold,
    )
    draw.text(
        (45, curr_y + 20),
        "Gd. Sahid Sudirman Center Lt. 11-C",
        fill=RED,
        font=font_footer,
    )
    draw.text(
        (45, curr_y + 38),
        "Jl. Jendral Sudirman Kav. 86 Karet Tengsin, Tanah Abang Jakarta Pusat, 10220",
        fill=RED,
        font=font_footer,
    )
    draw.text(
        (45, curr_y + 56), "Telp CS. 1500920", fill=RED, font=font_footer_bold
    )

    return img


class App:

    def __init__(self, root, role, master_cookie, username=""):
        self.root = root
        self.role = role.lower()
        self.current_username = username
        self.root.title(f" XAGE - Dashboard ({self.role.upper()})")

        self.root.geometry("900x780")
        self.root.resizable(True, True)

        self.root.protocol("WM_DELETE_WINDOW", self.on_closing)

        # Variabel TIN Dashboard
        self.input_file = StringVar()
        self.single_case_id = StringVar()
        self.output_file = StringVar(value=str(Path.cwd() / DEFAULT_OUTPUT))
        self.session_cookie = StringVar(value=master_cookie)
        self.x_user_id = StringVar(value="19581")
        self.x_country_id = StringVar(value="1")
        self.workers = IntVar(value=DEFAULT_WORKERS)
        self.request_delay = StringVar(value="0.4")
        self.font_family = StringVar(value="Tahoma")
        self.status = StringVar(value="✨ Sistem siap digunakan.")

        # Variabel SKORLIFE Dashboard
        self.skorlife_input_file = StringVar()
        self.skorlife_output_file = StringVar(value=str(Path.cwd() / "hasil_skorlife.xlsx"))
        self.skorlife_cookie = StringVar()
        self.skorlife_workers = IntVar(value=DEFAULT_WORKERS)
        self.skorlife_status_var = StringVar(value="✨ Modul Skorlife siap digunakan.")

        default_mode = (
            "profile"
            if self.role not in ("admin_master", "admin")
            else "cname"
        )
        self.mode_var = StringVar(value=default_mode)

        self.stop_event = threading.Event()
        self.log_queue = queue.Queue()
        self.running = False
        self.http_session = None
        self.mode_buttons = {}
	  
        # Variabel Kontrol Skorlife
        self.skorlife_stop_event = threading.Event()
        self.skorlife_running = False
        self.skorlife_log_queue = queue.Queue()

        self.apply_theme()
        self.build_ui()
        self.update_mode_buttons_ui()
        self.root.after(100, self.drain_log)

    def request_all_contact(self, case_id, headers, cookies):
        params = {"caseId": case_id}
        r = self.http_session.get(
            API_CONTACT,
            params=params,
            headers=headers,
            cookies=cookies,
            timeout=DEFAULT_TIMEOUT,
        )
        r.raise_for_status()
        obj = r.json()
        if str(obj.get("code", "")) != "0":
            return case_id, [], f"Gagal: {obj.get('message', '')}"
        
        raw_data = obj.get("data")
        items = (
            raw_data
            if isinstance(raw_data, list)
            else (
                raw_data.get("data") or [raw_data]
                if isinstance(raw_data, dict)
                else []
            )
        )
        if not items:
            return case_id, [], "Tidak ada data contact"
            
        extracted_data = []
        for item in items:
            if not isinstance(item, dict):
                continue
            extracted_data.append({
                "phonename": item.get("phonename") or item.get("phoneName") or "",
                "Phonenumber": item.get("Phonenumber") or item.get("phoneNumber") or "",
            })
        return case_id, extracted_data, "OK"

    def apply_theme(self):
        style = ttk.Style()
        try:
            style.theme_use("clam")
        except Exception:
            pass

        self.bg_color = "#F8FAFC"
        self.card_bg = "#FFFFFF"
        self.primary_color = "#2563EB"

        self.root.configure(bg=self.bg_color)

        style.configure(".", background=self.bg_color, font=("Segoe UI", 9))
        style.configure(
            "TLabel",
            background=self.card_bg,
            foreground="#1E293B",
            font=("Segoe UI", 9),
        )
        style.configure(
            "SubHeader.TLabel",
            background=self.card_bg,
            font=("Segoe UI", 9, "bold"),
            foreground="#475569",
        )
        style.configure("TButton", font=("Segoe UI", 9, "bold"), padding=5)

    def on_closing(self):
        if messagebox.askokcancel(
            "Keluar Aplikasi",
            "Apakah Anda ingin keluar dan mengakhiri sesi ini?",
        ):
            if self.current_username:
                try:
                    payload = {
                        "action": "logout",
                        "username": self.current_username,
                    }
                    requests.post(WEB_APP_URL, json=payload, timeout=5)
                except Exception:
                    pass
            self.root.destroy()

    def build_ui(self):
        nav_top_bar = tk.Frame(self.root, bg="#0F172A", height=45)
        nav_top_bar.pack(fill="x", side="top")
        nav_top_bar.pack_propagate(False)

        tk.Label(
            nav_top_bar, text=" MENU UTAMA: ", fg="#94A3B8", bg="#0F172A", font=("Segoe UI", 9, "bold")
        ).pack(side="left", padx=(10, 0))

        self.btn_tab_tin = tk.Button(
            nav_top_bar, text=" 📁 Dashboard TIN ", bg="#2563EB", fg="white",
            font=("Segoe UI", 9, "bold"), relief="flat", cursor="hand2", padx=12,
            command=lambda: self.switch_main_dashboard("tin")
        )
        self.btn_tab_tin.pack(side="left", padx=5, pady=6)

        if self.role in ("admin_master", "admin"):
            self.btn_tab_skorlife = tk.Button(
                nav_top_bar, text=" 💳 Dashboard Skorlife ", bg="#1E293B", fg="#94A3B8",
                font=("Segoe UI", 9, "bold"), relief="flat", cursor="hand2", padx=12,
                command=lambda: self.switch_main_dashboard("skorlife")
            )
            self.btn_tab_skorlife.pack(side="left", padx=5, pady=6)

        self.pages_container = tk.Frame(self.root, bg=self.bg_color)
        self.pages_container.pack(fill="both", expand=True)

        self.tin_page = tk.Frame(self.pages_container, bg=self.bg_color)
        self.tin_page.pack(fill="both", expand=True)
        self.build_tin_dashboard(self.tin_page)

        self.skorlife_page = tk.Frame(self.pages_container, bg=self.bg_color)
        if self.role in ("admin_master", "admin"):
            self.build_skorlife_dashboard(self.skorlife_page)

    def switch_main_dashboard(self, page_name):
        if page_name == "tin":
            self.skorlife_page.pack_forget()
            self.tin_page.pack(fill="both", expand=True)
            self.btn_tab_tin.config(bg="#2563EB", fg="white")
            if hasattr(self, "btn_tab_skorlife"):
                self.btn_tab_skorlife.config(bg="#1E293B", fg="#94A3B8")
        else:
            if self.role not in ("admin_master", "admin"):
                return
            self.tin_page.pack_forget()
            self.skorlife_page.pack(fill="both", expand=True)
            if hasattr(self, "btn_tab_skorlife"):
                self.btn_tab_skorlife.config(bg="#2563EB", fg="white")
            self.btn_tab_tin.config(bg="#1E293B", fg="#94A3B8")

    def build_tin_dashboard(self, parent_container):
        container = tk.Frame(parent_container, bg=self.bg_color)
        container.pack(fill="both", expand=True)

        self.canvas = Canvas(container, bg=self.bg_color, highlightthickness=0)
        self.main_container = tk.Frame(self.canvas, bg=self.bg_color)

        self.main_container.bind(
            "<Configure>",
            lambda e: self.canvas.configure(
                scrollregion=self.canvas.bbox("all")
            ),
        )

        self.canvas_window = self.canvas.create_window(
            (0, 0), window=self.main_container, anchor="nw"
        )

        def on_canvas_configure(event):
            self.canvas.itemconfig(self.canvas_window, width=event.width)

        self.canvas.bind("<Configure>", on_canvas_configure)
        self.canvas.pack(side="left", fill="both", expand=True)

        def _on_mousewheel(event):
            try:
                if str(self.skorlife_page.winfo_ismapped()) != "1":
                    self.canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")
            except Exception:
                pass

        self.canvas.bind_all("<MouseWheel>", _on_mousewheel)

        padx_val, pady_val = 15, 12

        header_frm = tk.Frame(self.main_container, bg=self.bg_color)
        header_frm.pack(fill="x", padx=padx_val, pady=(pady_val, 8))

        tk.Label(
            header_frm,
            text="⚡ XAGE DASHBOARD",
            font=("Segoe UI", 14, "bold"),
            bg=self.bg_color,
            fg="#1E293B",
        ).pack(side="left")

        badge_bg = (
            "#E0F2FE"
            if self.role in ("admin_master", "admin")
            else "#FEF3C7"
        )
        badge_fg = (
            "#0369A1"
            if self.role in ("admin_master", "admin")
            else "#D97706"
        )
        role_badge = tk.Label(
            header_frm,
            text=f" ROLE: {self.role.upper()} ",
            font=("Segoe UI", 8, "bold"),
            bg=badge_bg,
            fg=badge_fg,
            padx=8,
            pady=3,
        )
        role_badge.pack(side="right", anchor="center")

        mode_outer = tk.Frame(
            self.main_container,
            bg=self.card_bg,
            highlightbackground="#E2E8F0",
            highlightthickness=1,
        )
        mode_outer.pack(fill="x", padx=padx_val, pady=(0, 8))

        mode_title_frm = tk.Frame(mode_outer, bg=self.card_bg)
        mode_title_frm.pack(fill="x", padx=12, pady=(8, 4))
        tk.Label(
            mode_title_frm,
            text="🎯  Pilih Mode Operasi",
            font=("Segoe UI", 9, "bold"),
            bg=self.card_bg,
            fg="#1E293B",
        ).pack(side="left")

        modes_container = tk.Frame(mode_outer, bg=self.card_bg)
        modes_container.pack(fill="x", padx=12, pady=(0, 10))

        for i in range(3):
            modes_container.columnconfigure(i, weight=1)

        modes_list = [
            ("Profile", "profile"),
            ("Statcard", "statcard"),
            ("Bill", "bill"),
            ("Cek Debt", "debt"),
            ("All Contact", "all_contact"),
        ]
        if self.role in ("admin_master", "admin"):
            modes_list += [("CNAME", "cname"), ("IDNum", "idnum")]

        valid_idx = 0
        for idx, (text_lbl, val) in enumerate(modes_list):
            if self.role not in ("admin_master", "admin") and val in (
                "cname",
                "idnum",
            ):
                continue

            row = valid_idx // 3
            col = valid_idx % 3

            btn = tk.Button(
                modes_container,
                text=text_lbl,
                font=("Segoe UI", 9, "bold"),
                relief="flat",
                cursor="hand2",
                pady=5,
                command=lambda v=val: self.select_modern_mode(v),
            )
            btn.grid(row=row, column=col, sticky="ew", padx=4, pady=3)
            self.mode_buttons[val] = btn
            valid_idx += 1

        if self.role in ("admin_master", "admin"):
            self.input_outer = tk.Frame(
                self.main_container,
                bg=self.card_bg,
                highlightbackground="#E2E8F0",
                highlightthickness=1,
            )
            self.input_outer.pack(fill="x", padx=padx_val, pady=(0, 8))

            input_header = tk.Frame(self.input_outer, bg=self.card_bg)
            input_header.pack(fill="x", padx=12, pady=(8, 4))
            tk.Label(
                input_header,
                text="📂  Sumber Data Batch (File XLSX)",
                font=("Segoe UI", 9, "bold"),
                bg=self.card_bg,
                fg="#1E293B",
            ).pack(side="left")

            input_body = tk.Frame(self.input_outer, bg=self.card_bg)
            input_body.pack(fill="x", padx=12, pady=(0, 10))

            tk.Label(
                input_body,
                text="File Batch XLSX (Mode CNAME & IDNum - Khusus Admin):",
                font=("Segoe UI", 8, "bold"),
                bg=self.card_bg,
                fg="#64748B",
            ).pack(anchor="w", pady=(0, 2))
            file_sub = tk.Frame(input_body, bg=self.card_bg)
            file_sub.pack(fill="x", pady=(0, 6))
            self.entry_file = ttk.Entry(
                file_sub, textvariable=self.input_file, font=("Segoe UI", 9)
            )
            self.entry_file.pack(
                side="left", fill="x", expand=True, padx=(0, 6), ipady=2
            )
            tk.Button(
                file_sub,
                text="📁  Pilih File",
                command=self.choose_input,
                bg="#F1F5F9",
                fg="#334155",
                font=("Segoe UI", 8, "bold"),
                relief="flat",
                padx=10,
                cursor="hand2",
            ).pack(side="right")

            tk.Label(
                input_body,
                text="Lokasi File Output Excel:",
                font=("Segoe UI", 8, "bold"),
                bg=self.card_bg,
                fg="#64748B",
            ).pack(anchor="w", pady=(0, 2))
            out_sub = tk.Frame(input_body, bg=self.card_bg)
            out_sub.pack(fill="x")
            self.entry_output = ttk.Entry(
                out_sub, textvariable=self.output_file, font=("Segoe UI", 9)
            )
            self.entry_output.pack(
                side="left", fill="x", expand=True, padx=(0, 6), ipady=2
            )
            tk.Button(
                out_sub,
                text="💾  Simpan Sebagai",
                command=self.choose_output,
                bg="#F1F5F9",
                fg="#334155",
                font=("Segoe UI", 8, "bold"),
                relief="flat",
                padx=10,
                cursor="hand2",
            ).pack(side="right")

        manual_outer = tk.Frame(
            self.main_container,
            bg=self.card_bg,
            highlightbackground="#E2E8F0",
            highlightthickness=1,
        )
        manual_outer.pack(fill="x", padx=padx_val, pady=(0, 8))

        manual_header = tk.Frame(manual_outer, bg=self.card_bg)
        manual_header.pack(fill="x", padx=12, pady=(8, 4))
        tk.Label(
            manual_header,
            text="⌨️  Input Manual Case ID",
            font=("Segoe UI", 9, "bold"),
            bg=self.card_bg,
            fg="#1E293B",
        ).pack(side="left")

        manual_body = tk.Frame(manual_outer, bg=self.card_bg)
        manual_body.pack(fill="x", padx=12, pady=(0, 10))

        manual_label_txt = (
            "Masukkan Case ID (Mode Profile, Statcard, Bill, Cek Debt, All Contact):"
            if self.role not in ("admin_master", "admin")
            else "Masukkan Case ID:"
        )
        tk.Label(
            manual_body,
            text=manual_label_txt,
            font=("Segoe UI", 8, "bold"),
            bg=self.card_bg,
            fg="#64748B",
        ).pack(anchor="w", pady=(0, 2))
        self.entry_single_id = ttk.Entry(
            manual_body, textvariable=self.single_case_id, font=("Segoe UI", 9)
        )
        self.entry_single_id.pack(fill="x", ipady=2)

        cfg_outer = tk.Frame(
            self.main_container,
            bg=self.card_bg,
            highlightbackground="#E2E8F0",
            highlightthickness=1,
        )
        cfg_outer.pack(fill="x", padx=padx_val, pady=(0, 8))

        cfg_header = tk.Frame(cfg_outer, bg=self.card_bg)
        cfg_header.pack(fill="x", padx=12, pady=(8, 4))
        tk.Label(
            cfg_header,
            text="⚙️  Konfigurasi Sistem & Cookie",
            font=("Segoe UI", 9, "bold"),
            bg=self.card_bg,
            fg="#1E293B",
        ).pack(side="left")

        cfg_body = tk.Frame(cfg_outer, bg=self.card_bg)
        cfg_body.pack(fill="x", padx=12, pady=(0, 10))

        if self.role == "admin_master":
            tk.Label(
                cfg_body,
                text="Master Session Cookie (Pusat Admin Master):",
                font=("Segoe UI", 8, "bold"),
                bg=self.card_bg,
                fg="#64748B",
            ).pack(anchor="w", pady=(0, 2))
            cookie_sub = tk.Frame(cfg_body, bg=self.card_bg)
            cookie_sub.pack(fill="x", pady=(0, 8))
            self.entry_cookie = ttk.Entry(
                cookie_sub,
                textvariable=self.session_cookie,
                show="*",
                font=("Segoe UI", 9),
            )
            self.entry_cookie.pack(
                side="left", fill="x", expand=True, padx=(0, 6), ipady=2
            )

            tk.Button(
                cookie_sub,
                text="☁️ Update Cloud",
                command=self.update_cookie_to_cloud,
                bg="#E0F2FE",
                fg="#0369A1",
                font=("Segoe UI", 8, "bold"),
                relief="flat",
                padx=8,
                cursor="hand2",
            ).pack(side="right")

        elif self.role in ("admin", "agent"):
            cookie_sub = tk.Frame(cfg_body, bg=self.card_bg)
            cookie_sub.pack(fill="x", pady=(0, 8))
            tk.Label(
                cookie_sub,
                text="Sinkronisasi Cookie Otomatis dari Cloud Admin Master:",
                font=("Segoe UI", 8, "bold"),
                bg=self.card_bg,
                fg="#64748B",
            ).pack(side="left")

            tk.Button(
                cookie_sub,
                text="🔄 Refresh Cookie",
                command=self.refresh_cookie,
                bg="#F1F5F9",
                fg="#334155",
                font=("Segoe UI", 8, "bold"),
                relief="flat",
                padx=8,
                cursor="hand2",
            ).pack(side="right")

        params_sub = tk.Frame(cfg_body, bg=self.card_bg)
        params_sub.pack(fill="x")

        if self.role in ("admin_master", "admin"):
            tk.Label(
                params_sub,
                text="User ID:",
                font=("Segoe UI", 8, "bold"),
                bg=self.card_bg,
                fg="#475569",
            ).grid(row=0, column=0, sticky="w", padx=(0, 4))
            ttk.Combobox(
                params_sub,
                textvariable=self.x_user_id,
                width=7,
                values=["113", "19581"],
            ).grid(row=0, column=1, sticky="w", padx=(0, 15))

            tk.Label(
                params_sub,
                text="Country:",
                font=("Segoe UI", 8, "bold"),
                bg=self.card_bg,
                fg="#475569",
            ).grid(row=0, column=2, sticky="w", padx=(0, 4))
            ttk.Entry(params_sub, textvariable=self.x_country_id, width=5).grid(
                row=0, column=3, sticky="w", padx=(0, 15)
            )

            tk.Label(
                params_sub,
                text="Font:",
                font=("Segoe UI", 8, "bold"),
                bg=self.card_bg,
                fg="#475569",
            ).grid(row=0, column=4, sticky="w", padx=(0, 4))
            ttk.Combobox(
                params_sub,
                textvariable=self.font_family,
                width=8,
                values=[
                    "Tahoma",
                    "Arial",
                    "Calibri",
                    "Verdana",
                    "Segoe UI",
                    "Courier New",
                ],
            ).grid(row=0, column=5, sticky="w", padx=(0, 15))

            tk.Label(
                params_sub,
                text="Workers:",
                font=("Segoe UI", 8, "bold"),
                bg=self.card_bg,
                fg="#475569",
            ).grid(row=0, column=6, sticky="w", padx=(0, 4))
            ttk.Spinbox(
                params_sub, from_=1, to=10, textvariable=self.workers, width=4
            ).grid(row=0, column=7, sticky="w", padx=(0, 15))

            tk.Label(
                params_sub,
                text="Delay(s):",
                font=("Segoe UI", 8, "bold"),
                bg=self.card_bg,
                fg="#475569",
            ).grid(row=0, column=8, sticky="w", padx=(0, 4))
            ttk.Entry(
                params_sub, textvariable=self.request_delay, width=5
            ).grid(row=0, column=9, sticky="w")
        else:
            params_sub.columnconfigure(1, weight=1)
            tk.Label(
                params_sub,
                text="Font Statcard:",
                font=("Segoe UI", 8, "bold"),
                bg=self.card_bg,
                fg="#475569",
            ).grid(row=0, column=0, sticky="w", padx=(0, 4))
            ttk.Combobox(
                params_sub,
                textvariable=self.font_family,
                width=15,
                values=[
                    "Tahoma",
                    "Arial",
                    "Calibri",
                    "Verdana",
                    "Segoe UI",
                    "Courier New",
                ],
            ).grid(row=0, column=1, sticky="w")

        log_frm = tk.Frame(
            self.main_container,
            bg=self.card_bg,
            highlightbackground="#E2E8F0",
            highlightthickness=1,
        )
        log_frm.pack(fill="both", expand=True, padx=padx_val, pady=(0, 8))

        log_header = tk.Frame(log_frm, bg=self.card_bg)
        log_header.pack(fill="x", padx=12, pady=(8, 4))
        tk.Label(
            log_header,
            text="📊  Log Aktivitas & Status",
            font=("Segoe UI", 9, "bold"),
            bg=self.card_bg,
            fg="#1E293B",
        ).pack(side="left")

        log_body = tk.Frame(log_frm, bg=self.card_bg)
        log_body.pack(fill="both", expand=True, padx=12, pady=(0, 10))

        self.progress = ttk.Progressbar(log_body, mode="determinate")
        self.progress.pack(fill="x", pady=(0, 4))

        tk.Label(
            log_body,
            textvariable=self.status,
            font=("Segoe UI", 9, "italic"),
            bg=self.card_bg,
            fg="#0284C7",
        ).pack(anchor="w", pady=(0, 4))

        self.log = ttk.Treeview(
            log_body,
            columns=("caseId", "status", "info"),
            show="headings",
            height=5,
        )
        self.log.heading("caseId", text="Case ID")
        self.log.heading("status", text="Status Eksekusi")
        self.log.heading("info", text="Keterangan / Informasi")
        self.log.column("caseId", width=130, anchor="w")
        self.log.column("status", width=130, anchor="w")
        self.log.column("info", width=380, anchor="w")
        self.log.pack(fill="both", expand=True)

        action_frm = tk.Frame(self.main_container, bg=self.bg_color)
        action_frm.pack(fill="x", padx=padx_val, pady=(0, 12))

        self.start_btn = tk.Button(
            action_frm,
            text=" ▶  MULAI PROSES ",
            command=self.start,
            bg="#16A34A",
            fg="white",
            font=("Segoe UI", 9, "bold"),
            relief="flat",
            padx=15,
            pady=6,
            cursor="hand2",
        )
        self.start_btn.pack(side="left", padx=(0, 8))

        tk.Button(
            action_frm,
            text=" ⏹  BERHENTI (STOP) ",
            command=self.stop,
            bg="#DC2626",
            fg="white",
            font=("Segoe UI", 9, "bold"),
            relief="flat",
            padx=15,
            pady=6,
            cursor="hand2",
        ).pack(side="left")

    def build_skorlife_dashboard(self, parent_container):
        padx_val, pady_val = 15, 12

        outer_frame = tk.Frame(parent_container, bg=self.bg_color)
        outer_frame.pack(fill="both", expand=True, padx=padx_val, pady=pady_val)

        header_frm = tk.Frame(outer_frame, bg=self.bg_color)
        header_frm.pack(fill="x", pady=(0, 8))

        tk.Label(
            header_frm,
            text="💳 SKORLIFE MANAGEMENT DASHBOARD",
            font=("Segoe UI", 14, "bold"),
            bg=self.bg_color,
            fg="#1E293B",
        ).pack(side="left")

        tk.Label(
            header_frm,
            text=" MODULE: SKORLIFE ",
            font=("Segoe UI", 8, "bold"),
            bg="#FEF3C7",
            fg="#D97706",
            padx=8,
            pady=3,
        ).pack(side="right", anchor="center")

        cookie_outer = tk.Frame(
            outer_frame,
            bg=self.card_bg,
            highlightbackground="#E2E8F0",
            highlightthickness=1,
        )
        cookie_outer.pack(fill="x", pady=(0, 8))

        c_head = tk.Frame(cookie_outer, bg=self.card_bg)
        c_head.pack(fill="x", padx=12, pady=(8, 4))
        tk.Label(
            c_head,
            text="🔑  Manajemen Cookie Skorlife",
            font=("Segoe UI", 9, "bold"),
            bg=self.card_bg,
            fg="#1E293B",
        ).pack(side="left")

        c_body = tk.Frame(cookie_outer, bg=self.card_bg)
        c_body.pack(fill="x", padx=12, pady=(0, 10))

        tk.Label(
            c_body,
            text="Cookie Akses Skorlife (Sinkronisasi Otomatis dari Cloud Admin Master):",
            font=("Segoe UI", 8, "bold"),
            bg=self.card_bg,
            fg="#64748B",
        ).pack(anchor="w", pady=(0, 2))
        
        cookie_sub = tk.Frame(c_body, bg=self.card_bg)
        cookie_sub.pack(fill="x", pady=(0, 2))

        self.entry_skorlife_cookie = ttk.Entry(
            cookie_sub, textvariable=self.skorlife_cookie, show="*", font=("Segoe UI", 9)
        )
        self.entry_skorlife_cookie.pack(side="left", fill="x", expand=True, padx=(0, 6), ipady=2)

        if self.role == "admin_master":
            tk.Button(
                cookie_sub,
                text="☁️ Update Cloud",
                command=self.update_skorlife_cookie_to_cloud,
                bg="#E0F2FE",
                fg="#0369A1",
                font=("Segoe UI", 8, "bold"),
                relief="flat",
                padx=8,
                cursor="hand2",
            ).pack(side="right")
        else:
            tk.Button(
                cookie_sub,
                text="🔄 Refresh Cookie",
                command=self.refresh_skorlife_cookie,
                bg="#F1F5F9",
                fg="#334155",
                font=("Segoe UI", 8, "bold"),
                relief="flat",
                padx=8,
                cursor="hand2",
            ).pack(side="right")

        file_outer = tk.Frame(
            outer_frame,
            bg=self.card_bg,
            highlightbackground="#E2E8F0",
            highlightthickness=1,
        )
        file_outer.pack(fill="x", pady=(0, 8))

        f_head = tk.Frame(file_outer, bg=self.card_bg)
        f_head.pack(fill="x", padx=12, pady=(8, 4))
        tk.Label(
            f_head,
            text="📂  Sumber Data Batch Skorlife (File XLSX)",
            font=("Segoe UI", 9, "bold"),
            bg=self.card_bg,
            fg="#1E293B",
        ).pack(side="left")

        f_body = tk.Frame(file_outer, bg=self.card_bg)
        f_body.pack(fill="x", padx=12, pady=(0, 10))

        tk.Label(
            f_body,
            text="File Batch XLSX (Input Target NIK / ID Skorlife):",
            font=("Segoe UI", 8, "bold"),
            bg=self.card_bg,
            fg="#64748B",
        ).pack(anchor="w", pady=(0, 2))
        
        file_sub = tk.Frame(f_body, bg=self.card_bg)
        file_sub.pack(fill="x", pady=(0, 6))
        
        ttk.Entry(
            file_sub, textvariable=self.skorlife_input_file, font=("Segoe UI", 9)
        ).pack(side="left", fill="x", expand=True, padx=(0, 6), ipady=2)
        
        tk.Button(
            file_sub,
            text="📁  Pilih File",
            command=lambda: self.choose_skorlife_input(),
            bg="#F1F5F9",
            fg="#334155",
            font=("Segoe UI", 8, "bold"),
            relief="flat",
            padx=10,
            cursor="hand2",
        ).pack(side="right")

        tk.Label(
            f_body,
            text="Lokasi File Output Excel Skorlife:",
            font=("Segoe UI", 8, "bold"),
            bg=self.card_bg,
            fg="#64748B",
        ).pack(anchor="w", pady=(0, 2))
        
        out_sub = tk.Frame(f_body, bg=self.card_bg)
        out_sub.pack(fill="x")
        
        ttk.Entry(
            out_sub, textvariable=self.skorlife_output_file, font=("Segoe UI", 9)
        ).pack(side="left", fill="x", expand=True, padx=(0, 6), ipady=2)
        
        tk.Button(
            out_sub,
            text="💾  Simpan Sebagai",
            command=lambda: self.choose_skorlife_output(),
            bg="#F1F5F9",
            fg="#334155",
            font=("Segoe UI", 8, "bold"),
            relief="flat",
            padx=10,
            cursor="hand2",
        ).pack(side="right")

        log_frm = tk.Frame(
            outer_frame,
            bg=self.card_bg,
            highlightbackground="#E2E8F0",
            highlightthickness=1,
        )
        log_frm.pack(fill="both", expand=True, pady=(0, 8))

        log_header = tk.Frame(log_frm, bg=self.card_bg)
        log_header.pack(fill="x", padx=12, pady=(8, 4))
        tk.Label(
            log_header,
            text="📊  Log Aktivitas & Status Skorlife",
            font=("Segoe UI", 9, "bold"),
            bg=self.card_bg,
            fg="#1E293B",
        ).pack(side="left")

        log_body = tk.Frame(log_frm, bg=self.card_bg)
        log_body.pack(fill="both", expand=True, padx=12, pady=(0, 10))

        self.skorlife_progress = ttk.Progressbar(log_body, mode="determinate")
        self.skorlife_progress.pack(fill="x", pady=(0, 4))

        tk.Label(
            log_body,
            textvariable=self.skorlife_status_var,
            font=("Segoe UI", 9, "italic"),
            bg=self.card_bg,
            fg="#0284C7",
        ).pack(anchor="w", pady=(0, 4))

        self.skorlife_log_tree = ttk.Treeview(
            log_body,
            columns=("targetId", "status", "info"),
            show="headings",
            height=5,
        )
        self.skorlife_log_tree.heading("targetId", text="Target ID / NIK")
        self.skorlife_log_tree.heading("status", text="Status Eksekusi")
        self.skorlife_log_tree.heading("info", text="Keterangan Skorlife")
        self.skorlife_log_tree.column("targetId", width=130, anchor="w")
        self.skorlife_log_tree.column("status", width=130, anchor="w")
        self.skorlife_log_tree.column("info", width=380, anchor="w")
        self.skorlife_log_tree.pack(fill="both", expand=True)

        action_frm = tk.Frame(outer_frame, bg=self.bg_color)
        action_frm.pack(fill="x", pady=(0, 12))

        self.skorlife_start_btn = tk.Button(
            action_frm,
            text=" ▶  MULAI PROSES SKORLIFE ",
            command=self.start_skorlife_process,
            bg="#16A34A",
            fg="white",
            font=("Segoe UI", 9, "bold"),
            relief="flat",
            padx=15,
            pady=6,
            cursor="hand2",
        )
        self.skorlife_start_btn.pack(side="left", padx=(0, 8))

        tk.Button(
            action_frm,
            text=" ⏹  BERHENTI (STOP) ",
            command=self.stop_skorlife_process,
            bg="#DC2626",
            fg="white",
            font=("Segoe UI", 9, "bold"),
            relief="flat",
            padx=15,
            pady=6,
            cursor="hand2",
        ).pack(side="left")

        self.root.after(100, self.drain_skorlife_log)

    def choose_skorlife_input(self):
        f = filedialog.askopenfilename(filetypes=[("Excel Files", "*.xlsx")])
        if f:
            self.skorlife_input_file.set(f)

    def choose_skorlife_output(self):
        f = filedialog.asksaveasfilename(
            defaultextension=".xlsx", initialfile="hasil_skorlife.xlsx"
        )
        if f:
            self.skorlife_output_file.set(f)

    def update_skorlife_cookie_to_cloud(self):
        if self.role != "admin_master":
            return
        new_val = self.skorlife_cookie.get().strip()
        if not new_val:
            messagebox.showwarning("Peringatan", "Cookie Skorlife masih kosong!")
            return
        if not messagebox.askyesno("Konfirmasi", "Simpan cookie Skorlife baru ke cloud?"):
            return
        try:
            res = requests.post(
                WEB_APP_URL,
                json={
                    "action": "update_skorlife_cookie",
                    "cookie": new_val,
                    "line": 1,
                    "username": self.current_username,
                },
                timeout=15,
            ).json()
            if res.get("status") == "success":
                _xage_v7_save_line1("skor", new_val, self.x_user_id.get().strip(), self.x_country_id.get().strip())
                messagebox.showinfo("Sukses", "Cookie Cloud Skorlife & Line 1 (V7) berhasil diperbarui!")
                if hasattr(self, "skorlife_status_var"):
                    self.skorlife_status_var.set("Cookie cloud Skorlife diperbarui.")
            else:
                messagebox.showerror("Gagal", res.get("message", "Gagal memperbarui."))
        except Exception as e:
            messagebox.showerror("Error", str(e))

    def refresh_skorlife_cookie(self):
        try:
            if hasattr(self, "skorlife_status_var"):
                self.skorlife_status_var.set("Menyinkronkan cookie Skorlife dari cloud...")
            res = requests.get(
                WEB_APP_URL + "?action=get_skorlife_cookie", timeout=15
            ).json()
            if res.get("status") == "success":
                new_c = res.get("cookie", "")
                self.skorlife_cookie.set(new_c)
                messagebox.showinfo("Berhasil", "Cookie Skorlife berhasil disinkronkan dari cloud!")
                if hasattr(self, "skorlife_status_var"):
                    self.skorlife_status_var.set("Cookie Skorlife berhasil disegarkan.")
            else:
                messagebox.showerror("Gagal", "Gagal memperbarui cookie Skorlife dari cloud.")
        except Exception as e:
            messagebox.showerror("Error", str(e))

    def start_skorlife_process(self):
        if self.skorlife_running:
            return
        cookie_val = self.skorlife_cookie.get().strip()
        if not cookie_val:
            messagebox.showerror("Error", "Cookie Skorlife wajib diisi!")
            return
        input_path = self.skorlife_input_file.get().strip()
        if not input_path or not Path(input_path).exists():
            messagebox.showerror("Error", "Pilih file Excel (XLSX) sumber data Skorlife terlebih dahulu.")
            return

        try:
            target_ids = self.read_case_ids(input_path)
        except Exception as e:
            messagebox.showerror("Error XLSX", str(e))
            return

        self.skorlife_running = True
        self.skorlife_stop_event.clear()
        self.skorlife_start_btn.config(state="disabled")
        self.skorlife_progress["maximum"] = len(target_ids)
        self.skorlife_progress["value"] = 0
        self.skorlife_log_tree.delete(*self.skorlife_log_tree.get_children())
        
        threading.Thread(
            target=self.skorlife_worker_thread,
            args=(target_ids, self.skorlife_output_file.get().strip(), cookie_val),
            daemon=True,
        ).start()

    def stop_skorlife_process(self):
        if self.skorlife_running:
            self.skorlife_stop_event.set()
            if hasattr(self, "skorlife_status_var"):
                self.skorlife_status_var.set("Menghentikan proses Skorlife...")
            if hasattr(self, "buyback_status"):
                self.buyback_status.set("Menghentikan proses Check Buyback...")
            if hasattr(self, "account_status"):
                self.account_status.set("Menghentikan proses Check Account...")

    def skorlife_worker_thread(self, target_ids, output_path, cookie_val):
        all_results = []
        done = 0
        total = len(target_ids)
        num_workers = max(1, min(int(self.skorlife_workers.get() if hasattr(self, "skorlife_workers") else DEFAULT_WORKERS), 10))
        self.skorlife_log_queue.put(("status", f"Memproses data Skorlife... (0/{total})"))

        headers = {
            "Accept": "application/json, text/plain, */*",
            "Accept-Language": "en-US,en;q=0.9",
            "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/151.0.0.0 Safari/537.36",
            "X-Country-Id": self.x_country_id.get().strip() if hasattr(self, "x_country_id") else "1",
            "X-User-Id": self.x_user_id.get().strip() if hasattr(self, "x_user_id") else "19581",
            "X-Desensitize": "false",
            "Referer": "https://collection.skorcard.app/",
        }
        cookies = {"sc_token": cookie_val}

        def fetch_skorlife_single(tid, session):
            if self.skorlife_stop_event.is_set():
                return tid, "Dibatalkan oleh pengguna", "STOP", {}
            status_res = "OK"
            info_res = ""
            data_dict = {}
            try:
                target_url = f"{API_SKORLIFE}/{tid}"
                resp = session.get(target_url, headers=headers, cookies=cookies, timeout=DEFAULT_TIMEOUT)
                if resp.status_code == 200:
                    res_json = resp.json()
                    if res_json:
                        if isinstance(res_json, dict):
                            data_dict = res_json.get("data", res_json)
                        info_res = "Berhasil menarik data Skorlife"
                    else:
                        status_res = "Gagal"
                        info_res = "Data kosong"
                else:
                    status_res = f"HTTP {resp.status_code}"
                    info_res = "Gagal koneksi endpoint"
            except Exception as e:
                status_res = "Error"
                info_res = str(e)[:100]
            return tid, info_res, status_res, data_dict

        with requests.Session() as session:
            adapter = requests.adapters.HTTPAdapter(pool_connections=num_workers, pool_maxsize=num_workers)
            session.mount("https://", adapter)
            with ThreadPoolExecutor(max_workers=num_workers) as executor:
                futures = {executor.submit(fetch_skorlife_single, tid, session): tid for tid in target_ids}
                for future in as_completed(futures):
                    if self.skorlife_stop_event.is_set():
                        self.skorlife_log_queue.put(("status", "⏹ Proses Batch Skorlife dihentikan pengguna."))
                        break
                    tid, info_res, status_res, data_dict = future.result()
                    all_results.append((tid, info_res, status_res, data_dict))
                    done += 1
                    self.skorlife_log_queue.put(("row", tid, status_res, info_res))
                    self.skorlife_log_queue.put(("status", f"{done}/{total} - Skorlife berjalan..."))
                    self.skorlife_log_queue.put(("progress", done))

        if not self.skorlife_stop_event.is_set():
            self.skorlife_log_queue.put(("status", f"✅ Proses Skorlife selesai ({done}/{total})"))
            try:
                wb = Workbook()
                ws = wb.active
                ws.title = "Skorlife_Result"
                
                all_keys = set()
                for _, _, _, ddict in all_results:
                    if isinstance(ddict, dict):
                        all_keys.update(ddict.keys())
                sorted_keys = sorted(list(all_keys))
                
                headers = ["TargetID", "Status", "Keterangan"] + sorted_keys
                ws.append(headers)
                
                for tid, info, stat, ddict in all_results:
                    row_data = [tid, stat, info]
                    for key in sorted_keys:
                        val = ddict.get(key, "") if isinstance(ddict, dict) else ""
                        row_data.append("" if val is None else str(val))
                    ws.append(row_data)
                
                ws.freeze_panes = "A2"
                if ws.dimensions:
                    ws.auto_filter.ref = ws.dimensions
                wb.save(output_path)
                wb.close()
                messagebox.showinfo("Selesai", f"Proses Skorlife selesai. Disimpan ke:\n{output_path}")
            except Exception as e:
                messagebox.showerror("Error Excel", str(e))

        self.skorlife_running = False
        self.root.after(0, lambda: self.skorlife_start_btn.config(state="normal"))

    def drain_skorlife_log(self):
        try:
            while True:
                item = self.skorlife_log_queue.get_nowait()
                if item[0] == "row":
                    self.skorlife_log_tree.insert("", 0, values=item[1:])
                elif item[0] == "status":
                    if hasattr(self, "skorlife_status_var"):
                        self.skorlife_status_var.set(item[1])
                elif item[0] == "progress":
                    self.skorlife_progress["value"] = item[1]
        except queue.Empty:
            pass
        self.root.after(100, self.drain_skorlife_log)

    def select_modern_mode(self, val):
        if self.role not in ("admin_master", "admin") and val in (
            "cname",
            "idnum",
        ):
            return
        self.mode_var.set(val)
        self.update_mode_buttons_ui()

    def update_mode_buttons_ui(self):
        current = self.mode_var.get()
        for val, btn in self.mode_buttons.items():
            if self.role not in ("admin_master", "admin") and val in (
                "cname",
                "idnum",
            ):
                continue
            if val == current:
                btn.config(bg="#2563EB", fg="white")
            else:
                btn.config(bg="#F1F5F9", fg="#475569")

    def refresh_cookie(self):
        try:
            if hasattr(self, "status"):
                self.status.set("Menyinkronkan cookie dari cloud...")
            res = requests.get(
                WEB_APP_URL + "?action=get_cookie", timeout=15
            ).json()
            if res.get("status") == "success":
                new_c = res.get("cookie", "")
                self.session_cookie.set(new_c)
                messagebox.showinfo(
                    "Berhasil", "Cookie berhasil diperbarui dari cloud!"
                )
                if hasattr(self, "status"):
                    self.status.set("Cookie berhasil disegarkan.")
            else:
                messagebox.showerror(
                    "Gagal", "Gagal memperbarui cookie dari cloud."
                )
        except Exception as e:
            messagebox.showerror("Error", str(e))

    def update_cookie_to_cloud(self):
        if self.role != "admin_master":
            return
        new_val = self.session_cookie.get().strip()
        if not new_val:
            messagebox.showwarning("Peringatan", "Cookie kosong!")
            return
        if not messagebox.askyesno(
            "Konfirmasi", "Simpan cookie baru ke cloud?"
        ):
            return
        try:
            res = requests.post(
                WEB_APP_URL,
                json={
                    "action": "update_cookie",
                    "cookie": new_val,
                    "line": 1,
                    "username": self.current_username,
                },
                timeout=15,
            ).json()
            if res.get("status") == "success":
                _xage_v7_save_line1("tin", new_val, self.x_user_id.get().strip(), self.x_country_id.get().strip())
                messagebox.showinfo("Sukses", "Cookie cloud & Line 1 (V7) diperbarui!")
                if hasattr(self, "status"):
                    self.status.set("Cookie cloud diperbarui.")
            else:
                messagebox.showerror("Gagal", res.get("message", "Gagal."))
        except Exception as e:
            messagebox.showerror("Error", str(e))

    def choose_input(self):
        f = filedialog.askopenfilename(filetypes=[("Excel Files", "*.xlsx")])
        if f:
            self.input_file.set(f)

    def choose_output(self):
        f = filedialog.asksaveasfilename(
            defaultextension=".xlsx", initialfile=DEFAULT_OUTPUT
        )
        if f:
            self.output_file.set(f)

    def log_row(self, case_id, status, info=""):
        self.log_queue.put(("row", case_id, status, info))

    def log_status(self, text):
        self.log_queue.put(("status", text))

    def update_progress(self, val):
        self.log_queue.put(("progress", val))

    def drain_log(self):
        try:
            while True:
                item = self.log_queue.get_nowait()
                if item[0] == "row":
                    self.log.insert("", 0, values=item[1:])
                elif item[0] == "status":
                    if hasattr(self, "status"):
                        self.status.set(item[1])
                elif item[0] == "progress":
                    self.progress["value"] = item[1]
        except queue.Empty:
            pass
        self.root.after(100, self.drain_log)

    def read_case_ids(self, path):
        wb = load_workbook(path, read_only=True, data_only=True)
        ws = wb.active
        rows = ws.iter_rows(values_only=True)
        first = next(rows, None)
        if not first:
            wb.close()
            raise ValueError("XLSX kosong.")
        headers = [str(x).strip() if x is not None else "" for x in first]
        try:
            idx = next(i for i, h in enumerate(headers) if h.lower() in ("caseid", "targetid", "nik", "id", "userid", "user_id"))
        except StopIteration:
            idx = 0
        result, seen = [], set()
        for row in rows:
            if idx >= len(row) or row[idx] is None:
                continue
            value = str(row[idx]).strip()
            if value.endswith(".0"):
                value = value[:-2]
            if value and value not in seen:
                seen.add(value)
                result.append(value)
        wb.close()
        return result

    def format_timestamp(self, ts_str, include_time=False):
        if not ts_str:
            return ""
        try:
            ts = int(ts_str) / 1000.0
            dt = datetime.datetime.fromtimestamp(ts)
            return (
                dt.strftime("%d-%m-%Y %H:%M:%S")
                if include_time
                else dt.strftime("%d-%m-%Y")
            )
        except Exception:
            return str(ts_str)

    def request_cname(self, case_id, headers, cookies):
        params = {"caseId": case_id}
        r = self.http_session.get(
            API_CNAME,
            params=params,
            headers=headers,
            cookies=cookies,
            timeout=DEFAULT_TIMEOUT,
        )
        r.raise_for_status()
        obj = r.json()
        if not obj.get("success", False):
            return case_id, [], "API success=false"
        items = (obj.get("data") or {}).get("data") or []
        for item in items:
            if str(item.get("caseId", "")).strip() == case_id:
                return (
                    case_id,
                    [{"cname": str(item.get("cname") or "").strip()}],
                    "OK",
                )
        return case_id, [], "Tidak ada record"

    def request_idnum(self, case_id, headers, cookies):
        params = {"caseId": case_id}
        r = self.http_session.get(
            API_USERINFO,
            params=params,
            headers=headers,
            cookies=cookies,
            timeout=DEFAULT_TIMEOUT,
        )
        r.raise_for_status()
        obj = r.json()
        if str(obj.get("code", "")) != "0":
            return case_id, [], f"Gagal: {obj.get('message', 'No permission')}"
        data = obj.get("data") or {}
        if not data:
            return case_id, [], "Data kosong"
        idnum_val = (
            data.get("idNum")
            or data.get("idno")
            or data.get("idNumber")
            or ""
        )
        return case_id, [{"idNum": str(idnum_val).strip()}], "OK"

    def request_profile(self, case_id, headers, cookies):
        params = {"caseId": case_id}
        r = self.http_session.get(
            API_USERINFO,
            params=params,
            headers=headers,
            cookies=cookies,
            timeout=DEFAULT_TIMEOUT,
        )
        r.raise_for_status()
        obj = r.json()
        if str(obj.get("code", "")) != "0":
            return case_id, [], f"Gagal: {obj.get('message', 'No permission')}"
        data = obj.get("data") or {}
        if not data:
            return case_id, [], "Data kosong"

        raw_gender = data.get("gender", "")
        gender_str = (
            "Female"
            if raw_gender == 0 or str(raw_gender) == "0"
            else ("Male" if raw_gender == 1 or str(raw_gender) == "1" else "-")
        )

        email_val = data.get("email", "")

        if not email_val:
            try:
                r_contact = self.http_session.get(
                    API_CONTACT,
                    params=params,
                    headers=headers,
                    cookies=cookies,
                    timeout=DEFAULT_TIMEOUT,
                )
                if r_contact.status_code == 200:
                    obj_c = r_contact.json()
                    if str(obj_c.get("code", "")) == "0":
                        contacts = obj_c.get("data") or []
                        for c in contacts:
                            if c.get("email"):
                                email_val = c.get("email")
                                break
            except Exception:
                pass

        extracted_data = [
            {
                "caseId": str(case_id),
                "userName": data.get("userName", ""),
                "idNum": data.get("idNum")
                or data.get("idno")
                or data.get("idNumber")
                or "",
                "gender": gender_str,
                "email": email_val,
                "phoneNumber": data.get("phoneNumber", ""),
                "age": data.get("age", ""),
                "area": data.get("area", ""),
                "idPhoto": data.get("idPhoto", ""),
                "handHeldPhoto": data.get("handHeldPhoto", ""),
            }
        ]
        return case_id, extracted_data, "OK"

    def request_statcard(self, case_id, headers, cookies):
        params = {"caseId": case_id}
        r_user = self.http_session.get(
            API_USERINFO,
            params=params,
            headers=headers,
            cookies=cookies,
            timeout=DEFAULT_TIMEOUT,
        )
        user_data = {}
        try:
            r_user.raise_for_status()
            obj_user = r_user.json()
            if str(obj_user.get("code", "")) == "0":
                user_data = obj_user.get("data") or {}
        except Exception:
            pass

        if not user_data.get("email"):
            try:
                r_contact = self.http_session.get(
                    API_CONTACT,
                    params=params,
                    headers=headers,
                    cookies=cookies,
                    timeout=DEFAULT_TIMEOUT,
                )
                if r_contact.status_code == 200:
                    obj_c = r_contact.json()
                    if str(obj_c.get("code", "")) == "0":
                        contacts = obj_c.get("data") or []
                        for c in contacts:
                            if c.get("email"):
                                user_data["email"] = c.get("email")
                                break
            except Exception:
                pass

        debt_data = {}
        try:
            r_info = self.http_session.get(
                API_CASE_INFO,
                params=params,
                headers=headers,
                cookies=cookies,
                timeout=DEFAULT_TIMEOUT,
            )
            r_info.raise_for_status()
            obj_info = r_info.json()
            if str(obj_info.get("code", "")) == "0":
                info_data = obj_info.get("data") or {}
                
                total_debt = info_data.get("debt", 0)
                total_dpd = info_data.get("dpd", 0)
                
                bill_infos = info_data.get("caseBillInfos", [])
                first_bill = bill_infos[0] if bill_infos else {}

                debt_data = {
                    "shouldRepaymentAmount": total_debt,
                    "overdueDays": total_dpd,
                    "overdueCount": info_data.get("overdueBillCount", 0),
                    "productName": first_bill.get("businessTypeName", "Belanja cicilan"),
                    "dueDate": first_bill.get("repaymentDate", "-")
                }
                
                if not user_data.get("userName") and first_bill.get("userName"):
                    user_data["userName"] = first_bill.get("userName")
        except Exception:
            pass

        bill_data = {}
        try:
            r_bill = self.http_session.get(
                API_BILL,
                params={"pageNo": 1, "pageSize": 20, "caseId": case_id},
                headers=headers,
                cookies=cookies,
                timeout=DEFAULT_TIMEOUT,
            )
            if r_bill.status_code == 200:
                obj_bill = r_bill.json()
                if str(obj_bill.get("code", "")) == "0":
                    raw_bill = obj_bill.get("data")
                    bill_items = (
                        raw_bill
                        if isinstance(raw_bill, list)
                        else (
                            raw_bill.get("data") or []
                            if isinstance(raw_bill, dict)
                            else []
                        )
                    )
                    if bill_items and isinstance(bill_items, list):
                        latest_bill = bill_items[0]
                        raw_date = latest_bill.get(
                            "repaymentTime"
                        ) or latest_bill.get("repaymentDate")
                        last_pay_date = (
                            self.format_timestamp(raw_date, include_time=True)
                            if str(raw_date).isdigit()
                            else str(raw_date or "-")
                        )

                        bill_data = {
                            "lastRepayTime": last_pay_date,
                            "lastRepayAmount": latest_bill.get(
                                "repaymentAmount", "-"
                            ),
                        }
        except Exception:
            pass

        extracted_payload = [{
            "user_data": user_data,
            "debt_data": debt_data,
            "bill_data": bill_data,
        }]
        return case_id, extracted_payload, "OK"

    def request_bill(self, case_id, headers, cookies):
        params = {"pageNo": 1, "pageSize": 20, "caseId": case_id}
        r = self.http_session.get(
            API_BILL,
            params=params,
            headers=headers,
            cookies=cookies,
            timeout=DEFAULT_TIMEOUT,
        )
        r.raise_for_status()
        obj = r.json()
        if str(obj.get("code", "")) != "0":
            return case_id, [], f"Gagal: {obj.get('message', '')}"
        raw_data = obj.get("data")
        items = (
            raw_data
            if isinstance(raw_data, list)
            else (
                raw_data.get("data") or [raw_data]
                if isinstance(raw_data, dict)
                else []
            )
        )
        if not items:
            return case_id, [], "Tidak ada tagihan"
        extracted_data = []
        for item in items:
            if not isinstance(item, dict):
                continue
            extracted_data.append({
                "id": item.get("id", ""),
                "uid": item.get("uid", ""),
                "uidStr": item.get("uidStr", ""),
                "billId": item.get("billId", ""),
                "thirdBillId": item.get("thirdBillId", ""),
                "repaymentAmount": item.get("repaymentAmount", ""),
                "repaymentTime": self.format_timestamp(
                    item.get("repaymentTime"), True
                ),
                "billDate": self.format_timestamp(
                    item.get("billDate"), False
                ),
                "repaymentDate": self.format_timestamp(
                    item.get("repaymentDate"), False
                ),
                "createTime": self.format_timestamp(
                    item.get("createTime"), True
                ),
                "businessType": item.get("businessType", ""),
                "businessTypeName": item.get("businessTypeName", ""),
                "subBusinessType": item.get("subBusinessType", ""),
                "repaymentType": item.get("repaymentType", ""),
                "repaymentTypeName": item.get("repaymentTypeName", ""),
            })
        return case_id, extracted_data, "OK"

    def request_debt(self, case_id, headers, cookies):
        params = {"caseId": case_id}
        r = self.http_session.get(
            API_DEBT,
            params=params,
            headers=headers,
            cookies=cookies,
            timeout=DEFAULT_TIMEOUT,
        )
        r.raise_for_status()
        obj = r.json()
        if str(obj.get("code", "")) != "0":
            return case_id, [], f"Gagal: {obj.get('message', '')}"
        raw_data = obj.get("data")
        items = (
            raw_data
            if isinstance(raw_data, list)
            else (
                raw_data.get("list") or [raw_data]
                if isinstance(raw_data, dict)
                else []
            )
        )
        if not items:
            return case_id, [], "Tidak ada data debt"
        extracted_data = []
        for item in items:
            if not isinstance(item, dict):
                continue
            extracted_data.append({
                "caseId": item.get("caseId", case_id),
                "status": item.get("status", ""),
                "statusName": item.get("statusName", ""),
                "uid": item.get("uid", ""),
                "userName": item.get("userName", ""),
                "phoneNumber": item.get("phoneNumber", ""),
                "overdueDays": item.get("overdueDays", ""),
                "shouldRepaymentAmount": item.get(
                    "shouldRepaymentAmount", ""
                ),
                "repaymentAmount": item.get("repaymentAmount", ""),
            })
        return case_id, extracted_data, "OK"

    def process_api(self, case_id, mode):
        if self.stop_event.is_set():
            return case_id, [], "STOP"
        
        if mode in ("cname", "idnum"):
            try:
                delay_sec = float(self.request_delay.get().strip())
            except ValueError:
                delay_sec = 0.4
            if delay_sec > 0:
                time.sleep(delay_sec)

        headers = {
            "Accept": "application/json, text/plain, */*",
            "Accept-Language": "en-US,en;q=0.9",
            "Content-Type": "application/x-www-form-urlencoded; charset=UTF-8",
            "User-Agent": (
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"
                " (KHTML, like Gecko) Chrome/151.0.0.0 Safari/151"
            ),
            "X-Country-Id": self.x_country_id.get().strip(),
            "X-User-Id": self.x_user_id.get().strip(),
            "X-Desensitize": "false",
            "Referer": "https://ez-co.tin.group/micro/legacy-v1/",
            "Origin": "https://ez-co.tin.group",
            "Connection": "keep-alive",
        }
        cookies = {"SESSION": self.session_cookie.get().strip()}
        last_error = ""
        for attempt in range(1, DEFAULT_RETRIES + 1):
            if self.stop_event.is_set():
                return case_id, [], "STOP"
            try:
                if mode == "cname":
                    return self.request_cname(case_id, headers, cookies)
                elif mode == "idnum":
                    return self.request_idnum(case_id, headers, cookies)
                elif mode == "bill":
                    return self.request_bill(case_id, headers, cookies)
                elif mode == "debt":
                    return self.request_debt(case_id, headers, cookies)
                elif mode == "profile":
                    return self.request_profile(case_id, headers, cookies)
                elif mode == "statcard":
                    return self.request_statcard(case_id, headers, cookies)
                elif mode == "all_contact":
                    return self.request_all_contact(case_id, headers, cookies)
            except requests.exceptions.RequestException as e:
                resp = getattr(e, "response", None)
                if resp is not None and resp.status_code in (401, 403):
                    return (
                        case_id,
                        [],
                        f"HTTP {resp.status_code} - Sesi/Cookie tidak valid",
                    )
                last_error = str(e)
                if attempt < DEFAULT_RETRIES:
                    time.sleep(1.0 * attempt)
            except Exception as e:
                last_error = str(e)
                if attempt < DEFAULT_RETRIES:
                    time.sleep(1.0 * attempt)
        return case_id, [], f"Gagal: {last_error[:120]}"

    def save_results(self, output_path, all_results, mode="cname"):
        wb = Workbook()
        ws = wb.active
        ws.title = "Hasil"
        if mode == "cname":
            ws.append(["caseId", "cname", "status"])
            for case_id, data_list, status in all_results:
                if data_list:
                    for d in data_list:
                        ws.append([case_id, d.get("cname", ""), status])
                else:
                    ws.append([case_id, "", status])
        elif mode == "idnum":
            ws.append(["caseId", "idNum", "status"])
            for case_id, data_list, status in all_results:
                if data_list:
                    for d in data_list:
                        ws.append([case_id, d.get("idNum", ""), status])
                else:
                    ws.append([case_id, "", status])
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        wb.save(output_path)
        wb.close()

    def show_table_window(self, title_text, data_list):
        """Menampilkan window tabel hasil lengkap dengan fitur salin (Ctrl+C / Klik Kanan)."""
        if not data_list:
            messagebox.showinfo("Hasil Kosong", "Tidak ada data ditemukan.")
            return
        top = Toplevel(self.root)
        top.title(title_text)
        top.geometry("1100x480")

        frame = ttk.Frame(top, padding=10)
        frame.pack(fill="both", expand=True)

        top_bar = ttk.Frame(frame)
        top_bar.pack(fill="x", pady=(0, 6))
        ttk.Label(
            top_bar,
            text="💡 Tips: Klik baris data lalu tekan Ctrl+C atau klik kanan untuk menyalin data.",
            font=("Segoe UI", 8, "italic"),
            foreground="#64748B"
        ).pack(side="left")

        tree_frame = ttk.Frame(frame)
        tree_frame.pack(fill="both", expand=True)

        columns = list(data_list[0].keys())
        tree = ttk.Treeview(tree_frame, columns=columns, show="headings")
        
        scrollbar_y = ttk.Scrollbar(tree_frame, orient="vertical", command=tree.yview)
        scrollbar_x = ttk.Scrollbar(tree_frame, orient="horizontal", command=tree.xview)
        tree.configure(yscrollcommand=scrollbar_y.set, xscrollcommand=scrollbar_x.set)

        scrollbar_y.pack(side="right", fill="y")
        scrollbar_x.pack(side="bottom", fill="x")
        tree.pack(side="left", fill="both", expand=True)

        for col in columns:
            tree.heading(col, text=str(col).upper())
            tree.column(col, width=160, anchor="w", stretch=True)

        for d in data_list:
            tree.insert("", "end", values=[d.get(col, "") for col in columns])

        def copy_selected():
            selected_items = tree.selection()
            if not selected_items:
                return
            lines = []
            for item in selected_items:
                vals = tree.item(item, "values")
                lines.append("\t".join(str(v) for v in vals))
            text_to_copy = "\n".join(lines)
            top.clipboard_clear()
            top.clipboard_append(text_to_copy)
            messagebox.showinfo("Berhasil", "Data berhasil disalin ke clipboard!", parent=top)

        tree.bind("<Control-c>", lambda e: copy_selected())

        menu = tk.Menu(top, tearoff=0)
        menu.add_command(label="Salin Baris Terpilih (Ctrl+C)", command=copy_selected)

        def show_context_menu(event):
            item = tree.identify_row(event.y)
            if item:
                if item not in tree.selection():
                    tree.selection_set(item)
                menu.post(event.x_root, event.y_root)

        tree.bind("<Button-3>", show_context_menu)

    def show_profile_window(self, title_text, data_list):
        """Menampilkan window profil dengan scroll vertikal dan foto yang bisa di-klik untuk zoom bebas."""
        if not data_list:
            messagebox.showinfo("Hasil Kosong", "Tidak ada data ditemukan.")
            return
        top = Toplevel(self.root)
        top.title(title_text)
        top.geometry("900x650")
        
        canvas_container = ttk.Frame(top)
        canvas_container.pack(fill="both", expand=True)

        canvas = Canvas(canvas_container, highlightthickness=0, bg="#F8FAFC")
        scrollbar = ttk.Scrollbar(canvas_container, orient="vertical", command=canvas.yview)
        scrollable_frame = ttk.Frame(canvas, padding=10)

        scrollable_frame.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all")),
        )
        canvas_window = canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")
        canvas.bind("<Configure>", lambda e: canvas.itemconfig(canvas_window, width=e.width))
        canvas.configure(yscrollcommand=scrollbar.set)

        scrollbar.pack(side="right", fill="y")
        canvas.pack(side="left", fill="both", expand=True)

        def _on_mousewheel(event):
            try:
                if canvas.winfo_exists():
                    canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")
            except Exception:
                pass
        canvas.bind_all("<MouseWheel>", _on_mousewheel)

        data = data_list[0]

        info_frame = ttk.LabelFrame(
            scrollable_frame, text=" Informasi Profil ", padding=15
        )
        info_frame.grid(row=0, column=0, sticky="ew", padx=20, pady=10)

        text_fields = [
            ("CASE ID", "caseId"),
            ("USERNAME", "userName"),
            ("NIK / ID NUM", "idNum"),
            ("GENDER", "gender"),
            ("EMAIL", "email"),
            ("NO TELEPON", "phoneNumber"),
            ("UMUR", "age"),
            ("AREA / WILAYAH", "area"),
        ]

        for i, (label_txt, field) in enumerate(text_fields):
            ttk.Label(
                info_frame, text=f"{label_txt}:", font=("Tahoma", 9, "bold")
            ).grid(row=i, column=0, sticky="w", pady=4, padx=(0, 15))
            entry = ttk.Entry(info_frame, font=("Tahoma", 9), width=50)
            entry.insert(0, str(data.get(field, "-")))
            entry.config(state="readonly")
            entry.grid(row=i, column=1, sticky="w", pady=4)

        image_frame = ttk.LabelFrame(
            scrollable_frame, text=" Dokumen Foto (Klik foto untuk Zoom Bebas) ", padding=15
        )
        image_frame.grid(row=1, column=0, sticky="nsew", padx=20, pady=10)

        def load_and_show_image(url, parent, title):
            ttk.Label(
                parent, text=title, font=("Tahoma", 9, "bold")
            ).pack(side="top", pady=(0, 5))
            
            lbl_img = ttk.Label(parent, text="Memuat gambar...", cursor="hand2" if url and url.startswith("http") else "")
            lbl_img.pack(side="top", padx=10, pady=5)
            
            if url and url.startswith("http"):
                lbl_img.bind("<Button-1>", lambda e, u=url, t=title: open_zoom_window(top, u, t))
                hint_lbl = tk.Label(parent, text="(Klik gambar untuk Zoom)", font=("Tahoma", 8, "italic"), fg="#2563EB", bg="#F8FAFC", cursor="hand2")
                hint_lbl.pack(side="top", pady=(0, 5))
                hint_lbl.bind("<Button-1>", lambda e, u=url, t=title: open_zoom_window(top, u, t))

                def fetch_image():
                    try:
                        resp = requests.get(url, timeout=15)
                        resp.raise_for_status()
                        img = Image.open(io.BytesIO(resp.content))
                        img.thumbnail((320, 320), Image.Resampling.LANCZOS)
                        photo = ImageTk.PhotoImage(img)
                        parent.after(
                            0,
                            lambda: lbl_img.configure(image=photo, text="")
                            or setattr(lbl_img, "image", photo),
                        )
                    except Exception:
                        parent.after(
                            0,
                            lambda: lbl_img.configure(
                                text="Gagal memuat gambar"
                            ),
                        )

                threading.Thread(target=fetch_image, daemon=True).start()
            else:
                lbl_img.configure(text="Tautan kosong")

        frm_id = ttk.Frame(image_frame)
        frm_id.pack(side="left", padx=20, anchor="n")
        load_and_show_image(data.get("idPhoto", ""), frm_id, "ID PHOTO")

        frm_hand = ttk.Frame(image_frame)
        frm_hand.pack(side="left", padx=20, anchor="n")
        load_and_show_image(
            data.get("handHeldPhoto", ""), frm_hand, "HAND HELD PHOTO"
        )

    def show_statcard_window(self, title_text, data_list):
        """Menampilkan window statcard lengkap dengan Canvas Scrollbar & padding agar bingkai atas/bawah tidak terpotong."""
        if not data_list:
            messagebox.showinfo("Hasil Kosong", "Tidak ada data ditemukan.")
            return

        payload = data_list[0]
        user_data = payload.get("user_data", {})
        debt_data = payload.get("debt_data", {})
        bill_data = payload.get("bill_data", {})

        pil_img = generate_statcard_pil_image(user_data, debt_data, bill_data)

        top = Toplevel(self.root)
        top.title(title_text)
        top.geometry("800x900")
        top.configure(bg="#F8FAFC")

        canvas_container = ttk.Frame(top)
        canvas_container.pack(fill="both", expand=True)

        canvas = Canvas(canvas_container, highlightthickness=0, bg="#F8FAFC")
        scrollbar = ttk.Scrollbar(canvas_container, orient="vertical", command=canvas.yview)
        scrollable_frame = ttk.Frame(canvas, padding=20)

        scrollable_frame.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all")),
        )
        canvas_window = canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")
        canvas.bind("<Configure>", lambda e: canvas.itemconfig(canvas_window, width=e.width))
        canvas.configure(yscrollcommand=scrollbar.set)

        scrollbar.pack(side="right", fill="y")
        canvas.pack(side="left", fill="both", expand=True)

        def _on_mousewheel(event):
            try:
                if canvas.winfo_exists():
                    canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")
            except Exception:
                pass
        canvas.bind_all("<MouseWheel>", _on_mousewheel)

        tk_img = ImageTk.PhotoImage(pil_img)
        lbl_img = tk.Label(scrollable_frame, image=tk_img, bg="#F8FAFC")
        lbl_img.image = tk_img
        lbl_img.pack(anchor="center", expand=True, padx=10, pady=10)

    def start(self):
        if self.running:
            return
        current_mode = self.mode_var.get()
        output_path = (
            self.output_file.get().strip()
            if hasattr(self, "output_file")
            else ""
        )
        session_val = self.session_cookie.get().strip()
        if not session_val:
            messagebox.showerror(
                "Error", "Masukkan SESSION cookie / Cookie kosong!"
            )
            return
        case_ids = []
        if current_mode in ("cname", "idnum"):
            if self.role not in ("admin_master", "admin"):
                messagebox.showerror(
                    "Akses Ditolak", "Fitur Bulk XLSX khusus untuk Admin!"
                )
                return
            input_path = self.input_file.get().strip()
            if not input_path or not Path(input_path).exists():
                messagebox.showerror("Error", "Pilih file XLSX terlebih dahulu.")
                return
            try:
                case_ids = self.read_case_ids(input_path)
            except Exception as e:
                messagebox.showerror("Error XLSX", str(e))
                return
        elif current_mode in ("bill", "debt", "profile", "statcard", "all_contact"):
            single_id = self.single_case_id.get().strip()
            if not single_id:
                messagebox.showerror("Error", "Mohon inputkan Case ID.")
                return
            case_ids = [single_id]

        self.running = True
        self.stop_event.clear()
        self.start_btn.config(state="disabled")
        self.progress["maximum"] = len(case_ids)
        self.progress["value"] = 0
        self.log.delete(*self.log.get_children())
        threading.Thread(
            target=self.worker,
            args=(case_ids, output_path, current_mode),
            daemon=True,
        ).start()

    def stop(self):
        if self.running:
            self.stop_event.set()
            self.log_status("Menghentikan...")
            if hasattr(self, "payment_status"):
                self.payment_status.set("Menghentikan proses Check Payment...")

    def worker(self, case_ids, output_path, mode):
        all_results = []
        done = 0
        total = len(case_ids)
        num_workers = (
            max(1, min(int(self.workers.get()), 10))
            if mode in ("cname", "idnum")
            else 1
        )
        self.http_session = requests.Session()
        adapter = requests.adapters.HTTPAdapter(
            pool_connections=num_workers, pool_maxsize=num_workers
        )
        self.http_session.mount("https://", adapter)
        self.log_status(f"Mulai proses... (0/{total})")
        try:
            with ThreadPoolExecutor(max_workers=num_workers) as executor:
                futures = {
                    executor.submit(self.process_api, cid, mode): cid
                    for cid in case_ids
                }
                for future in as_completed(futures):
                    if self.stop_event.is_set():
                        self.log_status("⏹ Proses dihentikan pengguna.")
                        break
                    case_id, data_list, status = future.result()
                    all_results.append((case_id, data_list, status))
                    done += 1
                    info_text = (
                        data_list[0].get("cname", status)
                        if mode == "cname" and data_list
                        else (
                            data_list[0].get("idNum", status)
                            if mode == "idnum" and data_list
                            else (
                                "Berhasil memuat data" if data_list else status
                            )
                        )
                    )
                    self.log_row(case_id, status, info_text)
                    self.log_status(f"{done}/{total} - Proses berjalan...")
                    self.update_progress(done)

            if not self.stop_event.is_set():
                self.log_status(f"✅ {done}/{total} selesai")
                if mode in ("cname", "idnum"):
                    self.save_results(output_path, all_results, mode)
                    messagebox.showinfo(
                        "Selesai",
                        f"Proses selesai. Disimpan ke:\n{output_path}",
                    )
                elif mode == "bill" and all_results:
                    self.root.after(
                        0,
                        lambda: self.show_table_window(
                            "Hasil Data Bill Statement", all_results[0][1]
                        ),
                    )
                elif mode == "debt" and all_results:
                    self.root.after(
                        0,
                        lambda: self.show_table_window(
                            "Hasil Data Cek Debt", all_results[0][1]
                        ),
                    )
                elif mode == "profile" and all_results:
                    self.root.after(
                        0,
                        lambda: self.show_profile_window(
                            "Data Profil & Identitas", all_results[0][1]
                        ),
                    )
                elif mode == "statcard" and all_results:
                    self.root.after(
                        0,
                        lambda: self.show_statcard_window(
                            "Informasi Tagihan Aplikasi Akulaku",
                            all_results[0][1],
                        ),
                    )
                elif mode == "all_contact" and all_results:
                    self.root.after(
                        0,
                        lambda: self.show_table_window(
                            "Hasil Data All Contact", all_results[0][1]
                        ),
                    )
            
        finally:
            if self.http_session:
                self.http_session.close()
            self.running = False
            self.root.after(0, lambda: self.start_btn.config(state="normal"))


class ModernApp(App):
    """GUI shell modern dengan multi-select collector filter dialog untuk Check Payment dan Check Buyback."""
    def build_ui(self):
        self.root.geometry("1180x760")
        self.root.minsize(1050, 680)
        self.root.configure(bg="#F5F7FB")
        self.current_page = "home"

        header = tk.Frame(self.root, bg="#111827", height=68)
        header.pack(fill="x")
        header.pack_propagate(False)
        tk.Label(header, text="XAGE", bg="#111827", fg="white",
                 font=("Segoe UI", 20, "bold")).pack(side="left", padx=24)
        tk.Label(header, text=f"{self.role.upper()}  •  {self.current_username or '-'}",
                 bg="#111827", fg="#CBD5E1", font=("Segoe UI", 9, "bold")).pack(side="right", padx=24)

        body = tk.Frame(self.root, bg="#F5F7FB")
        body.pack(fill="both", expand=True)
        self.sidebar = tk.Frame(body, bg="#0F172A", width=220)
        self.sidebar.pack(side="left", fill="y")
        self.sidebar.pack_propagate(False)
        tk.Label(self.sidebar, text="MAIN MENU", bg="#0F172A", fg="#94A3B8",
                 font=("Segoe UI", 9, "bold")).pack(anchor="w", padx=18, pady=(22,10))
        self.nav_home = self._nav("⌂  Main Menu", "home")
        self.nav_tin = self._nav("▣  Dashboard TIN", "tin")
        
        self.nav_skor = self._nav("▤  Dashboard Skorlife", "skorlife") if self.role in ("admin_master","admin") else None
        
        tk.Frame(self.sidebar, bg="#1E293B", height=1).pack(fill="x", padx=18, pady=16)
        tk.Button(self.sidebar, text="⎋  Logout", command=self.on_closing, bg="#0F172A", fg="#FCA5A5",
                  activebackground="#1E293B", relief="flat", anchor="w", padx=18, pady=10,
                  font=("Segoe UI",9,"bold"), cursor="hand2").pack(fill="x", padx=6)
        self.content = tk.Frame(body, bg="#F5F7FB")
        self.content.pack(side="left", fill="both", expand=True)
        self._show("home")

    def _nav(self, text, page):
        b=tk.Button(self.sidebar,text=text,command=lambda:self._show(page),bg="#0F172A",fg="#CBD5E1",
                    activebackground="#1E3A8A",activeforeground="white",relief="flat",anchor="w",
                    font=("Segoe UI",9,"bold"),padx=18,pady=11,cursor="hand2")
        b.pack(fill="x",padx=6,pady=2); return b

    def _card(self,p):
        return tk.Frame(p,bg="white",highlightbackground="#E2E8F0",highlightthickness=1)

    def _clear(self):
        for w in self.content.winfo_children(): w.destroy()

    def _show(self,page):
        if page=="skorlife" and self.role not in ("admin_master", "admin"): return
        self.current_page=page; self._clear()
        if page=="home": self._home()
        elif page=="tin": self._tin()
        else: self._skorlife()
        for n,b in (("home",self.nav_home),("tin",self.nav_tin),("skorlife",self.nav_skor)):
            if b: b.config(bg="#1D4ED8" if n==page else "#0F172A",fg="white" if n==page else "#CBD5E1")

    def _home(self):
        p = self.content
        canvas = tk.Canvas(p, bg="#F5F7FB", highlightthickness=0)
        scrollbar = ttk.Scrollbar(p, orient="vertical", command=canvas.yview)
        scrollable_frame = tk.Frame(canvas, bg="#F5F7FB")

        scrollable_frame.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )

        canvas_window = canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")
        canvas.bind("<Configure>", lambda e: canvas.itemconfig(canvas_window, width=e.width))
        canvas.configure(yscrollcommand=scrollbar.set)

        scrollbar.pack(side="right", fill="y")
        canvas.pack(side="left", fill="both", expand=True)

        def _on_mw(e):
            try:
                if canvas.winfo_exists():
                    canvas.yview_scroll(int(-1 * (e.delta / 120)), "units")
            except Exception:
                pass
        canvas.bind_all("<MouseWheel>", _on_mw)

        p = scrollable_frame
        tk.Label(p, text="XAGE", bg="#F5F7FB", fg="#0F172A", font=("Segoe UI", 26, "bold")).pack(pady=(28, 2))
        tk.Label(p, text="MAIN MENU", bg="#F5F7FB", fg="#64748B", font=("Segoe UI", 10, "bold")).pack(pady=(0, 16))

        if self.role in ("admin_master", "admin"):
            global_cfg_card = self._card(p)
            global_cfg_card.pack(fill="x", padx=26, pady=(0, 14))
            tk.Label(global_cfg_card, text="⚙️ PENGATURAN GLOBAL (WORKERS & DELAY)", bg="white", fg="#0F172A", font=("Segoe UI", 11, "bold")).pack(anchor="w", padx=16, pady=(14, 10))
            
            cfg_grid = tk.Frame(global_cfg_card, bg="white")
            cfg_grid.pack(fill="x", padx=16, pady=(0, 14))
            cfg_grid.columnconfigure(1, weight=1)
            cfg_grid.columnconfigure(3, weight=1)

            tk.Label(cfg_grid, text="Worker TIN (1-10):", bg="white", fg="#475569", font=("Segoe UI", 9, "bold")).grid(row=0, column=0, sticky="w", pady=6, padx=(0, 8))
            ttk.Spinbox(cfg_grid, from_=1, to=10, textvariable=self.workers, width=8).grid(row=0, column=1, sticky="w", pady=6, padx=(0, 20))

            tk.Label(cfg_grid, text="Worker Skorlife (1-10):", bg="white", fg="#475569", font=("Segoe UI", 9, "bold")).grid(row=0, column=2, sticky="w", pady=6, padx=(0, 8))
            ttk.Spinbox(cfg_grid, from_=1, to=10, textvariable=self.skorlife_workers, width=8).grid(row=0, column=3, sticky="w", pady=6)

            tk.Label(cfg_grid, text="Delay Request (Detik):", bg="white", fg="#475569", font=("Segoe UI", 9, "bold")).grid(row=1, column=0, sticky="w", pady=6, padx=(0, 8))
            ttk.Entry(cfg_grid, textvariable=self.request_delay, width=10).grid(row=1, column=1, sticky="w", pady=6)
        card = self._card(p)
        card.pack(fill="x", padx=26, pady=(0, 14))
        tk.Label(card, text="COOKIE & KONFIGURASI", bg="white", fg="#0F172A", font=("Segoe UI", 11, "bold")).pack(anchor="w", padx=16, pady=(14, 10))
        
        g = tk.Frame(card, bg="white")
        g.pack(fill="x", padx=16, pady=(0, 14))
        g.columnconfigure(1, weight=1)

        if self.role == "agent":
            tk.Label(g, text="Status Cookie TIN Cloud:", bg="white", fg="#475569", font=("Segoe UI", 9, "bold")).grid(row=0, column=0, sticky="w", pady=6)
            tk.Button(g, text="🔄 Refresh Cookie TIN", command=self.refresh_cookie, bg="#2563EB", fg="white", relief="flat", font=("Segoe UI", 9, "bold"), padx=12, pady=6, cursor="hand2").grid(row=0, column=1, sticky="w", padx=10, pady=6)
        
        elif self.role == "admin":
            tk.Label(g, text="Status Cookie TIN Cloud:", bg="white", fg="#475569", font=("Segoe UI", 9, "bold")).grid(row=0, column=0, sticky="w", pady=6)
            tk.Button(g, text="🔄 Refresh Cookie TIN", command=self.refresh_cookie, bg="#2563EB", fg="white", relief="flat", font=("Segoe UI", 9, "bold"), padx=12, pady=6, cursor="hand2").grid(row=0, column=1, sticky="w", padx=10, pady=6)
            
            tk.Label(g, text="Status Cookie Skorlife Cloud:", bg="white", fg="#475569", font=("Segoe UI", 9, "bold")).grid(row=1, column=0, sticky="w", pady=6)
            tk.Button(g, text="🔄 Refresh Cookie Skorlife", command=self.refresh_skorlife_cookie, bg="#7C3AED", fg="white", relief="flat", font=("Segoe UI", 9, "bold"), padx=12, pady=6, cursor="hand2").grid(row=1, column=1, sticky="w", padx=10, pady=6)

        elif self.role == "admin_master":
            tk.Label(g, text="Cookie TIN Master", bg="white", fg="#475569", font=("Segoe UI", 9, "bold")).grid(row=0, column=0, sticky="w", pady=6)
            ttk.Entry(g, textvariable=self.session_cookie, show="*").grid(row=0, column=1, sticky="ew", padx=8, pady=6)
            tk.Button(g, text="☁ Update Cloud TIN", command=self.update_cookie_to_cloud, bg="#E0F2FE", fg="#0369A1", relief="flat", padx=10, pady=5).grid(row=0, column=2, pady=6)

            tk.Label(g, text="Cookie Skorlife Master", bg="white", fg="#475569", font=("Segoe UI", 9, "bold")).grid(row=1, column=0, sticky="w", pady=6)
            ttk.Entry(g, textvariable=self.skorlife_cookie, show="*").grid(row=1, column=1, sticky="ew", padx=8, pady=6)
            tk.Button(g, text="☁ Update Cloud Skorlife", command=self.update_skorlife_cookie_to_cloud, bg="#EDE9FE", fg="#6D28D9", relief="flat", padx=10, pady=5).grid(row=1, column=2, pady=6)

            pc = self._card(p)
            pc.pack(fill="x", padx=26, pady=(0, 14))
            tk.Label(pc, text="PARAMETER ADMIN_MASTER", bg="white", font=("Segoe UI", 10, "bold")).pack(anchor="w", padx=16, pady=(12, 8))
            r = tk.Frame(pc, bg="white")
            r.pack(fill="x", padx=16, pady=(0, 14))
            
            tk.Label(r, text="X-User-ID", bg="white").pack(side="left")
            ttk.Entry(r, textvariable=self.x_user_id, width=8).pack(side="left", padx=(4, 10))
            
            tk.Label(r, text="Country", bg="white").pack(side="left")
            ttk.Entry(r, textvariable=self.x_country_id, width=5).pack(side="left", padx=(4, 10))

        logo = self._card(p)
        logo.pack(fill="both", expand=True, padx=26, pady=(0, 20))

        logo_path = next((x for x in [Path.cwd() / "XAGE.jpg", Path.cwd() / "logo.png"] if x.exists()), None)
        if logo_path:
            try:
                pil_logo = Image.open(logo_path)
                pil_logo.thumbnail((200, 200), Image.Resampling.LANCZOS)
                tk_logo = ImageTk.PhotoImage(pil_logo)
                lbl_logo = tk.Label(logo, image=tk_logo, bg="white")
                lbl_logo.image = tk_logo
                lbl_logo.pack(pady=20)
            except Exception:
                tk.Label(logo, text="[Logo XAGE]", bg="white", font=("Segoe UI", 12, "bold"), fg="#64748B").pack(pady=40)
        else:
            tk.Label(logo, text="XAGE DASHBOARD SYSTEM", bg="white", font=("Segoe UI", 12, "bold"), fg="#64748B").pack(pady=40)

    def _tin(self):
        p = self.content
        canvas = tk.Canvas(p, bg="#F5F7FB", highlightthickness=0)
        scrollbar = ttk.Scrollbar(p, orient="vertical", command=canvas.yview)
        scrollable_frame = tk.Frame(canvas, bg="#F5F7FB")

        scrollable_frame.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )

        canvas_window = canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")
        canvas.bind("<Configure>", lambda e: canvas.itemconfig(canvas_window, width=e.width))
        canvas.configure(yscrollcommand=scrollbar.set)

        scrollbar.pack(side="right", fill="y")
        canvas.pack(side="left", fill="both", expand=True)

        def _on_mw(e):
            try:
                if canvas.winfo_exists():
                    canvas.yview_scroll(int(-1 * (e.delta / 120)), "units")
            except Exception:
                pass
        canvas.bind_all("<MouseWheel>", _on_mw)

        p = scrollable_frame
        h = tk.Frame(p, bg="#F5F7FB")
        h.pack(fill="x", padx=26, pady=(22, 12))
        tk.Label(h, text="Dashboard TIN", bg="#F5F7FB", fg="#0F172A", font=("Segoe UI", 21, "bold")).pack(side="left")

        nav = self._card(p)
        nav.pack(fill="x", padx=26, pady=(0, 12))
        tk.Label(nav, text="OPERASIONAL", bg="white", fg="#64748B", font=("Segoe UI", 8, "bold")).pack(anchor="w", padx=14, pady=(10, 5))

        row = tk.Frame(nav, bg="white")
        row.pack(fill="x", padx=10, pady=(0, 10))
        self.mode_buttons = {}
        
        ops = [("Profile", "profile"), ("Statcard", "statcard"), ("Bill Statement", "bill"), ("Cek Debt", "debt"), ("All Contact", "all_contact")]
        if self.role in ("admin_master", "admin"):
            ops += [("CNAME", "cname"), ("IDNum", "idnum"), ("Check Payment", "check_payment")]

        for i, (lab, val) in enumerate(ops):
            row.columnconfigure(i, weight=1)
            b = tk.Button(row, text=lab, command=lambda v=val: self._op(v), bg="#2563EB" if val == "profile" else "#F1F5F9", fg="white" if val == "profile" else "#475569", relief="flat", font=("Segoe UI", 8, "bold"), pady=8)
            b.grid(row=0, column=i, sticky="ew", padx=3)
            self.mode_buttons[val] = b

        self.op_area = tk.Frame(p, bg="#F5F7FB")
        self.op_area.pack(fill="both", expand=True, padx=26)
        self._op("profile")

    def _op(self,val):
        for b in self.mode_buttons.values(): b.config(bg="#F1F5F9",fg="#475569")
        self.mode_buttons[val].config(bg="#2563EB",fg="white")
        if val=="check_payment": self._check_payment(); return
        self.mode_var.set(val)
        for w in self.op_area.winfo_children(): w.destroy()
        card=self._card(self.op_area); card.pack(fill="both",expand=True,pady=(0,16))
        names={"profile":"Profile","statcard":"Statcard","bill":"Bill Statement","debt":"Cek Debt","cname":"CNAME","idnum":"IDNum","all_contact":"All Contact"}
        tk.Label(card,text=names[val],bg="white",fg="#0F172A",font=("Segoe UI",14,"bold")).pack(anchor="w",padx=18,pady=(16,10))
        if val in ("profile","statcard","bill","debt","all_contact"):
            self.single_case_id=StringVar(); tk.Label(card,text="Case ID",bg="white",fg="#64748B",font=("Segoe UI",9,"bold")).pack(anchor="w",padx=18)
            ttk.Entry(card,textvariable=self.single_case_id).pack(fill="x",padx=18,ipady=5)
            self.start_btn=tk.Button(card,text="▶  EKSEKUSI",command=self.start,bg="#16A34A",fg="white",relief="flat",font=("Segoe UI",9,"bold"),pady=8,padx=18); self.start_btn.pack(anchor="w",padx=18,pady=12)
        else: self._batch(card)
        out=tk.Frame(card,bg="white"); out.pack(fill="both",expand=True,padx=18,pady=(2,18)); self.progress=ttk.Progressbar(out); self.progress.pack(fill="x")
        tk.Label(out,textvariable=self.status,bg="white",fg="#0284C7").pack(anchor="w",pady=5)
        self.log=ttk.Treeview(out,columns=("caseId","status","info"),show="headings");
        for c,t,w in (("caseId","Case ID",160),("status","Status",150),("info","Output / Keterangan",520)): self.log.heading(c,text=t); self.log.column(c,width=w,anchor="w")
        self.log.pack(fill="both",expand=True)

    def _batch(self,card):
        self.input_file=StringVar(); self.output_file=StringVar(value=str(Path.cwd()/DEFAULT_OUTPUT))
        tk.Label(card,text="Sumber data batch XLSX",bg="white",fg="#64748B").pack(anchor="w",padx=18,pady=(4,3)); r=tk.Frame(card,bg="white"); r.pack(fill="x",padx=18); ttk.Entry(r,textvariable=self.input_file).pack(side="left",fill="x",expand=True,ipady=4); tk.Button(r,text="📁 Pilih",command=self.choose_input,relief="flat").pack(side="right",padx=(8,0))
        tk.Label(card,text="Lokasi file output XLSX",bg="white",fg="#64748B").pack(anchor="w",padx=18,pady=(10,3)); r2=tk.Frame(card,bg="white"); r2.pack(fill="x",padx=18); ttk.Entry(r2,textvariable=self.output_file).pack(side="left",fill="x",expand=True,ipady=4); tk.Button(r2,text="💾 Simpan",command=self.choose_output,relief="flat").pack(side="right",padx=(8,0))

        btn_frame = tk.Frame(card, bg="white")
        btn_frame.pack(anchor="w", padx=18, pady=12)
        
        self.start_btn = tk.Button(btn_frame, text="▶  EKSEKUSI BATCH", command=self.start, bg="#16A34A", fg="white", relief="flat", font=("Segoe UI", 9, "bold"), pady=8, padx=18, cursor="hand2")
        self.start_btn.pack(side="left", padx=(0, 8))
        
        tk.Button(btn_frame, text="⏹  BERHENTI (STOP)", command=self.stop, bg="#DC2626", fg="white", relief="flat", font=("Segoe UI", 9, "bold"), pady=8, padx=18, cursor="hand2").pack(side="left")

    def _check_payment(self):
        for w in self.op_area.winfo_children(): w.destroy()
        card = self._card(self.op_area)
        card.pack(fill="both", expand=True, pady=(0, 16))
        
        tk.Label(card, text="Check Payment", bg="white", fg="#0F172A", font=("Segoe UI", 14, "bold")).pack(anchor="w", padx=18, pady=(12, 8))
        
        self.payment_db = StringVar()
        self.payment_collector = StringVar(value="Semua Collector (Pilih...)")
        self.payment_date = StringVar(value=datetime.date.today().strftime("%Y-%m-%d"))
        self.payment_output = StringVar(value=str(Path.cwd() / "hasil_check_payment.xlsx"))
        self.raw_payment_collectors = []
        
        form_frame = tk.Frame(card, bg="white")
        form_frame.pack(fill="x", padx=18, pady=(0, 6))

        tk.Label(form_frame, text="Database XLSX (Case ID & Collector)", bg="white", fg="#64748B", font=("Segoe UI", 8, "bold")).grid(row=0, column=0, sticky="w", pady=2)
        r_db = tk.Frame(form_frame, bg="white")
        r_db.grid(row=1, column=0, sticky="ew", pady=(0, 4))
        ttk.Entry(r_db, textvariable=self.payment_db, font=("Segoe UI", 9)).pack(side="left", fill="x", expand=True)
        tk.Button(r_db, text="📁 Pilih", command=self.choose_payment_input, bg="#F1F5F9", relief="flat", padx=8).pack(side="right", padx=(4, 0))

        tk.Label(form_frame, text="Collector Name (Filter Utama Scraping & View)", bg="white", fg="#64748B", font=("Segoe UI", 8, "bold")).grid(row=2, column=0, sticky="w", pady=2)
        
        r_coll = tk.Frame(form_frame, bg="white")
        r_coll.grid(row=3, column=0, sticky="ew", pady=(0, 4))
        self.btn_payment_collector = tk.Button(r_coll, textvariable=self.payment_collector, command=self.open_payment_collector_dialog, bg="#F1F5F9", fg="#1E293B", relief="flat", anchor="w", font=("Segoe UI", 9), padx=10, pady=5, cursor="hand2")
        self.btn_payment_collector.pack(side="left", fill="x", expand=True)
        self.fetch_collectors_from_gas()

        tk.Label(form_frame, text="Tanggal Filter (YYYY-MM-DD)", bg="white", fg="#64748B", font=("Segoe UI", 8, "bold")).grid(row=4, column=0, sticky="w", pady=2)
        r_date = tk.Frame(form_frame, bg="white")
        r_date.grid(row=5, column=0, sticky="ew", pady=(0, 4))
        ttk.Entry(r_date, textvariable=self.payment_date, font=("Segoe UI", 9)).pack(side="left", fill="x", expand=True)
        tk.Button(r_date, text="📅 Calendar", command=lambda: CustomDatePicker(self.root, self.payment_date), bg="#F1F5F9", relief="flat", padx=8).pack(side="right", padx=(4, 0))

        tk.Label(form_frame, text="Lokasi Output Excel", bg="white", fg="#64748B", font=("Segoe UI", 8, "bold")).grid(row=6, column=0, sticky="w", pady=2)
        r_out = tk.Frame(form_frame, bg="white")
        r_out.grid(row=7, column=0, sticky="ew", pady=(0, 6))
        ttk.Entry(r_out, textvariable=self.payment_output, font=("Segoe UI", 9)).pack(side="left", fill="x", expand=True)
        tk.Button(r_out, text="💾 Simpan", command=self.choose_payment_output, bg="#F1F5F9", relief="flat", padx=8).pack(side="right", padx=(4, 0))

        form_frame.columnconfigure(0, weight=1)

        r_btns = tk.Frame(card, bg="white")
        r_btns.pack(anchor="w", padx=18, pady=(0, 8))
        self.btn_exec_payment = tk.Button(r_btns, text="▶  EKSEKUSI CHECK PAYMENT", command=self._execute_check_payment, bg="#16A34A", fg="white", relief="flat", font=("Segoe UI", 9, "bold"), pady=6, padx=14, cursor="hand2")
        self.btn_exec_payment.pack(side="left", padx=(0, 8))
        
        tk.Button(r_btns, text="⏹  BERHENTI (STOP)", command=self.stop, bg="#DC2626", fg="white", relief="flat", font=("Segoe UI", 9, "bold"), pady=6, padx=14, cursor="hand2").pack(side="left", padx=(0, 8))
        
        tk.Button(r_btns, text="🔍 SHOW FILTER DATABASE", command=self.show_filter_from_gas, bg="#2563EB", fg="white", relief="flat", font=("Segoe UI", 9, "bold"), pady=6, padx=14, cursor="hand2").pack(side="left")

        log_frame = tk.Frame(card, bg="white")
        log_frame.pack(fill="both", expand=True, padx=18, pady=(0, 10))

        self.payment_progress = ttk.Progressbar(log_frame, mode="determinate")
        self.payment_progress.pack(fill="x", pady=(0, 2))

        self.payment_status = StringVar(value="✨ Modul Check Payment siap digunakan.")
        tk.Label(log_frame, textvariable=self.payment_status, bg="white", fg="#0284C7", font=("Segoe UI", 8, "italic")).pack(anchor="w", pady=(0, 4))

        self.payment_log_tree = ttk.Treeview(log_frame, columns=("caseId", "billId", "amount", "time", "collector", "status"), show="headings", height=6)
        cols = [("caseId", "Case ID", 110), ("billId", "Bill ID", 110), ("amount", "Jumlah Bayar", 100), ("time", "Waktu Bayar", 130), ("collector", "Collector Name", 130), ("status", "Status", 120)]
        for col, head, w in cols:
            self.payment_log_tree.heading(col, text=head)
            self.payment_log_tree.column(col, width=w, anchor="w")
        self.payment_log_tree.pack(fill="both", expand=True)

    def fetch_collectors_from_gas(self):
        def _fetch():
            try:
                res = requests.get(WEB_APP_URL + "?action=get_collectors&type=payment", timeout=15).json()
                if res.get("status") == "success":
                    self.raw_payment_collectors = res.get("collectors", [])
            except Exception:
                pass
        threading.Thread(target=_fetch, daemon=True).start()

    def open_payment_collector_dialog(self):
        if not hasattr(self, "raw_payment_collectors") or not self.raw_payment_collectors:
            messagebox.showwarning("Peringatan", "Daftar collector masih kosong atau sedang dimuat.")
            return
        
        current = self.payment_collector.get()
        current_list = [] if "Semua" in current else current.split(", ")

        dlg = MultiSelectCollectorDialog(self.root, "Pilih Collector (Check Payment)", self.raw_payment_collectors, current_list)
        self.root.wait_window(dlg)

        if dlg.selected_collectors:
            if len(dlg.selected_collectors) == len(self.raw_payment_collectors):
                self.payment_collector.set("Semua Collector (Terpilih)")
            else:
                self.payment_collector.set(", ".join(dlg.selected_collectors))
        else:
            self.payment_collector.set("Tidak ada collector dipilih")

    def show_filter_from_gas(self):
        collector_str = self.payment_collector.get().strip()
        collector_param = "" if ("Semua" in collector_str or "Tidak ada" in collector_str) else collector_str
        filter_date = self.payment_date.get().strip()
        
        def _show():
            try:
                self.payment_status.set("Menarik data filter dari Spreadsheet...")
                payload = {"action": "get_filtered_payments", "collector": collector_param, "date": filter_date}
                res = requests.post(WEB_APP_URL, json=payload, timeout=20).json()
                if res.get("status") == "success":
                    data = res.get("data", [])
                    self.root.after(0, lambda: self.show_table_window("Hasil Filter Database GAS", data))
                    self.payment_status.set(f"✅ Ditemukan {len(data)} data terfilter.")
                else:
                    messagebox.showwarning("Peringatan", res.get("message", "Gagal menarik data."))
            except Exception as e:
                messagebox.showerror("Error", f"Gagal terhubung ke cloud:\n{str(e)}")
        threading.Thread(target=_show, daemon=True).start()

    def choose_payment_input(self):
        f = filedialog.askopenfilename(filetypes=[("Excel Files", "*.xlsx")])
        if f:
            self.payment_db.set(f)

    def choose_payment_output(self):
        f = filedialog.asksaveasfilename(defaultextension=".xlsx", initialfile="hasil_check_payment.xlsx")
        if f:
            self.payment_output.set(f)

    def _execute_check_payment(self):
        db_path = self.payment_db.get().strip()
        collector = self.payment_collector.get().strip()
        filter_date = self.payment_date.get().strip()
        output_path = self.payment_output.get().strip()

        if "Tidak ada" in collector or not collector:
            messagebox.showwarning("Peringatan", "Pilih minimal satu collector terlebih dahulu.")
            return

        session_val = self.session_cookie.get().strip()
        if not session_val:
            messagebox.showerror("Error", "SESSION cookie kosong!")
            return

        selected_collectors_list = [c.strip() for c in collector.split(",")] if "Semua" not in collector else []
        case_ids = []
        
        if db_path and Path(db_path).exists():
            try:
                wb = load_workbook(db_path, read_only=True, data_only=True)
                ws = wb.active
                rows = ws.iter_rows(values_only=True)
                first = next(rows, None)
                if first:
                    headers = [str(x).strip().lower() if x is not None else "" for x in first]
                    try:
                        case_id_idx = next(i for i, h in enumerate(headers) if h in ("caseid", "case_id", "targetid", "id", "userid", "user_id"))
                    except StopIteration:
                        case_id_idx = 0

                    collector_idx = -1
                    for i, h in enumerate(headers):
                        if any(k in h for k in ("collector", "nama collector", "operator", "pic", "petugas", "agent", "cname")):
                            collector_idx = i
                            break

                    seen = set()
                    for row in rows:
                        if case_id_idx >= len(row) or row[case_id_idx] is None:
                            continue
                        c_id = str(row[case_id_idx]).strip()
                        if c_id.endswith(".0"):
                            c_id = c_id[:-2]
                        if not c_id:
                            continue

                        if selected_collectors_list and collector_idx != -1 and collector_idx < len(row):
                            row_collector = str(row[collector_idx] or "").strip().lower()
                            if not any(sc.lower() in row_collector for sc in selected_collectors_list):
                                continue

                        if c_id not in seen:
                            seen.add(c_id)
                            case_ids.append(c_id)
                wb.close()
            except Exception:
                pass

        if not case_ids:
            try:
                self.payment_status.set("Mengambil target Case ID dari Cloud...")
                collector_query = "" if not selected_collectors_list else ",".join(selected_collectors_list)
                payload = {"action": "get_payment_targets", "collector": collector_query}
                res = requests.post(WEB_APP_URL, json=payload, timeout=20).json()
                if res.get("status") == "success":
                    cloud_data = res.get("data", [])
                    extracted = []
                    for d in cloud_data:
                        val = d.get("caseId") or d.get("case_id") or d.get("caseid") or d.get("id")
                        if val:
                            extracted.append(str(val).strip())
                    case_ids = list(dict.fromkeys(extracted))
            except Exception:
                pass

        if not case_ids:
            messagebox.showwarning("Peringatan", "Tidak ditemukan Case ID untuk collector terpilih.")
            return

        self.stop_event.clear()
        self.running = True

        threading.Thread(
            target=self.payment_worker_thread,
            args=(case_ids, selected_collectors_list, filter_date, output_path, session_val),
            daemon=True,
        ).start()

    def payment_worker_thread(self, case_ids, collector_filters, filter_date, output_path, cookie_val):
        self.payment_status.set("Memproses Check Payment...")
        self.payment_progress["maximum"] = len(case_ids)
        self.payment_progress["value"] = 0
        self.root.after(0, lambda: self.payment_log_tree.delete(*self.payment_log_tree.get_children()))

        try:
            delay_seconds = float(self.request_delay.get().strip())
        except ValueError:
            delay_seconds = 0.4

        headers = {
            "Accept": "application/json, text/plain, */*",
            "Accept-Language": "en-US,en;q=0.9",
            "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36",
            "X-Country-Id": self.x_country_id.get().strip() if hasattr(self, "x_country_id") else "1",
            "X-User-Id": self.x_user_id.get().strip() if hasattr(self, "x_user_id") else "19581",
            "X-Desensitize": "false",
            "Referer": "https://ez-co.tin.group/micro/legacy-v1/",
            "Origin": "https://ez-co.tin.group",
            "Connection": "keep-alive"
        }
        cookies = {"SESSION": cookie_val}

        all_results = []
        done = 0
        total = len(case_ids)
        num_workers = max(1, min(int(self.workers.get() if hasattr(self, "workers") else DEFAULT_WORKERS), 10))

        def process_payment_cid(cid, session):
            if self.stop_event.is_set():
                return [{"caseId": cid, "billId": "-", "repaymentAmount": "-", "repaymentTime": "-", "collectorName": "-", "status": "Dibatalkan"}]
            try:
                if delay_seconds > 0:
                    time.sleep(delay_seconds)
                
                params = {"pageNo": 1, "pageSize": 20, "caseId": cid}
                resp = session.get(API_BILL, params=params, headers=headers, cookies=cookies, timeout=DEFAULT_TIMEOUT)
                if resp.status_code == 200:
                    obj = resp.json()
                    if str(obj.get("code", "")) == "0":
                        raw_data = obj.get("data")
                        items = raw_data if isinstance(raw_data, list) else (raw_data.get("data") or [] if isinstance(raw_data, dict) else [])
                        
                        matched = False
                        res_rows = []
                        for item in items:
                            if not isinstance(item, dict): 
                                continue
                            repay_time_raw = item.get("repaymentTime") or item.get("createTime")
                            formatted_date = self.format_timestamp(repay_time_raw, include_time=False) if repay_time_raw else ""
                            item_collector = str(item.get("collectorName") or item.get("operatorName") or "")
                            
                            date_match = (not filter_date) or (filter_date in formatted_date)
                            coll_match = (not collector_filters) or (not item_collector) or any(cf.lower() in item_collector.lower() for cf in collector_filters)

                            if date_match and coll_match:
                                res_rows.append({
                                    "caseId": cid,
                                    "billId": item.get("billId", "-"),
                                    "repaymentAmount": item.get("repaymentAmount", "-"),
                                    "repaymentTime": self.format_timestamp(repay_time_raw, True),
                                    "collectorName": item_collector or (collector_filters[0] if collector_filters else "-"),
                                    "status": "Match"
                                })
                                matched = True
                        
                        if not matched:
                            return [{"caseId": cid, "billId": "-", "repaymentAmount": "-", "repaymentTime": "-", "collectorName": "-", "status": "Tidak Sesuai Filter"}]
                        return res_rows
                    else:
                        return [{"caseId": cid, "billId": "-", "repaymentAmount": "-", "repaymentTime": "-", "collectorName": "-", "status": f"API Error: {obj.get('message', '')}"}]
                else:
                    return [{"caseId": cid, "billId": "-", "repaymentAmount": "-", "repaymentTime": "-", "collectorName": "-", "status": f"HTTP {resp.status_code}"}]
            except Exception as e:
                return [{"caseId": cid, "billId": "-", "repaymentAmount": "-", "repaymentTime": "-", "collectorName": "-", "status": f"Error: {str(e)[:40]}"}]

        with requests.Session() as s:
            adapter = requests.adapters.HTTPAdapter(pool_connections=num_workers, pool_maxsize=num_workers)
            s.mount("https://", adapter)
            with ThreadPoolExecutor(max_workers=num_workers) as executor:
                futures = {executor.submit(process_payment_cid, cid, s): cid for cid in case_ids}
                for future in as_completed(futures):
                    if self.stop_event.is_set():
                        self.root.after(0, lambda: self.payment_status.set("⏹ Proses dihentikan pengguna."))
                        break
                    res_list = future.result()
                    all_results.extend(res_list)
                    done += 1
                    
                    for r in res_list:
                        self.root.after(0, lambda item=r: self.payment_log_tree.insert("", 0, values=(item["caseId"], item["billId"], item["repaymentAmount"], item["repaymentTime"], item["collectorName"], item["status"])))
                    
                    self.root.after(0, lambda d=done: self.payment_progress.configure(value=d))
                    self.root.after(0, lambda d=done: self.payment_status.set(f"Check Payment berjalan... ({d}/{total})"))

        if not self.stop_event.is_set():
            try:
                wb = Workbook()
                ws = wb.active
                ws.title = "Check_Payment_Result"
                ws.append(["Case ID", "Bill ID", "Jumlah Bayar", "Waktu Bayar", "Collector Name", "Status"])
                for res in all_results:
                    ws.append([res["caseId"], res["billId"], res["repaymentAmount"], res["repaymentTime"], res["collectorName"], res["status"]])
                wb.save(output_path)
                wb.close()
                
                self.root.after(0, lambda: self.payment_status.set("Menyinkronkan data ke Cloud..."))
                try:
                    requests.post(WEB_APP_URL, json={"action": "save_payment_results", "results": all_results}, timeout=20)
                except Exception:
                    pass

                self.root.after(0, lambda: self.payment_status.set(f"✅ Selesai! Disimpan ke Excel & Cloud."))
                self.root.after(0, lambda: messagebox.showinfo("Sukses", f"Proses Check Payment selesai!\n\nDisimpan ke: {output_path}"))
            except Exception as e:
                self.root.after(0, lambda err=str(e): messagebox.showerror("Error", f"Gagal menyimpan file Excel: {err}"))

        self.running = False

    def _skorlife(self):
        p = self.content
        canvas = tk.Canvas(p, bg="#F5F7FB", highlightthickness=0)
        scrollbar = ttk.Scrollbar(p, orient="vertical", command=canvas.yview)
        scrollable_frame = tk.Frame(canvas, bg="#F5F7FB")

        scrollable_frame.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )

        canvas_window = canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")
        canvas.bind("<Configure>", lambda e: canvas.itemconfig(canvas_window, width=e.width))
        canvas.configure(yscrollcommand=scrollbar.set)

        scrollbar.pack(side="right", fill="y")
        canvas.pack(side="left", fill="both", expand=True)

        def _on_mw(e):
            try:
                if canvas.winfo_exists():
                    canvas.yview_scroll(int(-1 * (e.delta / 120)), "units")
            except Exception:
                pass
        canvas.bind_all("<MouseWheel>", _on_mw)

        p = scrollable_frame
        tk.Label(p, text="Dashboard Skorlife", bg="#F5F7FB", fg="#0F172A", font=("Segoe UI", 21, "bold")).pack(anchor="w", padx=26, pady=(22, 12))
        
        nav = self._card(p)
        nav.pack(fill="x", padx=26, pady=(0, 12))
        tk.Label(nav, text="OPERASIONAL SKORLIFE", bg="white", fg="#64748B", font=("Segoe UI", 8, "bold")).pack(anchor="w", padx=14, pady=(10, 5))
        
        row = tk.Frame(nav, bg="white")
        row.pack(fill="x", padx=10, pady=(0, 10))
        
        self.skorlife_op_buttons = {}
        ops = [("Batch Scraping", "batch"), ("Check Buyback", "check_buyback"), ("Check Account", "check_account")]
        for i, (lab, val) in enumerate(ops):
            row.columnconfigure(i, weight=1)
            b = tk.Button(row, text=lab, command=lambda v=val: self._op_skorlife(v), bg="#7C3AED" if val == "batch" else "#F1F5F9", fg="white" if val == "batch" else "#475569", relief="flat", font=("Segoe UI", 8, "bold"), pady=8)
            b.grid(row=0, column=i, sticky="ew", padx=3)
            self.skorlife_op_buttons[val] = b

        self.skorlife_op_area = tk.Frame(p, bg="#F5F7FB")
        self.skorlife_op_area.pack(fill="both", expand=True, padx=26)
        self._op_skorlife("batch")

    def _op_skorlife(self, val):
        for b in self.skorlife_op_buttons.values():
            b.config(bg="#F1F5F9", fg="#475569")
        self.skorlife_op_buttons[val].config(bg="#7C3AED", fg="white")

        for w in self.skorlife_op_area.winfo_children():
            w.destroy()

        if val == "check_buyback":
            self._check_buyback()
            return
        elif val == "check_account":
            self._check_account()
            return

        card = self._card(self.skorlife_op_area)
        card.pack(fill="both", expand=True, pady=(0, 16))
        
        tk.Label(card, text="Batch Scraping Skorlife", bg="white", fg="#7C3AED", font=("Segoe UI", 14, "bold")).pack(anchor="w", padx=18, pady=(16, 4))
        tk.Label(card, text="Input XLSX massal User ID / NIK Target", bg="white", fg="#64748B").pack(anchor="w", padx=18, pady=(0, 10))
        
        self.skorlife_input_file = StringVar()
        self.skorlife_output_file = StringVar(value=str(Path.cwd() / "hasil_skorlife.xlsx"))
        
        tk.Label(card, text="Sumber XLSX Target ID", bg="white", fg="#64748B").pack(anchor="w", padx=18)
        r = tk.Frame(card, bg="white")
        r.pack(fill="x", padx=18)
        ttk.Entry(r, textvariable=self.skorlife_input_file).pack(side="left", fill="x", expand=True, ipady=4)
        tk.Button(r, text="📁 Pilih", command=self.choose_skorlife_input, relief="flat").pack(side="right", padx=(8, 0))
        
        tk.Label(card, text="Output XLSX", bg="white", fg="#64748B").pack(anchor="w", padx=18, pady=(10, 3))
        ttk.Entry(card, textvariable=self.skorlife_output_file).pack(fill="x", padx=18, ipady=4)

        btn_frame = tk.Frame(card, bg="white")
        btn_frame.pack(anchor="w", padx=18, pady=12)

        self.skorlife_start_btn = tk.Button(btn_frame, text="▶  EKSEKUSI BATCH", command=self.start_skorlife_process, bg="#7C3AED", fg="white", relief="flat", font=("Segoe UI", 9, "bold"), pady=8, padx=18, cursor="hand2")
        self.skorlife_start_btn.pack(side="left", padx=(0, 8))

        tk.Button(btn_frame, text="⏹  BERHENTI (STOP)", command=self.stop_skorlife_process, bg="#DC2626", fg="white", relief="flat", font=("Segoe UI", 9, "bold"), pady=8, padx=18, cursor="hand2").pack(side="left")
        
        self.skorlife_progress = ttk.Progressbar(card)
        self.skorlife_progress.pack(fill="x", padx=18)
        tk.Label(card, textvariable=self.skorlife_status_var, bg="white", fg="#0284C7").pack(anchor="w", padx=18, pady=5)
        
        self.skorlife_log_tree = ttk.Treeview(card, columns=("targetId", "status", "info"), show="headings", height=8)
        for c, t, w in (("targetId", "Target ID", 160), ("status", "Status", 140), ("info", "Keterangan", 520)):
            self.skorlife_log_tree.heading(c, text=t)
            self.skorlife_log_tree.column(c, width=w, anchor="w")
        self.skorlife_log_tree.pack(fill="both", expand=True, padx=18, pady=(6, 18))
        self.root.after(100, self.drain_skorlife_log)

    def _check_buyback(self):
        card = self._card(self.skorlife_op_area)
        card.pack(fill="both", expand=True, pady=(0, 16))
        
        tk.Label(card, text="Check Buyback (Skorlife)", bg="white", fg="#7C3AED", font=("Segoe UI", 14, "bold")).pack(anchor="w", padx=18, pady=(12, 8))
        
        self.buyback_db = StringVar()
        self.buyback_collector = StringVar(value="Semua Collector (Pilih...)")
        self.buyback_date = StringVar(value="")
        self.buyback_output = StringVar(value=str(Path.cwd() / "hasil_check_buyback.xlsx"))
        self.raw_buyback_collectors = []
        
        form_frame = tk.Frame(card, bg="white")
        form_frame.pack(fill="x", padx=18, pady=(0, 6))

        tk.Label(form_frame, text="Database XLSX (User ID Target)", bg="white", fg="#64748B", font=("Segoe UI", 8, "bold")).grid(row=0, column=0, sticky="w", pady=2)
        r_db = tk.Frame(form_frame, bg="white")
        r_db.grid(row=1, column=0, sticky="ew", pady=(0, 4))
        ttk.Entry(r_db, textvariable=self.buyback_db, font=("Segoe UI", 9)).pack(side="left", fill="x", expand=True)
        tk.Button(r_db, text="📁 Pilih", command=self.choose_buyback_input, bg="#F1F5F9", relief="flat", padx=8).pack(side="right", padx=(4, 0))

        tk.Label(form_frame, text="Collector Name (Filter Utama Scraping & View)", bg="white", fg="#64748B", font=("Segoe UI", 8, "bold")).grid(row=2, column=0, sticky="w", pady=2)
        
        r_coll = tk.Frame(form_frame, bg="white")
        r_coll.grid(row=3, column=0, sticky="ew", pady=(0, 4))
        self.btn_buyback_collector = tk.Button(r_coll, textvariable=self.buyback_collector, command=self.open_buyback_collector_dialog, bg="#F1F5F9", fg="#1E293B", relief="flat", anchor="w", font=("Segoe UI", 9), padx=10, pady=5, cursor="hand2")
        self.btn_buyback_collector.pack(side="left", fill="x", expand=True)
        self.fetch_collectors_for_buyback()

        tk.Label(form_frame, text="Tanggal Filter (YYYY-MM-DD)", bg="white", fg="#64748B", font=("Segoe UI", 8, "bold")).grid(row=4, column=0, sticky="w", pady=2)
        r_date = tk.Frame(form_frame, bg="white")
        r_date.grid(row=5, column=0, sticky="ew", pady=(0, 4))
        ttk.Entry(r_date, textvariable=self.buyback_date, font=("Segoe UI", 9)).pack(side="left", fill="x", expand=True)
        tk.Button(r_date, text="📅 Calendar", command=lambda: CustomDatePicker(self.root, self.buyback_date), bg="#F1F5F9", relief="flat", padx=8).pack(side="right", padx=(4, 0))

        tk.Label(form_frame, text="Lokasi Output Excel", bg="white", fg="#64748B", font=("Segoe UI", 8, "bold")).grid(row=6, column=0, sticky="w", pady=2)
        r_out = tk.Frame(form_frame, bg="white")
        r_out.grid(row=7, column=0, sticky="ew", pady=(0, 6))
        ttk.Entry(r_out, textvariable=self.buyback_output, font=("Segoe UI", 9)).pack(side="left", fill="x", expand=True)
        tk.Button(r_out, text="💾 Simpan", command=self.choose_buyback_output, bg="#F1F5F9", relief="flat", padx=8).pack(side="right", padx=(4, 0))

        form_frame.columnconfigure(0, weight=1)

        r_btns = tk.Frame(card, bg="white")
        r_btns.pack(anchor="w", padx=18, pady=(0, 8))
        tk.Button(r_btns, text="▶  EKSEKUSI CHECK BUYBACK", command=self._execute_check_buyback, bg="#7C3AED", fg="white", relief="flat", font=("Segoe UI", 9, "bold"), pady=6, padx=14, cursor="hand2").pack(side="left", padx=(0, 8))
        tk.Button(r_btns, text="⏹  BERHENTI (STOP)", command=self.stop_skorlife_process, bg="#DC2626", fg="white", relief="flat", font=("Segoe UI", 9, "bold"), pady=6, padx=14, cursor="hand2").pack(side="left", padx=(0, 8))
        tk.Button(r_btns, text="🔍 SHOW FILTER DATABASE", command=self.show_buyback_filter_from_gas, bg="#2563EB", fg="white", relief="flat", font=("Segoe UI", 9, "bold"), pady=6, padx=14, cursor="hand2").pack(side="left")

        log_frame = tk.Frame(card, bg="white")
        log_frame.pack(fill="both", expand=True, padx=18, pady=(0, 10))

        self.buyback_progress = ttk.Progressbar(log_frame, mode="determinate")
        self.buyback_progress.pack(fill="x", pady=(0, 2))

        self.buyback_status = StringVar(value="✨ Modul Check Buyback siap digunakan.")
        tk.Label(log_frame, textvariable=self.buyback_status, bg="white", fg="#0284C7", font=("Segoe UI", 8, "italic")).pack(anchor="w", pady=(0, 4))

        self.buyback_log_tree = ttk.Treeview(log_frame, columns=("userId", "billId", "amount", "time", "collector", "status"), show="headings", height=6)
        cols = [("userId", "User ID", 110), ("billId", "Bill ID", 110), ("amount", "Jumlah Bayar", 100), ("time", "Waktu Bayar", 130), ("collector", "Collector Name", 130), ("status", "Status", 120)]
        for col, head, w in cols:
            self.buyback_log_tree.heading(col, text=head)
            self.buyback_log_tree.column(col, width=w, anchor="w")
        self.buyback_log_tree.pack(fill="both", expand=True)

    def fetch_collectors_for_buyback(self):
        def _fetch():
            try:
                res = requests.get(WEB_APP_URL + "?action=get_collectors&type=buyback", timeout=15).json()
                if res.get("status") == "success":
                    self.raw_buyback_collectors = res.get("collectors", [])
            except Exception:
                pass
        threading.Thread(target=_fetch, daemon=True).start()

    def open_buyback_collector_dialog(self):
        if not hasattr(self, "raw_buyback_collectors") or not self.raw_buyback_collectors:
            messagebox.showwarning("Peringatan", "Daftar collector masih kosong.")
            return
        
        current = self.buyback_collector.get()
        current_list = [] if "Semua" in current else current.split(", ")

        dlg = MultiSelectCollectorDialog(self.root, "Pilih Collector (Check Buyback)", self.raw_buyback_collectors, current_list)
        self.root.wait_window(dlg)

        if dlg.selected_collectors:
            if len(dlg.selected_collectors) == len(self.raw_buyback_collectors):
                self.buyback_collector.set("Semua Collector (Terpilih)")
            else:
                self.buyback_collector.set(", ".join(dlg.selected_collectors))
        else:
            self.buyback_collector.set("Tidak ada collector dipilih")

    def show_buyback_filter_from_gas(self):
        collector_str = self.buyback_collector.get().strip()
        collector_param = "" if ("Semua" in collector_str or "Tidak ada" in collector_str) else collector_str
        filter_date = self.buyback_date.get().strip()
        
        def _show():
            try:
                self.buyback_status.set("Menarik data filter Buyback dari Spreadsheet...")
                payload = {"action": "get_filtered_buyback", "collector": collector_param, "date": filter_date}
                res = requests.post(WEB_APP_URL, json=payload, timeout=20).json()
                if res.get("status") == "success":
                    data = res.get("data", [])
                    self.root.after(0, lambda: self.show_table_window("Hasil Filter Database Buyback", data))
                    self.buyback_status.set(f"✅ Ditemukan {len(data)} data buyback terfilter.")
                else:
                    messagebox.showwarning("Peringatan", res.get("message", "Gagal menarik data."))
            except Exception as e:
                messagebox.showerror("Error", f"Gagal terhubung ke cloud:\n{str(e)}")
        threading.Thread(target=_show, daemon=True).start()

    def choose_buyback_input(self):
        f = filedialog.askopenfilename(filetypes=[("Excel Files", "*.xlsx")])
        if f:
            self.buyback_db.set(f)

    def choose_buyback_output(self):
        f = filedialog.asksaveasfilename(defaultextension=".xlsx", initialfile="hasil_check_buyback.xlsx")
        if f:
            self.buyback_output.set(f)

    def _execute_check_buyback(self):
        db_path = self.buyback_db.get().strip()
        collector = self.buyback_collector.get().strip()
        filter_date = self.buyback_date.get().strip()
        output_path = self.buyback_output.get().strip()

        if "Tidak ada" in collector or not collector:
            messagebox.showwarning("Peringatan", "Pilih minimal satu collector terlebih dahulu.")
            return

        skor_cookie = self.skorlife_cookie.get().strip()
        if not skor_cookie:
            messagebox.showerror("Error", "Cookie Skorlife kosong!")
            return

        selected_collectors_list = [c.strip() for c in collector.split(",")] if "Semua" not in collector else []
        raw_user_ids = []
        
        if db_path and Path(db_path).exists():
            try:
                wb = load_workbook(db_path, read_only=True, data_only=True)
                ws = wb.active
                rows = ws.iter_rows(values_only=True)
                first = next(rows, None)
                if first:
                    headers = [str(x).strip().lower() if x is not None else "" for x in first]
                    try:
                        user_id_idx = next(i for i, h in enumerate(headers) if h in ("userid", "user_id", "caseid", "case_id", "targetid", "id"))
                    except StopIteration:
                        user_id_idx = 0

                    collector_idx = -1
                    for i, h in enumerate(headers):
                        if any(k in h for k in ("collector", "nama collector", "operator", "pic", "petugas", "agent", "cname")):
                            collector_idx = i
                            break

                    seen = set()
                    for row in rows:
                        if user_id_idx >= len(row) or row[user_id_idx] is None:
                            continue
                        uid = str(row[user_id_idx]).strip()
                        if uid.endswith(".0"):
                            uid = uid[:-2]
                        if not uid:
                            continue

                        if selected_collectors_list and collector_idx != -1 and collector_idx < len(row):
                            row_collector = str(row[collector_idx] or "").strip().lower()
                            if not any(sc.lower() in row_collector for sc in selected_collectors_list):
                                continue

                        if uid not in seen:
                            seen.add(uid)
                            raw_user_ids.append(uid)
                wb.close()
            except Exception:
                pass

        if not raw_user_ids:
            try:
                self.buyback_status.set("Mengambil target User ID dari Cloud...")
                collector_query = "" if not selected_collectors_list else ",".join(selected_collectors_list)
                payload = {"action": "get_buyback_targets", "collector": collector_query}
                res = requests.post(WEB_APP_URL, json=payload, timeout=20).json()
                if res.get("status") == "success":
                    cloud_data = res.get("data", [])
                    extracted = []
                    for d in cloud_data:
                        val = d.get("userId") or d.get("user_id") or d.get("userid") or d.get("id")
                        if val:
                            extracted.append(str(val).strip())
                    raw_user_ids = list(dict.fromkeys(extracted))
            except Exception:
                pass

        if not raw_user_ids:
            messagebox.showwarning("Peringatan", "Tidak ditemukan User ID untuk collector terpilih.")
            return

        formatted_user_ids = [str(uid).strip() for uid in raw_user_ids if str(uid).strip()]

        self.skorlife_stop_event.clear()
        self.skorlife_running = True

        threading.Thread(
            target=self.buyback_worker_thread,
            args=(formatted_user_ids, selected_collectors_list, filter_date, output_path, skor_cookie),
            daemon=True,
        ).start()

    def buyback_worker_thread(self, user_ids, collector_filters, filter_date, output_path, cookie_val):
        self.buyback_status.set("Memproses Check Buyback...")
        self.buyback_progress["maximum"] = len(user_ids)
        self.buyback_progress["value"] = 0
        self.root.after(0, lambda: self.buyback_log_tree.delete(*self.buyback_log_tree.get_children()))

        try:
            delay_seconds = float(self.request_delay.get().strip())
        except ValueError:
            delay_seconds = 0.4

        headers = {
            "Accept": "*/*",
            "Accept-Language": "en-US,en;q=0.9",
            "Content-Type": "application/json",
            "Referer": "https://collection.skorcard.app/",
            "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36",
        }
        cookies = {"sc_token": cookie_val}

        all_results = []
        done = 0
        total = len(user_ids)
        num_workers = max(1, min(int(self.skorlife_workers.get() if hasattr(self, "skorlife_workers") else DEFAULT_WORKERS), 10))

        def process_buyback_uid(uid, session):
            if self.skorlife_stop_event.is_set():
                return [{"userId": uid, "billId": "-", "repaymentAmount": "-", "repaymentTime": "-", "collectorName": "-", "status": "Dibatalkan"}]
            try:
                if delay_seconds > 0:
                    time.sleep(delay_seconds)

                target_url = f"{API_SKORLIFE_REPAYMENTS}/{uid}/repayments"
                resp = session.get(target_url, headers=headers, cookies=cookies, timeout=DEFAULT_TIMEOUT)
                if resp.status_code == 200:
                    obj = resp.json()
                    
                    if isinstance(obj, list):
                        items = obj
                    elif isinstance(obj, dict):
                        raw_data = obj.get("data") or obj
                        if isinstance(raw_data, list):
                            items = raw_data
                        elif isinstance(raw_data, dict):
                            items = raw_data.get("history") or raw_data.get("repayments") or [raw_data]
                        else:
                            items = [raw_data]
                    else:
                        items = []

                    if not items or (len(items) == 1 and not items[0]):
                        return [{
                            "userId": uid,
                            "billId": "-",
                            "repaymentAmount": "-",
                            "repaymentTime": "-",
                            "collectorName": "-",
                            "status": "Data Kosong"
                        }]

                    res_rows = []
                    for item in items:
                        if not isinstance(item, dict):
                            continue
                        repay_time_raw = (
                            item.get("repayment_date")
                            or item.get("repaymentTime")
                            or item.get("createTime")
                            or item.get("date")
                            or item.get("time")
                            or item.get("snapshot_date")
                        )
                        formatted_date = str(repay_time_raw or "-")
                        
                        item_collector = str(
                            item.get("collectorName")
                            or item.get("operatorName")
                            or item.get("collector")
                            or item.get("owner_name")
                            or ""
                        )
                        
                        date_match = (not filter_date) or (filter_date in formatted_date)
                        coll_match = (
                            (not collector_filters)
                            or (not item_collector)
                            or any(cf.lower() in item_collector.lower() for cf in collector_filters)
                        )

                        if date_match and (coll_match or not item_collector):
                            res_rows.append({
                                "userId": uid,
                                "billId": item.get("transaction_id") or item.get("billId") or item.get("id", "-"),
                                "repaymentAmount": item.get("transaction_amount") or item.get("amount") or item.get("repaymentAmount") or item.get("buyback_amount_paid_by_skor", "-"),
                                "repaymentTime": formatted_date,
                                "collectorName": item_collector or (collector_filters[0] if collector_filters else "System"),
                                "status": "Match Buyback"
                            })
                    
                    if not res_rows:
                        return [{
                            "userId": uid,
                            "billId": "-",
                            "repaymentAmount": "-",
                            "repaymentTime": "-",
                            "collectorName": "-",
                            "status": "Tidak Sesuai Filter"
                        }]
                    return res_rows
                else:
                    return [{"userId": uid, "billId": "-", "repaymentAmount": "-", "repaymentTime": "-", "collectorName": "-", "status": f"HTTP {resp.status_code}"}]
            except Exception as e:
                return [{"userId": uid, "billId": "-", "repaymentAmount": "-", "repaymentTime": "-", "collectorName": "-", "status": f"Error: {str(e)[:40]}"}]

        with requests.Session() as s:
            adapter = requests.adapters.HTTPAdapter(pool_connections=num_workers, pool_maxsize=num_workers)
            s.mount("https://", adapter)
            with ThreadPoolExecutor(max_workers=num_workers) as executor:
                futures = {executor.submit(process_buyback_uid, uid, s): uid for uid in user_ids}
                for future in as_completed(futures):
                    if self.skorlife_stop_event.is_set():
                        self.root.after(0, lambda: self.buyback_status.set("⏹ Proses dihentikan pengguna."))
                        break
                    res_list = future.result()
                    all_results.extend(res_list)
                    done += 1
                    
                    for r in res_list:
                        self.root.after(0, lambda item=r: self.buyback_log_tree.insert("", 0, values=(item["userId"], item["billId"], item["repaymentAmount"], item["repaymentTime"], item["collectorName"], item["status"])))
                    
                    self.root.after(0, lambda d=done: self.buyback_progress.configure(value=d))
                    self.root.after(0, lambda d=done: self.buyback_status.set(f"Check Buyback berjalan... ({d}/{total})"))

        if not self.skorlife_stop_event.is_set():
            try:
                wb = Workbook()
                ws = wb.active
                ws.title = "Check_Buyback_Result"
                ws.append(["User ID (Skorlife)", "Bill ID", "Jumlah Bayar", "Waktu Bayar", "Collector Name", "Status"])
                for res in all_results:
                    ws.append([res["userId"], res["billId"], res["repaymentAmount"], res["repaymentTime"], res["collectorName"], res["status"]])
                wb.save(output_path)
                wb.close()

                self.root.after(0, lambda: self.buyback_status.set("Menyinkronkan data ke Cloud..."))
                try:
                    requests.post(WEB_APP_URL, json={"action": "save_buyback_results", "results": all_results}, timeout=20)
                except Exception:
                    pass

                self.root.after(0, lambda: self.buyback_status.set(f"✅ Selesai! Disimpan ke Excel & Cloud."))
                self.root.after(0, lambda: messagebox.showinfo("Sukses", f"Proses Check Buyback selesai!\nDisimpan ke: {output_path}"))
            except Exception as e:
                self.root.after(0, lambda err=str(e): messagebox.showerror("Error", f"Gagal menyimpan file Excel: {err}"))

        self.skorlife_running = False

    def _check_account(self):
        card = self._card(self.skorlife_op_area)
        card.pack(fill="both", expand=True, pady=(0, 16))
        
        tk.Label(card, text="Check Account (Skorlife)", bg="white", fg="#7C3AED", font=("Segoe UI", 14, "bold")).pack(anchor="w", padx=18, pady=(12, 8))
        
        self.account_db = StringVar()
        self.account_output = StringVar(value=str(Path.cwd() / "hasil_check_account.xlsx"))
        if not hasattr(self, "skorlife_workers"):
            self.skorlife_workers = IntVar(value=DEFAULT_WORKERS)
        
        form_frame = tk.Frame(card, bg="white")
        form_frame.pack(fill="x", padx=18, pady=(0, 6))

        tk.Label(form_frame, text="Database XLSX (Header fleksibel)", bg="white", fg="#64748B", font=("Segoe UI", 8, "bold")).grid(row=0, column=0, sticky="w", pady=2)
        r_db = tk.Frame(form_frame, bg="white")
        r_db.grid(row=1, column=0, sticky="ew", pady=(0, 4))
        ttk.Entry(r_db, textvariable=self.account_db, font=("Segoe UI", 9)).pack(side="left", fill="x", expand=True)
        tk.Button(r_db, text="📁 Pilih", command=self.choose_account_input, bg="#F1F5F9", relief="flat", padx=8).pack(side="right", padx=(4, 0))

        tk.Label(form_frame, text="Lokasi Output Excel", bg="white", fg="#64748B", font=("Segoe UI", 8, "bold")).grid(row=2, column=0, sticky="w", pady=2)
        r_out = tk.Frame(form_frame, bg="white")
        r_out.grid(row=3, column=0, sticky="ew", pady=(0, 6))
        ttk.Entry(r_out, textvariable=self.account_output, font=("Segoe UI", 9)).pack(side="left", fill="x", expand=True)
        tk.Button(r_out, text="💾 Simpan", command=self.choose_account_output, bg="#F1F5F9", relief="flat", padx=8).pack(side="right", padx=(4, 0))

        form_frame.columnconfigure(0, weight=1)

        r_btns = tk.Frame(card, bg="white")
        r_btns.pack(anchor="w", padx=18, pady=(0, 8))
        tk.Button(r_btns, text="▶  EKSEKUSI CHECK ACCOUNT", command=self._execute_check_account, bg="#7C3AED", fg="white", relief="flat", font=("Segoe UI", 9, "bold"), pady=6, padx=14, cursor="hand2").pack(side="left", padx=(0, 8))
        tk.Button(r_btns, text="⏹  BERHENTI (STOP)", command=self.stop_skorlife_process, bg="#DC2626", fg="white", relief="flat", font=("Segoe UI", 9, "bold"), pady=6, padx=14, cursor="hand2").pack(side="left")

        log_frame = tk.Frame(card, bg="white")
        log_frame.pack(fill="both", expand=True, padx=18, pady=(0, 10))

        self.account_progress = ttk.Progressbar(log_frame, mode="determinate")
        self.account_progress.pack(fill="x", pady=(0, 2))

        self.account_status = StringVar(value="✨ Modul Check Account siap digunakan.")
        tk.Label(log_frame, textvariable=self.account_status, bg="white", fg="#0284C7", font=("Segoe UI", 8, "italic")).pack(anchor="w", pady=(0, 4))

        self.account_log_tree = ttk.Treeview(log_frame, columns=("userId", "status", "info"), show="headings", height=6)
        cols = [("userId", "User ID", 150), ("status", "Status", 150), ("info", "Keterangan Account", 400)]
        for col, head, w in cols:
            self.account_log_tree.heading(col, text=head)
            self.account_log_tree.column(col, width=w, anchor="w")
        self.account_log_tree.pack(fill="both", expand=True)

    def choose_account_input(self):
        f = filedialog.askopenfilename(filetypes=[("Excel Files", "*.xlsx")])
        if f:
            self.account_db.set(f)

    def choose_account_output(self):
        f = filedialog.asksaveasfilename(defaultextension=".xlsx", initialfile="hasil_check_account.xlsx")
        if f:
            self.account_output.set(f)

    def _execute_check_account(self):
        db_path = self.account_db.get().strip()
        output_path = self.account_output.get().strip()
        skor_cookie = self.skorlife_cookie.get().strip()

        if not db_path or not Path(db_path).exists():
            messagebox.showerror("Error", "Pilih file Database XLSX terlebih dahulu.")
            return
        if not skor_cookie:
            messagebox.showerror("Error", "Cookie Skorlife kosong!")
            return

        try:
            user_ids = self.read_case_ids(db_path)
        except Exception as e:
            messagebox.showerror("Error XLSX", str(e))
            return

        if not user_ids:
            messagebox.showwarning("Peringatan", "Tidak ada User ID ditemukan di file Excel.")
            return

        self.skorlife_stop_event.clear()
        self.skorlife_running = True

        threading.Thread(
            target=self.account_worker_thread,
            args=(user_ids, output_path, skor_cookie),
            daemon=True,
        ).start()

    def account_worker_thread(self, user_ids, output_path, cookie_val):
        self.account_status.set("Memproses Check Account...")
        self.account_progress["maximum"] = len(user_ids)
        self.account_progress["value"] = 0
        self.root.after(0, lambda: self.account_log_tree.delete(*self.account_log_tree.get_children()))

        try:
            delay_seconds = float(self.request_delay.get().strip())
        except ValueError:
            delay_seconds = 0.4

        headers = {
            "Accept": "application/json, text/plain, */*",
            "Accept-Language": "en-US,en;q=0.9",
            "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36",
            "X-Country-Id": self.x_country_id.get().strip() if hasattr(self, "x_country_id") else "1",
            "X-User-Id": self.x_user_id.get().strip() if hasattr(self, "x_user_id") else "19581",
            "X-Desensitize": "false",
            "Referer": "https://collection.skorcard.app/",
        }
        cookies = {"sc_token": cookie_val}

        all_results = []
        done = 0
        total = len(user_ids)
        num_workers = max(1, min(int(self.skorlife_workers.get() if hasattr(self, "skorlife_workers") else DEFAULT_WORKERS), 10))

        def process_account_uid(uid, session):
            if self.skorlife_stop_event.is_set():
                return uid, "Dibatalkan", "STOP"
            try:
                if delay_seconds > 0:
                    time.sleep(delay_seconds)
                target_url = f"{API_SKORLIFE}/{uid}"
                resp = session.get(target_url, headers=headers, cookies=cookies, timeout=DEFAULT_TIMEOUT)
                if resp.status_code == 200:
                    res_json = resp.json()
                    if res_json:
                        return uid, "AKTIF", "Account valid dan aktif"
                    else:
                        return uid, "NULL", "Data account kosong"
                else:
                    return uid, f"HTTP {resp.status_code}", "Gagal mengambil data"
            except Exception as e:
                return uid, "Error", str(e)[:100]

        with requests.Session() as s:
            adapter = requests.adapters.HTTPAdapter(pool_connections=num_workers, pool_maxsize=num_workers)
            s.mount("https://", adapter)
            with ThreadPoolExecutor(max_workers=num_workers) as executor:
                futures = {executor.submit(process_account_uid, uid, s): uid for uid in user_ids}
                for future in as_completed(futures):
                    if self.skorlife_stop_event.is_set():
                        self.root.after(0, lambda: self.account_status.set("⏹ Proses dihentikan pengguna."))
                        break
                    uid, status_res, info_res = future.result()
                    all_results.append((uid, status_res, info_res))
                    done += 1
                    
                    self.root.after(0, lambda u=uid, s=status_res, i=info_res: self.account_log_tree.insert("", 0, values=(u, s, i)))
                    self.root.after(0, lambda d=done: self.account_progress.configure(value=d))
                    self.root.after(0, lambda d=done: self.account_status.set(f"Check Account berjalan... ({d}/{total})"))

        if not self.skorlife_stop_event.is_set():
            try:
                wb = Workbook()
                ws = wb.active
                ws.title = "Check_Account_Result"
                ws.append(["User ID", "Status", "Keterangan Account"])
                for uid, stat, info in all_results:
                    ws.append([uid, stat, info])
                wb.save(output_path)
                wb.close()
                self.root.after(0, lambda: self.account_status.set(f"✅ Selesai! Disimpan ke: {output_path}"))
                self.root.after(0, lambda: messagebox.showinfo("Sukses", f"Proses Check Account selesai!\nDisimpan ke: {output_path}"))
            except Exception as e:
                self.root.after(0, lambda err=str(e): messagebox.showerror("Error", f"Gagal menyimpan file Excel: {err}"))

        self.skorlife_running = False


if __name__ == "__main__":
    login_root = tk.Tk()
    LoginWindow(login_root)
    login_root.mainloop()