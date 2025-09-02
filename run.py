import threading
import time
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import csv
from datetime import datetime
import urllib.parse
import os, tempfile, shutil, traceback  # added for profile handling

# Optional Excel support
try:
    import pandas as pd  # type: ignore
except ImportError:  # pragma: no cover
    pd = None

# Selenium imports (lazy import inside class methods to allow GUI to load without driver)

DATE_FORMAT_INPUT = "%b %d"  # e.g., Jul 16

TEMPLATES = [
    "Happy Birthday $name! 🎉 Wishing you a year filled with success, good health and happiness!",
    "Many happy returns of the day, $name! 🎂 May your day be as amazing as you are!",
    "Have a fantastic birthday $name! 🎈 Stay blessed and keep shining!",
    "Warmest birthday wishes $name! 🌟 May all your goals move closer today!",
    "Cheers to you $name on your birthday! 🥳 Have a wonderful celebration!",
    "Happy Birthday $name! 🎁 Wishing you joy, peace and prosperity!",
    "It's your day $name! 🎂 Celebrate, smile and enjoy every moment!",
    "Best wishes $name! 🎉 May this new year of life bring great achievements!"
]

DEFAULT_COUNTRY_CODE = "91"  # Adjust if needed
HEADLESS = False  # set True only after things work visually
USE_API_MODE = True  # New: use api.whatsapp.com intermediate page requiring Continue click

# --- Paste-in helpers (adapted) -------------------------------------------------
# Pause flag and toggle (allows Ctrl+S to pause when keyboard available)
paused = False

def toggle_pause():
    global paused
    paused = not paused
    print("Paused." if paused else "Resumed.")

try:
    import keyboard  # type: ignore
    try:
        keyboard.add_hotkey("ctrl+s", toggle_pause)
    except Exception:
        # may require admin privileges on Windows; ignore if unavailable
        pass
except Exception:
    keyboard = None  # not available


def smart_sleep(duration: int):
    """Sleep in one-second intervals and respect pause flag."""
    elapsed = 0
    while elapsed < duration:
        if paused:
            print("Execution paused. Press Ctrl+S to resume.")
            while paused:
                time.sleep(0.5)
        time.sleep(1)
        elapsed += 1


def simulate_human_behavior(driver):
    # occasional scroll or random click
    from random import randint
    if randint(1, 4) == 1:
        try:
            driver.execute_script(f"window.scrollBy(0, {randint(50, 300)});")
        except Exception:
            pass


def send_text_message(driver, contact_number: str, text_message: str, report_file) -> bool:
    """Open chat for contact_number and send text_message via WhatsApp Web.
    Returns True on success, False on failure.
    """
    try:
        from selenium.webdriver.common.by import By  # type: ignore
        from selenium.webdriver.support.ui import WebDriverWait  # type: ignore
        from selenium.webdriver.support import expected_conditions as EC  # type: ignore
        from urllib.parse import quote
        from random import randint
        encoded = quote(text_message)
        url = f'https://web.whatsapp.com/send?phone={contact_number}&text={encoded}'
        print(f"Opening chat for {contact_number}...")
        driver.get(url)
        wait_time = randint(12, 45)
        print(f"Prefilled message. Waiting {wait_time}s before sending to {contact_number}...")
        smart_sleep(wait_time)
        simulate_human_behavior(driver)

        # user-friendly status while searching for send button
        print("Searching for send button...")
        click_btn = WebDriverWait(driver, 45).until(
            EC.element_to_be_clickable((By.XPATH, "//button[@data-tab='11']"))
        )
        print("Send button found. Sending message...")
        smart_sleep(1)
        click_btn.click()
        smart_sleep(1)
        print("Message sent to:", contact_number)
        try:
            report_file.write(f"Text message sent to: {contact_number}\n")
        except Exception:
            pass
        return True
    except Exception as e:
        print(f"Failed to send to {contact_number}: {e}")
        try:
            report_file.write(f"Text message sending failed: {contact_number} Error: {e}\n")
        except Exception:
            pass
        return False

# --- end helpers ---------------------------------------------------------------

class BirthdayMessengerApp:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("Birthday WhatsApp Messenger")
        self.file_path_var = tk.StringVar()
        self.template_index = 0
        self.template_text = tk.StringVar(value=TEMPLATES[self.template_index])
        self.is_sending = False
        self.sent_numbers = set()  # session memory
        self.data_rows = []  # list of dicts with keys: Name, Phone, Birth Date
        self.driver = None
        self.status_map = {}  # phone -> status
        # New: Chrome profile settings
        # Prefill the user-data dir so Default profile is used by default
        # (keeps user from having to browse)
        self.chrome_user_data_dir = tk.StringVar(value=r'C:\Users\hp\AppData\Local\Google\Chrome\User Data')
        self.chrome_profile_dir = tk.StringVar(value='Default')  # e.g. Default, Profile 1, Profile 2
        self.profile_combo = None  # will hold combobox widget
        self.temp_profile_dir = None  # fallback temp dir path
        self._temp_created = False  # whether the temp profile dir was created by this app
        self.log_list = None

        self._build_ui()
        # Auto-load profiles from the prefilled user-data dir so Default is selected by default
        try:
            self.load_profiles()
        except Exception:
            pass

    # ---------------- UI -----------------
    def _build_ui(self):
        frm_top = ttk.Frame(self.root)
        frm_top.pack(fill='x', padx=8, pady=6)

        ttk.Label(frm_top, text="Data File (.csv / .xlsx)").pack(anchor='w')
        file_row = ttk.Frame(frm_top)
        file_row.pack(fill='x', pady=2)
        ttk.Entry(file_row, textvariable=self.file_path_var).pack(side='left', fill='x', expand=True)
        ttk.Button(file_row, text="Browse", command=self.browse_file).pack(side='left', padx=4)
        ttk.Button(file_row, text="Load", command=self.load_data).pack(side='left')

        # Chrome profile configuration
        prof_frame = ttk.Labelframe(self.root, text="Chrome Profile (Optional - keeps WhatsApp logged in)")
        prof_frame.pack(fill='x', padx=8, pady=4)
        row1 = ttk.Frame(prof_frame)
        row1.pack(fill='x', pady=1)
        ttk.Label(row1, text="User Data Dir:").pack(side='left')
        ttk.Entry(row1, textvariable=self.chrome_user_data_dir).pack(side='left', fill='x', expand=True)
        ttk.Button(row1, text="Browse", command=self.browse_user_data_dir).pack(side='left', padx=4)
        ttk.Button(row1, text="Load Profiles", command=self.load_profiles).pack(side='left')
        row2 = ttk.Frame(prof_frame)
        row2.pack(fill='x', pady=1)
        ttk.Label(row2, text="Profile Folder:").pack(side='left')
        self.profile_combo = ttk.Combobox(row2, width=22, textvariable=self.chrome_profile_dir, values=['Default'])
        self.profile_combo.pack(side='left', padx=4)
        ttk.Label(row2, text="(choose after loading)").pack(side='left')

        template_frame = ttk.Labelframe(self.root, text="Message Template ($name, $phone placeholders)")
        template_frame.pack(fill='both', padx=8, pady=6)
        self.txt_template = tk.Text(template_frame, height=4, wrap='word')
        self.txt_template.pack(fill='both', expand=True)
        self.txt_template.insert('1.0', self.template_text.get())

        temp_btn_row = ttk.Frame(template_frame)
        temp_btn_row.pack(fill='x', pady=3)
        ttk.Button(temp_btn_row, text="Prev Template", command=lambda: self.rotate_template(-1)).pack(side='left')
        ttk.Button(temp_btn_row, text="Next Template", command=lambda: self.rotate_template(1)).pack(side='left', padx=4)
        ttk.Button(temp_btn_row, text="Add as New", command=self.add_new_template).pack(side='left')

        mid_frame = ttk.Frame(self.root)
        mid_frame.pack(fill='both', expand=True, padx=8, pady=4)

        # Treeview for today's birthdays
        tv_frame = ttk.Labelframe(mid_frame, text="Birthdays")
        tv_frame.pack(side='left', fill='both', expand=True)
        columns = ("name", "phone", "birthdate", "status")
        # reduce height so birthday area uses less vertical space
        self.tree = ttk.Treeview(tv_frame, columns=columns, show='headings', height=6)
        for col, txt, w in [("name", "Name", 140), ("phone", "Phone", 110), ("birthdate", "Birth Date", 90), ("status", "Status", 110)]:
            self.tree.heading(col, text=txt)
            self.tree.column(col, width=w, anchor='center')
        self.tree.pack(fill='both', expand=True)

        btn_col = ttk.Frame(mid_frame)
        btn_col.pack(side='left', fill='y', padx=6)
        self.btn_filter_today = ttk.Button(btn_col, text="Show Today's", command=self.show_todays_birthdays, state='disabled')
        self.btn_filter_today.pack(fill='x', pady=2)
        self.btn_start = ttk.Button(btn_col, text="Start Sending", command=self.start_sending, state='disabled')
        self.btn_start.pack(fill='x', pady=2)
        self.btn_stop = ttk.Button(btn_col, text="Stop", command=self.stop_sending, state='disabled')
        self.btn_stop.pack(fill='x', pady=2)
        ttk.Button(btn_col, text="Mark Selected as Sent", command=self.mark_selected_sent).pack(fill='x', pady=2)
        ttk.Button(btn_col, text="Retry Failed", command=self.retry_failed).pack(fill='x', pady=2)

    # -------------- File Handling ---------------
    def browse_file(self):
        path = filedialog.askopenfilename(filetypes=[("Data Files", "*.csv *.xlsx"), ("All", "*.*")])
        if path:
            self.file_path_var.set(path)

    def browse_user_data_dir(self):
        directory = filedialog.askdirectory(title="Select Chrome User Data Directory")
        if directory:
            self.chrome_user_data_dir.set(directory)
            self.load_profiles()

    def load_profiles(self):
        base = self.chrome_user_data_dir.get().strip()
        if not base or not os.path.isdir(base):
            self.log("Invalid user data dir.")
            return
        try:
            dirs = []
            for name in os.listdir(base):
                full = os.path.join(base, name)
                if os.path.isdir(full) and (name == 'Default' or name.startswith('Profile ')):
                    dirs.append(name)
            dirs.sort()
            if not dirs:
                dirs = ['Default']
            if self.profile_combo is not None:
                try:
                    self.profile_combo['values'] = dirs
                except Exception:
                    pass
            if self.chrome_profile_dir.get() not in dirs:
                self.chrome_profile_dir.set(dirs[0])
            self.log(f"Profiles loaded: {', '.join(dirs)}")
        except Exception as e:
            self.log(f"Profile load error: {e}")

    def load_data(self):
        path = self.file_path_var.get().strip()
        if not path:
            messagebox.showerror("Error", "Select a file first")
            return
        try:
            rows = []
            if path.lower().endswith('.csv'):
                with open(path, 'r', newline='', encoding='utf-8') as f:
                    reader = csv.DictReader(f)
                    for r in reader:
                        rows.append(r)
            elif path.lower().endswith('.xlsx'):
                if pd is None:
                    messagebox.showerror("Missing Dependency", "Install pandas to read Excel files: pip install pandas openpyxl")
                    return
                df = pd.read_excel(path)
                rows = df.to_dict(orient='records')
            else:
                messagebox.showerror("Error", "Unsupported file type")
                return

            # Normalize and validate
            normalized = []

            def find_key(d, *candidates):
                # case-insensitive lookup, strip BOM/whitespace
                keys = list(d.keys())
                for k in keys:
                    if not k:
                        continue
                    kn = k.strip().lower().replace('\ufeff', '')
                    for cand in candidates:
                        if kn == cand.lower():
                            return k
                return None

            phone_key = None
            bdate_key = None
            name_key = None
            # common header variants
            phone_key_candidates = ('phone', 'phone number', 'mobile', 'mobile number')
            bdate_key_candidates = ('birth date', 'birthdate', 'birth_date', 'birthday', 'dob', 'date of birth')
            name_key_candidates = ('name', 'full name', 'fullname')

            # date formats to try
            try_formats = [
                "%b %d", "%b %d %Y", "%B %d", "%B %d %Y",
                "%d %b", "%d %b %Y", "%Y-%m-%d",
                "%m/%d/%Y", "%m/%d", "%d/%m/%Y", "%d-%b-%Y", "%d-%B-%Y"
            ]

            for r in rows:
                # discover keys lazily per-row (handles mixed dict shapes from pandas)
                if name_key is None:
                    name_key = find_key(r, *name_key_candidates) or (next(iter(r.keys())) if r else None)
                if phone_key is None:
                    phone_key = find_key(r, *phone_key_candidates)
                if bdate_key is None:
                    bdate_key = find_key(r, *bdate_key_candidates)

                name = (r.get(name_key) or '').strip() if name_key else ''
                raw_phone = ''
                if phone_key and r.get(phone_key) is not None:
                    raw_phone = r.get(phone_key)
                else:
                    # fallback: try common simple keys
                    raw_phone = r.get('Phone') or r.get('phone') or ''

                # Robust phone extraction to handle Excel/pandas numeric values
                def extract_digits(val):
                    try:
                        # ints are safe
                        if isinstance(val, int):
                            return str(val)
                        # floats that are integral (12345.0) -> convert to int
                        if isinstance(val, float):
                            if val.is_integer():
                                return str(int(val))
                            # otherwise fall back to digit extraction
                            return ''.join(ch for ch in str(val) if ch.isdigit())
                        s = str(val).strip()
                        # try parsing scientific or float-like strings
                        if any(c in s for c in '.eE'):
                            try:
                                f = float(s)
                                if f.is_integer():
                                    return str(int(f))
                            except Exception:
                                pass
                        # handle trailing .0 in strings like '12345.0'
                        if '.' in s:
                            left, _dot, right = s.partition('.')
                            if right.strip('0') == '':
                                s = left
                        return ''.join(ch for ch in s if ch.isdigit())
                    except Exception:
                        return ''.join(ch for ch in str(val) if ch.isdigit())

                phone = extract_digits(raw_phone)

                bval = None
                if bdate_key and (r.get(bdate_key) is not None):
                    bval = r.get(bdate_key)
                else:
                    bval = r.get('Birth Date') or r.get('BirthDate') or r.get('Birthday') or r.get('birthday') or ''

                # If pandas/numpy datetime-like objects are present, handle them
                parsed = None
                try:
                    if isinstance(bval, datetime):
                        parsed = bval
                    else:
                        txt = str(bval).strip()
                        # try direct formats
                        for fmt in try_formats:
                            try:
                                parsed = datetime.strptime(txt, fmt)
                                break
                            except Exception:
                                continue
                        # forgiving fixes (remove ordinals, extra commas)
                        if parsed is None:
                            txt2 = txt.replace(',', '').lower()
                            for suf in ('st','nd','rd','th'):
                                txt2 = txt2.replace(suf, '')
                            txt2 = ' '.join(txt2.split())
                            for fmt in ("%b %d", "%B %d", "%d %b", "%d %B"):
                                try:
                                    parsed = datetime.strptime(txt2.title(), fmt)
                                    break
                                except Exception:
                                    continue
                except Exception:
                    parsed = None

                if not (name and phone and parsed):
                    # helpful debug log for skipped rows
                    # self.log(f"Skipping row: name={name!r}, phone={phone!r}, birthday={bval!r}")
                    continue

                month_day = parsed.strftime(DATE_FORMAT_INPUT)
                normalized.append({'Name': name, 'Phone': phone, 'Birth Date': month_day})
            self.data_rows = normalized
            self.log(f"Loaded {len(self.data_rows)} valid records.")
            self.btn_filter_today.config(state='normal')
            self.btn_start.config(state='normal')
            self.show_todays_birthdays()
        except Exception as e:
            messagebox.showerror("Load Error", str(e))
            self.log(f"Load error: {e}")

    # -------------- Birthday Filtering -------------
    def show_todays_birthdays(self):
        today_md = datetime.now().strftime(DATE_FORMAT_INPUT)
        self.tree.delete(*self.tree.get_children())
        for row in self.data_rows:
            if row['Birth Date'] == today_md:
                phone = row['Phone']
                status = self.status_map.get(phone, 'Pending' if phone not in self.sent_numbers else 'Already Sent')
                self.tree.insert('', 'end', values=(row['Name'], phone, row['Birth Date'], status))
        self.log("Displayed today's birthdays.")

    # -------------- Template Handling --------------
    def rotate_template(self, direction: int):
        self.template_index = (self.template_index + direction) % len(TEMPLATES)
        self.txt_template.delete('1.0', 'end')
        self.txt_template.insert('1.0', TEMPLATES[self.template_index])
        self.log(f"Template #{self.template_index+1} loaded.")

    def add_new_template(self):
        new_text = self.txt_template.get('1.0', 'end').strip()
        if new_text and new_text not in TEMPLATES:
            TEMPLATES.append(new_text)
            self.template_index = len(TEMPLATES)-1
            self.log("New template added.")
        else:
            self.log("Template unchanged or already exists.")

    def render_message(self, name: str, phone: str):
        tpl = self.txt_template.get('1.0', 'end').strip()
        return tpl.replace('$name', name).replace('$phone', phone)

    # -------------- Sending Logic -----------------
    def start_sending(self):
        if self.is_sending:
            return
        # Validate selected Chrome profile exists before starting
        user_dir = self.chrome_user_data_dir.get().strip()
        profile_dir = self.chrome_profile_dir.get().strip()
        if user_dir and profile_dir:
            candidate = os.path.join(user_dir, profile_dir)
            self.log(f"Profile check before send: user_dir={user_dir!r}, profile_dir={profile_dir!r}, candidate={candidate!r}, exists={os.path.isdir(candidate)}")
            if not os.path.isdir(candidate):
                messagebox.showerror("Profile not found", f"Selected profile folder was not found:\n{candidate}\n\nPlease create or choose an existing profile.")
                return
        # Collect selected (today's) birthdays
        items = self.tree.get_children()
        if not items:
            messagebox.showinfo("Info", "No birthdays today in data.")
            return
        self.is_sending = True
        self.btn_start.config(state='disabled')
        self.btn_stop.config(state='normal')
        threading.Thread(target=self._send_worker, daemon=True).start()

    def stop_sending(self):
        if self.is_sending:
            self.is_sending = False
            self.log("Stopping after current contact...")

    def _init_driver(self):
        if self.driver is not None:
            return
        try:
            from selenium import webdriver  # type: ignore
            from selenium.webdriver.chrome.service import Service  # type: ignore
            from webdriver_manager.chrome import ChromeDriverManager  # type: ignore
            from selenium.webdriver.chrome.options import Options  # type: ignore
            options = Options()
            # Basic stability flags
            options.add_argument('--disable-blink-features=AutomationControlled')
            options.add_experimental_option('excludeSwitches', ['enable-automation'])
            options.add_experimental_option('useAutomationExtension', False)
            options.add_argument('--no-sandbox')
            options.add_argument('--disable-dev-shm-usage')
            options.add_argument('--disable-gpu')
            if HEADLESS:
                options.add_argument('--headless=new')
            user_dir = self.chrome_user_data_dir.get().strip()
            profile_dir = self.chrome_profile_dir.get().strip()
            attempted = []

            def attempt(use_profile: bool, label: str):
                opts = options
                # Clean previous user-data args
                # (selenium reuses options object, ensure no duplicates)
                # We'll clone by creating new Options each time for clarity
                from selenium.webdriver.chrome.options import Options as Opt2  # type: ignore
                new_opts = Opt2()
                for arg in opts.arguments:
                    if not arg.startswith('--user-data-dir') and not arg.startswith('--profile-directory'):
                        new_opts.add_argument(arg)
                for k,v in opts.experimental_options.items():
                    new_opts.add_experimental_option(k, v)
                if use_profile and user_dir:
                    new_opts.add_argument(f'--user-data-dir={user_dir}')
                    if profile_dir:
                        new_opts.add_argument(f'--profile-directory={profile_dir}')
                else:
                    # fallback fresh profile
                    # If the user supplied a full profile path (e.g. ...\User Data\Default)
                    # prefer using that instead of creating a temp profile.
                    supplied = self.chrome_user_data_dir.get().strip()
                    supplied_profile_path = None
                    try:
                        # If user accidentally provided the full profile (ends with a profile folder)
                        if supplied and (supplied.endswith(os.path.join('', 'Default')) or supplied.endswith('Default')) and os.path.isdir(supplied):
                            supplied_profile_path = supplied
                        # Or if a user-data dir + profile exists, construct it
                        elif supplied and os.path.isdir(os.path.join(supplied, profile_dir)):
                            supplied_profile_path = os.path.join(supplied, profile_dir)
                    except Exception:
                        supplied_profile_path = None

                    if supplied_profile_path and os.path.isdir(supplied_profile_path):
                        # Use the parent User Data folder and profile directory name
                        self.temp_profile_dir = supplied_profile_path
                        parent = os.path.dirname(supplied_profile_path)
                        profname = os.path.basename(supplied_profile_path)
                        new_opts.add_argument(f'--user-data-dir={parent}')
                        new_opts.add_argument(f'--profile-directory={profname}')
                        # mark as not created by us so we don't attempt to delete it on exit
                        self._temp_created = False
                    else:
                        # create a real temporary profile
                        self.temp_profile_dir = tempfile.mkdtemp(prefix='wa_tmp_profile_')
                        new_opts.add_argument(f'--user-data-dir={self.temp_profile_dir}')
                        self._temp_created = True
                self.log(f"Attempting Chrome launch ({label})...")
                return webdriver.Chrome(service=Service(ChromeDriverManager().install()), options=new_opts)

            error_last = None
            # If the user explicitly selected a profile, require that profile folder exists
            profile_path_ok = False
            self.log(f"Profile selection: user_dir={user_dir!r}, profile_dir={profile_dir!r}")
            if user_dir and profile_dir:
                candidate = os.path.join(user_dir, profile_dir)
                self.log(f"Checking candidate path: {candidate}")
                if os.path.isdir(candidate):
                    profile_path_ok = True
                else:
                    # If user provided the full path directly (like ...\User Data\Default), accept it
                    if os.path.isdir(profile_dir):
                        # user supplied the absolute path in the profile field
                        user_dir = os.path.dirname(profile_dir)
                        profile_dir = os.path.basename(profile_dir)
                        profile_path_ok = True

            if profile_path_ok:
                try:
                    self.driver = attempt(True, 'with profile')
                    self.log(f"Using Chrome profile: {user_dir} | {profile_dir}")
                except Exception as e:
                    error_last = e
                    msg = str(e)
                    self.log(f"Launch failed (with profile): {msg}")
                    # Only try a fresh temp profile if DevToolsActivePort error occurred
                    if 'DevToolsActivePort' in msg:
                        self.log("Detected DevToolsActivePort issue; retrying with fresh profile...")
                        try:
                            self.driver = attempt(False, 'fresh profile')
                            self.log("Using fresh temporary profile (login once this session)")
                        except Exception as e2:
                            error_last = e2
                    else:
                        # do not silently pick another existing profile
                        pass
            else:
                # user-selected profile isn't found. Fail fast and inform user instead of silently picking another.
                self.log(f"Selected profile folder not found: {os.path.join(user_dir, profile_dir)}")
                messagebox.showerror("Profile not found", f"The selected profile was not found:\n{os.path.join(user_dir, profile_dir)}\n\nPlease create the profile in Chrome or choose an existing one.")
                self.stop_sending()
                return
            if self.driver is None:
                raise error_last or RuntimeError('Could not start Chrome')
            self.driver.get('https://web.whatsapp.com')
            self.log("WhatsApp Web loading... If QR shows, scan it. Waiting up to 60 seconds for login...")
            # Use smart_sleep so pause hotkey (Ctrl+S) is respected during the wait
            smart_sleep(60)
        except Exception as e:
            self.log(f"Driver init failed: {e}")
            self.log(traceback.format_exc().splitlines()[-1])
            messagebox.showerror("Selenium Error", str(e))
            self.stop_sending()

    def _send_worker(self):
        self._init_driver()
        if self.driver is None:
            self.is_sending = False
            self.btn_start.config(state='normal')
            self.btn_stop.config(state='disabled')
            return
        from selenium.webdriver.common.by import By  # type: ignore
        from selenium.webdriver.support.ui import WebDriverWait  # type: ignore
        from selenium.webdriver.support import expected_conditions as EC  # type: ignore
        from selenium.common.exceptions import TimeoutException, NoSuchElementException  # type: ignore

        # open a session report file
        try:
            report_file = open('step2_report.txt', 'a', encoding='utf-8')
        except Exception:
            report_file = None

        for item_id in self.tree.get_children():
            if not self.is_sending:
                break
            name, phone, bdate, status = self.tree.item(item_id, 'values')
            if status in ('Sent', 'Already Sent'):
                continue
            if phone in self.sent_numbers:
                self._update_tree_status(item_id, 'Already Sent')
                continue
            msg = self.render_message(name, phone)
            phone_e164 = phone
            if not phone.startswith(DEFAULT_COUNTRY_CODE):
                if len(phone) == 10:
                    phone_e164 = DEFAULT_COUNTRY_CODE + phone
            try:
                # Use the new send_text_message helper which already navigates & clicks
                success = False
                try:
                    if report_file:
                        success = send_text_message(self.driver, phone_e164, msg, report_file)
                    else:
                        # Create a temporary in-memory file-like wrapper
                        class Dummy:
                            def write(self, *_a, **_k):
                                return
                        success = send_text_message(self.driver, phone_e164, msg, Dummy())
                except Exception as e:
                    success = False

                if success:
                    self.sent_numbers.add(phone)
                    self._update_tree_status(item_id, 'Sent')
                    self.log(f"Sent to {name}")
                else:
                    self._update_tree_status(item_id, 'Failed')
                    self.log(f"Failed {name}")
                time.sleep(2)
            except Exception as e:
                self._update_tree_status(item_id, 'Failed')
                self.log(f"Failed {name}: {e}")
        try:
            if report_file:
                report_file.close()
        except Exception:
            pass
        self.is_sending = False
        self.btn_start.config(state='normal')
        self.btn_stop.config(state='disabled')
        self.log("Done sending.")

    # -------------- Status Helpers --------------
    def _update_tree_status(self, item_id, status: str):
        vals = list(self.tree.item(item_id, 'values'))
        vals[3] = status
        self.tree.item(item_id, values=vals)
        phone = vals[1]
        self.status_map[phone] = status

    def mark_selected_sent(self):
        for sel in self.tree.selection():
            self._update_tree_status(sel, 'Sent')
            phone = self.tree.item(sel, 'values')[1]
            self.sent_numbers.add(phone)
        self.log("Selected marked as Sent.")

    def retry_failed(self):
        for item_id in self.tree.get_children():
            vals = self.tree.item(item_id, 'values')
            if vals[3] == 'Failed':
                self._update_tree_status(item_id, 'Pending')
        self.log("Failed entries reset to Pending.")

    # -------------- Logging --------------
    def log(self, msg: str):
        timestamp = datetime.now().strftime('%H:%M:%S')
        text = f"[{timestamp}] {msg}"
        try:
            if self.log_list is not None:
                self.log_list.insert('end', text)
                self.log_list.yview_moveto(1)
            else:
                print(text)
        except Exception:
            # fallback to stdout if GUI logging fails
            print(text)

    # -------------- Cleanup --------------
    def on_close(self):
        if self.is_sending:
            if not messagebox.askyesno("Confirm", "Sending in progress. Quit anyway?"):
                return
        try:
            if self.driver:
                self.driver.quit()
        except Exception:
            pass
        if self.temp_profile_dir and os.path.isdir(self.temp_profile_dir):
            try:
                shutil.rmtree(self.temp_profile_dir, ignore_errors=True)
            except Exception:
                pass
        self.root.destroy()


def main():
    root = tk.Tk()
    app = BirthdayMessengerApp(root)
    root.mainloop()


if __name__ == '__main__':
    main()
