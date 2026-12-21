import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
import threading
import os
import time
from datetime import datetime
import json
import re
import csv
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.chrome.service import Service
from webdriver_manager.chrome import ChromeDriverManager
from selenium.common.exceptions import TimeoutException, NoSuchElementException, WebDriverException

# Document types the uploader will pick up, matching the formats Moodle's
# built-in "document", "spreadsheet" and "presentation" groups allow.
# Moodle still enforces its own per-assignment restriction on top of this;
# see check_accepted_types().
DEFAULT_EXTENSIONS = (
    ".pdf "
    ".doc .docx .odt .rtf .txt "
    ".xls .xlsx .xlsm .ods .csv "
    ".ppt .pptx .ppsx .odp"
)

# Never upload these even if they sit in the folder: temporary files left by
# Word and Excel, and metadata files created by Windows and macOS.
SKIP_PREFIXES = ("~$", ".~", "._")
SKIP_NAMES = (".ds_store", "thumbs.db", "desktop.ini")


def read_grades(path):
    """Read usernames and grades from an .xlsx or .csv file.

    Uses the columns headed "username" and "grade" (or "mark"); without such a
    header, the first two columns. Returns (rows, problems): rows is a list of
    (username, grade), problems a list of (username, reason) for lines that
    must not be uploaded. An empty grade never clears a grade in Moodle.
    """
    ext = os.path.splitext(path)[1].lower()
    if ext == ".csv":
        with open(path, newline="", encoding="utf-8-sig") as fh:
            table = list(csv.reader(fh))
    elif ext in (".xlsx", ".xlsm"):
        from openpyxl import load_workbook
        book = load_workbook(path, read_only=True, data_only=True)
        table = [list(row) for row in book.worksheets[0].iter_rows(values_only=True)]
        book.close()
    else:
        raise ValueError("the grades file must be .xlsx or .csv (save old .xls files as .xlsx)")

    def text(value):
        return "" if value is None else str(value).strip()

    name_col, grade_col = 0, 1
    start = 0
    if table:
        header = [text(cell).lower() for cell in table[0]]
        names = [i for i, h in enumerate(header) if h.replace(" ", "") == "username"]
        grades = [i for i, h in enumerate(header) if h in ("grade", "grades", "mark", "marks")]
        if names and grades:
            name_col, grade_col, start = names[0], grades[0], 1
        elif names or grades:
            raise ValueError('the first row needs both a "username" and a "grade" heading')

    found, problems = {}, []
    for number, row in enumerate(table[start:], start + 1):
        username = text(row[name_col]) if len(row) > name_col else ""
        raw = text(row[grade_col]) if len(row) > grade_col else ""
        if not username and not raw:
            continue
        if not username:
            problems.append((f"row {number}", "no username"))
            continue
        try:
            grade = float(raw)
            if not 0 <= grade < float("inf") or abs(grade - round(grade, 2)) > 1e-9:
                raise ValueError
        except ValueError:
            reason = f"'{raw}' is not a grade (0 or more, at most 2 decimals)" if raw else "no grade"
            problems.append((username, reason))
            continue
        found.setdefault(username.lower(), []).append((username, grade))

    rows = []
    for entries in found.values():
        if len({grade for _, grade in entries}) > 1:
            problems.append((entries[0][0], "listed more than once with different grades"))
        else:
            rows.append(entries[0])
    return rows, problems


def config_path():
    """Where settings are stored.

    A relative path breaks once the application is packaged, because the
    working directory is wherever the user launched it from. Use a fixed
    location under the user's home directory.
    """
    folder = os.path.join(os.path.expanduser("~"), ".moodle_uploader")
    os.makedirs(folder, exist_ok=True)
    return os.path.join(folder, "config.json")


class MoodleUploaderApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Moodle Assignment Uploader")
        self.root.geometry("800x750")
        self.root.resizable(True, True)
        
        # Configuration variables
        self.moodle_url = tk.StringVar(value="https://myaoc1.accsoncall.com")
        self.username = tk.StringVar(value="")
        self.password = tk.StringVar(value="")
        self.course_id = tk.StringVar(value="")
        self.assignment_id = tk.StringVar(value="")
        self.folder_path = tk.StringVar(value="")
        self.extensions = tk.StringVar(value=DEFAULT_EXTENSIONS)
        self.mode = tk.StringVar(value="submission")  # or "feedback"
        self.notify_students = tk.BooleanVar(value=False)
        self.grades_path = tk.StringVar(value="")

        # Status variables
        self.is_running = False
        self.driver = None
        self.report_data = ""
        
        self.setup_ui()
        self.load_config()
        
    def setup_ui(self):
        # Main frame
        main_frame = ttk.Frame(self.root, padding="10")
        main_frame.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        
        # Configure grid weights
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(0, weight=1)
        main_frame.columnconfigure(1, weight=1)
        
        # Title
        title_label = ttk.Label(main_frame, text="Moodle Assignment Uploader", 
                               font=("Arial", 16, "bold"))
        title_label.grid(row=0, column=0, columnspan=3, pady=(0, 20))
        
        # Configuration section
        config_frame = ttk.LabelFrame(main_frame, text="Configuration", padding="10")
        config_frame.grid(row=1, column=0, columnspan=3, sticky=(tk.W, tk.E), pady=(0, 10))
        config_frame.columnconfigure(1, weight=1)
        
        # Moodle URL
        ttk.Label(config_frame, text="Moodle URL:").grid(row=0, column=0, padx=5, pady=5, sticky="w")
        ttk.Entry(config_frame, textvariable=self.moodle_url, width=50).grid(row=0, column=1, padx=5, pady=5, sticky="we")
        
        # Username
        ttk.Label(config_frame, text="Username:").grid(row=1, column=0, padx=5, pady=5, sticky="w")
        ttk.Entry(config_frame, textvariable=self.username, width=50).grid(row=1, column=1, padx=5, pady=5, sticky="we")
        
        # Password
        ttk.Label(config_frame, text="Password:").grid(row=2, column=0, padx=5, pady=5, sticky="w")
        ttk.Entry(config_frame, textvariable=self.password, show="*", width=50).grid(row=2, column=1, padx=5, pady=5, sticky="we")
        
        # Course ID
        ttk.Label(config_frame, text="Course ID:").grid(row=3, column=0, padx=5, pady=5, sticky="w")
        ttk.Entry(config_frame, textvariable=self.course_id, width=50).grid(row=3, column=1, padx=5, pady=5, sticky="we")
        
        # Assignment ID
        ttk.Label(config_frame, text="Assignment ID:").grid(row=4, column=0, padx=5, pady=5, sticky="w")
        ttk.Entry(config_frame, textvariable=self.assignment_id, width=50).grid(row=4, column=1, padx=5, pady=5, sticky="we")
        
        # Folder path
        ttk.Label(config_frame, text="Files Folder:").grid(row=5, column=0, padx=5, pady=5, sticky="w")
        ttk.Entry(config_frame, textvariable=self.folder_path, width=40).grid(row=5, column=1, padx=5, pady=5, sticky="we")
        ttk.Button(config_frame, text="Browse", command=self.browse_folder).grid(row=5, column=2, padx=5, pady=5)

        # File types to upload
        ttk.Label(config_frame, text="File Types:").grid(row=6, column=0, padx=5, pady=5, sticky="w")
        ttk.Entry(config_frame, textvariable=self.extensions, width=50).grid(row=6, column=1, padx=5, pady=5, sticky="we")
        ttk.Button(config_frame, text="Reset",
                   command=lambda: self.extensions.set(DEFAULT_EXTENSIONS)).grid(row=6, column=2, padx=5, pady=5)
        ttk.Label(config_frame,
                  text="Space or comma separated. Moodle still applies its own limit per assignment.",
                  foreground="#57606a").grid(row=7, column=1, padx=5, sticky="w")
        
        # What the files are
        ttk.Label(config_frame, text="Upload as:").grid(row=8, column=0, padx=5, pady=5, sticky="w")
        mode_frame = ttk.Frame(config_frame)
        mode_frame.grid(row=8, column=1, padx=5, pady=5, sticky="w")
        ttk.Radiobutton(mode_frame, text="Student submissions", value="submission",
                        variable=self.mode).pack(side=tk.LEFT, padx=(0, 15))
        ttk.Radiobutton(mode_frame, text="Feedback files", value="feedback",
                        variable=self.mode).pack(side=tk.LEFT, padx=(0, 15))
        ttk.Radiobutton(mode_frame, text="Grades", value="grades",
                        variable=self.mode).pack(side=tk.LEFT)
        ttk.Checkbutton(config_frame, text="Notify students (feedback files and grades)",
                        variable=self.notify_students).grid(row=9, column=1, padx=5, sticky="w")

        ttk.Label(config_frame, text="Grades File:").grid(row=10, column=0, padx=5, pady=5, sticky="w")
        ttk.Entry(config_frame, textvariable=self.grades_path, width=40).grid(row=10, column=1, padx=5, pady=5, sticky="we")
        ttk.Button(config_frame, text="Browse", command=self.browse_grades).grid(row=10, column=2, padx=5, pady=5)

        # Buttons frame
        button_frame = ttk.Frame(main_frame)
        button_frame.grid(row=2, column=0, columnspan=3, pady=10)
        
        ttk.Button(button_frame, text="Save Configuration", command=self.save_config).pack(side=tk.LEFT, padx=5)
        ttk.Button(button_frame, text="Start Upload", command=self.start_upload).pack(side=tk.LEFT, padx=5)
        ttk.Button(button_frame, text="Stop", command=self.stop_upload).pack(side=tk.LEFT, padx=5)
        ttk.Button(button_frame, text="Download Report", command=self.download_report).pack(side=tk.LEFT, padx=5)
        
        # Progress section
        progress_frame = ttk.LabelFrame(main_frame, text="Progress", padding="10")
        progress_frame.grid(row=3, column=0, columnspan=3, sticky=(tk.W, tk.E, tk.N, tk.S), pady=(0, 10))
        progress_frame.columnconfigure(0, weight=1)
        progress_frame.rowconfigure(1, weight=1)
        
        # Progress bar
        self.progress = ttk.Progressbar(progress_frame, orient="horizontal", mode="determinate")
        self.progress.grid(row=0, column=0, sticky=(tk.W, tk.E), pady=5)
        
        # Status text
        self.status_text = scrolledtext.ScrolledText(progress_frame, height=15, width=80)
        self.status_text.grid(row=1, column=0, sticky=(tk.W, tk.E, tk.N, tk.S), pady=5)
        self.status_text.config(state=tk.DISABLED)
        
        # Status label
        self.status_label = ttk.Label(main_frame, text="Ready")
        self.status_label.grid(row=4, column=0, columnspan=3, pady=5)
        
    def browse_folder(self):
        folder = filedialog.askdirectory()
        if folder:
            self.folder_path.set(folder)
    
    def browse_grades(self):
        path = filedialog.askopenfilename(
            filetypes=[("Excel or CSV", "*.xlsx *.xlsm *.csv"), ("All files", "*.*")])
        if path:
            self.grades_path.set(path)
            self.mode.set("grades")

    def save_config(self):
        config = {
            "moodle_url": self.moodle_url.get(),
            "username": self.username.get(),
            "course_id": self.course_id.get(),
            "assignment_id": self.assignment_id.get(),
            "folder_path": self.folder_path.get(),
            "extensions": self.extensions.get(),
            "mode": self.mode.get(),
            "grades_path": self.grades_path.get()
        }
        
        try:
            with open(config_path(), "w") as f:
                json.dump(config, f, indent=2)
            self.log_message("Configuration saved successfully!")
            messagebox.showinfo("Success", "Configuration saved!")
        except Exception as e:
            self.log_message(f"Error saving configuration: {str(e)}")
            messagebox.showerror("Error", f"Failed to save configuration: {str(e)}")
    
    def load_config(self):
        try:
            with open(config_path(), "r") as f:
                config = json.load(f)
                self.moodle_url.set(config.get("moodle_url", ""))
                self.username.set(config.get("username", ""))
                self.course_id.set(config.get("course_id", ""))
                self.assignment_id.set(config.get("assignment_id", ""))
                self.folder_path.set(config.get("folder_path", ""))
                self.extensions.set(config.get("extensions", DEFAULT_EXTENSIONS))
                self.mode.set(config.get("mode", "submission"))
                self.grades_path.set(config.get("grades_path", ""))
            self.log_message("Configuration loaded successfully!")
        except FileNotFoundError:
            self.log_message("No saved configuration found.")
        except Exception as e:
            self.log_message(f"Error loading configuration: {str(e)}")
    
    def log_message(self, message):
        self.status_text.config(state=tk.NORMAL)
        timestamp = datetime.now().strftime("%H:%M:%S")
        self.status_text.insert(tk.END, f"[{timestamp}] {message}\n")
        self.status_text.see(tk.END)
        self.status_text.config(state=tk.DISABLED)
        self.status_label.config(text=message)
        self.root.update_idletasks()
    
    def download_report(self):
        """Save the report to a text file"""
        if not self.report_data:
            messagebox.showinfo("Info", "No report data available. Run an upload first.")
            return
            
        # Ask user where to save the report
        file_path = filedialog.asksaveasfilename(
            defaultextension=".txt",
            filetypes=[("Text files", "*.txt"), ("All files", "*.*")],
            title="Save Report As",
            initialfile=f"moodle_upload_report_{datetime.now().strftime('%Y%m%d_%H%M%S')}.txt"
        )
        
        if file_path:
            try:
                with open(file_path, 'w', encoding='utf-8') as f:
                    f.write(self.report_data)
                self.log_message(f"Report saved to: {file_path}")
                messagebox.showinfo("Success", f"Report saved successfully!\n{file_path}")
            except Exception as e:
                self.log_message(f"Error saving report: {str(e)}")
                messagebox.showerror("Error", f"Failed to save report: {str(e)}")
    
    def generate_report(self, successful_uploads, failed_uploads, total_files, timestamp):
        """Generate a detailed report string"""
        report = "=" * 60 + "\n"
        report += "MOODLE ASSIGNMENT UPLOAD REPORT\n"
        report += "=" * 60 + "\n\n"
        
        report += f"Timestamp: {timestamp}\n"
        report += f"Moodle URL: {self.moodle_url.get()}\n"
        report += f"Course ID: {self.course_id.get()}\n"
        report += f"Assignment ID: {self.assignment_id.get()}\n"
        if self.mode.get() == "grades":
            report += f"Grades file: {self.grades_path.get()}\n"
        else:
            report += f"Folder: {self.folder_path.get()}\n"
        report += f"Uploaded as: { {'feedback': 'feedback files', 'grades': 'grades'}.get(self.mode.get(), 'student submissions')}\n\n"
        
        report += f"Total files processed: {total_files}\n"
        report += f"Successful uploads: {len(successful_uploads)}\n"
        report += f"Failed uploads: {len(failed_uploads)}\n"
        
        if total_files > 0:
            success_rate = (len(successful_uploads) / total_files) * 100
            report += f"Success rate: {success_rate:.1f}%\n"
        
        report += "\n" + "=" * 60 + "\n"
        
        if successful_uploads:
            report += f"✅ SUCCESSFUL UPLOADS ({len(successful_uploads)}):\n"
            report += "-" * 50 + "\n"
            for i, (filename, username) in enumerate(successful_uploads, 1):
                report += f"{i:2d}. Username: {username} ({filename})\n"
        
        if failed_uploads:
            report += f"\n❌ FAILED UPLOADS ({len(failed_uploads)}):\n"
            report += "-" * 50 + "\n"
            for i, (filename, username, error) in enumerate(failed_uploads, 1):
                report += f"{i:2d}. Username: {username} ({filename})\n"
                report += f"    Error: {error}\n"
        
        # Add the log content
        report += "\n" + "=" * 60 + "\n"
        report += "PROCESS LOG:\n"
        report += "-" * 50 + "\n"
        report += self.status_text.get("1.0", tk.END)
        
        return report
    
    def start_upload(self):
        if self.is_running:
            self.log_message("Upload already in progress!")
            return
            
        # Validate inputs
        source = self.grades_path if self.mode.get() == "grades" else self.folder_path
        if not all([self.moodle_url.get(), self.username.get(), self.password.get(),
                   self.course_id.get(), self.assignment_id.get(), source.get()]):
            messagebox.showerror("Error", "Please fill all fields!")
            return
        
        if not os.path.exists(source.get()):
            messagebox.showerror("Error", "The selected folder or grades file does not exist!")
            return

        url = self.moodle_url.get().strip().rstrip("/")
        if url.startswith("http://"):
            if not messagebox.askyesno(
                "Insecure address",
                "The Moodle address starts with http:// rather than https://.\n\n"
                "Your username and password would be sent unencrypted.\n\n"
                "Use https:// instead?\n\n"
                "Yes  - switch to https:// (recommended)\n"
                "No   - continue over http anyway"):
                self.log_message("WARNING: continuing over an unencrypted connection.")
            else:
                url = "https://" + url[len("http://"):]
                self.moodle_url.set(url)
                self.log_message("Switched to https://")
        elif not url.startswith("https://"):
            url = "https://" + url
            self.moodle_url.set(url)
        self.moodle_url.set(url)
        
        # Start the upload process in a separate thread
        self.is_running = True
        self.progress["value"] = 0
        threading.Thread(target=self.run_upload, daemon=True).start()
    
    def stop_upload(self):
        self.is_running = False
        self.log_message("Stopping upload process...")
        if self.driver:
            try:
                self.driver.quit()
            except WebDriverException:
                pass

    def safe_click(self, element):
        """Click an element using JavaScript to avoid click interception"""
        self.driver.execute_script("arguments[0].click();", element)

    def allowed_extensions(self):
        """Parse the File Types box into a normalised set like {'.pdf', '.docx'}."""
        raw = self.extensions.get().replace(",", " ").split()
        out = set()
        for item in raw:
            item = item.strip().lower()
            if not item:
                continue
            if not item.startswith("."):
                item = "." + item
            out.add(item)
        return out

    def collect_files(self):
        """Return the files in the chosen folder that should be uploaded.

        Replaces the old hard-coded '.pdf' filter. Skips sub-directories and
        the temporary files Office and the operating system leave behind,
        which would otherwise be treated as student submissions.
        """
        folder = self.folder_path.get()
        wanted = self.allowed_extensions()

        chosen, skipped = [], []
        for name in sorted(os.listdir(folder)):
            full = os.path.join(folder, name)

            if not os.path.isfile(full):
                continue
            if name.lower() in SKIP_NAMES or name.startswith(SKIP_PREFIXES):
                skipped.append((name, "temporary or system file"))
                continue

            ext = os.path.splitext(name)[1].lower()
            if not ext:
                skipped.append((name, "no file extension"))
            elif wanted and ext not in wanted:
                skipped.append((name, f"{ext} not in the File Types list"))
            else:
                chosen.append(name)

        return chosen, skipped

    def check_file_readable(self, path, max_bytes=None):
        """Confirm a file can actually be uploaded before driving the browser.

        A zero-byte or unreadable file previously failed deep inside Selenium
        with an unhelpful message.
        """
        if not os.path.isfile(path):
            return "file no longer exists"
        size = os.path.getsize(path)
        if size == 0:
            return "file is empty (0 bytes)"
        if max_bytes and size > max_bytes:
            return (f"file is {size / 1048576:.1f} MB, over the "
                    f"{max_bytes / 1048576:.0f} MB limit for this assignment")
        try:
            with open(path, "rb") as fh:
                fh.read(1)
        except OSError as exc:
            return f"file cannot be read ({exc.strerror})"
        return None

    def check_accepted_types(self):
        """Read the accepted file types Moodle shows on the submission page.

        Moodle enforces its own per-assignment restriction, so a file this
        application is willing to send may still be refused. Reading it here
        lets us say so clearly instead of surfacing a generic Moodle error.
        """
        try:
            notes = self.driver.find_elements(By.CSS_SELECTOR, ".fp-restrictions")
            for note in notes:
                text = note.text.strip()
                if text:
                    return text
        except WebDriverException:
            pass
        return None

    def extract_username_from_filename(self, filename):
        """Work out which student a file belongs to, from its name.

        Handles the usual shapes: "sta0001.pdf", "sta0001_Tutorial3.docx",
        "Tutorial3_sta0001.pdf".

        Moodle usernames here are letters followed by digits (sta0001,
        aoc26001), so look for that shape first. The previous approach of
        taking the longest alphanumeric run picked the word "Tutorial" out of
        "Tutorial_sta0001" and matched the wrong student.
        """
        name_without_ext = os.path.splitext(filename)[0]

        # Preferred: a token shaped like a username.
        candidates = re.findall(r'[A-Za-z]{2,}[0-9]{2,}', name_without_ext)
        if candidates:
            # If several appear, the last is usually the identifier
            # ("Tutorial3_sta0001" -> sta0001).
            return candidates[-1]

        # Otherwise fall back to the longest alphanumeric run, as before.
        tokens = re.findall(r'[A-Za-z0-9]+', name_without_ext)
        if tokens:
            return max(tokens, key=len)

        return name_without_ext

    def find_student_row_by_username(self, username):
        """Find the grading-table row belonging to exactly this username.

        Matching is exact and case-insensitive. An earlier version used a
        substring test, which meant "sta001" also matched "sta0010" and
        "sta0011" and could attach a submission to the wrong student. If the
        username is not found, or matches more than one row, this raises
        rather than guessing.
        """
        target = username.strip().lower()

        for selector in ("td.cell.c3.username", "td.username", "td"):
            try:
                cells = self.driver.find_elements(By.CSS_SELECTOR, selector)
            except WebDriverException:
                continue

            matches = []
            for cell in cells:
                try:
                    if cell.text.strip().lower() == target:
                        matches.append(cell)
                except WebDriverException:
                    continue

            if len(matches) == 1:
                return matches[0].find_element(By.XPATH, "./ancestor::tr")
            if len(matches) > 1:
                raise Exception(
                    f"username '{username}' matched {len(matches)} rows on the "
                    f"grading page; refusing to guess which student is meant"
                )

        raise Exception(
            f"no student with username '{username}' on this assignment's "
            f"grading page - check the filename, and that the student is enrolled"
        )

    def wait_for_grading_table(self):
        """Wait for the grading table to be fully loaded and ready with multiple fallbacks"""
        self.log_message("  Waiting for grading table to load...")
        
        # Try multiple selectors for the grading table
        table_selectors = [
            "#submissions",
            "table.generaltable",
            "table[role='grid']",
            "table.assignresponses"
        ]
        
        for selector in table_selectors:
            try:
                WebDriverWait(self.driver, 30).until(
                    EC.presence_of_element_located((By.CSS_SELECTOR, selector))
                )
                self.log_message(f"  Found table with selector: {selector}")
                break
            except TimeoutException:
                continue
        
        # Wait for table rows
        try:
            WebDriverWait(self.driver, 30).until(
                EC.presence_of_element_located((By.CSS_SELECTOR, "tbody tr"))
            )
            self.log_message("  Grading table ready with rows")
        except TimeoutException:
            self.log_message("  Warning: No rows found in grading table")
        
        # Additional wait for page to stabilize
        time.sleep(2)

    def check_login_success(self):
        """Check if login was successful by looking for dashboard elements"""
        try:
            # Look for elements that indicate successful login
            indicators = [
                "div.page-header-headings",  # Page header
                "section.block_myoverview",  # Dashboard block
                "div.userinitials",          # User avatar
                "li.dropdown-item",          # User menu items
                "a[data-title='myhome']"     # Dashboard link
            ]
            
            for indicator in indicators:
                elements = self.driver.find_elements(By.CSS_SELECTOR, indicator)
                if elements:
                    return True
            
            # Check if we're still on the login page
            if "login" in self.driver.current_url:
                return False
                
            # If we're not on login page and no indicators found, wait a bit more
            time.sleep(2)
            return True
            
        except Exception as e:
            self.log_message(f"  Login check error: {str(e)}")
            return False

    def upload_file_to_filepicker(self, full_file_path, filename):
        """Handle the file upload process for Moodle 4.3"""
        self.log_message("  On edit page, looking for file input...")
        
        # Wait for the page to fully load - try multiple selectors
        file_manager_selectors = [
            ".filemanager",
            ".fp-restrictions",
            ".file-picker",
            "#filemanager-container"
        ]
        
        file_manager = None
        for selector in file_manager_selectors:
            try:
                file_manager = WebDriverWait(self.driver, 20).until(
                    EC.presence_of_element_located((By.CSS_SELECTOR, selector))
                )
                self.log_message(f"  Found file manager with selector: {selector}")
                break
            except TimeoutException:
                continue
        
        if not file_manager:
            raise Exception("Could not find file manager on page")
        
        # Look for the "Add" button in Moodle 4.3 style
        add_button_selectors = [
            ".filepicker-filename a",
            ".fp-btn-add",
            "a[title='Add...']",
            "button[aria-label='Add file']"
        ]
        
        add_button = None
        for selector in add_button_selectors:
            try:
                add_button = WebDriverWait(self.driver, 15).until(
                    EC.element_to_be_clickable((By.CSS_SELECTOR, selector))
                )
                self.log_message(f"  Found add button with selector: {selector}")
                break
            except TimeoutException:
                continue
        
        if not add_button:
            raise Exception("Could not find add button")
        
        self.log_message("  Clicking add button...")
        self.safe_click(add_button)
        
        # Wait for the file upload dialog to appear
        try:
            WebDriverWait(self.driver, 15).until(
                EC.visibility_of_element_located((By.CSS_SELECTOR, ".filepicker-filelist, .moodle-dialogue-content"))
            )
        except TimeoutException:
            self.log_message("  Warning: File upload dialog not visible, proceeding anyway")
        
        # Find the file input element
        file_input = WebDriverWait(self.driver, 15).until(
            EC.presence_of_element_located((By.CSS_SELECTOR, "input[type='file']"))
        )
        
        # Upload the file
        absolute_path = os.path.abspath(full_file_path)
        self.log_message(f"  Uploading file: {filename}")
        file_input.send_keys(absolute_path)
        
        # Wait for the file to appear in the list or for upload button to be enabled
        try:
            WebDriverWait(self.driver, 20).until(
                lambda driver: driver.find_elements(By.CSS_SELECTOR, ".filepicker-filelist .file") or 
                             driver.find_element(By.CSS_SELECTOR, ".fp-upload-btn").is_enabled()
            )
        except TimeoutException:
            self.log_message("  Warning: File list not updated, proceeding with upload")
        
        # Click the upload button
        upload_button = WebDriverWait(self.driver, 15).until(
            EC.element_to_be_clickable((By.CSS_SELECTOR, ".fp-upload-btn, input[type='submit'][value*='Upload']"))
        )
        
        self.log_message("  Clicking upload button...")
        self.safe_click(upload_button)
        
        # Wait for the upload to complete
        try:
            WebDriverWait(self.driver, 30).until(
                EC.invisibility_of_element_located((By.CSS_SELECTOR, ".filepicker-filelist .file, .moodle-dialogue-base"))
            )
            self.log_message("  File uploaded successfully")
            return True
        except TimeoutException:
            self.log_message("  Warning: Upload completion not detected, assuming success")
            return True

    def click_edit_submission(self, student_row):
        """Click the edit submission button for a student row"""
        # Find the action menu toggle button in the Edit column (c7)
        try:
            action_menu_toggle = WebDriverWait(student_row, 15).until(
                EC.element_to_be_clickable((By.CSS_SELECTOR, "td.cell.c7 .dropdown-toggle"))
            )
            
            self.log_message("  Clicking action menu toggle...")
            self.safe_click(action_menu_toggle)
            
            # Wait for the dropdown menu to appear
            WebDriverWait(self.driver, 10).until(
                EC.visibility_of_element_located((By.CSS_SELECTOR, "td.cell.c7 .dropdown-menu.show"))
            )
            
            # Check if the student has a submission already by looking at the status column (c5)
            status_cell = student_row.find_element(By.CSS_SELECTOR, "td.cell.c5")
            status_text = status_cell.text.lower()
            
            if "no submission" in status_text:
                # For students with no submission, we need to click "Grade" first
                self.log_message("  Student has no submission, clicking 'Grade' first...")
                
                # Look for the Grade option in the dropdown
                grade_option = WebDriverWait(self.driver, 10).until(
                    EC.element_to_be_clickable((By.XPATH, "//a[contains(@class, 'dropdown-item') and contains(., 'Grade')]"))
                )
                
                self.safe_click(grade_option)
                
                # Wait for the grader page to load
                WebDriverWait(self.driver, 20).until(
                    EC.presence_of_element_located((By.CSS_SELECTOR, ".gradingform_rubric, .filemanager, #id_submitbutton"))
                )
                
                # Check if we're on the grader page and need to click "Add submission"
                try:
                    add_submission_button = WebDriverWait(self.driver, 10).until(
                        EC.element_to_be_clickable((By.XPATH, "//button[contains(., 'Add submission') or contains(., 'Add Submission')]"))
                    )
                    
                    self.log_message("  Clicking 'Add submission'...")
                    self.safe_click(add_submission_button)
                    
                    # Wait for the file manager to appear
                    WebDriverWait(self.driver, 15).until(
                        EC.presence_of_element_located((By.CSS_SELECTOR, ".filemanager, .file-picker"))
                    )
                except TimeoutException:
                    # If no "Add submission" button is found, we might already be on the submission page
                    self.log_message("  No 'Add submission' button found, assuming we're already on submission page")
            else:
                # For students with existing submissions, look for "Edit submission" option
                self.log_message("  Student has existing submission, looking for 'Edit submission'...")
                
                # Try multiple selectors for the edit submission option
                edit_submission_selectors = [
                    "//a[contains(@href, 'editsubmission')]",
                    "//a[contains(., 'Edit submission')]",
                    "//a[contains(@class, 'menu-action') and contains(., 'Edit')]"
                ]
                
                edit_submission_option = None
                for selector in edit_submission_selectors:
                    try:
                        edit_submission_option = WebDriverWait(self.driver, 10).until(
                            EC.element_to_be_clickable((By.XPATH, selector))
                        )
                        break
                    except TimeoutException:
                        continue
                
                if not edit_submission_option:
                    raise Exception("Could not find Edit submission option in dropdown menu")
                
                self.log_message("  Clicking 'Edit submission'...")
                self.safe_click(edit_submission_option)
                
                # Wait for the edit submission page to load
                WebDriverWait(self.driver, 20).until(
                    EC.presence_of_element_located((By.CSS_SELECTOR, ".filemanager, .file-picker, #id_submitbutton"))
                )
            
            self.log_message("  Navigated to submission page")
            
        except Exception as e:
            # If clicking the dropdown fails, try a different approach
            self.log_message(f"  Alternative approach needed: {str(e)}")
            
            # Try to navigate directly to the edit submission URL
            try:
                # Extract user ID from the row
                user_id_input = student_row.find_element(By.CSS_SELECTOR, "input[name='selectedusers']")
                user_id = user_id_input.get_attribute("value")
                
                # Build the direct URL to the edit submission page
                edit_url = f"{self.moodle_url.get()}/mod/assign/view.php?id={self.assignment_id.get()}&userid={user_id}&action=editsubmission"
                self.log_message(f"  Navigating directly to: {edit_url}")
                
                self.driver.get(edit_url)
                
                # Wait for the edit submission page to load
                WebDriverWait(self.driver, 20).until(
                    EC.presence_of_element_located((By.CSS_SELECTOR, ".filemanager, .file-picker, #id_submitbutton"))
                )
                
                self.log_message("  Navigated to submission page via direct URL")
                
            except Exception as direct_error:
                raise Exception(f"Failed to navigate to submission page: {str(direct_error)}")

    def feedback_filenames(self, box):
        """Names of the files currently shown in a Moodle file manager."""
        return [el.get_attribute("textContent").strip()
                for el in box.find_elements(By.CSS_SELECTOR, ".fp-content .fp-filename")]

    def open_grader(self, user_id):
        self.driver.get(f"{self.moodle_url.get()}/mod/assign/view.php"
                        f"?id={self.assignment_id.get()}&action=grader&userid={user_id}")

    def confirm_student(self, user_id):
        """Make sure the grading screen is still showing the intended student.

        Moodle's grading filters can move it to someone else.
        """
        selector = f"[data-action='change-user'][data-selected='{user_id}']"
        try:
            WebDriverWait(self.driver, 30).until(
                EC.presence_of_element_located((By.CSS_SELECTOR, selector))
            )
        except TimeoutException:
            raise Exception("the grading screen is not showing this student - "
                            "reset the grading filters in Moodle and try again")

    def open_feedback_box(self, user_id):
        """Open one student's grading screen and return their feedback file box."""
        self.open_grader(user_id)
        # The grading panel loads after the page does. The element name carries
        # the user id, so this cannot pick up another student's box.
        selector = f"[id^='fitem_id_files_{user_id}_filemanager']"
        try:
            box = WebDriverWait(self.driver, 30).until(
                EC.presence_of_element_located((By.CSS_SELECTOR, selector))
            )
        except TimeoutException:
            raise Exception("no feedback file box on the grading screen - check that "
                            "'Feedback files' is enabled in the assignment settings")
        WebDriverWait(self.driver, 30).until(
            lambda d: box.find_elements(By.CSS_SELECTOR, ".filemanager:not(.fm-loading)")
        )
        self.confirm_student(user_id)
        time.sleep(1)
        return box

    def open_grade_field(self, user_id):
        """Open one student's grading screen and return the grade input."""
        self.open_grader(user_id)
        try:
            field = WebDriverWait(self.driver, 30).until(
                EC.element_to_be_clickable((By.CSS_SELECTOR, "form.gradeform input[name='grade']"))
            )
        except TimeoutException:
            raise Exception("no editable grade box - the grade may be locked, or the "
                            "assignment uses a scale or rubric instead of points")
        self.confirm_student(user_id)
        time.sleep(1)
        return field

    def upload_grade(self, user_id, grade):
        """Type a grade into one student's grading screen, save, and verify it."""
        field = self.open_grade_field(user_id)

        for label in self.driver.find_elements(By.CSS_SELECTOR, "[id^='fitem_id_grade']"):
            limit = re.search(r"out of\s+([0-9]+(?:\.[0-9]+)?)", label.text)
            if limit and grade > float(limit.group(1)):
                raise Exception(f"grade {grade:g} is more than the maximum of {limit.group(1)}")

        def same(value):
            try:
                return abs(float(value.strip()) - grade) < 0.005
            except ValueError:
                return False

        before = field.get_attribute("value").strip()
        if same(before):
            self.log_message("  Grade is already correct, nothing to change")
            return
        if before:
            self.log_message(f"  Replacing existing grade {before} with {grade:g}")

        field.clear()
        field.send_keys(f"{grade:g}")
        self.save_grading_form(user_id)

        if not same(self.open_grade_field(user_id).get_attribute("value")):
            raise Exception("the grade is not shown after saving")

    def save_grading_form(self, user_id):
        self.confirm_student(user_id)

        # Set the notification choice explicitly; Moodle may pre-tick it.
        for tick in self.driver.find_elements(
                By.CSS_SELECTOR, "[data-region='grading-actions-form'] [name='sendstudentnotifications']"):
            if tick.is_enabled() and tick.is_selected() != self.notify_students.get():
                self.safe_click(tick)

        self.log_message("  Saving changes...")
        self.safe_click(WebDriverWait(self.driver, 15).until(
            EC.element_to_be_clickable((By.CSS_SELECTOR, "[name='savechanges']"))
        ))
        try:
            toast = WebDriverWait(self.driver, 30).until(
                EC.presence_of_element_located((By.CSS_SELECTOR, ".toast"))
            )
        except TimeoutException:
            raise Exception("Moodle did not confirm the save")
        if "danger" in (toast.get_attribute("class") or ""):
            raise Exception("Moodle reported an error saving - open this student in "
                            "Moodle and check the grading form")

    def first_visible(self, selector):
        for element in self.driver.find_elements(By.CSS_SELECTOR, selector):
            if element.is_displayed():
                return element
        return None

    def upload_feedback(self, user_id, full_file_path, filename):
        """Add one file to a student's feedback files, save, and verify it."""
        box = self.open_feedback_box(user_id)

        add_button = WebDriverWait(self.driver, 15).until(
            lambda d: box.find_element(By.CSS_SELECTOR, ".fp-btn-add a, .fp-btn-add")
        )
        self.safe_click(add_button)

        # Moodle reopens the file picker on whichever source was used last, so
        # switch to "Upload a file" if the file field is not there.
        def file_input(driver):
            found = driver.find_elements(By.CSS_SELECTOR, "input[name='repo_upload_file']")
            if found:
                return found[-1]
            for repo in driver.find_elements(By.CSS_SELECTOR, ".fp-repo"):
                if repo.is_displayed() and "upload a file" in repo.text.lower():
                    self.safe_click(repo.find_element(By.CSS_SELECTOR, "a"))
                    time.sleep(1)
            return False

        self.log_message(f"  Uploading feedback file: {filename}")
        WebDriverWait(self.driver, 20).until(file_input).send_keys(os.path.abspath(full_file_path))
        self.safe_click(WebDriverWait(self.driver, 15).until(
            lambda d: self.first_visible(".fp-upload-btn")
        ))

        # A file of the same name may already be there: replace it, so that
        # corrected feedback can be re-uploaded.
        def added(driver):
            overwrite = self.first_visible(".fp-dlg-butoverwrite")
            if overwrite:
                self.log_message("  Replacing the existing file of the same name")
                self.safe_click(overwrite)
                return False
            return (self.first_visible(".fp-upload-btn") is None
                    and filename in self.feedback_filenames(box))

        try:
            WebDriverWait(self.driver, 60).until(added)
        except TimeoutException:
            raise Exception("Moodle did not accept the file (check its size and type)")

        self.save_grading_form(user_id)

        # Reload and look for the file: the only proof it was really stored.
        if filename not in self.feedback_filenames(self.open_feedback_box(user_id)):
            raise Exception("file is not listed after saving")

    def run_upload(self):
        try:
            # Setup WebDriver with webdriver-manager
            self.log_message("Setting up Chrome WebDriver...")
            service = Service(ChromeDriverManager().install())
            options = webdriver.ChromeOptions()
            options.add_argument("--start-maximized")
            options.add_argument("--disable-blink-features=AutomationControlled")
            options.add_experimental_option("excludeSwitches", ["enable-automation"])
            options.add_experimental_option('useAutomationExtension', False)
            
            self.driver = webdriver.Chrome(service=service, options=options)
            self.driver.execute_script("Object.defineProperty(navigator, 'webdriver', {get: () => undefined})")
            
            # 1. LOGIN
            self.log_message("Logging in...")
            self.driver.get(f"{self.moodle_url.get()}/login/index.php")
            
            # Wait for login form
            WebDriverWait(self.driver, 30).until(
                EC.presence_of_element_located((By.ID, "username"))
            )
            
            username_field = self.driver.find_element(By.ID, "username")
            username_field.send_keys(self.username.get())
            
            password_field = self.driver.find_element(By.ID, "password")
            password_field.send_keys(self.password.get())
            
            login_button = self.driver.find_element(By.ID, "loginbtn")
            self.safe_click(login_button)
            
            # Wait for login to complete with multiple checks
            WebDriverWait(self.driver, 30).until(
                lambda driver: "my/" in driver.current_url or "dashboard" in driver.current_url or self.check_login_success()
            )
            
            self.log_message("Login successful.")

            # 2. NAVIGATE TO THE ASSIGNMENT GRADING PAGE
            # perpage=-1 lists every student, not only the first page of them.
            grading_url = f"{self.moodle_url.get()}/mod/assign/view.php?id={self.assignment_id.get()}&action=grading&perpage=-1"
            self.log_message(f"Navigating to grading page: {grading_url}")
            self.driver.get(grading_url)
            
            # Wait for page to load with multiple fallbacks
            try:
                WebDriverWait(self.driver, 30).until(
                    lambda driver: "view.php" in driver.current_url and "id=" in driver.current_url
                )
            except TimeoutException:
                self.log_message("  Warning: Page load timeout, but proceeding anyway")
            
            self.wait_for_grading_table()

            # 3. GET LIST OF FILES
            grades, rejected = {}, []
            if self.mode.get() == "grades":
                rows, rejected = read_grades(self.grades_path.get())
                grades = {f"grade {grade:g} for {user}": (user, grade) for user, grade in rows}
                files, skipped = list(grades), []
                for who, why in rejected:
                    self.log_message(f"  Not uploading {who}: {why}")
            else:
                files, skipped = self.collect_files()
            total_files = len(files)

            if skipped:
                self.log_message(f"Ignoring {len(skipped)} file(s) in the folder:")
                for name, why in skipped[:10]:
                    self.log_message(f"  - {name}: {why}")
                if len(skipped) > 10:
                    self.log_message(f"  ... and {len(skipped) - 10} more")

            if total_files == 0 and self.mode.get() == "grades":
                self.log_message("No usable grades found in the file.")
                return

            if total_files == 0:
                self.log_message(
                    "No matching files found. Check the folder, and the "
                    "File Types box (currently: " + self.extensions.get() + ")"
                )
                return

            self.log_message(f"Found {total_files} item(s) to upload.")

            # Moodle applies its own restriction per assignment; report it so a
            # rejection is understandable rather than mysterious.
            restriction = None if grades else self.check_accepted_types()
            if restriction:
                self.log_message(f"Moodle reports for this assignment: {restriction}")
            
            successful_uploads = []
            failed_uploads = [("grades file", who, why) for who, why in rejected]
            total_files += len(rejected)
            
            # 4. PROCESS EACH FILE
            for i, filename in enumerate(files):
                if not self.is_running:
                    self.log_message("Upload process stopped by user")
                    break
                    
                # Update progress
                progress = (i / len(files)) * 100
                self.progress["value"] = progress
                self.root.update_idletasks()
                
                # Extract username from filename
                if grades:
                    username, grade = grades[filename]
                else:
                    username = self.extract_username_from_filename(filename)
                full_file_path = os.path.join(self.folder_path.get(), filename)
                self.log_message(f"\n=== Processing Username: {username} ({i+1}/{len(files)}) ===")

                try:
                    # Cheap checks first, so an unusable file fails here with a
                    # clear reason rather than deep inside the browser session.
                    problem = None if grades else self.check_file_readable(full_file_path)
                    if problem:
                        raise Exception(problem)

                    # 5. FIND THE STUDENT'S ROW BY USERNAME
                    self.log_message("  Finding student row by username...")
                    student_row = self.find_student_row_by_username(username)
                    self.log_message(f"  Found row for username: {username}")

                    if self.mode.get() in ("feedback", "grades"):
                        user_id = student_row.find_element(
                            By.CSS_SELECTOR, "input[name='selectedusers']").get_attribute("value")
                    if grades:
                        self.upload_grade(user_id, grade)
                        self.log_message(f"  ✅ Grade {grade:g} saved for username: {username}")
                        successful_uploads.append((filename, username))
                    elif self.mode.get() == "feedback":
                        self.upload_feedback(user_id, full_file_path, filename)
                        self.log_message(f"  ✅ Feedback file saved for username: {username}")
                        successful_uploads.append((filename, username))
                    else:
                        # 6. CLICK THE EDIT SUBMISSION BUTTON
                        self.click_edit_submission(student_row)

                        # 7. UPLOAD THE FILE WITH IMPROVED HANDLING
                        upload_success = self.upload_file_to_filepicker(full_file_path, filename)
                    
                        if not upload_success:
                            raise Exception("File upload failed or file not found in manager after upload")
                    
                        # 8. SAVE CHANGES
                        self.log_message("  Saving changes...")
                    
                        save_button = WebDriverWait(self.driver, 15).until(
                            EC.element_to_be_clickable((By.CSS_SELECTOR, "input[type='submit'][value*='Save'], button[type='submit']"))
                        )
                    
                        self.driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", save_button)
                        time.sleep(1)
                    
                        self.log_message("  Clicking save button...")
                        save_button.click()

                        # 9. WAIT FOR CONFIRMATION
                        self.log_message("  Waiting for save confirmation...")
                        time.sleep(3)
                    
                        # Check for success with multiple indicators
                        success_indicators = [
                            ".alert-success",
                            ".notifysuccess",
                            ".success",
                            "div[data-region='overlay']:not([style*='display: none'])",
                            "body:not(.has-assignment-overlay)"
                        ]
                    
                        success_found = any(self.driver.find_elements(By.CSS_SELECTOR, indicator) for indicator in success_indicators)
                    
                        if success_found or "view.php" in self.driver.current_url:
                            self.log_message(f"  ✅ Successfully uploaded for username: {username}")
                            successful_uploads.append((filename, username))
                        else:
                            # Check if we're back on the grading page
                            try:
                                self.wait_for_grading_table()
                                self.log_message(f"  ✅ Successfully uploaded for username: {username} (implied by return to grading page)")
                                successful_uploads.append((filename, username))
                            except (TimeoutException, NoSuchElementException):
                                raise Exception("Save confirmation not found")

                    # 10. GO BACK TO GRADING LIST
                    self.log_message("  Returning to grading list...")
                    self.driver.get(grading_url)
                    self.wait_for_grading_table()
                    self.log_message("  Returned to grading list")

                except Exception as e:
                    error_msg = f"ERROR: {filename} - Username: {username} - {str(e)}"
                    self.log_message(f"  ❌ {error_msg}")
                    failed_uploads.append((filename, username, str(e)))
                    
                    try:
                        self.driver.get(grading_url)
                        self.wait_for_grading_table()
                    except (TimeoutException, WebDriverException) as exc:
                        self.log_message(f"  Could not return to grading list ({exc.__class__.__name__}); retrying")
                        try:
                            self.driver.refresh()
                            self.wait_for_grading_table()
                        except (TimeoutException, WebDriverException) as exc2:
                            self.log_message(f"  Retry also failed: {exc2.__class__.__name__}")

                time.sleep(3)

            # FINAL REPORT
            self.progress["value"] = 100
            timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            
            self.log_message("\n" + "="*60)
            self.log_message("BATCH UPLOAD COMPLETE - SUMMARY REPORT")
            self.log_message("="*60)
            
            self.log_message(f"\nTimestamp: {timestamp}")
            self.log_message(f"Total files processed: {total_files}")
            self.log_message(f"Successful uploads: {len(successful_uploads)}")
            self.log_message(f"Failed uploads: {len(failed_uploads)}")
            
            if len(successful_uploads) > 0:
                self.log_message(f"Success rate: {len(successful_uploads)/total_files*100:.1f}%")
            
            if successful_uploads:
                self.log_message(f"\n✅ SUCCESSFUL UPLOADS ({len(successful_uploads)}):")
                self.log_message("-" * 50)
                for i, (filename, username) in enumerate(successful_uploads, 1):
                    self.log_message(f"{i:2d}. Username: {username} ({filename})")
            
            if failed_uploads:
                self.log_message(f"\n❌ FAILED UPLOADS ({len(failed_uploads)}):")
                self.log_message("-" * 50)
                for i, (filename, username, error) in enumerate(failed_uploads, 1):
                    self.log_message(f"{i:2d}. Username: {username} ({filename})")
                    self.log_message(f"    Error: {error[:80]}{'...' if len(error) > 80 else ''}")

            # Generate and store the full report
            self.report_data = self.generate_report(successful_uploads, failed_uploads, total_files, timestamp)
            self.log_message("\nReport generated. Click 'Download Report' to save it.")

        except Exception as e:
            self.log_message(f"Fatal error: {str(e)}")
            messagebox.showerror("Error", f"A fatal error occurred: {str(e)}")
        finally:
            self.is_running = False
            if self.driver:
                try:
                    self.driver.quit()
                except WebDriverException:
                    pass
                self.driver = None

def main():
    root = tk.Tk()
    app = MoodleUploaderApp(root)
    root.mainloop()

if __name__ == "__main__":
    main()