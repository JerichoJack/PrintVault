import os
import time
import logging
import traceback
import subprocess
import psutil
import pythoncom
from logging.handlers import TimedRotatingFileHandler
from watchdog.observers import Observer
from watchdog.events import FileSystemEventHandler
from zipfile import ZipFile
import shutil
from win32com import client
import win32print
import win32api
from dotenv import load_dotenv

# === LOAD CONFIG ===
CONFIG_PATH = os.path.join(os.path.dirname(__file__), "config.env")
if os.path.exists(CONFIG_PATH):
    load_dotenv(CONFIG_PATH)
else:
    print(f"[WARNING] config.env not found at {CONFIG_PATH}, using defaults.")

# --- Environment variables from config.env ---
WATCH_FOLDER = os.path.expandvars(os.getenv("WATCH_FOLDER", r"C:\Users\lubbco2k\Desktop\Share"))
SANITIZED_FOLDER = os.path.expandvars(os.getenv("SANITIZED_FOLDER", os.path.join(WATCH_FOLDER, "sanitized")))
os.makedirs(SANITIZED_FOLDER, exist_ok=True)

LOGS_DIR = os.path.expandvars(os.getenv("LOGS_DIR", os.path.join(os.path.expanduser("~"), "Desktop", "Logs")))
os.makedirs(LOGS_DIR, exist_ok=True)
timestamp = time.strftime("%Y-%m-%d_%H-%M-%S")
LOG_FILE = os.path.join(LOGS_DIR, f"{os.getenv('LOG_FILE_PREFIX','print_monitor')}_{timestamp}.log")

PRINTER_NAME = os.getenv("PRINTER_NAME", "NPI960DB4")
recently_printed = set()

# === LOGGING SETUP ===
logger = logging.getLogger("PrintMonitorWin")
logger.setLevel(logging.INFO)

file_handler = TimedRotatingFileHandler(LOG_FILE, when="midnight", interval=1, backupCount=7)
file_handler.suffix = "%Y-%m-%d"
file_handler.setFormatter(logging.Formatter("%(asctime)s [%(levelname)s] %(message)s"))

console_handler = logging.StreamHandler()
console_handler.setFormatter(logging.Formatter("%(asctime)s [%(levelname)s] %(message)s"))

logger.addHandler(file_handler)
logger.addHandler(console_handler)

# === SANITIZATION & CONVERSION ===
def get_sanitized_path(filename):
    name, ext = os.path.splitext(filename)
    ts = time.strftime("%Y%m%d_%H%M%S")
    return os.path.join(SANITIZED_FOLDER, f"{name}_{ts}{ext}")

def sanitize_pdf(filepath):
    try:
        sanitized_path = get_sanitized_path(os.path.basename(filepath))
        cmd = ["qpdf", "--linearize", filepath, sanitized_path]
        subprocess.run(cmd, check=True)
        logger.info(f"Sanitized PDF: {filepath} -> {sanitized_path}")
        return sanitized_path
    except Exception as e:
        logger.error(f"Failed to sanitize PDF {filepath}: {e}\n{traceback.format_exc()}")
        return filepath

def sanitize_and_convert_to_pdf(filepath):
    """
    Sanitizes DOC/DOCX by removing macros, then converts to PDF.
    Returns path to sanitized PDF or None on failure.
    """
    filename = os.path.basename(filepath)
    sanitized_pdf = get_sanitized_path(os.path.splitext(filename)[0] + ".pdf")

    try:
        if filepath.lower().endswith(".docx"):
            try:
                with ZipFile(filepath, 'a') as z:
                    if 'word/vbaProject.bin' in z.namelist():
                        temp_zip = filepath + ".tmp"
                        with ZipFile(temp_zip, 'w') as outzip:
                            for item in z.infolist():
                                if item.filename != 'word/vbaProject.bin':
                                    outzip.writestr(item, z.read(item.filename))
                        os.replace(temp_zip, filepath)
                        logger.info(f"Removed macros from DOCX: {filepath}")
            except Exception as e:
                logger.warning(f"Failed to remove macros from DOCX {filepath}: {e}")

        pythoncom.CoInitialize()
        word = client.Dispatch("Word.Application")
        word.Visible = False
        doc = word.Documents.Open(filepath)
        doc.SaveAs(sanitized_pdf, FileFormat=17)  # wdFormatPDF
        doc.Close(False)
        word.Quit()

        logger.info(f"Converted Word to PDF: {filepath} -> {sanitized_pdf}")
        return sanitized_pdf

    except Exception as e:
        logger.error(f"Failed to sanitize/convert Word to PDF {filepath}: {e}\n{traceback.format_exc()}")
        return None

# === PRINT FUNCTIONS ===
def detect_acrobat_path():
    possible_paths = [
        r"C:\Program Files\Adobe\Acrobat DC\Acrobat\Acrobat.exe",
        r"C:\Program Files (x86)\Adobe\Acrobat Reader DC\Reader\AcroRd32.exe",
        r"C:\Program Files\Adobe\Acrobat Reader DC\Reader\AcroRd32.exe",
        r"C:\Program Files (x86)\Adobe\Acrobat DC\Acrobat\Acrobat.exe"
    ]
    for path in possible_paths:
        if os.path.exists(path):
            logger.info(f"Found Adobe Acrobat/Reader at: {path}")
            return path
    logger.error("Adobe Acrobat/Reader not found. Please install or update path.")
    return None

def get_printer_info(partial_name):
    printers = win32print.EnumPrinters(win32print.PRINTER_ENUM_LOCAL | win32print.PRINTER_ENUM_CONNECTIONS)
    for p in printers:
        flags, desc, name, comment = p
        if partial_name.lower() in name.lower():
            return name, win32print.GetPrinter(win32print.OpenPrinter(name), 2)
    raise ValueError(f"Printer containing '{partial_name}' not found")

def cleanup_adobe_processes():
    for proc in psutil.process_iter(attrs=["pid", "name"]):
        try:
            if proc.info["name"] and proc.info["name"].lower() in ["acrord32.exe", "acrobat.exe"]:
                logger.warning(f"Killing leftover Adobe process: {proc.info['name']} (PID {proc.info['pid']})")
                proc.kill()
        except (psutil.NoSuchProcess, psutil.AccessDenied):
            continue

def print_pdf(filepath):
    try:
        logger.info(f"Sending PDF to printer using Adobe Reader: {filepath}")
        acrobat_path = detect_acrobat_path()
        if not acrobat_path:
            return False

        printer_name, printer_info = get_printer_info(PRINTER_NAME)
        driver_name = printer_info["pDriverName"]
        port_name   = printer_info["pPortName"]

        cmd = [acrobat_path, "/t", filepath, printer_name, driver_name, port_name]
        logger.info(f"Running: {' '.join(cmd)}")
        process = subprocess.Popen(cmd)
        process.wait(timeout=60)
        logger.info(f"PDF printed successfully: {filepath}")
        return True

    except subprocess.TimeoutExpired:
        logger.error("Adobe Reader print process timed out.")
        cleanup_adobe_processes()
        delete_file(filepath)
        return False

    except Exception as e:
        logger.error(f"Print failed (Adobe Reader PDF): {e}\n{traceback.format_exc()}")
        cleanup_adobe_processes()
        delete_file(filepath)
        return False

def print_txt(filepath):
    try:
        win32api.ShellExecute(0, "print", filepath, None, ".", 0)
        logger.info(f"Sent TXT to printer: {filepath}")
        time.sleep(60)
        return True
    except Exception as e:
        logger.error(f"Print failed (TXT): {e}\n{traceback.format_exc()}")
        return False

# === FILE CLEANUP ===
def delete_file(filepath):
    try:
        if os.path.exists(filepath):
            os.remove(filepath)
            logger.info(f"Deleted sanitized file: {filepath}")
        orig_path = os.path.join(WATCH_FOLDER, os.path.basename(filepath))
        if os.path.exists(orig_path):
            os.remove(orig_path)
            logger.info(f"Deleted original file: {orig_path}")
    except Exception as e:
        logger.error(f"Failed to delete file {filepath}: {e}\n{traceback.format_exc()}")

# === FILE PROCESSING ===
def convert_and_print(filepath, retries=3):
    try:
        _, ext = os.path.splitext(filepath)
        ext = ext.lower()
        sanitized_path = filepath

        if ext in [".doc", ".docx"]:
            sanitized_path = sanitize_and_convert_to_pdf(filepath)
            if not sanitized_path:
                logger.error(f"Skipping printing due to failed DOC/DOCX conversion: {filepath}")
                delete_file(filepath)
                return False
        elif ext == ".pdf":
            sanitized_path = sanitize_pdf(filepath)

        success = False
        for attempt in range(1, retries + 1):
            logger.info(f"Printing attempt {attempt} for {sanitized_path}")
            if sanitized_path.lower().endswith(".pdf"):
                success = print_pdf(sanitized_path)
            elif sanitized_path.lower().endswith(".txt"):
                success = print_txt(sanitized_path)
            else:
                logger.error(f"Unexpected file type for printing: {sanitized_path}")
                break

            if success:
                logger.info(f"Printing succeeded on attempt {attempt}: {sanitized_path}")
                break
            else:
                logger.warning(f"Printing failed on attempt {attempt}: {sanitized_path}")
                time.sleep(5)

        delete_file(filepath)
        if sanitized_path != filepath:
            delete_file(sanitized_path)

        return success

    except Exception as e:
        logger.error(f"convert_and_print failed for {filepath}: {e}\n{traceback.format_exc()}")
        try:
            delete_file(filepath)
            if sanitized_path != filepath:
                delete_file(sanitized_path)
        except Exception as cleanup_error:
            logger.error(f"Failed to clean up files after error: {cleanup_error}")
        return False

# === FILE WATCHER ===
class PrintHandler(FileSystemEventHandler):
    MAX_RETRIES = 3
    RETRY_DELAY = 5

    def on_created(self, event):
        try:
            if event.is_directory:
                return

            filepath = event.src_path
            filename = os.path.basename(filepath)
            if filename.startswith("~$"):
                return
            _, ext = os.path.splitext(filename)
            if ext.lower() not in [".doc", ".docx", ".pdf", ".txt"]:
                return
            if filepath in recently_printed:
                return

            logger.info(f"New file detected: {filepath}")

            for attempt in range(1, self.MAX_RETRIES + 1):
                try:
                    with open(filepath, 'rb'):
                        break
                except IOError:
                    if attempt < self.MAX_RETRIES:
                        logger.warning(f"File locked, retrying ({attempt}/{self.MAX_RETRIES}): {filepath}")
                        time.sleep(self.RETRY_DELAY)
                    else:
                        logger.error(f"File still locked after {self.MAX_RETRIES} attempts: {filepath}")
                        return

            time.sleep(2)  # Ensure file write complete

            if convert_and_print(filepath):
                recently_printed.add(filepath)
                if len(recently_printed) > 100:
                    recently_printed.clear()

        except Exception as e:
            logger.error(f"Error in event handler: {e}\n{traceback.format_exc()}")

# === START MONITORING ===
def start_monitoring():
    observer = Observer()
    event_handler = PrintHandler()
    observer.schedule(event_handler, WATCH_FOLDER, recursive=False)
    observer.start()
    logger.info(f"Monitoring folder: {WATCH_FOLDER}")
    try:
        while True:
            time.sleep(1)
    except KeyboardInterrupt:
        observer.stop()
        logger.info("Stopped monitoring.")
    except Exception as e:
        logger.error(f"Unexpected error in main loop: {e}\n{traceback.format_exc()}")
    finally:
        observer.join()

if __name__ == "__main__":
    start_monitoring()
