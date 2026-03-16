import time
import sqlite3
import os
import logging
import re
import subprocess
import io
from pypdf import PdfWriter, PdfReader
from PIL import Image

from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import mm
from reportlab.lib import colors

# =========================
# CONFIGURATION
# =========================
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.path.join(BASE_DIR, "printshop.db")
DATA_DIR = os.path.join(BASE_DIR, "orders")
TEMP_DIR = os.path.join(DATA_DIR, "temp_work")
PRINTER_CHECK_INTERVAL = 5 

# --- PRINTER NAMES (Must match Windows exactly) ---
PRINTER_BW_NAME = "Microsoft Print to PDF"   # Replace with e.g. "HP LaserJet 1020"
PRINTER_COLOR_NAME = "Microsoft Print to PDF" # Replace with e.g. "Epson L850 Series"

os.makedirs(TEMP_DIR, exist_ok=True)

logging.basicConfig(
    level=logging.INFO, 
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[logging.FileHandler("printer_worker.log"), logging.StreamHandler()]
)
log = logging.getLogger("printer_worker")

RANGE_RE = re.compile(r"^\d+(-\d+)?$")

# =========================
# HELPERS
# =========================
def get_db():
    conn = sqlite3.connect(DB_PATH, check_same_thread=False)
    conn.row_factory = sqlite3.Row
    return conn

def create_micro_stamp(stamp_text):
    filename = f"STAMP_BATCH.pdf"
    path = os.path.join(TEMP_DIR, filename)
    c = canvas.Canvas(path, pagesize=A4)
    width, height = A4
    c.setFont("Helvetica-Bold", 12) 
    c.setFillColor(colors.black) 
    c.drawRightString(width - 10*mm, 15*mm, stamp_text)
    c.save()
    return path

def apply_stamp_to_page(original_page, stamp_pdf_path):
    stamp_reader = PdfReader(stamp_pdf_path)
    stamp_page = stamp_reader.pages[0]
    original_page.merge_page(stamp_page)
    return original_page

def convert_image_to_pdf_stream(input_path):
    try:
        img = Image.open(input_path)
        if img.mode in ('RGBA', 'LA') or (img.mode == 'P' and 'transparency' in img.info):
            bg = Image.new("RGB", img.size, (255, 255, 255))
            if img.mode == 'P': img = img.convert('RGBA')
            bg.paste(img, mask=img.split()[-1])
            img = bg
        else: img = img.convert('RGB')
        arr = io.BytesIO()
        img.save(arr, format='PDF')
        arr.seek(0)
        return arr
    except: return None

def parse_pages_to_lists(spec, total_pages):
    spec = (spec or "").strip().lower().replace(" ", "")
    c_set, b_set = set(), set()
    if not spec: return [], []
    for t in spec.split(","):
        mode, part = "b", t
        if t.endswith("-c"): mode, part = "c", t[:-2]
        elif t.endswith("-b"): mode, part = "b", t[:-2]
        if not part: continue
        pages = set()
        if part == "all": pages = set(range(1, total_pages + 1))
        elif RANGE_RE.match(part):
            if "-" in part:
                a, b = map(int, part.split("-"))
                pages = set(range(min(a, b), max(a, b) + 1))
            else: pages = {int(part)}
        if mode == "c": c_set |= pages
        else: b_set |= pages
    b_set -= c_set
    return sorted([p-1 for p in c_set if 1<=p<=total_pages]), sorted([p-1 for p in b_set if 1<=p<=total_pages])

def print_file_with_settings(file_path, printer_name, is_duplex=False):
    sumatra = os.path.join(BASE_DIR, "sumatrapdf.exe")
    if not os.path.exists(sumatra):
        log.warning("SumatraPDF not found. Trying default OS print...")
        try: os.startfile(file_path, "print")
        except: pass
        return
        
    settings = "duplex" if is_duplex else "simplex"
    subprocess.run([sumatra, "-print-to", printer_name, "-print-settings", settings, "-silent", file_path], check=True)
    time.sleep(4) 

class PrintJob:
    def __init__(self, is_bw, is_duplex):
        self.is_bw = is_bw
        self.is_duplex = is_duplex
        self.pages = []

def merge_and_print_batch(pl_id, files_list):
    stamp_text = f"#{files_list[0]['seq_no']}"
    log.info(f"--- Processing Batch {pl_id} (Stamp: {stamp_text}) ---")
    stamp_path = create_micro_stamp(stamp_text)
    
    first_bw_stamped = False 
    first_color_stamped = False
    jobs = []
    
    def get_job(is_bw, is_duplex):
        if jobs:
            last = jobs[-1]
            if last.is_bw == is_bw and last.is_duplex == is_duplex: return last
        new_job = PrintJob(is_bw, is_duplex)
        jobs.append(new_job)
        return new_job

    for file_row in files_list:
        path = file_row['file_path']
        filename = file_row['filename']
        spec = file_row['pages']
        file_is_duplex = (file_row['back_to_back'] == 1)
        
        # FIX: RELATIVE PATH FALLBACK
        if not os.path.exists(path):
            # Try finding it by filename in DATA_DIR
            candidate = os.path.join(DATA_DIR, filename)
            if os.path.exists(candidate):
                path = candidate
            else:
                # Search for match
                for f in os.listdir(DATA_DIR):
                    if f.endswith(filename) or f == filename:
                        path = os.path.join(DATA_DIR, f)
                        break
        
        if not os.path.exists(path):
            log.error(f"SKIPPING: File Not Found - {filename}")
            continue
        
        reader = None
        try:
            if path.lower().endswith(('.jpg', '.png', '.jpeg', '.webp')):
                s = convert_image_to_pdf_stream(path)
                if s: reader = PdfReader(s)
            elif path.lower().endswith('.pdf'):
                reader = PdfReader(path)
            
            if not reader: continue
            
            # PARSE PAGES
            c_idxs, b_idxs = parse_pages_to_lists(spec, len(reader.pages))

            # PROCESS BW
            if b_idxs:
                job = get_job(True, file_is_duplex)
                for idx in b_idxs:
                    page = reader.pages[idx]
                    if not first_bw_stamped:
                        page = apply_stamp_to_page(page, stamp_path)
                        first_bw_stamped = True
                    job.pages.append(page)

            # PROCESS COLOR
            if c_idxs:
                job = get_job(False, file_is_duplex)
                for idx in c_idxs:
                    page = reader.pages[idx]
                    if not first_color_stamped:
                        page = apply_stamp_to_page(page, stamp_path)
                        first_color_stamped = True
                    job.pages.append(page)
                    
        except Exception as e:
            log.error(f"Error reading {path}: {e}")

    # SEPARATOR
    last_bw_idx = -1
    last_color_idx = -1
    for i, job in enumerate(jobs):
        if job.is_bw: last_bw_idx = i
        else: last_color_idx = i
        
    for i, job in enumerate(jobs):
        if not job.pages: continue
        merger = PdfWriter()
        for p in job.pages: merger.add_page(p)
        if i == last_bw_idx or i == last_color_idx:
            merger.add_blank_page()

        printer_name = PRINTER_BW_NAME if job.is_bw else PRINTER_COLOR_NAME
        mode_str = "BW" if job.is_bw else "COLOR"
        type_str = "DUP" if job.is_duplex else "SIM"
        
        filename = f"JOB_{pl_id}_{mode_str}_{type_str}_{i}.pdf"
        p = os.path.join(TEMP_DIR, filename)
        merger.write(p)
        merger.close()
        
        log.info(f"Printing: {mode_str} / {type_str} ({len(job.pages)} pages)")
        print_file_with_settings(p, printer_name, job.is_duplex)
        try: os.remove(p)
        except: pass

    try: os.remove(stamp_path)
    except: pass

def worker_loop():
    log.info("Worker Started. Waiting for jobs...")
    while True:
        conn = None
        try:
            conn = get_db()
            cur = conn.cursor()
            cur.execute("""
                SELECT payment_link_id FROM orders 
                WHERE payment_status='PAID' AND printing_status='pending'
                GROUP BY payment_link_id 
                ORDER BY MAX(urgent) DESC, MIN(id) ASC
            """)
            batches = cur.fetchall()
            
            for b in batches:
                pid = b['payment_link_id']
                cur.execute("SELECT * FROM orders WHERE payment_link_id=? ORDER BY id ASC", (pid,))
                files = cur.fetchall()
                if files:
                    merge_and_print_batch(pid, files)
                    cur.execute("UPDATE orders SET printing_status='printed' WHERE payment_link_id=?", (pid,))
                    conn.commit()
                    log.info(f"Batch {pid} Completed & Marked as Printed.")
        except Exception as e:
            log.error(f"Worker Error: {e}")
        finally:
            if conn: conn.close()
        time.sleep(PRINTER_CHECK_INTERVAL)

if __name__ == "__main__":
    worker_loop()