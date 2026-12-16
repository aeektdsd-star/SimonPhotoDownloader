import warnings
warnings.filterwarnings("ignore")

from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.common.action_chains import ActionChains
from webdriver_manager.chrome import ChromeDriverManager
import time
import os
import re
import sys
import socket
import subprocess
import platform
import hashlib
import json
import getpass
import shutil
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

print("Free Version - Starting... No Password Needed")
IS_MAC = platform.system() == "Darwin"
print(f"Running on: {'MAC' if IS_MAC else 'WINDOWS'}")

# ============ ALL WORK IN BILLING WORK ONLY - NO OTHER STORAGE ============
def get_data_dir():
    # Customer's Billing Work folder is the ONLY place for data
    # Ids.xlsx is already given by you in Billing Work. Whole work is here.
    billing = os.path.expanduser("~/Desktop/Billing Work")
    os.makedirs(billing, exist_ok=True)
    return billing

def get_ids_path():
    # Use Ids.xlsx directly from Billing Work. Do NOT copy, do NOT create elsewhere.
    dest = os.path.join(get_data_dir(), "Ids.xlsx")
    if not os.path.exists(dest):
        print(f"ERROR: Ids.xlsx NOT FOUND in Billing Work: {dest}")
        print("Please put Ids.xlsx inside Billing Work folder and run again.")
    return dest

def get_output_path(filename):
    # All reports also go to Billing Work only
    return os.path.join(get_data_dir(), filename)

DATA_DIR = get_data_dir()
IDS_PATH = get_ids_path()
print(f"Using Ids.xlsx at: {IDS_PATH}")
print(f"All work in: {DATA_DIR}")
# ================================================================

# ============ LOGIN FROM TERMINAL - NOT SAVED IN CODE ============
print("=== LOGIN ===")
USERNAME = input("Enter your Employee ID: ").strip()
try:
    PASSWORD = getpass.getpass("Enter Password (hidden, will not show): ").strip()
except:
    PASSWORD = input("Enter Password: ").strip()
print(f"ID entered: {USERNAME} - Password hidden - Starting...")
# ==================================================

wb = load_workbook(IDS_PATH)
ws = wb.active
energy_entries = []
smart_entries = []
far_entries = []

# ============ NEW: ENERGY METER REPORT ============
def add_energy_entry(c, mr, vill, description, lat, lon, location, meter_status, proof_file):
    entry = {"ID": c, "MR": mr, "Village": vill, "Description": description, "Lat": lat, "Lon": lon, "Location": location, "Meter_Status": meter_status, "Proof_File": proof_file}
    for e in energy_entries:
        if e["ID"] == c:
            e.update(entry)
            save_energy_report()
            return
    energy_entries.append(entry)
    print(f"ADDED TO ENERGY_METER_REPORT: {c} - {meter_status} - {description} - MR: {mr}")
    save_energy_report()

def save_energy_report():
    try:
        if not energy_entries:
            return
        wb2 = Workbook()
        ws2 = wb2.active
        ws2.title = "Energy Meter Report"
        headers = ["Sl No", "Consumer ID", "Meter Reader (MR)", "Village / MRU", "Description", "Lat", "Lon", "Location", "Meter Status", "Proof File Name"]
        header_font = Font(bold=True, color="FFFFFF", size=11)
        header_fill = PatternFill(start_color="006100", end_color="006100", fill_type="solid")
        thin = Side(style="thin", color="000000")
        border = Border(left=thin, right=thin, top=thin, bottom=thin)
        for col, h in enumerate(headers, start=1):
            cell = ws2.cell(row=1, column=col, value=h)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = border
        widths = [8, 15, 20, 20, 65, 15, 15, 30, 25, 50]
        for i, w in enumerate(widths, start=1):
            ws2.column_dimensions[ws2.cell(row=1, column=i).column_letter].width = w
        ws2.row_dimensions[1].height = 30
        for idx, e in enumerate(energy_entries, start=1):
            row = idx + 1
            values = [idx, e["ID"], e["MR"], e["Village"], e["Description"], e["Lat"], e["Lon"], e["Location"], e["Meter_Status"], e["Proof_File"]]
            for col, val in enumerate(values, start=1):
                cell = ws2.cell(row=row, column=col, value=val)
                cell.alignment = Alignment(vertical="center", wrap_text=True)
                cell.border = border
                cell.fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
            ws2.row_dimensions[row].height = 45
        ws3 = wb2.create_sheet("Summary")
        ws3.column_dimensions["A"].width = 45
        ws3.column_dimensions["B"].width = 15
        ws3["A1"] = "ENERGY METER REPORT - METER PRESENT AT LOCATION WITH LAT/LON"
        ws3["A1"].font = Font(bold=True, size=14, color="006100")
        ws3["A3"] = "Total Energy Meter Photos Found"
        ws3["B3"] = len(energy_entries)
        ws3["B3"].font = Font(bold=True, size=14, color="006100")
        ws3["A5"] = "Note: Description = What is seen in photo + Lat/Long from photo. Not Fake detection."
        wb2.save(get_output_path("Energy_Meter_REPORT.xlsx"))
        print(f"Energy_Meter_REPORT.xlsx SAVED - Total: {len(energy_entries)}")
    except Exception as e:
        print("Energy report save error:", e)

def add_smart_entry(c, mr, vill):
    for e in smart_entries:
        if e["ID"] == c:
            return
    entry = {"ID": c, "MR": mr, "Village": vill, "Type": "SMART_METER", "Status": "NO PHOTO - Smart Meter - OK - No Action Needed", "Reason": "System shows NO PHOTO - This is Smart Meter, photo not required. This is FINE."}
    smart_entries.append(entry)
    print(f"SMART METER DETECTED: {c} - MR: {mr} - OK, No photo needed")
    save_smart_report()

def add_far_entry(c, mr, vill, far_reason):
    for e in far_entries:
        if e["ID"] == c:
            return
    entry = {"ID": c, "MR": mr, "Village": vill, "Reason": far_reason, "Action": "Meter is too far / too high - Bring down to acceptable height and take close photo"}
    far_entries.append(entry)
    print(f"FAR METER DETECTED: {c} - MR: {mr} - {far_reason}")
    save_far_report()

def save_far_report():
    try:
        if not far_entries:
            return
        wb2 = Workbook()
        ws2 = wb2.active
        ws2.title = "Far Meters"
        headers = ["Sl No", "Consumer ID", "Meter Reader (MR)", "Village / MRU", "Reason", "Action Needed"]
        header_font = Font(bold=True, color="FFFFFF", size=11)
        header_fill = PatternFill(start_color="ED7D31", end_color="ED7D31", fill_type="solid")
        thin = Side(style="thin", color="000000")
        border = Border(left=thin, right=thin, top=thin, bottom=thin)
        for col, h in enumerate(headers, start=1):
            cell = ws2.cell(row=1, column=col, value=h)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = border
        widths = [8, 15, 20, 20, 55, 55]
        for i, w in enumerate(widths, start=1):
            ws2.column_dimensions[ws2.cell(row=1, column=i).column_letter].width = w
        ws2.row_dimensions[1].height = 30
        for idx, e in enumerate(far_entries, start=1):
            row = idx + 1
            values = [idx, e["ID"], e["MR"], e["Village"], e["Reason"], e["Action"]]
            for col, val in enumerate(values, start=1):
                cell = ws2.cell(row=row, column=col, value=val)
                cell.alignment = Alignment(vertical="center", wrap_text=True)
                cell.border = border
                cell.fill = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")
            ws2.row_dimensions[row].height = 35
        ws3 = wb2.create_sheet("Summary")
        ws3.column_dimensions["A"].width = 45
        ws3.column_dimensions["B"].width = 15
        ws3["A1"] = "FAR / TOO HIGH METER REPORT - BRING DOWN TO ACCEPTABLE HEIGHT"
        ws3["A1"].font = Font(bold=True, size=14, color="ED7D31")
        ws3["A3"] = "Total Far Meters Found"
        ws3["B3"] = len(far_entries)
        ws3["B3"].font = Font(bold=True, size=14, color="ED7D31")
        ws3["A5"] = "Note: Meter is present but photo taken from too far / meter too high. Reading not clear. Ask MR to bring down and take close photo."
        wb2.save(get_output_path("FAR_METER_REPORT.xlsx"))
        print(f"FAR_METER_REPORT.xlsx SAVED - Total Far Meters: {len(far_entries)}")
    except Exception as e:
        print("Far report save error:", e)

def save_smart_report():
    try:
        if not smart_entries:
            return
        wb2 = Workbook()
        ws2 = wb2.active
        ws2.title = "Smart Meters"
        headers = ["Sl No", "Consumer ID", "Meter Reader (MR)", "Village", "Type", "Status", "Remark"]
        header_font = Font(bold=True, color="FFFFFF", size=11)
        header_fill = PatternFill(start_color="006100", end_color="006100", fill_type="solid")
        thin = Side(style="thin", color="000000")
        border = Border(left=thin, right=thin, top=thin, bottom=thin)
        for col, h in enumerate(headers, start=1):
            cell = ws2.cell(row=1, column=col, value=h)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = border
        widths = [8, 15, 20, 20, 15, 40, 55]
        for i, w in enumerate(widths, start=1):
            ws2.column_dimensions[ws2.cell(row=1, column=i).column_letter].width = w
        for idx, e in enumerate(smart_entries, start=1):
            row = idx + 1
            values = [idx, e["ID"], e["MR"], e["Village"], e["Type"], e["Status"], e["Reason"]]
            for col, val in enumerate(values, start=1):
                cell = ws2.cell(row=row, column=col, value=val)
                cell.alignment = Alignment(vertical="center", wrap_text=True)
                cell.border = border
                cell.fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
        ws3 = wb2.create_sheet("Summary")
        ws3.column_dimensions["A"].width = 45
        ws3.column_dimensions["B"].width = 15
        ws3["A1"] = "SMART METER REPORT - NO PHOTO = SMART METER = FINE"
        ws3["A1"].font = Font(bold=True, size=13, color="006100")
        ws3["A3"] = "Total Smart Meters Found (NO PHOTO)"
        ws3["B3"] = len(smart_entries)
        ws3["B3"].font = Font(bold=True, size=14, color="006100")
        ws3["A5"] = "Note: These consumers do NOT need meter photo. They are Smart Meters."
        wb2.save(get_output_path("SMART_METER_REPORT.xlsx"))
        print(f"SMART_METER_REPORT.xlsx SAVED - Total Smart Meters: {len(smart_entries)}")
    except Exception as e:
        print("Smart report save error:", e)

HASH_FILE = get_output_path("photo_hashes.json")
if os.path.exists(HASH_FILE):
    try:
        with open(HASH_FILE, "r") as f:
            photo_hashes = json.load(f)
    except:
        photo_hashes = {}
else:
    photo_hashes = {}

def save_hashes():
    try:
        with open(HASH_FILE, "w") as f:
            json.dump(photo_hashes, f, indent=2)
    except Exception as e:
        print("Hash save error:", e)

def get_file_md5(path):
    try:
        with open(path, "rb") as f:
            return hashlib.md5(f.read()).hexdigest()
    except:
        return ""

def clean_name(name):
    name = str(name).strip()
    name = re.sub(r'[\\/:*?"<>|]', '_', name)
    name = re.sub(r'\s+', ' ', name).strip()
    if name == "":
        name = "Unknown"
    return name

def get_energy_folder(mr):
    folder = os.path.join(DATA_DIR, clean_name(mr), "ENERGY_METER_PHOTO")
    os.makedirs(folder, exist_ok=True)
    return folder

def move_to_energy_folder(src_path, mr, new_name):
    folder = get_energy_folder(mr)
    dest = os.path.join(folder, new_name)
    try:
        if os.path.exists(dest):
            os.remove(dest)
        os.rename(src_path, dest)
        print(f"Moved to ENERGY_METER folder: {dest}")
        return dest
    except Exception as e:
        print("Energy folder move error:", e)
        return src_path

def is_no_meter_image(path):
    try:
        size = os.path.getsize(path)
        print(f"Image check: file size = {size} bytes")
        if size < 30000:
            return True
        return False
    except Exception as e:
        print("Image check error:", e)
        return False

# ============ NEW A+B: DESCRIPTION FROM PHOTO ============
def extract_photo_description(photo_path):
    """A = Lat/Lon/Location/Date via OCR, B = Energy meter present? via edges"""
    try:
        import cv2
        import pytesseract
        img = cv2.imread(photo_path)
        if img is None:
            return "Energy meter photo - could not read", "", "", "", "Needs manual check"
        h, w = img.shape[:2]
        bottom = img[int(h*0.82):h, 0:w]
        try:
            gray_bottom = cv2.cvtColor(bottom, cv2.COLOR_BGR2GRAY)
            gray_bottom = cv2.threshold(gray_bottom, 0, 255, cv2.THRESH_BINARY + cv2.THRESH_OTSU)[1]
            text = pytesseract.image_to_string(gray_bottom)
        except Exception as e:
            print("OCR bottom failed:", e)
            text = ""
        if "Lat" not in text:
            try:
                text2 = pytesseract.image_to_string(cv2.cvtColor(img, cv2.COLOR_BGR2GRAY))
                if len(text2) > len(text):
                    text = text2
            except:
                pass
        lat = re.search(r'Lat[:\s]*([0-9]+\.[0-9]+)', text)
        lon = re.search(r'Lon[g]?[:\s]*([0-9]+\.[0-9]+)', text)
        date_m = re.search(r'(\d{2}/\d{2}/\d{4})', text)
        lat_s = lat.group(1) if lat else ""
        lon_s = lon.group(1) if lon else ""
        date_s = date_m.group(1) if date_m else ""
        location = ""
        for line in text.split("\n"):
            line = line.strip()
            if any(k in line for k in ["Hills", "Wahiajer", "Meghalaya", "Manipur", "Village", "Jaintia", "Yairipok", "Shillong"]):
                location = line
                break
        if not location:
            lines = [l.strip() for l in text.split("\n") if len(l.strip()) > 8 and "Lat" not in l and "Date" not in l]
            if lines:
                location = lines[0]
        gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)
        edges = cv2.Canny(gray, 50, 150)
        edge_density = (cv2.countNonZero(edges) / (h * w)) * 100
        contours, _ = cv2.findContours(edges, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
        big_rects = 0
        for c in contours:
            area = cv2.contourArea(c)
            if area > (h*w*0.02):
                approx = cv2.approxPolyDP(c, 0.02*cv2.arcLength(c, True), True)
                if len(approx) == 4:
                    big_rects += 1
        variance = cv2.meanStdDev(gray)[1][0][0]
        has_gps = bool(lat_s and lon_s)
        print(f"Photo Analysis: edge={edge_density:.2f}% rects={big_rects} variance={variance:.1f} GPS={has_gps} loc='{location}'")
        if edge_density > 2.0 and big_rects >= 1 and variance > 25:
            meter_status = "Energy meter present"
        elif has_gps and edge_density > 1.0:
            meter_status = "Energy meter present"
        elif edge_density < 0.5 and variance < 15:
            meter_status = "No meter seen - plain wall / blank"
        else:
            meter_status = "Needs manual check"
        if meter_status == "Energy meter present":
            if has_gps:
                desc = f"Energy meter present at {location} | Lat: {lat_s}, Lon: {lon_s} | Date: {date_s}" if location else f"Energy meter present | Lat: {lat_s}, Lon: {lon_s} | Date: {date_s}"
            else:
                desc = f"Energy meter present at {location}" if location else "Energy meter present"
        else:
            desc = f"{meter_status} at {location} | Lat: {lat_s}, Lon: {lon_s}" if location else meter_status
        return desc, lat_s, lon_s, location, meter_status
    except ImportError as e:
        print("OCR lib missing, fallback - install pytesseract+opencv:", e)
        return "Energy meter present - OCR not installed, install pytesseract", "", "", "", "Energy meter present"
    except Exception as e:
        print("Description extract error:", e)
        return "Energy meter present - description read failed", "", "", "", "Energy meter present"

def detect_far_meter(path):
    try:
        from PIL import Image
        img = Image.open(path).convert("RGB")
        w, h = img.size
        small = img.resize((100, 100))
        pixels = list(small.getdata())
        total = len(pixels)
        green = brown = blue = 0
        for r, g, b in pixels:
            if g > r + 20 and g > b + 20 and g > 80:
                green += 1
            elif r > 100 and g > 70 and g < 140 and b < 80 and r > g:
                brown += 1
            elif b > r + 30 and b > 150 and g > 120:
                blue += 1
        bg = (green + brown + blue) / total * 100
        print(f"Far Check: Green={green/total*100:.1f}% Brown={brown/total*100:.1f}% Blue={blue/total*100:.1f}% Total Background={bg:.1f}%")
        cx0, cy0 = int(w*0.35), int(h*0.35)
        cx1, cy1 = int(w*0.65), int(h*0.65)
        centre = img.crop((cx0, cy0, cx1, cy1)).resize((50, 50))
        cpix = list(centre.getdata())
        c_bg = 0
        for r, g, b in cpix:
            if (g > r + 20 and g > b + 20) or (b > r + 30 and b > 120) or (r > 100 and g > 70 and g < 140 and b < 80 and r > g):
                c_bg += 1
        c_bg_pct = c_bg / len(cpix) * 100
        print(f"Far Check Centre Background: {c_bg_pct:.1f}% - If >50%, meter is far / high")
        if bg > 55 and c_bg_pct > 50:
            if green/total*100 > 20:
                return "Meter too far - Mostly Tree / Green background, meter tiny in photo. Bring down to acceptable height."
            if blue/total*100 > 20:
                return "Meter too high / too far - Mostly Sky in photo, meter tiny. Bring down to acceptable height."
            if brown/total*100 > 20:
                return "Meter too far - Mostly Land / Ground in photo, meter tiny. Bring down to acceptable height."
            return "Meter too far / too high - Mostly background, meter tiny. Bring down to acceptable height and take close photo."
        return None
    except Exception as e:
        print("Far detection error:", e)
        return None

# ============ FAST STARTUP - LOAD DONE IDs ONCE ============
print("Loading done IDs once for fast startup...")
DONE_IDS = set()
def load_done_ids_once():
    global DONE_IDS
    if DONE_IDS:
        return DONE_IDS
    try:
        for root, dirs, files in os.walk(DATA_DIR):
            if "ENERGY_METER_PHOTO" in root or "FAKE_PHOTO" in root:
                for f in files:
                    m = re.match(r'^(\d+)[_\.]', f)
                    if m:
                        DONE_IDS.add(m.group(1))
            else:
                for f in files:
                    if f.endswith(".jpeg"):
                        m = re.match(r'^(\d+)[_\.]', f)
                        if m and root != DATA_DIR:
                            DONE_IDS.add(m.group(1))
    except Exception as e:
        print("Folder scan error:", e)
    for fname, sheet in [("SMART_METER_REPORT.xlsx", "Smart Meters"), ("Energy_Meter_REPORT.xlsx", "Energy Meter Report"), ("FAR_METER_REPORT.xlsx", "Far Meters"), ("FAKE_IDS.xlsx", "Fake IDs"), ("FAKE_REPORT.xlsx", "Fake Report")]:
        fpath = get_output_path(fname)
        if os.path.exists(fpath):
            try:
                wb_x = load_workbook(fpath, data_only=True, read_only=True)
                if sheet in wb_x.sheetnames:
                    ws_x = wb_x[sheet]
                    for row in ws_x.iter_rows(min_row=2, values_only=True):
                        if row and row[1] is not None:
                            DONE_IDS.add(str(row[1]).strip())
                wb_x.close()
            except Exception as e:
                print(f"Load {fname} error:", e)
    if os.path.exists(get_output_path("Energy_Meter_REPORT.xlsx")):
        try:
            wb_e = load_workbook(get_output_path("Energy_Meter_REPORT.xlsx"), data_only=True)
            if "Energy Meter Report" in wb_e.sheetnames:
                ws_e = wb_e["Energy Meter Report"]
                for row in ws_e.iter_rows(min_row=2, values_only=True):
                    if row and row[1] is not None:
                        energy_entries.append({"ID": str(row[1]), "MR": str(row[2] or ""), "Village": str(row[3] or ""), "Description": str(row[4] or ""), "Lat": str(row[5] or ""), "Lon": str(row[6] or ""), "Location": str(row[7] or ""), "Meter_Status": str(row[8] or ""), "Proof_File": str(row[9] or "")})
            wb_e.close()
        except Exception as e:
            print("Load Energy report error:", e)
    if os.path.exists(get_output_path("SMART_METER_REPORT.xlsx")):
        try:
            wb_s = load_workbook(get_output_path("SMART_METER_REPORT.xlsx"), data_only=True)
            if "Smart Meters" in wb_s.sheetnames:
                ws_s = wb_s["Smart Meters"]
                for row in ws_s.iter_rows(min_row=2, values_only=True):
                    if row and row[1] is not None:
                        smart_entries.append({"ID": str(row[1]), "MR": str(row[2] or ""), "Village": str(row[3] or ""), "Type": "SMART_METER", "Status": str(row[5] or ""), "Reason": str(row[6] or "")})
            wb_s.close()
        except: pass
    if os.path.exists(get_output_path("FAR_METER_REPORT.xlsx")):
        try:
            wb_f = load_workbook(get_output_path("FAR_METER_REPORT.xlsx"), data_only=True)
            if "Far Meters" in wb_f.sheetnames:
                ws_f = wb_f["Far Meters"]
                for row in ws_f.iter_rows(min_row=2, values_only=True):
                    if row and row[1] is not None:
                        far_entries.append({"ID": str(row[1]), "MR": str(row[2] or ""), "Village": str(row[3] or ""), "Reason": str(row[4] or ""), "Action": str(row[5] or "")})
            wb_f.close()
        except: pass
    print(f"Fast load done - Already Done IDs in memory: {len(DONE_IDS)}")
    return DONE_IDS

load_done_ids_once()

def is_already_done(c, mr, vill):
    return str(c).strip() in DONE_IDS

all_rows = []
for r in range(2, ws.max_row + 1):
    id_val = ws.cell(row=r, column=1).value
    mr_val = ws.cell(row=r, column=2).value
    vill_val = ws.cell(row=r, column=3).value
    if id_val is None or str(id_val).strip() == "":
        continue
    if str(id_val).strip().upper() == "SUMMARY":
        break
    if not str(id_val).strip().isdigit():
        continue
    mr = clean_name(mr_val) if mr_val else "Unknown"
    vill = clean_name(vill_val) if vill_val else "Unknown"
    all_rows.append((r, str(id_val).strip(), mr, vill))

todo = []
skipped = 0
for r, c, mr, vill in all_rows:
    if is_already_done(c, mr, vill):
        skipped += 1
    else:
        todo.append((r, c, mr, vill))

print(f"Total: {len(all_rows)}, Already Done (file/photo/smart/energy/far): {skipped}, Remaining: {len(todo)}")
if todo:
    print(f"Will RESUME from Row {todo[0][0]} ID: {todo[0][1]} MR: {todo[0][2]} Village: {todo[0][3]}")
else:
    print("ALL DONE - No remaining IDs")
    save_energy_report()
    save_smart_report()
    save_far_report()
    sys.exit(0)

def bring_firefox_front():
    try:
        if IS_MAC:
            subprocess.run(['osascript', '-e', 'tell application "Firefox" to activate'], capture_output=True)
            print("Firefox brought to front via AppleScript")
        else:
            try:
                import win32gui
                import win32con
                def callback(hwnd, _):
                    try:
                        title = win32gui.GetWindowText(hwnd)
                        if "Firefox" in title and win32gui.IsWindowVisible(hwnd):
                            win32gui.ShowWindow(hwnd, win32con.SW_RESTORE)
                            win32gui.SetForegroundWindow(hwnd)
                            print("Firefox brought to front")
                            return False
                    except:
                        pass
                    return True
                win32gui.EnumWindows(callback, None)
            except ImportError:
                subprocess.run(['powershell', '-Command', '(New-Object -ComObject WScript.Shell).AppActivate("Firefox")'], capture_output=True)
                print("Firefox brought to front via PowerShell")
    except Exception as e:
        print("Firefox front error:", e)

def wait_for_network():
    print(">>> Checking network...")
    while True:
        try:
            socket.create_connection(("8.8.8.8", 53), timeout=5)
            print(">>> Network OK")
            return True
        except:
            print(">>> NO NETWORK - Waiting 10 sec, NOT marking Timeout...")
            time.sleep(10)

options = Options()
options.add_argument("--start-maximized")
options.add_argument("--disable-background-timer-throttling")
options.add_argument("--no-first-run")
options.add_argument("--disable-features=Translate")
options.add_argument("--disable-blink-features=AutomationControlled")
options.add_experimental_option("excludeSwitches", ["enable-automation"])
options.add_experimental_option("useAutomationExtension", False)
options.add_argument("--disable-infobars")
driver = webdriver.Chrome(service=Service(ChromeDriverManager().install()), options=options)
wait = WebDriverWait(driver, 300)
TIMEOUT_PER_ID = 300

def show_custom_banner():
    try:
        driver.execute_script("""
            if (!document.getElementById('simon-banner')) {
                var d = document.createElement('div');
                d.id = 'simon-banner';
                d.innerText = 'Chrome being controlled by Software Professional For Distribution LTD';
                d.style.cssText = 'position:fixed;top:0;left:0;right:0;z-index:999999;background:#1a73e8;color:white;text-align:center;font-size:14px;font-weight:bold;padding:6px 0;font-family:Arial;box-shadow:0 2px 5px rgba(0,0,0,0.3);';
                document.body.appendChild(d);
                document.body.style.paddingTop = '32px';
            }
        """)
    except:
        pass

def J(e):
    driver.execute_script("arguments[0].click();", e)

def click_tab(name):
    tabs = driver.find_elements(By.XPATH, "//a[normalize-space()='Consumer Details']")
    tab_row = tabs[-1].find_element(By.XPATH, "./../..")
    link = tab_row.find_element(By.XPATH, f".//a[normalize-space()='{name}']")
    print("Clicking TAB:", name)
    J(link)

def click_reset():
    print("Clicking RESET...")
    for xpath in ["//button[normalize-space()='Reset']", "//input[@value='Reset']", "//a[normalize-space()='Reset']"]:
        for b in driver.find_elements(By.XPATH, xpath):
            try:
                if b.is_displayed():
                    J(b)
                    time.sleep(2)
                    return True
            except: pass
    return False

def click_session_expired_ok():
    for xpath in [
        "//button[normalize-space()='OK']",
        "//button[contains(text(),'OK')]",
        "//div[contains(@class,'swal')]//button",
        "//button[@class='confirm']",
        "//input[@value='OK']",
    ]:
        try:
            for btn in driver.find_elements(By.XPATH, xpath):
                if btn.is_displayed():
                    print(">>> Session Expired popup found - Clicking OK...")
                    J(btn)
                    time.sleep(2)
                    return True
        except:
            pass
    try:
        driver.execute_script("document.querySelectorAll('button').forEach(b=>{if(b.innerText.trim()==='OK') b.click()})")
    except:
        pass
    return False

def is_session_expired():
    if "AccessDenied" in driver.current_url:
        return True
    try:
        for el in driver.find_elements(By.XPATH, "//*[contains(text(),'session has expired')]"):
            if el.is_displayed():
                print(">>> Real Session Expired popup VISIBLE")
                return True
    except:
        pass
    return False

def is_login_page():
    try:
        if driver.find_elements(By.ID, "txtAccID"):
            return False
        for _id in ["txtUserName", "txtUsername", "txtUser", "UserName", "username", "txtLoginId"]:
            if driver.find_elements(By.ID, _id):
                return True
        if driver.find_elements(By.XPATH, "//input[@type='password']"):
            return True
        if driver.find_elements(By.XPATH, "//input[@placeholder='Username']"):
            return True
    except:
        pass
    return False

def fill_login_field(candidates, value):
    for by, sel in candidates:
        try:
            els = driver.find_elements(by, sel)
            for el in els:
                if el.is_displayed():
                    el.click()
                    time.sleep(0.3)
                    if IS_MAC:
                        el.send_keys(Keys.COMMAND + "a")
                    else:
                        el.send_keys(Keys.CONTROL + "a")
                    el.send_keys(Keys.DELETE)
                    el.clear()
                    el.send_keys(value)
                    time.sleep(0.5)
                    if el.get_attribute("value") == value:
                        return True
        except:
            continue
    return False

def do_login():
    print(">>> AUTO LOGIN - Typing ID + Password from Terminal...")
    try:
        driver.maximize_window()
    except:
        pass
    time.sleep(2)
    click_session_expired_ok()
    time.sleep(2)
    if "AccessDenied" in driver.current_url or is_session_expired():
        click_session_expired_ok()
        time.sleep(1)
        driver.get("https://mepdcl.ubs.ieasybill.com/")
        time.sleep(3)
    show_custom_banner()
    ok_user = fill_login_field([
        (By.ID, "txtUserName"), (By.ID, "txtUsername"), (By.ID, "txtUser"),
        (By.ID, "UserName"), (By.ID, "username"), (By.ID, "txtLoginId"), (By.ID, "txtID"),
        (By.XPATH, "//input[@placeholder='Username']"),
        (By.XPATH, "//input[contains(@placeholder,'User')]"),
        (By.XPATH, "//input[contains(@id,'User')]"),
        (By.XPATH, "//input[@type='text'][1]"),
        (By.XPATH, "(//input)[1]"),
    ], USERNAME)
    print(f">>> Username filled: {ok_user}")
    time.sleep(1)
    print(">>> Filling Password by TAB key...")
    ok_pass = False
    try:
        user_box = driver.find_element(By.XPATH, "//input[@placeholder='Username'] | //input[contains(@id,'User')] | //input[@type='text'][1]")
        user_box.click()
        time.sleep(0.5)
        user_box.send_keys(Keys.TAB)
        time.sleep(0.5)
        active = driver.switch_to.active_element
        try:
            print(f">>> Active box after TAB: type={active.get_attribute('type')} id={active.get_attribute('id')} placeholder={active.get_attribute('placeholder')}")
        except:
            pass
        active.click()
        time.sleep(0.3)
        active.send_keys(PASSWORD)
        time.sleep(0.5)
        val = active.get_attribute("value")
        print(f">>> Password typed, length: {len(val) if val else 0}")
        if val and len(val) > 0:
            ok_pass = True
    except Exception as e:
        print("TAB password error:", e)
    if not ok_pass:
        print(">>> TAB failed, trying backup password fill...")
        ok_pass = fill_login_field([
            (By.XPATH, "//input[@placeholder='Password']"),
            (By.XPATH, "//input[@type='password']"),
            (By.XPATH, "//input[contains(@placeholder,'Password')]"),
            (By.XPATH, "//input[contains(@id,'Pass')]"),
            (By.XPATH, "//input[2]"),
        ], PASSWORD)
    print(f">>> Password filled: {ok_pass}")
    if not ok_pass:
        print(">>> Password still empty - STOPPING, NOT clicking LOGIN")
        return False
    clicked = False
    for xpath in ["//button[normalize-space()='LOGIN']", "//button[normalize-space()='Login']", "//input[@value='LOGIN']", "//input[@value='Login']", "//button[contains(text(),'LOGIN')]", "//button[contains(text(),'Login')]", "//input[@type='submit']", "//button[@type='submit']"]:
        try:
            for btn in driver.find_elements(By.XPATH, xpath):
                if btn.is_displayed():
                    print(">>> Clicking LOGIN...")
                    J(btn)
                    clicked = True
                    break
            if clicked:
                break
        except:
            pass
    if not clicked:
        try:
            driver.switch_to.active_element.send_keys(Keys.ENTER)
        except:
            pass
    time.sleep(5)
    click_session_expired_ok()
    time.sleep(2)
    show_custom_banner()
    return True

def go_to_consumer_history():
    print(">>> Going to Consumer -> Consumer History (1st dropdown)...")
    show_custom_banner()
    if driver.find_elements(By.ID, "txtAccID"):
        print(">>> Already on Consumer History / Search page")
        return True
    print(">>> Waiting for Consumer menu after login...")
    try:
        WebDriverWait(driver, 20).until(EC.visibility_of_element_located((By.XPATH, "//a[normalize-space()='Consumer']")))
        print(">>> Consumer menu found")
    except:
        print(">>> Consumer menu NOT found - URL:", driver.current_url)
        return False
    time.sleep(1)
    consumer = None
    for el in driver.find_elements(By.XPATH, "//a[normalize-space()='Consumer']"):
        if el.is_displayed():
            consumer = el
            break
    if not consumer:
        print(">>> Consumer link not found")
        return False
    print(">>> Clicking Consumer to open dropdown...")
    try:
        ActionChains(driver).move_to_element(consumer).perform()
        time.sleep(1)
    except:
        pass
    J(consumer)
    time.sleep(2)
    print(">>> Dropdown opened under Consumer")
    for attempt in range(5):
        print(f">>> Looking for 1st dropdown = Consumer History - try {attempt+1}")
        try:
            hist = WebDriverWait(driver, 5).until(EC.visibility_of_element_located((By.XPATH, "//a[normalize-space()='Consumer History']")))
            print(f">>> Found EXACT link: '{hist.text.strip()}'")
            if "Energy Audit" in hist.text:
                print(">>> WRONG - This is Energy Audit, skipping!")
                continue
            print(">>> Clicking 1st dropdown - Consumer History...")
            driver.execute_script("arguments[0].scrollIntoView(true);", hist)
            time.sleep(0.5)
            J(hist)
            time.sleep(3)
            show_custom_banner()
            if driver.find_elements(By.ID, "txtAccID"):
                print(">>> Reached Consumer History page - txtAccID found - SUCCESS")
                return True
            else:
                print(">>> Clicked but txtAccID not found, URL now:", driver.current_url)
                if "Energy" in driver.current_url or "Audit" in driver.current_url:
                    print(">>> Went to Energy Audit by mistake - Going BACK...")
                    driver.back()
                    time.sleep(3)
                    J(consumer)
                    time.sleep(2)
                continue
        except Exception as e:
            print("Consumer History find error:", e)
            try:
                links = driver.find_elements(By.XPATH, "//a")
                print(">>> Visible menu links now:")
                for lk in links:
                    if lk.is_displayed() and lk.text.strip():
                        print(f"    - '{lk.text.strip()}'")
            except:
                pass
        time.sleep(2)
    print(">>> FAILED to reach Consumer History")
    return False

def ensure_logged_in():
    if driver.find_elements(By.ID, "txtAccID"):
        return False
    if is_session_expired():
        print(">>> SESSION EXPIRED DETECTED - Auto Re-login starting...")
        click_session_expired_ok()
        time.sleep(1)
        ok = do_login()
        if not ok:
            return False
        go_to_consumer_history()
        try:
            driver.minimize_window()
        except:
            pass
        bring_firefox_front()
        return True
    if is_login_page():
        print(">>> LOGIN PAGE DETECTED - Auto Login...")
        ok = do_login()
        if not ok:
            return False
        go_to_consumer_history()
        try:
            driver.minimize_window()
        except:
            pass
        bring_firefox_front()
        return True
    return False

def auto_refresh_chrome():
    print(">>> AUTO REFRESHING CHROME...")
    wait_for_network()
    try:
        ensure_logged_in()
        driver.refresh()
        time.sleep(8)
        show_custom_banner()
        ensure_logged_in()
        try:
            driver.minimize_window()
        except: pass
        bring_firefox_front()
        try:
            WebDriverWait(driver, 15).until(EC.presence_of_element_located((By.ID, "txtAccID")))
            print(">>> Refresh OK")
            return True
        except:
            print(">>> Login needed - trying auto login")
            do_login()
            go_to_consumer_history()
            try:
                driver.minimize_window()
            except: pass
            bring_firefox_front()
            return True
    except Exception as e:
        print(">>> Refresh error:", e)
        return False

def wait_billing_table(deadline):
    print("Waiting for Billing table... up to 5 min")
    while time.time() < deadline:
        left = int(deadline - time.time())
        if is_session_expired():
            print(">>> Session expired during Billing wait - Auto Re-login...")
            ensure_logged_in()
            return None
        for t in driver.find_elements(By.TAG_NAME, "table"):
            headers = [h.text.strip().upper() for h in t.find_elements(By.TAG_NAME, "th")]
            if "VIEW PHOTO" not in headers:
                continue
            rows = t.find_elements(By.TAG_NAME, "tr")[1:]
            if len(rows) == 0: continue
            if "Loading" in t.text or "Retriev" in t.text or "Please Wait" in t.text:
                break
            print(f"Billing LOADED, rows={len(rows)}, left={left} sec")
            return t
        time.sleep(2)
    print("Billing NOT loaded - will REFRESH and RETRY")
    return None

def do_one_id(c, mr, vill, deadline):
    ensure_logged_in()
    show_custom_banner()
    b = wait.until(EC.presence_of_element_located((By.ID, "txtAccID")))
    b.click()
    if IS_MAC:
        b.send_keys(Keys.COMMAND + "a")
    else:
        b.send_keys(Keys.CONTROL + "a")
    b.send_keys(Keys.DELETE)
    b.clear()
    b.send_keys(c)
    time.sleep(1)
    print("Clicking Search...")
    J(wait.until(EC.presence_of_element_located((By.ID, "btnSearchacc"))))
    print("Waiting for consumer...")
    time.sleep(5)
    show_custom_banner()
    table = None
    while time.time() < deadline:
        if is_session_expired():
            print(">>> Session expired - Auto Re-login + Retry this ID")
            ensure_logged_in()
            return None
        click_tab("Billing")
        table = wait_billing_table(deadline)
        if table: break
        if time.time() >= deadline:
            return "Timeout"
        time.sleep(3)
    if not table:
        return "Timeout"
    headers = [h.text.strip().upper() for h in table.find_elements(By.TAG_NAME, "th")]
    col = headers.index("VIEW PHOTO")
    rows = table.find_elements(By.TAG_NAME, "tr")[1:]
    if not rows:
        return "No photo"
    top_cells = rows[0].find_elements(By.TAG_NAME, "td")
    top_txt = top_cells[col].text.strip().upper() if len(top_cells) > col else ""
    print(f"TOP ROW (Latest Billing): text='{top_txt}'")
    if "NO PHOTO" in top_txt:
        print(f"ID {c}: TOP ROW = NO PHOTO -> SMART METER, NO EYE CLICK, Adding to Smart List")
        add_smart_entry(c, mr, vill)
        DONE_IDS.add(str(c))
        return "Smart Meter"
    found_eye = False
    for idx, row in enumerate(rows):
        if time.time() >= deadline:
            return "Timeout"
        cells = row.find_elements(By.TAG_NAME, "td")
        if len(cells) <= col: continue
        cell = cells[col]
        txt = cell.text.strip().upper()
        if "NO PHOTO" in txt:
            print(f"Row {idx+1}: NO PHOTO -> SKIP EYE")
            continue
        eye = cell.find_elements(By.TAG_NAME, "a") + cell.find_elements(By.TAG_NAME, "i")
        visible_eye = [e for e in eye if e.is_displayed()]
        print(f"Row {idx+1}: text='{txt}' visible_eye={len(visible_eye)}")
        if visible_eye:
            found_eye = True
            print("Eye FOUND + Photo EXISTS - clicking... Normal Meter")
            J(visible_eye[0])
            time.sleep(5)
            folder = os.path.join(DATA_DIR, clean_name(mr))
            os.makedirs(folder, exist_ok=True)
            final_path = os.path.join(folder, f"{c}.jpeg")
            try:
                driver.maximize_window()
                time.sleep(1)
            except:
                pass
            if len(driver.window_handles) > 1:
                driver.switch_to.window(driver.window_handles[-1])
                time.sleep(3)
                try:
                    driver.maximize_window()
                    time.sleep(1)
                except:
                    pass
                driver.save_screenshot(final_path)
                driver.close()
                driver.switch_to.window(driver.window_handles[0])
            else:
                time.sleep(2)
                try:
                    driver.maximize_window()
                    time.sleep(1)
                except:
                    pass
                driver.save_screenshot(final_path)
                try:
                    for btn in driver.find_elements(By.XPATH, "//button[contains(text(),'Close')]"):
                        J(btn)
                except: pass
            try:
                driver.minimize_window()
            except: pass
            bring_firefox_front()
            if os.path.exists(final_path) and os.path.getsize(final_path) > 1000:
                file_hash = get_file_md5(final_path)
                if file_hash in photo_hashes and photo_hashes[file_hash] != c:
                    old_id = photo_hashes[file_hash]
                    print(f"!!! DUPLICATE DETECTED - Same photo as ID {old_id} !!!")
                    dup_name = f"{c}_{vill}_DUPLICATE_OLD_PHOTO_OF_{old_id}.jpeg"
                    dup_path = move_to_energy_folder(final_path, mr, dup_name)
                    desc = f"Energy meter present - Duplicate photo, same as ID {old_id} - needs check"
                    add_energy_entry(c, mr, vill, desc, "", "", vill, "Duplicate photo", dup_name)
                    DONE_IDS.add(str(c))
                    return "Done"
                else:
                    photo_hashes[file_hash] = c
                    save_hashes()
                desc, lat_s, lon_s, loc_s, meter_status = extract_photo_description(final_path)
                print(f"DESCRIPTION: {desc}")
                if meter_status == "No meter seen - plain wall / blank":
                    blank_name = f"{c}_{vill}_NO_METER.jpeg"
                    blank_path = move_to_energy_folder(final_path, mr, blank_name)
                    add_energy_entry(c, mr, vill, desc, lat_s, lon_s, loc_s, meter_status, blank_name)
                    DONE_IDS.add(str(c))
                    return "Done"
                if is_no_meter_image(final_path):
                    print(f"Small file - still saving to Energy report")
                    small_name = f"{c}_{vill}.jpeg"
                    small_path = move_to_energy_folder(final_path, mr, small_name)
                    add_energy_entry(c, mr, vill, desc, lat_s, lon_s, loc_s, meter_status, small_name)
                    DONE_IDS.add(str(c))
                    return "Done"
                else:
                    print(f"Saved: {final_path} - Original as before, no enlarge, fullscreen fix applied")
                    add_energy_entry(c, mr, vill, desc, lat_s, lon_s, loc_s, meter_status, f"{c}.jpeg")
                    DONE_IDS.add(str(c))
                    far_reason = detect_far_meter(final_path)
                    if far_reason:
                        print(f"!!! FAR METER DETECTED !!! {far_reason}")
                        add_far_entry(c, mr, vill, far_reason)
                return "Done"
            if time.time() < deadline:
                return None
            return "Timeout"
    if not found_eye:
        print(f"ID {c}: No photo eye found - Marking Smart Meter")
        add_smart_entry(c, mr, vill)
        DONE_IDS.add(str(c))
        return "Smart Meter"
    return "No photo"

# ============ START - AUTO LOGIN WITH TERMINAL ID/PASSWORD ============
driver.get("https://mepdcl.ubs.ieasybill.com/")
time.sleep(3)
show_custom_banner()
print(">>> Auto Login with ID you typed in Terminal...")
ensure_logged_in()
go_to_consumer_history()
show_custom_banner()
driver.minimize_window()
bring_firefox_front()
print("Chrome minimized - Firefox on top, you can work")
# ======================================================

for idx, (r, c, mr, vill) in enumerate(todo):
    if is_already_done(c, mr, vill):
        print(f"Skipping Row {r} ID {c} - file already exists / smart meter already recorded / energy already recorded / far already recorded")
        continue
    attempt = 0
    st = None
    while True:
        attempt += 1
        start = time.time()
        deadline = start + TIMEOUT_PER_ID
        print(f"\n========== {idx+1}/{len(todo)} Row {r} ID: {c} MR: {mr} Village: {vill} - Attempt {attempt} ==========")
        while time.time() < deadline:
            try:
                result = do_one_id(c, mr, vill, deadline)
                if result is None:
                    print(f"Retrying same ID... left: {int(deadline - time.time())} sec")
                    click_reset()
                    time.sleep(3)
                    continue
                st = result
                break
            except Exception as e:
                print("ERR:", repr(e))
                if is_session_expired():
                    ensure_logged_in()
                    continue
                if time.time() >= deadline:
                    st = "Timeout"
                    break
                try:
                    click_reset()
                    time.sleep(3)
                except: pass
                continue
        else:
            st = "Timeout"
        if time.time() >= deadline and st not in ["Done", "No photo", "Smart Meter"]:
            st = "Timeout"
        print(f"========== Attempt {attempt} FINISH Row {r} ID: {c} -> {st} ==========")
        if st in ["Done", "No photo", "Smart Meter"]:
            break
        print(f"ID {c} FAILED - Auto Refresh + Retry same ID...")
        auto_refresh_chrome()
        time.sleep(2)
    print(f"========== FINAL Row {r} ID: {c} -> {st} after {attempt} attempts ==========")
    click_reset()
    time.sleep(3)

total = len(all_rows)
done_count = 0
for r, c, mr, vill in all_rows:
    if is_already_done(c, mr, vill):
        done_count += 1
print(f"\nTotal: {total}, Done (file/smart/energy/far): {done_count}, Remaining: {total - done_count}")
if "Summary" in wb.sheetnames:
    del wb["Summary"]
s = wb.create_sheet("Summary")
s.cell(row=1, column=1, value="Total IDs"); s.cell(row=1, column=2, value=total)
s.cell(row=2, column=1, value="Meter Photos Downloaded (file exists)"); s.cell(row=2, column=2, value=done_count)
s.cell(row=3, column=1, value="Remaining"); s.cell(row=3, column=2, value=total - done_count)
s.cell(row=4, column=1, value="Energy Meter Cases Found"); s.cell(row=4, column=2, value=len(energy_entries))
s.cell(row=5, column=1, value="Smart Meters Found (NO PHOTO = FINE)"); s.cell(row=5, column=2, value=len(smart_entries))
s.cell(row=6, column=1, value="Far / Too High Meters Found"); s.cell(row=6, column=2, value=len(far_entries))
wb.save(get_output_path("SUMMARY.xlsx"))
save_energy_report()
save_smart_report()
save_far_report()
print(f"DONE - All IDs finished - Energy: {len(energy_entries)} - Smart Meters: {len(smart_entries)} - Far Meters: {len(far_entries)}")
