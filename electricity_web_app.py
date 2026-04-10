import os
import re
import time
import json
import streamlit as st
import smtplib
from email.message import EmailMessage
from datetime import datetime
from PIL import Image
from openpyxl import load_workbook, Workbook
from docx import Document

try:
    import pytesseract
    if os.name == 'nt':  # Windows environment
        _tess_path = r'C:\Program Files\Tesseract-OCR\tesseract.exe'
        if os.path.exists(_tess_path):
            pytesseract.pytesseract.tesseract_cmd = _tess_path
            OCR_AVAILABLE = True
        else:
            OCR_AVAILABLE = False
    else:
        # Linux/Streamlit Cloud environment
        import shutil
        if shutil.which("tesseract"):
            OCR_AVAILABLE = True
        else:
            OCR_AVAILABLE = False
except ImportError:
    OCR_AVAILABLE = False
except Exception:
    OCR_AVAILABLE = False

# --- CONFIGURATION ---
_BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB_FILE = os.path.join(_BASE_DIR, "Rent_Management.xlsx")
METER_PROFILES_FILE = os.path.join(_BASE_DIR, "meter_profiles.json")
COMPANY_NAME = "Owais Rent Management"

PROFILES_LIST = ["Irshad", "Owais", "Tariq", "Other"]

KE_SLABS = [
    (100, 10.54),
    (200, 13.01),
    (float('inf'), 13.01),
]
FIXED_CHARGE     = 600.00
ADDITIONAL_CHG   = 169.00
ELEC_DUTY        = 19.91
SALES_TAX        = 350.53
KMC_CHG          = 20.00

def load_profiles():
    if os.path.exists(METER_PROFILES_FILE):
        try:
            with open(METER_PROFILES_FILE, "r") as f:
                return json.load(f)
        except Exception:
            pass
    return {}

def save_profile(profile_id, data):
    profiles = load_profiles()
    profiles[profile_id] = data
    try:
        with open(METER_PROFILES_FILE, "w") as f:
            json.dump(profiles, f, indent=4)
        return True
    except Exception:
        return False

def sanitize_filename(name: str) -> str:
    return re.sub(r'[\\/:*?"<>|]', '_', name).strip() or "Unknown"

def calc_ke_bill(units, additional=ADDITIONAL_CHG):
    energy = 0.0
    remaining = units
    prev_limit = 0
    for limit, rate in KE_SLABS:
        if remaining <= 0:
            break
        slab_units = min(remaining, limit - prev_limit)
        energy += slab_units * rate
        remaining -= slab_units
        prev_limit = limit
    total = energy + FIXED_CHARGE + additional + ELEC_DUTY + SALES_TAX + KMC_CHG
    return (
        round(energy, 2), round(FIXED_CHARGE, 2), round(additional, 2),
        round(ELEC_DUTY, 2), round(SALES_TAX, 2), round(KMC_CHG, 2), round(total, 2)
    )

st.set_page_config(page_title="Electricity Calculator", page_icon="⚡", layout="wide")

# CSS Injection for Premium Look
st.markdown("""
<style>
    .main {
        background-color: #f4f6f9;
        font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
    }
    .stButton>button {
        background-color: #007bff;
        color: white;
        border-radius: 8px;
        padding: 0.5rem 1rem;
        font-weight: bold;
        border: none;
        transition: 0.3s;
    }
    .stButton>button:hover {
        background-color: #0056b3;
    }
    .metric-card {
        background-color: white;
        padding: 15px;
        border-radius: 10px;
        box-shadow: 0 4px 6px rgba(0,0,0,0.1);
        margin-bottom: 10px;
        border-left: 5px solid #007bff;
    }
    .metric-title {
        font-size: 14px;
        color: #6c757d;
        margin-bottom: 5px;
        font-weight: bold;
    }
    .metric-value {
        font-size: 24px;
        font-weight: bold;
        color: #1a1a2e;
    }
    .metric-value.total { color: #dc3545; }
    .metric-value.units { color: #28a745; }
</style>
""", unsafe_allow_html=True)

all_p = load_profiles()

if 'computed' not in st.session_state:
    st.session_state.computed = {}

if 'ocr_reading' not in st.session_state:
    st.session_state.ocr_reading = {}

# Header
st.markdown("<h2 style='text-align: center; color: #1c2e4a; font-weight: bold;'>⚡ Smart Electricity Calculator</h2>", unsafe_allow_html=True)
st.markdown("""<hr style="height:2px;border-width:0;color:gray;background-color:#007bff; margin-top: 0px;">""", unsafe_allow_html=True)

with st.sidebar:
    st.markdown("### 🔗 Quick Resources")
    st.info(f"📂 **Excel DB:** [Open Folder]({os.path.dirname(DB_FILE)})")
    st.write(f"📄 `Rent_Management.xlsx`")
    st.markdown("---")
    st.success("🔒 **Status:** Meter Profiles are Active & Persistent")
    st.write(f"Data stored in: `meter_profiles.json`")
    if st.button("🔄 Refresh Application"):
        st.rerun()

tabs = st.tabs(PROFILES_LIST)

for profile_name in PROFILES_LIST:
    with tabs[PROFILES_LIST.index(profile_name)]:
        p_data = all_p.get(profile_name, {
            "cid": "LA104056", "name": profile_name, "prop": "Unknown", 
            "phone": "", "ke_acc": "0400013715589", "meter_no": "SEA78555",
            "prev_reading": 0, "prev_date": "--"
        })
        
        col1, col2 = st.columns([1.2, 1], gap="large")
        
        with col1:
            st.markdown(f"### 👤 1. {profile_name} - Customer Details")
            st.caption("✨ These details are automatically LOADED and can be FIXED below.")
            
            with st.container():
                c1, c2 = st.columns([3, 1])
                with c1:
                    cid_input = st.text_input("Customer ID:", value=p_data['cid'], key=f"cid_{profile_name}")
                with c2:
                    st.markdown("<br>", unsafe_allow_html=True)
                    fetch_btn = st.button("🔍 Fetch DB", key=f"fetch_{profile_name}", use_container_width=True)
                    
                if fetch_btn:
                    try:
                        wb = load_workbook(DB_FILE, data_only=True)
                        if "Customers" in wb.sheetnames:
                            ws_cust = wb["Customers"]
                            found = False
                            for row in ws_cust.iter_rows(min_row=2, values_only=True):
                                if str(row[0]) == cid_input.strip():
                                    p_data['name'] = str(row[1]) if row[1] else "Unknown"
                                    p_data['phone'] = str(row[2]) if row[2] else ""
                                    p_data['prop'] = str(row[5]) if len(row) > 5 and row[5] else "Unknown"
                                    found = True
                                    st.success(f"✅ Found: {p_data['name']} ({p_data['prop']})")
                                    break
                            if not found:
                                st.error("Customer ID not found.")
                        
                        if "Electricity" in wb.sheetnames:
                            ws_el = wb["Electricity"]
                            last_reading = None
                            last_date = None
                            for row in reversed(list(ws_el.iter_rows(min_row=2, values_only=True))):
                                if str(row[1]) == cid_input.strip():
                                    last_reading = row[6]
                                    last_month = row[4]
                                    last_date = row[17] if len(row) > 17 and row[17] else last_month
                                    break
                            if last_reading is not None:
                                p_data['prev_reading'] = int(last_reading)
                                p_data['prev_date'] = last_date
                                st.info(f"📅 Auto-Fetched Prev Reading: **{last_reading} kWh** on **{last_date}**")
                    except Exception as e:
                        st.error(f"DB Error: {e}")

            c_name_col, c_prop_col = st.columns(2)
            with c_name_col:
                cname = st.text_input("Customer Name:", value=p_data['name'], key=f"name_{profile_name}")
            with c_prop_col:
                cprop = st.text_input("Property:", value=p_data['prop'], key=f"prop_{profile_name}")
            
            c_acc_col, c_met_col = st.columns(2)
            with c_acc_col:
                ke_acc = st.text_input("KE Account No:", value=p_data.get('ke_acc', '0400013715589'), key=f"ke_{profile_name}")
            with c_met_col:
                meter_no = st.text_input("Meter No:", value=p_data.get('meter_no', 'SEA78555'), key=f"met_{profile_name}")

            if st.button("🔒 FIXED (Save Profile Details)", key=f"fix_{profile_name}", use_container_width=True):
                p_data.update({"cid": cid_input, "name": cname, "prop": cprop, "ke_acc": ke_acc, "meter_no": meter_no})
                if save_profile(profile_name, p_data):
                    st.success(f"✅ Details Locked for {profile_name}!")
                    st.rerun()

            st.markdown("---")
            st.markdown("### 📟 2. Meter Readings")
            pr_col1, pr_col2 = st.columns([2, 1])
            with pr_col1:
                prev_r = st.number_input(f"Previous Reading (Date: {p_data['prev_date']}):", 
                                        value=int(p_data['prev_reading']), key=f"prev_{profile_name}")
            with pr_col2:
                st.markdown("<br>", unsafe_allow_html=True)
                if st.button("📌 FIXED (Update Reading)", key=f"ovr_{profile_name}", use_container_width=True):
                    p_data['prev_reading'] = prev_r
                    p_data['prev_date'] = datetime.now().strftime("%d-%b-%Y")
                    save_profile(profile_name, p_data)
                    st.success("✅ Previous reading updated & locked!")
                    st.rerun()
            
            st.markdown("##### 📸 Auto-Read (OCR)")
            ocr_tab1, ocr_tab2 = st.tabs(["📁 Upload Image", "📷 Live Camera"])
            image_source = None
            with ocr_tab1:
                uploaded_file = st.file_uploader("Upload a Picture", type=['jpg', 'jpeg', 'png'], key=f"upload_{profile_name}")
                if uploaded_file: image_source = uploaded_file
            with ocr_tab2:
                camera_file = st.camera_input("Take a Picture", key=f"cam_{profile_name}")
                if camera_file: image_source = camera_file

            if image_source:
                try:
                    from PIL import ImageOps, ImageEnhance
                    img = Image.open(image_source)
                    width, height = img.size
                    cropped_img = img.crop((width * 0.15, height * 0.20, width * 0.85, height * 0.50))
                    gray_img = ImageOps.grayscale(cropped_img)
                    binary_img = gray_img.point(lambda p: 255 if p > 125 else 0)
                    processed_img = ImageEnhance.Sharpness(binary_img).enhance(2.0)
                    st.image(img, caption="Original", width=300)
                    if OCR_AVAILABLE:
                        text = pytesseract.image_to_string(processed_img, config='--oem 3 --psm 7 -c tessedit_char_whitelist=0123456789')
                        nums = re.findall(r'\d+', text)
                        if not nums:
                            text_f = pytesseract.image_to_string(gray_img, config='--oem 3 --psm 6 -c tessedit_char_whitelist=0123456789')
                            nums = re.findall(r'\d+', text_f)
                        cands = [n for n in nums if 5 <= len(n) <= 6]
                        if cands: st.session_state.ocr_reading[profile_name] = int(cands[0])
                        elif nums: st.session_state.ocr_reading[profile_name] = int(max(nums, key=len))
                except Exception as e: st.error(f"OCR Error: {e}")
                    
            c_curr_col, c_mon_col = st.columns(2)
            with c_curr_col:
                def_curr = st.session_state.ocr_reading.get(profile_name, p_data['prev_reading'])
                curr_r = st.number_input("Current Reading:", value=int(def_curr), key=f"curr_{profile_name}")
            with c_mon_col:
                month_str = st.text_input("Month / Year:", value=datetime.now().strftime("%b-%Y"), key=f"month_{profile_name}")
                
            add_chg = st.number_input("Additional Chg:", value=float(ADDITIONAL_CHG), key=f"add_{profile_name}")
            
            st.markdown("<br>", unsafe_allow_html=True)
            if st.button("⚡ CALCULATE BILL", type="primary", use_container_width=True, key=f"calc_{profile_name}"):
                if curr_r < prev_r: st.error("❌ Current < Previous")
                else:
                    u = curr_r - prev_r
                    en, fx, ad, dt, tx, km, tot = calc_ke_bill(u, add_chg)
                    st.session_state.computed[profile_name] = {
                        "prev": prev_r, "curr": curr_r, "units": u, "energy": en, "fixed": fx, "additional": ad,
                        "duty": dt, "salestax": tx, "kmc": km, "total": tot, "month": month_str,
                        "cid": cid_input, "name": cname, "prop": cprop, "ke_acc": ke_acc, "meter_no": meter_no, "phone": p_data['phone']
                    }

        with col2:
            st.markdown("### 📊 Bill Summary")
            if profile_name in st.session_state.computed:
                comp = st.session_state.computed[profile_name]
                st.markdown(f'<div class="metric-card"><div class="metric-title">💡 UNITS</div><div class="metric-value units">{comp["units"]} kWh</div></div>', unsafe_allow_html=True)
                st.markdown(f'<div class="metric-card"><div class="metric-title">⚡ ENERGY</div><div class="metric-value">Rs. {comp["energy"]:,.2f}</div></div>', unsafe_allow_html=True)
                st.markdown(f'<div class="metric-card"><div class="metric-title">🧾 TAXES</div><div class="metric-value">Rs. {(comp["fixed"] + comp["duty"] + comp["salestax"] + comp["kmc"] + comp["additional"]):,.2f}</div></div>', unsafe_allow_html=True)
                st.markdown(f'<div class="metric-card" style="border-left-color: #dc3545; background-color: #fff5f5;"><div class="metric-title" style="color: #dc3545;">🚨 TOTAL</div><div class="metric-value total">Rs. {comp["total"]:,.2f}</div></div>', unsafe_allow_html=True)

                st.markdown("---")
                st.markdown("### 📤 Actions")
                
                if st.button("💾 Save & Generate Receipt", use_container_width=True, key=f"save_{profile_name}"):
                    try:
                        if not os.path.exists(DB_FILE):
                            wb = Workbook(); ws = wb.active; ws.title = "Electricity"
                            ws.append(["Rec_ID", "Cust_ID", "Customer", "Property", "Month", "Prev_Read", "Curr_Read", "Units", "Energy_Charge", "Fixed", "Additional", "Duty", "SalesTax", "KMC", "Total_Bill", "KE_Acc", "Meter_No", "Date_Issued"])
                            wb.save(DB_FILE)
                        wb = load_workbook(DB_FILE); ws_el = wb["Electricity"] if "Electricity" in wb.sheetnames else wb.create_sheet("Electricity")
                        ws_el.append([ws_el.max_row, comp["cid"], comp["name"], comp["prop"], comp["month"], comp["prev"], comp["curr"], comp["units"], comp["energy"], comp["fixed"], comp["additional"], comp["duty"], comp["salestax"], comp["kmc"], comp["total"], comp["ke_acc"], comp["meter_no"], datetime.now().strftime("%d-%b-%Y %I:%M %p")])
                        wb.save(DB_FILE)
                        p_data['prev_reading'], p_data['prev_date'] = comp['curr'], datetime.now().strftime("%d-%b-%Y")
                        save_profile(profile_name, p_data)
                        
                        # UPDATED: Premium Receipt Document
                        doc = Document()
                        doc.add_heading(f"{COMPANY_NAME} — Digital Receipt", 0)
                        
                        p = doc.add_paragraph()
                        p.add_run(f"Month: ").bold = True
                        p.add_run(f"{comp['month']}\n")
                        p.add_run(f"Customer Name: ").bold = True
                        p.add_run(f"{comp['name']}\n")
                        p.add_run(f"Property: ").bold = True
                        p.add_run(f"{comp['prop']}\n")
                        p.add_run(f"KE Account No: ").bold = True
                        p.add_run(f"{comp['ke_acc']}\n")
                        
                        doc.add_heading("Meter Details", level=1)
                        m = doc.add_paragraph()
                        m.add_run(f"Previous Reading: {comp['prev']} kWh\n")
                        m.add_run(f"Current Reading: {comp['curr']} kWh\n")
                        m.add_run(f"Units Consumed: {comp['units']} kWh").bold = True
                        
                        doc.add_heading("Financial Summary", level=1)
                        f_sum = doc.add_paragraph()
                        f_sum.add_run(f"Energy Charges: Rs. {comp['energy']:,.2f}\n")
                        f_sum.add_run(f"Other Charges & Taxes: Rs. {(comp['fixed'] + comp['duty'] + comp['salestax'] + comp['kmc'] + comp['additional']):,.2f}\n")
                        f_sum.add_run(f"TOTAL PAYABLE: Rs. {comp['total']:,.2f}").bold = True
                        
                        doc.add_paragraph("\n" + "━" * 50)
                        doc.add_paragraph(f"Generated on: {datetime.now().strftime('%d-%b-%Y %I:%M %p')}\nThank you for using our digital billing system.")
                        
                        fname = os.path.join(_BASE_DIR, f"ElecBill_{sanitize_filename(comp['name'])}_{sanitize_filename(comp['month'])}.docx")
                        doc.save(fname)
                        st.success("✅ Saved & Receipt Generated!")
                        with open(fname, "rb") as f: st.download_button("📥 Download Receipt", f, os.path.basename(fname), key=f"dl_{profile_name}")
                    except Exception as e: st.error(f"Save Error: {e}")

                wa_phone = st.text_input("📱 WhatsApp Number:", value=comp.get('phone', ''), key=f"wa_{profile_name}")
                if wa_phone:
                    tp = "+92" + wa_phone.replace(" ", "").lstrip("0") if len(wa_phone) >= 10 else "+" + wa_phone
                    wa_msg = (
                        f"⚡ *ELECTRICITY BILL — {COMPANY_NAME}*\n"
                        f"━━━━━━━━━━━━━━━━━━━━━━━━━━━━━\n"
                        f"📅 *Month:* {comp['month']}\n"
                        f"👤 *Customer:* {comp['name']}\n"
                        f"🏢 *Property:* {comp['prop']}\n"
                        f"━━━━━━━━━━━━━━━━━━━━━━━━━━━━━\n"
                        f"  *Meter Readings:*\n"
                        f"  Previous  : {comp['prev']} kWh\n"
                        f"  Current   : {comp['curr']} kWh\n"
                        f"  *Units Used: {comp['units']} kWh*\n"
                        f"━━━━━━━━━━━━━━━━━━━━━━━━━━━━━\n"
                        f"💵 *TOTAL BILL : Rs. {comp['total']:,.2f}*\n"
                        f"━━━━━━━━━━━━━━━━━━━━━━━━━━━━━\n"
                        f"⌚ Time: {datetime.now().strftime('%d-%b-%Y %I:%M %p')}\n"
                        f"📊 _Generated via Smart Manager v2.0_\n"
                        f"⚠️ Please pay by the due date."
                    )
                    import urllib.parse
                    st.markdown(f'<a href="https://wa.me/{tp.replace("+", "")}?text={urllib.parse.quote(wa_msg)}" target="_blank" style="display: block; text-align: center; background-color: #25D366; color: white; padding: 10px; border-radius: 8px; font-weight: bold; text-decoration: none; margin-top: 10px;">📱 Send via WhatsApp</a>', unsafe_allow_html=True)
            else: st.info("👈 Calculate to see summary.")
