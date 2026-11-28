from flask import Flask,render_template,request,redirect,url_for,flash,send_file,jsonify
from openpyxl import Workbook,load_workbook as openpyxl_load_workbook
from openpyxl.styles import Font,PatternFill,Alignment
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_CENTER, TA_LEFT, TA_RIGHT
from reportlab.lib.units import mm
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, Image as PDFImage
from xml.sax.saxutils import escape
from pathlib import Path
from datetime import datetime, date
from threading import RLock,Timer
import re,webbrowser,os,tempfile,io
app=Flask(__name__);app.secret_key='local-hospital-system-secret'
BASE=Path(__file__).resolve().parent

# Excel file-open password. Keep this identical to the password used for hospital_data.xlsx.
DATABASE_PASSWORD = os.environ.get("HMS_EXCEL_PASSWORD", "Thava@123")


# Cache decrypted workbook bytes in memory so an encrypted database is decrypted only
# when the file changes. No plaintext database is written to disk.
_DECRYPT_CACHE = {"key": None, "data": None}
_DECRYPT_CACHE_LOCK = RLock()

def load_workbook(filename, *args, **kwargs):
    """Open password-encrypted Excel files, caching decrypted bytes in memory."""
    path = Path(filename) if isinstance(filename, (str, os.PathLike)) else None
    if path is not None and path.exists():
        stat = path.stat()
        with path.open("rb") as fh:
            signature = fh.read(8)
        if signature == bytes.fromhex("D0CF11E0A1B11AE1"):
            cache_key = (str(path.resolve()), stat.st_mtime_ns, stat.st_size, DATABASE_PASSWORD)
            with _DECRYPT_CACHE_LOCK:
                decrypted_bytes = _DECRYPT_CACHE["data"] if _DECRYPT_CACHE["key"] == cache_key else None
                if decrypted_bytes is None:
                    try:
                        import msoffcrypto
                        decrypted = io.BytesIO()
                        with path.open("rb") as fh:
                            office = msoffcrypto.OfficeFile(fh)
                            office.load_key(password=DATABASE_PASSWORD)
                            office.decrypt(decrypted)
                        decrypted_bytes = decrypted.getvalue()
                        _DECRYPT_CACHE["key"] = cache_key
                        _DECRYPT_CACHE["data"] = decrypted_bytes
                    except Exception as exc:
                        raise RuntimeError("Unable to open the protected hospital Excel database. Check DATABASE_PASSWORD in app.py and install requirements.txt.") from exc
            stream = io.BytesIO(decrypted_bytes)
            wb = openpyxl_load_workbook(stream, *args, **kwargs)
            wb._hms_decrypted_stream = stream
            return wb
    return openpyxl_load_workbook(filename, *args, **kwargs)


def app_settings():
    defaults = {'ENABLE_CONSULTATION_REVIEW_LOGIC': 'Needed', 'REVIEW_MAX_DAYS': 2,
                'BILL_HOSPITAL_NAME': 'ABC hospital',
                'BILL_HOSPITAL_ADDRESS': 'No 10 M Nagar,C Thirupathi, Trichy -620001',
                'BILL_HOSPITAL_CONTACT': '0431 42005200'}
    try:
        with LOCK:
            wb = load_workbook(FILE, read_only=True, data_only=True)
            try:
                if S11 in wb.sheetnames:
                    for row in wb[S11].iter_rows(min_row=2, values_only=True):
                        if row and row[0] in defaults and len(row) > 1 and row[1] is not None:
                            defaults[row[0]] = row[1]
            finally:
                wb.close()
    except Exception:
        pass
    defaults['ENABLE_CONSULTATION_REVIEW_LOGIC'] = str(defaults['ENABLE_CONSULTATION_REVIEW_LOGIC']).strip().casefold() in ('needed','true','1','yes')
    try:
        defaults['REVIEW_MAX_DAYS'] = max(0, int(float(defaults['REVIEW_MAX_DAYS'])))
    except (TypeError, ValueError):
        defaults['REVIEW_MAX_DAYS'] = 2
    for k in ('BILL_HOSPITAL_NAME','BILL_HOSPITAL_ADDRESS','BILL_HOSPITAL_CONTACT'):
        defaults[k] = str(defaults[k] or '')
    return defaults

@app.context_processor
def inject_app_config():
    settings = app_settings()
    return {
        'bill_hospital_name': settings['BILL_HOSPITAL_NAME'],
        'bill_hospital_address': settings['BILL_HOSPITAL_ADDRESS'],
        'bill_hospital_contact': settings['BILL_HOSPITAL_CONTACT'],
    }

# ===================== USER CONFIGURATION =====================
# Excel database location remains configurable here.
DATABASE_PATH = r'hospital_data.xlsx'
# =============================================================

_configured_file = Path(DATABASE_PATH)
FILE = _configured_file if _configured_file.is_absolute() else BASE / _configured_file
LOCK=RLock()
S1,S2,S3,S4,S5,S6,S7,S8,S9,S10,S11='Patient_Registration','Review_History','Doctor_Master','Cost_Rate_Master','Billing','Category_Master','Admission_Discharge_Log','Ward_Master','Allotment_History','Allotment_History_Old','App_Settings'; H1=['Doctor Name','Referal Name','OPRegType','Reg Date','UHID','PatientName','Mobile','Age','Gender','City/Town','Type','Remarks'];H2=['UHID','Doctor Name','Review Date'];H3=['Doctor Name']; H4=['Category','Item','Share Type','Doctor Share','Hospital Share','Cost/Rate']; H5=['Bill No','Bill Date','UHID','Patient Name','Mobile','Item','Doctor Name','Category','Quantity','Cost/Rate','Amount','Doctor Share','Hospital Share','Discount Type','Discount','Final Amount','Payment Method','Payment Type','Paid','Balance','Status','Cancellation Remarks','Cancelled At']; H6=['Category']; H7=['UHID','Date','Item','Status']; H8=['Ward Name','Count','Room Number','Cost']; H9=['UHID','Patient Name','Ward Name','Room Number','Cost','Remarks','Allotment Date','Discharge Date']; H11=['Setting','Value']; H10=['UHID','Patient Name','Ward Name','Room Number','Cost','Remarks','Allotment Date','Discharge Date']
S12='Test_Name_Master'; S13='Item_Master'; H13=['Item']; SOURCE_H12=['Code','Department','Test Name','Profile','Sample Type','Container','TAT','Price','Fasting Required','Parameter Name','Unit','Biological Reference Interval']; H12=SOURCE_H12 + ['Share Type','Doctor Share','Hospital Share']
TEST_SOURCE_FILE = BASE / 'diagnostic_tests.xlsx'
TEST_FIELDS = H12


CATEGORIES={'Doctor fees','Lab','Investigation','IP'}; OPS={'CONSULTATION','LAB','OTHERS'};GEND={'Male','Female'};TYPES={'Outpatient','Other'}; DOCRE=re.compile(r"^[A-Za-z][A-Za-z .,'()\-]*$"); MOBILE=re.compile(r'^[6-9]\d{9}$')
def setup():
    """Ensure the workbook exists and has the required structure.
    Existing workbooks are opened read/write only when a structural change is needed.
    This prevents a normal page load from failing merely because Excel has the file open.
    """
    with LOCK:
        wb = None
        try:
            FILE.parent.mkdir(parents=True, exist_ok=True)
            if not FILE.exists():
                wb = Workbook()
                wb.active.title = S1
                wb.create_sheet(S2)
                wb.create_sheet(S3)
                changed = True
            else:
                wb = load_workbook(FILE)
                changed = False
                # Rename legacy numbered worksheets to meaningful names without changing data.
                legacy_names = {
                    'Sheet1': S1, 'Sheet2': S2, 'Sheet3': S3, 'Sheet4': S4,
                    'Sheet5': S5, 'Sheet6': S6, 'Sheet7': S7, 'Sheet8': S8,
                    'Sheet9': S9, 'Sheet10': S10, 'Sheet11': S11,
                }
                for old_name, new_name in legacy_names.items():
                    if old_name in wb.sheetnames and new_name not in wb.sheetnames:
                        wb[old_name].title = new_name
                        changed = True

            # Upgrade patient registration sheet with the new patient Type field without losing existing data.
            ws1 = wb[S1]
            old_h1 = ['Doctor Name','Referal Name','OPRegType','Reg Date','UHID','PatientName','Mobile','Age','Gender','City/Town','Remarks']
            current_h1 = [ws1.cell(1, i).value for i in range(1, ws1.max_column + 1)]
            if current_h1[:10] == old_h1[:10] and (len(current_h1) < 11 or current_h1[10] != 'Type'):
                ws1.insert_cols(11, 1)
                ws1.cell(1, 11).value = 'Type'
                for row in range(2, ws1.max_row + 1):
                    if not clean(ws1.cell(row, 11).value):
                        ws1.cell(row, 11).value = 'Outpatient'
                changed = True

            required = [(S1, H1), (S2, H2), (S3, H3), (S4, H4), (S5, H5), (S6, H6), (S7, H7), (S8, H8), (S9, H9), (S11, H11), (S12, H12), (S13, H13)]
            # Upgrade Admission_Discharge_Log with a Status column (Active / Cancelled).
            # Existing rows become Active, except those whose Admission/Discharge bill is already cancelled.
            if S7 in wb.sheetnames:
                ws7_up = wb[S7]
                if ws7_up.max_row >= 1 and ws7_up.cell(1, 4).value != 'Status' and ws7_up.cell(1, 1).value == 'UHID':
                    cancelled_events = set()
                    if S5 in wb.sheetnames:
                        for br in wb[S5].iter_rows(min_row=2, values_only=True):
                            if br and len(br) > 20 and br[2] and clean(br[20]).casefold() == 'cancelled' and clean(br[5]).casefold() in ('admission', 'discharge'):
                                bdt = br[1]
                                if isinstance(bdt, datetime):
                                    cancelled_events.add((clean(br[2]).upper(), clean(br[5]).casefold(), bdt.strftime('%Y-%m-%d %H:%M')))
                    ws7_up.cell(1, 4).value = 'Status'
                    for rr in range(2, ws7_up.max_row + 1):
                        if ws7_up.cell(rr, 1).value is None:
                            continue
                        edt = ws7_up.cell(rr, 2).value
                        key = (clean(ws7_up.cell(rr, 1).value).upper(), clean(ws7_up.cell(rr, 3).value).casefold(),
                               edt.strftime('%Y-%m-%d %H:%M') if isinstance(edt, datetime) else '')
                        ws7_up.cell(rr, 4).value = 'Cancelled' if key in cancelled_events else 'Active'
                    changed = True
            # Upgrade Sheet9 to the single allotment/history sheet. If an older V107
            # workbook still has Sheet10, merge its history rows into Sheet9 before
            # removing Sheet10. Existing Sheet9 rows are preserved.
            ws9_upgrade = wb[S9]
            old_s9_header = [ws9_upgrade.cell(1, i).value for i in range(1, 8)]
            if old_s9_header == ['UHID','Patient Name','Ward Name','Room Number','Cost','Remarks','Allotment Date']:
                ws9_upgrade.cell(1, 8).value = 'Discharge Date'
                changed = True
            if S10 in wb.sheetnames:
                ws10_upgrade = wb[S10]
                existing_keys = set()
                for rr in ws9_upgrade.iter_rows(min_row=2, values_only=True):
                    if rr and rr[0] and rr[2] and rr[3] and rr[6]:
                        existing_keys.add((clean(rr[0]).upper(), clean(rr[2]).casefold(), clean(rr[3]).casefold(), str(rr[6])))
                for rr in ws10_upgrade.iter_rows(min_row=2, values_only=True):
                    if not rr or not rr[0]:
                        continue
                    key=(clean(rr[0]).upper(), clean(rr[2]).casefold(), clean(rr[3]).casefold(), str(rr[6]))
                    if key not in existing_keys:
                        ws9_upgrade.append(list(rr[:8]))
                        existing_keys.add(key)
                        changed = True
            # Remove obsolete sheets left by earlier versions; Sheet9 is the only allotment store.
            required_names = {x[0] for x in required}
            # Sheet10 is no longer used: Sheet9 alone stores every allotment entry/history row.
            if S10 in wb.sheetnames:
                del wb[S10]
                changed = True
            for obsolete in list(wb.sheetnames):
                if obsolete not in required_names and len(wb.sheetnames) > 1:
                    del wb[obsolete]
                    changed = True
            # Create/repair all required sheets before any later migration logic.
            # In particular, Sheet6 must exist before Category/Cost-Rate pages are used.
            for n, h in required:
                if n not in wb.sheetnames:
                    wb.create_sheet(n)
                    changed = True
                ws = wb[n]
                if n == S12:
                    current_header = [ws.cell(1, i).value for i in range(1, ws.max_column + 1)]
                    if current_header[:len(SOURCE_H12)] != SOURCE_H12 or current_header != H12:
                        # Preserve existing Lab master rows while adding the share fields.
                        old_rows = []
                        old_headers = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
                        for rr in ws.iter_rows(min_row=2, values_only=True):
                            if rr and any(v is not None for v in rr):
                                old_rows.append(dict(zip(old_headers, rr)))
                        ws.delete_rows(1, ws.max_row)
                        for col, heading in enumerate(H12, 1):
                            ws.cell(1, col).value = heading
                        if old_rows:
                            for old in old_rows:
                                vals = [old.get(h) for h in SOURCE_H12]
                                vals += [old.get('Share Type') or 'Cash', old.get('Doctor Share') if old.get('Doctor Share') is not None else 0,
                                         old.get('Hospital Share') if old.get('Hospital Share') is not None else (old.get('Price') or 0)]
                                ws.append(vals)
                        # The diagnostic source workbook is used only to populate
                        # the entry dropdowns. Do not pre-populate Lab Master entries.
                        changed = True
                    # Older builds seeded every source row as a default Lab entry.
                    # Remove that generated batch when it is still the entire sheet;
                    # preserve any entries actually added by the user.
                    source_rows_for_seed_check = test_master_source_rows()
                    if source_rows_for_seed_check and ws.max_row > 1:
                        def _lab_seed_norm(value):
                            if value is None:
                                return ''
                            if isinstance(value, (int, float)) and float(value).is_integer():
                                return str(int(value))
                            return str(value).strip()
                        expected_seed = []
                        for source_row in source_rows_for_seed_check:
                            seed_row = list(source_row) + ['Cash', 0, source_row[7] or 0]
                            expected_seed.append(tuple(_lab_seed_norm(v) for v in seed_row[:len(H12)]))
                        actual_seed = []
                        for rr in ws.iter_rows(min_row=2, max_col=len(H12), values_only=True):
                            if rr and any(v is not None for v in rr):
                                actual_seed.append(tuple(_lab_seed_norm(v) for v in rr))
                        if sorted(actual_seed) == sorted(expected_seed):
                            if ws.max_row > 1:
                                ws.delete_rows(2, ws.max_row - 1)
                                changed = True
                if n == S11 and ws.cell(1, 1).value != 'Setting':
                    ws.cell(1, 1).value = 'Setting'; ws.cell(1, 2).value = 'Value'; changed = True
                if n == S11 and ws.max_row <= 1:
                    defaults = [('ENABLE_CONSULTATION_REVIEW_LOGIC', 'Needed'), ('REVIEW_MAX_DAYS', 2),
                                ('BILL_HOSPITAL_NAME', 'ABC hospital'),
                                ('BILL_HOSPITAL_ADDRESS', 'No 10 M Nagar,C Thirupathi, Trichy -620001'),
                                ('BILL_HOSPITAL_CONTACT', '0431 42005200')]
                    for key, value in defaults:
                        ws.append([key, value])
                    changed = True
                # Only repair an empty/missing header row; never overwrite patient data.
                header_ok = [ws.cell(1, i).value for i in range(1, len(h) + 1)] == h
                if not header_ok and ws.max_row <= 1:
                    for i, x in enumerate(h, 1):
                        ws.cell(1, i, x)
                    changed = True
                for i, x in enumerate(h, 1):
                    c = ws.cell(1, i)
                    c.font = Font(bold=True, color='FFFFFF')
                    c.fill = PatternFill('solid', fgColor='1976D2')
                    c.alignment = Alignment(horizontal='center')
                    if n == S1:
                        widths = [22,22,18,22,12,25,15,10,12,22,16,30]
                    elif n == S2:
                        widths = [12,22,22]
                    elif n == S3:
                        widths = [28]
                    elif n == S4:
                        widths = [20, 32, 16, 16, 16, 16]
                    elif n == S6:
                        widths = [32]
                    elif n == S13:
                        widths = [40]
                    elif n == S7:
                        widths = [16, 24, 20, 14]
                    elif n == S8:
                        widths = [28, 10, 18, 14]
                    elif n == S9:
                        widths = [14, 28, 28, 18, 14, 40, 24, 24]
                    else:
                        widths = [14, 22, 12, 25, 15, 24, 24, 18, 12, 14, 16, 16, 16, 16, 14, 16, 16, 16, 14, 14]
                    ws.column_dimensions[chr(64+i)].width = widths[i-1] if i-1 < len(widths) else 16
                ws.freeze_panes = 'A2'
                ws.auto_filter.ref = ws.dimensions

            # Remove obsolete/unwanted columns left behind by older versions.
            # Keep only the current defined columns on each workbook sheet.
            for _sheet, _headers in required:
                _ws_clean = wb[_sheet]
                if _ws_clean.max_column > len(_headers):
                    _ws_clean.delete_cols(len(_headers) + 1, _ws_clean.max_column - len(_headers))
                    changed = True

            # Upgrade Sheet5 billing storage with Doctor Share and Hospital Share.
            ws5 = wb[S5]
            old_h5 = ['Bill No','Bill Date','UHID','Patient Name','Mobile','Item','Quantity','Rate','Amount']
            h5_existing = [ws5.cell(1, i).value for i in range(1, ws5.max_column + 1)]
            if h5_existing[:9] == old_h5:
                ws5.insert_cols(7, 1)
                ws5.cell(1, 7).value = 'Category'
                ws5.insert_cols(7, 1)
                ws5.cell(1, 7).value = 'Doctor Name'
                changed = True
            elif h5_existing[:13] == ['Bill No','Bill Date','UHID','Patient Name','Mobile','Item','Category','Quantity','Rate','Amount','Discount Type','Discount','Final Amount']:
                ws5.insert_cols(7, 1)
                ws5.cell(1, 7).value = 'Doctor Name'
                changed = True
            # Insert share columns for versions that do not have them yet.
            h5_now = [ws5.cell(1, i).value for i in range(1, ws5.max_column + 1)]
            if h5_now[:14] == ['Bill No','Bill Date','UHID','Patient Name','Mobile','Item','Doctor Name','Category','Quantity','Rate','Amount','Discount Type','Discount','Final Amount']:
                ws5.insert_cols(12, 2)
                ws5.cell(1, 12).value = 'Doctor Share'
                ws5.cell(1, 13).value = 'Hospital Share'
                changed = True
            # Add Payment Method to billing storage for UPI/Cash selection.
            if ws5.cell(1, 17).value != 'Payment Method':
                ws5.cell(1, 17).value = 'Payment Method'
                changed = True

            for i, x in enumerate(H5, 1):
                if ws5.cell(1, i).value != x:
                    ws5.cell(1, i, x)
                    changed = True
            for row in range(2, ws5.max_row + 1):
                if not clean(ws5.cell(row, 21).value):
                    ws5.cell(row, 21, 'Active')
                    changed = True

            # Existing bills need a category and share values. For historical bills,
            # treat the stored Rate as Hospital Share and Doctor Share as zero.
            rate_info = {}
            for rr in wb[S4].iter_rows(min_row=2, values_only=True):
                if len(rr) >= 5 and rr[1]:
                    rate_info[clean(rr[1]).casefold()] = (clean(rr[0]), 0, 0, 0)  # only the category is used below
            for row in range(2, ws5.max_row + 1):
                item = clean(ws5.cell(row, 6).value)
                if not clean(ws5.cell(row, 8).value):
                    ws5.cell(row, 8).value = rate_info.get(item.casefold(), ('Investigation',0,0,0))[0] if item else ''
                    changed = True
                if ws5.cell(row, 7).value is None:
                    ws5.cell(row, 7).value = ''
                    changed = True
                if ws5.cell(row, 12).value in (None, ''):
                    ws5.cell(row, 12).value = 0
                    changed = True
                if ws5.cell(row, 13).value in (None, ''):
                    # Existing Rate/Amount remains the billed Cost/Rate; preserve it as Hospital Share.
                    ws5.cell(row, 13).value = ws5.cell(row, 10).value or 0
                    changed = True
                if ws5.cell(row, 14).value is None:
                    ws5.cell(row, 14).value = ''
                    changed = True
                if ws5.cell(row, 15).value is None:
                    ws5.cell(row, 15).value = 0
                    changed = True
                if ws5.cell(row, 16).value is None:
                    ws5.cell(row, 16).value = ws5.cell(row, 11).value or 0
                    changed = True
                for col in (10,11,12,13,15,16,19,20):
                    ws5.cell(row, col).number_format = '#,##0.00'

            # Upgrade Sheet4 Cost/Rate Master to one Share Type model.
            ws4=wb[S4]
            h4_now=[ws4.cell(1,i).value for i in range(1,ws4.max_column+1)]
            if h4_now[:7] == ['Category','Item','Doctor Share Type','Doctor Share','Hospital Share Type','Hospital Share','Cost/Rate']:
                old=[]
                for row in range(2,ws4.max_row+1):
                    item=clean(ws4.cell(row,2).value)
                    if item: old.append([clean(ws4.cell(row,1).value),item,'CASH',int(float(ws4.cell(row,4).value or 0)),int(float(ws4.cell(row,6).value or 0)),int(float(ws4.cell(row,7).value or 0))])
                ws4.delete_rows(1,ws4.max_row)
                for i,x in enumerate(H4,1): ws4.cell(1,i,x)
                for row in old: ws4.append(row)
                changed=True
            elif h4_now[:5] == ['Category','Item','Doctor Share','Hospital Share','Cost/Rate']:
                old=[]
                for row in range(2,ws4.max_row+1):
                    item=clean(ws4.cell(row,2).value)
                    if item:
                        d=int(float(ws4.cell(row,3).value or 0)); h=int(float(ws4.cell(row,4).value or 0)); old.append([clean(ws4.cell(row,1).value),item,'CASH',d,h,int(float(ws4.cell(row,5).value or d+h))])
                ws4.delete_rows(1,ws4.max_row)
                for i,x in enumerate(H4,1): ws4.cell(1,i,x)
                for row in old: ws4.append(row)
                changed=True
            elif h4_now[:6] != H4:
                for i,x in enumerate(H4,1): ws4.cell(1,i,x)
                changed=True
            for row in range(2,ws4.max_row+1):
                if clean(ws4.cell(row,3).value).upper() not in {'CASH','PERCENTAGE'}: ws4.cell(row,3).value='CASH'; changed=True
                for col in (4,5,6):
                    try: ws4.cell(row,col).value=int(float(ws4.cell(row,col).value or 0))
                    except Exception: ws4.cell(row,col).value=0; changed=True
            # Category Master (Sheet6): migrate the existing built-in categories and
            # any categories already present in Cost/Rate Master, while preserving
            # historical billing data. Sheet6 is the single source for future category choices.
            ws6 = wb[S6]
            existing_categories = []
            for row in ws6.iter_rows(min_row=2, values_only=True):
                if row and clean(row[0]):
                    value = clean(row[0])
                    if value.casefold() not in {x.casefold() for x in existing_categories}:
                        existing_categories.append(value)
            categories_to_seed = list(CATEGORIES)
            for row in wb[S4].iter_rows(min_row=2, values_only=True):
                if row and clean(row[0]):
                    categories_to_seed.append(clean(row[0]))
            for category in categories_to_seed:
                if category and category.casefold() not in {x.casefold() for x in existing_categories}:
                    ws6.append([category])
                    existing_categories.append(category)
                    changed = True

            # Normalize any remaining old Revisit item and ensure a valid category.
            for row in range(2, ws4.max_row + 1):
                category = clean(ws4.cell(row, 1).value)
                item = clean(ws4.cell(row, 2).value)
                if item.casefold() == 'revisit':
                    ws4.cell(row, 2).value = 'Review'
                    item = 'Review'
                    changed = True
                if item:
                    known = {x.casefold() for x in existing_categories}
                    if category and category.casefold() not in known:
                        ws4.cell(row, 1).value = 'Investigation'
                        changed = True
                for col in (4,5,6):
                    ws4.cell(row, col).number_format = '0'
            ws4.column_dimensions['A'].width = 20
            ws4.column_dimensions['B'].width = 32
            ws4.column_dimensions['C'].width = 16
            ws4.column_dimensions['D'].width = 16
            ws4.column_dimensions['E'].width = 16
            ws4.freeze_panes = 'A2'
            ws4.auto_filter.ref = ws4.dimensions

            for n in list(wb.sheetnames):
                if n not in {S1, S2, S3, S4, S5, S6, S7, S8, S9, S11, S12}:
                    del wb[n]
                    changed = True

            if changed:
                try:
                    save_workbook(wb)
                except (PermissionError, OSError) as ex:
                    raise PermissionError('The Excel file is currently open. Please close it and try again.') from ex
        finally:
            if wb is not None:
                wb.close()



def save_workbook(wb):
    """Save as an Excel file encrypted with DATABASE_PASSWORD."""
    backup = FILE.with_suffix('.xlsx.bak')
    plain_path = encrypted_path = None
    try:
        FILE.parent.mkdir(parents=True, exist_ok=True)
        fd, plain_path = tempfile.mkstemp(prefix='hospital_data_plain_', suffix='.xlsx', dir=str(FILE.parent))
        os.close(fd)
        wb.save(plain_path)
        # Validate the unencrypted OOXML before encrypting it.
        check = openpyxl_load_workbook(plain_path, read_only=True)
        check.close()

        try:
            import msoffcrypto
        except ImportError as ex:
            raise RuntimeError('Excel password support requires msoffcrypto-tool. Run: pip install -r requirements.txt') from ex

        fd, encrypted_path = tempfile.mkstemp(prefix='hospital_data_encrypted_', suffix='.xlsx', dir=str(FILE.parent))
        os.close(fd)
        with open(plain_path, 'rb') as source, open(encrypted_path, 'wb') as destination:
            office = msoffcrypto.OfficeFile(source)
            office.encrypt(DATABASE_PASSWORD, destination)

        # Verify the output is encrypted before replacing the live database.
        with open(encrypted_path, 'rb') as verify:
            if verify.read(8) != bytes.fromhex('D0CF11E0A1B11AE1'):
                raise RuntimeError('Excel encryption verification failed; original database was not replaced.')

        if FILE.exists():
            try:
                import shutil
                shutil.copy2(FILE, backup)
            except Exception:
                pass
        try:
            import shutil
            shutil.copyfile(encrypted_path, FILE)
        except PermissionError as ex:
            raise PermissionError('The Excel database is currently open or read-only. Close Excel and try again.') from ex
    finally:
        for temporary in (plain_path, encrypted_path):
            if temporary and os.path.exists(temporary):
                try:
                    os.remove(temporary)
                except OSError:
                    pass


def clean(x): return re.sub(r'\s+',' ',(x or '').strip())
def text(x,label,maxlen=100):
 x=clean(x)
 if not x:return None,f'{label} is required.'
 if len(x)<2:return None,f'{label} must contain at least 2 characters.'
 if len(x)>maxlen:return None,f'{label} is too long.'
 if not DOCRE.fullmatch(x) or x.isdigit():return None,f'{label} contains invalid characters.'
 return x,None
def doctors():
 with LOCK:
  wb=load_workbook(FILE,read_only=True);ws=wb[S3];a=[clean(r[0]) for r in ws.iter_rows(min_row=2,values_only=True) if r[0] is not None and clean(r[0])];wb.close();return a
def categories():
    with LOCK:
        wb = load_workbook(FILE, read_only=True)
        try:
            if S6 in wb.sheetnames:
                ws = wb[S6]
                source_rows = ws.iter_rows(min_row=2, values_only=True)
            else:
                # Compatibility fallback for workbooks created by V74/V75 before
                # Sheet6 was successfully persisted. Cost/Rate categories remain
                # available even if the Category Master sheet is missing.
                ws = wb[S4]
                source_rows = ws.iter_rows(min_row=2, max_col=1, values_only=True)
            values=[]; seen=set()
            for r in source_rows:
                value=clean(r[0]) if r else ''
                key=value.casefold()
                if value and key not in seen:
                    values.append(value); seen.add(key)
            return values
        finally:
            wb.close()

def next_id():
 with LOCK:
  wb=load_workbook(FILE,read_only=True);mx=0
  for r in wb[S1].iter_rows(min_row=2,min_col=5,max_col=5,values_only=True):
   c=r[0]
   m=re.fullmatch(r'AMC(\d+)',str(c or '').strip().upper())
   if m:mx=max(mx,int(m.group(1)))
  wb.close();return f'AMC{mx+1}'
def _age_as_of_registration(age, reg_date, today=None):
    """Add completed calendar years since registration to the age entered at registration."""
    try:
        base_age = int(float(age or 0))
    except (TypeError, ValueError):
        return age or ''
    if isinstance(reg_date, str):
        try: reg_date = datetime.strptime(reg_date.strip(), '%d-%m-%Y %H:%M:%S')
        except ValueError:
            try: reg_date = datetime.strptime(reg_date.strip(), '%d-%m-%Y')
            except ValueError: return base_age
    if not isinstance(reg_date, (datetime, date)):
        return base_age
    today = today or date.today()
    registered = reg_date.date() if isinstance(reg_date, datetime) else reg_date
    years = today.year - registered.year - ((today.month, today.day) < (registered.month, registered.day))
    return max(0, base_age + years)

def patient(u):
 with LOCK:
  wb=load_workbook(FILE,read_only=True);p=None
  for r in wb[S1].iter_rows(min_row=2,values_only=True):
   if str(r[4] or '').strip().upper()==u.upper():
    p=dict(zip(H1,r)); p['Age']=_age_as_of_registration(p.get('Age'),p.get('Reg Date')); break
  wb.close();return p

def search_patients(uhid='', name='', mobile=''):
    """Search Sheet1 using any supplied combination of UHID, patient name and mobile.
    Supplied criteria are combined with AND; name is a case-insensitive partial match,
    while UHID and mobile are exact matches.
    """
    uhid = clean(uhid).upper()
    name = clean(name).casefold()
    mobile = clean(mobile)
    with LOCK:
        wb = load_workbook(FILE, read_only=True)
        results = []
        try:
            for r in wb[S1].iter_rows(min_row=2, values_only=True):
                p = dict(zip(H1, r))
                puhid = str(p.get('UHID') or '').strip().upper()
                pname = str(p.get('PatientName') or '').strip()
                pmobile = str(p.get('Mobile') or '').strip()
                if uhid and puhid != uhid:
                    continue
                if name and name not in pname.casefold():
                    continue
                if mobile and pmobile != mobile:
                    continue
                p['Age'] = _age_as_of_registration(p.get('Age'), p.get('Reg Date'))
                results.append(p)
        finally:
            wb.close()
    return results
def visits(u):
 with LOCK:
  wb=load_workbook(FILE,read_only=True);a=[]
  for r in wb[S2].iter_rows(min_row=2,values_only=True):
   if str(r[0] or '').strip().upper()==u.upper():a.append({'Doctor Name':r[1],'Review Date':r[2]})
  wb.close()
 a.sort(key=lambda x:x['Review Date'] or datetime.min,reverse=True);return a
def last_consultation(u, doctor=None):
    """Return the most recent Consultation billing date for a patient, optionally limited to one doctor."""
    u = clean(u).upper()
    latest = None
    latest_doctor = ''
    with LOCK:
        wb = load_workbook(FILE, read_only=True)
        try:
            for r in wb[S5].iter_rows(min_row=2, values_only=True):
                if not r:
                    continue
                row = dict(zip(H5, r))
                if str(row.get('UHID') or '').strip().upper() != u:
                    continue
                if clean(row.get('Item')).casefold() != 'consultation':
                    continue
                # When a doctor is supplied, ONLY consultations with that exact
                # doctor (ignoring case/extra surrounding whitespace) count.
                # A consultation with another doctor must never trigger Review.
                row_doctor = clean(row.get('Doctor Name'))
                if doctor and row_doctor.casefold() != clean(doctor).casefold():
                    continue
                dt = row.get('Bill Date')
                if isinstance(dt, datetime):
                    candidate = dt
                else:
                    try:
                        candidate = datetime.fromisoformat(str(dt).strip())
                    except Exception:
                        try:
                            candidate = datetime.strptime(str(dt).strip(), '%d-%m-%Y %H:%M:%S')
                        except Exception:
                            continue
                if latest is None or candidate > latest:
                    latest = candidate
                    latest_doctor = clean(row.get('Doctor Name'))
        finally:
            wb.close()
    return latest, latest_doctor

@app.get('/billing/consultation-check')
def consultation_check():
    u = clean(request.args.get('uhid')).upper()
    doctor = clean(request.args.get('doctor'))
    if not re.fullmatch(r'AMC\d+', u):
        return {'ok': False, 'message': 'Please select a valid patient.'}, 400
    p = patient(u)
    if not p:
        return {'ok': False, 'message': 'Patient not found.'}, 404
    settings = app_settings()
    if not settings['ENABLE_CONSULTATION_REVIEW_LOGIC']:
        return {'ok': True, 'logic_enabled': False, 'has_last_consultation': False,
                'requires_review': False, 'review_free': False,
                'review_max_days': settings['REVIEW_MAX_DAYS'],
                'message': 'Consultation & Review date logic is disabled in Other settings. Consultation and Review are available normally.'}
    latest, latest_doctor = last_consultation(u, doctor)
    today = datetime.now()
    if latest is None:
        return {'ok': True, 'logic_enabled': True, 'has_last_consultation': False, 'requires_review': False, 'message': f'No previous consultation found for {p.get("PatientName", "this patient")}. Doctor selected: {doctor or "Not selected"}.'}
    # Review eligibility is based ONLY on calendar-day difference, not elapsed hours.
    # Example: Sep 26 -> Sep 28 is 2 days regardless of the consultation time.
    calendar_days = (today.date() - latest.date()).days
    days = max(0, calendar_days)
    requires_review = calendar_days >= 0 and calendar_days <= settings['REVIEW_MAX_DAYS']
    if requires_review:
        message = (f'Last consultation: {latest.strftime("%d-%m-%Y %H:%M")} '
                   f'(Doctor: {latest_doctor or "Not recorded"}).\n\n'
                   f'{days} day(s) have passed since the last consultation. '
                   f"Review is free for this patient with this doctor because the last consultation was within {settings['REVIEW_MAX_DAYS']} days.")
    elif days <= 7:
        message = (f'Last consultation: {latest.strftime("%d-%m-%Y %H:%M")} '
                   f'(Doctor: {latest_doctor or "Not recorded"}).\n\n'
                   f'Only {days} day(s) have passed. Follow-up Consultation within 7 days is free.')
    else:
        message = (f'Last consultation: {latest.strftime("%d-%m-%Y %H:%M")} '
                   f'(Doctor: {latest_doctor or "Not recorded"}).\n\n'
                   f'{days} day(s) have passed since the last consultation.')
    return {'ok': True, 'has_last_consultation': True, 'requires_review': requires_review,
            'review_free': requires_review, 'last_consultation': latest.strftime('%d-%m-%Y %H:%M:%S'),
            'days': days, 'review_max_days': settings['REVIEW_MAX_DAYS'], 'message': message}

def patient_bills(u):
    """This patient's billing history: one row per Bill No (Bill Date, Bill Number,
    UHID, Patient Name, Bill Amount), most recent bill first and the first visit last.
    """
    u = u.upper()
    with LOCK:
        wb = load_workbook(FILE, read_only=True)
        grouped = {}
        try:
            for r in wb[S5].iter_rows(min_row=2, values_only=True):
                if not r or not r[0]:
                    continue
                row = dict(zip(H5, r))
                if str(row.get('UHID') or '').strip().upper() != u:
                    continue
                bill_no = str(row.get('Bill No') or '').strip()
                # Inpatient billing entries are summary-only and deliberately have no bill number.
                # Patient Bill History must show only numbered outpatient bills.
                if not bill_no:
                    continue
                if bill_no not in grouped:
                    stored_final = row.get('Final Amount')
                    grouped[bill_no] = {
                        'Bill No': bill_no,
                        'Bill Date': row.get('Bill Date'),
                        'UHID': row.get('UHID'),
                        'Patient Name': row.get('Patient Name'),
                        'Amount': float(stored_final) if stored_final not in (None, '') else 0.0,
                        'Status': str(row.get('Status') or 'Active').strip(),
                    }
        finally:
            wb.close()
    rows = list(grouped.values())
    rows.sort(key=lambda x: x['Bill Date'] or datetime.min, reverse=True)
    return rows
def errmsg(e):
    msg = str(e).lower()
    if isinstance(e, PermissionError) or any(x in msg for x in ('permission','access','lock','being used','used by another process','read-only','denied')):
        return 'The Excel file is currently open or read-only. Please close Excel and try again.'
    # During local troubleshooting, expose the actual exception so Windows/openpyxl
    # issues are identifiable instead of hiding the cause behind a generic message.
    return f'Unable to update the Excel file: {type(e).__name__}: {e}'

@app.context_processor
def ctx():return {'app_title':'Hospital Management System'}
@app.route('/')
def index():
 # Dashboard is the first page when the application starts.
 return redirect(url_for('dashboard'))

@app.route('/new-patient')
def new_patient():
 return render_template('index.html', doctors=doctors(), next_uhid=next_id(), form={})
@app.post('/register')
def register():
 f=request.form;errors=[];referral_raw=clean(f.get('referral_name'));r,e=text(referral_raw,'Referal Name') if referral_raw else ('',None);errors += [e] if e else [];p,e=text(f.get('patient_name'),'Patient Name',120);errors += [e] if e else [];city,e=text(f.get('city'),'City/Town');errors += [e] if e else []
 patient_type=clean(f.get('patient_type'));op='OTHERS';gen=clean(f.get('gender'));mob=clean(f.get('mobile'));age=clean(f.get('age'));remarks=clean(f.get('remarks'))
 if patient_type not in TYPES:errors.append('Please select a valid Type: Outpatient or Other.')
 if gen not in GEND:errors.append('Please select a valid Gender.')
 if not MOBILE.fullmatch(mob):errors.append('Please enter a valid 10-digit Indian mobile number.')
 if not re.fullmatch(r'\d+',age or '') or not 0<=int(age or -1)<=120:errors.append('Age must be a whole number between 0 and 120.')
 if len(remarks)>250:errors.append('Remarks cannot exceed 250 characters.')
 if errors:
  for x in errors:flash(x,'error')
  return render_template('index.html',doctors=doctors(),next_uhid=next_id(),form=f)
 with LOCK:
  try:
   wb=load_workbook(FILE);ws=wb[S1];used={str(c.value).strip().upper() for c in ws['E'][1:] if c.value};nums=[int(x[3:]) for x in used if re.fullmatch(r'AMC\d+',x)];u=f'AMC{max(nums,default=0)+1}';now=datetime.now();ws.append(['',r,op,now,u,p,mob,int(age),gen,city,patient_type,remarks]);ws.cell(ws.max_row,4).number_format='dd-mm-yyyy hh:mm:ss';save_workbook(wb);wb.close();flash(f'Patient registered successfully. UHID: {u}','success');return redirect(url_for('new_patient'))
  except Exception as ex:
   try:wb.close()
   except:pass
   flash(errmsg(ex),'error');return render_template('index.html',doctors=doctors(),next_uhid=next_id(),form=f)
@app.route('/review',methods=['GET','POST'])
def review():
    u = clean(request.form.get('uhid') if request.method == 'POST' else request.args.get('uhid')).upper()
    name = clean(request.form.get('patient_name') if request.method == 'POST' else request.args.get('patient_name'))
    mobile = clean(request.form.get('mobile') if request.method == 'POST' else request.args.get('mobile'))
    p = None
    bills = []
    results = []

    if u or name or mobile:
        if u and not re.fullmatch(r'AMC\d+', u):
            flash('Please enter a valid UHID such as AMC25.','error')
        elif mobile and not MOBILE.fullmatch(mobile):
            flash('Please enter a valid 10-digit Indian mobile number.','error')
        else:
            results = search_patients(u, name, mobile)
            if not results:
                flash('No patient found. Please check the UHID, Patient Name or Mobile number.','error')
            elif len(results) == 1:
                p = results[0]
                u = str(p['UHID']).strip().upper()
                bills = patient_bills(u)
    return render_template('review.html', patient=p, bills=bills,
                           search_results=results, searched_uhid=u, searched_name=name,
                           searched_mobile=mobile)
@app.route('/revisit', methods=['GET','POST'])
def legacy_revisit():
    return redirect(url_for('review', **request.args))

@app.post('/save-revisit')
def legacy_save_revisit():
    return redirect(url_for('review'))

@app.route('/doctor-master',methods=['GET','POST'])
def master():
 if request.method=='POST':
  d,e=text(request.form.get('doctor_name'),'Doctor Name')
  if e:flash(e,'error')
  else:
   with LOCK:
    try:
     wb=load_workbook(FILE);ws=wb[S3];a=[clean(c.value) for c in ws['A'][1:] if c.value]
     if any(x.casefold()==d.casefold() for x in a):flash('Doctor already exists.','error')
     else:ws.append([d]);save_workbook(wb);flash('Doctor added successfully.','success')
     wb.close()
    except Exception as ex:
     try:wb.close()
     except:pass
     flash(errmsg(ex),'error')
  return redirect(url_for('master'))
 return render_template('doctor_master.html',doctors=doctors())
@app.post('/doctor-master/edit')
def edit_doctor():
 d_original=clean(request.form.get('original_doctor_name'))
 d,e=text(request.form.get('doctor_name'),'Doctor Name')
 if e:
  flash(e,'error')
  return redirect(url_for('master'))
 if not d_original:
  flash('Original doctor name was not supplied.','error')
  return redirect(url_for('master'))
 with LOCK:
  wb=None
  try:
   wb=load_workbook(FILE);ws=wb[S3];target_row=None;duplicate=False
   for i in range(2,ws.max_row+1):
    existing=clean(ws.cell(i,1).value)
    if existing.casefold()==d_original.casefold():
     target_row=i
    elif existing and existing.casefold()==d.casefold():
     duplicate=True
   if target_row is None:
    flash('The doctor could not be found.','error')
   elif duplicate:
    flash('Another doctor with the same name already exists.','error')
   else:
    ws.cell(target_row,1).value=d
    save_workbook(wb)
    flash('Doctor name updated successfully. Historical patient and review records were preserved.','success')
  except Exception as ex:
   flash(errmsg(ex),'error')
  finally:
   if wb is not None:
    wb.close()
 return redirect(url_for('master'))

@app.post('/doctor-master/delete')
def delete_doctor():
 d=clean(request.form.get('doctor_name'))
 with LOCK:
  try:
   wb=load_workbook(FILE);ws=wb[S3]
   for i in range(ws.max_row,1,-1):
    if clean(ws.cell(i,1).value).casefold()==d.casefold():ws.delete_rows(i,1);break
   save_workbook(wb);wb.close();flash('Doctor deleted from the Doctor Master list. Historical records were preserved.','success')
  except Exception as ex:
   try:wb.close()
   except:pass
   flash(errmsg(ex),'error')
 return redirect(url_for('master'))
@app.route('/category-master', methods=['GET', 'POST'])
def category_master():
    if request.method == 'POST':
        category, e = text(request.form.get('category'), 'Category', 100)
        if e:
            flash(e, 'error')
        else:
            with LOCK:
                wb = None
                try:
                    wb = load_workbook(FILE); ws = wb[S6]
                    existing = [clean(c.value) for c in ws['A'][1:] if clean(c.value)]
                    if any(x.casefold() == category.casefold() for x in existing):
                        flash('Category already exists.', 'error')
                    else:
                        ws.append([category]); save_workbook(wb)
                        flash('Category added successfully.', 'success')
                except Exception as ex:
                    flash(errmsg(ex), 'error')
                finally:
                    if wb is not None: wb.close()
        return redirect(url_for('category_master'))
    return render_template('category_master.html', categories=categories())

@app.post('/category-master/edit')
def edit_category():
    original = clean(request.form.get('original_category'))
    category, e = text(request.form.get('category'), 'Category', 100)
    if e:
        flash(e, 'error'); return redirect(url_for('category_master'))
    if not original:
        flash('Original category was not supplied.', 'error'); return redirect(url_for('category_master'))
    with LOCK:
        wb = None
        try:
            wb = load_workbook(FILE); ws = wb[S6]
            target = None; duplicate = False
            for i in range(2, ws.max_row + 1):
                existing = clean(ws.cell(i,1).value)
                if existing.casefold() == original.casefold(): target = i
                elif existing and existing.casefold() == category.casefold(): duplicate = True
            if target is None:
                flash('The category could not be found.', 'error')
            elif duplicate:
                flash('Another category with the same name already exists.', 'error')
            else:
                # Renaming a category also updates Cost/Rate Master so future
                # selections remain consistent with the Category Master.
                ws.cell(target,1).value = category
                ws4 = wb[S4]
                for i in range(2, ws4.max_row + 1):
                    if clean(ws4.cell(i,1).value).casefold() == original.casefold():
                        ws4.cell(i,1).value = category
                save_workbook(wb); flash('Category updated successfully.', 'success')
        except Exception as ex:
            flash(errmsg(ex), 'error')
        finally:
            if wb is not None: wb.close()
    return redirect(url_for('category_master'))

@app.post('/category-master/delete')
def delete_category():
    category = clean(request.form.get('category'))
    with LOCK:
        wb = None
        try:
            wb = load_workbook(FILE); ws = wb[S6]
            used = any(clean(ws4row[0]).casefold() == category.casefold()
                       for ws4row in wb[S4].iter_rows(min_row=2, max_col=1, values_only=True)
                       if ws4row and clean(ws4row[0]))
            if used:
                flash('This category is currently used by one or more Cost/Rate items. Remove or change those items first.', 'error')
            else:
                for i in range(ws.max_row, 1, -1):
                    if clean(ws.cell(i,1).value).casefold() == category.casefold():
                        ws.delete_rows(i,1); break
                save_workbook(wb); flash('Category deleted successfully.', 'success')
        except Exception as ex:
            flash(errmsg(ex), 'error')
        finally:
            if wb is not None: wb.close()
    return redirect(url_for('category_master'))


# ===================== TEST NAME MASTER =====================
def test_master_source_rows():
    """Read the supplied normalized diagnostic-test workbook bundled with the app."""
    rows=[]
    try:
        source_wb=load_workbook(TEST_SOURCE_FILE, read_only=True, data_only=True)
        try:
            ws=source_wb['Diagnostic_Tests_Normalized']
            for raw in ws.iter_rows(min_row=2, values_only=True):
                if not raw or not any(v is not None for v in raw):
                    continue
                vals=list(raw[:len(H12)])
                vals += [None]*max(0,len(H12)-len(vals))
                rows.append(vals)
        finally:
            source_wb.close()
    except Exception:
        pass
    return rows

def test_master_options():
    options={field:[] for field in H12}
    seen={field:set() for field in H12}
    for row in test_master_source_rows():
        for i,field in enumerate(H12):
            value=row[i]
            if value is None:
                continue
            if isinstance(value,float) and value.is_integer():
                value=int(value)
            display=str(value).strip()
            if not display or display.casefold() in seen[field]:
                continue
            seen[field].add(display.casefold())
            options[field].append(display)
    return options

def ensure_test_master_sheet(wb):
    """Return the Lab Master worksheet, recreating it safely if it is missing."""
    if S12 not in wb.sheetnames:
        ws = wb.create_sheet(S12)
        for col, heading in enumerate(H12, 1):
            ws.cell(1, col).value = heading
        return ws
    ws = wb[S12]
    if ws.max_row == 1 and all(ws.cell(1, c).value is None for c in range(1, len(H12) + 1)):
        for col, heading in enumerate(H12, 1):
            ws.cell(1, col).value = heading
    return ws

def test_name_rows():
    rows=[]
    try:
        with LOCK:
            wb=load_workbook(FILE, read_only=True, data_only=True)
            try:
                if S12 in wb.sheetnames:
                    for raw in wb[S12].iter_rows(min_row=2, values_only=True):
                        if raw and any(v is not None for v in raw):
                            vals=list(raw[:len(H12)])+[None]*max(0,len(H12)-len(raw))
                            rows.append(dict(zip(H12,vals)))
            finally:
                wb.close()
    except Exception:
        pass
    return rows

@app.route('/test-name-master', methods=['GET','POST'])
def test_name_master():
    if request.method=='POST':
        try:
            selected={i:clean(request.form.get('field_'+str(i))) for i in range(1,len(SOURCE_H12))}
            share_type=clean(request.form.get('share_type'))
            if share_type not in ('Cash','Percentage'):
                raise ValueError('Please select Share Type as Cash or Percentage.')
            try:
                doctor_share=float(request.form.get('doctor_share',''))
            except Exception:
                raise ValueError('Doctor Share must be numeric.')
            if doctor_share < 0:
                raise ValueError('Doctor Share cannot be negative.')
            source_rows=test_master_source_rows()
            def source_norm(value):
                if value is None: return ''
                if isinstance(value, float) and value.is_integer(): value=int(value)
                return str(value).strip()
            matched=[]
            for source_row in source_rows:
                if all(source_norm(source_row[i])==selected[i] for i in range(1,len(SOURCE_H12))):
                    matched.append(source_row)
            if not matched:
                raise ValueError('Please select values that belong to the selected Department and Lab.')
            source=matched[0]
            total_amount=float(source[7] or 0)
            if share_type=='Percentage':
                if doctor_share > 100:
                    raise ValueError('Doctor Share percentage cannot exceed 100.')
                doctor_amount=total_amount*doctor_share/100
            else:
                if doctor_share > total_amount:
                    raise ValueError('Doctor Share cannot exceed Total Amount.')
                doctor_amount=doctor_share
            hospital_share=round(total_amount-doctor_amount,2)
            vals=[source_norm(source[i]) for i in range(len(SOURCE_H12))]
            vals[6]=int(float(vals[6])) if vals[6] else vals[6]
            vals[7]=total_amount
            vals += [share_type, doctor_share, hospital_share]
            with LOCK:
                wb=load_workbook(FILE)
                try:
                    ws=ensure_test_master_sheet(wb)
                    def norm(value, col_index):
                        if value is None: return ''
                        if col_index in (6,7,13,14,15):
                            try:
                                number=float(value)
                                return str(int(number)) if number.is_integer() else str(number)
                            except Exception: pass
                        return str(value).strip()
                    submitted=tuple(norm(v,i) for i,v in enumerate(vals))
                    existing={tuple(norm(ws.cell(r,c).value,c-1) for c in range(1,len(H12)+1)) for r in range(2,ws.max_row+1)}
                    if submitted in existing:
                        raise ValueError('This exact Lab entry already exists.')
                    ws.append(vals)
                    save_workbook(wb)
                finally:
                    wb.close()
            flash('Lab entry added successfully.','success')
        except Exception as ex:
            flash(errmsg(ex),'error')
        return redirect(url_for('test_name_master'))
    visible_fields=H12[1:]
    return render_template('test_name_master.html', tests=test_name_rows(), fields=H12,
                           source_fields=SOURCE_H12, visible_fields=visible_fields,
                           field_indices=list(range(1,len(SOURCE_H12))),
                           options=test_master_options(), source_rows=test_master_source_rows())

@app.post('/test-name-master/delete')
def delete_test_name():
    vals=[clean(request.form.get('field_'+str(i))) for i in range(len(H12))]
    with LOCK:
        wb=load_workbook(FILE)
        try:
            ws=ensure_test_master_sheet(wb)
            for r in range(ws.max_row,1,-1):
                current=[]
                for c in range(1,len(H12)+1):
                    value=ws.cell(r,c).value
                    if value is None: current.append('')
                    elif c-1 in (6,7,13,14,15):
                        try:
                            number=float(value); current.append(str(int(number)) if number.is_integer() else str(number))
                        except Exception: current.append(str(value).strip())
                    else: current.append(str(value).strip())
                # Compare numeric columns in normalized string form.
                if current==vals:
                    ws.delete_rows(r,1)
                    break
            save_workbook(wb)
        finally:
            wb.close()
    flash('Diagnostic test entry deleted.','success')
    return redirect(url_for('test_name_master'))

def _lab_norm_cell(value, col_index):
    """Normalise a Lab Master cell so rows can be matched against submitted form values."""
    if value is None: return ''
    if col_index in (6,7,13,14,15):
        try:
            number=float(value)
            return str(int(number)) if number.is_integer() else str(number)
        except Exception:
            pass
    return str(value).strip()

def _lab_find_row(ws, vals):
    for r in range(ws.max_row,1,-1):
        if [_lab_norm_cell(ws.cell(r,c).value,c-1) for c in range(1,len(H12)+1)]==vals:
            return r
    return None

def _lab_edit_page(vals, entered=None):
    entry=dict(zip(H12,entered if entered is not None else vals))
    return render_template('test_name_edit.html', entry=entry, vals=vals, fields=H12,
                           source_fields=SOURCE_H12, options=test_master_options())

@app.post('/test-name-master/edit')
def edit_test_name():
    """Edit every field of an existing Lab entry (Hospital Share is recalculated)."""
    vals=[clean(request.form.get('field_'+str(i))) for i in range(len(H12))]   # original row, used to find it
    if clean(request.form.get('action'))!='save':
        return _lab_edit_page(vals)
    entered=[clean(request.form.get('new_'+str(i))) for i in range(len(SOURCE_H12))]
    entered+=[clean(request.form.get('share_type')),clean(request.form.get('doctor_share')),'']
    try:
        for idx,label in ((1,'Department'),(2,'Test Name')):
            if not entered[idx]: raise ValueError(label+' is required.')
        try: total_amount=float(entered[7])
        except Exception: raise ValueError('Total Amount must be numeric.')
        if total_amount<0: raise ValueError('Total Amount cannot be negative.')
        share_type=entered[12]
        if share_type not in ('Cash','Percentage'):
            raise ValueError('Please select Share Type as Cash or Percentage.')
        try: doctor_share=float(entered[13])
        except Exception: raise ValueError('Doctor Share must be numeric.')
        if doctor_share<0: raise ValueError('Doctor Share cannot be negative.')
        if share_type=='Percentage':
            if doctor_share>100: raise ValueError('Doctor Share percentage cannot exceed 100.')
            doctor_amount=total_amount*doctor_share/100
        else:
            if doctor_share>total_amount: raise ValueError('Doctor Share cannot exceed Total Amount.')
            doctor_amount=doctor_share
        hospital_share=round(total_amount-doctor_amount,2)
        new_vals=list(entered[:len(SOURCE_H12)])
        # Keep numeric columns numeric (TAT when numeric, Price, shares), everything else text.
        try:
            tat=float(new_vals[6]); new_vals[6]=int(tat) if tat.is_integer() else tat
        except Exception: pass
        new_vals[7]=int(total_amount) if float(total_amount).is_integer() else total_amount
        new_vals+= [share_type,doctor_share,hospital_share]
        with LOCK:
            wb=load_workbook(FILE)
            try:
                ws=ensure_test_master_sheet(wb)
                row=_lab_find_row(ws,vals)
                if row is None:
                    raise ValueError('Lab entry was not found. It may have been changed or deleted.')
                submitted=[_lab_norm_cell(v,i) for i,v in enumerate(new_vals)]
                for r in range(2,ws.max_row+1):
                    if r!=row and [_lab_norm_cell(ws.cell(r,c).value,c-1) for c in range(1,len(H12)+1)]==submitted:
                        raise ValueError('This exact Lab entry already exists.')
                for c,v in enumerate(new_vals,1):
                    ws.cell(row,c).value=v
                save_workbook(wb)
            finally:
                wb.close()
        flash('Lab entry updated successfully.','success')
        return redirect(url_for('test_name_master'))
    except Exception as ex:
        flash(errmsg(ex),'error')
        return redirect(url_for('test_name_master'))

# ===================== ITEM MASTER =====================
def item_master_rows():
    items = []
    with LOCK:
        wb = load_workbook(FILE, read_only=True, data_only=True)
        try:
            if S13 in wb.sheetnames:
                for row in wb[S13].iter_rows(min_row=2, values_only=True):
                    if row and row[0] is not None and clean(str(row[0])):
                        items.append(clean(str(row[0])))
        finally:
            wb.close()
    return items

@app.route('/item-master', methods=['GET', 'POST'])
def item_master():
    if request.method == 'POST':
        item = clean(request.form.get('item'))
        if not item:
            flash('Item is required.', 'error')
        elif len(item) > 150:
            flash('Item must be 150 characters or fewer.', 'error')
        else:
            with LOCK:
                wb = None
                try:
                    wb = load_workbook(FILE)
                    if S13 not in wb.sheetnames:
                        ws = wb.create_sheet(S13)
                        ws.cell(1, 1).value = 'Item'
                    else:
                        ws = wb[S13]
                        if ws.cell(1, 1).value != 'Item':
                            ws.cell(1, 1).value = 'Item'
                    existing = [clean(str(r[0])) for r in ws.iter_rows(min_row=2, max_col=1, values_only=True) if r and r[0] is not None]
                    if any(value.casefold() == item.casefold() for value in existing):
                        flash('This Item already exists.', 'error')
                    else:
                        ws.append([item])
                        save_workbook(wb)
                        flash('Item added successfully.', 'success')
                except Exception as ex:
                    flash(errmsg(ex), 'error')
                finally:
                    if wb is not None:
                        wb.close()
        return redirect(url_for('item_master'))
    return render_template('item_master.html', items=item_master_rows())

@app.post('/item-master/delete')
def delete_item_master():
    item = clean(request.form.get('item'))
    with LOCK:
        wb = None
        try:
            wb = load_workbook(FILE)
            if S13 not in wb.sheetnames:
                raise ValueError('Item Master worksheet is missing.')
            ws = wb[S13]
            for row_num in range(ws.max_row, 1, -1):
                value = clean(str(ws.cell(row_num, 1).value or ''))
                if value.casefold() == item.casefold():
                    ws.delete_rows(row_num, 1)
                    save_workbook(wb)
                    flash('Item deleted successfully.', 'success')
                    break
        except Exception as ex:
            flash(errmsg(ex), 'error')
        finally:
            if wb is not None:
                wb.close()
    return redirect(url_for('item_master'))


@app.post('/item-master/edit')
def edit_item_master():
    original = clean(request.form.get('original_item'))
    item = clean(request.form.get('item'))
    if not original:
        flash('Original item was not supplied.', 'error'); return redirect(url_for('item_master'))
    if not item:
        flash('Item is required.', 'error'); return redirect(url_for('item_master'))
    if len(item) > 150:
        flash('Item must be 150 characters or fewer.', 'error'); return redirect(url_for('item_master'))
    with LOCK:
        wb = None
        try:
            wb = load_workbook(FILE)
            if S13 not in wb.sheetnames:
                raise ValueError('Item Master worksheet is missing.')
            ws = wb[S13]
            target = None; duplicate = False
            for i in range(2, ws.max_row + 1):
                existing = clean(str(ws.cell(i, 1).value or ''))
                if existing.casefold() == original.casefold(): target = i
                elif existing and existing.casefold() == item.casefold(): duplicate = True
            if target is None:
                flash('The item could not be found.', 'error')
            elif duplicate:
                flash('Another item with the same name already exists.', 'error')
            else:
                ws.cell(target, 1).value = item
                # Keep Cost/Rate Master consistent with the renamed item.
                if S4 in wb.sheetnames:
                    ws4 = wb[S4]
                    for i in range(2, ws4.max_row + 1):
                        if clean(str(ws4.cell(i, 2).value or '')).casefold() == original.casefold():
                            ws4.cell(i, 2).value = item
                save_workbook(wb)
                flash('Item updated successfully. Historical bills were preserved.', 'success')
        except Exception as ex:
            flash(errmsg(ex), 'error')
        finally:
            if wb is not None:
                wb.close()
    return redirect(url_for('item_master'))


# ===================== WARD MASTER (Sheet8) =====================
# Excel layout: one row per bed -> Ward Name | Count | Room Number | Cost
# Count (number of beds) and Cost are repeated on every bed row of the ward.
WARDRE = re.compile(r"^[A-Za-z0-9][A-Za-z0-9 .,'()/&\-]*$")
ROOMRE = re.compile(r"^[A-Za-z0-9][A-Za-z0-9 /\-]*$")
MAX_BEDS = 100

def wards():
    """Return wards grouped from Sheet8, preserving the order of first appearance."""
    with LOCK:
        wb = load_workbook(FILE, read_only=True)
        try:
            if S8 not in wb.sheetnames:
                return []
            grouped = {}
            for r in wb[S8].iter_rows(min_row=2, values_only=True):
                name = clean(str(r[0])) if r and r[0] is not None else ''
                if not name:
                    continue
                key = name.casefold()
                try: cost = int(float(r[3] or 0))
                except Exception: cost = 0
                g = grouped.setdefault(key, {'name': name, 'cost': cost, 'rooms': []})
                g['rooms'].append(clean(str(r[2])).upper() if r[2] is not None else '')
            out = list(grouped.values())
            for g in out: g['count'] = len(g['rooms'])
            return out
        finally:
            wb.close()

def _parse_ward_form():
    """Validate the ward form. Returns (name, cost, rooms, error)."""
    name = clean(request.form.get('ward_name'))
    if not name: return None, None, None, 'Ward Name is required.'
    if len(name) < 2: return None, None, None, 'Ward Name must contain at least 2 characters.'
    if len(name) > 100: return None, None, None, 'Ward Name is too long.'
    if not WARDRE.fullmatch(name): return None, None, None, 'Ward Name contains invalid characters.'
    count_raw = clean(request.form.get('count'))
    if not count_raw.isdigit(): return None, None, None, 'Count must be a whole number (no decimals).'
    count = int(count_raw)
    if count < 1: return None, None, None, 'Count must be at least 1.'
    if count > MAX_BEDS: return None, None, None, f'Count cannot be more than {MAX_BEDS}.'
    cost_raw = clean(request.form.get('cost'))
    if not cost_raw.isdigit(): return None, None, None, 'Cost must be a whole amount (no decimals).'
    cost = int(cost_raw)
    if cost < 1: return None, None, None, 'Cost must be greater than zero.'
    if cost > 999999999: return None, None, None, 'Cost is too large.'
    rooms = [clean(x).upper() for x in request.form.getlist('room_number')]
    if len(rooms) != count: return None, None, None, 'Please enter a Room Number for every bed.'
    for i, rm in enumerate(rooms, 1):
        if not rm: return None, None, None, f'Room Number is required for bed {i}.'
        if len(rm) > 5: return None, None, None, f'Room Number for bed {i} is too long (maximum 5 characters).'
        if not ROOMRE.fullmatch(rm): return None, None, None, f'Room Number for bed {i} contains invalid characters.'
    seen = set()
    for rm in rooms:
        if rm.casefold() in seen:
            return None, None, None, f'Room Number "{rm}" is entered more than once. Each bed must have a unique Room Number.'
        seen.add(rm.casefold())
    return name, cost, rooms, None

def _ward_rows(ws):
    """Map ward name (casefold) -> list of worksheet row numbers."""
    m = {}
    for i in range(2, ws.max_row + 1):
        n = clean(str(ws.cell(i,1).value)) if ws.cell(i,1).value is not None else ''
        if n: m.setdefault(n.casefold(), []).append(i)
    return m

def _style_ward_rows(ws, first, n):
    for i in range(first, first + n):
        ws.cell(i,2).number_format = '0'; ws.cell(i,4).number_format = '0'

@app.route('/master-ward', methods=['GET', 'POST'])
@app.route('/ward-master', methods=['GET', 'POST'])
def ward_master():
    if request.method == 'POST':
        name, cost, rooms, e = _parse_ward_form()
        if e:
            flash(e, 'error')
        else:
            with LOCK:
                wb = None
                try:
                    wb = load_workbook(FILE); ws = wb[S8]
                    if name.casefold() in _ward_rows(ws):
                        flash('Ward already exists.', 'error')
                    else:
                        start = ws.max_row + 1
                        for rm in rooms: ws.append([name, len(rooms), rm, cost])
                        _style_ward_rows(ws, start, len(rooms))
                        ws.auto_filter.ref = ws.dimensions
                        save_workbook(wb); flash('Ward added successfully.', 'success')
                except Exception as ex:
                    flash(errmsg(ex), 'error')
                finally:
                    if wb is not None: wb.close()
        return redirect(url_for('ward_master'))
    return render_template('ward_master.html', wards=wards(), max_beds=MAX_BEDS)

@app.post('/ward-master/edit')
def edit_ward():
    original = clean(request.form.get('original_ward'))
    name, cost, rooms, e = _parse_ward_form()
    if e:
        flash(e, 'error'); return redirect(url_for('ward_master'))
    if not original:
        flash('Original ward was not supplied.', 'error'); return redirect(url_for('ward_master'))
    with LOCK:
        wb = None
        try:
            wb = load_workbook(FILE); ws = wb[S8]
            m = _ward_rows(ws)
            if original.casefold() not in m:
                flash('The ward could not be found.', 'error')
            elif name.casefold() != original.casefold() and name.casefold() in m:
                flash('Another ward with the same name already exists.', 'error')
            else:
                old = m[original.casefold()]
                first = old[0]
                for i in sorted(old, reverse=True): ws.delete_rows(i, 1)
                ws.insert_rows(first, len(rooms))
                for k, rm in enumerate(rooms):
                    for col, val in enumerate([name, len(rooms), rm, cost], 1):
                        ws.cell(first + k, col).value = val
                _style_ward_rows(ws, first, len(rooms))
                ws.auto_filter.ref = ws.dimensions
                save_workbook(wb); flash('Ward updated successfully.', 'success')
        except Exception as ex:
            flash(errmsg(ex), 'error')
        finally:
            if wb is not None: wb.close()
    return redirect(url_for('ward_master'))

@app.post('/ward-master/delete')
def delete_ward():
    name = clean(request.form.get('ward_name'))
    with LOCK:
        wb = None
        try:
            wb = load_workbook(FILE); ws = wb[S8]
            rows = _ward_rows(ws).get(name.casefold(), [])
            if not rows:
                flash('The ward could not be found.', 'error')
            else:
                for i in sorted(rows, reverse=True): ws.delete_rows(i, 1)
                save_workbook(wb); flash('Ward deleted successfully.', 'success')
        except Exception as ex:
            flash(errmsg(ex), 'error')
        finally:
            if wb is not None: wb.close()
    return redirect(url_for('ward_master'))
# ================================================================

# ===================== ALLOTMENT =====================
# Sheet9 is the ONLY allotment storage sheet. Every allotment/change creates a NEW row.
# An open row has a blank Discharge Date; discharge closes that row without deleting it.
def admission_patients():
    """Return unique patients who have at least one Admission billing item and are currently IP."""
    patients = {}
    with LOCK:
        wb = load_workbook(FILE, read_only=True)
        try:
            ws = wb[S5]
            for r in ws.iter_rows(min_row=2, values_only=True):
                if not r: continue
                item = clean(r[5] if len(r) > 5 else '').casefold()
                uhid = clean(r[2] if len(r) > 2 else '').upper()
                name = clean(r[3] if len(r) > 3 else '')
                if item == 'admission' and uhid and name:
                    patients[uhid] = {'UHID': uhid, 'Patient Name': name}
        finally:
            wb.close()
    return [p for u,p in patients.items() if patient_admission_type(u) == 'IP']

def _sheet9_rows(include_closed=True):
    rows=[]
    with LOCK:
        wb=load_workbook(FILE, read_only=True)
        try:
            if S9 not in wb.sheetnames: return rows
            for r in wb[S9].iter_rows(min_row=2, values_only=True):
                if not r or not r[0]: continue
                rows.append({'UHID':clean(r[0]).upper(),'Patient Name':clean(r[1]),'Ward Name':clean(r[2]),
                             'Room Number':clean(r[3]),'Cost':int(float(r[4] or 0)),'Remarks':clean(r[5]),
                             'Allotment Date':r[6], 'Discharge Date':r[7] if len(r)>7 else None})
        finally: wb.close()
    if not include_closed:
        rows=[r for r in rows if not r['Discharge Date']]
    rows.sort(key=lambda x: x['Allotment Date'] if x['Allotment Date'] else datetime.min, reverse=True)
    return rows

def allotment_rows():
    """Return only currently open allotments from Sheet9, one latest open row per patient."""
    rows=_sheet9_rows(include_closed=False)
    latest={}
    for r in rows:
        latest.setdefault(r['UHID'], r)
    return list(latest.values())

def _history_datetime(value):
    """Normalize Excel/text timestamps for stable sorting and template formatting."""
    if isinstance(value, datetime):
        return value
    if isinstance(value, date):
        return datetime.combine(value, datetime.min.time())
    if isinstance(value, str):
        value = value.strip()
        for fmt in ('%d-%m-%Y %H:%M:%S', '%Y-%m-%d %H:%M:%S', '%d-%m-%Y', '%Y-%m-%d'):
            try:
                return datetime.strptime(value, fmt)
            except ValueError:
                continue
    return None

def allotment_history_rows():
    """Combine every ward/room allotment with each billed Admission/Discharge event."""
    rows=[]; mobiles={}; names={}
    with LOCK:
        wb=load_workbook(FILE, read_only=True)
        try:
            if S1 in wb.sheetnames:
                for r in wb[S1].iter_rows(min_row=2, values_only=True):
                    if not r: continue
                    u=clean(r[4] if len(r)>4 else '').upper()
                    if u:
                        mobiles[u]=clean(r[6] if len(r)>6 else '')
                        names[u]=clean(r[5] if len(r)>5 else '')
            if S5 in wb.sheetnames:
                for r in wb[S5].iter_rows(min_row=2, values_only=True):
                    if not r or not (len(r)>2 and r[2]): continue
                    item=clean(r[5] if len(r)>5 else '')
                    if item.casefold() not in {'admission','discharge'}: continue
                    u=clean(r[2]).upper()
                    if not u: continue
                    dt=_history_datetime(r[1] if len(r)>1 else None)
                    doctor=clean(r[6] if len(r)>6 else '')
                    amount=r[10] if len(r)>10 else 0
                    try: cost=int(float(amount or 0))
                    except (TypeError,ValueError): cost=0
                    label=item.title() + (f' ({doctor})' if doctor else '')
                    rows.append({'UHID':u,'Patient Name':clean(r[3] if len(r)>3 else '') or names.get(u,''),
                        'Mobile':mobiles.get(u,''),'Ward Name':label,'Room Number':'-','Cost':cost,'Remarks':'-',
                        'Allotment Date':dt,'Discharge Date':None,'_event_order':0 if item.casefold()=='admission' else 2})
        finally: wb.close()
    for r in _sheet9_rows(include_closed=True):
        r=dict(r)
        r['Mobile']=mobiles.get(r['UHID'],'')
        r['Allotment Date']=_history_datetime(r.get('Allotment Date'))
        r['Discharge Date']=_history_datetime(r.get('Discharge Date'))
        r['Room Number']=r.get('Room Number') or '-'
        r['Remarks']=r.get('Remarks') or '-'
        r['_event_order']=1
        rows.append(r)
    # Chronological event history; Admission precedes room allotments and Discharge follows them at the same time.
    rows.sort(key=lambda x: (x['Allotment Date'] or datetime.min, x.get('_event_order',1), x['UHID']))
    for r in rows: r.pop('_event_order',None)
    return rows

def billing_summary_rows():
    """Ward allotments plus every individual bill item from Admission through Discharge."""
    base_rows = allotment_history_rows()
    # Billing rows must still appear even when no ward has been allotted yet.
    # Keep ward/allotment entries, replacing the old Admission/Discharge-only events
    # with every line item from the Billing sheet for the active/latest admission cycle.
    # Admission/Discharge events from allotment history are dropped here; Admission is re-added
    # from the Billing sheet below, Discharge only supplies the Discharge Date (never a row).
    ward_rows = [dict(r) for r in base_rows if str(r.get('Ward Name', '')).casefold() not in ('admission', 'discharge')
                 and not str(r.get('Ward Name', '')).casefold().startswith('admission (')
                 and not str(r.get('Ward Name', '')).casefold().startswith('discharge')]
    mobile_by_uhid = {str(r.get('UHID','')).upper(): str(r.get('Mobile','') or '') for r in base_rows}
    name_by_uhid = {str(r.get('UHID','')).upper(): str(r.get('Patient Name','') or '') for r in base_rows}
    bill_rows_by_uhid = {}
    with LOCK:
        wb = load_workbook(FILE, read_only=True, data_only=True)
        try:
            if S5 in wb.sheetnames:
                for row_idx, values in enumerate(wb[S5].iter_rows(min_row=2, values_only=True), start=2):
                    if not values or not (len(values) > 2 and values[2]):
                        continue
                    bill = dict(zip(H5, values))
                    # Cancelled bills are retained in Excel for audit history, but excluded
                    # from Billing Summary totals and outstanding-balance calculations.
                    if clean(bill.get('Status')).casefold() == 'cancelled':
                        continue
                    u = clean(bill.get('UHID')).upper()
                    if u:
                        bill_rows_by_uhid.setdefault(u, []).append((row_idx, bill))
        finally:
            wb.close()
    for u, records in bill_rows_by_uhid.items():
        admissions = [(idx, b) for idx, b in records if clean(b.get('Item')).casefold() == 'admission']
        if not admissions:
            continue
        admission_idx, admission = admissions[-1]
        admission_no = clean(admission.get('Bill No'))
        # Include every item in the Admission bill, not just the Admission row.
        start_idx = min((idx for idx, b in records if clean(b.get('Bill No')) == admission_no), default=admission_idx)
        discharges = [(idx, b) for idx, b in records if idx > admission_idx and clean(b.get('Item')).casefold() == 'discharge']
        end_idx = max((idx for idx, b in records if clean(b.get('Bill No')) == clean(discharges[0][1].get('Bill No'))), default=discharges[0][0]) if discharges else None
        cycle = [(idx, b) for idx, b in records if idx >= start_idx and (end_idx is None or idx <= end_idx)]
        for idx, b in cycle:
            item = clean(b.get('Item')) or 'Item'
            # Advance is treated as a payment against the outstanding balance, and
            # Discharge is a status event; neither should create a Billing Summary row.
            if item.casefold() in {'advance', 'discharge'}:
                continue
            doctor = clean(b.get('Doctor Name'))
            label = item + (f' ({doctor})' if doctor else '')
            try:
                amount = float(b.get('Amount') or 0)
            except (TypeError, ValueError):
                amount = 0.0
            dt = _history_datetime(b.get('Bill Date'))
            ward_rows.append({'UHID': u, 'Patient Name': clean(b.get('Patient Name')) or name_by_uhid.get(u, ''),
                'Mobile': clean(b.get('Mobile')) or mobile_by_uhid.get(u, ''), 'Ward Name': label,
                'Room Number': '-', 'Cost': amount, 'Remarks': '-', 'Allotment Date': dt,
                'Discharge Date': None, '_row_type': 'bill', '_Bill No': clean(b.get('Bill No')),
                '_Bill Item': item, '_Bill Row': idx})
    ward_rows.sort(key=lambda r: (_history_datetime(r.get('Allotment Date')) or datetime.min,
                                  0 if r.get('_row_type') == 'bill' and str(r.get('_Bill Item','')).casefold() == 'admission' else 1,
                                  int(r.get('_Bill Row') or 0)))
    return ward_rows

def allotment_options():
    """Return wards with rooms that are not currently occupied by an IP patient."""
    active_rooms=set()
    for r in allotment_rows():
        if r['UHID'] and patient_admission_type(r['UHID'])=='IP':
            active_rooms.add((r['Ward Name'].casefold(), r['Room Number'].casefold()))
    result=[]
    for w in wards():
        rooms=[]
        for rm in w['rooms']:
            if rm and (w['name'].casefold(),rm.casefold()) not in active_rooms:
                rooms.append(rm)
        if rooms:
            result.append({'name':w['name'],'cost':w['cost'],'rooms':rooms})
    return result

@app.route('/allotment', methods=['GET','POST'])
def allotment():
    if request.method=='POST':
        uhid=clean(request.form.get('uhid')).upper()
        ward_name=clean(request.form.get('ward_name'))
        room_number=clean(request.form.get('room_number')).upper()
        remarks=clean(request.form.get('remarks'))
        if not uhid: flash('Please select a patient.','error')
        elif not ward_name: flash('Please select a Ward Name.','error')
        elif not room_number: flash('Please select a Room Number.','error')
        elif len(remarks)>250: flash('Remarks cannot exceed 250 characters.','error')
        else:
            wb=None
            try:
                with LOCK:
                    wb=load_workbook(FILE)
                    ws=wb[S9]
                    admitted={}
                    for r in wb[S5].iter_rows(min_row=2, values_only=True):
                        if clean(r[5] if len(r)>5 else '').casefold()=='admission':
                            uu=clean(r[2] if len(r)>2 else '').upper()
                            if uu: admitted[uu]=clean(r[3] if len(r)>3 else '')
                    if uhid not in admitted: raise ValueError('Selected patient does not have an Admission bill.')
                    if patient_admission_type(uhid)!='IP': raise ValueError('Selected patient is not currently admitted (IP).')
                    ward_match=next((w for w in wards() if w['name'].casefold()==ward_name.casefold()),None)
                    if not ward_match or room_number.casefold() not in {x.casefold() for x in ward_match['rooms']}:
                        raise ValueError('Please select a valid Room Number for the selected Ward.')

                    # Find the patient's latest OPEN Sheet9 row.
                    current_idx=None; current_vals=None
                    for row_idx in range(ws.max_row,1,-1):
                        if clean(ws.cell(row_idx,1).value).upper()==uhid and not ws.cell(row_idx,8).value:
                            current_idx=row_idx
                            current_vals=[ws.cell(row_idx,c).value for c in range(1,9)]
                            break

                    # A room is occupied if another patient's latest open Sheet9 row uses it.
                    for row_idx in range(2,ws.max_row+1):
                        if ws.cell(row_idx,8).value: continue
                        other=clean(ws.cell(row_idx,1).value).upper()
                        if other and other!=uhid and clean(ws.cell(row_idx,2).value) and patient_admission_type(other)=='IP':
                            ow=clean(ws.cell(row_idx,3).value); orm=clean(ws.cell(row_idx,4).value)
                            if ow.casefold()==ward_match['name'].casefold() and orm.casefold()==room_number.casefold():
                                raise ValueError('The selected room is already allotted or is no longer available.')

                    allotment_time=datetime.now()
                    values=[uhid,admitted[uhid],ward_match['name'],room_number,ward_match['cost'],remarks,allotment_time,None]
                    if current_idx:
                        old_ward=clean(current_vals[2]); old_room=clean(current_vals[3])
                        if old_ward.casefold() == ward_match['name'].casefold():
                            raise ValueError('This patient is already allotted to this ward. Select a different ward, or use Edit Room to change only the room number.')
                        # Close the previous stay, then append a completely new Sheet9 row.
                        ws.cell(current_idx,8).value=allotment_time
                        ws.cell(current_idx,8).number_format='dd-mm-yyyy hh:mm:ss'
                        ws.append(values)
                        message='Ward/Room changed successfully. New allotment entry saved.'
                    else:
                        ws.append(values)
                        message='Patient allotted successfully. Allotment entry saved.'
                    new_row=ws.max_row
                    ws.cell(new_row,5).number_format='0'
                    ws.cell(new_row,7).number_format='dd-mm-yyyy hh:mm:ss'
                    ws.cell(new_row,8).number_format='dd-mm-yyyy hh:mm:ss'
                    ws.auto_filter.ref=ws.dimensions; ws.freeze_panes='A2'
                    save_workbook(wb)
                flash(message,'success')
            except Exception as ex:
                flash(errmsg(ex),'error')
            finally:
                if wb is not None:
                    try: wb.close()
                    except: pass
        return redirect(url_for('allotment'))
    current_allotments = allotment_rows()
    current_map = {r['UHID']: {'ward': r['Ward Name'], 'room': r['Room Number']} for r in current_allotments}
    ward_options = allotment_options()
    return render_template('allotment.html', patients=admission_patients(), wards=ward_options,
                           allotments=current_allotments, history=allotment_history_rows(), current_map=current_map)

@app.route('/allotment/edit-room/<uhid>', methods=['GET', 'POST'])
def allotment_edit_room(uhid):
    uhid = clean(uhid).upper()
    current = next((r for r in allotment_rows() if r['UHID'] == uhid), None)
    if not current:
        flash('No current allotment found for this patient.', 'error')
        return redirect(url_for('allotment'))
    ward = next((w for w in wards() if w['name'].casefold() == current['Ward Name'].casefold()), None)
    if not ward:
        flash('The currently assigned ward was not found in Ward Master.', 'error')
        return redirect(url_for('allotment'))
    if request.method == 'POST':
        room = clean(request.form.get('room_number')).upper()
        if room.casefold() not in {str(r).casefold() for r in ward['rooms']}:
            flash('Please select a valid room number for the existing ward.', 'error')
            return redirect(url_for('allotment_edit_room', uhid=uhid))
        try:
            with LOCK:
                wb = load_workbook(FILE)
                try:
                    ws = wb[S9]
                    row_idx = next((i for i in range(ws.max_row, 1, -1)
                                    if clean(ws.cell(i, 1).value).upper() == uhid and not ws.cell(i, 8).value), None)
                    if not row_idx:
                        raise ValueError('No current allotment found for this patient.')
                    for i in range(2, ws.max_row + 1):
                        if i == row_idx or ws.cell(i, 8).value:
                            continue
                        other = clean(ws.cell(i, 1).value).upper()
                        if other and other != uhid and clean(ws.cell(i, 3).value).casefold() == current['Ward Name'].casefold() and clean(ws.cell(i, 4).value).casefold() == room.casefold():
                            raise ValueError('This room is already allotted to another patient.')
                    ws.cell(row_idx, 4).value = room
                    ws.cell(row_idx, 5).value = ward['cost']
                    ws.cell(row_idx, 5).number_format = '0'
                    save_workbook(wb)
                finally:
                    wb.close()
            flash('Room number updated successfully. Ward and allotment date remain unchanged.', 'success')
            return redirect(url_for('allotment'))
        except Exception as ex:
            flash(errmsg(ex), 'error')
    return render_template('allotment_edit_room.html', allotment=current, ward=ward,
                           rooms=ward['rooms'])
# ============================================================


def _share_amount(value,share_type,rate):
    value=int(value or 0); rate=int(rate or 0)
    return int(round(rate*value/100.0)) if clean(share_type).upper()=='PERCENTAGE' else value

def cost_rates():
    with LOCK:
        wb=load_workbook(FILE,read_only=True); rows=[]
        try:
            ws=wb[S4]
            for r in ws.iter_rows(min_row=2,values_only=True):
                doctor_name=clean(r[0]) if r[0] is not None else ''; item=clean(r[1]) if r[1] is not None else ''
                if not item: continue
                st=clean(r[2]).upper() or 'CASH'; dv=int(float(r[3] or 0)); hv=int(float(r[4] or 0)); rate=int(float(r[5] or 0))
                if st=='PERCENTAGE': ds=_share_amount(dv,st,rate); hs=rate-ds; hv=100-dv
                else: ds=dv; hs=hv
                rows.append({'Doctor Name':doctor_name,'Category':doctor_name,'Item':item,'Share Type':st,'Doctor Share Value':dv,'Doctor Share':ds,'Hospital Share Value':hv,'Hospital Share':hs,'Cost/Rate':rate})
        finally: wb.close()
    return rows

def _master_int(raw,label):
    raw=clean(raw)
    if not re.fullmatch(r'\d+',raw or ''): raise ValueError(f'{label} must be a whole number (no decimals).')
    return int(raw)

def _build_share_values(share_type,total_raw,doctor_raw):
    st=clean(share_type).upper() or 'CASH'
    if st not in {'CASH','PERCENTAGE'}: raise ValueError('Share Type must be Cash or Percentage.')
    total=_master_int(total_raw,'Total Amount'); dv=_master_int(doctor_raw,'Doctor Share')
    if st=='PERCENTAGE':
        if dv>100: raise ValueError('Doctor Share percentage must be between 0 and 100.')
        hv=100-dv; ds=total*dv//100; hs=total-ds
    else:
        if dv>total: raise ValueError('Doctor Share cannot be greater than Total Amount.')
        hv=total-dv; ds=dv; hs=hv
    return st,total,dv,hv,ds,hs

@app.route('/allotment-history', methods=['GET','POST'])
def allotment_history():
    # Accept both GET and POST so the search works reliably even with browser/form handling.
    source = request.form if request.method == 'POST' else request.args
    uhid = clean(source.get('uhid'))
    patient = clean(source.get('patient'))
    mobile = clean(source.get('mobile'))
    ward = clean(source.get('ward_name'))
    room = clean(source.get('room_number'))
    allotment_date = clean(source.get('allotment_date'))
    searched = request.method == 'POST' or clean(source.get('search')) == '1'
    # Do not show the complete hospital history by default. A patient identifier
    # must be supplied and Search must be clicked before returning any rows.
    rows = []
    has_patient_identifier = bool(uhid or patient or mobile)
    if searched and has_patient_identifier:
        rows = allotment_history_rows()
        if uhid:
            q=uhid.casefold(); rows=[r for r in rows if q in r['UHID'].casefold()]
        if patient:
            q=patient.casefold(); rows=[r for r in rows if q in r['Patient Name'].casefold()]
        if mobile:
            q=mobile.casefold(); rows=[r for r in rows if q in r['Mobile'].casefold()]
        if ward:
            q=ward.casefold(); rows=[r for r in rows if q in r['Ward Name'].casefold()]
        if room:
            q=room.casefold(); rows=[r for r in rows if q in r['Room Number'].casefold()]
        if allotment_date:
            rows=[r for r in rows if r['Allotment Date'] and r['Allotment Date'].strftime('%Y-%m-%d') == allotment_date]
    total_cost = sum(float(r.get('Cost') or 0) for r in rows)
    admission_date = min((r.get('Allotment Date') for r in rows if str(r.get('Ward Name','')).casefold().startswith('admission')), default=None)
    discharge_date = max((r.get('Allotment Date') for r in rows if str(r.get('Ward Name','')).casefold().startswith('discharge')), default=None)
    patient_type = patient_admission_type(rows[0]['UHID']) if rows else 'OP'
    if rows:
        _patient_record = globals()['patient'](rows[0]['UHID']) or {}
        for _row in rows:
            _row['Age'] = _patient_record.get('Age', '')
            _row['Gender'] = _patient_record.get('Gender', '')
    return render_template('allotment_history.html', history=rows, total_cost=total_cost, searched=searched and has_patient_identifier, uhid=uhid, patient=patient, mobile=mobile, ward=ward, room=room, allotment_date=allotment_date, admission_date=admission_date, discharge_date=discharge_date, patient_type=patient_type)

@app.route('/allotment-history/print')
def allotment_history_print():
    uhid = clean(request.args.get('uhid')); patient = clean(request.args.get('patient')); mobile = clean(request.args.get('mobile'))
    ward = clean(request.args.get('ward_name')); room = clean(request.args.get('room_number')); allotment_date = clean(request.args.get('allotment_date'))
    if not (uhid or patient or mobile):
        flash('Search for a patient before printing Allotment History.', 'error')
        return redirect(url_for('allotment_history'))
    rows = allotment_history_rows()
    if uhid: rows = [r for r in rows if uhid.casefold() in r['UHID'].casefold()]
    if patient: rows = [r for r in rows if patient.casefold() in r['Patient Name'].casefold()]
    if mobile: rows = [r for r in rows if mobile.casefold() in r['Mobile'].casefold()]
    if ward: rows = [r for r in rows if ward.casefold() in r['Ward Name'].casefold()]
    if room: rows = [r for r in rows if room.casefold() in r['Room Number'].casefold()]
    if allotment_date: rows = [r for r in rows if r['Allotment Date'] and r['Allotment Date'].strftime('%Y-%m-%d') == allotment_date]
    if len(rows) <= 1:
        flash('Print is available when All Allotments contains more than one row.', 'error')
        return redirect(url_for('allotment_history', uhid=uhid, patient=patient, mobile=mobile, ward_name=ward, room_number=room, allotment_date=allotment_date, search='1'))
    total_cost = sum(float(r.get('Cost') or 0) for r in rows)
    search_label = patient or uhid or mobile
    patient_record = globals()['patient'](rows[0]['UHID']) or {}
    admission_date = min((r.get('Allotment Date') for r in rows if r.get('Ward Name','').casefold().startswith('admission')), default=None)
    discharge_date = max((r.get('Allotment Date') for r in rows if r.get('Ward Name','').casefold().startswith('discharge')), default=None)
    return render_template('allotment_history_print.html', rows=rows, total_cost=total_cost, search_label=search_label,
                           patient_record=patient_record, admission_date=admission_date, discharge_date=discharge_date, patient_type=patient_admission_type(rows[0]['UHID']),
                           bill_hospital_name=app_settings()['BILL_HOSPITAL_NAME'],
                           bill_hospital_address=app_settings()['BILL_HOSPITAL_ADDRESS'],
                           bill_hospital_contact=app_settings()['BILL_HOSPITAL_CONTACT'], now=datetime.now(),
                           filters={'uhid':uhid,'patient':patient,'mobile':mobile,'ward_name':ward,'room_number':room,'allotment_date':allotment_date})

@app.route('/allotment-history/pdf')
def allotment_history_pdf():
    uhid=clean(request.args.get('uhid')); patient_name=clean(request.args.get('patient')); mobile=clean(request.args.get('mobile'))
    ward=clean(request.args.get('ward_name')); room=clean(request.args.get('room_number')); allotment_date=clean(request.args.get('allotment_date'))
    rows=allotment_history_rows()
    if uhid: rows=[r for r in rows if uhid.casefold() in r['UHID'].casefold()]
    if patient_name: rows=[r for r in rows if patient_name.casefold() in r['Patient Name'].casefold()]
    if mobile: rows=[r for r in rows if mobile.casefold() in r['Mobile'].casefold()]
    if ward: rows=[r for r in rows if ward.casefold() in r['Ward Name'].casefold()]
    if room: rows=[r for r in rows if room.casefold() in str(r.get('Room Number') or '').casefold()]
    if allotment_date: rows=[r for r in rows if r.get('Allotment Date') and r['Allotment Date'].strftime('%Y-%m-%d')==allotment_date]
    if not (uhid or patient_name or mobile) or not rows:
        flash('Search for a patient with allotment history before downloading PDF.','error')
        return redirect(url_for('allotment_history',uhid=uhid,patient=patient_name,mobile=mobile,ward_name=ward,room_number=room,allotment_date=allotment_date))
    first=rows[0]; prec=globals()['patient'](first['UHID']) or {}
    settings = app_settings()
    buff = io.BytesIO()
    doc = SimpleDocTemplate(buff, pagesize=A4, rightMargin=12*mm, leftMargin=12*mm, topMargin=10*mm, bottomMargin=12*mm, title='All Allotments')
    styles = getSampleStyleSheet()
    styles.add(ParagraphStyle(name='HospitalTitle', parent=styles['Title'], fontName='Helvetica-Bold', fontSize=18, leading=21, alignment=TA_CENTER, spaceAfter=3))
    styles.add(ParagraphStyle(name='HospitalInfo', parent=styles['Normal'], fontSize=9, leading=11, alignment=TA_CENTER))
    styles.add(ParagraphStyle(name='SummaryHeading', parent=styles['Heading2'], fontName='Helvetica-Bold', fontSize=12, alignment=TA_CENTER, spaceBefore=8, spaceAfter=8))
    styles.add(ParagraphStyle(name='PatientInfo', parent=styles['Normal'], fontSize=9, leading=12))
    story = []
    logo_path = BASE / 'static' / 'andavar_logo.jpeg'
    hosp_html = f"<b>{escape(str(settings['BILL_HOSPITAL_NAME']))}</b><br/>{escape(str(settings['BILL_HOSPITAL_ADDRESS']))}<br/>{escape(str(settings['BILL_HOSPITAL_CONTACT']))}"
    if logo_path.exists():
        try:
            logo = PDFImage(str(logo_path), width=22*mm, height=22*mm, kind='proportional')
            head = Table([[logo, Paragraph(hosp_html, styles['HospitalInfo'])]], colWidths=[27*mm, 150*mm])
            head.setStyle(TableStyle([('VALIGN',(0,0),(-1,-1),'MIDDLE'),('ALIGN',(1,0),(1,0),'CENTER'),('BOTTOMPADDING',(0,0),(-1,-1),5),('LINEBELOW',(0,0),(-1,-1),0.6,colors.grey)]))
            story.append(head)
        except Exception:
            story.append(Paragraph(escape(str(settings['BILL_HOSPITAL_NAME'])), styles['HospitalTitle']))
            story.append(Paragraph(f"{escape(str(settings['BILL_HOSPITAL_ADDRESS']))}<br/>{escape(str(settings['BILL_HOSPITAL_CONTACT']))}", styles['HospitalInfo']))
    else:
        story.append(Paragraph(escape(str(settings['BILL_HOSPITAL_NAME'])), styles['HospitalTitle']))
        story.append(Paragraph(f"{escape(str(settings['BILL_HOSPITAL_ADDRESS']))}<br/>{escape(str(settings['BILL_HOSPITAL_CONTACT']))}", styles['HospitalInfo']))
    story.append(Paragraph('All Allotments', styles['SummaryHeading']))
    ad = min((r.get('Allotment Date') for r in rows if str(r.get('Ward Name','')).casefold().startswith('admission')), default=None)
    dd = max((r.get('Allotment Date') for r in rows if str(r.get('Ward Name','')).casefold().startswith('discharge')), default=None)
    fmt = lambda d: d.strftime('%d-%m-%Y %H:%M:%S') if d else '-'
    P = lambda t: Paragraph(t, styles['PatientInfo'])
    info = [[P('<b>UHID:</b>'), P(escape(str(first.get('UHID','')))), P('<b>Age/Sex/Type:</b>'), P(f"{escape(str(prec.get('Age','')))} / {escape(str(prec.get('Gender','')))} / {patient_admission_type(first.get('UHID',''))}")],
            [P('<b>Patient Name:</b>'), P(escape(str(first.get('Patient Name','')))), P('<b>Mobile:</b>'), P(escape(str(first.get('Mobile','') or '-')))],
            [P('<b>Admission Date:</b>'), P(fmt(ad)), P('<b>Discharge Date:</b>'), P(fmt(dd))]]
    inf = Table(info, colWidths=[33*mm,55*mm,33*mm,56*mm]); inf.setStyle(TableStyle([('VALIGN',(0,0),(-1,-1),'TOP'),('ALIGN',(0,0),(-1,-1),'LEFT'),('BOTTOMPADDING',(0,0),(-1,-1),4)])); story.append(inf); story.append(Spacer(1,3*mm))
    data = [['#','Date & Time','Ward Name','Room No.']]
    for i,r in enumerate(rows,1):
        data.append([str(i),fmt(r.get('Allotment Date')),str(r.get('Ward Name') or '-'),str(r.get('Room Number') or '-')])
    tbl = Table(data, colWidths=[10*mm,44*mm,88*mm,35*mm], repeatRows=1, hAlign='LEFT')
    tbl.setStyle(TableStyle([('BACKGROUND',(0,0),(-1,0),colors.HexColor('#eef2f7')),('TEXTCOLOR',(0,0),(-1,0),colors.HexColor('#1f2937')),('FONTNAME',(0,0),(-1,0),'Helvetica-Bold'),('GRID',(0,0),(-1,-1),0.45,colors.HexColor('#cbd5e1')),('VALIGN',(0,0),(-1,-1),'TOP'),('FONTSIZE',(0,0),(-1,-1),8),('LEADING',(0,0),(-1,-1),10),('LEFTPADDING',(0,0),(-1,-1),5),('RIGHTPADDING',(0,0),(-1,-1),5),('TOPPADDING',(0,0),(-1,-1),5),('BOTTOMPADDING',(0,0),(-1,-1),5),('ALIGN',(0,1),(0,-1),'CENTER')]))
    story.append(tbl); doc.build(story); buff.seek(0)
    return send_file(buff,mimetype='application/pdf',as_attachment=True,download_name='All_Allotments.pdf')

@app.route('/cost-rate-master',methods=['GET','POST'])
def cost_rate_master():
    if request.method=='POST':
        doctor_name=clean(request.form.get('doctor_name')); item,e=text(request.form.get('item'),'Item',100)
        if e: flash(e,'error'); return redirect(url_for('cost_rate_master'))
        try:
            st,total,dv,hv,ds,hs=_build_share_values(request.form.get('share_type'),request.form.get('total_amount'),request.form.get('doctor_share'))
            if doctor_name.casefold() not in {x.casefold() for x in doctors()}: raise ValueError('Please select a valid Doctor.')
            if item.casefold() not in {x.casefold() for x in _billing_master_items()}: raise ValueError('Please select a valid Item from the Item Master.')
            with LOCK:
                wb=load_workbook(FILE); ws=wb[S4]
                try:
                    ws.append([doctor_name,item,st,dv,hv,total]); save_workbook(wb); flash('Cost/Rate item added successfully.','success')
                finally: wb.close()
        except Exception as ex: flash(errmsg(ex),'error')
        return redirect(url_for('cost_rate_master'))
    return render_template('cost_rate_master.html',rates=cost_rates(),doctors=doctors(),items=_billing_master_items())

@app.post('/cost-rate-master/edit')
def edit_cost_rate():
    original_item=clean(request.form.get('original_item')); doctor_name=clean(request.form.get('doctor_name')); item,e=text(request.form.get('item'),'Item',100)
    if e: flash(e,'error'); return redirect(url_for('cost_rate_master'))
    try:
        st,total,dv,hv,ds,hs=_build_share_values(request.form.get('share_type'),request.form.get('total_amount'),request.form.get('doctor_share'))
        if doctor_name.casefold() not in {x.casefold() for x in doctors()}: raise ValueError('Please select a valid Doctor.')
        if item.casefold()!=original_item.casefold() and item.casefold() not in {x.casefold() for x in _billing_master_items()}: raise ValueError('Please select a valid Item from the Item Master.')
        with LOCK:
            wb=load_workbook(FILE)
            try:
                ws=wb[S4]; target=None; duplicate=False
                for i in range(2,ws.max_row+1):
                    ex=clean(ws.cell(i,2).value)
                    if ex.casefold()==original_item.casefold(): target=i
                    elif ex and ex.casefold()==item.casefold(): duplicate=True
                if target is None: flash('The cost/rate item could not be found.','error')
                elif duplicate: flash('Another item with the same name already exists.','error')
                else:
                    for col,val in enumerate([doctor_name,item,st,dv,hv,total],1): ws.cell(target,col).value=val
                    save_workbook(wb); flash('Cost/Rate item updated successfully.','success')
            finally: wb.close()
    except Exception as ex: flash(errmsg(ex),'error')
    return redirect(url_for('cost_rate_master'))

@app.post('/cost-rate-master/delete')
def delete_cost_rate():
    item = clean(request.form.get('item'))
    with LOCK:
        try:
            wb = load_workbook(FILE); ws = wb[S4]
            for i in range(ws.max_row, 1, -1):
                if clean(ws.cell(i, 2).value).casefold() == item.casefold():
                    ws.delete_rows(i, 1); break
            save_workbook(wb); wb.close(); flash('Item deleted from the Cost/Rate Master.', 'success')
        except Exception as ex:
            try: wb.close()
            except: pass
            flash(errmsg(ex), 'error')
    return redirect(url_for('cost_rate_master'))


def next_bill_no():
    """Return a numeric bill number whose first four digits are the current year.
    Example for 2026: 20260001, 20260002, ...
    The sequence restarts at 0001 for a new year.
    """
    year = datetime.now().year
    prefix = str(year)
    with LOCK:
        wb = load_workbook(FILE, read_only=True)
        mx = 0
        try:
            for r in wb[S5].iter_rows(min_row=2, min_col=1, max_col=1, values_only=True):
                raw = str(r[0] or '').strip()
                if re.fullmatch(rf'{prefix}\d+', raw):
                    mx = max(mx, int(raw[4:]))
        finally:
            wb.close()
        return f'{prefix}{mx + 1:04d}'

def amount_in_words(amount):
    """Convert an INR amount to Indian-style words for the printed bill."""
    ones = ['Zero','One','Two','Three','Four','Five','Six','Seven','Eight','Nine','Ten',
            'Eleven','Twelve','Thirteen','Fourteen','Fifteen','Sixteen','Seventeen','Eighteen','Nineteen']
    tens = ['', '', 'Twenty','Thirty','Forty','Fifty','Sixty','Seventy','Eighty','Ninety']
    def under_hundred(n):
        if n < 20: return ones[n]
        return tens[n//10] + ((' ' + ones[n%10]) if n%10 else '')
    def under_thousand(n):
        if n < 100: return under_hundred(n)
        return ones[n//100] + ' Hundred' + ((' ' + under_hundred(n%100)) if n%100 else '')
    def indian(n):
        if n == 0: return 'Zero'
        parts=[]
        crore=n//10000000; n%=10000000
        lakh=n//100000; n%=100000
        thousand=n//1000; n%=1000
        if crore: parts.append(under_thousand(crore)+' Crore')
        if lakh: parts.append(under_thousand(lakh)+' Lakh')
        if thousand: parts.append(under_thousand(thousand)+' Thousand')
        if n: parts.append(under_thousand(n))
        return ' '.join(parts)
    try: value=round(float(amount),2)
    except Exception: value=0.0
    rupees=int(value); paise=int(round((value-rupees)*100))
    if paise == 100: rupees += 1; paise = 0
    result=f'Rupees {indian(rupees)}'
    if paise: result += f' and {under_hundred(paise)} Paise'
    return result + ' Only'

def dashboard_data(start_date, end_date):
    """Build dashboard totals from stored shares. Doctor-wise sales use Doctor Share only.
    Total sales/payment cards continue to use Doctor Share + Hospital Share. Bill-level
    discounts are apportioned across each line item by the share-based subtotal.
    """
    billing_rows = []
    with LOCK:
        wb = load_workbook(FILE, read_only=True)
        try:
            for r in wb[S5].iter_rows(min_row=2, values_only=True):
                if r and r[0]:
                    billing_rows.append(dict(zip(H5, r)))
        finally:
            wb.close()

    def in_range(value):
        # Excel may return a datetime, date, or a text date depending on the workbook/version.
        if isinstance(value, datetime):
            d = value.date()
        elif hasattr(value, 'year') and hasattr(value, 'month') and hasattr(value, 'day'):
            d = value
        elif isinstance(value, str):
            d = None
            for fmt in ('%Y-%m-%d %H:%M:%S','%d-%m-%Y %H:%M:%S','%Y-%m-%d','%d-%m-%Y'):
                try:
                    d = datetime.strptime(value.strip(), fmt).date(); break
                except ValueError:
                    pass
            if d is None:
                return False
        else:
            return False
        return start_date <= d <= end_date

    grouped = {}
    for row in billing_rows:
        # Keep cancelled bills in the workbook for audit history, but never include
        # them in dashboard sales totals or sales breakdowns.
        if clean(row.get('Status')).casefold() == 'cancelled':
            continue
        if in_range(row.get('Bill Date')):
            grouped.setdefault(str(row['Bill No']).strip(), []).append(row)

    # Keep the standard categories first, but also include any category actually
    # stored in the billing rows so newly added Category Master values appear.
    category_order = ['Doctor fees', 'Lab', 'Investigation', 'IP']
    for row in billing_rows:
        c = clean(row.get('Category'))
        if c and c not in category_order:
            category_order.append(c)
    total_billing = total_doctor_share = total_hospital_share = 0.0
    upi_sales = cash_sales = 0.0
    category_sales = {c: 0.0 for c in category_order}
    category_doctor = {c: 0.0 for c in category_order}
    category_hospital = {c: 0.0 for c in category_order}
    doctor_sales = {}; doctor_share = {}; hospital_share = {}

    for bill_no, items in grouped.items():
        def num(v):
            try: return float(v or 0)
            except (TypeError, ValueError): return 0.0
        subtotal = sum(num(x.get('Doctor Share')) + num(x.get('Hospital Share')) for x in items)
        stored_final = items[0].get('Final Amount')
        final_amount = float(stored_final) if stored_final not in (None, '') else subtotal
        final_amount = round(final_amount, 2)
        ratio = (final_amount / subtotal) if subtotal else 1.0
        bill_doc = bill_hosp = 0.0
        for item in items:
            ds = num(item.get('Doctor Share'))
            hs = num(item.get('Hospital Share'))
            line_base = ds + hs
            eff_ds = round(ds * ratio, 2)
            eff_hs = round(hs * ratio, 2)
            line_amount = round(line_base * ratio, 2)
            bill_doc += eff_ds; bill_hosp += eff_hs
            category = clean(item.get('Category')) or 'Investigation'
            category_sales[category] = round(category_sales.get(category, 0) + line_amount, 2)
            category_doctor[category] = round(category_doctor.get(category, 0) + eff_ds, 2)
            category_hospital[category] = round(category_hospital.get(category, 0) + eff_hs, 2)
            # Doctor-wise sales must use the doctor selected on the billing row.
            # Consultation/Review are the primary doctor-billed items, but if a
            # doctor is also recorded against another billed item, include that
            # row as well so the dashboard never silently loses a billed doctor.
            doctor = clean(item.get('Doctor Name'))
            if doctor:
                doctor_sales[doctor] = round(doctor_sales.get(doctor, 0) + eff_ds, 2)
                doctor_share[doctor] = round(doctor_share.get(doctor, 0) + eff_ds, 2)
                hospital_share[doctor] = round(hospital_share.get(doctor, 0) + eff_hs, 2)
        # Reconcile rounding at bill level through the share-based total.
        bill_sales = round(bill_doc + bill_hosp, 2)
        total_doctor_share += bill_doc; total_hospital_share += bill_hosp
        total_billing += bill_sales
        payment_method = clean(items[0].get('Payment Method')).upper()
        if payment_method == 'UPI':
            upi_sales += bill_sales
        elif payment_method == 'CASH':
            cash_sales += bill_sales

    doctor_rows = [{'Doctor Name': d, 'Sales': round(doctor_sales.get(d,0),2),
                    'Doctor Share': round(doctor_share.get(d,0),2), 'Hospital Share': round(hospital_share.get(d,0),2)}
                   for d in doctor_sales]
    doctor_rows.sort(key=lambda x: (-x['Sales'], x['Doctor Name'].casefold()))
    category_rows = [{'Category': c, 'Sales': round(category_sales.get(c,0),2),
                      'Doctor Share': round(category_doctor.get(c,0),2), 'Hospital Share': round(category_hospital.get(c,0),2)}
                     for c in category_order]
    max_doctor_sales = max((r['Sales'] for r in doctor_rows), default=0)
    max_category_sales = max((r['Sales'] for r in category_rows), default=0)
    max_payment_sales = max(upi_sales, cash_sales, 0)
    return {'total_billing': round(total_billing,2), 'upi_sales': round(upi_sales,2),
            'cash_sales': round(cash_sales,2), 'total_doctor_share': round(total_doctor_share,2),
            'total_hospital_share': round(total_hospital_share,2), 'category_rows': category_rows, 'doctor_rows': doctor_rows,
            'max_doctor_sales': round(max_doctor_sales,2), 'max_category_sales': round(max_category_sales,2),
            'max_payment_sales': round(max_payment_sales,2)}

def dashboard_billing_rows(start_date, end_date):
    """Return billing lines using Doctor Share + Hospital Share, never Cost/Rate."""
    billing_rows = []
    with LOCK:
        wb = load_workbook(FILE, read_only=True)
        try:
            for r in wb[S5].iter_rows(min_row=2, values_only=True):
                if r and r[0]: billing_rows.append(dict(zip(H5, r)))
        finally: wb.close()

    grouped = {}
    for row in billing_rows:
        # Cancelled bills remain available in bill history but are excluded from sales.
        if clean(row.get('Status')).casefold() == 'cancelled':
            continue
        dt=row.get('Bill Date')
        if isinstance(dt, datetime) and start_date <= dt.date() <= end_date:
            grouped.setdefault(str(row['Bill No']).strip(), []).append(row)

    details=[]
    for bill_no, items in grouped.items():
        subtotal=sum(float(x.get('Doctor Share') or 0)+float(x.get('Hospital Share') or 0) for x in items)
        stored_final=items[0].get('Final Amount')
        final_amount=float(stored_final) if stored_final not in (None,'') else subtotal
        ratio=(final_amount/subtotal) if subtotal else 1.0
        for item in items:
            ds=round(float(item.get('Doctor Share') or 0)*ratio,2)
            hs=round(float(item.get('Hospital Share') or 0)*ratio,2)
            details.append({'Bill No':bill_no,'Bill Date':item.get('Bill Date'),'UHID':clean(item.get('UHID')),
                            'Patient Name':clean(item.get('Patient Name')),'Mobile':clean(item.get('Mobile')),
                            'Item':clean(item.get('Item')),'Doctor Name':clean(item.get('Doctor Name')),
                            'Category':clean(item.get('Category')) or 'Investigation','Doctor Share':ds,
                            'Hospital Share':hs,'Amount':round(ds+hs,2),
                            'Payment Method':clean(item.get('Payment Method'))})
    details.sort(key=lambda x:(x['Bill Date'] or datetime.min,x['Bill No']),reverse=True)
    return details


def sales_breakdown_data(start_date, end_date, scope='total', value=''):
    """Filter dashboard billing lines for sales/share hyperlinks."""
    details=dashboard_billing_rows(start_date,end_date)
    value_clean=clean(value); value_fold=value_clean.casefold()
    if scope == 'doctor':
        details=[x for x in details if x['Doctor Name'].casefold()==value_fold and (x['Doctor Share'] or 0)>0]
        title=f'Doctor-wise Sales Breakdown - {value_clean}'; amount_key='Doctor Share'; amount_label='Doctor Share'
    elif scope == 'category':
        details=[x for x in details if x['Category'].casefold()==value_fold]
        title=f'Category-wise Sales Breakdown - {value_clean}'; amount_key='Amount'; amount_label='Sales'
    elif scope == 'doctor_share':
        details=[x for x in details if (x['Doctor Share'] or 0)>0]
        title='Doctor Share Breakdown'; amount_key='Amount'; amount_label='Sales'
    elif scope == 'hospital_share':
        details=[x for x in details if (x['Hospital Share'] or 0)>0]
        title='Hospital Share Breakdown'; amount_key='Amount'; amount_label='Sales'
    elif scope == 'payment':
        payment_value = value_clean.upper()
        details=[x for x in details if clean(x.get('Payment Method')).upper() == payment_value and (x.get('Amount') or 0) > 0]
        title=f'{payment_value.title()} Sales Breakdown'; amount_key='Amount'; amount_label='Sales'
    elif scope == 'doctor_share_doctor':
        details=[x for x in details if x['Doctor Name'].casefold()==value_fold and (x['Doctor Share'] or 0)>0]
        title=f'Doctor Share Breakdown - {value_clean}'; amount_key='Doctor Share'; amount_label='Doctor Share'
    elif scope == 'hospital_share_doctor':
        details=[x for x in details if x['Doctor Name'].casefold()==value_fold and (x['Hospital Share'] or 0)>0]
        title=f'Hospital Share Breakdown - {value_clean}'; amount_key='Hospital Share'; amount_label='Hospital Share'
    elif scope == 'doctor_share_category':
        details=[x for x in details if x['Category'].casefold()==value_fold and (x['Doctor Share'] or 0)>0]
        title=f'Doctor Share Breakdown - {value_clean}'; amount_key='Doctor Share'; amount_label='Doctor Share'
    elif scope == 'hospital_share_category':
        details=[x for x in details if x['Category'].casefold()==value_fold and (x['Hospital Share'] or 0)>0]
        title=f'Hospital Share Breakdown - {value_clean}'; amount_key='Hospital Share'; amount_label='Hospital Share'
    else:
        scope='total'; title='Total Sales Breakdown'; amount_key='Amount'; amount_label='Sales'
    total=round(sum(x.get(amount_key,0) for x in details),2)
    doctor_share_total=round(sum(x.get('Doctor Share',0) for x in details),2)
    hospital_share_total=round(sum(x.get('Hospital Share',0) for x in details),2)
    return details,total,title,scope,value_clean,amount_key,amount_label,doctor_share_total,hospital_share_total


@app.route('/dashboard/sales-breakdown')
def sales_breakdown():
    today = datetime.now().date()
    raw_start = clean(request.args.get('start_date'))
    raw_end = clean(request.args.get('end_date'))
    try:
        start_date = datetime.strptime(raw_start, '%Y-%m-%d').date() if raw_start else today
        end_date = datetime.strptime(raw_end, '%Y-%m-%d').date() if raw_end else today
        if start_date > end_date:
            raise ValueError
    except ValueError:
        flash('Please select valid From and To dates.', 'error')
        return redirect(url_for('dashboard'))
    scope = clean(request.args.get('scope')).lower() or 'total'
    value = clean(request.args.get('value'))
    try:
        details, total, title, scope, value, amount_key, amount_label, doctor_share_total, hospital_share_total = sales_breakdown_data(start_date, end_date, scope, value)
    except Exception as ex:
        flash(errmsg(ex), 'error')
        return redirect(url_for('dashboard', start_date=start_date.strftime('%Y-%m-%d'), end_date=end_date.strftime('%Y-%m-%d')))
    return render_template('sales_breakdown.html', details=details, total=total, title=title,
                           scope=scope, value=value,
                           start_date=start_date.strftime('%Y-%m-%d'), end_date=end_date.strftime('%Y-%m-%d'),
                           display_start=start_date.strftime('%d-%m-%Y'), display_end=end_date.strftime('%d-%m-%Y'), amount_key=amount_key, amount_label=amount_label, doctor_share_total=doctor_share_total, hospital_share_total=hospital_share_total)


@app.route('/dashboard/sales-breakdown/pdf')
def sales_breakdown_pdf():
    """Generate a standalone PDF for the currently selected sales breakdown."""
    today = datetime.now().date()
    raw_start = clean(request.args.get('start_date'))
    raw_end = clean(request.args.get('end_date'))
    try:
        start_date = datetime.strptime(raw_start, '%Y-%m-%d').date() if raw_start else today
        end_date = datetime.strptime(raw_end, '%Y-%m-%d').date() if raw_end else today
        if start_date > end_date:
            raise ValueError
    except ValueError:
        flash('Please select valid From and To dates.', 'error')
        return redirect(url_for('dashboard'))

    scope = clean(request.args.get('scope')).lower() or 'total'
    value = clean(request.args.get('value'))
    try:
        details, total, title, scope, value, amount_key, amount_label, doctor_share_total, hospital_share_total = sales_breakdown_data(start_date, end_date, scope, value)
        from io import BytesIO
        from reportlab.lib import colors
        from reportlab.lib.pagesizes import A4, landscape
        from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
        from reportlab.lib.enums import TA_CENTER, TA_RIGHT
        from reportlab.lib.units import mm
        from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, KeepTogether

        buffer = BytesIO()
        doc = SimpleDocTemplate(buffer, pagesize=landscape(A4),
                                rightMargin=8*mm, leftMargin=8*mm,
                                topMargin=8*mm, bottomMargin=8*mm)
        styles = getSampleStyleSheet()
        title_style = ParagraphStyle('SalesTitle', parent=styles['Heading1'], alignment=TA_CENTER, fontSize=15, leading=18, spaceAfter=5)
        heading_style = ParagraphStyle('SalesHeading', parent=styles['Heading2'], fontSize=12, leading=14, spaceAfter=3)
        small = ParagraphStyle('SalesSmall', parent=styles['Normal'], fontSize=8, leading=10)
        cell = ParagraphStyle('SalesCell', parent=styles['Normal'], fontSize=6.5, leading=8)
        cell_right = ParagraphStyle('SalesCellRight', parent=cell, alignment=TA_RIGHT)

        story = [
            Paragraph('Hospital Management System', title_style),
            Paragraph(title, heading_style),
            Paragraph(f'Period: {start_date.strftime("%d-%m-%Y")} to {end_date.strftime("%d-%m-%Y")}', small),
            Spacer(1, 4*mm)
        ]

        headers = ['#','Date','Bill No','UHID','Patient Name','Item','Doctor','Category','Doctor Share','Hospital Share',amount_label]
        data = [headers]
        for i, row in enumerate(details, 1):
            bd = row.get('Bill Date')
            dt = bd.strftime('%d-%m-%Y') if hasattr(bd, 'strftime') else ''
            vals = [str(i), dt, row.get('Bill No',''), row.get('UHID',''), row.get('Patient Name',''), row.get('Item',''),
                    row.get('Doctor Name',''), row.get('Category',''),
                    f"Rs. {float(row.get('Doctor Share',0) or 0):,.2f}",
                    f"Rs. {float(row.get('Hospital Share',0) or 0):,.2f}",
                    f"Rs. {float(row.get(amount_key,0) or 0):,.2f}"]
            data.append([Paragraph(str(v), cell_right if idx >= 8 else cell) for idx, v in enumerate(vals)])
        if len(data) == 1:
            data.append([Paragraph('', cell)]*10 + [Paragraph('Rs. 0.00', cell_right)])

        widths = [8,20,22,18,43,28,30,25,28,30,28]
        table = Table(data, repeatRows=1, colWidths=[w*mm for w in widths], hAlign='LEFT')
        table.setStyle(TableStyle([
            ('BACKGROUND',(0,0),(-1,0),colors.HexColor('#1976D2')),
            ('TEXTCOLOR',(0,0),(-1,0),colors.white),
            ('FONTNAME',(0,0),(-1,0),'Helvetica-Bold'),
            ('FONTSIZE',(0,0),(-1,-1),7),
            ('GRID',(0,0),(-1,-1),0.35,colors.HexColor('#c8d5df')),
            ('VALIGN',(0,0),(-1,-1),'MIDDLE'),
            ('ALIGN',(0,0),(0,-1),'CENTER'),
            ('ALIGN',(8,1),(-1,-1),'RIGHT'),
            ('BACKGROUND',(0,1),(-1,-1),colors.white),
        ]))
        story.append(table)
        story.append(Spacer(1, 4*mm))

        # Final totals are aligned directly under the Doctor Share, Hospital Share,
        # and Sales columns, matching the on-screen breakdown.
        total_row = [
            '', '', '', '', '', '', '', Paragraph('<b>Total</b>', cell_right),
            Paragraph(f'<b>Rs. {doctor_share_total:,.2f}</b>', cell_right),
            Paragraph(f'<b>Rs. {hospital_share_total:,.2f}</b>', cell_right),
            Paragraph(f'<b>Rs. {total:,.2f}</b>', cell_right)
        ]
        total_table = Table([total_row], colWidths=[w*mm for w in widths], hAlign='LEFT')
        total_table.setStyle(TableStyle([
            ('GRID',(0,0),(-1,-1),0.5,colors.HexColor('#9fb7c8')),
            ('BACKGROUND',(0,0),(-1,-1),colors.HexColor('#eaf3fb')),
            ('ALIGN',(7,0),(-1,0),'RIGHT'),
            ('VALIGN',(0,0),(-1,-1),'MIDDLE'),
            ('LEFTPADDING',(0,0),(-1,-1),3),('RIGHTPADDING',(0,0),(-1,-1),3),
            ('TOPPADDING',(0,0),(-1,-1),4),('BOTTOMPADDING',(0,0),(-1,-1),4),
        ]))
        story.append(total_table)
        doc.build(story)
        buffer.seek(0)
        safe_value = re.sub(r'[^A-Za-z0-9_-]+', '_', value).strip('_') if value else scope
        filename = f"sales_breakdown_{scope}_{safe_value or 'all'}_{start_date.strftime('%Y%m%d')}_{end_date.strftime('%Y%m%d')}.pdf"
        return send_file(buffer, mimetype='application/pdf', as_attachment=True, download_name=filename, max_age=0)
    except ImportError:
        # Fallback PDF generator so PDF export works even when ReportLab is not installed.
        # This keeps the application fully local and avoids making PDF download depend on
        # an optional third-party package being available in the active Python environment.
        try:
            from io import BytesIO

            def _pdf_escape(value):
                value = '' if value is None else str(value)
                value = value.replace('\\', '\\\\').replace('(', '\\(').replace(')', '\\)')
                return value.encode('latin-1', 'replace').decode('latin-1')

            def _pdf_text(value, x, y, size=8, bold=False):
                font = '/F2' if bold else '/F1'
                return f"BT {font} {size} Tf {x:.2f} {y:.2f} Td ({_pdf_escape(value)}) Tj ET"

            # Landscape A4: 841.89 x 595.28 points.
            page_w, page_h = 841.89, 595.28
            margin = 24
            lines = []
            lines.append(('Hospital Management System', 16, True))
            lines.append((title, 11, True))
            lines.append((f'Period: {start_date.strftime("%d-%m-%Y")} to {end_date.strftime("%d-%m-%Y")}', 8, False))
            lines.append(('', 6, False))
            lines.append((f"{'#':<4} {'Date':<11} {'Bill No':<12} {'UHID':<10} {'Patient Name':<22} {'Item':<18} {'Doctor':<18} {'Category':<14} {'Doctor Share':>13} {'Hospital Share':>14} {amount_label:>13}", 6.2, True))
            lines.append(('-' * 164, 6.2, False))

            for i, row in enumerate(details, 1):
                bd = row.get('Bill Date')
                dt = bd.strftime('%d-%m-%Y') if hasattr(bd, 'strftime') else ''
                def trunc(v, n):
                    v = '' if v is None else str(v)
                    return v if len(v) <= n else v[:max(0,n-1)] + '…'
                vals = [
                    f'{i}', dt, trunc(row.get('Bill No',''),12), trunc(row.get('UHID',''),10),
                    trunc(row.get('Patient Name',''),22), trunc(row.get('Item',''),18),
                    trunc(row.get('Doctor Name',''),18), trunc(row.get('Category',''),14),
                    f"{float(row.get('Doctor Share',0) or 0):,.2f}",
                    f"{float(row.get('Hospital Share',0) or 0):,.2f}",
                    f"{float(row.get(amount_key,0) or 0):,.2f}"
                ]
                lines.append((f"{vals[0]:<4} {vals[1]:<11} {vals[2]:<12} {vals[3]:<10} {vals[4]:<22} {vals[5]:<18} {vals[6]:<18} {vals[7]:<14} {vals[8]:>13} {vals[9]:>14} {vals[10]:>13}", 6.2, False))
            if not details:
                lines.append(('No records found for the selected period.', 8, False))

            lines.extend([
                ('', 6, False),
                (f"{'':<116}{'Total':<14}{doctor_share_total:>13,.2f} {hospital_share_total:>14,.2f} {total:>13,.2f}", 7, True),
            ])

            # Build pages with simple Helvetica fonts.
            pages = []
            current = []
            y = page_h - margin
            for text_line, size, bold in lines:
                line_h = max(10, size + 4)
                if y - line_h < margin:
                    pages.append(current)
                    current = []
                    y = page_h - margin
                current.append((text_line, y, size, bold))
                y -= line_h
            if current or not pages:
                pages.append(current)

            objects = []
            def add_obj(data):
                objects.append(data.encode('latin-1', 'replace') if isinstance(data, str) else data)
                return len(objects)

            catalog_id = add_obj('<< /Type /Catalog /Pages 2 0 R >>')
            pages_id = add_obj('<< /Type /Pages /Kids [PLACEHOLDER] /Count 0 >>')
            font_regular = add_obj('<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>')
            font_bold = add_obj('<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold >>')
            page_ids = []
            content_ids = []
            for page_lines in pages:
                content = ['BT']
                for txt, y, size, bold in page_lines:
                    font = '/F2' if bold else '/F1'
                    content.append(f'{font} {size} Tf {margin} {y:.2f} Td ({_pdf_escape(txt)}) Tj')
                content.append('ET')
                stream = '\n'.join(content).encode('latin-1', 'replace')
                content_id = add_obj(f'<< /Length {len(stream)} >>\nstream\n'.encode('latin-1') + stream + b'\nendstream')
                content_ids.append(content_id)
                page_id = add_obj(f'<< /Type /Page /Parent 2 0 R /MediaBox [0 0 {page_w:.2f} {page_h:.2f}] /Resources << /Font << /F1 {font_regular} 0 R /F2 {font_bold} 0 R >> >> /Contents {content_id} 0 R >>')
                page_ids.append(page_id)

            # Replace Pages object now that page ids are known. Object 2 is Pages.
            objects[pages_id-1] = f'<< /Type /Pages /Kids [{' '.join(str(i) + " 0 R" for i in page_ids)}] /Count {len(page_ids)} >>'.encode('latin-1')

            out = BytesIO()
            out.write(b'%PDF-1.4\n%\xe2\xe3\xcf\xd3\n')
            offsets = [0]
            for idx, obj in enumerate(objects, 1):
                offsets.append(out.tell())
                out.write(f'{idx} 0 obj\n'.encode('ascii'))
                out.write(obj)
                out.write(b'\nendobj\n')
            xref = out.tell()
            out.write(f'xref\n0 {len(objects)+1}\n'.encode('ascii'))
            out.write(b'0000000000 65535 f \n')
            for off in offsets[1:]:
                out.write(f'{off:010d} 00000 n \n'.encode('ascii'))
            out.write(f'trailer\n<< /Size {len(objects)+1} /Root {catalog_id} 0 R >>\nstartxref\n{xref}\n%%EOF'.encode('ascii'))
            out.seek(0)
            safe_value = re.sub(r'[^A-Za-z0-9_-]+', '_', value).strip('_') if value else scope
            filename = f"sales_breakdown_{scope}_{safe_value or 'all'}_{start_date.strftime('%Y%m%d')}_{end_date.strftime('%Y%m%d')}.pdf"
            return send_file(out, mimetype='application/pdf', as_attachment=True, download_name=filename, max_age=0)
        except Exception as fallback_ex:
            flash(f'PDF export failed: {errmsg(fallback_ex)}', 'error')
    except Exception as ex:
        flash(f'PDF export failed: {errmsg(ex)}', 'error')
    return redirect(url_for('sales_breakdown', start_date=start_date.strftime('%Y-%m-%d'), end_date=end_date.strftime('%Y-%m-%d'), scope=scope, value=value))


def dashboard_patient_status(as_of_date=None):
    """Return unique patients grouped by Admission/Discharge status as of the selected date. An Admission starts IP status; Discharge ends it."""
    patients = {}
    with LOCK:
        wb = load_workbook(FILE, read_only=True)
        try:
            if S1 in wb.sheetnames:
                ws = wb[S1]
                for r in ws.iter_rows(min_row=2, values_only=True):
                    if not r or not r[4]:
                        continue
                    u = clean(r[4]).upper()
                    if not u:
                        continue
                    patients[u] = {
                        'UHID': u,
                        'Patient Name': clean(r[5]),
                        'Mobile': clean(r[6]),
                        'Age': _age_as_of_registration(r[7] if len(r) > 7 else '', r[3] if len(r) > 3 else None),
                        'Gender': clean(r[8]) if len(r) > 8 else '',
                        'City/Town': clean(r[9]) if len(r) > 9 else '',
                        'Type': 'OP'
                    }
            latest = {}
            if S7 in wb.sheetnames:
                ws7 = wb[S7]
                for r in ws7.iter_rows(min_row=2, values_only=True):
                    if not r or not r[0]:
                        continue
                    if len(r) > 3 and clean(r[3]).casefold() == 'cancelled':
                        continue
                    u = clean(r[0]).upper()
                    dt = r[1] if len(r) > 1 else None
                    item = clean(r[2]).casefold() if len(r) > 2 else ''
                    if isinstance(dt, str):
                        parsed_dt = None
                        for fmt in ('%d-%m-%Y %H:%M:%S','%Y-%m-%d %H:%M:%S', '%d-%m-%Y', '%Y-%m-%d'):
                            try:
                                parsed_dt = datetime.strptime(dt.strip(), fmt); break
                            except ValueError:
                                pass
                        dt = parsed_dt
                    elif isinstance(dt, date) and not isinstance(dt, datetime):
                        dt = datetime.combine(dt, datetime.min.time())
                    if not u or item not in {'admission','discharge'}:
                        continue
                    # When a dashboard date range is selected, determine the status
                    # at the end of its To Date, based on the actual billing date/time.
                    if as_of_date is not None:
                        cutoff = datetime.combine(as_of_date, datetime.max.time())
                        if dt is None or dt > cutoff:
                            continue
                    if u not in latest or (dt is not None and latest[u][0] is None) or (dt is not None and latest[u][0] is not None and dt > latest[u][0]):
                        latest[u] = (dt, item)
            for u, rec in patients.items():
                if latest.get(u, (None, ''))[1] == 'admission':
                    rec['Type'] = 'IP'
        finally:
            wb.close()
    return patients

@app.route('/dashboard/patients')
def dashboard_patients():
    patient_type = clean(request.args.get('type')).upper()
    if patient_type not in {'IP','OP'}:
        return redirect(url_for('dashboard'))
    today = datetime.now().date()
    try:
        start_date = datetime.strptime(clean(request.args.get('start_date')), '%Y-%m-%d').date() if clean(request.args.get('start_date')) else today
        end_date = datetime.strptime(clean(request.args.get('end_date')), '%Y-%m-%d').date() if clean(request.args.get('end_date')) else today
        if start_date > end_date: start_date = end_date = today
    except ValueError:
        start_date = end_date = today
    patients = dashboard_patient_status(end_date)
    billed_uhids = dashboard_billed_uhids(start_date, end_date)
    admission_uhids = dashboard_admission_uhids(start_date, end_date)
    # In Patient count/list is based on Admission bills created within the selected
    # date range. Compare calendar dates only; ignore the time portion.
    if patient_type == 'IP':
        ip_uhids = admission_uhids | dashboard_current_ip_uhids(end_date)
        adm_dt = dashboard_admission_datetimes(end_date)
        rows = []
        for u, p in patients.items():
            if u in ip_uhids:
                p = dict(p); p['Admission Date'] = adm_dt.get(u); rows.append(p)
    else:
        # Out Patient counts unique patients with any non-Admission/non-Discharge
        # item billed during the selected calendar-date range. Multiple bills/items
        # for the same UHID count once; Admission and Discharge rows are excluded.
        # Admitted patients are IP until a Discharge is billed, so never count them as OP.
        _ip_now = dashboard_current_ip_uhids(end_date)
        rows = [p for u, p in patients.items() if u in billed_uhids and u not in _ip_now]
    rows.sort(key=lambda x: x['UHID'])
    return render_template('dashboard_patients.html', rows=rows, patient_type=patient_type)

def dashboard_admission_datetimes(end_date):
    """Latest Admission bill date & time per UHID (on or before the end of end_date)."""
    found = {}
    cutoff = datetime.combine(end_date, datetime.max.time())
    with LOCK:
        wb = load_workbook(FILE, read_only=True)
        try:
            if S5 not in wb.sheetnames:
                return found
            for r in wb[S5].iter_rows(min_row=2, values_only=True):
                if not r or len(r) < 6 or not r[2] or clean(r[5]).casefold() != 'admission':
                    continue
                dt = _history_datetime(r[1])
                if dt is None or dt > cutoff:
                    continue
                u = clean(r[2]).upper()
                if u not in found or dt > found[u]:
                    found[u] = dt
        finally:
            wb.close()
    return found

def dashboard_current_ip_uhids(end_date):
    """UHIDs whose latest Admission/Discharge bill (up to end of end_date) is an Admission, i.e. not yet discharged."""
    latest = {}
    cutoff = datetime.combine(end_date, datetime.max.time())
    with LOCK:
        wb = load_workbook(FILE, read_only=True)
        try:
            if S5 not in wb.sheetnames:
                return set()
            for idx, r in enumerate(wb[S5].iter_rows(min_row=2, values_only=True)):
                if not r or len(r) < 6 or not r[2]:
                    continue
                item = clean(r[5]).casefold()
                if item not in {'admission', 'discharge'}:
                    continue
                dt = _history_datetime(r[1])
                if dt is None or dt > cutoff:
                    continue
                u = clean(r[2]).upper()
                key = (dt, idx)
                if u not in latest or key > latest[u][0]:
                    latest[u] = (key, item)
        finally:
            wb.close()
    return {u for u, (_, item) in latest.items() if item == 'admission'}

def dashboard_admission_uhids(start_date, end_date):
    """Unique UHIDs with an Admission item billed within the selected calendar-date range."""
    found = set()
    with LOCK:
        wb = load_workbook(FILE, read_only=True)
        try:
            if S5 not in wb.sheetnames:
                return found
            for r in wb[S5].iter_rows(min_row=2, values_only=True):
                if not r or not r[0]:
                    continue
                dt = r[1] if len(r) > 1 else None
                if isinstance(dt, datetime):
                    bill_day = dt.date()
                elif isinstance(dt, date):
                    bill_day = dt
                elif isinstance(dt, str):
                    bill_day = None
                    for fmt in ('%Y-%m-%d %H:%M:%S', '%d-%m-%Y %H:%M:%S', '%Y-%m-%d', '%d-%m-%Y'):
                        try:
                            bill_day = datetime.strptime(dt.strip(), fmt).date(); break
                        except ValueError:
                            pass
                    if bill_day is None:
                        continue
                else:
                    continue
                item = clean(r[5] if len(r) > 5 else '').casefold()
                uhid = clean(r[2] if len(r) > 2 else '').upper()
                if uhid and item.startswith('admission') and start_date <= bill_day <= end_date:
                    found.add(uhid)
        finally:
            wb.close()
    return found


def dashboard_billed_uhids(start_date, end_date):
    """Unique UHIDs with a non-Admission/non-Discharge item billed in the selected date range."""
    found = set()
    with LOCK:
        wb = load_workbook(FILE, read_only=True)
        try:
            if S5 not in wb.sheetnames:
                return found
            for r in wb[S5].iter_rows(min_row=2, values_only=True):
                if not r or not r[0]:
                    continue
                dt = r[1] if len(r) > 1 else None
                if isinstance(dt, datetime):
                    bill_day = dt.date()
                elif isinstance(dt, date):
                    bill_day = dt
                elif isinstance(dt, str):
                    bill_day = None
                    for fmt in ('%Y-%m-%d %H:%M:%S', '%d-%m-%Y %H:%M:%S', '%Y-%m-%d', '%d-%m-%Y'):
                        try:
                            bill_day = datetime.strptime(dt.strip(), fmt).date(); break
                        except ValueError:
                            pass
                    if bill_day is None:
                        continue
                else:
                    continue
                uhid = clean(r[2] if len(r) > 2 else '').upper()
                item = clean(r[5] if len(r) > 5 else '').casefold()
                if item.startswith('admission') or item.startswith('discharge'):
                    continue
                if uhid and start_date <= bill_day <= end_date:
                    found.add(uhid)
        finally:
            wb.close()
    return found

@app.route('/dashboard')
def dashboard():
    today = datetime.now().date()
    raw_start = clean(request.args.get('start_date'))
    raw_end = clean(request.args.get('end_date'))
    try:
        start_date = datetime.strptime(raw_start, '%Y-%m-%d').date() if raw_start else today
        end_date = datetime.strptime(raw_end, '%Y-%m-%d').date() if raw_end else today
        if start_date > end_date:
            raise ValueError('Start date cannot be after end date.')
    except ValueError:
        flash('Please select valid From and To dates. From Date cannot be after To Date.', 'error')
        start_date = end_date = today
    try:
        data = dashboard_data(start_date, end_date)
        patient_status = dashboard_patient_status(end_date)
        # In Patient count is the number of unique patients with an Admission
        # item billed between the selected From and To calendar dates. Ignore time.
        billed_uhids = dashboard_billed_uhids(start_date, end_date)
        admission_uhids = dashboard_admission_uhids(start_date, end_date)
        # Admitted patients stay In Patient until a Discharge item is billed.
        patient_uhids = set(patient_status)
        data['ip_patient_count'] = len((admission_uhids | dashboard_current_ip_uhids(end_date)) & patient_uhids)
        # Out Patient count: unique UHIDs with a billable item other than Admission
        # or Discharge during the selected dates, regardless of repeat bills/items.
        data['op_patient_count'] = len((billed_uhids - dashboard_current_ip_uhids(end_date)) & set(patient_status))
    except Exception as ex:
        flash(errmsg(ex), 'error')
        data = {'total_billing': 0, 'upi_sales': 0, 'cash_sales': 0, 'total_doctor_share': 0, 'total_hospital_share': 0,
                'category_rows': [{'Category': c, 'Sales': 0, 'Doctor Share': 0, 'Hospital Share': 0} for c in ('Doctor fees', 'Lab', 'Investigation', 'IP')],
                'doctor_rows': [], 'ward_rows': [], 'max_doctor_sales': 0, 'max_category_sales': 0, 'max_ward_sales': 0, 'max_payment_sales': 0,
                'ip_patient_count': 0, 'op_patient_count': 0}
    return render_template('dashboard.html', data=data,
                           start_date=start_date.strftime('%Y-%m-%d'),
                           end_date=end_date.strftime('%Y-%m-%d'),
                           display_start=start_date.strftime('%d-%m-%Y'),
                           display_end=end_date.strftime('%d-%m-%Y'))

@app.route('/other-master', methods=['GET', 'POST'])
def other_master():
    settings = app_settings()
    if request.method == 'POST':
        logic = clean(request.form.get('ENABLE_CONSULTATION_REVIEW_LOGIC'))
        raw_days = clean(request.form.get('REVIEW_MAX_DAYS'))
        if logic not in ('Needed', 'Not needed'):
            flash('Please select Needed or Not needed for Consultation/Review logic.', 'error')
        elif not re.fullmatch(r'\d+', raw_days or ''):
            flash('REVIEW_MAX_DAYS must be a whole number without decimals.', 'error')
        else:
            values = {'ENABLE_CONSULTATION_REVIEW_LOGIC': logic, 'REVIEW_MAX_DAYS': int(raw_days),
                      'BILL_HOSPITAL_NAME': clean(request.form.get('BILL_HOSPITAL_NAME')),
                      'BILL_HOSPITAL_ADDRESS': clean(request.form.get('BILL_HOSPITAL_ADDRESS')),
                      'BILL_HOSPITAL_CONTACT': clean(request.form.get('BILL_HOSPITAL_CONTACT'))}
            with LOCK:
                wb = load_workbook(FILE)
                try:
                    if S11 not in wb.sheetnames:
                        ws = wb.create_sheet(S11); ws.append(H11)
                    ws = wb[S11]
                    positions = {clean(ws.cell(r,1).value): r for r in range(2, ws.max_row+1) if clean(ws.cell(r,1).value)}
                    for key, value in values.items():
                        if key in positions: ws.cell(positions[key],2).value = value
                        else: ws.append([key,value])
                    save_workbook(wb)
                finally:
                    wb.close()
            flash('Other settings saved successfully.', 'success')
            settings = app_settings()
    return render_template('other_master.html', settings=settings)

def amount_paid_entries(uhid):
    """Per-bill payments recorded after the patient's latest Admission bill (one entry per bill, Paid > 0).

    Advance bills count their billed Amount; other bills count the Paid value once per bill.
    """
    u = clean(uhid).upper()
    entries = []
    with LOCK:
        wb = load_workbook(FILE, read_only=True, data_only=True)
        try:
            if S5 not in wb.sheetnames:
                return entries
            records = []
            for row_idx, values in enumerate(wb[S5].iter_rows(min_row=2, values_only=True), start=2):
                if not values or not values[0]:
                    continue
                row = dict(zip(H5, values))
                if clean(row.get('UHID')).upper() != u:
                    continue
                records.append((row_idx, row))
            admission_bill_rows = [idx for idx, row in records
                if clean(row.get('Item')).casefold() == 'admission']
            if not admission_bill_rows:
                return entries
            # If there are multiple admissions, use the latest Admission event.
            latest_admission_row = max(admission_bill_rows)
            admission_bill_no = next(row.get('Bill No') for idx, row in reversed(records)
                if idx == latest_admission_row)
            same_admission_rows = [idx for idx, row in records
                if str(row.get('Bill No', '')).strip() == str(admission_bill_no).strip()]
            cutoff_row = max(same_admission_rows or [latest_admission_row])
            rows_by_bill = {}
            for idx, row in records:
                if idx <= cutoff_row:
                    continue
                bill_no = clean(row.get('Bill No'))
                if not bill_no:
                    continue
                rows_by_bill.setdefault(bill_no, []).append(row)
            def _num(v):
                try: return max(0.0, float(v or 0))
                except (TypeError, ValueError): return 0.0
            for bill_no, bill_rows in rows_by_bill.items():
                # Exclude the entire bill from Amount Paid Summary if any row is marked
                # Cancelled. Keep the underlying rows in Excel for audit history.
                if any(clean(r.get('Status')).casefold() == 'cancelled' for r in bill_rows):
                    continue
                bill_date = _history_datetime(bill_rows[0].get('Bill Date'))
                # Use the recorded Paid field for every bill type (including Advance),
                # never Final Amount or the line Amount, which may be the full bill value.
                paid = _num(bill_rows[0].get('Paid'))
                if paid <= 0:
                    continue
                # Paid is stored per bill; split it across the bill's items in proportion
                # to line Amount so the displayed item entries sum exactly to Paid.
                amounts = [_num(r.get('Amount')) for r in bill_rows]
                total_amt = sum(amounts)
                shares = []; given = 0.0
                for n, (r, a) in enumerate(zip(bill_rows, amounts)):
                    if n == len(bill_rows) - 1:
                        part = round(paid - given, 2)
                    else:
                        part = round(paid * a / total_amt, 2) if total_amt else round(paid / len(bill_rows), 2)
                    given += part
                    shares.append((clean(r.get('Item')) or 'Item', max(0.0, part)))
                for item_name, part in shares:
                    entries.append({'Bill No': bill_no, 'Bill Date': bill_date, 'Item': item_name, 'Paid': round(part, 2), 'Status': 'Active'})
        finally:
            wb.close()
    entries.sort(key=lambda e: e['Bill Date'] or datetime.min)
    return entries

def amount_paid_since_admission(uhid, admission_date=None):
    """Sum Paid once per bill, only for bills recorded after the patient's Admission bill."""
    return round(sum(e['Paid'] for e in amount_paid_entries(uhid)), 2)

def discharge_bill_date(uhid, admission_date=None):
    """Bill Date (date & time) of the patient's latest Discharge bill, or None."""
    u=clean(uhid).upper(); latest=None
    with LOCK:
        wb=load_workbook(FILE, read_only=True)
        try:
            for r in wb[S5].iter_rows(min_row=2, values_only=True):
                if not r or not r[0]: continue
                row=dict(zip(H5,r))
                if clean(row.get('UHID')).upper()!=u or clean(row.get('Item')).casefold()!='discharge': continue
                bd=_history_datetime(row.get('Bill Date'))
                if bd and (admission_date is None or bd>=admission_date) and (latest is None or bd>latest): latest=bd
        finally: wb.close()
    return latest

def summary_amount_paid(rows, uhid, admission_date=None):
    """Billing Summary Amount Paid: sum of Paid values for bills entered after Admission."""
    return amount_paid_since_admission(uhid, admission_date)

def apply_ward_rent_calculation(rows):
    """Calculate each ward stay from its allotment time until the next ward/event.

    Ward Master Cost is treated as the 24-hour/day rent. A stay over 1 second
    and up to 12 hours costs half a day; over 12 and up to 24 hours costs one
    day. Each complete 24-hour period costs one day, with the remaining period
    priced using the same half-day/full-day thresholds. Admission/Discharge
    bill rows retain their billed amounts.
    """
    if not rows:
        return rows
    ward_rates = {str(w.get('name','')).casefold(): float(w.get('cost') or 0) for w in wards()}
    # Work on copies so callers that use allotment history elsewhere keep raw data.
    out = [dict(r) for r in rows]
    by_patient = {}
    for r in out:
        by_patient.setdefault(str(r.get('UHID','')).upper(), []).append(r)
    now = datetime.now()
    for patient_rows in by_patient.values():
        patient_rows.sort(key=lambda r: (r.get('Allotment Date') or datetime.min, r.get('Ward Name','').casefold()))
        for idx, row in enumerate(patient_rows):
            if row.get('_row_type') == 'bill':
                continue
            ward_name = str(row.get('Ward Name') or '').strip()
            rate = ward_rates.get(ward_name.casefold())
            # Only rows corresponding to a Ward Master ward are rent rows.
            if rate is None:
                continue
            start = _history_datetime(row.get('Allotment Date'))
            if not start:
                continue
            end = _history_datetime(row.get('Discharge Date'))
            if not end:
                # The next recorded event marks the end of this ward stay.
                for nxt in patient_rows[idx+1:]:
                    if nxt.get('_row_type') == 'bill':
                        continue
                    nxt_dt = _history_datetime(nxt.get('Allotment Date'))
                    if nxt_dt and nxt_dt >= start:
                        end = nxt_dt
                        break
            if not end:
                end = now  # currently occupied ward: calculate through the current time
            seconds = max(0.0, (end - start).total_seconds())
            if seconds <= 1:
                days = 0.0
            else:
                full_days = int(seconds // 86400)
                remainder = seconds - full_days * 86400
                days = float(full_days)
                if remainder > 1:
                    if remainder <= 12 * 3600:
                        days += 0.5
                    else:
                        days += 1.0
            row['_Ward Daily Rate'] = rate
            row['_Stay Hours'] = round(seconds / 3600, 2)
            row['Cost'] = round(rate * days, 2)
    return out

def apply_summary_duration_and_cost(rows):
    """Set From to each ward's own allotment time and To to the next event/current time."""
    if not rows:
        return rows
    rates = {str(w.get('name', '')).strip().casefold(): float(w.get('cost') or 0) for w in wards()}
    out = [dict(r) for r in rows]
    by_patient = {}
    for row in out:
        by_patient.setdefault(str(row.get('UHID', '')).upper(), []).append(row)

    now = datetime.now()
    for patient_rows in by_patient.values():
        patient_rows.sort(key=lambda r: (
            _history_datetime(r.get('Allotment Date')) or datetime.max,
            0 if str(r.get('_Bill Item', '')).strip().casefold() == 'admission' else
            2 if str(r.get('_Bill Item', '')).strip().casefold() == 'discharge' else 1,
            int(r.get('_Bill Row') or 0)
        ))
        for idx, row in enumerate(patient_rows):
            current_dt = _history_datetime(row.get('Allotment Date'))
            row['_From Date'] = None
            row['_To Date'] = current_dt
            item = str(row.get('_Bill Item', '')).strip().casefold()
            if row.get('_row_type') == 'bill':
                # Admission/Discharge rows are point-in-time billing events.
                row['_Duration Days'] = 0.0
                continue

            # A ward stay starts at its own allotment timestamp and ends at the
            # next recorded event (another allotment or discharge). If it is the
            # latest event, calculate through the current date and time.
            start = current_dt
            end = None
            if start:
                for nxt in patient_rows[idx + 1:]:
                    nxt_dt = _history_datetime(nxt.get('Allotment Date'))
                    if nxt_dt and nxt_dt >= start:
                        end = nxt_dt
                        break
            if end is None:
                end = now
            row['_From Date'] = start
            row['_To Date'] = end
            seconds = max(0.0, (end - start).total_seconds()) if start else 0.0
            if seconds <= 1:
                days = 0.0
            else:
                full_days = int(seconds // 86400)
                remainder = seconds - full_days * 86400
                days = float(full_days)
                if remainder > 1:
                    days += 0.5 if remainder <= 12 * 3600 else 1.0
            row['_Duration Days'] = days
            ward_name = str(row.get('Ward Name') or '').strip().casefold()
            if ward_name in rates:
                row['_Ward Daily Rate'] = rates[ward_name]
                row['Cost'] = round(days * rates[ward_name], 2)
    return out

def summary_balance(uhid):
    """Billing Summary balance: calculated ward rent and billed Admission/Discharge less payments."""
    u=clean(uhid).upper()
    rows=apply_summary_duration_and_cost(apply_ward_rent_calculation([r for r in billing_summary_rows() if r['UHID'].upper()==u]))
    total=sum(float(r.get('Cost') or 0) for r in rows)
    admission=min((r.get('Allotment Date') for r in rows if str(r.get('Ward Name','')).casefold().startswith('admission') and r.get('Allotment Date')),default=None)
    paid=summary_amount_paid(rows,u,admission)
    return round(total-paid,2)

def admission_doctor(uhid):
    """Doctor on the patient's most recent Admission bill (None when no Admission was billed)."""
    u=clean(uhid).upper(); doc=None
    with LOCK:
        wb=load_workbook(FILE, read_only=True)
        try:
            for r in wb[S5].iter_rows(min_row=2, values_only=True):
                if not r or not r[0]: continue
                row=dict(zip(H5,r))
                if clean(row.get('UHID')).upper()==u and clean(row.get('Item')).casefold()=='admission':
                    doc=clean(row.get('Doctor Name'))
        finally: wb.close()
    return doc

@app.get('/billing/discharge-balance')
def discharge_balance():
    """JSON: pending balance (Billing Summary Total - Amount Paid) used by the Discharge check."""
    u=clean(request.args.get('uhid')).upper()
    if not u: return jsonify({'balance':0,'doctor':''})
    _ad=admission_doctor(u)
    return jsonify({'balance':summary_balance(u),'doctor':_ad or '','has_admission':_ad is not None})

@app.route('/billing/summary', methods=['GET', 'POST'])
def billing_summary():
    """Show ward/room allotment events in a billing-summary style, after patient search."""
    source = request.form if request.method == 'POST' else request.args
    uhid = clean(source.get('uhid'))
    patient = clean(source.get('patient'))
    mobile = clean(source.get('mobile'))
    searched = request.method == 'POST' or clean(source.get('search')) == '1'
    rows = []
    has_identifier = bool(uhid or patient or mobile)
    if searched and has_identifier:
        rows = billing_summary_rows()
        if uhid:
            q = uhid.casefold(); rows = [r for r in rows if q in r['UHID'].casefold()]
        if patient:
            q = patient.casefold(); rows = [r for r in rows if q in r['Patient Name'].casefold()]
        if mobile:
            q = mobile.casefold(); rows = [r for r in rows if q in r['Mobile'].casefold()]
    rows = apply_summary_duration_and_cost(apply_ward_rent_calculation(rows))
    total = sum(float(r.get('Cost') or 0) for r in rows)
    patient_record = globals()['patient'](rows[0]['UHID']) if rows else {}
    if rows and patient_record:
        for _r in rows: _r['Age']=patient_record.get('Age',''); _r['Gender']=patient_record.get('Gender','')
    admission_date = min((r.get('Allotment Date') for r in rows if r.get('Ward Name','').casefold().startswith('admission')), default=None)
    discharge_date = max((r.get('Allotment Date') for r in rows if r.get('Ward Name','').casefold().startswith('discharge')), default=None)
    discharge_date = (discharge_bill_date(rows[0]['UHID'], admission_date) if rows else None) or discharge_date
    amount_paid = summary_amount_paid(rows, rows[0]['UHID'], admission_date) if rows else 0.0
    paid_entries = amount_paid_entries(rows[0]['UHID']) if rows and amount_paid > 0 else []
    return render_template('billing_summary.html', paid_entries=paid_entries, amount_paid=amount_paid, rows=rows, searched=searched and has_identifier,
                           uhid=uhid, patient=patient, mobile=mobile, total=total, patient_record=patient_record,
                           admission_date=admission_date, discharge_date=discharge_date, patient_type='IP')


@app.route('/billing/summary/print')
def billing_summary_print():
    uhid = clean(request.args.get('uhid')); patient = clean(request.args.get('patient')); mobile = clean(request.args.get('mobile'))
    rows = billing_summary_rows()
    if uhid: rows = [r for r in rows if uhid.casefold() in r['UHID'].casefold()]
    if patient: rows = [r for r in rows if patient.casefold() in r['Patient Name'].casefold()]
    if mobile: rows = [r for r in rows if mobile.casefold() in r['Mobile'].casefold()]
    if not (uhid or patient or mobile) or not rows:
        flash('Search for a patient with summary records before printing.', 'error')
        return redirect(url_for('billing_summary', uhid=uhid, patient=patient, mobile=mobile))
    rows = apply_summary_duration_and_cost(apply_ward_rent_calculation(rows))
    total = sum(float(r.get('Cost') or 0) for r in rows)
    patient_record = globals()['patient'](rows[0]['UHID']) or {}
    admission_date = min((r.get('Allotment Date') for r in rows if r.get('Ward Name','').casefold().startswith('admission')), default=None)
    discharge_date = max((r.get('Allotment Date') for r in rows if r.get('Ward Name','').casefold().startswith('discharge')), default=None)
    discharge_date = (discharge_bill_date(rows[0]['UHID'], admission_date) if rows else None) or discharge_date
    settings=app_settings()
    amount_paid = summary_amount_paid(rows, rows[0]['UHID'], admission_date)
    paid_entries = amount_paid_entries(rows[0]['UHID']) if amount_paid > 0 else []
    return render_template('billing_summary_print.html', paid_entries=paid_entries, amount_paid=amount_paid, rows=rows, total=total,
                           search_label=patient or uhid or mobile, search_uhid=uhid, search_patient=patient, search_mobile=mobile, now=datetime.now(),
                           patient_record=patient_record, admission_date=admission_date, discharge_date=discharge_date,
                           patient_type='IP', bill_hospital_name=settings['BILL_HOSPITAL_NAME'],
                           bill_hospital_address=settings['BILL_HOSPITAL_ADDRESS'], bill_hospital_contact=settings['BILL_HOSPITAL_CONTACT'])

@app.route('/billing/summary/pdf')
def billing_summary_pdf():
    uhid = clean(request.args.get('uhid')); patient_name = clean(request.args.get('patient')); mobile = clean(request.args.get('mobile'))
    rows = billing_summary_rows()
    if uhid: rows = [r for r in rows if uhid.casefold() in r['UHID'].casefold()]
    if patient_name: rows = [r for r in rows if patient_name.casefold() in r['Patient Name'].casefold()]
    if mobile: rows = [r for r in rows if mobile.casefold() in r['Mobile'].casefold()]
    if not (uhid or patient_name or mobile) or not rows:
        flash('Search for a patient with summary records before downloading PDF.', 'error')
        return redirect(url_for('billing_summary', uhid=uhid, patient=patient_name, mobile=mobile))
    # A Billing Summary PDF is available only after the patient's discharge is recorded.
    _pdf_admission_date = min((r.get('Allotment Date') for r in rows if r.get('Ward Name','').casefold().startswith('admission')), default=None)
    _pdf_discharge_date = max((r.get('Allotment Date') for r in rows if r.get('Ward Name','').casefold().startswith('discharge')), default=None)
    _pdf_discharge_date = (discharge_bill_date(rows[0]['UHID'], _pdf_admission_date) if rows else None) or _pdf_discharge_date
    if not _pdf_discharge_date:
        flash('Patient not discharged', 'error')
        return redirect(url_for('billing_summary', uhid=uhid, patient=patient_name, mobile=mobile, search='1'))
    rows = apply_summary_duration_and_cost(apply_ward_rent_calculation(rows))
    total = sum(float(r.get('Cost') or 0) for r in rows)
    settings = app_settings()
    buffer = io.BytesIO()
    doc = SimpleDocTemplate(buffer, pagesize=A4, rightMargin=12*mm, leftMargin=12*mm, topMargin=10*mm, bottomMargin=12*mm,
                            title='Billing Summary')
    styles = getSampleStyleSheet()
    styles.add(ParagraphStyle(name='HospitalTitle', parent=styles['Title'], fontName='Helvetica-Bold', fontSize=18, leading=21, alignment=TA_CENTER, spaceAfter=3))
    styles.add(ParagraphStyle(name='HospitalInfo', parent=styles['Normal'], fontSize=9, leading=11, alignment=TA_CENTER))
    styles.add(ParagraphStyle(name='SummaryHeading', parent=styles['Heading2'], fontName='Helvetica-Bold', fontSize=12, alignment=TA_CENTER, spaceBefore=8, spaceAfter=8))
    styles.add(ParagraphStyle(name='PatientInfo', parent=styles['Normal'], fontSize=9, leading=12))
    story=[]
    logo_path = BASE / 'static' / 'andavar_logo.jpeg'
    if logo_path.exists():
        try:
            logo=PDFImage(str(logo_path), width=22*mm, height=22*mm, kind='proportional')
            head=Table([[logo, Paragraph(f"<b>{escape(str(settings['BILL_HOSPITAL_NAME']))}</b><br/>{escape(str(settings['BILL_HOSPITAL_ADDRESS']))}<br/>{escape(str(settings['BILL_HOSPITAL_CONTACT']))}", styles['HospitalInfo'])]], colWidths=[27*mm, 150*mm])
            head.setStyle(TableStyle([('VALIGN',(0,0),(-1,-1),'MIDDLE'),('ALIGN',(1,0),(1,0),'CENTER'),('BOTTOMPADDING',(0,0),(-1,-1),5),('LINEBELOW',(0,0),(-1,-1),0.6,colors.grey)]))
            story.append(head)
        except Exception:
            story.append(Paragraph(escape(str(settings['BILL_HOSPITAL_NAME'])), styles['HospitalTitle']))
            story.append(Paragraph(f"{escape(str(settings['BILL_HOSPITAL_ADDRESS']))}<br/>{escape(str(settings['BILL_HOSPITAL_CONTACT']))}", styles['HospitalInfo']))
    else:
        story.append(Paragraph(escape(str(settings['BILL_HOSPITAL_NAME'])), styles['HospitalTitle']))
        story.append(Paragraph(f"{escape(str(settings['BILL_HOSPITAL_ADDRESS']))}<br/>{escape(str(settings['BILL_HOSPITAL_CONTACT']))}", styles['HospitalInfo']))
    story.append(Paragraph('Billing Summary', styles['SummaryHeading']))
    first=rows[0]
    patient_record = globals()['patient'](first.get('UHID','')) or {}
    admission_date = min((r.get('Allotment Date') for r in rows if r.get('Ward Name','').casefold().startswith('admission')), default=None)
    discharge_date = max((r.get('Allotment Date') for r in rows if r.get('Ward Name','').casefold().startswith('discharge')), default=None)
    discharge_date = (discharge_bill_date(rows[0]['UHID'], admission_date) if rows else None) or discharge_date
    fmt_summary = lambda d: d.strftime('%d-%m-%Y %H:%M:%S') if d else '-'
    amount_paid = summary_amount_paid(rows, first.get('UHID',''), admission_date)
    info = [[Paragraph('<b>UHID:</b>', styles['PatientInfo']), Paragraph(escape(str(first.get('UHID',''))), styles['PatientInfo']), Paragraph('<b>Age/Sex/Type:</b>', styles['PatientInfo']), Paragraph(f"{escape(str(patient_record.get('Age','')))} / {escape(str(patient_record.get('Gender','')))} / IP", styles['PatientInfo'])],
            [Paragraph('<b>Patient Name:</b>', styles['PatientInfo']), Paragraph(escape(str(first.get('Patient Name',''))), styles['PatientInfo']), Paragraph('<b>Mobile:</b>', styles['PatientInfo']), Paragraph(escape(str(first.get('Mobile','') or '-')), styles['PatientInfo'])],
            [Paragraph('<b>Admission Date:</b>', styles['PatientInfo']), Paragraph(fmt_summary(admission_date), styles['PatientInfo']), Paragraph('<b>Discharge Date:</b>', styles['PatientInfo']), Paragraph(fmt_summary(discharge_date), styles['PatientInfo'])]]
    inf=Table(info, colWidths=[33*mm,55*mm,33*mm,56*mm]); inf.setStyle(TableStyle([('VALIGN',(0,0),(-1,-1),'TOP'),('ALIGN',(0,0),(-1,-1),'LEFT'),('BOTTOMPADDING',(0,0),(-1,-1),4)])); story.append(inf); story.append(Spacer(1,3*mm))
    data=[['From','To','Days','Item / Ward','Room No.','Rate / Amount']]
    for r in sorted(rows, key=lambda x: x.get('Allotment Date') or datetime.min):
        raw_from = _history_datetime(r.get('_From Date'))
        raw_dt = _history_datetime(r.get('_To Date'))
        from_text=raw_from.strftime('%d-%m-%Y %H:%M:%S') if raw_from else '-'
        to_text=raw_dt.strftime('%d-%m-%Y %H:%M:%S') if raw_dt else '-'
        duration_days=float(r.get('_Duration Days') or 0)
        data.append([from_text,to_text,f"{duration_days:g}",str(r.get('Ward Name') or '-'),str(r.get('Room Number') or '-'),f"Rs. {float(r.get('Cost') or 0):,.0f}"])
    data.append(['Total','','','','',f"Rs. {total:,.0f}"])
    data.append(['Amount Paid','','','','',f"Rs. {amount_paid:,.0f}"])
    data.append(['Amount to be Paid','','','','',f"Rs. {total-amount_paid:,.0f}"])
    widths=[30*mm,30*mm,14*mm,52*mm,20*mm,33*mm]
    tbl=Table(data,colWidths=widths,repeatRows=1,hAlign='LEFT')
    tbl.setStyle(TableStyle([('BACKGROUND',(0,0),(-1,0),colors.HexColor('#eef2f7')),('TEXTCOLOR',(0,0),(-1,0),colors.HexColor('#1f2937')),('FONTNAME',(0,0),(-1,0),'Helvetica-Bold'),('FONTNAME',(0,-3),(-1,-1),'Helvetica-Bold'),('BACKGROUND',(0,-3),(-1,-1),colors.HexColor('#f8fafc')),('GRID',(0,0),(-1,-1),0.45,colors.HexColor('#cbd5e1')),('VALIGN',(0,0),(-1,-1),'TOP'),('FONTSIZE',(0,0),(-1,-1),8),('LEADING',(0,0),(-1,-1),10),('LEFTPADDING',(0,0),(-1,-1),5),('RIGHTPADDING',(0,0),(-1,-1),5),('TOPPADDING',(0,0),(-1,-1),5),('BOTTOMPADDING',(0,0),(-1,-1),5),('ALIGN',(0,1),(0,-1),'CENTER'),('ALIGN',(2,1),(2,-1),'CENTER'),('ALIGN',(5,1),(5,-1),'RIGHT'),('SPAN',(0,-3),(4,-3)),('SPAN',(0,-2),(4,-2)),('SPAN',(0,-1),(4,-1)),('ALIGN',(0,-3),(4,-1),'RIGHT'),('ALIGN',(5,-3),(5,-1),'RIGHT')]))
    story.append(tbl)
    if amount_paid > 0:
        paid_list = amount_paid_entries(first.get('UHID',''))
        if paid_list:
            story.append(Spacer(1, 6*mm))
            story.append(Paragraph('Amount Paid Summary', styles['SummaryHeading']))
            pdata = [['Bill No','Bill Date','Item','Amount Paid']]
            for e in paid_list:
                pdata.append([e['Bill No'], fmt_summary(e['Bill Date']), e['Item'], f"Rs. {e['Paid']:,.0f}"])
            pdata.append(['Total','','',f"Rs. {amount_paid:,.0f}"])
            ptbl = Table(pdata, colWidths=[34*mm,50*mm,50*mm,42*mm], repeatRows=1, hAlign='LEFT')
            ptbl.setStyle(TableStyle([('BACKGROUND',(0,0),(-1,0),colors.HexColor('#eef2f7')),('FONTNAME',(0,0),(-1,0),'Helvetica-Bold'),('FONTNAME',(0,-1),(-1,-1),'Helvetica-Bold'),('GRID',(0,0),(-1,-1),0.5,colors.HexColor('#9ca3af')),('ALIGN',(3,0),(3,-1),'RIGHT'),('FONTSIZE',(0,0),(-1,-1),8)]))
            story.append(ptbl)
    doc.build(story)
    buffer.seek(0)
    return send_file(buffer, mimetype='application/pdf', as_attachment=True, download_name='Billing_Summary.pdf')

@app.get('/api/billing-patient-check')
def billing_patient_check():
    """Validate that a patient matching the current search belongs on the selected billing screen."""
    mode = clean(request.args.get('mode')).casefold()
    expected = 'IP' if mode in {'inpatient', 'summary'} else 'OP'
    u = clean(request.args.get('uhid')).upper()
    name = clean(request.args.get('patient_name'))
    mobile = clean(request.args.get('mobile'))
    if not (u or name or mobile):
        return jsonify({'ok': False, 'message': 'Enter UHID, Patient Name or Mobile.'})
    if u and not re.fullmatch(r'AMC\d+', u):
        return jsonify({'ok': False, 'message': 'Enter a valid UHID such as AMC25.'})
    if mobile and not MOBILE.fullmatch(mobile):
        return jsonify({'ok': False, 'message': 'Enter a valid 10-digit mobile number.'})
    matches = search_patients(u, name, mobile)
    if not matches:
        return jsonify({'ok': False, 'message': 'No patient found for the entered details.'})
    correct = [p for p in matches if patient_admission_type(p.get('UHID')) == expected]
    # Outpatient Billing also accepts current Inpatients for Advance payments only.
    # The billing page and save route restrict those patients to a single Advance item.
    if not correct and mode == 'outpatient':
        correct = [p for p in matches if patient_admission_type(p.get('UHID')) == 'IP']
        if correct:
            return jsonify({'ok': True, 'message': str(len(correct)) + ' current Inpatient(s) found. Outpatient Billing allows Advance payment only for these patients.'})
    if not correct:
        if mode == 'summary':
            message = 'Billing Summary is available only for current Inpatients.'
        else:
            message = 'Only current ' + ('Inpatients' if expected == 'IP' else 'Outpatients') + ' can be billed here.'
        return jsonify({'ok': False, 'message': message})
    return jsonify({'ok': True, 'message': str(len(correct)) + ' matching ' + ('Inpatient' if expected == 'IP' else 'Outpatient') + '(s) found.'})


def lab_billing_entries():
    """Billable Lab Master entries keyed by casefolded Test Name / Parameter Name.
    Value: (category, name, doctor_share, hospital_share, rate)."""
    entries={}
    for r in test_name_rows():
        try:
            total=float(r.get('Price') or 0); dv=float(r.get('Doctor Share') or 0)
        except (TypeError,ValueError):
            continue
        st=clean(str(r.get('Share Type') or '')).upper()
        ds=round(total*dv/100,2) if st=='PERCENTAGE' else dv
        ds=min(max(ds,0),total); hs=round(total-ds,2)
        if total.is_integer(): total=int(total)
        for key in ('Test Name','Parameter Name'):
            name=clean(str(r.get(key) or ''))
            if name and name.casefold() not in entries:
                entries[name.casefold()]=('Lab',name,ds,hs,total)
    return entries

def _billing_lab_names():
    """Unique billable names configured in Lab Master (test and parameter names)."""
    names=[]; seen=set()
    for row in test_name_rows():
        for field in ('Test Name','Parameter Name'):
            name=clean(str(row.get(field) or ''))
            if name and name.casefold() not in seen:
                seen.add(name.casefold()); names.append(name)
    return names

def _billing_master_items():
    """Unique names from Item Master and Lab Master; no other free-text items."""
    names=[]; seen=set()
    for value in list(item_master_rows()) + _billing_lab_names():
        name=clean(str(value))
        if name and name.casefold() not in seen:
            seen.add(name.casefold()); names.append(name)
    return names

def _billing_lab_items():
    taken={r['Item'].casefold() for r in cost_rates()}|{x.casefold() for x in _billing_master_items()}
    return sorted(({'name':v[1],'rate':v[4]} for k,v in lab_billing_entries().items() if k not in taken), key=lambda x:x['name'].casefold())

@app.route('/billing', methods=['GET','POST'])
@app.route('/bill', methods=['GET','POST'])
@app.route('/bill-billing', methods=['GET','POST'])
@app.route('/bill-outpatient', methods=['GET','POST'])
@app.route('/bill-inpatient', methods=['GET','POST'])
def billing():
    u = clean(request.form.get('uhid') if request.method == 'POST' else request.args.get('uhid')).upper()
    name = clean(request.form.get('patient_name') if request.method == 'POST' else request.args.get('patient_name'))
    mobile = clean(request.form.get('mobile') if request.method == 'POST' else request.args.get('mobile'))
    patient_data = None; results = []
    if u or name or mobile:
        if u and not re.fullmatch(r'AMC\d+', u):
            flash('Please enter a valid UHID such as AMC25.','error')
        elif mobile and not MOBILE.fullmatch(mobile):
            flash('Please enter a valid 10-digit Indian mobile number.','error')
        else:
            results = search_patients(u,name,mobile)
            if not results: flash('No patient found. Please check the UHID, Patient Name or Mobile number.','error')
            elif len(results)==1:
                patient_data=results[0]; u=str(patient_data['UHID']).strip().upper()
    inpatient_mode = (request.path == '/bill-inpatient')
    expected_type = 'IP' if inpatient_mode else 'OP'
    # Outpatient screen may also be used to record an inpatient Advance payment only.
    if results:
        matching_results = [r for r in results if patient_admission_type(r.get('UHID')) == expected_type or (not inpatient_mode and patient_admission_type(r.get('UHID')) == 'IP')]
        if not matching_results:
            flash('Only current ' + ('Inpatients' if inpatient_mode else 'Outpatients') + ' can be billed on this screen.', 'error')
            results = []
            patient_data = None
        else:
            results = matching_results
            if len(results) == 1:
                patient_data = results[0]
                u = str(patient_data['UHID']).strip().upper()
    patient_type = patient_admission_type(u) if patient_data else 'OP'
    return render_template('billing.html', patient=patient_data, search_results=results,
        inpatient_mode=inpatient_mode,
        searched_uhid=u, searched_name=name, searched_mobile=mobile,
        rates=[r for r in cost_rates() if clean(str(r['Item'])).casefold() in {x.casefold() for x in _billing_master_items()}], master_items=_billing_master_items(), lab_items=[], doctors=doctors(), next_bill=next_bill_no(),
        patient_type=patient_type,
        review_logic_enabled=app_settings()['ENABLE_CONSULTATION_REVIEW_LOGIC'],
        review_max_days=app_settings()['REVIEW_MAX_DAYS'])

@app.post('/billing/save')
def save_bill():
    inpatient_mode = clean(request.form.get('billing_mode')).lower() == 'inpatient'
    u=clean(request.form.get('uhid')).upper()
    if not re.fullmatch(r'AMC\d+',u):
        flash('Please select a valid patient before creating a bill.','error'); return redirect('/bill-inpatient' if inpatient_mode else '/bill-outpatient')
    p=patient(u)
    if not p:
        flash('UHID not found. Please enter a valid UHID.','error'); return redirect('/bill-inpatient' if inpatient_mode else '/bill-outpatient')
    current_type = patient_admission_type(u)
    expected_type = 'IP' if inpatient_mode else 'OP'
    if current_type != expected_type and not (not inpatient_mode and current_type == 'IP'):
        flash('Only current ' + ('Inpatients' if inpatient_mode else 'Outpatients') + ' can be billed on this screen.','error')
        return redirect(('/bill-inpatient?uhid=' if inpatient_mode else '/bill-outpatient?uhid=') + u)
    # Inpatient patients may use Outpatient Billing for an Advance payment only.
    try:
        import json as _mode_json
        _mode_entries = _mode_json.loads(request.form.get('bill_items','') or '[]')
        _entry_items = [clean(str(e.get('item',''))).casefold() for e in _mode_entries if isinstance(e, dict)] if isinstance(_mode_entries, list) else []
        if inpatient_mode and 'advance' in _entry_items:
            flash('Advance is available through Outpatient Billing only.','error')
            return redirect('/bill-inpatient?uhid=' + u)
        if not inpatient_mode and current_type == 'IP' and _entry_items != ['advance']:
            flash('For an Inpatient in Outpatient Billing, only a single Advance payment is allowed.','error')
            return redirect('/bill-outpatient?uhid=' + u)
    except Exception:
        if current_type == 'IP' and not inpatient_mode:
            flash('Unable to validate the Inpatient Advance payment. Please try again.','error')
            return redirect('/bill-outpatient?uhid=' + u)
    # Discharge does not require a Payment Method or Payment Type, regardless of balance.
    zero_discharge=False; discharge_only=False
    try:
        import json as _json
        _ents=_json.loads(request.form.get('bill_items','') or '[]')
        if isinstance(_ents,list) and len(_ents)==1 and isinstance(_ents[0],dict) and clean(str(_ents[0].get('item',''))).casefold()=='discharge':
            discharge_only=True
            zero_discharge = round(summary_balance(u),2) <= 0
    except Exception:
        zero_discharge=False
    payment_method=clean(request.form.get('payment_method')).upper()
    payment_type=clean(request.form.get('payment_type')).title()
    if inpatient_mode:
        payment_method='-'
        payment_type='Unpaid'
    if discharge_only and not payment_method: payment_method='-'
    if zero_discharge and payment_method not in {'UPI','CASH'}: payment_method='-'
    if payment_type == 'Unpaid' and not payment_method: payment_method='-'
    if not inpatient_mode and (payment_method not in {'UPI','CASH','-',''} or (payment_type != 'Unpaid' and not discharge_only and not zero_discharge and payment_method not in {'UPI','CASH'})):
        flash('Please select a valid payment method: UPI or Cash. Payment Method is optional only for Unpaid bills.','error'); return redirect(('/bill-inpatient?uhid=' if inpatient_mode else '/billing?uhid=') + u)
    if discharge_only and not payment_type: payment_type='Full'
    if zero_discharge or discharge_only: payment_type='Full'
    if not inpatient_mode and payment_type not in {'Full','Partial'}:
        flash('Please select a valid payment type: Full or Partial.','error'); return redirect(('/bill-inpatient?uhid=' if inpatient_mode else '/billing?uhid=') + u)
    paid_raw=clean(request.form.get('paid') or '0')
    if not inpatient_mode and not re.fullmatch(r'\d+(?:\.\d{1,2})?', paid_raw):
        flash('Please enter a valid Paid amount.','error'); return redirect(('/bill-inpatient?uhid=' if inpatient_mode else '/billing?uhid=') + u)
    requested_paid=float(paid_raw)
    bill_doctor=clean(request.form.get('bill_doctor'))
    doctor_master = doctors()
    raw=request.form.get('bill_items','')
    try:
        import json
        entries=json.loads(raw)
        if not isinstance(entries,list) or not entries: raise ValueError('Please add at least one billing item.')
    except Exception as ex:
        flash(str(ex) or 'Please add at least one billing item.','error'); return redirect(('/bill-inpatient?uhid=' if inpatient_mode else '/billing?uhid=') + u)
    if any(clean(str(e.get('item',''))).casefold()=='advance' for e in entries if isinstance(e,dict)):
        adm_doc=admission_doctor(u)
        if adm_doc is None:
            flash(f'Advance is available only after an Admission bill for {u}.','error'); return redirect(('/bill-inpatient?uhid=' if inpatient_mode else '/billing?uhid=') + u)
        if bill_doctor.casefold()!=adm_doc.casefold():
            flash(f'Advance must be billed with the same Doctor as the Admission bill ({adm_doc}).','error'); return redirect(('/bill-inpatient?uhid=' if inpatient_mode else '/billing?uhid=') + u)
        for e in entries:
            if isinstance(e,dict) and clean(str(e.get('item',''))).casefold()=='advance':
                e_doctor=clean(str(e.get('doctor_name',''))) or bill_doctor
                if e_doctor.casefold()!=adm_doc.casefold():
                    flash(f'Advance must be billed with the same Doctor as the Admission bill ({adm_doc}).','error'); return redirect(('/bill-inpatient?uhid=' if inpatient_mode else '/billing?uhid=') + u)
        balance=summary_balance(u)
        if balance <= 0:
            flash('No outstanding balance is available in Billing Summary (Total - Amount Paid) for this patient.','error'); return redirect(('/bill-inpatient?uhid=' if inpatient_mode else '/billing?uhid=') + u)
        advance_total=0
        for e in entries:
            if not isinstance(e,dict) or clean(str(e.get('item',''))).casefold()!='advance': continue
            try:
                adv_rate=float(e.get('rate'))
                adv_qty=int(e.get('quantity') or 1)
            except (TypeError,ValueError):
                flash('Please enter a valid Advance amount and quantity.','error'); return redirect(('/bill-inpatient?uhid=' if inpatient_mode else '/billing?uhid=') + u)
            if adv_rate < 0 or not adv_rate.is_integer() or adv_qty < 1:
                flash('Advance amount must be a non-negative whole number and quantity must be positive.','error'); return redirect(('/bill-inpatient?uhid=' if inpatient_mode else '/billing?uhid=') + u)
            advance_total += adv_rate * adv_qty
        if advance_total > balance:
            flash(f'Advance amount cannot exceed the outstanding Billing Summary balance of ₹{balance:,.0f} (Total - Amount Paid).','error'); return redirect(('/bill-inpatient?uhid=' if inpatient_mode else '/billing?uhid=') + u)
    if any(clean(str(e.get('item',''))).casefold()=='advance' for e in entries if isinstance(e,dict)) and len(entries)>1:
        flash('Advance must be billed alone. Remove the other items from the bill.','error'); return redirect(('/bill-inpatient?uhid=' if inpatient_mode else '/billing?uhid=') + u)
    if any(clean(str(e.get('item',''))).casefold()=='discharge' for e in entries if isinstance(e,dict)):
        if len(entries)>1:
            flash('Discharge must be billed alone. Remove the other items from the bill.','error'); return redirect(('/bill-inpatient?uhid=' if inpatient_mode else '/billing?uhid=') + u)
        adm_doc=admission_doctor(u)
        for e in entries:
            if isinstance(e,dict) and clean(str(e.get('item',''))).casefold()=='discharge':
                d_name=clean(str(e.get('doctor_name',''))) or bill_doctor
                if adm_doc is None:
                    flash(f'No Admission bill found for {u}. Discharge can be billed only after Admission.','error'); return redirect(('/bill-inpatient?uhid=' if inpatient_mode else '/billing?uhid=') + u)
                if d_name.casefold()!=adm_doc.casefold():
                    flash(f'Discharge must be billed with the same Doctor as the Admission bill ({adm_doc}).','error'); return redirect(('/bill-inpatient?uhid=' if inpatient_mode else '/billing?uhid=') + u)
    with LOCK:
        wb=None
        try:
            wb=load_workbook(FILE); ws=wb[S5]; rate_map={}
            for r in wb[S4].iter_rows(min_row=2, values_only=True):
                category=clean(r[0]) if r and r[0] is not None else ''
                item=clean(r[1]) if len(r)>1 and r[1] is not None else ''
                # Current Cost/Rate Master layout is:
                # Category, Item, Share Type, Doctor Share, Hospital Share, Cost/Rate
                # Older builds may still contain the legacy 7-column layout.
                if len(r) >= 6 and clean(r[2]).upper() in {'CASH','PERCENTAGE'}:
                    share_type=clean(r[2]).upper() or 'CASH'
                    doctor_value=float(r[3] or 0)
                    hospital_value=float(r[4] or 0)
                    cost_rate=round(float(r[5] or 0),2)
                    if share_type == 'PERCENTAGE':
                        doctor_share=_share_amount(doctor_value,share_type,cost_rate)
                        hospital_share=cost_rate-doctor_share
                    else:
                        doctor_share=doctor_value
                        hospital_share=hospital_value
                elif len(r) >= 7:
                    # Legacy: Category, Item, Doctor Share Type, Doctor Share,
                    # Hospital Share Type, Hospital Share, Cost/Rate
                    doctor_type=clean(r[2]).upper() or 'CASH'; doctor_value=float(r[3] or 0)
                    hospital_type=clean(r[4]).upper() or 'CASH'; hospital_value=float(r[5] or 0)
                    cost_rate=round(float(r[6] or 0),2)
                    doctor_share=_share_amount(doctor_value,doctor_type,cost_rate)
                    hospital_share=_share_amount(hospital_value,hospital_type,cost_rate)
                else:
                    raise ValueError('Invalid Cost/Rate Master format.')
                if item and category:
                    rate_map[(category.casefold(),item.casefold())]=(category,item,doctor_share,hospital_share,cost_rate)
            validated=[]
            for entry in entries:
                item_key=clean(str(entry.get('item',''))).casefold()
                doctor_name=clean(str(entry.get('doctor_name',''))) or bill_doctor
                if not doctor_name or not any(clean(d).casefold()==doctor_name.casefold() for d in doctor_master):
                    raise ValueError('Please select a valid doctor for every billing item.')
                rate_key=(doctor_name.casefold(),item_key)
                if rate_key not in rate_map:
                    raise ValueError('No Cost/Rate Master entry exists for '+clean(str(entry.get('item','')))+' and '+doctor_name+'. Please configure it in Cost/Rate Master.')
                category,item_name,unit_doctor_share,unit_hospital_share,rate=rate_map[rate_key]
                if item_key == 'advance':
                    try: rate=float(entry.get('rate'))
                    except (TypeError,ValueError): raise ValueError('Please enter a valid Advance amount.')
                    if rate < 0 or not rate.is_integer(): raise ValueError('Advance amount must be a non-negative whole number.')
                    unit_doctor_share=0
                    unit_hospital_share=rate

                # Apply Consultation/Review date logic only when enabled in Masters → Other settings.
                # Review eligibility uses CALENDAR days, never elapsed hours.
                review_free = False
                settings = app_settings()
                if settings['ENABLE_CONSULTATION_REVIEW_LOGIC'] and item_key == 'review':
                    latest_consult, _ = last_consultation(u, doctor_name)
                    consultation_days = None
                    if latest_consult is not None:
                        consultation_days = (datetime.now().date() - latest_consult.date()).days
                    review_free = (
                        consultation_days is not None
                        and consultation_days >= 0
                        and consultation_days <= settings['REVIEW_MAX_DAYS']
                    )
                    if not review_free:
                        raise ValueError(
                            f"Review is available only when the selected doctor's last consultation "
                            f"was within {settings['REVIEW_MAX_DAYS']} days for this patient."
                        )
                    rate = 0
                    unit_doctor_share = 0
                    unit_hospital_share = 0
                try:
                    quantity = int(entry.get('quantity', 1))
                except (TypeError, ValueError):
                    raise ValueError('Quantity must be a whole number greater than 0.')
                if quantity < 1 or quantity > 10000:
                    raise ValueError('Quantity must be between 1 and 10000.')
                amount=round(rate * quantity,2)
                doctor_share=round(unit_doctor_share * quantity,2)
                hospital_share=round(unit_hospital_share * quantity,2)
                validated.append((category,item_name,doctor_name,rate,amount,doctor_share,hospital_share,quantity))
            subtotal=round(sum(x[4] for x in validated),2)
            discount_type='' if inpatient_mode else clean(request.form.get('discount_type')).upper()
            discount_raw='0' if inpatient_mode else clean(request.form.get('discount'))
            if discount_type and discount_type not in {'PERCENTAGE','AMOUNT'}: raise ValueError('Please select a valid discount type.')
            if discount_type:
                if not re.fullmatch(r'\d+(?:\.\d{1,2})?', discount_raw): raise ValueError('Please enter a valid discount value.')
            else:
                if discount_raw and not re.fullmatch(r'0+(?:\.0{1,2})?', discount_raw): raise ValueError('Please select a Discount Type.')
                discount_raw='0'
            discount=float(discount_raw)
            if discount < 0: raise ValueError('Discount cannot be negative.')
            if discount_type=='PERCENTAGE' and discount>100: raise ValueError('Percentage discount cannot exceed 100%.')
            if discount_type=='AMOUNT' and discount>subtotal: raise ValueError('Discount amount cannot exceed the bill subtotal.')
            discount_amount=round(subtotal*discount/100,2) if discount_type=='PERCENTAGE' else round(discount,2)
            bill_total=round(subtotal-discount_amount,2)
            if inpatient_mode:
                final_amount=0.0
                paid=0.0
                balance=bill_total
            elif payment_type == 'Full':
                final_amount=bill_total
                paid=final_amount
            elif payment_type == 'Unpaid':
                # Preserve the requested display rule: Unpaid has Final Amount zero.
                final_amount=round(requested_paid,2)
                paid=0.0
            else:
                # For Partial bills, Final Amount equals the amount entered in Paid.
                final_amount=round(requested_paid,2)
                paid=final_amount
            if final_amount < 0: raise ValueError('Final Amount cannot be negative.')
            if payment_type == 'Partial' and paid > bill_total:
                raise ValueError('Paid amount cannot exceed the bill total after discount.')
            # Balance represents the unpaid portion of the actual bill total, not
            # Final Amount (which intentionally displays the Partial payment amount).
            balance=round(max(0,bill_total-paid),2)
            # Inpatient charges are summary-only rows; do not assign a bill number.
            bill_no='' if inpatient_mode else next_bill_no()
            bill_date=datetime.now()
            for category,item_name,doctor_name,rate,amount,doctor_share,hospital_share,quantity in validated:
                ws.append([bill_no,bill_date,u,p['PatientName'],p['Mobile'],item_name,doctor_name,category,quantity,rate,amount,doctor_share,hospital_share,discount_type,discount,final_amount,payment_method,payment_type,paid,balance,'Active','',''])
                ws.cell(ws.max_row,2).number_format='dd-mm-yyyy hh:mm:ss'
                for col in (10,11,12,13,15,16,19,20): ws.cell(ws.max_row,col).number_format='#,##0.00'
            # Record every Admission/Discharge billing event with date and time.
            event_items = {clean(x[1]).casefold() for x in validated}
            if event_items.intersection({'admission','discharge'}):
                # Older workbooks may not yet contain the Admission/Discharge log.
                # Create it on demand so billing never fails with KeyError: Worksheet Sheet7 does not exist.
                if S7 not in wb.sheetnames:
                    ws7 = wb.create_sheet(S7)
                    for col, header in enumerate(H7, 1):
                        ws7.cell(1, col, header)
                        ws7.cell(1, col).font = Font(bold=True, color='FFFFFF')
                        ws7.cell(1, col).fill = PatternFill('solid', fgColor='1976D2')
                        ws7.cell(1, col).alignment = Alignment(horizontal='center')
                    ws7.column_dimensions['A'].width = 16
                    ws7.column_dimensions['B'].width = 24
                    ws7.column_dimensions['C'].width = 18
                else:
                    ws7 = wb[S7]
                event_time = bill_date  # same timestamp as the bill so a later cancellation can find this log row
                if ws7.cell(1, 4).value != 'Status':
                    ws7.cell(1, 4).value = 'Status'
                    ws7.cell(1, 4).font = Font(bold=True, color='FFFFFF')
                    ws7.cell(1, 4).fill = PatternFill('solid', fgColor='1976D2')
                    ws7.cell(1, 4).alignment = Alignment(horizontal='center')
                for event in ('admission','discharge'):
                    if event in event_items:
                        ws7.append([u, event_time, event.title(), 'Active'])
                        ws7.cell(ws7.max_row, 2).number_format = 'dd-mm-yyyy hh:mm:ss'
            # When discharged, close the patient's latest open Sheet9 allotment row.
            # Sheet9 remains the only allotment/history store; no Sheet10 is created or used.
            if 'discharge' in event_items and S9 in wb.sheetnames:
                current_ws = wb[S9]
                discharge_time = event_time
                for row_idx in range(current_ws.max_row, 1, -1):
                    if clean(current_ws.cell(row_idx,1).value).upper() != u:
                        continue
                    if current_ws.cell(row_idx,8).value:
                        continue
                    current_ws.cell(row_idx,8).value=discharge_time
                    current_ws.cell(row_idx,8).number_format='dd-mm-yyyy hh:mm:ss'
                    break

            save_workbook(wb); wb.close()
            # Discharge is a backend-only status update: do not open the bill print page.
            if 'discharge' in event_items:
                flash(f'Discharge updated successfully for {u}. Patient status is now OP.','success')
                return redirect('/bill-inpatient' if inpatient_mode else url_for('billing'))
            if inpatient_mode:
                flash(f'Inpatient billed details saved to Billing Summary for {u}. No bill number was generated.','success')
                return redirect(f'/bill-inpatient?uhid={u}')
            flash(f'Bill {bill_no} saved successfully. Final Amount: ₹{final_amount:,.2f}','success')
            return redirect(url_for('view_bill',bill_no=bill_no))
        except Exception as ex:
            if wb is not None:
                try: wb.close()
                except: pass
            flash(errmsg(ex),'error'); return redirect(('/bill-inpatient?uhid=' if inpatient_mode else '/billing?uhid=') + u)

def patient_admission_type(uhid):
    """Return the patient's current billing type: IP after Admission until Discharge, otherwise OP."""
    current = 'OP'
    u = clean(uhid).upper()
    if not u:
        return current
    with LOCK:
        wb = load_workbook(FILE, read_only=True)
        try:
            if S7 not in wb.sheetnames:
                return current
            ws = wb[S7]
            latest_dt = None
            latest_item = None
            for r in ws.iter_rows(min_row=2, values_only=True):
                if clean(r[0]).upper() != u:
                    continue
                if len(r) > 3 and clean(r[3]).casefold() == 'cancelled':
                    continue
                dt = r[1]
                item = clean(r[2]).casefold()
                if isinstance(dt, str):
                    try:
                        dt = datetime.strptime(dt, '%d-%m-%Y %H:%M:%S')
                    except Exception:
                        try: dt = datetime.fromisoformat(dt)
                        except Exception: dt = None
                if dt is not None and (latest_dt is None or dt > latest_dt):
                    latest_dt = dt
                    latest_item = item
            if latest_item == 'admission':
                current = 'IP'
            elif latest_item == 'discharge':
                current = 'OP'
            return current
        finally:
            wb.close()


@app.get('/api/cancel-bill-check/<bill_no>')
def cancel_bill_check(bill_no):
    """Validate a bill number for cancellation when its input loses focus."""
    bill_no = clean(bill_no).upper()
    if not bill_no:
        return jsonify({'ok': False, 'message': 'Enter a bill number.'})
    rows = []
    with LOCK:
        wb = load_workbook(FILE, read_only=True, data_only=True)
        try:
            if S5 in wb.sheetnames:
                for r in wb[S5].iter_rows(min_row=2, values_only=True):
                    if clean(str(r[0] or '')).upper() == bill_no:
                        rows.append(dict(zip(H5, r)))
        finally:
            wb.close()
    if not rows:
        return jsonify({'ok': False, 'message': 'Bill number not found.'})
    bill_dt = rows[0].get('Bill Date')
    if isinstance(bill_dt, datetime):
        bill_day = bill_dt.date()
    elif isinstance(bill_dt, date):
        bill_day = bill_dt
    else:
        try:
            bill_day = datetime.fromisoformat(str(bill_dt)).date()
        except Exception:
            bill_day = None
    if bill_day != date.today():
        return jsonify({'ok': False, 'message': 'Only bills dated today can be cancelled. Previous-date bills cannot be cancelled.'})
    if clean(rows[0].get('Status')).casefold() == 'cancelled':
        return jsonify({'ok': False, 'message': 'This bill is already cancelled.'})
    return jsonify({'ok': True, 'message': 'Valid: this bill is dated today and can be cancelled.'})


@app.route('/bill-cancel', methods=['GET', 'POST'])
def cancel_bill():
    bill_no = clean(request.values.get('bill_no')).upper()
    rows = []
    today = date.today()
    if bill_no:
        with LOCK:
            wb = load_workbook(FILE, read_only=True, data_only=True)
            try:
                if S5 in wb.sheetnames:
                    for r in wb[S5].iter_rows(min_row=2, values_only=True):
                        if clean(str(r[0] or '')).upper() == bill_no:
                            record = dict(zip(H5, r))
                            rows.append(record)
            finally:
                wb.close()
        if not rows:
            flash('Bill number not found.', 'error')
        else:
            bill_dt = rows[0].get('Bill Date')
            if isinstance(bill_dt, datetime):
                bill_day = bill_dt.date()
            elif isinstance(bill_dt, date):
                bill_day = bill_dt
            else:
                try: bill_day = datetime.fromisoformat(str(bill_dt)).date()
                except Exception: bill_day = None
            if bill_day != today:
                flash('Only bills created today can be cancelled. Previous-date bills cannot be cancelled.', 'error')
                rows = []
            elif clean(rows[0].get('Status')).casefold() == 'cancelled':
                flash('This bill is already cancelled.', 'error')
                rows = []
            elif request.method == 'POST' and clean(request.form.get('action')) == 'cancel':
                remarks = clean(request.form.get('remarks'))
                if not remarks:
                    flash('Remarks are mandatory. Please explain the reason for cancellation.', 'error')
                else:
                    with LOCK:
                        wb = load_workbook(FILE)
                        try:
                            ws = wb[S5]
                            target_rows = [i for i in range(2, ws.max_row + 1) if clean(str(ws.cell(i, 1).value or '')).upper() == bill_no]
                            if not target_rows:
                                flash('Bill number not found.', 'error')
                            else:
                                first_date = ws.cell(target_rows[0], 2).value
                                first_day = first_date.date() if isinstance(first_date, datetime) else (first_date if isinstance(first_date, date) else None)
                                if first_day != today:
                                    flash('Only bills created today can be cancelled. Previous-date bills cannot be cancelled.', 'error')
                                elif clean(ws.cell(target_rows[0], 21).value).casefold() == 'cancelled':
                                    flash('This bill is already cancelled.', 'error')
                                else:
                                    for i in target_rows:
                                        ws.cell(i, 21, 'Cancelled')
                                        ws.cell(i, 22, remarks)
                                        ws.cell(i, 23, datetime.now())
                                        ws.cell(i, 23).number_format = 'dd-mm-yyyy hh:mm:ss'
                                    # Mark the matching Admission/Discharge log entries as Cancelled.
                                    if S7 in wb.sheetnames:
                                        ws7 = wb[S7]
                                        if ws7.cell(1, 4).value != 'Status':
                                            ws7.cell(1, 4).value = 'Status'
                                        bill_uhid = clean(ws.cell(target_rows[0], 3).value).upper()
                                        bill_dt = ws.cell(target_rows[0], 2).value
                                        events = {clean(ws.cell(i, 6).value).casefold() for i in target_rows} & {'admission', 'discharge'}
                                        for event in events:
                                            exact, fallback = None, None
                                            for rr in range(ws7.max_row, 1, -1):
                                                if clean(ws7.cell(rr, 1).value).upper() != bill_uhid or clean(ws7.cell(rr, 3).value).casefold() != event:
                                                    continue
                                                if clean(ws7.cell(rr, 4).value).casefold() == 'cancelled':
                                                    continue
                                                edt = ws7.cell(rr, 2).value
                                                if isinstance(edt, datetime) and isinstance(bill_dt, datetime) and abs((edt - bill_dt).total_seconds()) <= 5:
                                                    exact = rr; break
                                                if fallback is None and isinstance(edt, datetime) and edt.date() == today:
                                                    fallback = rr  # older rows logged a few ms after the bill
                                            hit = exact or fallback
                                            if hit:
                                                ws7.cell(hit, 4).value = 'Cancelled'
                                    save_workbook(wb)
                                    flash(f'Bill {bill_no} has been cancelled.', 'success')
                                    rows = []
                        finally:
                            wb.close()
    return render_template('bill_cancel.html', bill_no=bill_no, rows=rows, today=today)


@app.get('/billing/view/<bill_no>')
def view_bill(bill_no):
    bill_no=clean(bill_no).upper()
    with LOCK:
        wb=load_workbook(FILE,read_only=True); rows=[]
        try:
            for r in wb[S5].iter_rows(min_row=2,values_only=True):
                if str(r[0] or '').strip().upper()==bill_no: rows.append(dict(zip(H5,r)))
        finally: wb.close()
    if not rows: flash('Bill not found.','error'); return redirect(url_for('billing'))
    patient_record=patient(rows[0]['UHID']) or {}
    subtotal=sum(float(x['Amount'] or 0) for x in rows)
    discount_type=clean(rows[0].get('Discount Type') or '').upper()
    discount=float(rows[0].get('Discount') or 0)
    stored_final=rows[0].get('Final Amount')
    if stored_final not in (None, ''):
        final_amount=float(stored_final)
    else:
        discount_amount=round(subtotal*discount/100,2) if discount_type=='PERCENTAGE' else round(discount,2)
        discount_amount=min(discount_amount,subtotal)
        final_amount=round(subtotal-discount_amount,2)
    # Show only the discount actually entered; a Partial/Unpaid Final Amount
    # is not a discount and must not be inferred as subtotal minus final amount.
    discount_amount = (round(subtotal * discount / 100, 2) if discount_type == 'PERCENTAGE'
                       else round(discount, 2) if discount_type == 'AMOUNT' else 0.0)
    discount_amount = min(max(0.0, discount_amount), subtotal)
    payment_type=clean(rows[0].get('Payment Type') or '')
    paid_amount=float(rows[0].get('Paid') or 0)
    balance_amount=float(rows[0].get('Balance') if rows[0].get('Balance') not in (None,'') else max(0,final_amount-paid_amount))
    template = 'bill_view_popup.html' if request.args.get('popup') else 'bill_view.html'
    bill_type = patient_admission_type(rows[0]['UHID'])
    return render_template(template,bill_no=bill_no,rows=rows,patient_record=patient_record,subtotal=subtotal,
                           discount_type=discount_type,discount=discount,discount_amount=discount_amount,
                           final_amount=final_amount,amount_words=amount_in_words(final_amount), amount_in_words=amount_in_words, bill_type=bill_type, payment_type=payment_type, paid_amount=paid_amount, balance_amount=balance_amount,
                           is_cancelled=any(clean(x.get('Status')).casefold() == 'cancelled' for x in rows),
                           cancellation_remarks=clean(rows[0].get('Cancellation Remarks') or ''))

@app.get('/api/next-uhid')
def api_u():return {'uhid':next_id()}
if __name__=='__main__':
 try:
  setup()
 except Exception as ex:
  print(f'Warning: workbook setup could not be completed: {ex}')
 Timer(1.0,lambda:webbrowser.open('http://127.0.0.1:5000/')).start()
 # 0.0.0.0 allows other computers on the same LAN/Wi-Fi to connect.
 # From another computer, open: http://<SERVER-PC-IP>:5000
 #app.run(host='0.0.0.0',port=5000,debug=False)
 #app.run(host='192.168.29.154',port=5000)
 app.run(host='0.0.0.0',port=5000)
