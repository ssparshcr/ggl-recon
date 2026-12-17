import os
import re
import glob
from datetime import datetime

try:
    import pypdf
except ImportError:
    import sys
    sys.path.append('/Users/sparshmehta/.gemini/antigravity/scratch/python_packages')
    import pypdf

MONTH_MAP = {
    'jan': '01', 'feb': '02', 'mar': '03', 'apr': '04',
    'may': '05', 'jun': '06', 'jul': '07', 'aug': '08',
    'sep': '09', 'oct': '10', 'nov': '11', 'dec': '12'
}

def normalize_date(date_str):
    """Normalize date strings like '26 Apr, 2026' or '2026-04-26' to YYYY-MM-DD."""
    if not date_str:
        return ''
    date_str = date_str.strip()
    m = re.search(r'(\d{1,2})\s*([A-Za-z]{3}),?\s*(\d{4})', date_str)
    if m:
        day = int(m.group(1))
        mon = MONTH_MAP.get(m.group(2).lower()[:3], '01')
        yr = m.group(3)
        return f'{yr}-{mon}-{day:02d}'
    m2 = re.search(r'(\d{4})[/-](\d{1,2})[/-](\d{1,2})', date_str)
    if m2:
        return f'{m2.group(1)}-{int(m2.group(2)):02d}-{int(m2.group(3)):02d}'
    return date_str


def extract_ggl_party_identity(full_text: str) -> dict:
    """Extract GGL Customer Code (e.g., 2201046) and Buyer GSTIN from any GGL Tax Invoice, Credit Note, or Statement."""
    cno = ''
    m_bill = re.search(r'BILL TO\s*:\s*\(([A-Z0-9-]+)\)', full_text or '', re.I)
    m_cno = re.search(r'Customer No:\s*([A-Z0-9-]+)', full_text or '', re.I)
    if m_bill:
        cno = m_bill.group(1).strip().upper()
    elif m_cno:
        cno = m_cno.group(1).strip().upper()
    if '-' in cno and cno.split('-', 1)[0]:
        cno = cno.split('-', 1)[0].strip()

    gstin = ''
    m_gst = re.search(r'(?:Bill To GSTIN|GSTN No\.?)\s*:\s*([0-9A-Z]{15})', full_text or '', re.I)
    if m_gst:
        gstin = m_gst.group(1).strip().upper()

    return {'customer_no': cno, 'gstin': gstin}


def _extract_quarter_or_month_from_text(text: str, fallback_year: int = 2026) -> str:
    """Resolve GGL quarter tag (YYYY-Q1..Q4) or month tag (YYYY-MM) across any financial year."""
    if not text:
        return ''
    u = text.upper()
    # 1. Explicit Q4 Jan-Mar with 2-digit or 4-digit year (e.g. JAN-MAR27 -> 2026-Q4, JAN-MAR28 -> 2027-Q4)
    q4_m = re.search(r'JAN\s*(?:-|TO)?\s*MAR\s*[- ]?(20\d{2}|\d{2})?', u)
    if q4_m:
        yr_raw = q4_m.group(1)
        if yr_raw:
            cal_yr = int(yr_raw) if len(yr_raw) == 4 else (2000 + int(yr_raw))
            fy_start = cal_yr - 1
            return 'FY25-26-Q4' if fy_start == 2025 else f"{fy_start}-Q4"
        return 'FY25-26-Q4' if fallback_year == 2026 else f"{fallback_year}-Q4"

    for pat, qnum in [
        (r'APR\s*(?:-|TO)?\s*JUN\s*[- ]?(20\d{2}|\d{2})?', 'Q1'),
        (r'JUL\s*(?:-|TO)?\s*SEP\s*[- ]?(20\d{2}|\d{2})?', 'Q2'),
        (r'OCT\s*(?:-|TO)?\s*DEC\s*[- ]?(20\d{2}|\d{2})?', 'Q3'),
    ]:
        qm = re.search(pat, u)
        if qm:
            yr_raw = qm.group(1)
            fy_start = (int(yr_raw) if len(yr_raw) == 4 else (2000 + int(yr_raw))) if yr_raw else fallback_year
            return f"{fy_start}-{qnum}"

    qg = re.search(r'\bQ([1-4])\b', u)
    if qg:
        return f"{fallback_year}-Q{qg.group(1)}"

    # 2. Month + Year (e.g. APR26, SEP 26, JUL-2027, MARCH 28)
    mm = re.search(r'\b(JAN|FEB|MAR|APR|MAY|JUN|JUL|AUG|SEP|SEPT|OCT|NOV|DEC)[A-Z]*\s*[-]?\s*(20\d{2}|\d{2})\b', u)
    if mm:
        mon_k = MONTH_MAP.get(mm.group(1)[:3].lower())
        yr_raw = mm.group(2)
        yr_full = yr_raw if len(yr_raw) == 4 else f"20{yr_raw}"
        if mon_k:
            return f"{yr_full}-{mon_k}"

    # Legacy shorthand 'JUN 2' / 'MONTHLY JUL'
    if 'JUN 2' in u or 'JUN2' in u:
        return f"{fallback_year}-06"
    if 'MONTHLY JUL' in u:
        return f"{fallback_year}-07"
    return ''

def parse_invoice_pdf(pdf_path):
    """Parse a GGL Tax Invoice PDF."""
    reader = pypdf.PdfReader(pdf_path)
    full_text = '\n'.join([p.extract_text() for p in reader.pages])
    
    # 1. Invoice Number & Date
    inv_m = re.search(r'TAX INVOICE\s*:\s*(\w+)\s+INVOICE DATE\s*:\s*(\d{1,2}\s+[A-Za-z]{3},?\s+\d{4})', full_text)
    if not inv_m:
        inv_m = re.search(r'TAX INVOICE\s*:\s*(\w+)\s+INVOICE DATE\s*:\s*([^\n\r]+?)(?:\s+ORIGINAL|\s+DUPLICATE|\s+TRIPLICATE|$)', full_text)
    inv_no = inv_m.group(1) if inv_m else ''
    inv_date_raw = inv_m.group(2).strip() if inv_m else ''
    inv_date = normalize_date(inv_date_raw)
    
    # Month Key e.g. '2026-04'
    month_key = inv_date[:7] if len(inv_date) >= 7 else ''
    
    # Customer and dispatch info
    truck_m = re.search(r'Truck No\.\s*:\s*([^\n]+)', full_text)
    truck_no = truck_m.group(1).strip() if truck_m else ''
    lr_m = re.search(r'LR No\.\s*:\s*([^\n]+)', full_text)
    lr_no = lr_m.group(1).strip() if lr_m else ''
    
    # Surcharges
    fe_m = re.search(r'FUEL AND ENERGY SURCHARGE.*?([\d,]+(?:\.\d+)?)\s*$', full_text, re.MULTILINE)
    pms_m = re.search(r'PRECIOUS METAL SURCHARGE.*?([\d,]+(?:\.\d+)?)\s*$', full_text, re.MULTILINE)
    ins_m = re.search(r'DOMESTIC INSURANCE CHARGES.*?([\d,]+(?:\.\d+)?)\s*$', full_text, re.MULTILINE)
    tot_m = re.search(r'Totals.*?([\d,]+(?:\.\d+)?)\s*$', full_text, re.MULTILINE)
    
    fe = float(fe_m.group(1).replace(',', '')) if fe_m else 0.0
    pms = float(pms_m.group(1).replace(',', '')) if pms_m else 0.0
    ins = float(ins_m.group(1).replace(',', '')) if ins_m else 0.0
    
    # Subtotal and GST
    subtot_m = re.search(r'Invoice Subtotal\s+([\d,]+(?:\.\d+)?)', full_text)
    cgst_m = re.search(r'CGST@9%\s+([\d,]+(?:\.\d+)?)', full_text)
    sgst_m = re.search(r'SGST@9%\s+([\d,]+(?:\.\d+)?)', full_text)
    
    subtotal = float(subtot_m.group(1).replace(',', '')) if subtot_m else 0.0
    cgst = float(cgst_m.group(1).replace(',', '')) if cgst_m else 0.0
    sgst = float(sgst_m.group(1).replace(',', '')) if sgst_m else 0.0
    
    if tot_m:
        total = float(tot_m.group(1).replace(',', ''))
    else:
        total = round(subtotal + cgst + sgst, 2)
        
    # Line items
    lines = full_text.splitlines()
    items = []
    i = 0
    while i < len(lines):
        line = lines[i].strip()
        m = re.match(r'^(\d+)\s+(700\d{5})\s+(\d+(?:\.\d+)?)\s*mm\s*/\s*(\d+)[Xx](\d+)', line)
        if m:
            item_sr = int(m.group(1))
            hsn = m.group(2)
            thickness = float(m.group(3))
            width = int(m.group(4))
            length = int(m.group(5))
            
            i += 1
            desc = lines[i].strip() if i < len(lines) else ''
            
            cases = 0
            sqm = 0.0
            price_sqm = 0.0
            amount = 0.0
            qty = 0
            
            while i < len(lines) - 1:
                i += 1
                curr = lines[i].strip()
                if re.match(r'^\d+\s+700\d{5}', curr) or 'FUEL AND ENERGY' in curr or 'Invoice Subtotal' in curr:
                    i -= 1
                    break
                
                # Check for sqm line
                sqm_m = re.match(r'^(\d+)\s+(\d+\.\d+)\s+(\d+\.\d+)\s+([\d,]+)', curr)
                if sqm_m:
                    cases = int(sqm_m.group(1))
                    sqm = float(sqm_m.group(2))
                    price_sqm = float(sqm_m.group(3))
                    amount = float(sqm_m.group(4).replace(',', ''))
                
                # Check for container / qty line: e.g. '10006626 - 65.000'
                qty_m = re.search(r'-\s*(\d+(?:\.\d+)?)\s*$', curr)
                if qty_m and not sqm_m:
                    qty += int(float(qty_m.group(1)))
            
            if qty == 0 and sqm > 0 and width > 0 and length > 0:
                sheet_sqm = (width * length) / 1000000.0
                qty = int(round(sqm / sheet_sqm))
                
            sqmm = round(sqm * thickness, 4)
            b_rate = round(price_sqm / thickness, 2)
            item_code = 'MIR' if 'Mirror' in desc else 'CLR'
            
            items.append({
                'sr': item_sr,
                'hsn': hsn,
                'item_type': item_code,
                'desc': desc,
                'mm': thickness,
                'width': width,
                'length': length,
                'qty': qty,
                'sqm': sqm,
                'sqmm': sqmm,
                'price_sqm': price_sqm,
                'b_rate': b_rate,
                'billed_amount': amount,
                'agreed_rate': None  # To be input by user
            })
        i += 1

    party_id = extract_ggl_party_identity(full_text)

    return {
        'invoice_no': inv_no,
        'invoice_date': inv_date,
        'month_key': month_key,
        'customer_no': party_id['customer_no'],
        'gstin': party_id['gstin'],
        'truck_no': truck_no,
        'lr_no': lr_no,
        'fe': fe,
        'pms': pms,
        'ins': ins,
        'subtotal': subtotal,
        'cgst': cgst,
        'sgst': sgst,
        'total_amount': total,
        'items': items,
        'source_file': os.path.basename(pdf_path),
        'file_path': pdf_path
    }

def parse_credit_note_pdf(pdf_path):
    """Parse a GGL Credit Note PDF."""
    reader = pypdf.PdfReader(pdf_path)
    full_text = '\n'.join([p.extract_text() for p in reader.pages])
    
    # 1. CN Number and Date
    cn_m = re.search(r'(?:Invoice no\s+Invoice date|CN No\.\s+CN Date)\s*\n\s*(\d{10,14})\s+(\d{1,2}\s+[A-Za-z]{3},?\s+\d{4})', full_text)
    if not cn_m:
        cn_m = re.search(r'(\d{13})\s+(\d{1,2}\s+[A-Za-z]{3},?\s+\d{4})', full_text)
    if not cn_m:
        cn_m = re.search(r'(?:Invoice no\s+Invoice date|CN No\.\s+CN Date)\s*\n\s*(\d+)\s+([^\n]+)', full_text)
        
    cn_no = cn_m.group(1) if cn_m else ''
    cn_date_raw = cn_m.group(2).strip() if cn_m else ''
    cn_date = normalize_date(cn_date_raw)
    
    # 2. Total
    tot_m = re.search(r'Total\s*:\s*([\d,]+(?:\.\d+)?)', full_text)
    total_amount = float(tot_m.group(1).replace(',', '')) if tot_m else 0.0
    
    # 3. Description & Basic Amount
    desc_m = re.search(r'DESCRIPTION\s+AMOUNT\s*\n\s*([^\n]+)', full_text)
    desc_line = desc_m.group(1).strip() if desc_m else ''
    
    amt_m = re.search(r'([\d,]+(?:\.\d+)?)\s*$', desc_line)
    basic_amount = float(amt_m.group(1).replace(',', '')) if amt_m else round(total_amount / 1.18, 2)
    clean_desc = re.sub(r'[\d,]+(?:\.\d+)?\s*$', '', desc_line).strip()
    
    lines = full_text.splitlines()
    desc_start = False
    extra_lines = []
    for l in lines:
        if 'DESCRIPTION AMOUNT' in l or ('DESCRIPTION' in l and 'AMOUNT' in l):
            desc_start = True
            continue
        if desc_start:
            if any(k in l for k in ['SGST', 'CGST', 'IGST', 'TOEMAIL', 'PRINTER', 'Page', 'Total :']):
                break
            line_s = l.strip()
            if line_s and not any(k in line_s for k in ['BILL TO', 'Customer Order', 'Place of Supply', 'PAN Number', 'GSTN No', 'MEHTA IMPEX', 'VADODARA']):
                if line_s != clean_desc and line_s != desc_line:
                    extra_lines.append(line_s)
    if extra_lines:
        clean_desc += ' | ' + ' '.join(extra_lines)
    
    # 4. Accurate Classification (Quarterly/Annual Tonnage Incentives vs Monthly Invoice RD)
    full_upper = (full_text + ' ' + clean_desc).upper()
    is_cd = any(k in full_upper for k in ['CASH DISCOUNT', 'CDCN', 'C D '])
    is_qtr_tonnage = any(k in full_upper for k in ['QTR', 'QTRLY', 'QUARTERLY', 'JULTOSEP', 'JUL TO SEP', 'JAN-MAR', 'TONNAGE', 'ANNUAL'])
    is_fe = any(k in full_upper for k in ['F&E', 'ENERGY', 'EDIFF'])
    is_pms = any(k in full_upper for k in ['PRECIOUS METAL', 'PMS'])

    if is_cd:
        cn_type = 'CD'
    elif is_qtr_tonnage:
        cn_type = 'TONNAGE'
    elif is_fe:
        cn_type = 'FE_ADJ'
    elif is_pms:
        cn_type = 'PMS_RET'
    elif 'ADDITIONAL RATE DIFFERENCE' in full_upper or 'ADD. R D' in full_upper or re.search(r'\bARD\b', full_upper):
        cn_type = 'ARD'
    elif 'RATE DIFF' in full_upper or 'RATE DIFFERENCE' in full_upper or ' R D' in full_upper:
        cn_type = 'RD'
    elif 'DAMAGE' in full_upper:
        cn_type = 'DAMAGE'
    else:
        cn_type = 'OTHER'

    # 5. Target Month & Earned Period Extraction
    # If clean_desc has a '|', the part after '|' has the specific line-item reference (e.g. "ARD JUL26")
    # while the part before '|' is just GGL's boilerplate header (e.g. "Additional Rate Difference for Aug-2026").
    parts = clean_desc.split('|', 1)
    search_texts = [parts[1].upper(), parts[0].upper()] if len(parts) > 1 else [clean_desc.upper()]
    cn_fy_fallback = 2026
    if cn_date and len(cn_date) >= 7:
        try:
            cy, cm = int(cn_date[:4]), int(cn_date[5:7])
            cn_fy_fallback = cy if cm >= 4 else cy - 1
        except Exception:
            cn_fy_fallback = 2026

    earned_period = ''
    for text in search_texts:
        ep_hit = _extract_quarter_or_month_from_text(text, fallback_year=cn_fy_fallback)
        if ep_hit:
            earned_period = ep_hit
            break

    target_month = ''
    # Check invoice reference e.g. "F&E200001303" or "EDIFF200002138" or "2026200004977"
    ref_inv = ''
    ref_m = re.search(r'(?:F&E|EDIFF|INV)?(20\d{7,11})', clean_desc)
    if ref_m:
        raw_ref = ref_m.group(1)
        # Normalize to 13-digit invoice number if known
        known_inv_months = {
            '2026200000536': '2026-04', '200000536': '2026-04',
            '2026200001303': '2026-05', '200001303': '2026-05',
            '2026200002138': '2026-06', '200002138': '2026-06',
            '2026200003174': '2026-07', '200003174': '2026-07',
            '2026200003536': '2026-07', '200003536': '2026-07',
            '2026200004977': '2026-09', '200004977': '2026-09',
        }
        for k_inv, k_month in known_inv_months.items():
            if (raw_ref in k_inv or k_inv in raw_ref) and (len(raw_ref) == len(k_inv) or cn_fy_fallback == 2026):
                ref_inv = k_inv if len(k_inv) == 13 else f"2026{k_inv}"
                target_month = k_month
                earned_period = k_month
                break
        if not ref_inv:
            ref_inv = raw_ref

    # If target_month still empty, use earned_period if it represents a specific month (YYYY-MM)
    if not target_month and earned_period and re.match(r'^\d{4}-\d{2}$', earned_period):
        target_month = earned_period
    elif not target_month and is_qtr_tonnage and earned_period:
        target_month = earned_period
    elif not target_month:
        m_match = re.search(r'(?:for\s+)([A-Za-z]{3})[- ]?(\d{4}|\d{2})', clean_desc, re.IGNORECASE)
        if not m_match:
            m_match = re.search(r'\b(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*[- ]?(\d{4}|\d{2})\b', clean_desc, re.IGNORECASE)
        if m_match:
            mon_str = m_match.group(1).lower()[:3]
            yr_str = m_match.group(2)
            if len(yr_str) == 2:
                yr_str = '20' + yr_str
            if mon_str in MONTH_MAP:
                target_month = f'{yr_str}-{MONTH_MAP[mon_str]}'

    # If target_month still empty, default to CN issue month
    if not target_month and cn_date:
        target_month = cn_date[:7]
    if not earned_period:
        earned_period = target_month

    party_id = extract_ggl_party_identity(full_text)

    return {
        'cn_no': cn_no,
        'cn_date': cn_date,
        'target_month': target_month,
        'earned_period': earned_period,
        'ref_invoice': ref_inv,
        'customer_no': party_id['customer_no'],
        'gstin': party_id['gstin'],
        'cn_type': cn_type,
        'desc': clean_desc,
        'basic_amount': basic_amount,
        'total_amount': total_amount,
        'source_file': os.path.basename(pdf_path),
        'file_path': pdf_path
    }

def parse_ledger_pdf(pdf_path):
    """Parse a GGL Statement of Account / Ledger PDF."""
    reader = pypdf.PdfReader(pdf_path)
    full_text = '\n'.join([p.extract_text() for p in reader.pages])
    
    entries = []
    opening_bal = 0.0
    closing_bal = 0.0
    customer_no = ''
    customer_name = ''
    period_str = ''

    cno_m = re.search(r'Customer No:\s*([^\n\r]+)', full_text)
    if cno_m:
        customer_no = cno_m.group(1).strip()
        # Next line on GGL statements is typically the customer firm name
        after_lines = [l.strip() for l in full_text[cno_m.end():].splitlines() if l.strip()]
        if after_lines and not after_lines[0].upper().startswith(('PHONE', 'CONTACT', 'PRINTED', 'STATEMENT')):
            customer_name = after_lines[0]
    per_m = re.search(r'Period From:\s*([^\n\r]+)', full_text)
    if per_m:
        period_str = re.sub(r'\s+', ' ', per_m.group(1)).strip()
    
    # Opening balance
    ob_m = re.search(r'Opening Balance\s+([-\d,]+\.?\d*)', full_text)
    if ob_m:
        opening_bal = float(ob_m.group(1).replace(',', ''))
        
    # Closing balance
    cb_m = re.search(r'Closing Balance:\s*([-\d,]+\.?\d*)', full_text)
    if cb_m:
        closing_bal = float(cb_m.group(1).replace(',', ''))
        
    lines = full_text.splitlines()
    for line in lines:
        m = re.match(r'^\s*(\d{2}-\d{2}-\d{4})\s+(CNT|INV|PAY)\s+([^\s]+)\s+([\d,]+\.?\d*)\s+([-\d,]+\.?\d*)\s*(.*)', line)
        if m:
            dt, doc_type, doc_no, amt, bal, rem = m.groups()
            dr = float(amt.replace(',', '')) if doc_type == 'INV' else None
            cr = float(amt.replace(',', '')) if doc_type in ['CNT', 'PAY'] else None
            bal_val = float(bal.replace(',', ''))
            entries.append({
                'date': dt,
                'type': doc_type,
                'doc_no': doc_no,
                'dr': dr,
                'cr': cr,
                'balance': bal_val,
                'remarks': rem.strip()
            })
            
    party_id = extract_ggl_party_identity(full_text)
    if not customer_no and party_id['customer_no']:
        customer_no = party_id['customer_no']

    return {
        'opening_balance': opening_bal,
        'closing_balance': closing_bal,
        'customer_no': customer_no,
        'gstin': party_id['gstin'],
        'customer_name': customer_name,
        'period': period_str,
        'entries': entries,
        'source_file': os.path.basename(pdf_path)
    }

def classify_pdf_type(pdf_path):
    """
    Auto-detect whether an uploaded GGL PDF is:
      - 'ledger' (GGL Official Statement of Account)
      - 'bill'   (GGL Tax Invoice / Dispatch Bill)
      - 'cn'     (GGL Credit Note)
      - None     (Unrecognized PDF)
    Checked in strict priority order: Ledger -> Invoice -> Credit Note.
    """
    reader = pypdf.PdfReader(pdf_path)
    full_text = '\n'.join([p.extract_text() or '' for p in reader.pages])
    upper_text = full_text.upper()

    is_ledger = bool(re.search(r'^\s*\d{2}-\d{2}-\d{4}\s+(CNT|INV|PAY)\s+', full_text, re.M)) or (
        'CLOSING BALANCE:' in upper_text and 'OPENING BALANCE' in upper_text
    )
    if is_ledger:
        return 'ledger'

    is_bill = (
        'TAX INVOICE' in upper_text
        and 'INVOICE DATE' in upper_text
        and ('FUEL AND ENERGY' in upper_text or 'INVOICE SUBTOTAL' in upper_text)
    )
    if is_bill:
        return 'bill'

    is_cn = (
        'CREDIT NOTE' in upper_text
        or bool(re.search(r'(?:Invoice no\s+Invoice date|CN No\.\s+CN Date)\s*\n\s*\d{10,14}', full_text))
        or ('DESCRIPTION' in upper_text and ('RATE DIFF' in upper_text or 'CASH DISCOUNT' in upper_text or 'PRECIOUS METAL' in upper_text))
    )
    if is_cn:
        return 'cn'

    return None


def scan_all_data(root_dir):
    """Scans all monthly folders for bills and credit notes."""
    invoices = []
    credit_notes = []
    
    bill_paths = glob.glob(os.path.join(root_dir, '**/BILL/*.pdf'), recursive=True) + \
                 glob.glob(os.path.join(root_dir, '**/BILL/*.PDF'), recursive=True)
    for bp in sorted(bill_paths):
        try:
            inv = parse_invoice_pdf(bp)
            if inv['invoice_no']:
                invoices.append(inv)
        except Exception as e:
            print(f"Error parsing invoice {bp}: {e}")
            
    cn_paths = glob.glob(os.path.join(root_dir, '**/CN/*.pdf'), recursive=True) + \
               glob.glob(os.path.join(root_dir, '**/CN/*.PDF'), recursive=True)
    for cp in sorted(cn_paths):
        try:
            cn = parse_credit_note_pdf(cp)
            if cn['cn_no']:
                credit_notes.append(cn)
        except Exception as e:
            print(f"Error parsing CN {cp}: {e}")
            
    invoices.sort(key=lambda x: x['invoice_date'])
    credit_notes.sort(key=lambda x: x['cn_date'])
    
    return invoices, credit_notes
