import os
import re
import json
import time
import threading
from datetime import datetime

class ReconEngine:
    def __init__(self, data_file=None, firm_id='mehta_impex'):
        base_dir = os.path.dirname(os.path.abspath(__file__))
        default_data_file = os.path.join(base_dir, 'data', 'recon_state.json')
        self.data_file = data_file or os.environ.get('DATA_FILE', default_data_file)
        self.firm_id = (firm_id or 'mehta_impex').strip().lower()
        self.lock = threading.RLock()
        self.invoices = {}       # inv_no -> invoice dict
        self.credit_notes = {}   # cn_no -> cn dict
        self.ledger = {}         # parsed official statement ledger
        self.load()

    def load(self):
        with self.lock:
            if os.path.exists(self.data_file):
                try:
                    with open(self.data_file, 'r') as f:
                        data = json.load(f)
                        self.invoices = data.get('invoices', {})
                        self.credit_notes = data.get('credit_notes', {})
                        self.ledger = data.get('ledger', {})
                    self._resolve_credit_notes()
                    changed_defaults = self._apply_default_assumed_rates()
                    if changed_defaults:
                        for inv_no in changed_defaults:
                            self.calculate_invoice(inv_no)
                        self.save()
                except Exception as e:
                    print(f"Error loading state: {e}")

    def _resolve_credit_notes(self):
        """
        Deterministic safety resolution of credit notes:
        1. Ensures invoice-referenced credit notes are mapped exclusively to their referenced invoice
           and that invoice's dispatch month.
        2. Ensures earned periods (e.g. MAY26, JUN 2, ARD JUL26, ARD SEP26) are strictly mapped.
        3. Isolates F&E (FE_ADJ) and PMS (PMS_RET) credit notes.
        """
        for cn_no, cn in self.credit_notes.items():
            desc = (cn.get('desc') or '').upper()
            cntype = cn.get('cn_type', '')

            # Fix mistaken ARD classification when substring 'ARD' matched MODIGUARD/GUARDIAN
            if cntype == 'ARD' and 'RATE DIFF' in desc and 'ADDITIONAL' not in desc and not re.search(r'\bARD\b|\bADD\.?\s*R\s*D\b', desc):
                cn['cn_type'] = 'RD'
                cntype = 'RD'

            # Classify surcharge types
            if 'F&E' in desc or 'ENERGY' in desc or 'EDIFF' in desc or cntype == 'FE_ADJ':
                cn['cn_type'] = 'FE_ADJ'
                cntype = 'FE_ADJ'
            elif 'PMS' in desc or cntype == 'PMS_RET':
                cn['cn_type'] = 'PMS_RET'
                cntype = 'PMS_RET'
            elif any(k in desc for k in ['QTR', 'QTRLY', 'QUARTERLY', 'YEAR', 'ANNUAL', 'TONNAGE']) or cntype == 'TONNAGE':
                cn['cn_type'] = 'TONNAGE'
                cn['is_tonnage_incentive'] = True
                cntype = 'TONNAGE'

            # Invoice reference detection
            ref = cn.get('ref_invoice', '')
            if not ref:
                m_ref = re.search(r'(?:F&E|EDIFF|INV)?(20\d{7,11})', cn.get('desc', ''))
                if m_ref:
                    ref = m_ref.group(1)

            matched_inv = None
            if ref:
                for inv_no, inv in self.invoices.items():
                    if ref in inv_no or inv_no in ref:
                        matched_inv = inv
                        cn['ref_invoice'] = inv_no
                        cn['target_month'] = inv.get('month_key')
                        cn['earned_period'] = inv.get('month_key')
                        break

            # If not linked to a specific invoice, resolve target_month from earned period / description
            if not matched_inv:
                parts = desc.split('|', 1)
                search_texts = [parts[1], parts[0]] if len(parts) > 1 else [desc]
                
                if cntype == 'TONNAGE':
                    for t in search_texts:
                        if 'JAN-MAR27' in t or 'JANTOMAR27' in t or 'Q4' in t:
                            cn['target_month'] = '2026-Q4'; break
                        elif 'JAN-MAR' in t:
                            cn['target_month'] = 'FY25-26-Q4'; break
                        elif 'APR-JUN' in t or 'APRTOJUN' in t or 'Q1' in t:
                            cn['target_month'] = '2026-Q1'; break
                        elif 'JULTOSEP' in t or 'JUL-SEP' in t or 'JUL TO SEP' in t or 'Q2' in t:
                            cn['target_month'] = '2026-Q2'; break
                        elif 'OCT-DEC' in t or 'OCTTODEC' in t or 'OCT TO DEC' in t or 'Q3' in t:
                            cn['target_month'] = '2026-Q3'; break
                else:
                    found_month = False
                    for t in search_texts:
                        if any(k in t for k in ['MAR27', 'MAR 27', 'MAR-2027', 'MARCH 27']):
                            cn['target_month'] = '2027-03'; found_month = True; break
                        elif any(k in t for k in ['FEB27', 'FEB 27', 'FEB-2027', 'FEBRUARY 27']):
                            cn['target_month'] = '2027-02'; found_month = True; break
                        elif any(k in t for k in ['JAN27', 'JAN 27', 'JAN-2027', 'JANUARY 27']):
                            cn['target_month'] = '2027-01'; found_month = True; break
                        elif any(k in t for k in ['DEC26', 'DEC 26', 'DEC-2026', 'DECEMBER 26']):
                            cn['target_month'] = '2026-12'; found_month = True; break
                        elif any(k in t for k in ['NOV26', 'NOV 26', 'NOV-2026', 'NOVEMBER 26']):
                            cn['target_month'] = '2026-11'; found_month = True; break
                        elif any(k in t for k in ['OCT26', 'OCT 26', 'OCT-2026', 'OCTOBER 26']):
                            cn['target_month'] = '2026-10'; found_month = True; break
                        elif any(k in t for k in ['SEP26', 'SEP 26', 'SEP-2026', 'ARD SEP26']):
                            cn['target_month'] = '2026-09'; found_month = True; break
                        elif any(k in t for k in ['AUG26', 'AUG 26', 'AUG-2026']):
                            cn['target_month'] = '2026-08'; found_month = True; break
                        elif any(k in t for k in ['JUL26', 'JUL -2026', 'JULY 26', 'JUL-2026', 'ARD JUL26', 'MONTHLY JUL']):
                            cn['target_month'] = '2026-07'; found_month = True; break
                        elif any(k in t for k in ['JUN26', 'JUN 26', 'JUNE 26', 'JUN-2026', 'JUN 2', 'JUN2']):
                            cn['target_month'] = '2026-06'; found_month = True; break
                        elif any(k in t for k in ['MAY26', 'MAY 26', 'MAY-2026']):
                            cn['target_month'] = '2026-05'; found_month = True; break
                        elif any(k in t for k in ['APR26', 'APR 26', 'APR-2026', 'APRIL 26']):
                            cn['target_month'] = '2026-04'; found_month = True; break
                    if not found_month:
                        if cn.get('earned_period') and re.match(r'^\d{4}-\d{2}$', cn.get('earned_period')):
                            cn['target_month'] = cn['earned_period']
                        elif not cn.get('target_month') and cn.get('cn_date'):
                            cn['target_month'] = cn['cn_date'][:7]

    def save(self):
        with self.lock:
            os.makedirs(os.path.dirname(self.data_file), exist_ok=True)
            extra = {}
            if os.path.exists(self.data_file):
                try:
                    with open(self.data_file, 'r') as ef:
                        prev = json.load(ef)
                        if isinstance(prev, dict) and 'ledger_25_26' in prev:
                            extra['ledger_25_26'] = prev['ledger_25_26']
                except Exception:
                    pass
            payload = {
                'invoices': self.invoices,
                'credit_notes': self.credit_notes,
                'ledger': self.ledger,
                'last_updated': datetime.now().isoformat()
            }
            payload.update(extra)
            tmp_file = f"{self.data_file}.tmp.{os.getpid()}.{threading.get_ident()}.{time.time_ns()}"
            with open(tmp_file, 'w') as f:
                json.dump(payload, f, indent=2)
                f.flush()
                os.fsync(f.fileno())
            os.replace(tmp_file, self.data_file)

    def set_ledger(self, ledger_dict):
        self.ledger = ledger_dict
        self.save()

    def get_audit_report(self):
        if not self.ledger or not self.ledger.get('entries'):
            unlisted_invs = [
                {
                    'doc_no': inv_no,
                    'date': inv.get('invoice_date', ''),
                    'month_key': inv.get('month_key', ''),
                    'amount': inv.get('total_amount', 0.0),
                    'has_rates': bool(inv.get('has_rates')),
                }
                for inv_no, inv in sorted(self.invoices.items(), key=lambda x: x[1].get('invoice_date', ''))
            ]
            unlisted_cns = [
                {
                    'doc_no': cn_no,
                    'date': cn.get('cn_date', ''),
                    'target_month': cn.get('target_month', ''),
                    'cn_type': cn.get('cn_type', ''),
                    'amount': cn.get('total_amount', 0.0),
                    'desc': cn.get('desc', ''),
                }
                for cn_no, cn in sorted(self.credit_notes.items(), key=lambda x: x[1].get('cn_date', ''))
            ]
            return {
                'has_ledger': False,
                'total_ledger_invs': 0,
                'matched_invs': 0,
                'missing_invs': [],
                'total_ledger_cns': 0,
                'matched_cns': 0,
                'missing_cns': [],
                'total_missing_docs': 0,
                'unlisted_invs': unlisted_invs,
                'unlisted_cns': unlisted_cns,
                'total_unlisted_docs': len(unlisted_invs) + len(unlisted_cns),
                'closing_balance': 0.0,
            }
            
        uploaded_invs = {str(k).strip() for k in self.invoices.keys()}
        uploaded_cns = {str(k).strip() for k in self.credit_notes.keys()}
        ledger_invs = []
        missing_invs = []
        matched_invs = []
        ledger_cns = []
        missing_cns = []
        matched_cns = []
        ledger_inv_nos = set()
        ledger_cn_nos = set()
        
        for entry in self.ledger['entries']:
            etype = entry.get('type')
            doc_no = str(entry.get('doc_no', '')).strip()
            if etype == 'INV':
                ledger_inv_nos.add(doc_no)
                ledger_invs.append(entry)
                if doc_no in uploaded_invs:
                    matched_invs.append(entry)
                else:
                    missing_invs.append(entry)
            elif etype == 'CNT':
                ledger_cn_nos.add(doc_no)
                ledger_cns.append(entry)
                if doc_no in uploaded_cns:
                    matched_cns.append(entry)
                else:
                    missing_cns.append(entry)

        unlisted_invs = [
            {
                'doc_no': str(inv_no).strip(),
                'date': inv.get('invoice_date', ''),
                'month_key': inv.get('month_key', ''),
                'amount': inv.get('total_amount', 0.0),
                'has_rates': bool(inv.get('has_rates')),
            }
            for inv_no, inv in sorted(self.invoices.items(), key=lambda x: x[1].get('invoice_date', ''))
            if str(inv_no).strip() not in ledger_inv_nos
        ]
        unlisted_cns = [
            {
                'doc_no': str(cn_no).strip(),
                'date': cn.get('cn_date', ''),
                'target_month': cn.get('target_month', ''),
                'cn_type': cn.get('cn_type', ''),
                'amount': cn.get('total_amount', 0.0),
                'desc': cn.get('desc', ''),
            }
            for cn_no, cn in sorted(self.credit_notes.items(), key=lambda x: x[1].get('cn_date', ''))
            if str(cn_no).strip() not in ledger_cn_nos
        ]
                    
        return {
            'has_ledger': True,
            'total_ledger_invs': len(ledger_invs),
            'matched_invs': len(matched_invs),
            'missing_invs': missing_invs,
            'total_ledger_cns': len(ledger_cns),
            'matched_cns': len(matched_cns),
            'missing_cns': missing_cns,
            'total_missing_docs': len(missing_invs) + len(missing_cns),
            'unlisted_invs': unlisted_invs,
            'unlisted_cns': unlisted_cns,
            'total_unlisted_docs': len(unlisted_invs) + len(unlisted_cns),
            'closing_balance': self.ledger.get('closing_balance', 0.0)
        }

    def add_invoice(self, inv_dict):
        inv_no = inv_dict['invoice_no']
        if inv_no in self.invoices:
            existing_items = {it['sr']: (it.get('agreed_rate'), it.get('rate_source')) for it in self.invoices[inv_no].get('items', [])}
            for it in inv_dict.get('items', []):
                if it['sr'] in existing_items and existing_items[it['sr']][0] is not None:
                    it['agreed_rate'] = existing_items[it['sr']][0]
                    if existing_items[it['sr']][1]:
                        it['rate_source'] = existing_items[it['sr']][1]
            if 'paid_amount' in self.invoices[inv_no]:
                inv_dict['paid_amount'] = self.invoices[inv_no]['paid_amount']
            if 'payment_date' in self.invoices[inv_no]:
                inv_dict['payment_date'] = self.invoices[inv_no]['payment_date']
            if 'cd_eligible' in self.invoices[inv_no]:
                inv_dict['cd_eligible'] = self.invoices[inv_no]['cd_eligible']
        else:
            inv_dict['cd_eligible'] = round(inv_dict['total_amount'] * 0.03, 2)
            
        self.invoices[inv_no] = inv_dict
        self._resolve_credit_notes()
        self._apply_default_assumed_rates(inv_no)
        self.calculate_invoice(inv_no)
        self.save()
        return inv_no

    def _get_recent_assumed_rate(self, item_type, mm, before_date='', exclude_inv_no=None):
        """
        Return the most recent user-confirmed agreed rate for (item_type, mm),
        falling back to the most recent confirmed rate for item_type, then
        historical average confirmed rate.
        """
        confirmed_rows = []
        sorted_invs = sorted(
            self.invoices.items(),
            key=lambda x: (x[1].get('invoice_date', ''), x[0])
        )
        for k, inv in sorted_invs:
            if exclude_inv_no and k == exclude_inv_no:
                continue
            inv_dt = inv.get('invoice_date', '')
            for it in inv.get('items', []):
                ar = it.get('agreed_rate')
                if ar is not None and it.get('rate_source') != 'assumed':
                    confirmed_rows.append((
                        inv_dt,
                        k,
                        (it.get('item_type') or '').upper(),
                        float(it.get('mm') or 0.0),
                        float(ar),
                        float(it.get('b_rate') or 0.0),
                    ))

        if not confirmed_rows:
            return None

        it_type_u = (item_type or '').upper()
        mm_f = float(mm or 0.0)

        for pool in (
            [r for r in confirmed_rows if not before_date or not r[0] or r[0] <= before_date],
            confirmed_rows
        ):
            exact_mm = [r for r in pool if r[2] == it_type_u and abs(r[3] - mm_f) < 0.05]
            if exact_mm:
                return round(exact_mm[-1][4], 2)
            same_cat = [r for r in pool if r[2] == it_type_u]
            if same_cat:
                return round(same_cat[-1][4], 2)

        return round(sum(r[4] for r in confirmed_rows) / len(confirmed_rows), 2)

    def _apply_default_assumed_rates(self, target_inv_no=None):
        """
        Populate unrated invoice items (or items marked as 'assumed') with the
        most recent confirmed discussed rate so newly uploaded invoices calculate
        immediately instead of leaving zero/blank amounts.
        """
        updated_invs = []
        targets = [target_inv_no] if target_inv_no else list(self.invoices.keys())
        for inv_no in targets:
            inv = self.invoices.get(inv_no)
            if not inv:
                continue
            inv_dt = inv.get('invoice_date', '')
            inv_changed = False
            for it in inv.get('items', []):
                if it.get('agreed_rate') is None or it.get('rate_source') == 'assumed':
                    default_rate = self._get_recent_assumed_rate(
                        it.get('item_type'),
                        it.get('mm'),
                        before_date=inv_dt,
                        exclude_inv_no=inv_no,
                    )
                    if default_rate is None and it.get('b_rate') is not None:
                        default_rate = round(float(it.get('b_rate')), 2)
                    if default_rate is not None:
                        if it.get('agreed_rate') != default_rate or it.get('rate_source') != 'assumed':
                            inv_changed = True
                        it['agreed_rate'] = default_rate
                        it['rate_source'] = 'assumed'
            has_assumed = any(it.get('rate_source') == 'assumed' for it in inv.get('items', []))
            if inv.get('rates_assumed') != has_assumed:
                inv['rates_assumed'] = has_assumed
                inv_changed = True
            if inv_changed:
                updated_invs.append(inv_no)
        return updated_invs

    def set_agreed_rate(self, inv_no, item_sr, rate, confirm_unchanged=False):
        if inv_no in self.invoices:
            for it in self.invoices[inv_no]['items']:
                if it['sr'] == item_sr:
                    if rate is not None:
                        new_val = float(rate)
                        old_val = it.get('agreed_rate')
                        was_assumed = (it.get('rate_source') == 'assumed')
                        it['agreed_rate'] = new_val
                        if was_assumed and old_val is not None and abs(new_val - float(old_val)) <= 1e-6 and not confirm_unchanged:
                            it['rate_source'] = 'assumed'
                        else:
                            it['rate_source'] = 'confirmed'
                    else:
                        it['agreed_rate'] = None
                        it.pop('rate_source', None)
            self._apply_default_assumed_rates(inv_no)
            self.calculate_invoice(inv_no)
            self.save()

    def set_agreed_rates_and_surcharges(self, inv_no, rates=None, agreed_fe_rate=None, agreed_fe=None, agreed_pms_rate=None, agreed_pms=None, update_surcharges=True, confirm_unchanged=False):
        if inv_no in self.invoices:
            inv = self.invoices[inv_no]
            total_sqmm = inv.get('total_sqmm', 0.0)
            if rates:
                for it in inv.get('items', []):
                    sr = str(it['sr'])
                    if sr in rates:
                        val = rates[sr]
                        try:
                            if val is not None and str(val).strip() != '':
                                new_val = float(val)
                                old_val = it.get('agreed_rate')
                                was_assumed = (it.get('rate_source') == 'assumed')
                                it['agreed_rate'] = new_val
                                if was_assumed and old_val is not None and abs(new_val - float(old_val)) <= 1e-6 and not confirm_unchanged:
                                    it['rate_source'] = 'assumed'
                                else:
                                    it['rate_source'] = 'confirmed'
                            else:
                                it['agreed_rate'] = None
                                it.pop('rate_source', None)
                        except (ValueError, TypeError):
                            it['agreed_rate'] = None
                            it.pop('rate_source', None)

            self._apply_default_assumed_rates(inv_no)

            if update_surcharges:
                # F&E Surcharge: Rate per SQMM or Lump-sum
                if agreed_fe_rate is not None and str(agreed_fe_rate).strip() != '':
                    try:
                        inv['agreed_fe_rate'] = float(agreed_fe_rate)
                        inv['agreed_fe'] = round(float(agreed_fe_rate) * total_sqmm, 2) if total_sqmm > 0 else None
                    except (ValueError, TypeError):
                        inv['agreed_fe_rate'] = None
                        inv['agreed_fe'] = None
                elif agreed_fe is not None and str(agreed_fe).strip() != '':
                    try:
                        inv['agreed_fe'] = float(agreed_fe)
                        inv['agreed_fe_rate'] = round(float(agreed_fe) / total_sqmm, 4) if total_sqmm > 0 else None
                    except (ValueError, TypeError):
                        inv['agreed_fe_rate'] = None
                        inv['agreed_fe'] = None
                else:
                    inv['agreed_fe_rate'] = None
                    inv['agreed_fe'] = None

                # PMS Surcharge: Rate per SQMM or Lump-sum
                if agreed_pms_rate is not None and str(agreed_pms_rate).strip() != '':
                    try:
                        inv['agreed_pms_rate'] = float(agreed_pms_rate)
                        inv['agreed_pms'] = round(float(agreed_pms_rate) * total_sqmm, 2) if total_sqmm > 0 else None
                    except (ValueError, TypeError):
                        inv['agreed_pms_rate'] = None
                        inv['agreed_pms'] = None
                elif agreed_pms is not None and str(agreed_pms).strip() != '':
                    try:
                        inv['agreed_pms'] = float(agreed_pms)
                        inv['agreed_pms_rate'] = round(float(agreed_pms) / total_sqmm, 4) if total_sqmm > 0 else None
                    except (ValueError, TypeError):
                        inv['agreed_pms_rate'] = None
                        inv['agreed_pms'] = None
                else:
                    inv['agreed_pms_rate'] = None
                    inv['agreed_pms'] = None

            self.calculate_invoice(inv_no)
            self.save()

    def set_agreed_rates_and_fe(self, inv_no, rates=None, agreed_fe=None):
        self.set_agreed_rates_and_surcharges(inv_no, rates=rates, agreed_fe=agreed_fe)

    def set_invoice_payment(self, inv_no, paid_amount, payment_date=None, cd_eligible=None):
        if inv_no in self.invoices:
            try:
                self.invoices[inv_no]['paid_amount'] = float(paid_amount) if paid_amount is not None and str(paid_amount).strip() != '' else None
            except (ValueError, TypeError):
                self.invoices[inv_no]['paid_amount'] = None
            self.invoices[inv_no]['payment_date'] = payment_date
            if cd_eligible is not None and str(cd_eligible).strip() != '':
                try:
                    self.invoices[inv_no]['cd_eligible'] = float(cd_eligible)
                except (ValueError, TypeError):
                    pass
            elif paid_amount:
                try:
                    self.invoices[inv_no]['cd_eligible'] = round(float(paid_amount) * 0.03, 2)
                except (ValueError, TypeError):
                    pass
            self.calculate_invoice(inv_no)
            self.save()

    def calculate_invoice(self, inv_no):
        inv = self.invoices.get(inv_no)
        if not inv:
            return

        all_rated = True
        total_agreed_base = 0.0
        total_sqmm = 0.0
        total_sqm = 0.0
        
        for it in inv.get('items', []):
            sqmm = it.get('sqmm', 0.0)
            total_sqmm += sqmm
            total_sqm += it.get('sqm', 0.0)
            rate = it.get('agreed_rate')
            if rate is not None and rate >= 0:
                item_amt = round(sqmm * rate, 2)
                it['actual_amount'] = item_amt
                total_agreed_base += item_amt
            else:
                it['actual_amount'] = None
                all_rated = False

        inv['total_sqmm'] = round(total_sqmm, 4)
        inv['total_sqm'] = round(total_sqm, 4)

        fe_billed = inv.get('fe', 0.0)
        pms_billed = inv.get('pms', 0.0)
        ins = inv.get('ins', 0.0)

        # Billed Surcharge Rates per SQMM
        inv['fe_rate_billed'] = round(fe_billed / total_sqmm, 4) if total_sqmm > 0 else 0.0
        inv['pms_rate_billed'] = round(pms_billed / total_sqmm, 4) if total_sqmm > 0 else 0.0

        # Agreed F&E Rate vs Amount Sync
        agreed_fe_rate = inv.get('agreed_fe_rate')
        agreed_fe = inv.get('agreed_fe')
        if agreed_fe_rate is not None and agreed_fe is None:
            agreed_fe = round(agreed_fe_rate * total_sqmm, 2)
            inv['agreed_fe'] = agreed_fe
        elif agreed_fe is not None and agreed_fe_rate is None:
            agreed_fe_rate = round(agreed_fe / total_sqmm, 4) if total_sqmm > 0 else None
            inv['agreed_fe_rate'] = agreed_fe_rate

        # Agreed PMS Rate vs Amount Sync
        agreed_pms_rate = inv.get('agreed_pms_rate')
        agreed_pms = inv.get('agreed_pms')
        if agreed_pms_rate is not None and agreed_pms is None:
            agreed_pms = round(agreed_pms_rate * total_sqmm, 2)
            inv['agreed_pms'] = agreed_pms
        elif agreed_pms is not None and agreed_pms_rate is None:
            agreed_pms_rate = round(agreed_pms / total_sqmm, 4) if total_sqmm > 0 else None
            inv['agreed_pms_rate'] = agreed_pms_rate

        # F&E Surcharge: default to billed rate unless explicitly customized for this invoice
        fe_rate_billed = inv['fe_rate_billed']
        if agreed_fe is not None and agreed_fe_rate is not None and abs(agreed_fe_rate - fe_rate_billed) > 0.006:
            inv['fe_is_custom'] = True
            fe_diff_base = round(fe_billed - agreed_fe, 2)
            fe_diff_gst = round(fe_diff_base * 1.18, 2)
        else:
            inv['fe_is_custom'] = False
            fe_diff_base = 0.0
            fe_diff_gst = 0.0
        inv['fe_diff_base'] = fe_diff_base
        inv['fe_diff_gst'] = fe_diff_gst

        matching_fe_cns = []
        for c in self.credit_notes.values():
            ref = c.get('ref_invoice', '')
            desc = (c.get('desc') or '').upper()
            cntype = c.get('cn_type', '')
            is_fe = cntype == 'FE_ADJ' or any(k in desc for k in ['F&E', 'ENERGY', 'EDIFF'])
            if is_fe and ref and (ref in inv_no or inv_no in ref):
                matching_fe_cns.append(c)
        fe_cn_received = round(sum(c.get('total_amount', 0.0) for c in matching_fe_cns), 2)
        inv['fe_cn_received'] = fe_cn_received
        inv['fe_pending'] = round(fe_diff_gst - fe_cn_received, 2)

        # PMS Surcharge: default to billed rate unless explicitly customized for this invoice
        pms_rate_billed = inv['pms_rate_billed']
        if pms_billed > 0 and agreed_pms is not None and agreed_pms_rate is not None and abs(agreed_pms_rate - pms_rate_billed) > 0.006:
            inv['pms_is_custom'] = True
            pms_diff_base = round(pms_billed - agreed_pms, 2)
            pms_diff_gst = round(pms_diff_base * 1.18, 2)
        else:
            inv['pms_is_custom'] = False
            pms_diff_base = 0.0
            pms_diff_gst = 0.0
        inv['pms_diff_base'] = pms_diff_base
        inv['pms_diff_gst'] = pms_diff_gst

        matching_pms_cns = []
        for c in self.credit_notes.values():
            ref = c.get('ref_invoice', '')
            desc = (c.get('desc') or '').upper()
            cntype = c.get('cn_type', '')
            is_pms = cntype == 'PMS_RET' or 'PMS' in desc
            if is_pms and ref and (ref in inv_no or inv_no in ref):
                matching_pms_cns.append(c)
        pms_cn_received = round(sum(c.get('total_amount', 0.0) for c in matching_pms_cns), 2)
        inv['pms_cn_received'] = pms_cn_received
        inv['pms_pending'] = round(pms_diff_gst - pms_cn_received, 2)

        inv['rates_assumed'] = any(it.get('rate_source') == 'assumed' for it in inv.get('items', []))

        if all_rated and len(inv.get('items', [])) > 0:
            inv['has_rates'] = True
            inv['agreed_base_total'] = round(total_agreed_base, 2)
            
            # Glass Rate Difference (RD): Glass items at agreed rates, surcharges at billed rates
            actual_subtotal = total_agreed_base + fe_billed + pms_billed + ins
            actual_cgst = round(actual_subtotal * 0.09, 2)
            actual_sgst = round(actual_subtotal * 0.09, 2)
            actual_total = round(actual_subtotal + actual_cgst + actual_sgst, 2)
            
            diff = round(inv['total_amount'] - actual_total, 2)
            
            inv['actual_subtotal'] = round(actual_subtotal, 2)
            inv['actual_cgst'] = actual_cgst
            inv['actual_sgst'] = actual_sgst
            inv['actual_total'] = actual_total
            inv['diff_overbilled'] = diff
        else:
            inv['has_rates'] = False
            inv['agreed_base_total'] = None
            inv['actual_total'] = None
            inv['diff_overbilled'] = None

    def add_credit_note(self, cn_dict):
        cn_no = cn_dict['cn_no']
        self.credit_notes[cn_no] = cn_dict
        self._resolve_credit_notes()
        for k in list(self.invoices.keys()):
            self.calculate_invoice(k)
        self.save()
        return cn_no

    def get_monthly_reconciliation(self):
        """Generates comprehensive month-by-month reconciliation summary."""
        months = {}
        
        # 1. Aggregate Invoices by month
        for inv in self.invoices.values():
            m = inv.get('month_key') or inv.get('invoice_date', '')[:7]
            if not m:
                continue
            if m not in months:
                months[m] = {
                    'month_key': m,
                    'invoices': [],
                    'credit_notes': [],
                    'total_sqmm': 0.0,
                    'mirror_sqmm': 0.0,
                    'clear_sqmm': 0.0,
                    'billed_total': 0.0,
                    'actual_total': 0.0,
                    'overbilled_total': 0.0,
                    'has_unrated_invoices': False,
                    'has_assumed_rates': False,
                    'cd_eligible_total': 0.0,
                    'rd_received': 0.0,
                    'ard_received': 0.0,
                    'fe_received': 0.0,
                    'cd_received': 0.0,
                    'pms_received': 0.0,
                    'tonnage_received': 0.0,
                    'other_received': 0.0,
                }
            
            entry = months[m]
            entry['invoices'].append(inv)
            entry['total_sqmm'] += inv.get('total_sqmm', 0.0)
            entry['billed_total'] += inv.get('total_amount', 0.0)
            entry['cd_eligible_total'] += inv.get('cd_eligible', 0.0)
            
            for it in inv.get('items', []):
                if it.get('item_type') == 'MIR':
                    entry['mirror_sqmm'] += it.get('sqmm', 0.0)
                else:
                    entry['clear_sqmm'] += it.get('sqmm', 0.0)
                    
            if inv.get('has_rates'):
                entry['actual_total'] += inv.get('actual_total', 0.0)
                entry['overbilled_total'] += inv.get('diff_overbilled', 0.0)
            else:
                entry['has_unrated_invoices'] = True
            if inv.get('rates_assumed'):
                entry['has_assumed_rates'] = True

        # 2. Allocate Credit Notes to Months
        for cn in self.credit_notes.values():
            target_m = cn.get('target_month')
            if not target_m and cn.get('cn_date'):
                target_m = cn.get('cn_date')[:7]
            if not target_m:
                continue
                
            if target_m not in months:
                months[target_m] = {
                    'month_key': target_m,
                    'invoices': [],
                    'credit_notes': [],
                    'total_sqmm': 0.0,
                    'mirror_sqmm': 0.0,
                    'clear_sqmm': 0.0,
                    'billed_total': 0.0,
                    'actual_total': 0.0,
                    'overbilled_total': 0.0,
                    'has_unrated_invoices': False,
                    'has_assumed_rates': False,
                    'cd_eligible_total': 0.0,
                    'rd_received': 0.0,
                    'ard_received': 0.0,
                    'fe_received': 0.0,
                    'cd_received': 0.0,
                    'pms_received': 0.0,
                    'tonnage_received': 0.0,
                    'other_received': 0.0,
                }
                
            entry = months[target_m]
            entry['credit_notes'].append(cn)
            amt = cn.get('total_amount', 0.0)
            cntype = cn.get('cn_type', 'OTHER')
            desc = (cn.get('desc') or '').upper()
            is_fe = ('F&E' in desc or 'ENERGY' in desc or 'EDIFF' in desc or cntype == 'FE_ADJ')
            is_pms = ('PMS' in desc or cntype == 'PMS_RET')
            is_qtr_yearly = any(k in desc for k in ['QTR', 'QTRLY', 'QUARTERLY', 'YEAR', 'ANNUAL', 'TONNAGE'])
            cn['is_tonnage_incentive'] = is_qtr_yearly or cntype == 'TONNAGE'
            
            if is_qtr_yearly or cntype == 'TONNAGE':
                entry['tonnage_received'] += amt
            elif is_fe:
                cn['cn_type'] = 'FE_ADJ'
                entry['fe_received'] += amt
            elif is_pms:
                cn['cn_type'] = 'PMS_RET'
                entry['pms_received'] += amt
            elif cntype == 'RD':
                entry['rd_received'] += amt
            elif cntype == 'ARD':
                entry['ard_received'] += amt
            elif cntype == 'CD':
                entry['cd_received'] += amt
            else:
                entry['other_received'] += amt

        # 3. Calculate Balances & Cumulative Running Settlement
        result = []
        running_overbilled = 0.0
        running_settled = 0.0
        
        for m in sorted(months.keys()):
            # Tab 1 focuses exclusively on actual monthly dispatch reconciliation (YYYY-MM)
            if not re.match(r'^\d{4}-\d{2}$', m):
                continue

            e = months[m]
            # RD Settled strictly includes RD and ARD! F&E and PMS are separated!
            rd_settled = round(e['rd_received'] + e['ard_received'], 2)
            e['rd_settled_total'] = rd_settled

            # Exclude purely empty months with no dispatches and no settlements
            if e['billed_total'] == 0 and rd_settled == 0 and e['overbilled_total'] == 0:
                continue
            
            # Month Net Difference for Glass RD:
            # Positive (+) means Overbilled > Settled (Pending from GGL)
            # Negative (-) means Settled > Overbilled (Extra Credit / Settle Earlier)
            # ~ 0 means 100% Settled
            month_net = round(e['overbilled_total'] - rd_settled, 2)
            e['rd_pending'] = month_net
            e['month_net_diff'] = month_net
            
            running_overbilled += e['overbilled_total']
            running_settled += rd_settled
            # Running balance: positive (+) means net pending from GGL, negative (-) means net advance credit with Mehta Impex
            e['cumulative_rd_balance'] = round(running_overbilled - running_settled, 2)
            
            e['cd_pending'] = round(max(0.0, e['cd_eligible_total'] - e['cd_received']), 2)

            # Monthly F&E and PMS totals
            e['fe_diff_total'] = round(sum(inv.get('fe_diff_gst', 0.0) for inv in e['invoices']), 2)
            e['fe_pending_total'] = round(e['fe_diff_total'] - e['fe_received'], 2)
            e['pms_diff_total'] = round(sum(inv.get('pms_diff_gst', 0.0) for inv in e['invoices']), 2)
            e['pms_pending_total'] = round(e['pms_diff_total'] - e['pms_received'], 2)

            e['net_pending_from_ggl'] = round(e['rd_pending'] + e['cd_pending'], 2)
                
            result.append(e)
            
        return result

    def get_tonnage_incentives(self):
        """Returns structured list and summary of Quarterly and Annual Tonnage / Booster incentives."""
        items = []
        tot_qtr = 0.0
        tot_annual = 0.0

        for cn in sorted(self.credit_notes.values(), key=lambda x: x.get('cn_date', '')):
            cntype = cn.get('cn_type')
            desc = (cn.get('desc') or '').upper()
            is_qtr_yearly = any(k in desc for k in ['QTR', 'QTRLY', 'QUARTERLY', 'JULTOSEP', 'APR-JUN', 'JAN-MAR', 'TONNAGE', 'ANNUAL', 'YEARLY'])
            if cntype == 'TONNAGE' or is_qtr_yearly:
                amt = float(cn.get('total_amount', 0.0))
                ep = cn.get('earned_period', '')
                cn_no = cn.get('cn_no', '')
                dt = cn.get('cn_date', '')
                clean_desc = cn.get('desc', '')
                
                # Format scope and category
                if 'JAN-MAR' in desc or ep == 'FY25-26-Q4':
                    scope = 'FY 2025–26 Q4 (Jan–Mar)'
                    category = 'Q4 Mirror Tonnage'
                elif 'APR-JUN' in desc or ep == '2026-Q1':
                    scope = 'FY 2026–27 Q1 (Apr–Jun)'
                    category = 'Q1 Float Clear Tonnage' if ('FCL' in desc or 'FLOAT' in desc) else 'Q1 Mirror Tonnage'
                elif 'JULTOSEP' in desc or 'JUL-SEP' in desc or ep == '2026-Q2':
                    scope = 'FY 2026–27 Q2 (Jul–Sep)'
                    category = 'Q2 Float Clear Tonnage' if ('FCL' in desc or 'FLOAT' in desc) else 'Q2 Mirror Tonnage'
                elif 'ANNUAL' in desc or 'YEAR' in desc:
                    scope = 'FY 2026–27 Annual'
                    category = 'Annual Volume Incentive'
                else:
                    scope = f'FY 2026–27 ({ep})'
                    category = 'Quarterly Booster'

                is_annual = 'ANNUAL' in desc or 'YEAR' in desc
                if is_annual:
                    tot_annual += amt
                else:
                    tot_qtr += amt

                items.append({
                    'scope': scope,
                    'dt': dt,
                    'doc': cn_no,
                    'desc': clean_desc,
                    'ton': category,
                    'rate': 'Quarterly Booster' if not is_annual else 'Annual Incentive',
                    'amt': amt,
                    'st': 'SETTLED (FY26-27)'
                })

        return {
            'items': items,
            'qtr_total': round(tot_qtr, 2),
            'annual_total': round(tot_annual, 2),
            'total_tonnage': round(tot_qtr + tot_annual, 2)
        }

    def get_cd_tracker_data(self):
        if self.firm_id == 'mehta_impex':
            payment_map = {
                '2026200000536': {'date': '29-04-2026', 'amt': 350000.0, 'ref': 'INFT/044225448251', 'cn': '2026600001590', 'rcvd': 11588.78, 'note': ''},
                '2026200001303': {'date': '22-05-2026', 'amt': 1040000.0, 'ref': 'NFT/044504998061 (7.9L + 2.5L)', 'cn': '2026600002137', 'rcvd': 29758.42, 'note': ''},
                '2026200002138': {'date': '19-06-2026', 'amt': 720000.0, 'ref': 'NFT/044826690391 (4.5L + 2L + 70K)', 'cn': '2026600004600', 'rcvd': 22062.46, 'note': ''},
                '2026200003174': {'date': '22-07-2026', 'amt': 1240000.0, 'ref': 'NFT/045217857741 (5.9L + 5L + 1.5L)', 'cn': '2026600006986', 'rcvd': 33181.98, 'note': 'Part of combined July CN 2026600006986'},
                '2026200003536': {'date': '31-07-2026', 'amt': 1207029.0, 'ref': 'NFT/045314572981 (8L + 3.5L + 57K)', 'cn': '2026600006986', 'rcvd': 35947.14, 'note': 'Part of combined July CN 2026600006986'},
                '2026200004977': {'date': '20-09-2026', 'amt': 940454.0, 'ref': 'NFT Payment', 'cn': '2026600009732', 'rcvd': 23692.04, 'note': 'Sept CD CN #2026600009732 credited'},
            }
            known_rd_cns = {
                '2026200000536': '2026600000898',
                '2026200001303': '2026600001881',
                '2026200002138': '2026600004371',
                '2026200003174': '2026600006714',
                '2026200003536': '2026600006825',
                '2026200004977': '2026600009498',
            }
        else:
            payment_map = {}
            known_rd_cns = {}

        def parse_date_safe(d_str):
            if not d_str or d_str == '-': return None
            for fmt in ('%Y-%m-%d', '%d-%m-%Y', '%d/%m/%Y'):
                try: return datetime.strptime(d_str.strip(), fmt)
                except: pass
            return None

        tracker = []
        for inv_no, inv in sorted(self.invoices.items(), key=lambda x: x[1].get('invoice_date', '')):
            inv_date = inv.get('invoice_date', '')
            inv_total = float(inv.get('total_amount', 0.0))
            m_key = inv.get('month_key', inv_date[:7] if inv_date else '')

            # Find 1st RD CN
            rd_cn_no = known_rd_cns.get(inv_no)
            rd_cn = None
            if rd_cn_no and rd_cn_no in self.credit_notes:
                rd_cn = self.credit_notes[rd_cn_no]
            else:
                matching_cns = []
                for c_no, c in self.credit_notes.items():
                    desc = (c.get('desc') or '').upper()
                    ref = c.get('ref_invoice') or ''
                    if 'RATE DIFF' in desc and 'ADDITIONAL' not in desc:
                        if (ref and (ref in inv_no or inv_no in ref)) or c.get('target_month') == m_key:
                            matching_cns.append(c)
                matching_cns.sort(key=lambda x: (x.get('cn_date', ''), x.get('cn_no', '')))
                if matching_cns:
                    rd_cn = matching_cns[0]

            rd_amt = float(rd_cn.get('total_amount', 0.0)) if rd_cn else 0.0
            rd_cn_id = rd_cn.get('cn_no', '-') if rd_cn else '-'
            rd_cn_dt = rd_cn.get('cn_date', '-') if rd_cn else '-'

            base_x = round(inv_total - rd_amt, 2)

            p_info = payment_map.get(inv_no, {})
            pay_dt_str = p_info.get('date', inv.get('payment_date', '-'))
            pay_amt = float(p_info.get('amt', inv.get('paid_amount', 0.0)))
            pay_ref = p_info.get('ref', '-')
            cd_rcvd = float(p_info.get('rcvd', 0.0))
            cd_cn_id = p_info.get('cn')
            note = p_info.get('note', '')

            # Dynamic lookup for CD CN if not mapped
            if not cd_cn_id or cd_rcvd == 0:
                for c_no, c in self.credit_notes.items():
                    if c.get('cn_type') == 'CD':
                        ref = c.get('ref_invoice', '')
                        tm = c.get('target_month', '')
                        desc = (c.get('desc') or '').upper()
                        if (ref and (ref in inv_no or inv_no in ref)) or tm == m_key:
                            cd_cn_id = c_no
                            cd_rcvd = float(c.get('total_amount', 0.0))
                            note = f"CD CN #{c_no} matched"
                            break

            inv_dt_obj = parse_date_safe(inv_date)
            pay_dt_obj = parse_date_safe(pay_dt_str)
            
            if inv_dt_obj and pay_dt_obj:
                diff_days = (pay_dt_obj - inv_dt_obj).days
                days_late = max(0, diff_days - 1)
                cd_rate = max(0.0, round(3.0 - (days_late * 0.1), 2))
                turnaround_label = "Within 24h (1 Day)" if diff_days <= 1 else f"{diff_days} Days (+{days_late}d late)"
            else:
                diff_days = 1
                days_late = 0
                cd_rate = 3.0
                turnaround_label = "Pending Payment"

            eligible_cd = round(base_x * (cd_rate / 100.0), 2)
            shortfall = round(max(0.0, eligible_cd - cd_rcvd), 2)

            if cd_cn_id and cd_rcvd > 0:
                if shortfall <= 10.0:
                    status = "100% SETTLED"
                    shortfall = 0.0
                else:
                    status = f"SHORTFALL (₹{shortfall:,.2f})"
            elif cd_cn_id is None or cd_rcvd == 0:
                status = f"PENDING CLAIM (₹{eligible_cd:,.2f})"
            else:
                status = "PENDING"

            tracker.append({
                'month_key': m_key,
                'inv_no': inv_no,
                'inv_date': inv_date,
                'inv_total': inv_total,
                'rd_cn_no': rd_cn_id,
                'rd_cn_date': rd_cn_dt,
                'rd_cn_amt': rd_amt,
                'base_x': base_x,
                'pay_date': pay_dt_str,
                'pay_amt': pay_amt,
                'pay_ref': pay_ref,
                'turnaround_days': diff_days,
                'days_late': days_late,
                'turnaround_label': turnaround_label,
                'cd_rate_pct': cd_rate,
                'eligible_cd': eligible_cd,
                'cd_cn_no': cd_cn_id or '(Awaiting GGL CD CN)',
                'cd_received': cd_rcvd,
                'shortfall': shortfall,
                'status': status,
                'note': note
            })

        return tracker

    def validate_safety_integrity(self):
        """
        Comprehensive automated safety validation suite:
        - Asserts no duplicate credit note allocations.
        - Asserts exclusive invoice attribution for referenced CNs (especially F&E CN #3242 and #6041).
        - Verifies mathematical equality: sum(months) == sum(invoices).
        - Verifies all GGL Statement Ledger CNs match uploaded records.
        """
        errors = []
        checks = []

        # 1-3. Primary Firm (Mehta Impex) Explicit Historical Attribution Checks
        if self.firm_id == 'mehta_impex':
            fe_3242 = self.credit_notes.get('2026600003242')
            fe_3242_pass = bool(fe_3242 and fe_3242.get('ref_invoice') == '2026200001303' and fe_3242.get('target_month') == '2026-05')
            if not fe_3242_pass and fe_3242:
                errors.append(f"Safety Violation: CN #2026600003242 ref={fe_3242.get('ref_invoice')}, target={fe_3242.get('target_month')} (expected 2026200001303 / 2026-05)")
            checks.append({
                'name': 'F&E CN #3242 Exclusive May Attribution',
                'status': 'PASS' if fe_3242_pass else 'FAIL',
                'detail': 'CN #3242 bound exclusively to May Invoice #2026200001303'
            })

            fe_6041 = self.credit_notes.get('2026600006041')
            fe_6041_pass = bool(fe_6041 and fe_6041.get('ref_invoice') == '2026200002138' and fe_6041.get('target_month') == '2026-06')
            if not fe_6041_pass and fe_6041:
                errors.append(f"Safety Violation: CN #2026600006041 ref={fe_6041.get('ref_invoice')}, target={fe_6041.get('target_month')} (expected 2026200002138 / 2026-06)")
            checks.append({
                'name': 'F&E CN #6041 Exclusive June Attribution',
                'status': 'PASS' if fe_6041_pass else 'FAIL',
                'detail': 'CN #6041 bound exclusively to June Invoice #2026200002138'
            })

            cn_2285 = self.credit_notes.get('2026600002285')
            cn_2420 = self.credit_notes.get('2026600002420')
            b_pass = bool(cn_2285 and cn_2285.get('target_month') == '2026-05' and cn_2420 and cn_2420.get('target_month') == '2026-05')
            if not b_pass:
                errors.append(f"Safety Violation: May Booster CNs target_month is invalid (#2285: {cn_2285.get('target_month') if cn_2285 else None}, #2420: {cn_2420.get('target_month') if cn_2420 else None})")
            checks.append({
                'name': 'May Boosters Attribution (#2285 & #2420)',
                'status': 'PASS' if b_pass else 'FAIL',
                'detail': 'May Booster CNs allocated strictly to May 2026 (earned period MAY26)'
            })

            cn_4784 = self.credit_notes.get('2026600004784')
            j_pass = bool(cn_4784 and cn_4784.get('target_month') == '2026-06')
            if not j_pass and cn_4784:
                errors.append(f"Safety Violation: CN #2026600004784 target_month is '{cn_4784.get('target_month')}', expected '2026-06'")
            checks.append({
                'name': 'June Booster Attribution (#4784)',
                'status': 'PASS' if j_pass else 'FAIL',
                'detail': 'June Booster CN #4784 allocated strictly to June 2026 (earned period JUN 2)'
            })
        else:
            ref_cns = [c for c in self.credit_notes.values() if c.get('ref_invoice')]
            ref_mismatch = []
            for c in ref_cns:
                ref_i = c.get('ref_invoice', '')
                matched_inv = next((inv for ino, inv in self.invoices.items() if ref_i in ino or ino in ref_i), None)
                if matched_inv and matched_inv.get('month_key') != c.get('target_month'):
                    ref_mismatch.append(c.get('cn_no'))
            checks.append({
                'name': 'Invoice-Referenced CN Exclusivity',
                'status': 'PASS' if not ref_mismatch else 'FAIL',
                'detail': f"{len(ref_cns)} referenced CN(s) mapped strictly to matching invoice months" if not ref_mismatch else f"Mismatch on CNs: {', '.join(ref_mismatch)}"
            })
            unrated_invs = [ino for ino, inv in self.invoices.items() if not inv.get('has_rates')]
            checks.append({
                'name': 'Invoice Rate Calculation Completeness',
                'status': 'PASS' if not unrated_invs else 'FAIL',
                'detail': f"All {len(self.invoices)} uploaded invoice(s) calculated" if not unrated_invs else f"Missing rates on: {', '.join(unrated_invs)}"
            })

        # 4. Zero Duplicate Allocations Check
        m_recon = self.get_monthly_reconciliation()
        seen_cns = {}
        dup_found = False
        for m in m_recon:
            m_key = m['month_key']
            for c in m.get('credit_notes', []):
                c_no = c['cn_no']
                if c_no in seen_cns:
                    errors.append(f"Duplicate Error: CN #{c_no} appears in both {seen_cns[c_no]} and {m_key}")
                    dup_found = True
                else:
                    seen_cns[c_no] = m_key
        checks.append({
            'name': 'Zero Duplicate CN Allocation',
            'status': 'PASS' if not dup_found else 'FAIL',
            'detail': 'Every credit note is allocated to exactly one month with zero cross-month contamination'
        })

        # 5. Arithmetic Cross-Check (Monthly vs Invoices)
        tot_m_billed = round(sum(m['billed_total'] for m in m_recon), 2)
        tot_i_billed = round(sum(inv.get('total_amount', 0.0) for inv in self.invoices.values()), 2)
        billed_match = abs(tot_m_billed - tot_i_billed) < 0.01

        tot_m_diff = round(sum(m['overbilled_total'] for m in m_recon), 2)
        tot_i_diff = round(sum(inv.get('diff_overbilled', 0.0) for inv in self.invoices.values() if inv.get('has_rates')), 2)
        diff_match = abs(tot_m_diff - tot_i_diff) < 0.01

        if not billed_match:
            errors.append(f"Arithmetic Discrepancy: Monthly billed {tot_m_billed} != Invoice billed {tot_i_billed}")
        if not diff_match:
            errors.append(f"Arithmetic Discrepancy: Monthly overbilled {tot_m_diff} != Invoice overbilled {tot_i_diff}")

        checks.append({
            'name': 'Invoice vs Monthly Totals Cross-Check',
            'status': 'PASS' if (billed_match and diff_match) else 'FAIL',
            'detail': f'Billed ₹{tot_m_billed:,.2f} & Overbilled ₹{tot_m_diff:,.2f} reconcile 100%'
        })

        # 6. Surcharge Segregation Check (Dynamic across all months & future FY 26-27 uploads)
        fe_tot = round(sum(m.get('fe_received', 0.0) for m in m_recon), 2)
        pms_tot = round(sum(m.get('pms_received', 0.0) for m in m_recon), 2)
        rd_tot = round(sum(m.get('rd_settled_total', 0.0) for m in m_recon), 2)
        active_months = {m['month_key'] for m in m_recon}
        expected_fe_cns = round(sum(c.get('total_amount', 0.0) for c in self.credit_notes.values() if c.get('cn_type') == 'FE_ADJ' and c.get('target_month') in active_months), 2)
        expected_pms_cns = round(sum(c.get('total_amount', 0.0) for c in self.credit_notes.values() if c.get('cn_type') == 'PMS_RET' and c.get('target_month') in active_months), 2)
        expected_rd_ard = round(sum(c.get('total_amount', 0.0) for c in self.credit_notes.values() if c.get('cn_type') in ('RD', 'ARD') and c.get('target_month') in active_months), 2)
        fe_pms_isolated = (
            abs(fe_tot - expected_fe_cns) < 0.05
            and abs(pms_tot - expected_pms_cns) < 0.05
            and abs(rd_tot - expected_rd_ard) < 0.05
        )
        if not fe_pms_isolated:
            errors.append(f"Surcharge Segregation Error: fe={fe_tot}/{expected_fe_cns}, pms={pms_tot}/{expected_pms_cns}, rd={rd_tot}/{expected_rd_ard}")
        checks.append({
            'name': 'Surcharge Segregation Verification',
            'status': 'PASS' if fe_pms_isolated else 'FAIL',
            'detail': f'F&E CNs (₹{fe_tot:,.2f}) & PMS CNs (₹{pms_tot:,.2f}) strictly isolated from RD/ARD (₹{rd_tot:,.2f})'
        })

        # 7. GGL Statement Ledger Cross-Audit
        audit = self.get_audit_report()
        missing_invs = audit.get('missing_invs', [])
        missing_cns = audit.get('missing_cns', [])
        unlisted_invs = audit.get('unlisted_invs', [])
        unlisted_cns = audit.get('unlisted_cns', [])
        ledger_pass = bool(audit.get('has_ledger') and len(missing_invs) == 0 and len(missing_cns) == 0)
        unlisted_note = ""
        if unlisted_invs or unlisted_cns:
            uparts = []
            if unlisted_invs:
                uparts.append(f"{len(unlisted_invs)} new Invoice(s)")
            if unlisted_cns:
                uparts.append(f"{len(unlisted_cns)} new CN(s)")
            unlisted_note = f" | Latest Ledger Missing for {' & '.join(uparts)} uploaded after statement cutoff"
        if ledger_pass:
            c7_detail = f"All {audit.get('total_ledger_invs', 0)} Invoices & {audit.get('total_ledger_cns', 0)} CNs in GGL Ledger matched with uploaded PDFs{unlisted_note}"
        elif not audit.get('has_ledger'):
            c7_detail = f"No GGL Official Statement uploaded yet{unlisted_note}"
        else:
            parts = []
            if missing_invs:
                parts.append(f"{len(missing_invs)} missing Invoice(s): {', '.join('#' + str(m.get('doc_no')) for m in missing_invs)}")
            if missing_cns:
                parts.append(f"{len(missing_cns)} missing CN(s): {', '.join('#' + str(m.get('doc_no')) for m in missing_cns)}")
            c7_detail = "Pending PDF uploads in GGL Ledger — " + "; ".join(parts) + unlisted_note
        checks.append({
            'name': 'GGL Statement Ledger Cross-Audit',
            'status': 'PASS' if ledger_pass else 'FAIL',
            'detail': c7_detail
        })

        # 8. Net Grand Position Audit (Dynamic Balance Verification)
        net_pos = round(rd_tot - tot_m_diff, 2)
        cum_final = round(-m_recon[-1].get('cumulative_rd_balance', 0.0), 2) if m_recon else 0.0
        net_match = abs(net_pos - cum_final) < 0.05
        if not net_match:
            errors.append(f"Net Position Mismatch: rd_tot-diff={net_pos} != running_cum={cum_final}")
        checks.append({
            'name': 'Net Grand Position Mathematical Audit',
            'status': 'PASS' if net_match else 'FAIL',
            'detail': f'Net RD Position ₹{net_pos:,.2f} reconciles 100% with running cumulative ledger balance'
        })

        return {
            'status': 'PASSED' if len(errors) == 0 else 'FAILED',
            'total_checks': len(checks),
            'passed_checks': sum(1 for c in checks if c['status'] == 'PASS'),
            'checks': checks,
            'errors': errors,
            'timestamp': datetime.now().isoformat()
        }


