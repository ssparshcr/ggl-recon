import os
import re
import json
import time
import threading
from datetime import datetime

PRIMARY_FIRM_ID = 'mehta_impex'
DEFAULT_FY = '2026-27'
RESERVED_FIRM_IDS = {'all', 'system', 'admin', 'login', 'logout', 'api', 'new', 'static', 'public', 'default', 'reset-password'}


def normalize_firm_id(raw_id: str) -> str:
    slug = re.sub(r'[^a-z0-9_]+', '_', (raw_id or '').strip().lower()).strip('_')
    return slug


def normalize_fy_id(raw_fy: str) -> str:
    """Normalize FY strings like '2026-27', 'FY 2026–27', '2026-2027' -> '2026-27'."""
    s = (raw_fy or '').strip().upper().replace('–', '-').replace('—', '-')
    m = re.search(r'(20\d{2})\s*-\s*(?:20)?(\d{2})', s)
    if m:
        y1 = int(m.group(1))
        y2 = int(m.group(2))
        if y2 == (y1 + 1) % 100:
            return f"{y1}-{y2:02d}"
    return ''


def fy_display_label(fy_id: str) -> str:
    nf = normalize_fy_id(fy_id) or DEFAULT_FY
    y1, y2 = nf.split('-')
    return f"FY {y1}–{y2}"


def fy_short_label(fy_id: str) -> str:
    nf = normalize_fy_id(fy_id) or DEFAULT_FY
    y1, y2 = nf.split('-')
    return f"FY {y1[2:]}-{y2}"


def infer_fy_from_date(iso_date: str) -> str:
    """Infer Indian Financial Year ('YYYY-YY', Apr 1 -> Mar 31) from YYYY-MM-DD."""
    if not iso_date or len(iso_date) < 7:
        return ''
    m = re.match(r'^(\d{4})-(\d{2})', iso_date.strip())
    if not m:
        return ''
    yr, mo = int(m.group(1)), int(m.group(2))
    start_yr = yr if mo >= 4 else yr - 1
    return f"{start_yr}-{(start_yr + 1) % 100:02d}"


def normalize_customer_no(raw_cno: str) -> str:
    """Normalize GGL customer numbers (e.g. '2201046-001' or '002201046' -> '2201046')."""
    c = (raw_cno or '').strip().upper()
    if '-' in c and c.split('-', 1)[0]:
        c = c.split('-', 1)[0].strip()
    return c


class TenantManager:
    """Thread-safe multi-tenant SaaS firm registry with strict per-firm directory isolation."""

    def __init__(self, base_data_dir: str):
        self.base_data_dir = base_data_dir
        self.firms_file = os.path.join(base_data_dir, 'firms.json')
        self.lock = threading.RLock()
        self.firms = {}
        self._load_all()

    def _atomic_write(self, path: str, payload: dict):
        os.makedirs(os.path.dirname(path), exist_ok=True)
        tmp = f"{path}.tmp.{os.getpid()}.{threading.get_ident()}.{time.time_ns()}"
        with open(tmp, 'w') as f:
            json.dump(payload, f, indent=2)
            f.flush()
            os.fsync(f.fileno())
        os.replace(tmp, path)

    def _load_all(self):
        with self.lock:
            migrated = False
            if os.path.exists(self.firms_file):
                try:
                    with open(self.firms_file, 'r') as f:
                        self.firms = json.load(f).get('firms', {})
                except Exception as e:
                    print(f"Error loading firms.json: {e}")
                    self.firms = {}
            else:
                self.firms = {}

            if PRIMARY_FIRM_ID not in self.firms:
                self.firms[PRIMARY_FIRM_ID] = {
                    'firm_id': PRIMARY_FIRM_ID,
                    'firm_name': 'Mehta Impex',
                    'tagline': 'Commercial Flat Glass & Mirror Distribution | Vadodara, Gujarat',
                    'customer_no': '2201046',
                    'gstin': '24DEEPM2615N1ZE',
                    'supplier_name': 'Gujarat Guardian Limited (GGL)',
                    'fy_label': 'FY 2026–27',
                    'active_fys': [DEFAULT_FY],
                    'accent_label': 'GGL ModiGuard®',
                    'is_primary': True,
                    'active': True,
                    'created_at': datetime.now().isoformat(),
                }
                migrated = True
            else:
                p_firm = self.firms[PRIMARY_FIRM_ID]
                if p_firm.get('customer_no') in ('', None, 'D5010928'):
                    p_firm['customer_no'] = '2201046'
                    migrated = True
                if not p_firm.get('gstin'):
                    p_firm['gstin'] = '24DEEPM2615N1ZE'
                    migrated = True

            for f_meta in self.firms.values():
                if not isinstance(f_meta, dict):
                    continue
                if 'gstin' not in f_meta:
                    f_meta['gstin'] = ''
                    migrated = True
                raw_fys = f_meta.get('active_fys') or [DEFAULT_FY]
                clean_fys = []
                for rf in raw_fys:
                    nf = normalize_fy_id(rf)
                    if nf and nf not in clean_fys:
                        clean_fys.append(nf)
                if DEFAULT_FY not in clean_fys:
                    clean_fys.insert(0, DEFAULT_FY)
                if f_meta.get('active_fys') != clean_fys:
                    f_meta['active_fys'] = clean_fys
                    migrated = True

            if migrated:
                self._save_firms_unlocked()

    def _save_firms_unlocked(self):
        self._atomic_write(self.firms_file, {
            'firms': self.firms,
            'updated_at': datetime.now().isoformat(),
        })

    def reload(self):
        self._load_all()

    def get_firm(self, firm_id: str):
        fid = normalize_firm_id(firm_id) or PRIMARY_FIRM_ID
        with self.lock:
            f = self.firms.get(fid)
            if not f:
                return None
            out = dict(f)
            out['active_fys'] = list(self.get_firm_fys(fid))
            return out

    def list_firms(self) -> list:
        with self.lock:
            res = []
            for fid, v in self.firms.items():
                d = dict(v)
                d['active_fys'] = list(self.get_firm_fys(fid))
                res.append(d)
            return sorted(
                res,
                key=lambda x: (0 if x.get('firm_id') == PRIMARY_FIRM_ID else 1, (x.get('firm_name') or '').lower())
            )

    def find_firm_by_customer_no(self, customer_no: str, exclude_firm_id: str = None):
        target = normalize_customer_no(customer_no)
        if not target:
            return None
        ex_fid = normalize_firm_id(exclude_firm_id) if exclude_firm_id else ''
        with self.lock:
            for fid, f in self.firms.items():
                if ex_fid and fid == ex_fid:
                    continue
                if normalize_customer_no(f.get('customer_no', '')) == target:
                    return dict(f)
        return None

    def get_tenant_data_dir(self, firm_id: str) -> str:
        fid = normalize_firm_id(firm_id) or PRIMARY_FIRM_ID
        if fid == PRIMARY_FIRM_ID:
            return self.base_data_dir
        real_base = os.path.realpath(self.base_data_dir)
        tenant_dir = os.path.realpath(os.path.join(real_base, 'tenants', fid))
        if os.path.commonpath([real_base, tenant_dir]) != real_base or tenant_dir == real_base:
            raise ValueError(f"Invalid tenant path for '{fid}'")
        return tenant_dir

    def get_tenant_sync_prefix(self, firm_id: str) -> str:
        fid = normalize_firm_id(firm_id) or PRIMARY_FIRM_ID
        return '' if fid == PRIMARY_FIRM_ID else f"tenants/{fid}/"

    def get_state_rel_name(self, fy_id: str = DEFAULT_FY) -> str:
        nf = normalize_fy_id(fy_id) or DEFAULT_FY
        return 'recon_state.json' if nf == DEFAULT_FY else f"recon_state_{nf}.json"

    def get_ledger_pdf_name(self, fy_id: str = DEFAULT_FY) -> str:
        nf = normalize_fy_id(fy_id) or DEFAULT_FY
        if nf == DEFAULT_FY:
            return 'GGL_LEDGER_26_27.pdf'
        return f"GGL_LEDGER_{nf.replace('-', '_')}.pdf"

    def get_firm_fys(self, firm_id: str) -> list:
        fid = normalize_firm_id(firm_id) or PRIMARY_FIRM_ID
        with self.lock:
            f = self.firms.get(fid, {})
            fys = list(f.get('active_fys') or [DEFAULT_FY])
        tdir = self.get_tenant_data_dir(fid)
        if os.path.isdir(tdir):
            for fname in os.listdir(tdir):
                m = re.match(r'^recon_state_(\d{4}-\d{2})\.json$', fname)
                if m and m.group(1) not in fys:
                    fys.append(m.group(1))
        if DEFAULT_FY not in fys:
            fys.append(DEFAULT_FY)
        fys.sort()
        return fys

    def ensure_tenant_storage(self, firm_id: str, fy_id: str = DEFAULT_FY):
        tdir = self.get_tenant_data_dir(firm_id)
        nf = normalize_fy_id(fy_id) or DEFAULT_FY
        os.makedirs(tdir, exist_ok=True)
        os.makedirs(os.path.join(tdir, 'uploads'), exist_ok=True)
        os.makedirs(os.path.join(tdir, 'pdf_store'), exist_ok=True)
        os.makedirs(os.path.join(tdir, 'backups'), exist_ok=True)
        state_file = os.path.join(tdir, self.get_state_rel_name(nf))
        if not os.path.exists(state_file):
            self._atomic_write(state_file, {
                'invoices': {},
                'credit_notes': {},
                'ledger': {},
                'fy': nf,
                'last_updated': datetime.now().isoformat(),
            })
        audit_file = os.path.join(tdir, 'audit_log.json')
        if not os.path.exists(audit_file):
            self._atomic_write(audit_file, {
                'entries': [],
                'updated_at': datetime.now().isoformat(),
            })
        return tdir

    def add_firm_fy(self, firm_id: str, raw_fy: str):
        fid = normalize_firm_id(firm_id)
        nf = normalize_fy_id(raw_fy)
        if not nf:
            return None, 'Invalid Financial Year format. Use YYYY-YY (for example, 2027-28 or 2025-26).'
        with self.lock:
            firm = self.firms.get(fid)
            if not firm:
                return None, f"Firm '{fid}' not found."
            fys = self.get_firm_fys(fid)
            if nf not in fys:
                fys.append(nf)
                fys.sort()
            firm['active_fys'] = fys
            self.ensure_tenant_storage(fid, nf)
            self._save_firms_unlocked()
            return nf, None

    def save_rolling_backup(self, firm_id: str, reason: str, fy_id: str = DEFAULT_FY, keep_last: int = 30):
        """Write an immutable timestamped local recovery snapshot on every write."""
        fid = normalize_firm_id(firm_id) or PRIMARY_FIRM_ID
        nf = normalize_fy_id(fy_id) or DEFAULT_FY
        tdir = self.get_tenant_data_dir(fid)
        bdir = os.path.join(tdir, 'backups')
        os.makedirs(bdir, exist_ok=True)
        state_path = os.path.join(tdir, self.get_state_rel_name(nf))
        audit_path = os.path.join(tdir, 'audit_log.json')
        snapshot = {
            'firm_id': fid,
            'fy': nf,
            'reason': reason,
            'backed_up_at': datetime.now().isoformat(),
            'recon_state': {},
            'audit_entries_count': 0,
        }
        try:
            if os.path.exists(state_path):
                with open(state_path, 'r') as f:
                    snapshot['recon_state'] = json.load(f)
            if os.path.exists(audit_path):
                with open(audit_path, 'r') as f:
                    snapshot['audit_log'] = json.load(f).get('entries', [])
                    snapshot['audit_entries_count'] = len(snapshot['audit_log'])
            safe_reason = re.sub(r'[^a-zA-Z0-9_-]+', '_', reason or 'write')[:32]
            snap_name = f"snapshot_{nf}_{datetime.now().strftime('%Y%m%d_%H%M%S_%f')}_{safe_reason}.json"
            self._atomic_write(os.path.join(bdir, snap_name), snapshot)
            existing = sorted(
                [fn for fn in os.listdir(bdir) if fn.startswith('snapshot_') and fn.endswith('.json')]
            )
            while len(existing) > keep_last:
                old = existing.pop(0)
                try:
                    os.remove(os.path.join(bdir, old))
                except Exception:
                    pass
        except Exception as e:
            print(f"[Backup snapshot warning {fid}/{nf}]: {e}")

    def create_firm(self, firm_id: str, firm_name: str, tagline: str = '', customer_no: str = '', gstin: str = '', supplier_name: str = 'Gujarat Guardian Limited (GGL)', fy_label: str = 'FY 2026–27'):
        fid = normalize_firm_id(firm_id)
        fname = (firm_name or '').strip()
        cno_norm = normalize_customer_no(customer_no)
        gst_norm = (gstin or '').strip().upper()
        if not fid or len(fid) < 2 or len(fid) > 32:
            return None, 'Firm ID must be 2–32 characters (letters, numbers, underscore).'
        if fid in RESERVED_FIRM_IDS:
            return None, f"Firm ID '{fid}' is reserved. Please choose another ID."
        if not fname or len(fname) < 2:
            return None, 'Firm Name must be at least 2 characters.'

        with self.lock:
            if fid in self.firms:
                return None, f"Firm ID '{fid}' already exists."
            if cno_norm:
                conflict = self.find_firm_by_customer_no(cno_norm)
                if conflict:
                    return None, f"GGL Customer No. #{cno_norm} is already locked to firm '{conflict.get('firm_name')}' ({conflict.get('firm_id')})."
            self.ensure_tenant_storage(fid)
            meta = {
                'firm_id': fid,
                'firm_name': fname,
                'tagline': (tagline or 'Flat Glass & Mirror Partner').strip(),
                'customer_no': cno_norm,
                'gstin': gst_norm,
                'supplier_name': (supplier_name or 'Gujarat Guardian Limited (GGL)').strip(),
                'fy_label': (fy_label or 'FY 2026–27').strip(),
                'active_fys': [DEFAULT_FY],
                'accent_label': 'GGL ModiGuard®',
                'is_primary': False,
                'active': True,
                'created_at': datetime.now().isoformat(),
            }
            self.firms[fid] = meta
            self._save_firms_unlocked()
            return dict(meta), None

    def update_firm(self, firm_id: str, firm_name=None, tagline=None, customer_no=None, gstin=None, fy_label=None, active=None):
        fid = normalize_firm_id(firm_id)
        with self.lock:
            firm = self.firms.get(fid)
            if not firm:
                return None, f"Firm '{fid}' not found."
            if fid == PRIMARY_FIRM_ID and active is False:
                return None, 'Cannot deactivate the primary Mehta Impex platform firm.'
            if customer_no is not None:
                cno_norm = normalize_customer_no(customer_no)
                if cno_norm:
                    conflict = self.find_firm_by_customer_no(cno_norm, exclude_firm_id=fid)
                    if conflict:
                        return None, f"GGL Customer No. #{cno_norm} is already assigned to '{conflict.get('firm_name')}'."
                firm['customer_no'] = cno_norm
            if gstin is not None:
                firm['gstin'] = str(gstin).strip().upper()
            if firm_name is not None and str(firm_name).strip():
                firm['firm_name'] = str(firm_name).strip()
            if tagline is not None:
                firm['tagline'] = str(tagline).strip()
            if fy_label is not None and str(fy_label).strip():
                firm['fy_label'] = str(fy_label).strip()
            if active is not None:
                firm['active'] = bool(active)
            self._save_firms_unlocked()
            return self.get_firm(fid), None
