import os
import re
import json
import time
import threading
from datetime import datetime

PRIMARY_FIRM_ID = 'mehta_impex'
RESERVED_FIRM_IDS = {'all', 'system', 'admin', 'login', 'logout', 'api', 'new', 'static', 'public', 'default'}


def normalize_firm_id(raw_id: str) -> str:
    slug = re.sub(r'[^a-z0-9_]+', '_', (raw_id or '').strip().lower()).strip('_')
    return slug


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
                    'supplier_name': 'Gujarat Guardian Limited (GGL)',
                    'fy_label': 'FY 2026–27',
                    'accent_label': 'GGL ModiGuard®',
                    'is_primary': True,
                    'active': True,
                    'created_at': datetime.now().isoformat(),
                }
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
            return dict(f) if f else None

    def list_firms(self) -> list:
        with self.lock:
            return sorted(
                [dict(v) for v in self.firms.values()],
                key=lambda x: (0 if x.get('firm_id') == PRIMARY_FIRM_ID else 1, (x.get('firm_name') or '').lower())
            )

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

    def ensure_tenant_storage(self, firm_id: str):
        tdir = self.get_tenant_data_dir(firm_id)
        os.makedirs(tdir, exist_ok=True)
        os.makedirs(os.path.join(tdir, 'uploads'), exist_ok=True)
        os.makedirs(os.path.join(tdir, 'pdf_store'), exist_ok=True)
        state_file = os.path.join(tdir, 'recon_state.json')
        if not os.path.exists(state_file):
            self._atomic_write(state_file, {
                'invoices': {},
                'credit_notes': {},
                'ledger': {},
                'last_updated': datetime.now().isoformat(),
            })
        audit_file = os.path.join(tdir, 'audit_log.json')
        if not os.path.exists(audit_file):
            self._atomic_write(audit_file, {
                'entries': [],
                'updated_at': datetime.now().isoformat(),
            })
        return tdir

    def create_firm(self, firm_id: str, firm_name: str, tagline: str = '', customer_no: str = '', supplier_name: str = 'Gujarat Guardian Limited (GGL)', fy_label: str = 'FY 2026–27'):
        fid = normalize_firm_id(firm_id)
        fname = (firm_name or '').strip()
        if not fid or len(fid) < 2 or len(fid) > 32:
            return None, 'Firm ID must be 2–32 characters (letters, numbers, underscore).'
        if fid in RESERVED_FIRM_IDS:
            return None, f"Firm ID '{fid}' is reserved. Please choose another ID."
        if not fname or len(fname) < 2:
            return None, 'Firm Name must be at least 2 characters.'

        with self.lock:
            if fid in self.firms:
                return None, f"Firm ID '{fid}' already exists."
            self.ensure_tenant_storage(fid)
            meta = {
                'firm_id': fid,
                'firm_name': fname,
                'tagline': (tagline or 'Flat Glass & Mirror Partner').strip(),
                'customer_no': (customer_no or '').strip(),
                'supplier_name': (supplier_name or 'Gujarat Guardian Limited (GGL)').strip(),
                'fy_label': (fy_label or 'FY 2026–27').strip(),
                'accent_label': 'GGL ModiGuard®',
                'is_primary': False,
                'active': True,
                'created_at': datetime.now().isoformat(),
            }
            self.firms[fid] = meta
            self._save_firms_unlocked()
            return dict(meta), None

    def update_firm(self, firm_id: str, firm_name=None, tagline=None, customer_no=None, fy_label=None, active=None):
        fid = normalize_firm_id(firm_id)
        with self.lock:
            firm = self.firms.get(fid)
            if not firm:
                return None, f"Firm '{fid}' not found."
            if fid == PRIMARY_FIRM_ID and active is False:
                return None, 'Cannot deactivate the primary Mehta Impex platform firm.'
            if firm_name is not None and str(firm_name).strip():
                firm['firm_name'] = str(firm_name).strip()
            if tagline is not None:
                firm['tagline'] = str(tagline).strip()
            if customer_no is not None:
                firm['customer_no'] = str(customer_no).strip()
            if fy_label is not None and str(fy_label).strip():
                firm['fy_label'] = str(fy_label).strip()
            if active is not None:
                firm['active'] = bool(active)
            self._save_firms_unlocked()
            return dict(firm), None
