import os
import json
import time
import uuid
import threading
from datetime import datetime, timezone, timedelta

IST_TZ = timezone(timedelta(hours=5, minutes=30))


class AuditLogger:
    """Thread-safe persistent Audit Trail logger for Admin backtracking of all dashboard changes."""

    def __init__(self, data_dir: str, max_entries: int = 2000):
        self.data_dir = data_dir
        self.log_file = os.path.join(data_dir, 'audit_log.json')
        self.max_entries = max_entries
        self.lock = threading.Lock()
        self.entries = []
        self.load()

    def _atomic_write(self, payload: dict):
        os.makedirs(self.data_dir, exist_ok=True)
        tmp = f"{self.log_file}.tmp.{os.getpid()}.{threading.get_ident()}.{time.time_ns()}"
        with open(tmp, 'w') as f:
            json.dump(payload, f, indent=2)
            f.flush()
            os.fsync(f.fileno())
        os.replace(tmp, self.log_file)

    def load(self):
        with self.lock:
            if os.path.exists(self.log_file):
                try:
                    with open(self.log_file, 'r') as f:
                        data = json.load(f)
                        self.entries = data.get('entries', [])
                        if not isinstance(self.entries, list):
                            self.entries = []
                except Exception as e:
                    print(f"Error loading audit_log.json: {e}")
                    self.entries = []
            else:
                self.entries = []
                self._atomic_write({'entries': [], 'updated_at': datetime.now(timezone.utc).isoformat()})

    def record(
        self,
        user: dict,
        action: str,
        category: str,
        target: str,
        summary: str,
        changes: list = None,
        snapshot: dict = None,
        client_ip: str = 'unknown',
        cloud_synced: bool = False,
        cloud_info: str = '',
    ) -> dict:
        now_utc = datetime.now(timezone.utc)
        now_ist = now_utc.astimezone(IST_TZ)
        entry = {
            'id': f"aud_{int(time.time() * 1000)}_{uuid.uuid4().hex[:6]}",
            'timestamp_ist': now_ist.strftime('%Y-%m-%d %H:%M:%S IST'),
            'date_ist': now_ist.strftime('%Y-%m-%d'),
            'timestamp_utc': now_utc.isoformat(),
            'username': (user or {}).get('username', 'system'),
            'user_name': (user or {}).get('name', (user or {}).get('username', 'system')),
            'role': (user or {}).get('role', 'system'),
            'client_ip': client_ip or 'unknown',
            'action': action,
            'category': category,
            'target': target,
            'summary': summary,
            'changes': changes or [],
            'snapshot': snapshot,
            'cloud_synced': bool(cloud_synced),
            'cloud_info': cloud_info or '',
        }
        with self.lock:
            self.entries.insert(0, entry)
            if len(self.entries) > self.max_entries:
                self.entries = self.entries[:self.max_entries]
            self._atomic_write({'entries': self.entries, 'updated_at': now_utc.isoformat()})
        return entry

    def mark_cloud_status(self, entry_id: str, cloud_synced: bool, cloud_info: str):
        with self.lock:
            for e in self.entries:
                if e.get('id') == entry_id:
                    e['cloud_synced'] = bool(cloud_synced)
                    e['cloud_info'] = cloud_info or ''
                    self._atomic_write({'entries': self.entries, 'updated_at': datetime.now(timezone.utc).isoformat()})
                    return True
        return False

    def get_entry(self, entry_id: str):
        with self.lock:
            for e in self.entries:
                if e.get('id') == entry_id:
                    return dict(e)
        return None

    def list_entries(self, category: str = None, search: str = None, limit: int = 200) -> list:
        with self.lock:
            items = list(self.entries)
        if category and category != 'all':
            items = [e for e in items if e.get('category') == category]
        if search and search.strip():
            q = search.strip().lower()
            items = [
                e for e in items
                if q in json.dumps(e, ensure_ascii=False).lower()
            ]
        return items[:max(1, min(limit, 1000))]
