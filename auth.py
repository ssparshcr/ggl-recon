import os
import json
import time
import hmac
import hashlib
import secrets
import threading
from datetime import datetime, timedelta

from tenants import PRIMARY_FIRM_ID, normalize_firm_id

ROLES = {
    'admin': {
        'label': 'Administrator',
        'description': 'Full access: edit rates, upload PDFs, export reports, and manage users/roles.',
        'permissions': ['view', 'edit_rates', 'upload_docs', 'manage_users'],
        'can_edit': True,
    },
    'editor': {
        'label': 'Accounts Editor',
        'description': 'Operational access: view dashboard, edit discussed rates & surcharges, and upload PDFs.',
        'permissions': ['view', 'edit_rates', 'upload_docs'],
        'can_edit': True,
    },
    'viewer': {
        'label': 'Read-Only Viewer',
        'description': 'Audit access: view dashboard, inspect PDFs, and download reports. Cannot modify data.',
        'permissions': ['view'],
        'can_edit': False,
    },
}


def _hash_password(password: str, salt: str) -> str:
    """Hash password securely using PBKDF2-HMAC-SHA256."""
    dk = hashlib.pbkdf2_hmac('sha256', password.encode('utf-8'), salt.encode('utf-8'), 200_000)
    return dk.hex()


class AuthManager:
    """Thread-safe Multi-Tenant Authentication, Session, and Role-Based Access Control manager."""

    def __init__(self, data_dir: str):
        self.data_dir = data_dir
        self.users_file = os.path.join(data_dir, 'users.json')
        self.sessions_file = os.path.join(data_dir, 'sessions.json')
        self.lock = threading.RLock()
        self.users = {}
        self.sessions = {}
        self.failed_attempts = {}  # key -> list of failure timestamps
        self.max_failed_attempts = 10
        self.rate_limit_window = 300  # 5 minutes
        self._load_all()

    def _user_key(self, firm_id: str, username: str) -> str:
        fid = normalize_firm_id(firm_id) or PRIMARY_FIRM_ID
        uname = (username or '').strip().lower()
        return f"{fid}:{uname}"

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
            if os.path.exists(self.users_file):
                try:
                    with open(self.users_file, 'r') as f:
                        raw_users = json.load(f).get('users', {})
                    normalized = {}
                    for k, u in raw_users.items():
                        if not isinstance(u, dict):
                            continue
                        fid = normalize_firm_id(u.get('firm_id') or '') or PRIMARY_FIRM_ID
                        uname = (u.get('username') or k.split(':')[-1]).strip().lower()
                        ckey = f"{fid}:{uname}"
                        u['firm_id'] = fid
                        u['username'] = uname
                        if fid == PRIMARY_FIRM_ID and uname == 'admin' and 'is_platform_owner' not in u:
                            u['is_platform_owner'] = True
                            migrated = True
                        if fid != PRIMARY_FIRM_ID and u.get('is_platform_owner'):
                            u['is_platform_owner'] = False
                            migrated = True
                        if k != ckey:
                            migrated = True
                        normalized[ckey] = u
                    self.users = normalized
                except Exception as e:
                    print(f"Error loading users.json: {e}")
                    self.users = {}
            else:
                self.users = {}

            if not self.users:
                self._seed_default_users()
            elif migrated:
                self._save_users_unlocked()

            if os.path.exists(self.sessions_file):
                try:
                    with open(self.sessions_file, 'r') as f:
                        self.sessions = json.load(f).get('sessions', {})
                    for sess in self.sessions.values():
                        if isinstance(sess, dict) and 'firm_id' not in sess:
                            sess['firm_id'] = PRIMARY_FIRM_ID
                except Exception as e:
                    print(f"Error loading sessions.json: {e}")
                    self.sessions = {}
            else:
                self.sessions = {}

            self._prune_expired_sessions_unlocked()

    def _seed_default_users(self):
        now_iso = datetime.now().isoformat()
        defaults = [
            ('admin', 'Mehta Impex Admin', 'admin', 'admin', True),
            ('viewer', 'Audit Viewer (Read-Only)', 'viewer', 'Viewer@2026', False),
        ]
        for uname, display_name, role, pwd, is_owner in defaults:
            salt = secrets.token_hex(16)
            ckey = self._user_key(PRIMARY_FIRM_ID, uname)
            self.users[ckey] = {
                'username': uname,
                'firm_id': PRIMARY_FIRM_ID,
                'name': display_name,
                'role': role,
                'is_platform_owner': is_owner,
                'salt': salt,
                'password_hash': _hash_password(pwd, salt),
                'active': True,
                'created_at': now_iso,
                'last_login': None,
            }
        self._atomic_write(self.users_file, {'users': self.users, 'updated_at': now_iso})

    def _save_users_unlocked(self):
        self._atomic_write(self.users_file, {
            'users': self.users,
            'updated_at': datetime.now().isoformat()
        })

    def _save_sessions_unlocked(self):
        self._atomic_write(self.sessions_file, {
            'sessions': self.sessions,
            'updated_at': datetime.now().isoformat()
        })

    def _prune_expired_sessions_unlocked(self):
        now_ts = time.time()
        expired = [tok for tok, s in self.sessions.items() if s.get('expires_ts', 0) < now_ts]
        if expired:
            for tok in expired:
                del self.sessions[tok]
            self._save_sessions_unlocked()

    def _public_user_dict(self, u: dict) -> dict:
        role = u.get('role', 'viewer')
        role_meta = ROLES.get(role, ROLES['viewer'])
        fid = normalize_firm_id(u.get('firm_id') or '') or PRIMARY_FIRM_ID
        is_owner = bool(fid == PRIMARY_FIRM_ID and role == 'admin' and u.get('is_platform_owner'))
        perms = list(role_meta['permissions'])
        if is_owner and 'manage_firms' not in perms:
            perms.append('manage_firms')
        return {
            'username': u['username'],
            'firm_id': fid,
            'name': u.get('name', u['username']),
            'role': role,
            'role_label': role_meta['label'],
            'permissions': perms,
            'can_edit': bool(role_meta['can_edit']),
            'is_platform_owner': is_owner,
            'active': bool(u.get('active', True)),
            'created_at': u.get('created_at'),
            'last_login': u.get('last_login'),
        }

    def _check_rate_limit_unlocked(self, key: str):
        now = time.time()
        cutoff = now - self.rate_limit_window
        attempts = [t for t in self.failed_attempts.get(key, []) if t > cutoff]
        if attempts:
            self.failed_attempts[key] = attempts
        elif key in self.failed_attempts:
            del self.failed_attempts[key]
        if len(attempts) >= self.max_failed_attempts:
            retry_after = max(1, int(self.rate_limit_window - (now - attempts[0])))
            return False, retry_after
        return True, 0

    def _record_failure_unlocked(self, key: str):
        now = time.time()
        cutoff = now - self.rate_limit_window
        attempts = [t for t in self.failed_attempts.get(key, []) if t > cutoff]
        attempts.append(now)
        self.failed_attempts[key] = attempts

    def authenticate(self, username: str, password: str, remember: bool = False, client_ip: str = 'local', firm_id: str = None, tenant_manager=None):
        """Verify credentials with strict firm isolation, brute-force rate limiting, and session token issuance."""
        uname = (username or '').strip().lower()
        if not uname or not password:
            return None, 'Please enter both Login ID and Password.'

        explicit_fid = normalize_firm_id(firm_id) if (firm_id and str(firm_id).strip()) else ''
        ip_key = f"ip:{client_ip or 'unknown'}"

        with self.lock:
            ok_ip, wait_ip = self._check_rate_limit_unlocked(ip_key)
            if not ok_ip:
                return {'rate_limited': True, 'retry_after': wait_ip}, f'Too many failed sign-in attempts. Please wait {wait_ip}s before retrying.'

            target_fid = explicit_fid
            user = None

            if explicit_fid:
                if tenant_manager:
                    f_meta = tenant_manager.get_firm(explicit_fid)
                    if not f_meta:
                        self._record_failure_unlocked(ip_key)
                        return None, 'Invalid Firm Workspace or Login ID / Password.'
                    if not f_meta.get('active', True):
                        return None, 'This firm workspace is currently suspended. Contact Platform Owner.'
                user = self.users.get(self._user_key(explicit_fid, uname))
                target_fid = explicit_fid
            else:
                # Try primary firm first if present
                primary_candidate = self.users.get(self._user_key(PRIMARY_FIRM_ID, uname))
                if primary_candidate:
                    user = primary_candidate
                    target_fid = PRIMARY_FIRM_ID
                else:
                    # Try unambiguous unique username lookup across other active firms
                    matches = []
                    for u in self.users.values():
                        if u.get('username') == uname and u.get('firm_id') != PRIMARY_FIRM_ID:
                            if tenant_manager:
                                f_meta = tenant_manager.get_firm(u.get('firm_id'))
                                if not f_meta or not f_meta.get('active', True):
                                    continue
                            matches.append(u)
                    if len(matches) == 1:
                        user = matches[0]
                        target_fid = user.get('firm_id')
                    elif len(matches) > 1:
                        return None, 'Multiple companies use this Login ID. Please sign in using your company Workspace / Firm ID or portal URL.'
                    else:
                        target_fid = PRIMARY_FIRM_ID

            acct_key = f"acct:{target_fid}:{uname}"
            ok_acct, wait_acct = self._check_rate_limit_unlocked(acct_key)
            if not ok_acct:
                return {'rate_limited': True, 'retry_after': wait_acct}, f'Too many failed sign-in attempts. Please wait {wait_acct}s before retrying.'

            if not user:
                self._record_failure_unlocked(ip_key)
                self._record_failure_unlocked(acct_key)
                return None, 'Invalid Login ID or Password.'
            if not user.get('active', True):
                return None, 'This account has been deactivated. Contact your Administrator.'
            if tenant_manager:
                f_meta = tenant_manager.get_firm(target_fid)
                if f_meta and not f_meta.get('active', True):
                    return None, 'This firm workspace is currently suspended. Contact Platform Owner.'

            expected_hash = user.get('password_hash', '')
            actual_hash = _hash_password(password, user.get('salt', ''))
            if not hmac.compare_digest(expected_hash, actual_hash):
                self._record_failure_unlocked(ip_key)
                self._record_failure_unlocked(acct_key)
                return None, 'Invalid Login ID or Password.'

            self.failed_attempts.pop(ip_key, None)
            self.failed_attempts.pop(acct_key, None)

            ttl_seconds = 7 * 86400 if remember else 86400
            token = secrets.token_urlsafe(32)
            now = datetime.now()
            self.sessions[token] = {
                'username': uname,
                'firm_id': target_fid,
                'role': user.get('role', 'viewer'),
                'created_at': now.isoformat(),
                'expires_ts': time.time() + ttl_seconds,
                'expires_at': (now + timedelta(seconds=ttl_seconds)).isoformat(),
            }
            user['last_login'] = now.isoformat()
            self._prune_expired_sessions_unlocked()
            self._save_users_unlocked()
            self._save_sessions_unlocked()
            return {'token': token, 'ttl': ttl_seconds, 'user': self._public_user_dict(user)}, None

    def get_session_user(self, token: str, tenant_manager=None):
        """Resolve a session cookie token to the current active user dict or None."""
        if not token:
            return None
        with self.lock:
            sess = self.sessions.get(token)
            if not sess:
                return None
            if sess.get('expires_ts', 0) < time.time():
                del self.sessions[token]
                self._save_sessions_unlocked()
                return None
            fid = normalize_firm_id(sess.get('firm_id') or '') or PRIMARY_FIRM_ID
            uname = sess.get('username', '')
            user = self.users.get(self._user_key(fid, uname))
            if not user or not user.get('active', True):
                return None
            if tenant_manager:
                f_meta = tenant_manager.get_firm(fid)
                if not f_meta or not f_meta.get('active', True):
                    return None
            return self._public_user_dict(user)

    def logout(self, token: str):
        if not token:
            return
        with self.lock:
            if token in self.sessions:
                del self.sessions[token]
                self._save_sessions_unlocked()

    def revoke_firm_sessions(self, firm_id: str):
        fid = normalize_firm_id(firm_id) or PRIMARY_FIRM_ID
        with self.lock:
            to_del = [tok for tok, s in self.sessions.items() if (s.get('firm_id') or PRIMARY_FIRM_ID) == fid]
            for tok in to_del:
                del self.sessions[tok]
            if to_del:
                self._save_sessions_unlocked()

    def has_permission(self, user: dict, permission: str) -> bool:
        if not user:
            return False
        if permission == 'manage_firms':
            return bool(user.get('firm_id') == PRIMARY_FIRM_ID and user.get('is_platform_owner'))
        return permission in user.get('permissions', [])

    def list_users(self, firm_id: str = PRIMARY_FIRM_ID) -> list:
        fid = normalize_firm_id(firm_id) or PRIMARY_FIRM_ID
        with self.lock:
            firm_users = [
                self._public_user_dict(u)
                for u in self.users.values()
                if (u.get('firm_id') or PRIMARY_FIRM_ID) == fid
            ]
            firm_users.sort(key=lambda x: x['username'])
            return firm_users

    def count_users_by_firm(self) -> dict:
        with self.lock:
            counts = {}
            for u in self.users.values():
                fid = u.get('firm_id') or PRIMARY_FIRM_ID
                counts[fid] = counts.get(fid, 0) + 1
            return counts

    def change_own_password(self, username: str, current_password: str, new_password: str, firm_id: str = PRIMARY_FIRM_ID):
        uname = (username or '').strip().lower()
        fid = normalize_firm_id(firm_id) or PRIMARY_FIRM_ID
        if not new_password or len(new_password) < 4:
            return False, 'New password must be at least 4 characters long.'
        with self.lock:
            user = self.users.get(self._user_key(fid, uname))
            if not user:
                return False, 'User account not found.'
            if not hmac.compare_digest(user['password_hash'], _hash_password(current_password or '', user['salt'])):
                return False, 'Current password is incorrect.'
            new_salt = secrets.token_hex(16)
            user['salt'] = new_salt
            user['password_hash'] = _hash_password(new_password, new_salt)
            self._save_users_unlocked()
            return True, 'Password updated successfully.'

    def create_user(self, username: str, name: str, role: str, password: str, firm_id: str = PRIMARY_FIRM_ID):
        fid = normalize_firm_id(firm_id) or PRIMARY_FIRM_ID
        uname = (username or '').strip().lower()
        if not uname or not uname.replace('_', '').replace('-', '').replace('.', '').isalnum():
            return None, 'Login ID must be alphanumeric (letters, numbers, _, -, . allowed).'
        if role not in ROLES:
            return None, f'Invalid role: {role}'
        if not password or len(password) < 4:
            return None, 'Password must be at least 4 characters long.'

        ckey = self._user_key(fid, uname)
        with self.lock:
            if ckey in self.users:
                return None, f"Login ID '{uname}' already exists in this firm."
            salt = secrets.token_hex(16)
            self.users[ckey] = {
                'username': uname,
                'firm_id': fid,
                'name': (name or uname).strip(),
                'role': role,
                'is_platform_owner': False,
                'salt': salt,
                'password_hash': _hash_password(password, salt),
                'active': True,
                'created_at': datetime.now().isoformat(),
                'last_login': None,
            }
            self._save_users_unlocked()
            return self._public_user_dict(self.users[ckey]), None

    def update_user(self, acting_username: str, target_username: str, role=None, name=None, active=None, new_password=None, firm_id: str = PRIMARY_FIRM_ID):
        fid = normalize_firm_id(firm_id) or PRIMARY_FIRM_ID
        t_uname = (target_username or '').strip().lower()
        a_uname = (acting_username or '').strip().lower()
        ckey = self._user_key(fid, t_uname)
        with self.lock:
            user = self.users.get(ckey)
            if not user:
                return None, f"User '{t_uname}' not found in this firm."

            new_role = role if role is not None else user['role']
            new_active = bool(active) if active is not None else user.get('active', True)
            if new_role not in ROLES:
                return None, f"Invalid role: {new_role}"

            if user.get('is_platform_owner') and (new_role != 'admin' or not new_active):
                return None, 'Cannot demote or deactivate the primary Platform Owner account.'

            if user['role'] == 'admin' and (new_role != 'admin' or not new_active):
                active_admins = [
                    u for u in self.users.values()
                    if (u.get('firm_id') or PRIMARY_FIRM_ID) == fid
                    and u['role'] == 'admin'
                    and u.get('active', True)
                    and u['username'] != t_uname
                ]
                if not active_admins:
                    return None, 'Cannot demote or deactivate the only active Administrator account in this firm.'

            if t_uname == a_uname and not new_active:
                return None, 'You cannot deactivate your own currently logged-in account.'

            if name is not None and str(name).strip():
                user['name'] = str(name).strip()
            user['role'] = new_role
            user['active'] = new_active

            if new_password:
                if len(new_password) < 4:
                    return None, 'New password must be at least 4 characters long.'
                new_salt = secrets.token_hex(16)
                user['salt'] = new_salt
                user['password_hash'] = _hash_password(new_password, new_salt)

            if not new_active:
                to_del = [
                    tok for tok, s in self.sessions.items()
                    if s.get('username') == t_uname and (s.get('firm_id') or PRIMARY_FIRM_ID) == fid
                ]
                for tok in to_del:
                    del self.sessions[tok]
                if to_del:
                    self._save_sessions_unlocked()

            self._save_users_unlocked()
            return self._public_user_dict(user), None

    def delete_user(self, acting_username: str, target_username: str, firm_id: str = PRIMARY_FIRM_ID):
        fid = normalize_firm_id(firm_id) or PRIMARY_FIRM_ID
        t_uname = (target_username or '').strip().lower()
        a_uname = (acting_username or '').strip().lower()
        if t_uname == a_uname:
            return False, 'You cannot delete your own currently logged-in account.'
        ckey = self._user_key(fid, t_uname)
        with self.lock:
            user = self.users.get(ckey)
            if not user:
                return False, f"User '{t_uname}' not found in this firm."
            if user.get('is_platform_owner'):
                return False, 'Cannot delete the primary Platform Owner account.'
            if user['role'] == 'admin' and user.get('active', True):
                other_admins = [
                    u for u in self.users.values()
                    if (u.get('firm_id') or PRIMARY_FIRM_ID) == fid
                    and u['role'] == 'admin'
                    and u.get('active', True)
                    and u['username'] != t_uname
                ]
                if not other_admins:
                    return False, 'Cannot delete the only active Administrator account in this firm.'
            del self.users[ckey]
            to_del = [
                tok for tok, s in self.sessions.items()
                if s.get('username') == t_uname and (s.get('firm_id') or PRIMARY_FIRM_ID) == fid
            ]
            for tok in to_del:
                del self.sessions[tok]
            self._save_users_unlocked()
            if to_del:
                self._save_sessions_unlocked()
            return True, f"User '{t_uname}' deleted."
