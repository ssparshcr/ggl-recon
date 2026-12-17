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
        self.reset_tokens = {}  # sha256(token) -> {firm_id, username, purpose, expires_ts, created_at}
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
                        u_file_json = json.load(f)
                        raw_users = u_file_json.get('users', {})
                        self.reset_tokens = dict(u_file_json.get('reset_tokens', {}) or {})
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
        self._atomic_write(self.users_file, {'users': self.users, 'reset_tokens': self.reset_tokens, 'updated_at': now_iso})

    def _save_users_unlocked(self):
        self._prune_expired_reset_tokens_unlocked()
        self._atomic_write(self.users_file, {
            'users': self.users,
            'reset_tokens': self.reset_tokens,
            'updated_at': datetime.now().isoformat()
        })

    def _prune_expired_reset_tokens_unlocked(self):
        now_ts = time.time()
        expired = [h for h, meta in self.reset_tokens.items() if meta.get('expires_ts', 0) < now_ts]
        for h in expired:
            del self.reset_tokens[h]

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
            'email': u.get('email', ''),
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

    def create_user(self, username: str, name: str, role: str, password: str, firm_id: str = PRIMARY_FIRM_ID, email: str = ''):
        fid = normalize_firm_id(firm_id) or PRIMARY_FIRM_ID
        uname = (username or '').strip().lower()
        clean_email = (email or '').strip().lower()
        if not uname or not uname.replace('_', '').replace('-', '').replace('.', '').isalnum():
            return None, 'Login ID must be alphanumeric (letters, numbers, _, -, . allowed).'
        if clean_email and ('@' not in clean_email or '.' not in clean_email.split('@')[-1]):
            return None, 'Invalid email address format.'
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
                'email': clean_email,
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

    def update_user(self, acting_username: str, target_username: str, role=None, name=None, active=None, new_password=None, firm_id: str = PRIMARY_FIRM_ID, email=None):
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
            if email is not None:
                clean_email = str(email).strip().lower()
                if clean_email and ('@' not in clean_email or '.' not in clean_email.split('@')[-1]):
                    return None, 'Invalid email address format.'
                user['email'] = clean_email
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

    def create_reset_token(self, username: str, firm_id: str = PRIMARY_FIRM_ID, purpose: str = 'reset', ttl_seconds: int = 1800):
        """Create a single-use password reset or onboarding token (raw token returned; SHA-256 hash stored)."""
        fid = normalize_firm_id(firm_id) or PRIMARY_FIRM_ID
        uname = (username or '').strip().lower()
        ckey = self._user_key(fid, uname)
        with self.lock:
            u = self.users.get(ckey)
            if not u:
                return None, None, f"User '{uname}' not found in firm '{fid}'."
            if not u.get('active', True):
                return None, None, 'Account is deactivated.'
            raw_tok = secrets.token_urlsafe(32)
            tok_hash = hashlib.sha256(raw_tok.encode('utf-8')).hexdigest()
            self.reset_tokens[tok_hash] = {
                'firm_id': fid,
                'username': uname,
                'purpose': purpose,
                'created_at': datetime.now().isoformat(),
                'expires_ts': time.time() + max(300, int(ttl_seconds)),
            }
            self._save_users_unlocked()
            return raw_tok, self._public_user_dict(u), None

    def lookup_user_for_reset(self, username: str = '', email: str = '', firm_id: str = None, tenant_manager=None):
        """Resolve an active user for self-service password reset matching (firm_id, username) and optional email."""
        uname = (username or '').strip().lower()
        em = (email or '').strip().lower()
        explicit_fid = normalize_firm_id(firm_id) if (firm_id and str(firm_id).strip()) else ''
        with self.lock:
            candidates = []
            for u in self.users.values():
                if not u.get('active', True):
                    continue
                u_fid = u.get('firm_id') or PRIMARY_FIRM_ID
                if tenant_manager:
                    fm = tenant_manager.get_firm(u_fid)
                    if not fm or not fm.get('active', True):
                        continue
                if explicit_fid and u_fid != explicit_fid:
                    continue
                if uname and u.get('username') != uname:
                    continue
                if em and (u.get('email') or '').strip().lower() != em:
                    continue
                if not u.get('email'):
                    continue
                candidates.append(u)
            if len(candidates) == 1:
                return self._public_user_dict(candidates[0])
            return None

    def validate_reset_token(self, raw_token: str):
        tok = (raw_token or '').strip()
        if not tok:
            return None, 'Missing reset token.'
        tok_hash = hashlib.sha256(tok.encode('utf-8')).hexdigest()
        with self.lock:
            self._prune_expired_reset_tokens_unlocked()
            meta = self.reset_tokens.get(tok_hash)
            if not meta:
                return None, 'This reset/onboarding link has expired or already been used.'
            ckey = self._user_key(meta['firm_id'], meta['username'])
            u = self.users.get(ckey)
            if not u or not u.get('active', True):
                return None, 'Account is unavailable or deactivated.'
            return {
                'firm_id': meta['firm_id'],
                'username': meta['username'],
                'name': u.get('name', meta['username']),
                'email': u.get('email', ''),
                'purpose': meta.get('purpose', 'reset'),
            }, None

    def complete_reset_password(self, raw_token: str, new_password: str):
        if not new_password or len(new_password) < 4:
            return None, 'New password must be at least 4 characters long.'
        tok = (raw_token or '').strip()
        tok_hash = hashlib.sha256(tok.encode('utf-8')).hexdigest()
        with self.lock:
            self._prune_expired_reset_tokens_unlocked()
            meta = self.reset_tokens.get(tok_hash)
            if not meta:
                return None, 'This reset/onboarding link has expired or already been used.'
            fid = meta['firm_id']
            uname = meta['username']
            ckey = self._user_key(fid, uname)
            u = self.users.get(ckey)
            if not u or not u.get('active', True):
                return None, 'Account is unavailable or deactivated.'
            new_salt = secrets.token_hex(16)
            u['salt'] = new_salt
            u['password_hash'] = _hash_password(new_password, new_salt)
            del self.reset_tokens[tok_hash]
            self.failed_attempts.pop(f"acct:{fid}:{uname}", None)
            self._save_users_unlocked()
            return self._public_user_dict(u), None
