import os
import io
import re
import json
import time
import base64
import tarfile
import threading
import urllib.request
import urllib.error
from datetime import datetime, timezone


class CloudDataSync:
    """
    Persistent GitHub-backed data sync for ephemeral cloud hosts (e.g., Render Free Tier).
    Activated automatically when GITHUB_DATA_TOKEN and GITHUB_DATA_REPO env vars are configured.
    - pull_on_startup(data_dir): downloads latest tarball snapshot in a single HTTP request.
    - push_files(data_dir, rel_paths, commit_message): pushes 1+ files in a single atomic Git commit,
      retrying transient errors and queueing any failed paths for automatic retry.
    """

    def __init__(self, data_dir: str = None):
        self.token = os.environ.get('GITHUB_DATA_TOKEN', '').strip()
        self.repo = os.environ.get('GITHUB_DATA_REPO', '').strip()
        self.branch = os.environ.get('GITHUB_DATA_BRANCH', 'main').strip() or 'main'
        self.data_dir = data_dir
        self.lock = threading.Lock()
        self.last_sync_at = None
        self.last_sync_status = 'not_configured' if not self.is_enabled() else 'initialized'
        self.last_error = None
        self.pending_paths = self._load_pending_queue() if data_dir else []

    def is_enabled(self) -> bool:
        return bool(self.token and self.repo and '/' in self.repo)

    def _headers(self, accept='application/vnd.github+json'):
        return {
            'Authorization': f'Bearer {self.token}',
            'Accept': accept,
            'User-Agent': 'GGL-Recon-CloudSync',
            'Content-Type': 'application/json',
        }

    def _api(self, method: str, path: str, payload=None, timeout: int = 20):
        url = f"https://api.github.com/repos/{self.repo}{path}"
        data = json.dumps(payload).encode('utf-8') if payload is not None else None
        req = urllib.request.Request(url, data=data, headers=self._headers(), method=method)
        try:
            with urllib.request.urlopen(req, timeout=timeout) as resp:
                raw = resp.read().decode('utf-8')
                return resp.status, (json.loads(raw) if raw else {})
        except urllib.error.HTTPError as e:
            err_body = e.read().decode('utf-8', errors='replace')
            return e.code, {'error': err_body}

    def _pending_file(self, data_dir: str = None) -> str:
        dd = data_dir or self.data_dir
        return os.path.join(dd, '.pending_cloud_sync.json') if dd else ''

    def _load_pending_queue(self, data_dir: str = None) -> list:
        pf = self._pending_file(data_dir)
        if not pf or not os.path.exists(pf):
            return []
        try:
            with open(pf, 'r') as f:
                data = json.load(f)
                return list(data.get('paths', []))
        except Exception:
            return []

    def _save_pending_queue(self, paths: list, data_dir: str = None):
        pf = self._pending_file(data_dir)
        if not pf:
            return
        try:
            os.makedirs(os.path.dirname(pf), exist_ok=True)
            tmp = f"{pf}.tmp.{os.getpid()}.{time.time_ns()}"
            with open(tmp, 'w') as f:
                json.dump({'paths': paths, 'updated_at': datetime.now(timezone.utc).isoformat()}, f, indent=2)
            os.replace(tmp, pf)
        except Exception:
            pass

    def get_status(self) -> dict:
        return {
            'enabled': self.is_enabled(),
            'repo': self.repo if self.is_enabled() else None,
            'branch': self.branch,
            'last_sync_at': self.last_sync_at,
            'last_sync_status': self.last_sync_status,
            'last_error': self.last_error,
            'pending_count': len(self.pending_paths),
        }

    def pull_on_startup(self, data_dir: str) -> tuple:
        """Download full snapshot tarball from private backup repo on container startup."""
        if not self.is_enabled():
            self.last_sync_status = 'not_configured'
            return False, 'Cloud sync disabled (local storage mode)'

        with self.lock:
            url = f"https://api.github.com/repos/{self.repo}/tarball/{self.branch}"
            req = urllib.request.Request(
                url,
                headers={
                    'Authorization': f'Bearer {self.token}',
                    'Accept': 'application/vnd.github+json',
                    'User-Agent': 'GGL-Recon-CloudSync',
                },
            )
            try:
                with urllib.request.urlopen(req, timeout=30) as resp:
                    tar_bytes = resp.read()
            except urllib.error.HTTPError as e:
                err_msg = f"HTTP {e.code} pulling cloud backup"
                self.last_sync_status = 'pull_error'
                self.last_error = err_msg
                return False, err_msg
            except Exception as e:
                err_msg = f"Network error pulling cloud backup: {str(e)}"
                self.last_sync_status = 'pull_error'
                self.last_error = err_msg
                return False, err_msg

            restored_count = 0
            try:
                os.makedirs(data_dir, exist_ok=True)
                real_data_dir = os.path.realpath(data_dir)
                with tarfile.open(fileobj=io.BytesIO(tar_bytes), mode='r:gz') as tf:
                    for member in tf.getmembers():
                        if not member.isfile():
                            continue
                        parts = member.name.split('/', 1)
                        if len(parts) < 2 or not parts[1]:
                            continue
                        rel_path = parts[1].lstrip('/')
                        # Restore primary firm files (including multi-FY states), tenant registry, and isolated tenant data directories
                        is_root_recon = bool(re.match(r'^recon_state(?:_\d{4}-\d{2})?\.json$', rel_path))
                        is_root_data = is_root_recon or rel_path in ('audit_log.json', 'users.json', 'sessions.json', 'firms.json') or rel_path.startswith('pdf_store/')
                        is_tenant_recon = bool(re.match(r'^tenants/[a-z0-9_]+/recon_state(?:_\d{4}-\d{2})?\.json$', rel_path))
                        is_tenant_data = (
                            rel_path.startswith('tenants/')
                            and '/uploads/' not in rel_path
                            and (
                                is_tenant_recon
                                or rel_path.endswith('/audit_log.json')
                                or '/pdf_store/' in rel_path
                            )
                        )
                        if not is_root_data and not is_tenant_data:
                            continue
                        dest_path = os.path.realpath(os.path.join(real_data_dir, rel_path))
                        if os.path.commonpath([real_data_dir, dest_path]) != real_data_dir:
                            continue
                        f_obj = tf.extractfile(member)
                        if f_obj is None:
                            continue
                        content = f_obj.read()
                        os.makedirs(os.path.dirname(dest_path), exist_ok=True)
                        tmp = f"{dest_path}.sync.{os.getpid()}.{time.time_ns()}"
                        with open(tmp, 'wb') as out:
                            out.write(content)
                            out.flush()
                            os.fsync(out.fileno())
                        os.replace(tmp, dest_path)
                        restored_count += 1

                self.last_sync_at = datetime.now(timezone.utc).isoformat()
                self.last_sync_status = 'pulled'
                self.last_error = None
                return True, f"Restored {restored_count} files from cloud backup"
            except Exception as e:
                err_msg = f"Error extracting cloud backup: {str(e)}"
                self.last_sync_status = 'pull_error'
                self.last_error = err_msg
                return False, err_msg

    def push_files(self, data_dir: str, rel_paths: list, commit_message: str) -> tuple:
        """Atomically commit one or more files from data_dir to the private GitHub backup repo, retrying and flushing pending items."""
        if not self.is_enabled():
            return False, 'Cloud sync disabled (saved locally)'

        self.data_dir = self.data_dir or data_dir
        with self.lock:
            queued = self._load_pending_queue(data_dir)
            merged_paths = []
            for p in list(queued) + list(rel_paths or []):
                cp = p.replace('\\', '/').lstrip('/')
                if cp and cp not in merged_paths:
                    merged_paths.append(cp)

            files_to_push = []
            real_data_dir = os.path.realpath(data_dir)
            for clean_rp in merged_paths:
                full_path = os.path.realpath(os.path.join(real_data_dir, clean_rp))
                if os.path.commonpath([real_data_dir, full_path]) != real_data_dir:
                    continue
                if os.path.isfile(full_path):
                    with open(full_path, 'rb') as f:
                        files_to_push.append((clean_rp, f.read()))

            if not files_to_push:
                return False, 'No files to sync'

            last_err = 'Unknown error'
            for attempt in range(3):
                if attempt > 0:
                    time.sleep(0.4 * attempt)
                st, ref_data = self._api('GET', f"/git/ref/heads/{self.branch}")
                if st != 200 or 'object' not in ref_data:
                    last_err = f"Failed to read branch ref ({st})"
                    continue
                head_sha = ref_data['object']['sha']

                st_c, commit_data = self._api('GET', f"/git/commits/{head_sha}")
                if st_c != 200 or 'tree' not in commit_data:
                    last_err = f"Failed to inspect commit ({st_c})"
                    continue
                base_tree_sha = commit_data['tree']['sha']

                tree_entries = []
                blob_failed = False
                for rel_p, raw_bytes in files_to_push:
                    b64 = base64.b64encode(raw_bytes).decode('ascii')
                    st_b, blob_data = self._api('POST', '/git/blobs', {
                        'content': b64,
                        'encoding': 'base64'
                    })
                    if st_b not in (200, 201) or 'sha' not in blob_data:
                        last_err = f"Blob creation failed for {rel_p} ({st_b})"
                        blob_failed = True
                        break
                    tree_entries.append({
                        'path': rel_p,
                        'mode': '100644',
                        'type': 'blob',
                        'sha': blob_data['sha'],
                    })

                if blob_failed:
                    continue

                st_t, tree_data = self._api('POST', '/git/trees', {
                    'base_tree': base_tree_sha,
                    'tree': tree_entries,
                })
                if st_t not in (200, 201) or 'sha' not in tree_data:
                    last_err = f"Tree creation failed ({st_t})"
                    continue

                st_nc, nc_data = self._api('POST', '/git/commits', {
                    'message': commit_message,
                    'tree': tree_data['sha'],
                    'parents': [head_sha],
                })
                if st_nc not in (200, 201) or 'sha' not in nc_data:
                    last_err = f"Commit creation failed ({st_nc})"
                    continue

                st_u, _ = self._api('PATCH', f"/git/refs/heads/{self.branch}", {
                    'sha': nc_data['sha'],
                    'force': False,
                })
                if st_u == 200:
                    self.pending_paths = []
                    self._save_pending_queue([], data_dir)
                    self.last_sync_at = datetime.now(timezone.utc).isoformat()
                    self.last_sync_status = 'synced'
                    self.last_error = None
                    return True, f"Backed up to cloud ({nc_data['sha'][:7]})"
                last_err = f"Ref update returned HTTP {st_u}"

            self.pending_paths = [p for p, _ in files_to_push]
            self._save_pending_queue(self.pending_paths, data_dir)
            self.last_sync_status = 'push_error'
            self.last_error = last_err
            return False, last_err

    def flush_pending(self, data_dir: str = None) -> tuple:
        dd = data_dir or self.data_dir
        if not dd or not self.is_enabled():
            return False, 'Cloud sync disabled'
        queued = self._load_pending_queue(dd)
        if not queued:
            return True, 'No pending items'
        return self.push_files(dd, queued, f"[AUTO_RETRY] Flushed {len(queued)} pending cloud backup file(s)")
