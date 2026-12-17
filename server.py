import os
import io
import sys
import html as html_lib
import json
import shutil
import hashlib
import zipfile
import threading
import time
from email.parser import BytesParser
from email.policy import default as email_policy
from http.server import HTTPServer, BaseHTTPRequestHandler
from http.cookies import SimpleCookie
from socketserver import ThreadingMixIn
from datetime import datetime
from urllib.parse import urlparse, parse_qs, quote

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
LOCAL_PKGS = os.path.join(os.path.dirname(BASE_DIR), 'python_packages')
if os.path.isdir(LOCAL_PKGS) and LOCAL_PKGS not in sys.path:
    sys.path.append(LOCAL_PKGS)
if BASE_DIR not in sys.path:
    sys.path.append(BASE_DIR)

from pdf_parser import parse_invoice_pdf, parse_credit_note_pdf, parse_ledger_pdf, classify_pdf_type
from engine import ReconEngine
from excel_generator import generate_reconciliation_workbook
from pdf_report_generator import generate_monthly_claim_pdf
from auth import AuthManager, ROLES
from audit_log import AuditLogger
from cloud_sync import CloudDataSync
from mailer import Mailer
from tenants import (
    TenantManager,
    PRIMARY_FIRM_ID,
    DEFAULT_FY,
    normalize_firm_id,
    normalize_fy_id,
    fy_display_label,
    fy_short_label,
    infer_fy_from_date,
    normalize_customer_no,
)

PORT = int(os.environ.get('PORT', 8085))
DATA_DIR = os.environ.get('DATA_DIR', os.path.join(BASE_DIR, 'data'))
UPLOAD_DIR = os.path.join(DATA_DIR, 'uploads')
PDF_STORE_DIR = os.path.join(DATA_DIR, 'pdf_store')
EXCEL_PATH = os.environ.get('EXCEL_PATH', os.path.join(DATA_DIR, 'GGL_Master_Reconciliation.xlsx'))

os.makedirs(DATA_DIR, exist_ok=True)
os.makedirs(UPLOAD_DIR, exist_ok=True)
os.makedirs(PDF_STORE_DIR, exist_ok=True)
os.makedirs(os.path.dirname(EXCEL_PATH), exist_ok=True)

cloud_sync = CloudDataSync(data_dir=DATA_DIR)
if cloud_sync.is_enabled():
    ok_pull, pull_msg = cloud_sync.pull_on_startup(DATA_DIR)
    print(f"[CloudSync startup] ok={ok_pull}: {pull_msg}")

mailer = Mailer()
tenant_manager = TenantManager(DATA_DIR)
auth_manager = AuthManager(DATA_DIR)


def _cloud_retry_worker():
    while True:
        time.sleep(60)
        try:
            if cloud_sync.is_enabled() and cloud_sync.pending_paths:
                ok_f, msg_f = cloud_sync.flush_pending(DATA_DIR)
                if ok_f:
                    print(f"[CloudSync auto-retry] {msg_f}")
        except Exception as _ce:
            print(f"[CloudSync retry err] {_ce}")


if cloud_sync.is_enabled():
    threading.Thread(target=_cloud_retry_worker, daemon=True, name='cloud-sync-retry').start()

_tenant_ctx_lock = threading.RLock()
_tenant_contexts = {}
_firm_locks = {}
_firm_audits = {}


def get_tenant_context(firm_id: str = PRIMARY_FIRM_ID, fy_id: str = DEFAULT_FY):
    fid = normalize_firm_id(firm_id) or PRIMARY_FIRM_ID
    nf = normalize_fy_id(fy_id) or DEFAULT_FY
    meta = tenant_manager.get_firm(fid)
    if not meta:
        return None
    if nf not in (meta.get('active_fys') or [DEFAULT_FY]):
        nf = DEFAULT_FY

    ctx_key = (fid, nf)
    with _tenant_ctx_lock:
        if fid not in _firm_locks:
            _firm_locks[fid] = threading.RLock()
        if fid not in _firm_audits:
            _firm_audits[fid] = AuditLogger(tenant_manager.get_tenant_data_dir(fid))

        ctx = _tenant_contexts.get(ctx_key)
        if ctx is None:
            tdir = tenant_manager.ensure_tenant_storage(fid, nf)
            t_upload = os.path.join(tdir, 'uploads')
            t_pdf = os.path.join(tdir, 'pdf_store')
            state_rel = tenant_manager.get_state_rel_name(nf)
            ledger_pdf_name = tenant_manager.get_ledger_pdf_name(nf)
            if fid == PRIMARY_FIRM_ID and nf == DEFAULT_FY:
                t_excel = EXCEL_PATH
                t_claim = os.path.join(tdir, 'GGL_Rate_Difference_Claim_Report_FY26-27.pdf')
            else:
                t_excel = os.path.join(tdir, f"GGL_Master_Reconciliation_{nf}.xlsx")
                t_claim = os.path.join(tdir, f"GGL_Rate_Difference_Claim_Report_{nf}.pdf")

            t_engine = ReconEngine(data_file=os.path.join(tdir, state_rel), firm_id=fid, fy=nf)
            t_audit = _firm_audits[fid]
            t_lock = _firm_locks[fid]
            try:
                if any(inv.get('rates_assumed') for inv in t_engine.invoices.values()):
                    meta_for_fy = dict(meta)
                    meta_for_fy['fy_label'] = fy_display_label(nf)
                    generate_reconciliation_workbook(t_engine, t_excel, firm_meta=meta_for_fy)
            except Exception as _ex:
                print(f"[Tenant {fid}/{nf} Excel refresh] {_ex}")
            ctx = {
                'firm_id': fid,
                'fy': nf,
                'fy_label': fy_display_label(nf),
                'fy_short': fy_short_label(nf),
                'state_rel': state_rel,
                'ledger_pdf_name': ledger_pdf_name,
                'meta': meta,
                'data_dir': tdir,
                'upload_dir': t_upload,
                'pdf_store_dir': t_pdf,
                'excel_path': t_excel,
                'claim_pdf_path': t_claim,
                'engine': t_engine,
                'audit_logger': t_audit,
                'mutation_lock': t_lock,
                'sync_prefix': tenant_manager.get_tenant_sync_prefix(fid),
            }
            _tenant_contexts[ctx_key] = ctx
        else:
            ctx['meta'] = meta
        return ctx


PRIMARY_CTX = get_tenant_context(PRIMARY_FIRM_ID, DEFAULT_FY)
engine = PRIMARY_CTX['engine']
audit_logger = PRIMARY_CTX['audit_logger']
_mutation_lock = PRIMARY_CTX['mutation_lock']

MAX_JSON_BYTES = 1 * 1024 * 1024      # 1 MB max JSON payload
MAX_UPLOAD_BYTES = 25 * 1024 * 1024   # 25 MB max PDF upload

LOGIN_HTML = """<!DOCTYPE html>
<html lang="en" data-theme="dark">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title>Sign In | GGL-Recon Audit System</title>
  <link rel="preconnect" href="https://fonts.googleapis.com">
  <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
  <link href="https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;500;600;700;800&family=JetBrains+Mono:wght@500;600;700;800&display=swap" rel="stylesheet">
  <style>
    :root[data-theme="dark"] {
      --bg: #060B17;
      --mesh-1: rgba(56, 189, 248, 0.16);
      --mesh-2: rgba(129, 140, 248, 0.16);
      --mesh-3: rgba(16, 185, 129, 0.10);
      --shell-bg: rgba(13, 21, 40, 0.86);
      --left-bg: linear-gradient(155deg, rgba(16, 31, 62, 0.96), rgba(11, 20, 42, 0.98));
      --right-bg: rgba(13, 21, 40, 0.92);
      --surface: rgba(30, 43, 76, 0.55);
      --border: rgba(148, 163, 184, 0.16);
      --border-strong: rgba(56, 189, 248, 0.30);
      --text: #F1F5F9;
      --text-muted: #94A3B8;
      --text-dim: #64748B;
      --primary: #38BDF8;
      --accent: #818CF8;
      --success: #34D399;
      --warning: #FBBF24;
      --danger: #F87171;
      --danger-bg: rgba(239, 68, 68, 0.14);
      --danger-border: rgba(248, 113, 113, 0.35);
      --shadow: 0 30px 80px rgba(0, 0, 0, 0.65);
      --input-bg: rgba(8, 14, 30, 0.85);
    }
    :root[data-theme="light"] {
      --bg: #EFF4FA;
      --mesh-1: rgba(2, 132, 199, 0.10);
      --mesh-2: rgba(79, 70, 229, 0.09);
      --mesh-3: rgba(5, 150, 105, 0.07);
      --shell-bg: rgba(255, 255, 255, 0.96);
      --left-bg: linear-gradient(155deg, #0F172A, #1E293B);
      --right-bg: #FFFFFF;
      --surface: #F8FAFC;
      --border: rgba(15, 23, 42, 0.11);
      --border-strong: rgba(2, 132, 199, 0.30);
      --text: #0F172A;
      --text-muted: #475569;
      --text-dim: #94A3B8;
      --primary: #0284C7;
      --accent: #4F46E5;
      --success: #059669;
      --warning: #D97706;
      --danger: #DC2626;
      --danger-bg: rgba(220, 38, 38, 0.08);
      --danger-border: rgba(220, 38, 38, 0.25);
      --shadow: 0 24px 70px rgba(15, 23, 42, 0.12);
      --input-bg: #F8FAFC;
    }
    * { box-sizing: border-box; margin: 0; padding: 0; }
    body {
      font-family: 'Plus Jakarta Sans', -apple-system, BlinkMacSystemFont, sans-serif;
      background-color: var(--bg);
      background-image:
        radial-gradient(circle at 12% 18%, var(--mesh-1), transparent 42%),
        radial-gradient(circle at 88% 15%, var(--mesh-2), transparent 40%),
        radial-gradient(circle at 60% 90%, var(--mesh-3), transparent 45%);
      color: var(--text);
      min-height: 100vh;
      display: flex;
      align-items: center;
      justify-content: center;
      padding: 20px;
      position: relative;
      overflow-x: hidden;
      transition: background 0.3s ease, color 0.3s ease;
    }
    .ambient-orb {
      position: fixed;
      border-radius: 50%;
      filter: blur(75px);
      opacity: 0.45;
      pointer-events: none;
      animation: floatOrb 14s ease-in-out infinite alternate;
      z-index: 0;
    }
    .orb-a { width: 320px; height: 320px; top: -80px; left: -60px; background: rgba(56, 189, 248, 0.25); }
    .orb-b { width: 300px; height: 300px; bottom: -90px; right: -50px; background: rgba(129, 140, 248, 0.24); animation-delay: -6s; }
    @keyframes floatOrb {
      from { transform: translate(0, 0) scale(1); }
      to { transform: translate(28px, 24px) scale(1.08); }
    }
    .theme-btn {
      position: fixed;
      top: 18px;
      right: 18px;
      z-index: 20;
      background: var(--shell-bg);
      backdrop-filter: blur(12px);
      border: 1px solid var(--border);
      color: var(--text);
      padding: 8px 15px;
      border-radius: 999px;
      font-family: inherit;
      font-size: 12.5px;
      font-weight: 700;
      cursor: pointer;
      display: flex;
      align-items: center;
      gap: 7px;
      transition: transform 0.2s ease, border-color 0.2s ease;
      box-shadow: 0 6px 20px rgba(0, 0, 0, 0.15);
    }
    .theme-btn:hover { transform: translateY(-2px); border-color: var(--primary); }
    .auth-shell {
      position: relative;
      z-index: 5;
      width: 100%;
      max-width: 920px;
      display: grid;
      grid-template-columns: 1.05fr 1fr;
      background: var(--shell-bg);
      backdrop-filter: blur(22px);
      border: 1px solid var(--border);
      border-radius: 26px;
      overflow: hidden;
      box-shadow: var(--shadow);
      animation: shellEnter 0.5s cubic-bezier(0.16, 1, 0.3, 1);
    }
    @keyframes shellEnter {
      from { opacity: 0; transform: translateY(20px) scale(0.98); }
      to { opacity: 1; transform: translateY(0) scale(1); }
    }
    @keyframes shake {
      0%, 100% { transform: translateX(0); }
      20% { transform: translateX(-7px); }
      40% { transform: translateX(7px); }
      60% { transform: translateX(-5px); }
      80% { transform: translateX(5px); }
    }
    .shake { animation: shake 0.38s ease; }

    /* Left Showcase Column (stays rich dark navy on both themes for high contrast) */
    .brand-panel {
      background: var(--left-bg);
      color: #F8FAFC;
      padding: 42px 36px;
      display: flex;
      flex-direction: column;
      justify-content: space-between;
      border-right: 1px solid rgba(148, 163, 184, 0.14);
      position: relative;
    }
    .brand-panel::after {
      content: '';
      position: absolute;
      inset: 0;
      background: radial-gradient(circle at 20% 10%, rgba(56, 189, 248, 0.14), transparent 55%);
      pointer-events: none;
    }
    .brand-top { position: relative; z-index: 1; }
    .logo-row {
      display: flex;
      align-items: center;
      gap: 12px;
      margin-bottom: 24px;
    }
    .shield-badge {
      width: 48px; height: 48px;
      border-radius: 14px;
      background: linear-gradient(135deg, rgba(56, 189, 248, 0.25), rgba(129, 140, 248, 0.28));
      border: 1px solid rgba(56, 189, 248, 0.45);
      display: flex;
      align-items: center;
      justify-content: center;
      font-size: 24px;
      box-shadow: 0 8px 24px rgba(56, 189, 248, 0.18);
    }
    .brand-name {
      font-size: 20px;
      font-weight: 800;
      letter-spacing: -0.02em;
    }
    .brand-tag {
      font-size: 11px;
      font-weight: 700;
      color: #38BDF8;
      letter-spacing: 0.06em;
      text-transform: uppercase;
      margin-top: 2px;
    }
    .hero-title {
      font-size: 26px;
      font-weight: 800;
      line-height: 1.25;
      letter-spacing: -0.02em;
      margin-bottom: 12px;
    }
    .hero-desc {
      font-size: 13.5px;
      color: #94A3B8;
      line-height: 1.6;
      margin-bottom: 26px;
    }
    .feature-list {
      display: flex;
      flex-direction: column;
      gap: 12px;
    }
    .feature-item {
      display: flex;
      align-items: flex-start;
      gap: 12px;
      padding: 12px 14px;
      border-radius: 14px;
      background: rgba(255, 255, 255, 0.04);
      border: 1px solid rgba(148, 163, 184, 0.12);
    }
    .feature-icon {
      font-size: 18px;
      line-height: 1.3;
    }
    .feature-title {
      font-size: 13px;
      font-weight: 700;
      color: #F1F5F9;
    }
    .feature-sub {
      font-size: 11.5px;
      color: #94A3B8;
      margin-top: 2px;
      line-height: 1.4;
    }
    .brand-bottom {
      position: relative;
      z-index: 1;
      margin-top: 28px;
      padding-top: 16px;
      border-top: 1px solid rgba(148, 163, 184, 0.14);
      display: flex;
      justify-content: space-between;
      align-items: center;
      flex-wrap: wrap;
      gap: 8px;
      font-size: 11.5px;
      color: #94A3B8;
    }
    .live-badge {
      display: inline-flex;
      align-items: center;
      gap: 6px;
      padding: 4px 10px;
      border-radius: 999px;
      background: rgba(16, 185, 129, 0.14);
      border: 1px solid rgba(52, 211, 153, 0.32);
      color: #34D399;
      font-weight: 700;
      font-size: 11px;
    }
    .live-dot {
      width: 7px; height: 7px;
      border-radius: 50%;
      background: #34D399;
      box-shadow: 0 0 8px #34D399;
    }

    /* Right Form Column */
    .form-panel {
      background: var(--right-bg);
      padding: 42px 36px;
      display: flex;
      flex-direction: column;
      justify-content: center;
    }
    .form-header { margin-bottom: 24px; }
    .form-eyebrow {
      display: inline-block;
      font-size: 11px;
      font-weight: 800;
      text-transform: uppercase;
      letter-spacing: 0.08em;
      color: var(--primary);
      margin-bottom: 8px;
    }
    .form-header h1 {
      font-size: 24px;
      font-weight: 800;
      letter-spacing: -0.02em;
      margin-bottom: 6px;
    }
    .form-header p {
      font-size: 13px;
      color: var(--text-muted);
    }
    .form-group { margin-bottom: 18px; }
    label {
      display: flex;
      justify-content: space-between;
      align-items: center;
      font-size: 11.5px;
      font-weight: 800;
      text-transform: uppercase;
      letter-spacing: 0.06em;
      color: var(--text-muted);
      margin-bottom: 7px;
    }
    .caps-hint {
      display: none;
      font-size: 10.5px;
      font-weight: 700;
      color: var(--warning);
      text-transform: none;
      letter-spacing: 0;
    }
    .input-wrap { position: relative; }
    .input-icon {
      position: absolute;
      left: 14px;
      top: 50%;
      transform: translateY(-50%);
      font-size: 15px;
      opacity: 0.75;
      pointer-events: none;
    }
    input[type="text"], input[type="password"] {
      width: 100%;
      padding: 13px 14px 13px 42px;
      border-radius: 12px;
      border: 1px solid var(--border);
      background: var(--input-bg);
      color: var(--text);
      font-family: inherit;
      font-size: 14px;
      font-weight: 600;
      transition: border-color 0.2s ease, box-shadow 0.2s ease, background 0.2s ease;
    }
    #password { padding-right: 46px; }
    input:focus {
      outline: none;
      border-color: var(--primary);
      box-shadow: 0 0 0 3px rgba(56, 189, 248, 0.18);
    }
    .eye-btn {
      position: absolute;
      right: 10px;
      top: 50%;
      transform: translateY(-50%);
      background: none;
      border: none;
      color: var(--text-muted);
      cursor: pointer;
      font-size: 16px;
      padding: 6px;
      border-radius: 8px;
    }
    .eye-btn:hover { color: var(--text); background: var(--surface); }
    .remember-row {
      display: flex;
      align-items: center;
      justify-content: space-between;
      margin-bottom: 22px;
      font-size: 13px;
      color: var(--text-muted);
    }
    .remember-label {
      display: flex;
      align-items: center;
      gap: 8px;
      cursor: pointer;
      font-weight: 600;
      text-transform: none;
      letter-spacing: 0;
      margin-bottom: 0;
      color: var(--text-muted);
    }
    .remember-label input { width: 16px; height: 16px; accent-color: var(--primary); cursor: pointer; }
    .submit-btn {
      width: 100%;
      padding: 14px 18px;
      border: none;
      border-radius: 12px;
      background: linear-gradient(135deg, #0284C7, #4F46E5);
      color: white;
      font-family: inherit;
      font-size: 14.5px;
      font-weight: 800;
      cursor: pointer;
      transition: transform 0.2s ease, box-shadow 0.2s ease, opacity 0.2s ease;
      box-shadow: 0 10px 24px rgba(2, 132, 199, 0.30);
    }
    .submit-btn:hover { transform: translateY(-1px); box-shadow: 0 14px 28px rgba(2, 132, 199, 0.42); }
    .submit-btn:disabled { opacity: 0.72; cursor: not-allowed; transform: none; }
    .error-box {
      display: none;
      background: var(--danger-bg);
      border: 1px solid var(--danger-border);
      color: var(--danger);
      padding: 11px 14px;
      border-radius: 11px;
      font-size: 13px;
      font-weight: 600;
      margin-bottom: 18px;
      line-height: 1.4;
    }
    .role-strip {
      margin-top: 22px;
      padding: 12px 14px;
      border-radius: 12px;
      background: var(--surface);
      border: 1px solid var(--border);
      font-size: 11.5px;
      color: var(--text-muted);
      line-height: 1.5;
    }
    .role-strip strong { color: var(--text); }
    @media (max-width: 780px) {
      .auth-shell { grid-template-columns: 1fr; max-width: 460px; }
      .brand-panel { display: none; }
      .form-panel { padding: 34px 26px; }
    }
  </style>
</head>
<body>
  <div class="ambient-orb orb-a"></div>
  <div class="ambient-orb orb-b"></div>

  <button class="theme-btn" type="button" onclick="toggleTheme()">
    <span id="theme-icon">☀️</span> <span id="theme-label">Light Mode</span>
  </button>

  <main class="auth-shell" id="auth-shell">
    <section class="brand-panel">
      <div class="brand-top">
        <div class="logo-row">
          <div class="shield-badge">🛡️</div>
          <div>
            <div class="brand-name">GGL-Recon</div>
            <div class="brand-tag">__LOGIN_BRAND_TAG__</div>
          </div>
        </div>
        <h2 class="hero-title">Rate Difference &amp; Supplier Ledger Audit</h2>
        <p class="hero-desc">
          Unified FY 2026–27 billing reconciliation, Credit Note matching, Cash Discount tracking, and audit-ready financial exports.
        </p>

        <div class="feature-list">
          <div class="feature-item">
            <div class="feature-icon">🔐</div>
            <div>
              <div class="feature-title">Role-Based Access Control (RBAC)</div>
              <div class="feature-sub">Strict Admin, Editor &amp; Read-Only Viewer isolation verified on server &amp; UI.</div>
            </div>
          </div>
          <div class="feature-item">
            <div class="feature-icon">📊</div>
            <div>
              <div class="feature-title">9-Point Double-Checked Integrity</div>
              <div class="feature-sub">Exact invoice-to-CN binding across RD, ARD, F&amp;E, and PMS surcharges.</div>
            </div>
          </div>
          <div class="feature-item">
            <div class="feature-icon">📥</div>
            <div>
              <div class="feature-title">Dynamic Excel &amp; 1-Page Claim PDF</div>
              <div class="feature-sub">Every discussed-rate update recalculates ledger &amp; exports instantaneously.</div>
            </div>
          </div>
        </div>
      </div>

      <div class="brand-bottom">
        <span>__LOGIN_PORTAL_SUB__</span>
        <span class="live-badge"><span class="live-dot"></span> PROTECTED SESSION</span>
      </div>
    </section>

    <section class="form-panel">
      <div class="form-header">
        <span class="form-eyebrow">Authorized Access Only</span>
        <h1>__LOGIN_HEADING__</h1>
        <p>__LOGIN_SUBTITLE__</p>
      </div>

      <div id="error-box" class="error-box" role="alert"></div>

      <form id="login-form" onsubmit="return handleLogin(event);" novalidate>
        __LOGIN_FIRM_INPUT__
        <div class="form-group">
          <label for="username"><span>Login ID</span></label>
          <div class="input-wrap">
            <span class="input-icon">👤</span>
            <input type="text" id="username" name="username" placeholder="Enter your Login ID (e.g. admin)" autocomplete="username" required autofocus>
          </div>
        </div>

        <div class="form-group">
          <label for="password">
            <span>Password</span>
            <span id="caps-hint" class="caps-hint">⇪ Caps Lock is ON</span>
          </label>
          <div class="input-wrap">
            <span class="input-icon">🔒</span>
            <input type="password" id="password" name="password" placeholder="Enter your password" autocomplete="current-password" required onkeyup="checkCaps(event)" onkeydown="checkCaps(event)">
            <button type="button" class="eye-btn" id="eye-btn" onclick="togglePwd()" title="Show / Hide Password" aria-label="Show or hide password">👁️</button>
          </div>
        </div>

        <div class="remember-row">
          <label class="remember-label">
            <input type="checkbox" id="remember"> Keep me signed in (7 days)
          </label>
          <a href="#" onclick="toggleForgotBox(event)" style="color:var(--accent); font-size:12px; font-weight:700; text-decoration:none;">Forgot Password?</a>
        </div>

        <button type="submit" id="submit-btn" class="submit-btn">🔐 Sign In to Dashboard</button>
      </form>

      <div id="forgot-panel" style="display:none; margin-top:14px; padding:14px; border-radius:12px; border:1px solid var(--border); background:var(--surface);">
        <div style="font-size:12.5px; font-weight:800; margin-bottom:6px;">🔑 Reset Password via Registered Email</div>
        <div style="font-size:11.5px; color:var(--text-muted); margin-bottom:10px;">Enter your Login ID &amp; registered email to receive a one-time reset link (or ask your firm Admin to generate one).</div>
        <div id="forgot-msg" style="display:none; font-size:12px; padding:8px 10px; border-radius:8px; margin-bottom:8px;"></div>
        <input type="text" id="forgot-username" placeholder="Login ID (e.g. accounts1)" style="width:100%; margin-bottom:8px; padding:9px 11px; border-radius:8px; border:1px solid var(--border); background:var(--input-bg, rgba(15,23,42,0.7)); color:var(--text); font-size:12.5px;">
        <input type="email" id="forgot-email" placeholder="Registered Email Address" style="width:100%; margin-bottom:10px; padding:9px 11px; border-radius:8px; border:1px solid var(--border); background:var(--input-bg, rgba(15,23,42,0.7)); color:var(--text); font-size:12.5px;">
        <div style="display:flex; gap:8px;">
          <button type="button" onclick="submitForgotPassword()" class="submit-btn" style="padding:9px 12px; font-size:12.5px; flex:1;">📧 Send Reset Link</button>
          <button type="button" onclick="toggleForgotBox(event)" style="padding:9px 12px; border-radius:10px; border:1px solid var(--border); background:transparent; color:var(--text-muted); font-weight:700; cursor:pointer; font-size:12px;">Close</button>
        </div>
      </div>

      <div class="role-strip">
        <strong>Access Tiers:</strong> <strong>Admin</strong> (Full Control &amp; Users) · <strong>Editor</strong> (Edit Rates &amp; Upload PDFs) · <strong>Viewer</strong> (Read-Only Reports)
      </div>
    </section>
  </main>

  <script>
    function applyTheme(t) {
      document.documentElement.setAttribute('data-theme', t);
      const icon = document.getElementById('theme-icon');
      const label = document.getElementById('theme-label');
      if (icon) icon.textContent = t === 'dark' ? '☀️' : '🌙';
      if (label) label.textContent = t === 'dark' ? 'Light Mode' : 'Dark Navy';
    }
    let curTheme = 'dark';
    try { curTheme = localStorage.getItem('ggl_theme') || 'dark'; } catch(e) {}
    applyTheme(curTheme);

    function toggleTheme() {
      curTheme = curTheme === 'dark' ? 'light' : 'dark';
      try { localStorage.setItem('ggl_theme', curTheme); } catch(e) {}
      applyTheme(curTheme);
    }

    function togglePwd() {
      const inp = document.getElementById('password');
      const eye = document.getElementById('eye-btn');
      const show = inp.type === 'password';
      inp.type = show ? 'text' : 'password';
      if (eye) eye.textContent = show ? '🙈' : '👁️';
    }

    function checkCaps(e) {
      const hint = document.getElementById('caps-hint');
      if (!hint || !e || typeof e.getModifierState !== 'function') return;
      hint.style.display = e.getModifierState('CapsLock') ? 'inline' : 'none';
    }

    function toggleForgotBox(e) {
      if (e) e.preventDefault();
      const box = document.getElementById('forgot-panel');
      if (!box) return;
      box.style.display = box.style.display === 'none' ? 'block' : 'none';
    }

    async function submitForgotPassword() {
      const uname = (document.getElementById('forgot-username').value || '').trim();
      const email = (document.getElementById('forgot-email').value || '').trim();
      const firmEl = document.getElementById('firm_id');
      const firm_id = firmEl ? firmEl.value.trim() : '';
      const msgBox = document.getElementById('forgot-msg');
      msgBox.style.display = 'none';
      if (!uname || !email) {
        msgBox.textContent = '⚠️ Please enter both Login ID and Registered Email.';
        msgBox.style.background = 'rgba(239,68,68,0.15)';
        msgBox.style.color = '#FCA5A5';
        msgBox.style.display = 'block';
        return;
      }
      try {
        const res = await fetch('/api/forgot-password', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ username: uname, email, firm_id })
        });
        const data = await res.json();
        msgBox.textContent = (data.success ? '✅ ' : '⚠️ ') + (data.message || data.error || 'Request submitted.');
        msgBox.style.background = data.success ? 'rgba(16,185,129,0.15)' : 'rgba(239,68,68,0.15)';
        msgBox.style.color = data.success ? '#6EE7B7' : '#FCA5A5';
        msgBox.style.display = 'block';
      } catch (err) {
        msgBox.textContent = '⚠️ Network error while requesting reset.';
        msgBox.style.background = 'rgba(239,68,68,0.15)';
        msgBox.style.color = '#FCA5A5';
        msgBox.style.display = 'block';
      }
    }

    let isLoggingIn = false;
    async function handleLogin(e) {
      if (e && typeof e.preventDefault === 'function') e.preventDefault();
      if (isLoggingIn) return false;
      const errBox = document.getElementById('error-box');
      const btn = document.getElementById('submit-btn');
      const shell = document.getElementById('auth-shell');
      const usernameEl = document.getElementById('username');
      const passwordEl = document.getElementById('password');
      const username = (usernameEl ? usernameEl.value : '').trim();
      const password = passwordEl ? passwordEl.value : '';
      const remember = Boolean(document.getElementById('remember') && document.getElementById('remember').checked);
      const firmEl = document.getElementById('firm_id');
      const firm_id = firmEl ? firmEl.value.trim() : '';

      errBox.style.display = 'none';
      if (shell) shell.classList.remove('shake');
      if (!username || !password) {
        errBox.textContent = '⚠️ Please enter both Login ID and Password.';
        errBox.style.display = 'block';
        if (shell) { void shell.offsetWidth; shell.classList.add('shake'); }
        if (!username && usernameEl) usernameEl.focus();
        else if (passwordEl) passwordEl.focus();
        return false;
      }

      isLoggingIn = true;
      btn.disabled = true;
      btn.textContent = '⏳ Verifying Credentials...';

      try {
        const res = await fetch('/api/login', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ username, password, remember, firm_id })
        });
        const data = await res.json();
        if (data.success) {
          btn.textContent = '✅ Verified! Opening Dashboard...';
          window.location.href = '/';
          return false;
        } else {
          errBox.textContent = '⚠️ ' + (data.error || 'Authentication failed.');
          errBox.style.display = 'block';
          if (shell) { void shell.offsetWidth; shell.classList.add('shake'); }
          btn.disabled = false;
          btn.textContent = '🔐 Sign In to Dashboard';
        }
      } catch (err) {
        errBox.textContent = '⚠️ Network error while signing in. Please try again.';
        errBox.style.display = 'block';
        btn.disabled = false;
        btn.textContent = '🔐 Sign In to Dashboard';
      } finally {
        isLoggingIn = false;
      }
      return false;
    }

    ['username', 'password', 'remember', 'firm_id'].forEach(id => {
      const el = document.getElementById(id);
      if (el) {
        el.addEventListener('keydown', (ev) => {
          if ((ev.key === 'Enter' || ev.keyCode === 13) && !ev.isComposing) {
            ev.preventDefault();
            handleLogin(ev);
          }
        });
      }
    });
    ['forgot-username', 'forgot-email'].forEach(id => {
      const el = document.getElementById(id);
      if (el) {
        el.addEventListener('keydown', (ev) => {
          if ((ev.key === 'Enter' || ev.keyCode === 13) && !ev.isComposing) {
            ev.preventDefault();
            submitForgotPassword();
          }
        });
      }
    });
  </script>
</body>
</html>
"""

HTML_CONTENT = """<!DOCTYPE html>
<html lang="en" data-theme="dark">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title>GGL-Recon | Gujarat Guardian Rate Difference & Ledger Audit</title>
  <link rel="preconnect" href="https://fonts.googleapis.com">
  <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
  <link href="https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;500;600;700;800&family=JetBrains+Mono:wght@500;600;700;800&display=swap" rel="stylesheet">
  <style>
    /* ============================================================
       DESIGN SYSTEM & COLOR TOKENS (DARK & LIGHT MODES)
       ============================================================ */
    :root[data-theme="dark"] {
      --bg: #080D1A;
      --ambient-1: rgba(56, 189, 248, 0.08);
      --ambient-2: rgba(99, 102, 241, 0.08);
      --ambient-3: rgba(16, 185, 129, 0.05);
      --card-bg: rgba(16, 25, 48, 0.72);
      --card-solid: #101930;
      --card-hover: rgba(23, 37, 71, 0.88);
      --surface: rgba(25, 40, 78, 0.65);
      --surface-subtle: rgba(18, 28, 56, 0.65);
      --border: rgba(56, 189, 248, 0.16);
      --border-subtle: rgba(255, 255, 255, 0.08);
      --border-glow: rgba(56, 189, 248, 0.38);
      --text: #F8FAFC;
      --text-muted: #94A3B8;
      --text-dim: #64748B;
      --primary: #38BDF8;
      --primary-hover: #0EA5E9;
      --primary-glow: rgba(56, 189, 248, 0.35);
      --primary-glow-subtle: rgba(56, 189, 248, 0.08);
      --accent: #60A5FA;
      --accent-purple: #A78BFA;
      --success: #10B981;
      --success-bg: rgba(16, 185, 129, 0.14);
      --success-border: rgba(16, 185, 129, 0.4);
      --success-glow: rgba(16, 185, 129, 0.28);
      --danger: #F43F5E;
      --danger-bg: rgba(244, 63, 94, 0.14);
      --danger-border: rgba(244, 63, 94, 0.4);
      --danger-glow: rgba(244, 63, 94, 0.28);
      --warning: #F59E0B;
      --warning-bg: rgba(245, 158, 11, 0.14);
      --warning-border: rgba(245, 158, 11, 0.4);
      --table-stripe: rgba(255, 255, 255, 0.015);
      --table-header: rgba(19, 32, 66, 0.9);
      --table-header-glass: rgba(14, 23, 48, 0.94);
      --shadow-card: 0 8px 32px rgba(0, 0, 0, 0.4);
      --shadow-hover: 0 16px 44px rgba(0, 0, 0, 0.55);
      --glass-sheen: inset 0 1px 0 rgba(255, 255, 255, 0.08);
    }
    :root[data-theme="light"] {
      --bg: #F4F7FB;
      --ambient-1: rgba(2, 132, 199, 0.05);
      --ambient-2: rgba(99, 102, 241, 0.04);
      --ambient-3: rgba(16, 185, 129, 0.03);
      --card-bg: rgba(255, 255, 255, 0.88);
      --card-solid: #FFFFFF;
      --card-hover: rgba(248, 250, 252, 0.98);
      --surface: #EDF2F7;
      --surface-subtle: #F8FAFC;
      --border: #DDE3EC;
      --border-subtle: rgba(226, 232, 240, 0.85);
      --border-glow: rgba(2, 132, 199, 0.35);
      --text: #0F172A;
      --text-muted: #526075;
      --text-dim: #8B98A9;
      --primary: #0284C7;
      --primary-hover: #0369A1;
      --primary-glow: rgba(2, 132, 199, 0.25);
      --primary-glow-subtle: rgba(2, 132, 199, 0.06);
      --accent: #2563EB;
      --accent-purple: #9333EA;
      --success: #059669;
      --success-bg: #ECFDF5;
      --success-border: #A7F3D0;
      --success-glow: rgba(5, 150, 105, 0.2);
      --danger: #E11D48;
      --danger-bg: #FFF1F2;
      --danger-border: #FECDD3;
      --danger-glow: rgba(225, 29, 72, 0.2);
      --warning: #D97706;
      --warning-bg: #FFFBEB;
      --warning-border: #FDE68A;
      --table-stripe: #FAFCFE;
      --table-header: #EBF2F9;
      --table-header-glass: rgba(235, 242, 249, 0.95);
      --shadow-card: 0 4px 20px -2px rgba(15, 23, 42, 0.06), 0 2px 6px -1px rgba(15, 23, 42, 0.02);
      --shadow-hover: 0 14px 32px -4px rgba(15, 23, 42, 0.12);
      --glass-sheen: inset 0 1px 0 rgba(255, 255, 255, 0.85);
    }
    
    * { 
      box-sizing: border-box; 
      margin: 0; 
      padding: 0; 
      font-family: 'Plus Jakarta Sans', sans-serif; 
    }
    
    body { 
      background-color: var(--bg); 
      background-image: 
        radial-gradient(ellipse 80% 45% at 15% 0%, var(--ambient-1) 0%, transparent 70%),
        radial-gradient(ellipse 70% 45% at 85% 0%, var(--ambient-2) 0%, transparent 70%);
      background-repeat: no-repeat;
      color: var(--text); 
      padding: 24px; 
      min-height: 100vh; 
      overflow-y: scroll; 
      -webkit-font-smoothing: antialiased;
    }
    
    .container { 
      max-width: 1560px; 
      margin: 0 auto; 
    }

    /* ============================================================
       KEYFRAME ANIMATIONS (GPU-Composited & Lightweight)
       ============================================================ */
    @keyframes pulseDot {
      0%, 100% { transform: scale(1); opacity: 1; }
      50% { transform: scale(1.25); opacity: 0.65; }
    }
    @keyframes tabFadeIn {
      0% { opacity: 0; transform: translateY(4px); }
      100% { opacity: 1; transform: translateY(0); }
    }
    @keyframes modalIn {
      0% { opacity: 0; transform: scale(0.98) translateY(8px); }
      100% { opacity: 1; transform: scale(1) translateY(0); }
    }

    /* ============================================================
       TOP HEADER & BRANDING
       ============================================================ */
    header { 
      display: flex; 
      justify-content: space-between; 
      align-items: center; 
      margin-bottom: 24px; 
      padding-bottom: 20px; 
      border-bottom: 1px solid var(--border); 
      flex-wrap: wrap;
      gap: 16px;
    }
    .brand {
      display: flex;
      flex-direction: column;
      gap: 6px;
    }
    .brand-title-wrap {
      display: flex;
      align-items: center;
      gap: 14px;
      flex-wrap: wrap;
    }
    .brand h1 { 
      font-size: 25px; 
      font-weight: 800; 
      color: var(--text); 
      display: flex; 
      align-items: center; 
      gap: 10px; 
      letter-spacing: -0.6px; 
    }
    .brand h1 span.logo-shield { 
      background: linear-gradient(135deg, #38BDF8 0%, #2563EB 50%, #818CF8 100%); 
      -webkit-background-clip: text; 
      -webkit-text-fill-color: transparent; 
      filter: drop-shadow(0 2px 8px var(--primary-glow));
    }
    .brand p { 
      font-size: 13px; 
      color: var(--text-muted); 
      font-weight: 500; 
      display: flex;
      align-items: center;
      gap: 8px;
    }
    .brand-pill {
      background: var(--surface);
      border: 1px solid var(--border-subtle);
      padding: 2px 8px;
      border-radius: 6px;
      font-size: 11.5px;
      font-weight: 600;
      color: var(--text-muted);
    }
    .live-pill {
      display: inline-flex;
      align-items: center;
      gap: 6px;
      background: var(--success-bg);
      border: 1px solid var(--success-border);
      color: var(--success);
      padding: 3px 10px;
      border-radius: 9999px;
      font-size: 11px;
      font-weight: 800;
      letter-spacing: 0.6px;
      box-shadow: 0 0 14px var(--success-glow);
    }
    .live-dot {
      width: 7px;
      height: 7px;
      border-radius: 50%;
      background: var(--success);
      animation: pulseDot 2s infinite ease-in-out;
    }
    
    .header-actions { 
      display: flex; 
      gap: 12px; 
      align-items: center; 
      flex-wrap: wrap;
    }
    .btn { 
      position: relative;
      padding: 10px 18px; 
      border-radius: 11px; 
      font-size: 13px; 
      font-weight: 700; 
      cursor: pointer; 
      display: inline-flex; 
      align-items: center; 
      gap: 8px; 
      border: none; 
      text-decoration: none; 
      transition: transform 0.15s ease, opacity 0.15s ease, background-color 0.15s ease; 
    }
    .btn:hover { 
      transform: translateY(-1px); 
    }
    .btn:active { 
      transform: translateY(1px); 
    }
    .btn-download { 
      background: linear-gradient(135deg, #10B981 0%, #059669 100%); 
      color: #FFFFFF; 
      box-shadow: 0 4px 16px rgba(16, 185, 129, 0.35); 
    }
    .btn-download:hover { 
      box-shadow: 0 8px 24px rgba(16, 185, 129, 0.5); 
    }
    .btn-primary { 
      background: linear-gradient(135deg, #0284C7 0%, #2563EB 100%); 
      color: #FFFFFF; 
      box-shadow: 0 4px 16px rgba(37, 99, 235, 0.35); 
    }
    .btn-primary:hover { 
      box-shadow: 0 8px 24px rgba(37, 99, 235, 0.5); 
    }
    .btn-primary-sm { 
      background: var(--primary); 
      color: #090E1D; 
      padding: 6px 12px; 
      border-radius: 8px; 
      font-size: 11.5px; 
      font-weight: 800; 
      cursor: pointer; 
      border: none; 
      display: inline-flex; 
      align-items: center; 
      gap: 5px; 
      box-shadow: 0 2px 8px var(--primary-glow); 
      transition: background-color 0.15s ease, transform 0.15s ease;
    }
    .btn-primary-sm:hover { 
      background: var(--primary-hover); 
      color: #FFFFFF; 
      transform: translateY(-1px);
      box-shadow: 0 4px 12px var(--primary-glow);
    }
    .theme-toggle { 
      background: var(--surface); 
      color: var(--text); 
      padding: 10px 15px; 
      border-radius: 11px; 
      border: 1px solid var(--border-subtle); 
      cursor: pointer; 
      font-size: 13px; 
      font-weight: 600; 
      display: flex; 
      align-items: center; 
      gap: 8px; 
      transition: background-color 0.15s ease, border-color 0.15s ease, transform 0.15s ease;
    }
    .theme-toggle:hover {
      background: var(--card-hover);
      border-color: var(--primary);
      transform: translateY(-1px);
    }
    .theme-toggle span#theme-icon {
      display: inline-block;
      transition: transform 0.2s ease;
    }
    .theme-toggle:hover span#theme-icon {
      transform: rotate(25deg) scale(1.1);
    }
    
    /* ============================================================
       CROSS-AUDIT VERIFICATION BANNER
       ============================================================ */
    .audit-banner { 
      background: var(--card-solid); 
      border: 1px solid var(--border); 
      border-left: 5px solid var(--success); 
      border-radius: 16px; 
      padding: 18px 24px; 
      margin-bottom: 24px; 
      display: flex; 
      justify-content: space-between; 
      align-items: center; 
      box-shadow: var(--shadow-card); 
      flex-wrap: wrap;
      gap: 16px;
    }
    .audit-banner-left {
      display: flex;
      align-items: center;
      gap: 14px;
    }
    .audit-shield-icon {
      width: 44px;
      height: 44px;
      border-radius: 12px;
      background: var(--success-bg);
      border: 1px solid var(--success-border);
      display: flex;
      align-items: center;
      justify-content: center;
      flex-shrink: 0;
      box-shadow: 0 4px 12px var(--success-glow);
    }
    .audit-title { 
      font-size: 14.5px; 
      font-weight: 800; 
      color: var(--text); 
      letter-spacing: -0.2px;
    }
    .audit-desc { 
      font-size: 12.5px; 
      color: var(--text-muted); 
      margin-top: 4px; 
      line-height: 1.4;
    }
    .audit-stats { 
      display: flex; 
      gap: 20px; 
      align-items: center;
    }
    .audit-stat-item { 
      text-align: right; 
    }
    .audit-stat-divider {
      width: 1px;
      height: 34px;
      background: var(--border);
    }
    .audit-stat-label { 
      font-size: 11px; 
      text-transform: uppercase; 
      color: var(--text-muted); 
      font-weight: 700; 
      letter-spacing: 0.5px;
    }
    .audit-stat-val { 
      font-size: 19px; 
      font-weight: 800; 
      color: var(--success); 
      font-family: 'JetBrains Mono', monospace; 
      margin-top: 2px;
    }

    /* ============================================================
       TOP KPI CARDS GRID
       ============================================================ */
    .kpi-grid { 
      display: grid; 
      grid-template-columns: repeat(auto-fit, minmax(235px, 1fr)); 
      gap: 16px; 
      margin-bottom: 24px; 
    }
    .kpi-card { 
      background: var(--card-solid); 
      padding: 20px 22px; 
      border-radius: 16px; 
      border: 1px solid var(--border-subtle); 
      box-shadow: var(--shadow-card); 
      position: relative; 
      overflow: hidden;
      transition: transform 0.16s ease, border-color 0.16s ease;
    }
    .kpi-card:hover {
      transform: translateY(-2px);
      box-shadow: var(--shadow-hover);
      border-color: var(--border-glow);
    }
    .kpi-card::before {
      content: '';
      position: absolute;
      top: 0; left: 0; right: 0;
      height: 2.5px;
      background: linear-gradient(90deg, transparent, var(--border-glow), transparent);
      opacity: 0.6;
      transition: opacity 0.25s;
    }
    .kpi-card:hover::before {
      opacity: 1;
    }
    .kpi-tag {
      font-size: 9.5px;
      font-weight: 800;
      letter-spacing: 0.8px;
      color: var(--text-dim);
      text-transform: uppercase;
      margin-bottom: 6px;
    }
    .kpi-title { 
      font-size: 11.5px; 
      font-weight: 700; 
      color: var(--text-muted); 
      text-transform: uppercase; 
      letter-spacing: 0.6px; 
    }
    .kpi-value { 
      font-size: 24px; 
      font-weight: 800; 
      color: var(--text); 
      margin-top: 8px; 
      font-family: 'JetBrains Mono', monospace; 
      letter-spacing: -0.5px;
    }
    .kpi-subtext { 
      font-size: 11.5px; 
      color: var(--text-muted); 
      margin-top: 5px; 
      font-weight: 500; 
    }
    .kpi-card.highlight { 
      border-color: var(--success-border); 
      background: linear-gradient(180deg, var(--card-bg) 0%, var(--success-bg) 100%); 
      box-shadow: 0 8px 30px var(--success-glow);
    }
    .kpi-card.highlight::before {
      background: linear-gradient(90deg, transparent, var(--success), transparent);
    }
    .kpi-card.highlight .kpi-value { 
      color: var(--success); 
    }
    .kpi-card.settled .kpi-value { 
      color: var(--success); 
    }
    .kpi-card.danger { 
      border-color: var(--danger-border); 
      background: linear-gradient(180deg, var(--card-bg) 0%, var(--danger-bg) 100%); 
      box-shadow: 0 8px 30px var(--danger-glow);
    }
    .kpi-card.danger::before {
      background: linear-gradient(90deg, transparent, var(--danger), transparent);
    }
    .kpi-card.danger .kpi-value { 
      color: var(--danger); 
    }

    /* ============================================================
       3-BOX DRAG & DROP UPLOAD GRID
       ============================================================ */
    .upload-grid { 
      display: grid; 
      grid-template-columns: repeat(3, 1fr); 
      gap: 16px; 
      margin-bottom: 24px; 
    }
    @media (max-width: 900px) {
      .upload-grid { grid-template-columns: 1fr; }
    }
    .upload-card { 
      background: var(--card-solid); 
      border: 2px dashed var(--border); 
      border-radius: 16px; 
      padding: 24px 20px; 
      text-align: center; 
      cursor: pointer; 
      transition: transform 0.16s ease, border-color 0.16s ease, background-color 0.16s ease; 
      position: relative; 
      box-shadow: var(--shadow-card);
    }
    .upload-card:hover { 
      border-color: var(--primary); 
      background: var(--primary-glow-subtle); 
      transform: translateY(-2px); 
    }
    .upload-icon { 
      font-size: 30px; 
      margin-bottom: 8px; 
      display: inline-block;
      transition: transform 0.25s ease;
    }
    .upload-card:hover .upload-icon {
      transform: translateY(-4px) scale(1.1);
    }
    .upload-title { 
      font-size: 14px; 
      font-weight: 800; 
      color: var(--text); 
      letter-spacing: -0.2px;
    }
    .upload-desc { 
      font-size: 11.5px; 
      color: var(--text-muted); 
      margin-top: 5px; 
      line-height: 1.45; 
    }
    .upload-chip {
      display: inline-block;
      margin-top: 10px;
      padding: 3px 10px;
      border-radius: 6px;
      background: var(--surface);
      border: 1px solid var(--border-subtle);
      font-size: 10.5px;
      font-weight: 700;
      color: var(--primary);
    }
    .upload-input { 
      position: absolute; 
      inset: 0; 
      opacity: 0; 
      cursor: pointer; 
      width: 100%; 
      height: 100%; 
    }

    /* ============================================================
       SEGMENTED NAVIGATION TABS
       ============================================================ */
    .tabs { 
      display: flex; 
      gap: 6px; 
      margin-bottom: 20px; 
      overflow-x: auto; 
      padding: 6px; 
      background: var(--surface-subtle); 
      border: 1px solid var(--border-subtle); 
      border-radius: 14px; 
      box-shadow: inset 0 1px 3px rgba(0,0,0,0.06);
    }
    .tab-btn { 
      padding: 10px 18px; 
      border-radius: 10px; 
      font-size: 13px; 
      font-weight: 700; 
      cursor: pointer; 
      background: transparent; 
      border: 1px solid transparent; 
      color: var(--text-muted); 
      transition: background-color 0.15s ease, color 0.15s ease, border-color 0.15s ease; 
      white-space: nowrap; 
      display: inline-flex; 
      align-items: center; 
      gap: 6px; 
    }
    .tab-btn:hover { 
      color: var(--text); 
      background: var(--surface);
    }
    .tab-btn.active { 
      background: linear-gradient(135deg, var(--primary) 0%, var(--accent) 100%); 
      color: #FFFFFF; 
      border-color: rgba(255, 255, 255, 0.2); 
      box-shadow: 0 3px 10px var(--primary-glow); 
    }

    /* ============================================================
       SECTION CARDS & TABLES
       ============================================================ */
    .section-card { 
      background: var(--card-solid); 
      border-radius: 18px; 
      border: 1px solid var(--border-subtle); 
      margin-bottom: 24px; 
      box-shadow: var(--shadow-card); 
      overflow: hidden;
      contain: layout style;
      animation: tabFadeIn 0.15s ease-out;
    }
    .section-header { 
      padding: 18px 24px; 
      border-bottom: 1px solid var(--border); 
      display: flex; 
      justify-content: space-between; 
      align-items: center; 
      background: var(--surface-subtle); 
      flex-wrap: wrap;
      gap: 12px;
    }
    .section-title { 
      font-size: 15px; 
      font-weight: 800; 
      color: var(--text); 
      display: flex; 
      align-items: center; 
      gap: 8px; 
      letter-spacing: -0.3px;
    }
    .section-actions { 
      display: flex; 
      gap: 10px; 
      align-items: center; 
    }

    /* Table Container with Custom Scrollbar */
    .table-container { 
      width: 100%; 
      overflow-x: auto; 
      -webkit-overflow-scrolling: touch; 
    }
    .table-container::-webkit-scrollbar { 
      height: 8px; 
    }
    .table-container::-webkit-scrollbar-track { 
      background: var(--card-bg); 
    }
    .table-container::-webkit-scrollbar-thumb { 
      background: var(--border); 
      border-radius: 4px; 
    }
    .table-container::-webkit-scrollbar-thumb:hover { 
      background: var(--primary); 
    }

    table { 
      width: 100%; 
      min-width: 1120px; 
      border-collapse: collapse; 
      font-size: 12.5px; 
      text-align: left; 
    }
    th { 
      background: var(--table-header-glass); 
      color: var(--text-muted); 
      font-weight: 800; 
      font-size: 11px; 
      text-transform: uppercase; 
      letter-spacing: 0.6px; 
      padding: 13px 15px; 
      border-bottom: 1px solid var(--border); 
      white-space: nowrap; 
    }
    td { 
      padding: 12px 15px; 
      border-bottom: 1px solid var(--border); 
      vertical-align: middle; 
    }
    tr:nth-child(even) td { 
      background-color: var(--table-stripe); 
    }
    tr:hover td { 
      background-color: var(--card-hover); 
    }
    
    .num { 
      text-align: right; 
      font-family: 'JetBrains Mono', monospace; 
      font-variant-numeric: tabular-nums; 
    }
    .center { text-align: center; }
    .bold { font-weight: 700; }
    .mono { font-family: 'JetBrains Mono', monospace; }
    
    /* Modern Status Badges */
    .badge { 
      display: inline-flex; 
      align-items: center;
      gap: 5px;
      padding: 4px 10px; 
      border-radius: 9999px; 
      font-size: 11px; 
      font-weight: 800; 
      letter-spacing: 0.3px; 
      border: 1px solid transparent; 
      white-space: nowrap; 
    }
    .badge::before {
      content: '';
      display: inline-block;
      width: 6px;
      height: 6px;
      border-radius: 50%;
      background: currentColor;
    }
    .badge-danger { 
      background: var(--danger-bg); 
      color: var(--danger); 
      border-color: var(--danger-border); 
    }
    .badge-success { 
      background: var(--success-bg); 
      color: var(--success); 
      border-color: var(--success-border); 
    }
    .badge-warning { 
      background: var(--warning-bg); 
      color: var(--warning); 
      border-color: var(--warning-border); 
    }
    .badge-info { 
      background: var(--primary-glow-subtle); 
      color: var(--primary); 
      border-color: var(--primary); 
    }

    /* Quick Rate Editor Bar */
    .quick-bar { 
      background: var(--surface-subtle); 
      border-bottom: 1px solid var(--border); 
      padding: 12px 22px; 
      display: flex; 
      align-items: center; 
      justify-content: space-between; 
      flex-wrap: wrap; 
      gap: 12px; 
    }
    .quick-bar-title { 
      font-size: 12.5px; 
      font-weight: 700; 
      color: var(--text-muted); 
    }
    .quick-bar-buttons { 
      display: flex; 
      gap: 8px; 
      flex-wrap: wrap; 
    }
    .quick-chip { 
      background: var(--surface); 
      border: 1px solid var(--border); 
      border-radius: 8px; 
      padding: 6px 12px; 
      font-size: 11.5px; 
      font-weight: 700; 
      color: var(--text); 
      cursor: pointer; 
      display: inline-flex; 
      align-items: center; 
      gap: 5px; 
      transition: background-color 0.15s ease, transform 0.15s ease; 
    }
    .quick-chip:hover { 
      border-color: var(--primary); 
      background: var(--card-hover); 
      color: var(--primary); 
      transform: translateY(-1.5px);
      box-shadow: 0 4px 10px var(--primary-glow);
    }

    /* Expandable Item Drawer Sub-row */
    .item-drawer-row td { 
      background: var(--surface-subtle) !important; 
      padding: 14px 20px; 
    }
    .item-subtable { 
      width: 100%; 
      min-width: 800px; 
      border: 1px solid var(--border); 
      border-radius: 10px; 
      overflow: hidden; 
      font-size: 12px; 
      margin: 4px 0; 
      box-shadow: 0 2px 8px rgba(0,0,0,0.04);
    }
    .item-subtable th { 
      background: var(--surface); 
      font-size: 10.5px; 
      padding: 9px 12px; 
    }
    .item-subtable td { 
      padding: 9px 12px; 
      border-bottom: 1px solid var(--border); 
    }
    .inv-link { 
      color: var(--primary); 
      text-decoration: none; 
      font-weight: 700; 
      cursor: pointer; 
      display: inline-flex; 
      align-items: center; 
      gap: 4px; 
    }
    .inv-link:hover { 
      text-decoration: underline; 
    }

    /* Clickable PDF Link Pills with Modern Hover Glow */
    .pdf-pill {
      color: var(--primary);
      text-decoration: none;
      font-weight: 700;
      display: inline-flex;
      align-items: center;
      gap: 5px;
      background: rgba(56, 189, 248, 0.08);
      padding: 3.5px 9px;
      border-radius: 7px;
      border: 1px solid rgba(56, 189, 248, 0.25);
      transition: background-color 0.15s ease, transform 0.15s ease;
      font-family: 'JetBrains Mono', monospace;
      font-size: 11.5px;
      white-space: nowrap;
    }
    .pdf-pill:hover {
      background: var(--primary);
      color: #090E1D;
      border-color: var(--primary);
      transform: translateY(-1.5px);
      box-shadow: 0 4px 12px var(--primary-glow);
    }
    .pdf-pill-cn {
      color: #A78BFA;
      background: rgba(167, 139, 250, 0.08);
      border-color: rgba(167, 139, 250, 0.25);
    }
    .pdf-pill-cn:hover {
      background: #A78BFA;
      color: #090E1D;
      border-color: #A78BFA;
      box-shadow: 0 4px 12px rgba(167, 139, 250, 0.4);
    }
    .pdf-pill-fe {
      color: #F59E0B;
      background: rgba(245, 158, 11, 0.08);
      border-color: rgba(245, 158, 11, 0.3);
    }
    .pdf-pill-fe:hover {
      background: #F59E0B;
      color: #090E1D;
      border-color: #F59E0B;
      box-shadow: 0 4px 12px rgba(245, 158, 11, 0.4);
    }
    .pdf-pill-pms {
      color: #C084FC;
      background: rgba(192, 132, 252, 0.08);
      border-color: rgba(192, 132, 252, 0.3);
    }
    .pdf-pill-pms:hover {
      background: #C084FC;
      color: #090E1D;
      border-color: #C084FC;
      box-shadow: 0 4px 12px rgba(192, 132, 252, 0.4);
    }

    /* CD Guide Info Card */
    .info-guide-card { 
      background: var(--surface-subtle); 
      border: 1px solid var(--border); 
      border-radius: 14px; 
      padding: 20px 22px; 
      margin-bottom: 20px; 
    }
    .info-guide-header { 
      font-size: 14px; 
      font-weight: 800; 
      color: var(--text); 
      margin-bottom: 12px; 
      display: flex; 
      align-items: center; 
      gap: 8px; 
    }
    .info-guide-body { 
      font-size: 12.5px; 
      color: var(--text-muted); 
      line-height: 1.6; 
    }
    .guide-steps { 
      display: grid; 
      grid-template-columns: repeat(auto-fit, minmax(280px, 1fr)); 
      gap: 14px; 
      margin-top: 14px; 
    }
    .guide-step { 
      background: var(--card-bg); 
      border: 1px solid var(--border); 
      border-radius: 10px; 
      padding: 14px; 
      display: flex; 
      gap: 12px; 
      align-items: flex-start; 
      box-shadow: 0 2px 6px rgba(0,0,0,0.02);
    }
    .step-num { 
      background: linear-gradient(135deg, var(--primary), var(--accent)); 
      color: #FFFFFF; 
      width: 24px; 
      height: 24px; 
      border-radius: 50%; 
      font-size: 11px; 
      font-weight: 800; 
      display: flex; 
      align-items: center; 
      justify-content: center; 
      flex-shrink: 0; 
      margin-top: 1px; 
      box-shadow: 0 2px 6px var(--primary-glow);
    }

    /* ============================================================
       MODAL GLASSMORPHISM & RATE INPUTS
       ============================================================ */
    .modal-backdrop { 
      position: fixed; 
      inset: 0; 
      background: rgba(4, 8, 20, 0.86); 
      display: none; 
      align-items: center; 
      justify-content: center; 
      z-index: 1000; 
    }
    .modal { 
      background: var(--card-solid); 
      width: 95%; 
      max-width: 1000px; 
      border-radius: 20px; 
      max-height: 90vh; 
      display: flex; 
      flex-direction: column; 
      overflow: hidden; 
      border: 1px solid var(--border-glow); 
      box-shadow: 0 24px 48px -12px rgba(0,0,0,0.7), 0 0 0 1px rgba(255,255,255,0.08); 
      animation: modalIn 0.16s ease-out;
    }
    .modal-header { 
      padding: 20px 24px; 
      border-bottom: 1px solid var(--border); 
      display: flex; 
      justify-content: space-between; 
      align-items: center; 
      background: var(--surface-subtle); 
    }
    .modal-header h3 { 
      font-size: 16.5px; 
      font-weight: 800; 
      color: var(--text); 
      letter-spacing: -0.3px;
    }
    .modal-body { 
      padding: 24px; 
      overflow-y: auto; 
      flex: 1; 
    }
    .modal-footer { 
      padding: 18px 24px; 
      border-top: 1px solid var(--border); 
      display: flex; 
      justify-content: flex-end; 
      gap: 12px; 
      background: var(--surface-subtle); 
    }
    .rate-input { 
      width: 95px; 
      padding: 8px 10px; 
      background: var(--surface); 
      border: 1px solid var(--border); 
      border-radius: 8px; 
      font-size: 13px; 
      font-weight: 700; 
      text-align: right; 
      color: var(--text); 
      outline: none; 
      transition: all 0.2s ease;
    }
    .rate-input:focus { 
      border-color: var(--primary); 
      box-shadow: 0 0 0 3px var(--primary-glow); 
      background: var(--card-bg);
    }
    .close-btn { 
      background: none; 
      border: none; 
      font-size: 24px; 
      cursor: pointer; 
      color: var(--text-muted); 
      line-height: 1; 
      transition: color 0.15s ease, transform 0.15s ease;
    }
    .close-btn:hover { 
      color: var(--text); 
      transform: scale(1.15);
    }
  </style>
</head>
<body>
  <div class="container">
    <header>
      <div class="brand">
        <div class="brand-title-wrap">
          <h1><span class="logo-shield">🛡️ GGL-Recon</span> Rate Difference & Audit System</h1>
          <div class="live-pill"><span class="live-dot"></span> LIVE VERIFIED</div>
        </div>
        <p>
          <span id="firm-brand-name">Mehta Impex</span> 
          <span class="brand-pill" id="firm-accent-pill">GGL ModiGuard®</span> 
          <span class="brand-pill" id="firm-cust-pill" style="display:none; background:rgba(16,185,129,0.12); color:var(--success); border-color:rgba(52,211,153,0.35);">🔒 GGL #</span>
          <span class="brand-pill" id="firm-fy-wrap" style="padding:2px 6px; display:inline-flex; align-items:center; gap:4px;">
            <select id="fy-selector" onchange="switchFy(this.value)" style="background:transparent; border:none; color:inherit; font-weight:800; font-size:11.5px; cursor:pointer; outline:none;" title="Switch Financial Year">
              <option value="2026-27">FY 2026–27</option>
            </select>
            <button type="button" id="btn-add-fy" onclick="promptAddFy()" style="display:none; background:rgba(56,189,248,0.18); border:1px solid rgba(56,189,248,0.35); color:var(--primary); border-radius:6px; padding:1px 6px; font-size:10.5px; font-weight:800; cursor:pointer;" title="Open another Financial Year (e.g. 2027-28 or 2025-26)">+ FY</button>
          </span>
          <span class="brand-pill" id="backup-status-pill" style="background:rgba(16,185,129,0.12); color:var(--success); border-color:rgba(52,211,153,0.35);" title="Every upload & edit triggers an atomic local snapshot and automatic cloud vault backup">☁️ Auto-Backed Up</span>
          <span id="firm-subtitle-sep" style="color:var(--text-dim);">• Official Supplier Account Audit &amp; Reconciliation</span>
        </p>
      </div>
      <div class="header-actions">
        <div id="user-badge-pill" class="brand-pill" style="display:flex; align-items:center; gap:8px; padding:7px 12px; background:var(--surface); border:1px solid var(--border); border-radius:999px; font-size:12px;">
          <span id="user-badge-icon">👤</span>
          <strong id="user-badge-name" style="color:var(--text);">User</strong>
          <span id="user-role-tag" class="badge badge-info" style="font-size:10px; padding:2px 7px;">ROLE</span>
        </div>
        <button id="btn-manage-firms" class="btn" style="display:none; background:linear-gradient(135deg, rgba(16,185,129,0.16), rgba(56,189,248,0.14)); color:var(--success); border:1px solid rgba(52,211,153,0.4);" onclick="switchTab('firms')" title="Manage Multi-Tenant SaaS Client Firms">
          <span>🏢</span> Firms SaaS
        </button>
        <button id="btn-manage-users" class="btn" style="display:none; background:var(--surface); color:var(--text); border:1px solid var(--border);" onclick="switchTab('users')" title="Manage Users & Roles (RBAC)">
          <span>👥</span> Users & Roles
        </button>
        <button id="btn-audit-log" class="btn" style="display:none; background:var(--surface); color:var(--text); border:1px solid var(--border);" onclick="switchTab('audit-log')" title="Admin Change Audit Log">
          <span>📜</span> Audit Log
        </button>
        <button class="btn" style="background:var(--surface); color:var(--text); border:1px solid var(--border);" onclick="switchTab('account')" title="Password & Account Security">
          <span>🔑</span> Password
        </button>
        <button class="theme-toggle" onclick="toggleTheme()" title="Toggle Dark / Light Theme">
          <span id="theme-icon">☀️</span> <span id="theme-label">Light Mode</span>
        </button>
        <a id="hdr-btn-claim-pdf" href="/api/download-claim-pdf" class="btn btn-primary" target="_blank" title="Download 1-Page Official Settlement Claim PDF to send to GGL">
          <span>📄</span> Download 1-Page Claim PDF
        </a>
        <a id="hdr-btn-excel" href="/api/download-excel" class="btn btn-download" download title="Download Complete Master Reconciliation Workbook">
          <span>📥</span> Download Master Excel (.xlsx)
        </a>
        <button class="btn" style="background:rgba(239,68,68,0.14); color:var(--danger); border:1px solid rgba(248,113,113,0.35);" onclick="logoutUser()" title="Sign Out">
          <span>🚪</span> Logout
        </button>
      </div>
    </header>

    <!-- Cross-Audit Live Verification Alert Banner -->
    <div class="audit-banner" id="audit-banner">
      <div class="audit-banner-left">
        <div class="audit-shield-icon">
          <span id="audit-icon" style="font-size:24px;">🛡️</span>
        </div>
        <div>
          <div class="audit-title" id="audit-headline">Loading Safety Audit...</div>
          <div class="audit-desc" id="audit-subtext">Verifying dispatch calculations, Credit Notes, and GGL Statement ledger alignment.</div>
        </div>
      </div>
      <div class="audit-stats">
        <div class="audit-stat-item">
          <div class="audit-stat-label">Safety Checks</div>
          <div class="audit-stat-val" id="audit-safety-val" style="color:var(--success);">9 / 9 PASSED</div>
        </div>
        <div class="audit-stat-divider"></div>
        <div class="audit-stat-item">
          <div class="audit-stat-label">Invoices in GGL Ledger</div>
          <div class="audit-stat-val" id="audit-total-invs">0 / 0</div>
        </div>
        <div class="audit-stat-divider"></div>
        <div class="audit-stat-item">
          <div class="audit-stat-label">CNs in GGL Ledger</div>
          <div class="audit-stat-val" id="audit-total-cns">0 / 0</div>
        </div>
        <div class="audit-stat-divider"></div>
        <div class="audit-stat-item">
          <div class="audit-stat-label">GGL Statement Closing Balance</div>
          <div class="audit-stat-val" id="audit-closing-bal" style="color:var(--success);">₹0.00</div>
        </div>
      </div>
    </div>

    <!-- Top KPI Row -->
    <div class="kpi-grid">
      <div class="kpi-card">
        <div class="kpi-tag">Gross Invoicing</div>
        <div class="kpi-title">Total Dispatches Billed</div>
        <div class="kpi-value" id="kpi-billed">₹0.00</div>
        <div class="kpi-subtext">Gross billed by GGL at list rates</div>
      </div>
      <div class="kpi-card">
        <div class="kpi-tag">Agreed Phone Rate</div>
        <div class="kpi-title">Actual Expected Cost</div>
        <div class="kpi-value" id="kpi-actual">₹0.00</div>
        <div class="kpi-subtext">Based on agreed phone rates</div>
      </div>
      <div class="kpi-card">
        <div class="kpi-tag" style="color:var(--danger)">Variance</div>
        <div class="kpi-title">Overbilled Rate Difference</div>
        <div class="kpi-value" id="kpi-overbilled" style="color:var(--text)">₹0.00</div>
        <div class="kpi-subtext">Basic difference + 18% GST</div>
      </div>
      <div class="kpi-card settled">
        <div class="kpi-tag" style="color:var(--success)">GGL Credits</div>
        <div class="kpi-title">Total RD Settled via CNs</div>
        <div class="kpi-value" id="kpi-settled">₹0.00</div>
        <div class="kpi-subtext">RD, ARD & F&E refund notes</div>
      </div>
      <div class="kpi-card highlight" id="kpi-card-net">
        <div class="kpi-tag" id="kpi-net-tag" style="color:var(--success)">Surplus Position</div>
        <div class="kpi-title" id="kpi-net-title">NET RATE DIFFERENCE POSITION</div>
        <div class="kpi-value" id="kpi-net-val">₹0.00</div>
        <div class="kpi-subtext" id="kpi-net-sub">Cumulative extra credit in your favor</div>
      </div>
    </div>

    <!-- Volume Incentives & Separate Allowances Row (FY 2026–27 Only) -->
    <div style="display: grid; grid-template-columns: repeat(auto-fit, minmax(235px, 1fr)); gap: 16px; margin-bottom: 24px;">
      <div class="kpi-card" style="border-left: 4px solid var(--accent); background: linear-gradient(180deg, var(--card-bg) 0%, rgba(96, 165, 250, 0.08) 100%);">
        <div class="kpi-tag" style="color:var(--accent);">Q1 & Q2 Volume</div>
        <div class="kpi-title" style="color:var(--accent);">🏅 QUARTERLY ARD (FY 26–27)</div>
        <div class="kpi-value" id="kpi-qtr-ard" style="color:var(--accent);">₹0.00</div>
        <div class="kpi-subtext" id="kpi-qtr-sub">Quarterly Tonnage CNs credited in FY 26–27</div>
      </div>
      <div class="kpi-card" style="border-left: 4px solid #A855F7; background: linear-gradient(180deg, var(--card-bg) 0%, rgba(168, 85, 247, 0.08) 100%);">
        <div class="kpi-tag" style="color:#C084FC;">Target Settlement</div>
        <div class="kpi-title" style="color:#C084FC;">🎖️ ANNUAL ARD (FY 26–27)</div>
        <div class="kpi-value" id="kpi-yearly-ard" style="color:#C084FC;">₹0.00</div>
        <div class="kpi-subtext">Nil (Awaiting FY 26–27 year-end closing)</div>
      </div>
      <div class="kpi-card" style="border-left: 4px solid var(--warning); background: linear-gradient(180deg, var(--card-bg) 0%, var(--warning-bg) 100%);">
        <div class="kpi-tag" style="color:var(--warning);">Prompt Turnaround</div>
        <div class="kpi-title" style="color:var(--warning);">💰 CASH DISCOUNT RECEIVED (FY 26–27)</div>
        <div class="kpi-value" id="kpi-tot-cd" style="color:var(--warning);">₹0.00</div>
        <div class="kpi-subtext" id="kpi-sub-cd">Prompt Payment Cash Discount</div>
      </div>
      <div class="kpi-card" style="border-left: 4px solid var(--success); background: linear-gradient(180deg, var(--card-bg) 0%, var(--success-bg) 100%);">
        <div class="kpi-tag" style="color:var(--success);">Supplier Ledger</div>
        <div class="kpi-title" style="color:var(--success);">📑 GGL STATEMENT ADVANCE BALANCE</div>
        <div class="kpi-value" id="kpi-ledger-bal" style="color:var(--success);">₹0.00</div>
        <div class="kpi-subtext" id="kpi-ledger-firm-sub">Official closing credit in your firm's favor</div>
      </div>
    </div>

    <!-- Read-Only RBAC Notice & Report Downloads (shown to Viewer accounts) -->
    <div id="readonly-banner" style="display:none; padding:14px 20px; margin-bottom:20px; border-radius:14px; background:var(--surface); border:1px solid var(--border); border-left:4px solid var(--accent); align-items:center; justify-content:space-between; flex-wrap:wrap; gap:12px;">
      <div style="display:flex; align-items:center; gap:10px; font-size:13px; color:var(--text);">
        <span style="font-size:18px;">👁️</span>
        <span><strong>Read-Only Viewer Mode:</strong> You can inspect all audit reports, open original PDFs, and download the Claim PDF or Master Excel workbook. Editing rates or uploading documents is disabled.</span>
      </div>
      <div style="display:flex; align-items:center; gap:8px; flex-wrap:wrap;">
        <a id="ro-btn-claim-pdf" href="/api/download-claim-pdf" class="btn btn-primary" style="padding:7px 12px; font-size:12px;" target="_blank">📄 Download Claim PDF</a>
        <a id="ro-btn-excel" href="/api/download-excel" class="btn btn-download" style="padding:7px 12px; font-size:12px;" download>📥 Download Master Excel</a>
        <span class="badge badge-info">Read-Only RBAC</span>
      </div>
    </div>

    <!-- Single Smart Drag-and-Drop Upload Box (Auto-Detects Invoice, Credit Note, or Statement PDF) -->
    <div id="upload-grid-wrap" style="margin-bottom:24px;">
      <div class="upload-card" id="unified-upload-card" style="padding:22px 26px; display:flex; align-items:center; justify-content:space-between; gap:18px; text-align:left; flex-wrap:wrap;" ondragover="onUnifiedDragOver(event)" ondragleave="onUnifiedDragLeave(event)" ondrop="onUnifiedDrop(event)">
        <input type="file" id="unifiedUploadInput" class="upload-input" accept=".pdf" onchange="uploadFile(this, '/api/upload-document')">
        <div style="display:flex; align-items:center; gap:16px; flex:1; min-width:260px;">
          <div class="upload-icon" id="unified-upload-icon" style="margin-bottom:0; font-size:34px; flex-shrink:0;">📤</div>
          <div>
            <div class="upload-title" id="unified-upload-title" style="font-size:15px;">Upload GGL Document (Invoice / Bill, Credit Note, or GGL Statement PDF)</div>
            <div class="upload-desc" id="unified-upload-desc" style="margin-top:4px; font-size:12px;">
              One smart box for everything: drop any official PDF here and the system automatically detects whether it is a <strong>Tax Invoice / Bill</strong>, <strong>Credit Note (RD / ARD / CD / F&amp;E / PMS)</strong>, or <strong>GGL Statement / Ledger</strong>, archives it, updates calculations, and saves it to the Admin Audit Log.
            </div>
          </div>
        </div>
        <div style="display:flex; align-items:center; gap:8px; flex-shrink:0;">
          <span class="badge badge-info">Auto-Detect PDF</span>
          <div class="upload-chip" id="unified-upload-chip" style="margin-top:0; padding:8px 14px; font-size:12px;">📂 Drop PDF or Click to Browse</div>
        </div>
      </div>
    </div>

    <!-- Tabs Navigation (FY 2026–27 Only) -->
    <div class="tabs" id="main-tabs-nav">
      <button class="tab-btn active" onclick="switchTab('monthly', this)">📅 Month-wise RD Reconciliation</button>
      <button class="tab-btn" onclick="switchTab('invoices', this)">🚚 Bill-wise Breakdown & Agreed Rate Editor</button>
      <button class="tab-btn" onclick="switchTab('cd', this)">💰 Cash Discount (3%) Tracker</button>
      <button class="tab-btn" onclick="switchTab('tonnage', this)">🏅 Quarterly ARD Incentives (FY 26–27)</button>
      <button class="tab-btn" onclick="switchTab('ggl-ledger', this)">📑 GGL Official Statement (FY 2026–27)</button>
      <button class="tab-btn" id="tab-btn-users" style="display:none;" onclick="switchTab('users', this)">👥 Users &amp; RBAC</button>
      <button class="tab-btn" id="tab-btn-audit-log" style="display:none;" onclick="switchTab('audit-log', this)">📜 Change Audit Log</button>
      <button class="tab-btn" id="tab-btn-firms" style="display:none;" onclick="switchTab('firms', this)">🏢 SaaS Firms</button>
      <button class="tab-btn" id="tab-btn-account" onclick="switchTab('account', this)">🔑 Password &amp; Security</button>
    </div>

    <!-- Tab 1: Month-wise Reconciliation -->
    <div id="tab-monthly" class="section-card">
      <div class="section-header">
        <div class="section-title">📅 Month-wise Rate Difference Settlement Summary (FY 2026–27)</div>
        <div class="section-actions">
          <a id="tab-btn-claim-pdf" href="/api/download-claim-pdf" target="_blank" class="pdf-pill" style="font-size:12px; padding:6px 12px; text-decoration:none; color:var(--primary); background:rgba(56,189,248,0.1); border-color:var(--primary);" title="Download 1-Page Official Settlement Claim PDF to send to GGL">
            📄 Download 1-Page Claim PDF (For GGL) ↗
          </a>
        </div>
      </div>
      <div class="table-container">
        <table>
          <thead>
            <tr>
              <th>Month</th>
              <th>Invoice IDs</th>
              <th class="num">Total SQMM</th>
              <th class="num">Billed Total (₹)</th>
              <th class="num">Expected Cost (₹)</th>
              <th class="num" title="Pure Rate Difference on Glass Items">Glass RD DIFF (₹)</th>
              <th class="num" title="Strictly Rate Difference & Additional Rate Difference Credit Notes">RD & ARD Settled (₹)</th>
              <th class="num">Month Net Difference (₹)</th>
              <th class="num">Cumulative Running Balance (₹)</th>
              <th class="center">Settlement Status</th>
            </tr>
          </thead>
          <tbody id="monthly-tbody">
            <tr><td colspan="10" class="center">Loading data...</td></tr>
          </tbody>
        </table>
      </div>
    </div>

    <!-- Tab 2: Bill-wise Breakdown -->
    <div id="tab-invoices" class="section-card" style="display:none;">
      <div class="section-header">
        <div class="section-title">🚚 Bill-by-Bill Breakdown & Agreed Rate / Surcharge Editor</div>
      </div>
      <div class="quick-bar" id="quick-edit-bar">
        <div class="quick-bar-title">⚡ Quick Edit Discussed Rates for Invoices:</div>
        <div class="quick-bar-buttons" id="quick-inv-buttons"></div>
      </div>
      <div class="table-container">
        <table>
          <thead>
            <tr>
              <th>Invoice Date</th>
              <th>Invoice No</th>
              <th class="center">Agreed Rates Action</th>
              <th>Items & Types</th>
              <th class="num">Total SQMM</th>
              <th class="num">F&E (Rate & ₹)</th>
              <th class="num">PMS (Rate & ₹)</th>
              <th class="num">INS (₹)</th>
              <th class="num">Billed Amount (₹)</th>
              <th class="num">Expected Cost (₹)</th>
              <th class="num">Glass RD DIFF (₹)</th>
              <th>Matched Credit Note IDs</th>
            </tr>
          </thead>
          <tbody id="invoices-tbody"></tbody>
        </table>
      </div>
    </div>

    <!-- Tab 3: Separate CD Tracker -->
    <div id="tab-cd" class="section-card" style="display:none;">
      <div class="section-header">
        <div class="section-title">💰 Cash Discount (CD) Verification & Prompt Payment Tracker</div>
      </div>
      <div style="padding: 18px 20px 0 20px;">
        <div class="info-guide-card">
          <div class="info-guide-header">💡 Official GGL Cash Discount (CD) Calculation Rules</div>
          <div class="info-guide-body">
            <p><strong>Official GGL Cash Discount Formula & Tiered Daily Prompt Payment Rules:</strong></p>
            <div class="guide-steps">
              <div class="guide-step">
                <div class="step-num">1</div>
                <div><strong>Base 'X' Calculation:</strong> <code>X = Invoice Amount - 1st Rate Difference CN Amount</code>. CD is computed strictly on Base 'X', where the rate difference is the 1st CN issued with the invoice mentioning 'Rate Difference'.</div>
              </div>
              <div class="guide-step">
                <div class="step-num">2</div>
                <div><strong>24-Hour Benchmark:</strong> Payment made within 24 hours of invoice date qualifies for the full <strong>3.0%</strong> Cash Discount.</div>
              </div>
              <div class="guide-step">
                <div class="step-num">3</div>
                <div><strong>Daily Tiered Reduction:</strong> From 24 hours onward, the discount decreases by <strong>0.1% per day late</strong> (e.g. 24h = 3.0%, Day 2 = 2.9%, Day 3 = 2.8%, Day 4 = 2.7%, and so on).</div>
              </div>
              <div class="guide-step">
                <div class="step-num">4</div>
                <div><strong>Shortfall Claiming:</strong> Any gap between the eligible CD on Base X and GGL's actual CD Credit Note is tracked below as a claimable shortfall.</div>
              </div>
            </div>
          </div>
        </div>
      </div>
      <div class="table-container">
        <table>
          <thead>
            <tr>
              <th>Month</th>
              <th>Invoice No</th>
              <th>Inv Date</th>
              <th class="num">Billed Gross (₹)</th>
              <th class="center">1st RD CN No.</th>
              <th class="num">1st RD CN Amt (₹)</th>
              <th class="num" style="color:var(--primary)">Base 'X' (₹)</th>
              <th>Payment Date</th>
              <th>Payment Ref / NFT</th>
              <th class="center">Turnaround</th>
              <th class="center">CD Rate</th>
              <th class="num bold" style="color:var(--primary)">Eligible CD (₹)</th>
              <th class="center">GGL CD CN</th>
              <th class="num bold" style="color:var(--success)">CD Received (₹)</th>
              <th class="num bold" style="color:var(--danger)">CD Shortfall (₹)</th>
              <th class="center">Status</th>
            </tr>
          </thead>
          <tbody id="cd-tbody"></tbody>
        </table>
      </div>
    </div>

    <!-- Tab 5: GGL Official Statement -->
    <div id="tab-ggl-ledger" class="section-card" style="display:none;">
      <div class="section-header">
        <div class="section-title" id="ledger-tab-title">📑 Gujarat Guardian Limited — Official Statement of Account (FY 2026–27)</div>
        <div class="section-actions">
          <a id="btn-view-ledger-pdf" href="/api/view-pdf?doc=GGL_LEDGER_26_27" target="_blank" class="pdf-pill" style="font-size:12px; padding:6px 12px; text-decoration:none;">
            📄 View Official Statement (PDF) ↗
          </a>
        </div>
      </div>

      <!-- Missing Documents in Statement Alert Box -->
      <div id="ledger-missing-alert" style="display:none; padding:16px 20px; background:var(--warning-bg); border-bottom:1px solid var(--warning-border);">
        <div style="display:flex; justify-content:space-between; align-items:center; margin-bottom:8px;">
          <div style="font-size:13.5px; font-weight:800; color:var(--warning); display:flex; align-items:center; gap:8px;">
            <span>⚠️</span> <span id="ledger-missing-title">Action Required: Documents in GGL Statement Missing from Database</span>
          </div>
          <span class="badge badge-warning" id="ledger-missing-count" style="font-size:11px;">0 Missing</span>
        </div>
        <p style="font-size:12px; color:var(--text); line-height:1.4; margin-bottom:12px;">
          The official GGL statement lists the following Tax Invoice(s) and Credit Note(s) which have not been uploaded as PDF documents yet. Please upload their PDF copies via the Upload box above to enable line-by-line verification and automatic reconciliation.
        </p>
        <div class="table-container" style="border:1px solid var(--border); border-radius:8px; background:var(--card-bg); max-height:260px; overflow-y:auto;">
          <table style="min-width:740px; font-size:11.5px;">
            <thead>
              <tr>
                <th>Statement Date</th>
                <th class="center">Doc Type</th>
                <th>Document No.</th>
                <th class="num">Amount (₹)</th>
                <th>Statement Remarks</th>
                <th class="center">Status</th>
              </tr>
            </thead>
            <tbody id="ledger-missing-tbody"></tbody>
          </table>
        </div>
      </div>

      <!-- Unlisted Newer Documents Alert Box (Uploaded after current statement) -->
      <div id="ledger-unlisted-alert" style="display:none; padding:16px 20px; background:rgba(59,130,246,0.08); border-bottom:1px solid rgba(59,130,246,0.3);">
        <div style="display:flex; justify-content:space-between; align-items:center; margin-bottom:8px;">
          <div style="font-size:13.5px; font-weight:800; color:var(--accent); display:flex; align-items:center; gap:8px;">
            <span>🆕</span> <span id="ledger-unlisted-title">Latest GGL Statement Missing for Newly Uploaded Documents</span>
          </div>
          <span class="badge badge-warning" id="ledger-unlisted-count" style="font-size:11px; border:1px solid var(--warning);">0 Latest Ledger Missing</span>
        </div>
        <p style="font-size:12px; color:var(--text); line-height:1.4; margin-bottom:12px;">
          The following Tax Invoice(s) and/or Credit Note(s) have been uploaded and calculated in your dashboard, but do not appear in the currently uploaded GGL Statement yet. Please upload the latest GGL Statement PDF when available.
        </p>
        <div class="table-container" style="border:1px solid var(--border); border-radius:8px; background:var(--card-bg); max-height:240px; overflow-y:auto;">
          <table style="min-width:740px; font-size:11.5px;">
            <thead>
              <tr>
                <th>Document Date</th>
                <th class="center">Doc Type</th>
                <th>Document No.</th>
                <th class="num">Amount (₹)</th>
                <th>Month / Details</th>
                <th class="center">Statement Status</th>
              </tr>
            </thead>
            <tbody id="ledger-unlisted-tbody"></tbody>
          </table>
        </div>
      </div>

      <!-- 100% Cross-Audited Banner -->
      <div id="ledger-all-matched-banner" style="padding:14px 22px; background:var(--success-bg); border-bottom:1px solid var(--success-border); display:flex; align-items:center; gap:10px;">
        <span style="font-size:18px;">✅</span>
        <span style="font-size:13px; font-weight:700; color:var(--success);" id="ledger-matched-msg">
          100% Cross-Audited: All Invoices &amp; Credit Notes in GGL's Official Statement are present and verified in your database.
        </span>
      </div>

      <div class="table-container">
        <table>
          <thead>
            <tr>
              <th>Date</th>
              <th class="center">Type</th>
              <th>Document No.</th>
              <th class="num">Debit Amt (₹)</th>
              <th class="num">Credit Amt (₹)</th>
              <th class="num">Balance (₹)</th>
              <th>Remarks</th>
            </tr>
          </thead>
          <tbody id="ledger-tbody"></tbody>
        </table>
      </div>
    </div>

    <!-- Tab 4: Quarterly ARD Incentives (FY 2026–27) -->
    <div id="tab-tonnage" class="section-card" style="display:none;">
      <div class="section-header">
        <div class="section-title">🏅 Quarterly ARD Incentives (FY 2026–27 Volume Tonnage Business)</div>
      </div>
      <div style="padding: 18px 20px 0 20px;">
        <div class="info-guide-card">
          <div class="info-guide-header">💡 Quarterly Tonnage ARDs Received in FY 2026–27</div>
          <div class="info-guide-body">
            <p id="ton-tab-desc">In this financial year, quarterly tonnage incentives are tracked in this dedicated section in your favor and are strictly separated from monthly invoice overbilling.</p>
          </div>
        </div>
      </div>
      <div style="padding: 0 20px 16px 20px; display: grid; grid-template-columns: repeat(auto-fit, minmax(220px, 1fr)); gap: 14px;">
        <div style="background:var(--surface); border:1px solid var(--border); border-left:4px solid var(--accent); border-radius:12px; padding:14px 18px;">
          <div style="font-size:11px; font-weight:800; color:var(--text-muted); text-transform:uppercase; letter-spacing:0.5px;">Quarterly ARD Received (FY 26–27)</div>
          <div style="font-size:22px; font-weight:800; color:var(--accent); font-family:'JetBrains Mono',monospace; margin-top:4px;" id="ton-tab-qtr">₹0.00</div>
          <div style="font-size:11px; color:var(--text-muted); margin-top:2px;">Quarterly Tonnage CNs in FY 26–27</div>
        </div>
        <div style="background:var(--surface); border:1px solid var(--border); border-left:4px solid #A855F7; border-radius:12px; padding:14px 18px;">
          <div style="font-size:11px; font-weight:800; color:var(--text-muted); text-transform:uppercase; letter-spacing:0.5px;">Annual ARD (FY 26–27)</div>
          <div style="font-size:22px; font-weight:800; color:#C084FC; font-family:'JetBrains Mono',monospace; margin-top:4px;" id="ton-tab-annual">₹0.00</div>
          <div style="font-size:11px; color:var(--text-muted); margin-top:2px;">Nil (Awaiting FY 26–27 Year-End Closing)</div>
        </div>
        <div style="background:var(--surface); border:1px solid var(--border); border-left:4px solid var(--success); border-radius:12px; padding:14px 18px;">
          <div style="font-size:11px; font-weight:800; color:var(--text-muted); text-transform:uppercase; letter-spacing:0.5px;">Total Tonnage Incentives (FY 26–27)</div>
          <div style="font-size:22px; font-weight:800; color:var(--success); font-family:'JetBrains Mono',monospace; margin-top:4px;" id="ton-tab-total">₹0.00</div>
          <div style="font-size:11px; color:var(--text-muted); margin-top:2px;">100% Credited to Mehta Impex</div>
        </div>
      </div>
      <div class="table-container">
        <table>
          <thead>
            <tr>
              <th>Period / Scope</th>
              <th>CN Date</th>
              <th>Document No.</th>
              <th>Description / Tonnage Details</th>
              <th class="center">Eligible Tonnage</th>
              <th class="center">Incentive Rate</th>
              <th class="num">Credit Amount (₹)</th>
              <th class="center">Status</th>
            </tr>
          </thead>
          <tbody id="tonnage-tbody"></tbody>
        </table>
      </div>
    </div>

    <!-- Tab 6: Admin RBAC Users & Roles Management Tab (Admin Only) -->
    <div id="tab-users" class="section-card" style="display:none;">
      <div class="section-header">
        <div class="section-title">👥 User Accounts &amp; Role-Based Access Control (RBAC)</div>
        <div class="section-actions">
          <button class="btn btn-primary-sm" onclick="loadUsersTable()">🔄 Refresh Users</button>
        </div>
      </div>
      <div style="padding: 20px;">
        <div id="users-msg" style="display:none; padding:10px 14px; border-radius:10px; font-size:12.5px; font-weight:700; margin-bottom:16px;"></div>

        <!-- Role Matrix Overview -->
        <div style="display:grid; grid-template-columns:repeat(auto-fit, minmax(220px, 1fr)); gap:12px; margin-bottom:18px;">
          <div style="background:var(--surface); border:1px solid var(--border); border-left:3px solid #38BDF8; border-radius:12px; padding:12px 14px;">
            <div style="font-size:12px; font-weight:800; color:var(--primary);">🛡️ ADMIN (Administrator)</div>
            <div style="font-size:11.5px; color:var(--text-muted); margin-top:4px;">View, Edit Rates, Upload PDFs, Download Exports &amp; Manage Users/Roles.</div>
          </div>
          <div style="background:var(--surface); border:1px solid var(--border); border-left:3px solid #34D399; border-radius:12px; padding:12px 14px;">
            <div style="font-size:12px; font-weight:800; color:var(--success);">✏️ EDITOR (Accounts Editor)</div>
            <div style="font-size:11.5px; color:var(--text-muted); margin-top:4px;">View, Edit Discussed Rates/Surcharges, Upload PDFs &amp; Download Exports.</div>
          </div>
          <div style="background:var(--surface); border:1px solid var(--border); border-left:3px solid #818CF8; border-radius:12px; padding:12px 14px;">
            <div style="font-size:12px; font-weight:800; color:var(--accent);">👁️ VIEWER (Read-Only)</div>
            <div style="font-size:11.5px; color:var(--text-muted); margin-top:4px;">Read-Only Dashboard, Inspect PDFs, &amp; Download Claim PDF / Master Excel. Editing blocked.</div>
          </div>
        </div>

        <!-- Add New User Form -->
        <div style="background:var(--surface); border:1px solid var(--border); border-radius:12px; padding:16px; margin-bottom:18px;">
          <div style="font-size:13px; font-weight:800; margin-bottom:12px; color:var(--text);">➕ Create New User Account</div>
          <div style="display:grid; grid-template-columns:repeat(auto-fit, minmax(160px, 1fr)); gap:12px; align-items:end;">
            <div>
              <label style="display:block; font-size:10.5px; font-weight:700; color:var(--text-muted); margin-bottom:5px;">LOGIN ID</label>
              <input type="text" id="newUsername" class="rate-input" style="width:100%; text-align:left; padding:9px 11px;" placeholder="e.g. accounts1">
            </div>
            <div>
              <label style="display:block; font-size:10.5px; font-weight:700; color:var(--text-muted); margin-bottom:5px;">FULL NAME</label>
              <input type="text" id="newDisplayName" class="rate-input" style="width:100%; text-align:left; padding:9px 11px;" placeholder="e.g. Ramesh Patel">
            </div>
            <div>
              <label style="display:block; font-size:10.5px; font-weight:700; color:var(--text-muted); margin-bottom:5px;">EMAIL (FOR RESET / INVITE)</label>
              <input type="email" id="newUserEmail" class="rate-input" style="width:100%; text-align:left; padding:9px 11px;" placeholder="e.g. accounts@firm.com">
            </div>
            <div>
              <label style="display:block; font-size:10.5px; font-weight:700; color:var(--text-muted); margin-bottom:5px;">ROLE</label>
              <select id="newUserRole" class="rate-input" style="width:100%; text-align:left; padding:9px 11px;">
                <option value="viewer">Viewer (Read-Only + Downloads)</option>
                <option value="editor">Editor (Can Edit & Upload)</option>
                <option value="admin">Admin (Full Control)</option>
              </select>
            </div>
            <div>
              <label style="display:block; font-size:10.5px; font-weight:700; color:var(--text-muted); margin-bottom:5px;">PASSWORD (OR INVITE)</label>
              <input type="password" id="newUserPwd" class="rate-input" style="width:100%; text-align:left; padding:9px 11px;" placeholder="Min 4 chars">
            </div>
            <div>
              <button class="btn btn-primary" style="width:100%; justify-content:center;" onclick="createUserAccount()">➕ Add User</button>
            </div>
          </div>
        </div>

        <!-- Existing Users Table -->
        <div class="table-container" style="border:1px solid var(--border); border-radius:12px;">
          <table style="min-width:780px;">
            <thead>
              <tr>
                <th>Login ID</th>
                <th>Name &amp; Email</th>
                <th>Role</th>
                <th class="center">Status</th>
                <th>Last Login</th>
                <th class="center">Actions</th>
              </tr>
            </thead>
            <tbody id="users-tbody">
              <tr><td colspan="6" class="center">Loading users...</td></tr>
            </tbody>
          </table>
        </div>
      </div>
    </div>

    <!-- Tab 7: Account Profile & Password Change Tab -->
    <div id="tab-account" class="section-card" style="display:none;">
      <div class="section-header">
        <div class="section-title">🔑 Account Security &amp; Change Password</div>
      </div>
      <div style="padding: 24px; display:grid; grid-template-columns:repeat(auto-fit, minmax(300px, 1fr)); gap:22px; align-items:start;">
        <div style="background:var(--surface); border:1px solid var(--border); border-radius:14px; padding:20px;">
          <div style="font-size:14px; font-weight:800; color:var(--text); margin-bottom:14px;">👤 Active Session Profile</div>
          <div style="display:flex; flex-direction:column; gap:10px; font-size:13px;">
            <div><span style="color:var(--text-muted);">Login ID:</span> <strong class="mono" id="acct-username">-</strong></div>
            <div><span style="color:var(--text-muted);">Display Name:</span> <strong id="acct-name">-</strong></div>
            <div><span style="color:var(--text-muted);">Assigned Role:</span> <span id="acct-role-badge" class="badge badge-info">-</span></div>
            <div style="margin-top:4px; color:var(--text-muted); font-size:12px;" id="acct-role-desc">-</div>
          </div>
        </div>

        <div style="background:var(--surface); border:1px solid var(--border); border-radius:14px; padding:20px;">
          <div style="font-size:14px; font-weight:800; color:var(--text); margin-bottom:14px;">🔐 Update My Password</div>
          <div id="pwd-msg" style="display:none; padding:10px 12px; border-radius:8px; font-size:12.5px; font-weight:700; margin-bottom:14px;"></div>
          <div style="margin-bottom:14px;">
            <label style="display:block; font-size:11.5px; font-weight:700; color:var(--text-muted); margin-bottom:6px; text-transform:uppercase;">Current Password</label>
            <input type="password" id="pwdCurrent" class="rate-input" style="width:100%; text-align:left; padding:10px 12px;" placeholder="Enter current password">
          </div>
          <div style="margin-bottom:14px;">
            <label style="display:block; font-size:11.5px; font-weight:700; color:var(--text-muted); margin-bottom:6px; text-transform:uppercase;">New Password (min 4 characters)</label>
            <input type="password" id="pwdNew" class="rate-input" style="width:100%; text-align:left; padding:10px 12px;" placeholder="Enter new password">
          </div>
          <div style="margin-bottom:16px;">
            <label style="display:block; font-size:11.5px; font-weight:700; color:var(--text-muted); margin-bottom:6px; text-transform:uppercase;">Confirm New Password</label>
            <input type="password" id="pwdConfirm" class="rate-input" style="width:100%; text-align:left; padding:10px 12px;" placeholder="Re-enter new password">
          </div>
          <button class="btn btn-primary" onclick="submitPasswordChange()">💾 Update Password</button>
        </div>
      </div>
    </div>

    <!-- Tab 8: Admin-Only Persistent Change Audit Log -->
    <div id="tab-audit-log" class="section-card" style="display:none;">
      <div class="section-header">
        <div>
          <div class="section-title">📜 Admin Change Audit Trail &amp; Backtrack History</div>
          <div style="font-size:11.5px; color:var(--text-muted); margin-top:4px;">Every saved rate edit, PDF upload, user update, and password change is logged automatically with before/after values and cloud sync status.</div>
        </div>
        <div class="section-actions">
          <span id="audit-cloud-pill" class="badge badge-info">☁️ Checking Sync...</span>
          <a id="btn-backup-zip" href="/api/backup-zip" download class="btn btn-download" style="text-decoration:none; padding:6px 12px; font-size:12px;" title="Download complete ZIP backup (all FY states, PDFs, Excel, and Audit Log)">📦 Full Backup (.ZIP)</a>
          <a id="btn-backup-json" href="/api/backup-json?fy=all" download class="btn btn-primary-sm" style="text-decoration:none;" title="Download full state & audit JSON backup">💾 Backup JSON</a>
          <button class="btn btn-primary-sm" onclick="exportAuditCsv()">📥 Export CSV</button>
          <button class="btn btn-primary-sm" onclick="loadAuditLogTable()">🔄 Refresh Log</button>
        </div>
      </div>
      <div style="padding:18px 20px 0 20px;">
        <div style="display:flex; gap:10px; flex-wrap:wrap; align-items:center; margin-bottom:14px;">
          <select id="auditCategoryFilter" class="rate-input" style="width:190px; text-align:left; padding:8px 10px;" onchange="loadAuditLogTable()">
            <option value="all">All Change Categories</option>
            <option value="rates">Rate &amp; Surcharge Edits</option>
            <option value="uploads">PDF Uploads (Bills / CN / Ledger)</option>
            <option value="security">Users &amp; Password Changes</option>
          </select>
          <input type="text" id="auditSearchInput" class="rate-input" style="flex:1; min-width:220px; text-align:left; padding:8px 12px;" placeholder="Search invoice #, month (e.g. 2026-09), user, rate, or date..." oninput="debounceAuditSearch()">
        </div>
      </div>
      <div class="table-container" style="padding:0 20px 20px 20px;">
        <table style="min-width:960px;">
          <thead>
            <tr>
              <th style="width:155px;">Timestamp (IST)</th>
              <th style="width:140px;">Changed By</th>
              <th class="center" style="width:120px;">Action</th>
              <th style="width:180px;">Target</th>
              <th>Exact Changes (Before → After)</th>
              <th class="center" style="width:125px;">Backup</th>
              <th class="center" style="width:125px;">Backtrack</th>
            </tr>
          </thead>
          <tbody id="audit-log-tbody">
            <tr><td colspan="7" class="center">Loading audit trail...</td></tr>
          </tbody>
        </table>
      </div>
    </div>

    <!-- Tab 9: Platform Owner SaaS Multi-Firm Management (Primary Owner Only) -->
    <div id="tab-firms" class="section-card" style="display:none;">
      <div class="section-header">
        <div>
          <div class="section-title">🏢 Multi-Tenant SaaS Client Firms &amp; Isolated Workspaces</div>
          <div style="font-size:11.5px; color:var(--text-muted); margin-top:4px;">Onboard external firms cleanly. Every client firm gets its own branded portal URL, separate logins, isolated PDF/Excel storage, and zero access to Mehta Impex or other clients' data.</div>
        </div>
        <div class="section-actions">
          <button class="btn btn-primary-sm" onclick="loadFirmsTable()">🔄 Refresh Firms</button>
        </div>
      </div>
      <div style="padding: 20px;">
        <div id="firms-msg" style="display:none; padding:10px 14px; border-radius:10px; font-size:12.5px; font-weight:700; margin-bottom:16px;"></div>

        <!-- Onboard New SaaS Client Firm -->
        <div style="background:var(--surface); border:1px solid var(--border); border-radius:12px; padding:16px; margin-bottom:18px;">
          <div style="font-size:13px; font-weight:800; margin-bottom:12px; color:var(--text);">➕ Onboard New SaaS Client Firm (Isolated Dashboard + Login)</div>
          <div style="display:grid; grid-template-columns:repeat(auto-fit, minmax(175px, 1fr)); gap:12px; align-items:end;">
            <div>
              <label style="display:block; font-size:10.5px; font-weight:700; color:var(--text-muted); margin-bottom:5px;">FIRM DISPLAY NAME</label>
              <input type="text" id="newFirmName" class="rate-input" style="width:100%; text-align:left; padding:9px 11px;" placeholder="e.g. Company XYZ" oninput="autoSlugFirmId()">
            </div>
            <div>
              <label style="display:block; font-size:10.5px; font-weight:700; color:var(--text-muted); margin-bottom:5px;">FIRM ID (PORTAL SLUG)</label>
              <input type="text" id="newFirmId" class="rate-input" style="width:100%; text-align:left; padding:9px 11px;" placeholder="e.g. company_xyz">
            </div>
            <div>
              <label style="display:block; font-size:10.5px; font-weight:700; color:var(--text-muted); margin-bottom:5px;">LOCATION / TAGLINE</label>
              <input type="text" id="newFirmTagline" class="rate-input" style="width:100%; text-align:left; padding:9px 11px;" placeholder="e.g. Glass Distributor | Ahmedabad">
            </div>
            <div>
              <label style="display:block; font-size:10.5px; font-weight:700; color:var(--text-muted); margin-bottom:5px;">GGL CUSTOMER NO. (PDF LOCK)</label>
              <input type="text" id="newFirmCustNo" class="rate-input" style="width:100%; text-align:left; padding:9px 11px;" placeholder="Auto-locked on 1st PDF">
            </div>
            <div>
              <label style="display:block; font-size:10.5px; font-weight:700; color:var(--text-muted); margin-bottom:5px;">GSTIN (OPTIONAL LOCK)</label>
              <input type="text" id="newFirmGstin" class="rate-input" style="width:100%; text-align:left; padding:9px 11px;" placeholder="e.g. 24XXXXX1234X1Z5">
            </div>
            <div>
              <label style="display:block; font-size:10.5px; font-weight:700; color:var(--text-muted); margin-bottom:5px;">FIRM ADMIN LOGIN ID</label>
              <input type="text" id="newFirmAdminUser" class="rate-input" style="width:100%; text-align:left; padding:9px 11px;" placeholder="e.g. admin or xyz_admin">
            </div>
            <div>
              <label style="display:block; font-size:10.5px; font-weight:700; color:var(--text-muted); margin-bottom:5px;">ADMIN EMAIL (ONBOARDING)</label>
              <input type="email" id="newFirmAdminEmail" class="rate-input" style="width:100%; text-align:left; padding:9px 11px;" placeholder="owner@company.com">
            </div>
            <div>
              <label style="display:block; font-size:10.5px; font-weight:700; color:var(--text-muted); margin-bottom:5px;">ADMIN PASSWORD (OPT IF EMAIL)</label>
              <input type="password" id="newFirmAdminPwd" class="rate-input" style="width:100%; text-align:left; padding:9px 11px;" placeholder="Min 4 chars or auto">
            </div>
            <div>
              <button class="btn btn-download" style="width:100%; justify-content:center;" onclick="createSaaSFirm()">🚀 Create Firm &amp; Login</button>
            </div>
          </div>
        </div>

        <!-- Existing SaaS Firms Table -->
        <div class="table-container" style="border:1px solid var(--border); border-radius:12px;">
          <table style="min-width:920px;">
            <thead>
              <tr>
                <th>Firm Name &amp; Tagline</th>
                <th>Firm ID</th>
                <th>Customer No.</th>
                <th class="center">Users / Docs</th>
                <th>Dedicated Login URL</th>
                <th class="center">Status</th>
                <th class="center">Actions</th>
              </tr>
            </thead>
            <tbody id="firms-tbody">
              <tr><td colspan="7" class="center">Loading SaaS firms...</td></tr>
            </tbody>
          </table>
        </div>
      </div>
    </div>

  </div>

  <!-- Rate Modal -->
  <div class="modal-backdrop" id="rateModal">
    <div class="modal">
      <div class="modal-header">
        <h3 id="modalTitle">Enter Discussed Phone Rates</h3>
        <button class="close-btn" onclick="closeModal()" title="Back / Close">&times;</button>
      </div>
      <div class="modal-body">
        <div id="modalInvSummary" style="margin-bottom: 16px; padding: 16px; background: var(--surface); border: 1px solid var(--border-subtle); border-radius: 12px; font-size: 13px;"></div>
        
        <!-- F&E Surcharge Adjustment Section -->
        <div style="background:var(--surface-subtle); border:1px solid var(--border); border-left:4px solid var(--warning); border-radius:12px; padding:14px 18px; margin-bottom:16px;">
          <div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:12px;">
            <div>
              <div style="font-size:13px; font-weight:800; color:var(--text); display:flex; align-items:center; gap:6px;">
                <span>⛽ Fuel & Energy (F&E) Surcharge Setting:</span>
              </div>
              <div style="font-size:11.5px; color:var(--text-muted); margin-top:4px;">
                Billed on Invoice: <strong class="mono bold" id="modalBilledFe" style="color:var(--text);">₹0.00</strong>
                <span id="modalFeRateBilled" style="margin-left:6px; color:var(--text-muted);"></span>
                <span id="modalFeCnNote" style="margin-left:8px;"></span>
              </div>
            </div>
            <div style="display:flex; align-items:center; gap:10px; flex-wrap:wrap;">
              <div>
                <label style="font-size:11px; font-weight:700; color:var(--text-muted); display:block; margin-bottom:2px;">Discussed Rate (₹/SQMM):</label>
                <input type="number" step="0.05" id="modalAgreedFeRate" class="rate-input" style="width:115px;" placeholder="₹/SQMM" oninput="onFeRateChange()">
              </div>
              <div>
                <label style="font-size:11px; font-weight:700; color:var(--text-muted); display:block; margin-bottom:2px;">Agreed Total (₹):</label>
                <input type="number" step="1" id="modalAgreedFe" class="rate-input" style="width:130px;" placeholder="Billed F&E" oninput="onFeAmtChange()">
              </div>
              <div style="margin-top:16px;">
                <button type="button" class="btn btn-primary-sm" style="padding:7px 12px;" onclick="resetFeToBilled()">Reset to Billed</button>
              </div>
            </div>
          </div>
          <div id="modalFeLiveCalc" style="font-size:11.5px; margin-top:8px; color:var(--primary); font-weight:700;"></div>
        </div>

        <!-- PMS Surcharge Adjustment Section -->
        <div id="modalPmsSection" style="background:var(--surface-subtle); border:1px solid var(--border); border-left:4px solid #8b5cf6; border-radius:12px; padding:14px 18px; margin-bottom:16px;">
          <div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:12px;">
            <div>
              <div style="font-size:13px; font-weight:800; color:var(--text); display:flex; align-items:center; gap:6px;">
                <span>🥈 Precious Metal Surcharge (PMS) Setting:</span>
              </div>
              <div style="font-size:11.5px; color:var(--text-muted); margin-top:4px;">
                Billed on Invoice: <strong class="mono bold" id="modalBilledPms" style="color:var(--text);">₹0.00</strong>
                <span id="modalPmsRateBilled" style="margin-left:6px; color:var(--text-muted);"></span>
                <span id="modalPmsCnNote" style="margin-left:8px;"></span>
              </div>
            </div>
            <div id="modalPmsInputsWrap" style="display:flex; align-items:center; gap:10px; flex-wrap:wrap;">
              <div>
                <label style="font-size:11px; font-weight:700; color:var(--text-muted); display:block; margin-bottom:2px;">Discussed Rate (₹/SQMM):</label>
                <input type="number" step="0.05" id="modalAgreedPmsRate" class="rate-input" style="width:115px;" placeholder="₹/SQMM" oninput="onPmsRateChange()">
              </div>
              <div>
                <label style="font-size:11px; font-weight:700; color:var(--text-muted); display:block; margin-bottom:2px;">Agreed Total (₹):</label>
                <input type="number" step="1" id="modalAgreedPms" class="rate-input" style="width:130px;" placeholder="Billed PMS" oninput="onPmsAmtChange()">
              </div>
              <div style="margin-top:16px;">
                <button type="button" class="btn btn-primary-sm" style="padding:7px 12px;" onclick="resetPmsToBilled()">Reset to Billed</button>
              </div>
            </div>
          </div>
          <div id="modalPmsLiveCalc" style="font-size:11.5px; margin-top:8px; color:#8b5cf6; font-weight:700;"></div>
        </div>

        <div style="background:var(--primary-glow-subtle); border:1px solid var(--primary-glow); border-radius:10px; padding:12px 16px; font-size:12px; margin-bottom:16px; color:var(--text); display:flex; align-items:center; gap:10px;">
          <span style="font-size:18px;">💡</span>
          <div>
            <strong>Pricing Guide:</strong> 
            Mirror rate is flat across all thicknesses. 
            Clear glass varies: <strong>Thin</strong> (3.5, 4, 5, 6mm) vs <strong>Thick</strong> (8, 10, 12mm).
          </div>
        </div>
        <div class="table-container">
          <table style="min-width:700px;">
            <thead>
              <tr>
                <th class="center">Sr</th>
                <th>Item Description</th>
                <th class="center">MM</th>
                <th class="center">Dimensions (W x L)</th>
                <th class="num">Qty</th>
                <th class="num">SQMM</th>
                <th class="num">Billed Rate (₹)</th>
                <th class="center">Discussed Rate (₹)</th>
              </tr>
            </thead>
            <tbody id="modalItemsTbody"></tbody>
          </table>
        </div>
      </div>
      <div id="modalConfirmAssumedWrap" style="display:none; margin:0 24px 12px 24px; padding:10px 14px; border-radius:10px; background:var(--warning-bg); border:1px solid var(--warning-border); font-size:12px; color:var(--text);">
        <label style="display:flex; align-items:center; gap:8px; cursor:pointer; font-weight:700;">
          <input type="checkbox" id="modalConfirmAssumedChk">
          <span>Confirm unchanged assumed rates as my actual discussed rates (leave unchecked to keep <strong>Assumed Rate</strong> label until you edit later)</span>
        </label>
      </div>
      <div id="modalSaveStatus" style="display:none; margin:0 24px 12px 24px; padding:10px 14px; border-radius:10px; font-size:12.5px; font-weight:700;"></div>
      <div class="modal-footer">
        <button type="button" id="cancelRatesBtn" class="btn" style="background:var(--surface); color:var(--text);" onclick="closeModal()">← Back / Close</button>
        <button type="button" id="saveRatesBtn" class="btn btn-download" onclick="saveAgreedRates()">💾 Save Rates & Update Ledger</button>
      </div>
    </div>
  </div>

  <script>
    /* __INITIAL_STATE_JSON__ */
    let appState = (typeof window !== 'undefined' && window.INITIAL_DATA) ? window.INITIAL_DATA : null;
    let currentInvoiceNo = null;

    function getCurrentUser() {
      return (appState && appState.current_user) ? appState.current_user : null;
    }

    function canEditRates() {
      const u = getCurrentUser();
      return !!(u && u.can_edit);
    }

    function isAdminUser() {
      const u = getCurrentUser();
      return !!(u && u.role === 'admin');
    }

    function isPlatformOwner() {
      const u = getCurrentUser();
      return !!(u && u.role === 'admin' && u.firm_id === 'mehta_impex' && u.is_platform_owner);
    }

    function getFirmMeta() {
      return (appState && appState.firm) ? appState.firm : { firm_id: 'mehta_impex', firm_name: 'Mehta Impex', accent_label: 'GGL ModiGuard®', fy_label: 'FY 2026–27' };
    }

    function escHtml(str) {
      return String(str || '').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;');
    }

    function safeGetStorage(key, def) {
      try {
        return localStorage.getItem(key) || def;
      } catch (e) {
        return def;
      }
    }

    function safeSetStorage(key, val) {
      try {
        localStorage.setItem(key, val);
      } catch (e) {}
    }

    function toggleTheme() {
      const html = document.documentElement;
      const current = html.getAttribute('data-theme');
      const target = current === 'dark' ? 'light' : 'dark';
      html.setAttribute('data-theme', target);
      safeSetStorage('ggl_theme', target);
      const icon = document.getElementById('theme-icon');
      const label = document.getElementById('theme-label');
      if (icon) icon.textContent = target === 'dark' ? '☀️' : '🌙';
      if (label) label.textContent = target === 'dark' ? 'Light Mode' : 'Dark Navy';
    }

    const savedTheme = safeGetStorage('ggl_theme', 'dark');
    document.documentElement.setAttribute('data-theme', savedTheme);
    window.addEventListener('DOMContentLoaded', () => {
      const icon = document.getElementById('theme-icon');
      const label = document.getElementById('theme-label');
      if (icon) icon.textContent = savedTheme === 'dark' ? '☀️' : '🌙';
      if (label) label.textContent = savedTheme === 'dark' ? 'Light Mode' : 'Dark Navy';
    });

    function showNetworkAlert(msg) {
      let el = document.getElementById('network-alert-banner');
      if (!el) {
        el = document.createElement('div');
        el.id = 'network-alert-banner';
        el.style.cssText = 'position:fixed; bottom:20px; right:20px; background:#EF4444; color:white; padding:12px 18px; border-radius:10px; font-size:13px; font-weight:700; z-index:9999; box-shadow:0 10px 25px rgba(0,0,0,0.4); display:flex; align-items:center; gap:10px;';
        document.body.appendChild(el);
      }
      el.innerHTML = `<span>⚠️ ${msg}</span> <button onclick="loadState(0)" style="background:white; color:#EF4444; border:none; padding:4px 10px; border-radius:6px; font-weight:800; cursor:pointer;">🔄 Retry</button> <button onclick="this.parentElement.remove()" style="background:transparent; border:none; color:white; font-size:16px; cursor:pointer;">&times;</button>`;
      el.style.display = 'flex';
    }

    function hideNetworkAlert() {
      const el = document.getElementById('network-alert-banner');
      if (el) el.style.display = 'none';
    }

    function showToast(ok, msg) {
      let el = document.getElementById('ggl-toast-banner');
      if (!el) {
        el = document.createElement('div');
        el.id = 'ggl-toast-banner';
        el.style.cssText = 'position:fixed; bottom:22px; right:22px; padding:13px 18px; border-radius:12px; font-size:13px; font-weight:700; z-index:9999; box-shadow:0 12px 28px rgba(0,0,0,0.45); display:flex; align-items:center; gap:10px; max-width:440px;';
        document.body.appendChild(el);
      }
      el.style.background = ok ? '#065F46' : '#991B1B';
      el.style.color = '#FFFFFF';
      el.style.border = ok ? '1px solid #34D399' : '1px solid #F87171';
      el.innerHTML = `<span>${escHtml(msg)}</span><button type="button" onclick="this.parentElement.style.display='none'" style="background:transparent;border:none;color:white;font-size:16px;cursor:pointer;margin-left:auto;">&times;</button>`;
      el.style.display = 'flex';
      if (window._gglToastTimer) clearTimeout(window._gglToastTimer);
      window._gglToastTimer = setTimeout(() => { el.style.display = 'none'; }, ok ? 5500 : 8000);
    }

    let currentFy = '2026-27';
    function getActiveFy() {
      return (appState && appState.fy) ? appState.fy : (currentFy || '2026-27');
    }

    async function switchFy(newFy) {
      if (!newFy) return;
      currentFy = newFy;
      try { localStorage.setItem('ggl_active_fy_' + getFirmMeta().firm_id, newFy); } catch(e) {}
      await loadState(0, true, newFy);
      showToast(true, `📅 Switched dashboard to ${appState && appState.fy_label ? appState.fy_label : newFy}`);
    }

    async function promptAddFy() {
      const fyInput = prompt('Enter Financial Year to open (e.g. 2027-28 or 2025-26):', '2027-28');
      if (!fyInput) return;
      try {
        const res = await fetch('/api/firms/add-fy', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ fy: fyInput.trim() })
        });
        if (res.status === 401) { window.location.href = '/login'; return; }
        const data = await res.json();
        if (data.success) {
          await switchFy(data.fy);
        } else {
          showToast(false, '❌ ' + (data.error || 'Could not add Financial Year'));
        }
      } catch (e) {
        showToast(false, 'Network error: ' + e);
      }
    }

    let isFetchingState = false;
    async function loadState(retryCount = 0, force = false, fyOverride = null) {
      if (isFetchingState && !force) return;
      isFetchingState = true;
      const targetFy = fyOverride || getActiveFy();
      try {
        const controller = new AbortController();
        const timeoutId = setTimeout(() => controller.abort(), 12000);
        const res = await fetch(`/api/state?fy=${encodeURIComponent(targetFy)}`, { signal: controller.signal, cache: 'no-store' });
        clearTimeout(timeoutId);
        if (res.status === 401) {
          window.location.href = '/login';
          return;
        }
        if (!res.ok) throw new Error('HTTP ' + res.status);
        appState = await res.json();
        hideNetworkAlert();
        renderDashboard();
      } catch (e) {
        console.warn('loadState notice:', e);
        if (retryCount < 2) {
          setTimeout(() => {
            isFetchingState = false;
            loadState(retryCount + 1, force);
          }, 1500);
          return;
        }
        if (!appState) {
          showNetworkAlert('Unable to load latest records. Click to retry.');
        }
      } finally {
        isFetchingState = false;
      }
    }

    // Keepalive ping every 25 seconds to keep Cloudflare tunnel & connection warm
    if (typeof setInterval === 'function') {
      setInterval(() => {
        fetch('/api/health').catch(() => {});
      }, 25000);
    }

    function fmt(num) {
      if (num === null || num === undefined) return '-';
      return '₹' + Number(num).toLocaleString('en-IN', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
    }
    function fmtQty(num) {
      if (num === null || num === undefined) return '-';
      return Number(num).toLocaleString('en-IN', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
    }

    function pdfLink(docNo, label, extraClass = '') {
      if (!docNo || docNo === '-' || docNo === 'None') return '-';
      const cleanDoc = String(docNo).trim();
      const display = label || cleanDoc;
      return `<a href="/api/view-pdf?doc=${encodeURIComponent(cleanDoc)}" target="_blank" class="pdf-pill ${extraClass}" title="Click to view original PDF: ${cleanDoc}">📄 ${display}</a>`;
    }

    function renderDashboard() {
      if (!appState) return;

      // 0. Firm Branding & RBAC User Context / Permissions UI
      const user = getCurrentUser();
      const firm = getFirmMeta();
      const firmName = firm.firm_name || 'Your Firm';
      const canEdit = canEditRates();
      const isAdmin = isAdminUser();
      const isOwner = isPlatformOwner();

      document.title = `GGL-Recon | ${firmName} — Rate Difference & Ledger Audit`;
      const fBrandEl = document.getElementById('firm-brand-name');
      const fAccentEl = document.getElementById('firm-accent-pill');
      const fCustEl = document.getElementById('firm-cust-pill');
      const fFySel = document.getElementById('fy-selector');
      const btnAddFy = document.getElementById('btn-add-fy');
      const backupPill = document.getElementById('backup-status-pill');
      const fLedgerSub = document.getElementById('kpi-ledger-firm-sub');
      const activeFy = appState.fy || '2026-27';
      currentFy = activeFy;
      const fyDisplay = appState.fy_label || firm.fy_label || 'FY 2026–27';
      const activeFys = (firm.active_fys && firm.active_fys.length) ? firm.active_fys : [activeFy];

      if (fBrandEl) fBrandEl.textContent = firmName;
      if (fAccentEl) fAccentEl.textContent = firm.accent_label || 'GGL ModiGuard®';
      if (fCustEl) {
        if (firm.customer_no) {
          fCustEl.style.display = 'inline-flex';
          fCustEl.textContent = `🔒 GGL #${firm.customer_no}`;
          fCustEl.title = `PDF Lock Active: Only GGL PDFs for Customer No. ${firm.customer_no}${firm.gstin ? ' (GSTIN ' + firm.gstin + ')' : ''} are accepted.`;
        } else {
          fCustEl.style.display = 'none';
        }
      }
      if (fFySel) {
        fFySel.innerHTML = activeFys.map(fy => {
          const pts = fy.split('-');
          const lbl = pts.length === 2 ? `FY ${pts[0]}–${pts[1]}` : fy;
          return `<option value="${escHtml(fy)}" ${fy === activeFy ? 'selected' : ''}>${escHtml(lbl)}</option>`;
        }).join('');
      }
      if (btnAddFy) btnAddFy.style.display = canEdit ? 'inline-block' : 'none';
      if (backupPill) {
        const cs = appState.cloud_sync || {};
        if (cs.enabled) {
          const pend = cs.pending_count || 0;
          backupPill.textContent = pend > 0 ? `☁️ Cloud Retry (${pend})` : '☁️ Vault Synced';
          backupPill.title = cs.last_sync_at ? `Last cloud vault backup: ${cs.last_sync_at}` : 'Cloud vault backup active on every write';
        } else {
          backupPill.textContent = '💾 Local Snapshots';
          backupPill.title = 'Atomic rolling local snapshots saved on every write';
        }
      }
      const fyQuery = `?fy=${encodeURIComponent(activeFy)}`;
      ['hdr-btn-claim-pdf', 'ro-btn-claim-pdf', 'tab-btn-claim-pdf'].forEach(id => {
        const el = document.getElementById(id);
        if (el) el.href = '/api/download-claim-pdf' + fyQuery;
      });
      ['hdr-btn-excel', 'ro-btn-excel'].forEach(id => {
        const el = document.getElementById(id);
        if (el) el.href = '/api/download-excel' + fyQuery;
      });
      const ledViewBtn = document.getElementById('btn-view-ledger-pdf');
      if (ledViewBtn && appState.ledger_pdf_name) {
        ledViewBtn.href = `/api/view-pdf?doc=${encodeURIComponent(appState.ledger_pdf_name.replace('.pdf', ''))}`;
      }
      if (fLedgerSub) fLedgerSub.textContent = `Official closing credit in ${firmName}'s favor`;

      if (user) {
        const nameEl = document.getElementById('user-badge-name');
        const roleEl = document.getElementById('user-role-tag');
        const iconEl = document.getElementById('user-badge-icon');
        if (nameEl) nameEl.textContent = user.name || user.username;
        if (roleEl) {
          roleEl.textContent = (user.role || 'viewer').toUpperCase();
          roleEl.className = 'badge ' + (user.role === 'admin' ? 'badge-success' : (user.role === 'editor' ? 'badge-info' : 'badge-warning'));
        }
        if (iconEl) iconEl.textContent = user.role === 'admin' ? '🛡️' : (user.role === 'editor' ? '✏️' : '👁️');
        const manageFirmsBtn = document.getElementById('btn-manage-firms');
        if (manageFirmsBtn) manageFirmsBtn.style.display = isOwner ? 'inline-flex' : 'none';
        const firmsTabBtn = document.getElementById('tab-btn-firms');
        if (firmsTabBtn) firmsTabBtn.style.display = isOwner ? 'inline-flex' : 'none';
        if (!isOwner) {
          const firmsTab = document.getElementById('tab-firms');
          if (firmsTab) firmsTab.style.display = 'none';
          const firmsBody = document.getElementById('firms-tbody');
          if (firmsBody) firmsBody.innerHTML = '';
        }
        const manageBtn = document.getElementById('btn-manage-users');
        if (manageBtn) manageBtn.style.display = isAdmin ? 'inline-flex' : 'none';
        const auditBtn = document.getElementById('btn-audit-log');
        if (auditBtn) auditBtn.style.display = isAdmin ? 'inline-flex' : 'none';
        const usersTabBtn = document.getElementById('tab-btn-users');
        if (usersTabBtn) usersTabBtn.style.display = isAdmin ? 'inline-flex' : 'none';
        const auditTabBtn = document.getElementById('tab-btn-audit-log');
        if (auditTabBtn) auditTabBtn.style.display = isAdmin ? 'inline-flex' : 'none';
        if (!isAdmin) {
          const auditTab = document.getElementById('tab-audit-log');
          if (auditTab) auditTab.style.display = 'none';
          const auditBody = document.getElementById('audit-log-tbody');
          if (auditBody) auditBody.innerHTML = '';
        }

        const acctUser = document.getElementById('acct-username');
        const acctName = document.getElementById('acct-name');
        const acctBadge = document.getElementById('acct-role-badge');
        const acctDesc = document.getElementById('acct-role-desc');
        if (acctUser) acctUser.textContent = user.username;
        if (acctName) acctName.textContent = user.name || user.username;
        if (acctBadge) {
          acctBadge.textContent = user.role_label || (user.role || '').toUpperCase();
          acctBadge.className = 'badge ' + (user.role === 'admin' ? 'badge-success' : (user.role === 'editor' ? 'badge-info' : 'badge-warning'));
        }
        if (acctDesc) {
          acctDesc.textContent = (appState.roles && appState.roles[user.role] && appState.roles[user.role].description) || '';
        }
      }
      const uploadGrid = document.getElementById('upload-grid-wrap');
      const roBanner = document.getElementById('readonly-banner');
      const quickBar = document.getElementById('quick-edit-bar');
      if (uploadGrid) uploadGrid.style.display = canEdit ? 'block' : 'none';
      if (roBanner) roBanner.style.display = canEdit ? 'none' : 'flex';
      if (quickBar) quickBar.style.display = canEdit ? 'flex' : 'none';

      // 1. Monthly Summary & KPIs
      try {
        const m = appState.monthly || [];
        let totBilled = 0, totActual = 0, totDiff = 0, totSettled = 0;
        let tbody = '';
        m.forEach(e => {
          totBilled += e.billed_total;
          totActual += e.actual_total || 0;
          totDiff += e.overbilled_total || 0;
          totSettled += e.rd_settled_total || 0;
          
          let invIds = (e.invoices || []).map(i => pdfLink(i.invoice_no, '#' + i.invoice_no)).join(' ') || '-';
          let netDiff = e.month_net_diff || 0;
          let cumBal = e.cumulative_rd_balance || 0;
          
          // Month Net Cell Formatting
          let monthNetHtml = '';
          if (netDiff < -10) {
            monthNetHtml = `<span style="color:var(--success); font-weight:700;">+${fmt(Math.abs(netDiff))} (Extra Credit)</span>`;
          } else if (netDiff > 10) {
            monthNetHtml = `<span style="color:var(--danger); font-weight:700;">-${fmt(netDiff)} (Pending)</span>`;
          } else {
            monthNetHtml = `<span style="color:var(--success); font-weight:700;">₹0.00 (Settled)</span>`;
          }

          // Cumulative Balance Cell Formatting
          let cumBalHtml = '';
          if (cumBal < -10) {
            cumBalHtml = `<span style="color:var(--success); font-weight:800;">+${fmt(Math.abs(cumBal))} (Extra Credit)</span>`;
          } else if (cumBal > 10) {
            cumBalHtml = `<span style="color:var(--danger); font-weight:800;">-${fmt(cumBal)} (Pending)</span>`;
          } else {
            cumBalHtml = `<span style="color:var(--success); font-weight:800;">₹0.00 (Balanced)</span>`;
          }

          // Status Badge
          let stBadge = '';
          if (netDiff < -10) {
            stBadge = `<span class="badge badge-success">EXTRA CREDIT (Settles Prior)</span>`;
          } else if (Math.abs(netDiff) <= 10) {
            stBadge = `<span class="badge badge-success">100% SETTLED</span>`;
          } else if (cumBal <= 0) {
            stBadge = `<span class="badge badge-info">COVERED BY ADVANCE POOL</span>`;
          } else {
            stBadge = `<span class="badge badge-danger">PENDING CLAIM</span>`;
          }

          let feNote = (e.fe_received > 0) ? `<div style="font-size:9.5px; color:#F59E0B; font-weight:600; margin-top:2px;">+ ⛽ F&E: ${fmt(e.fe_received)}</div>` : '';
          let pmsNote = (e.pms_received > 0) ? `<div style="font-size:9.5px; color:#C084FC; font-weight:600; margin-top:2px;">+ 🥈 PMS: ${fmt(e.pms_received)}</div>` : '';
          let assumedNote = e.has_assumed_rates ? `<div style="font-size:9.5px; color:var(--warning); font-weight:700; margin-top:2px;">⚠️ Assumed Recent Rate</div>` : '';

          tbody += `<tr>
            <td class="bold">${e.month_key}</td>
            <td class="center mono" style="font-size:11px;">${invIds}</td>
            <td class="num bold">${fmtQty(e.total_sqmm)}</td>
            <td class="num">${fmt(e.billed_total)}</td>
            <td class="num">${fmt(e.actual_total)}${assumedNote}</td>
            <td class="num bold">${fmt(e.overbilled_total)}</td>
            <td class="num bold" style="color:var(--success)">${fmt(e.rd_settled_total)}${feNote}${pmsNote}</td>
            <td class="num bold">${monthNetHtml}</td>
            <td class="num bold">${cumBalHtml}</td>
            <td class="center">${stBadge}</td>
          </tr>`;
        });

        // Total Summary Row
        let netPosition = totSettled - totDiff;
        let netPosHtml = '';
        let netBadge = '';
        if (netPosition >= 10) {
          netPosHtml = `<span style="color:var(--success); font-weight:800;">+${fmt(netPosition)} (Extra Credit)</span>`;
          netBadge = `<span class="badge badge-success">NET EXTRA CREDIT</span>`;
        } else if (netPosition <= -10) {
          netPosHtml = `<span style="color:var(--danger); font-weight:800;">-${fmt(Math.abs(netPosition))} (Pending)</span>`;
          netBadge = `<span class="badge badge-danger">NET PENDING FROM GGL</span>`;
        } else {
          netPosHtml = `<span style="color:var(--success); font-weight:800;">₹0.00 (Balanced)</span>`;
          netBadge = `<span class="badge badge-success">100% SETTLED</span>`;
        }
        let totFe = m.reduce((a,b)=>a+(b.fe_received||0), 0);
        let totFeNote = (totFe > 0) ? `<div style="font-size:9.5px; color:#F59E0B; font-weight:600; margin-top:2px;">+ ⛽ F&E: ${fmt(totFe)}</div>` : '';
        tbody += `<tr style="background:var(--table-header); font-weight:800;">
          <td class="bold">TOTAL (FY 26-27)</td>
          <td class="center mono" style="font-size:11px;">All Dispatches</td>
          <td class="num bold">${fmtQty(m.reduce((a,b)=>a+b.total_sqmm, 0))}</td>
          <td class="num bold">${fmt(totBilled)}</td>
          <td class="num bold">${fmt(totActual)}</td>
          <td class="num bold">${fmt(totDiff)}</td>
          <td class="num bold" style="color:var(--success)">${fmt(totSettled)}${totFeNote}</td>
          <td class="num bold">${netPosHtml}</td>
          <td class="num bold">${netPosHtml}</td>
          <td class="center">${netBadge}</td>
        </tr>`;
        
        const mBody = document.getElementById('monthly-tbody');
        if (mBody) mBody.innerHTML = tbody;

        // KPI Cards
        if (document.getElementById('kpi-billed')) document.getElementById('kpi-billed').textContent = fmt(totBilled);
        if (document.getElementById('kpi-actual')) document.getElementById('kpi-actual').textContent = fmt(totActual);
        if (document.getElementById('kpi-overbilled')) document.getElementById('kpi-overbilled').textContent = fmt(totDiff);
        if (document.getElementById('kpi-settled')) document.getElementById('kpi-settled').textContent = fmt(totSettled);
        
        const netCardEl = document.getElementById('kpi-card-net');
        const netTagEl = document.getElementById('kpi-net-tag');
        if (netCardEl) {
          if (netPosition > 10) {
            netCardEl.className = 'kpi-card highlight';
            if (netTagEl) { netTagEl.textContent = 'Surplus Position'; netTagEl.style.color = 'var(--success)'; }
            document.getElementById('kpi-net-title').textContent = 'NET EXTRA CREDIT (FY 26-27)';
            document.getElementById('kpi-net-val').textContent = '+' + fmt(netPosition);
            document.getElementById('kpi-net-sub').textContent = 'GGL has credited more than overbilling';
          } else if (netPosition < -10) {
            netCardEl.className = 'kpi-card danger';
            if (netTagEl) { netTagEl.textContent = 'Claim Pending'; netTagEl.style.color = 'var(--danger)'; }
            document.getElementById('kpi-net-title').textContent = 'NET PENDING RATE DIFF';
            document.getElementById('kpi-net-val').textContent = '-' + fmt(Math.abs(netPosition));
            document.getElementById('kpi-net-sub').textContent = 'Pending rate difference receivable from GGL';
          } else {
            netCardEl.className = 'kpi-card highlight';
            if (netTagEl) { netTagEl.textContent = 'Settled Position'; netTagEl.style.color = 'var(--success)'; }
            document.getElementById('kpi-net-title').textContent = 'NET RATE DIFF (BALANCED)';
            document.getElementById('kpi-net-val').textContent = fmt(0);
            document.getElementById('kpi-net-sub').textContent = '100% Settled across FY 26-27';
          }
        }

        // Dynamic Tonnage KPIs
        const ton = appState.tonnage || { items: [], qtr_total: 0, annual_total: 0, total_tonnage: 0 };
        if (document.getElementById('kpi-qtr-ard')) document.getElementById('kpi-qtr-ard').textContent = fmt(ton.qtr_total);
        if (document.getElementById('kpi-qtr-sub')) document.getElementById('kpi-qtr-sub').textContent = `${ton.items.length} Quarterly Tonnage CNs credited in FY 26–27`;
        if (document.getElementById('kpi-yearly-ard')) document.getElementById('kpi-yearly-ard').textContent = fmt(ton.annual_total);
        if (document.getElementById('kpi-tot-tonnage')) document.getElementById('kpi-tot-tonnage').textContent = fmt(ton.total_tonnage);

        // Dynamic Audit Banner & GGL Statement Closing Balance
        const audit = appState.audit || {};
        const missingInvs = audit.missing_invs || [];
        const totalLedgerInvs = audit.total_ledger_invs || 0;
        const matchedInvs = audit.matched_invs || 0;
        const missingCns = audit.missing_cns || [];
        const totalLedgerCns = audit.total_ledger_cns || 0;
        const matchedCns = audit.matched_cns || 0;
        const unlistedInvs = audit.unlisted_invs || [];
        const unlistedCns = audit.unlisted_cns || [];
        const closingBal = (audit.closing_balance !== undefined) ? audit.closing_balance : (appState.ledger ? appState.ledger.closing_balance : 0);
        const closingBalText = (closingBal < 0 ? `-₹${Math.abs(closingBal).toLocaleString('en-IN', {minimumFractionDigits:2})} Cr` : `₹${Number(closingBal).toLocaleString('en-IN', {minimumFractionDigits:2})} Dr`);

        const bannerEl = document.getElementById('audit-banner');
        const headlineEl = document.getElementById('audit-headline');
        const subtextEl = document.getElementById('audit-subtext');
        const totalInvsEl = document.getElementById('audit-total-invs');
        const totalCnsEl = document.getElementById('audit-total-cns');
        const closingBalEl = document.getElementById('audit-closing-bal');
        const kpiLedgerBalEl = document.getElementById('kpi-ledger-bal');

        if (closingBalEl) closingBalEl.textContent = closingBalText;
        if (kpiLedgerBalEl) kpiLedgerBalEl.textContent = closingBalText;

        const safety = appState.safety || {};
        const safetyValEl = document.getElementById('audit-safety-val');
        const invCountTotal = Object.keys(appState.invoices || {}).length;
        const cnCountTotal = Object.keys(appState.credit_notes || {}).length;
        if (safetyValEl) {
          const totChk = safety.total_checks || 0;
          const passChk = safety.passed_checks || 0;
          if (!audit.has_ledger && invCountTotal === 0 && cnCountTotal === 0) {
            safetyValEl.textContent = 'READY';
            safetyValEl.style.color = 'var(--primary)';
          } else {
            safetyValEl.textContent = `${passChk} / ${totChk} PASSED`;
            safetyValEl.style.color = (safety.status === 'PASSED') ? 'var(--success)' : 'var(--danger)';
          }
        }

        if (totalInvsEl) {
          totalInvsEl.innerHTML = `<span style="color:${missingInvs.length > 0 ? 'var(--danger)' : 'var(--success)'}">${matchedInvs} / ${totalLedgerInvs}</span>`;
        }
        if (totalCnsEl) {
          totalCnsEl.innerHTML = `<span style="color:${missingCns.length > 0 ? 'var(--danger)' : 'var(--success)'}">${matchedCns} / ${totalLedgerCns}</span>`;
        }

        const unlistedParts = [];
        if (unlistedInvs.length > 0) unlistedParts.push(`${unlistedInvs.length} Invoice(s): ${unlistedInvs.map(u => '#' + escHtml(u.doc_no)).join(', ')}`);
        if (unlistedCns.length > 0) unlistedParts.push(`${unlistedCns.length} Credit Note(s): ${unlistedCns.map(u => '#' + escHtml(u.doc_no)).join(', ')}`);

        if (!audit.has_ledger && invCountTotal === 0 && cnCountTotal === 0) {
          if (bannerEl) {
            bannerEl.style.borderLeftColor = 'var(--primary)';
            bannerEl.style.background = 'var(--card-bg)';
          }
          if (headlineEl) headlineEl.innerHTML = `<span>🛡️ ${escHtml(firmName)} Workspace Ready — Upload Your First GGL PDF</span>`;
          if (subtextEl) subtextEl.textContent = `This isolated workspace has no records yet. Upload a GGL Tax Invoice, Credit Note, or Official Statement above to start automatic rate difference reconciliation.`;
        } else if (missingInvs.length > 0 || missingCns.length > 0) {
          if (bannerEl) {
            bannerEl.style.borderLeftColor = 'var(--danger)';
            bannerEl.style.background = 'linear-gradient(180deg, var(--card-bg), var(--danger-bg))';
          }
          const titleParts = [];
          if (missingInvs.length > 0) titleParts.push(`${missingInvs.length} Invoice(s)`);
          if (missingCns.length > 0) titleParts.push(`${missingCns.length} Credit Note(s)`);
          if (headlineEl) headlineEl.innerHTML = `<span style="color:var(--danger)">⚠️ ACTION REQUIRED: ${titleParts.join(' &amp; ')} in GGL Statement Missing from Database</span>`;

          const detailParts = [];
          if (missingInvs.length > 0) {
            const invList = missingInvs.map(m => `#${escHtml(m.doc_no)} (${fmt(m.dr)})`).join(', ');
            detailParts.push(`<strong>Invoices (${missingInvs.length}):</strong> ${invList}`);
          }
          if (missingCns.length > 0) {
            const cnList = missingCns.map(m => `#${escHtml(m.doc_no)} (${fmt(m.cr)})`).join(', ');
            detailParts.push(`<strong>Credit Notes (${missingCns.length}):</strong> ${cnList}`);
          }
          const extraUnlistedHtml = unlistedParts.length > 0
            ? ` &nbsp;|&nbsp; <span style="color:var(--warning); font-weight:700;">Latest Ledger Missing for: ${unlistedParts.join('; ')}</span>`
            : '';
          if (subtextEl) subtextEl.innerHTML = `Your uploaded GGL Statement has pending PDFs not yet uploaded to the database — ${detailParts.join(' &nbsp;|&nbsp; ')}. Please upload these PDFs.${extraUnlistedHtml}`;
        } else if (unlistedInvs.length > 0 || unlistedCns.length > 0) {
          if (bannerEl) {
            bannerEl.style.borderLeftColor = 'var(--warning)';
            bannerEl.style.background = 'linear-gradient(180deg, var(--card-bg), var(--warning-bg))';
          }
          const uTitleParts = [];
          if (unlistedInvs.length > 0) uTitleParts.push(`${unlistedInvs.length} Invoice(s)`);
          if (unlistedCns.length > 0) uTitleParts.push(`${unlistedCns.length} Credit Note(s)`);
          if (headlineEl) headlineEl.innerHTML = `<span style="color:var(--warning)">⏳ LATEST LEDGER MISSING: ${uTitleParts.join(' &amp; ')} Uploaded After Current Statement</span>`;
          if (subtextEl) subtextEl.innerHTML = `Calculated &amp; saved in dashboard, but not in the current GGL Statement yet — <strong>${unlistedParts.join(' &nbsp;|&nbsp; ')}</strong>. Please upload the latest GGL Statement PDF when available.`;
        } else {
          if (bannerEl) {
            bannerEl.style.borderLeftColor = 'var(--success)';
            bannerEl.style.background = 'var(--card-bg)';
          }
          if (headlineEl) headlineEl.innerHTML = `<span>100% Double-Checked Safety Audit Passed — All Calculations Verified</span>`;
          if (subtextEl) {
            subtextEl.textContent = (firm.firm_id === 'mehta_impex')
              ? `Zero duplicate CN allocations. F&E CN #3242 strictly in May (#1303). F&E CN #6041 strictly in June (#2138). All ${totalLedgerInvs} Invoices & ${totalLedgerCns} Credit Notes in GGL Ledger verified.`
              : `Zero duplicate CN allocations. All ${totalLedgerInvs} Invoices & ${totalLedgerCns} Credit Notes in ${firmName}'s GGL Ledger verified.`;
          }
        }
      } catch (errMonthly) {
        console.error('Error in renderDashboard monthly:', errMonthly);
      }

      // 2. Bill-wise Dispatches & Line Items
      try {
        const auditForInvTab = appState.audit || {};
        const unlistedInvSet = new Set((auditForInvTab.unlisted_invs || []).map(u => String(u.doc_no)));
        const unlistedCnSet = new Set((auditForInvTab.unlisted_cns || []).map(u => String(u.doc_no)));
        let sortedInvs = Object.values(appState.invoices || {}).sort((a,b) => (b.invoice_date || '').localeCompare(a.invoice_date || ''));
        let quickBtns = '';
        if (canEdit) {
          sortedInvs.forEach(inv => {
            let mLabel = inv.month_key || '';
            quickBtns += `<button class="quick-chip" onclick="openRateModal('${inv.invoice_no}')">✏️ ${mLabel}: #${inv.invoice_no}</button>`;
          });
        }
        const quickEl = document.getElementById('quick-inv-buttons');
        if (quickEl) quickEl.innerHTML = quickBtns;

        let invTbody = '';
        sortedInvs.forEach(inv => {
          let matchedCNsList = Object.values(appState.credit_notes || {}).filter(c => {
            // Strict invoice reference binding: if CN references an invoice, it MUST match only that invoice!
            if (c.ref_invoice) {
              return inv.invoice_no && (inv.invoice_no.includes(c.ref_invoice) || c.ref_invoice.includes(inv.invoice_no));
            }
            // Surcharges (F&E and PMS) must never match unreferenced dispatches
            if (c.cn_type === 'FE_ADJ' || c.cn_type === 'PMS_RET') {
              return false;
            }
            return c.target_month === inv.month_key && ['RD', 'ARD'].includes(c.cn_type);
          });
          let matchedCNsHtml = matchedCNsList.map(c => {
            let isFe = c.cn_type === 'FE_ADJ' || (c.desc || '').includes('F&E') || (c.desc || '').includes('EDIFF');
            let isPms = c.cn_type === 'PMS_RET' || (c.desc || '').includes('PMS');
            let cnLink = '';
            if (isFe) {
              cnLink = pdfLink(c.cn_no, `⛽ F&E: #${c.cn_no} (${fmt(c.total_amount)})`, 'pdf-pill-fe');
            } else if (isPms) {
              cnLink = pdfLink(c.cn_no, `🥈 PMS: #${c.cn_no} (${fmt(c.total_amount)})`, 'pdf-pill-pms');
            } else {
              cnLink = pdfLink(c.cn_no, `#${c.cn_no} (${fmt(c.total_amount)})`, 'pdf-pill-cn');
            }
            const cnLedgerMiss = unlistedCnSet.has(String(c.cn_no))
              ? ' <span class="badge badge-warning" style="font-size:9px; border:1px solid var(--warning);">Latest Ledger Missing</span>'
              : '';
            return cnLink + cnLedgerMiss;
          }).join(' ') || '-';
          
          let itemTypes = (inv.items || []).map(i => `${i.mm}mm ${i.item_type}`).filter((v,i,a)=>a.indexOf(v)===i).join(', ');

          let feBilled = inv.fe || 0;
          let feRateBilled = (inv.fe_rate_billed !== undefined && inv.fe_rate_billed !== null) ? inv.fe_rate_billed : (inv.total_sqmm > 0 ? (feBilled / inv.total_sqmm) : 0);
          let feDisplay = '';
          if (inv.fe_is_custom) {
            let aFeRate = (inv.agreed_fe_rate !== undefined && inv.agreed_fe_rate !== null) ? inv.agreed_fe_rate : (inv.agreed_fe / inv.total_sqmm);
            feDisplay = `<div>${fmt(feBilled)} <span style="font-size:10px; color:var(--text-muted);">(Billed: ₹${feRateBilled.toFixed(2)})</span></div>`;
            feDisplay += `<div style="font-size:10.5px; color:var(--warning); font-weight:700;">Discussed: ₹${aFeRate.toFixed(2)}/sqmm</div>`;
            if (inv.fe_cn_received > 0) {
              feDisplay += `<div style="font-size:10px; color:var(--success); font-weight:700;">⛽ CN: ${fmt(inv.fe_cn_received)} (Settled)</div>`;
            } else if (inv.fe_diff_gst > 0) {
              feDisplay += `<div style="font-size:10px; color:var(--danger); font-weight:700;">Awaiting F&E CN (${fmt(inv.fe_diff_gst)})</div>`;
            }
          } else {
            feDisplay = `<div>${fmt(feBilled)}</div><div style="font-size:10px; color:var(--text-muted);">₹${feRateBilled.toFixed(2)}/sqmm <span class="badge" style="padding:1px 5px; font-size:9px; background:var(--surface);">Default</span></div>`;
          }

          let pmsBilled = inv.pms || 0;
          let pmsDisplay = '-';
          if (pmsBilled > 0) {
            let pmsRateBilled = (inv.pms_rate_billed !== undefined && inv.pms_rate_billed !== null) ? inv.pms_rate_billed : (inv.total_sqmm > 0 ? (pmsBilled / inv.total_sqmm) : 0);
            if (inv.pms_is_custom) {
              let aPmsRate = (inv.agreed_pms_rate !== undefined && inv.agreed_pms_rate !== null) ? inv.agreed_pms_rate : (inv.agreed_pms / inv.total_sqmm);
              pmsDisplay = `<div>${fmt(pmsBilled)} <span style="font-size:10px; color:var(--text-muted);">(Billed: ₹${pmsRateBilled.toFixed(2)})</span></div>`;
              pmsDisplay += `<div style="font-size:10.5px; color:#8b5cf6; font-weight:700;">Discussed: ₹${aPmsRate.toFixed(2)}/sqmm</div>`;
              if (inv.pms_cn_received > 0) {
                pmsDisplay += `<div style="font-size:10px; color:var(--success); font-weight:700;">🥈 CN: ${fmt(inv.pms_cn_received)} (Settled)</div>`;
              } else if (inv.pms_diff_gst > 0) {
                pmsDisplay += `<div style="font-size:10px; color:var(--danger); font-weight:700;">Awaiting PMS CN (${fmt(inv.pms_diff_gst)})</div>`;
              }
            } else {
              pmsDisplay = `<div>${fmt(pmsBilled)}</div><div style="font-size:10px; color:var(--text-muted);">₹${pmsRateBilled.toFixed(2)}/sqmm <span class="badge" style="padding:1px 5px; font-size:9px; background:var(--surface);">Default</span></div>`;
            }
          }

          invTbody += `<tr>
            <td>${inv.invoice_date}</td>
            <td>
              ${pdfLink(inv.invoice_no, inv.invoice_no)}
              ${inv.rates_assumed ? '<span class="badge badge-warning" style="font-size:9.5px; margin-left:4px; border:1px solid var(--warning);" title="Calculated automatically using most recent confirmed discussed rate">Assumed Rate</span>' : ''}
              ${unlistedInvSet.has(String(inv.invoice_no)) ? '<span class="badge badge-warning" style="font-size:9.5px; margin-left:4px; border:1px solid var(--warning);">Latest Ledger Missing</span>' : ''}
              ${canEdit ? `<a href="javascript:void(0)" onclick="openRateModal('${inv.invoice_no}')" class="inv-link mono bold" style="margin-left:4px; font-size:12px;" title="Edit Discussed Rates & Surcharges">✏️</a>` : ''}
            </td>
            <td class="center">
              ${canEdit ? `<button class="btn btn-primary-sm" onclick="openRateModal('${inv.invoice_no}')">
                ✏️ Edit Discussed Rates
              </button>` : `<span class="badge badge-info">🔒 View Only</span>`}
            </td>
            <td><strong>${(inv.items || []).length} items:</strong> ${itemTypes}</td>
            <td class="num bold">${fmtQty(inv.total_sqmm)}</td>
            <td class="num">${feDisplay}</td>
            <td class="num">${pmsDisplay}</td>
            <td class="num">${fmt(inv.ins)}</td>
            <td class="num bold">${fmt(inv.total_amount)}</td>
            <td class="num">${fmt(inv.actual_total)}</td>
            <td class="num bold" style="color:var(--danger)">${fmt(inv.diff_overbilled)}</td>
            <td style="font-size:11px; max-width:280px;">${matchedCNsHtml}</td>
          </tr>`;

          // Sub-row displaying each line item with agreed rate and diff!
          let subItems = '';
          (inv.items || []).forEach(it => {
            let bRate = it.b_rate || 0;
            let aRate = it.agreed_rate || 0;
            let rateDiff = (bRate - aRate).toFixed(1);
            let itemOverbill = (it.actual_amount !== null && it.actual_amount !== undefined) ? (it.billed_amount - it.actual_amount).toFixed(2) : '-';
            let hasRateVal = (it.agreed_rate !== null && it.agreed_rate !== undefined);
            let isItemAssumed = it.rate_source === 'assumed';
            let rateTag = isItemAssumed ? ' <span class="badge badge-warning" style="font-size:9px; padding:1px 5px; border:1px solid var(--warning);">Assumed</span>' : '';

            subItems += `<tr>
              <td class="center">#${it.sr}</td>
              <td><strong>${it.desc}</strong></td>
              <td class="center bold">${it.mm}mm</td>
              <td class="center">${it.width} × ${it.length}</td>
              <td class="num">${it.qty}</td>
              <td class="num bold">${fmtQty(it.sqmm)}</td>
              <td class="num">${fmt(bRate)}</td>
              <td class="num bold" style="color:${isItemAssumed ? 'var(--warning)' : 'var(--primary)'}; font-size:13px;">${hasRateVal ? fmt(aRate) + rateTag : 'Not Set'}</td>
              <td class="num" style="color:var(--warning)">${hasRateVal ? '₹' + rateDiff + '/sqmm' : '-'}</td>
              <td class="num bold" style="color:var(--danger)">${hasRateVal ? fmt(itemOverbill) : '-'}</td>
            </tr>`;
          });

          invTbody += `<tr class="item-drawer-row">
            <td colspan="12">
              <div style="font-size:11px; font-weight:700; color:var(--text-muted); margin-bottom:6px; display:flex; justify-content:space-between; align-items:center;">
                <span>📦 Line Items Breakdown for Invoice #${inv.invoice_no}:</span>
                ${canEdit ? `<button class="btn btn-primary-sm" style="padding:3px 8px; font-size:10.5px;" onclick="openRateModal('${inv.invoice_no}')">✏️ Modify Rates</button>` : `<span style="font-size:10.5px; color:var(--text-dim);">🔒 Read-Only</span>`}
              </div>
              <table class="item-subtable">
                <thead>
                  <tr>
                    <th class="center">Sr</th>
                    <th>Description</th>
                    <th class="center">MM</th>
                    <th class="center">Dimensions</th>
                    <th class="num">Qty</th>
                    <th class="num">SQMM</th>
                    <th class="num">Billed List Rate</th>
                    <th class="num" style="color:var(--primary)">Agreed Discussed Rate</th>
                    <th class="num">Rate Diff</th>
                    <th class="num">Basic Overbilled</th>
                  </tr>
                </thead>
                <tbody>${subItems}</tbody>
              </table>
            </td>
          </tr>`;
        });
        const invEl = document.getElementById('invoices-tbody');
        if (invEl) invEl.innerHTML = invTbody;
      } catch (errInvs) {
        console.error('Error in renderDashboard invoices:', errInvs);
      }

      // 3. Cash Discount Table (Base X & Prompt Payment Tiered Calculation)
      try {
        const cdData = appState.cd_tracker || [];
        let cdTbody = '';
        let totBilled = 0, totRd = 0, totBaseX = 0, totElig = 0, totRcvd = 0, totShortfall = 0;

        cdData.forEach(c => {
          totBilled += c.inv_total || 0;
          totRd += c.rd_cn_amt || 0;
          totBaseX += c.base_x || 0;
          totElig += c.eligible_cd || 0;
          totRcvd += c.cd_received || 0;
          totShortfall += c.shortfall || 0;

          let invDisplay = pdfLink(c.inv_no, c.inv_no);
          let rdDisplay = c.rd_cn_no && c.rd_cn_no.startsWith('2026') ? pdfLink(c.rd_cn_no, '#' + c.rd_cn_no, 'pdf-pill-cn') : c.rd_cn_no;
          let cdCnDisplay = c.cd_cn_no && c.cd_cn_no.startsWith('2026') ? pdfLink(c.cd_cn_no, '#' + c.cd_cn_no, 'pdf-pill-cn') : c.cd_cn_no;

          let statusBadge = '';
          if (c.cd_received > 0 && c.shortfall <= 10) {
            statusBadge = `<span class="badge badge-success">100% SETTLED</span>`;
          } else if (c.cd_received > 0) {
            statusBadge = `<span class="badge badge-warning">SHORTFALL (${fmt(c.shortfall)})</span>`;
          } else {
            statusBadge = `<span class="badge badge-danger">PENDING CLAIM</span>`;
          }

          let rateColor = c.cd_rate_pct >= 3.0 ? 'var(--success)' : (c.cd_rate_pct >= 2.8 ? 'var(--warning)' : 'var(--danger)');

          cdTbody += `<tr>
            <td class="bold">${c.month_key}</td>
            <td class="bold mono">${invDisplay}</td>
            <td>${c.inv_date}</td>
            <td class="num">${fmt(c.inv_total)}</td>
            <td class="center bold mono">${rdDisplay}</td>
            <td class="num" style="color:var(--text-muted)">${fmt(c.rd_cn_amt)}</td>
            <td class="num bold" style="color:var(--primary); font-size:13px;">${fmt(c.base_x)}</td>
            <td>${c.pay_date}</td>
            <td style="font-size:11px;">${c.pay_ref}</td>
            <td class="center bold" style="font-size:11.5px;">${c.turnaround_label}</td>
            <td class="center bold" style="color:${rateColor}; font-size:13px;">${c.cd_rate_pct}%</td>
            <td class="num bold" style="color:var(--primary)">${fmt(c.eligible_cd)}</td>
            <td class="center bold mono">${cdCnDisplay}</td>
            <td class="num bold" style="color:var(--success)">${fmt(c.cd_received)}</td>
            <td class="num bold" style="color:var(--danger)">${fmt(c.shortfall)}</td>
            <td class="center">${statusBadge}</td>
          </tr>`;
        });

        // Total Summary Row
        cdTbody += `<tr style="background:var(--table-header); font-weight:800;">
          <td colspan="3" class="bold">TOTAL (FY 2026–27)</td>
          <td class="num bold">${fmt(totBilled)}</td>
          <td class="center">-</td>
          <td class="num bold" style="color:var(--text-muted)">${fmt(totRd)}</td>
          <td class="num bold" style="color:var(--primary); font-size:14px;">${fmt(totBaseX)}</td>
          <td colspan="4" class="center bold">Tiered Daily Benchmark</td>
          <td class="num bold" style="color:var(--primary); font-size:14px;">${fmt(totElig)}</td>
          <td class="center">-</td>
          <td class="num bold" style="color:var(--success); font-size:14px;">${fmt(totRcvd)}</td>
          <td class="num bold" style="color:var(--danger); font-size:14px;">${fmt(totShortfall)}</td>
          <td class="center"><span class="badge badge-warning">₹${totShortfall.toLocaleString('en-IN', {minimumFractionDigits:2})} PENDING</span></td>
        </tr>`;

        const cdEl = document.getElementById('cd-tbody');
        if (cdEl) cdEl.innerHTML = cdTbody;

        if (document.getElementById('kpi-tot-cd')) {
          document.getElementById('kpi-tot-cd').textContent = fmt(totRcvd);
        }
        if (document.getElementById('kpi-sub-cd')) {
          document.getElementById('kpi-sub-cd').textContent = `Eligible: ${fmt(totElig)} (${fmt(totShortfall)} Pending Claim)`;
        }
      } catch (errCd) {
        console.error('Error in renderDashboard cd:', errCd);
      }

      // 4. GGL Statement Ledger Table (FY 26-27)
      try {
        const audit = appState.audit || {};
        const missingInvs = audit.missing_invs || [];
        const totalLedgerInvs = audit.total_ledger_invs || 0;
        const missingCns = audit.missing_cns || [];
        const totalLedgerCns = audit.total_ledger_cns || 0;
        const unlistedInvs = audit.unlisted_invs || [];
        const unlistedCns = audit.unlisted_cns || [];
        const closingBal = (audit.closing_balance !== undefined) ? audit.closing_balance : (appState.ledger ? appState.ledger.closing_balance : 0);
        const closingBalText = (closingBal < 0 ? `-₹${Math.abs(closingBal).toLocaleString('en-IN', {minimumFractionDigits:2})} Cr` : `₹${Number(closingBal).toLocaleString('en-IN', {minimumFractionDigits:2})} Dr`);

        // Missing Documents (Invoices + CNs) alert box in Tab 5
        const missingBox = document.getElementById('ledger-missing-alert');
        const unlistedBox = document.getElementById('ledger-unlisted-alert');
        const matchedBox = document.getElementById('ledger-all-matched-banner');
        const missingTbody = document.getElementById('ledger-missing-tbody');
        const unlistedTbody = document.getElementById('ledger-unlisted-tbody');
        const missingCountEl = document.getElementById('ledger-missing-count');
        const missingTitleEl = document.getElementById('ledger-missing-title');
        const unlistedCountEl = document.getElementById('ledger-unlisted-count');
        const matchedMsgEl = document.getElementById('ledger-matched-msg');

        const missingDocs = [
          ...missingInvs.map(m => ({ ...m, _kind: 'INV', _amt: m.dr || 0 })),
          ...missingCns.map(m => ({ ...m, _kind: 'CNT', _amt: m.cr || 0 }))
        ];
        const unlistedDocs = [
          ...unlistedInvs.map(u => ({ ...u, _kind: 'INV' })),
          ...unlistedCns.map(u => ({ ...u, _kind: 'CNT' }))
        ].sort((a, b) => String(a.date || '').localeCompare(String(b.date || '')));

        if (missingDocs.length > 0) {
          if (missingBox) missingBox.style.display = 'block';
          const countBreakdown = [];
          if (missingInvs.length > 0) countBreakdown.push(`${missingInvs.length} Inv`);
          if (missingCns.length > 0) countBreakdown.push(`${missingCns.length} CN`);
          if (missingCountEl) missingCountEl.textContent = `${missingDocs.length} Missing (${countBreakdown.join(', ')})`;
          if (missingTitleEl) {
            const labelParts = [];
            if (missingInvs.length > 0) labelParts.push('Tax Invoices');
            if (missingCns.length > 0) labelParts.push('Credit Notes');
            missingTitleEl.textContent = `Action Required: ${labelParts.join(' & ')} in GGL Statement Missing from Database`;
          }
          let misRows = '';
          missingDocs.forEach(m => {
            const isInv = m._kind === 'INV';
            const typeBadge = isInv
              ? '<span class="badge" style="background:rgba(59,130,246,0.16); color:var(--accent); border:1px solid rgba(59,130,246,0.35);">TAX INVOICE</span>'
              : '<span class="badge badge-info">CREDIT NOTE</span>';
            const remarkText = m.remarks ? escHtml(m.remarks) : (isInv ? 'Tax Invoice (Debit)' : 'Credit Note');
            misRows += `<tr>
              <td>${escHtml(m.date)}</td>
              <td class="center">${typeBadge}</td>
              <td class="bold mono"><span class="badge badge-danger">Needs Upload</span> #${escHtml(m.doc_no)}</td>
              <td class="num bold" style="color:var(--danger)">${fmt(m._amt)}</td>
              <td>${remarkText}</td>
              <td class="center"><span class="badge badge-warning">Upload PDF</span></td>
            </tr>`;
          });
          if (missingTbody) missingTbody.innerHTML = misRows;
        } else {
          if (missingBox) missingBox.style.display = 'none';
        }

        if (unlistedDocs.length > 0) {
          if (unlistedBox) unlistedBox.style.display = 'block';
          const uBreakdown = [];
          if (unlistedInvs.length > 0) uBreakdown.push(`${unlistedInvs.length} Inv`);
          if (unlistedCns.length > 0) uBreakdown.push(`${unlistedCns.length} CN`);
          if (unlistedCountEl) unlistedCountEl.textContent = `${unlistedDocs.length} Latest Ledger Missing (${uBreakdown.join(', ')})`;
          let unlRows = '';
          unlistedDocs.forEach(u => {
            const isInv = u._kind === 'INV';
            const typeBadge = isInv
              ? '<span class="badge" style="background:rgba(59,130,246,0.16); color:var(--accent); border:1px solid rgba(59,130,246,0.35);">TAX INVOICE</span>'
              : '<span class="badge badge-info">CREDIT NOTE</span>';
            const docBadge = pdfLink(u.doc_no, u.doc_no, isInv ? '' : 'pdf-pill-cn');
            const detailText = isInv
              ? `${escHtml(u.month_key || '-')} • ${u.has_rates ? 'Rated & Calculated' : 'Billed Uploaded'}`
              : `${escHtml(u.cn_type || 'CN')} • ${escHtml(u.target_month || '-')}`;
            unlRows += `<tr>
              <td>${escHtml(u.date)}</td>
              <td class="center">${typeBadge}</td>
              <td class="bold mono">${docBadge} <span class="badge badge-warning" style="font-size:10px; margin-left:4px; border:1px solid var(--warning);">Latest Ledger Missing</span></td>
              <td class="num bold">${fmt(u.amount)}</td>
              <td>${detailText}</td>
              <td class="center"><span class="badge badge-warning" style="border:1px solid var(--warning);">Upload Latest Statement</span></td>
            </tr>`;
          });
          if (unlistedTbody) unlistedTbody.innerHTML = unlRows;
        } else {
          if (unlistedBox) unlistedBox.style.display = 'none';
        }

        if (missingDocs.length === 0 && unlistedDocs.length === 0) {
          if (matchedBox) matchedBox.style.display = 'flex';
          if (matchedMsgEl) matchedMsgEl.textContent = `100% Cross-Audited: All ${totalLedgerInvs} Invoices & ${totalLedgerCns} Credit Notes in GGL's Official Statement are present and verified in your database.`;
        } else {
          if (matchedBox) matchedBox.style.display = 'none';
        }

        const ledgerEntries = (appState.ledger && appState.ledger.entries) ? appState.ledger.entries : [];
        let legTbody = '';
        ledgerEntries.forEach(l => {
          let docHtml = escHtml(l.doc_no);
          if (['INV', 'CNT'].includes(l.type) && l.doc_no && l.doc_no !== '-') {
            const isPresent = l.type === 'INV'
              ? Boolean(appState.invoices && appState.invoices[l.doc_no])
              : Boolean(appState.credit_notes && appState.credit_notes[l.doc_no]);
            if (isPresent) {
              let pillClass = l.type === 'CNT' ? 'pdf-pill-cn' : '';
              docHtml = pdfLink(l.doc_no, l.doc_no, pillClass);
            } else {
              docHtml = `<span style="color:var(--danger); font-weight:700;">#${escHtml(l.doc_no)}</span> <span class="badge badge-danger" style="font-size:10px; margin-left:4px;">Missing PDF</span>`;
            }
          }
          legTbody += `<tr>
            <td class="center">${l.date}</td>
            <td class="center"><span class="badge" style="background:var(--surface);">${l.type}</span></td>
            <td class="bold mono">${docHtml}</td>
            <td class="num">${l.dr ? fmt(l.dr) : '-'}</td>
            <td class="num">${l.cr ? fmt(l.cr) : '-'}</td>
            <td class="num bold" style="color:${l.balance < 0 ? 'var(--success)' : 'var(--danger)'}">${fmt(l.balance)}</td>
            <td>${l.remarks}</td>
          </tr>`;
        });
        if (unlistedDocs.length > 0) {
          legTbody += `<tr style="background:var(--warning-bg);">
            <td colspan="7" class="bold" style="font-size:11.5px; color:var(--warning);">⏳ UPLOADED DOCUMENTS NOT YET IN THIS STATEMENT (LATEST LEDGER MISSING):</td>
          </tr>`;
          unlistedDocs.forEach(u => {
            const isInv = u._kind === 'INV';
            const docBadge = pdfLink(u.doc_no, u.doc_no, isInv ? '' : 'pdf-pill-cn');
            const dtDisp = (u.date && /^\d{4}-\d{2}-\d{2}$/.test(u.date))
              ? `${u.date.slice(8,10)}-${u.date.slice(5,7)}-${u.date.slice(0,4)}`
              : (u.date || '-');
            legTbody += `<tr style="background:rgba(245,158,11,0.06);">
              <td class="center">${escHtml(dtDisp)}</td>
              <td class="center"><span class="badge" style="background:var(--surface);">${u._kind}</span></td>
              <td class="bold mono">${docBadge} <span class="badge badge-warning" style="font-size:10px; margin-left:6px; border:1px solid var(--warning); padding:2px 7px;">Latest Ledger Missing</span></td>
              <td class="num">${isInv ? fmt(u.amount) : '-'}</td>
              <td class="num">${!isInv ? fmt(u.amount) : '-'}</td>
              <td class="num" style="color:var(--text-muted);">-</td>
              <td style="color:var(--warning); font-size:11.5px;">Calculated in dashboard — upload latest GGL Statement PDF to reconcile</td>
            </tr>`;
          });
        }
        const viewLegBtn = document.getElementById('btn-view-ledger-pdf');
        if (viewLegBtn) {
          viewLegBtn.style.display = audit.has_ledger ? 'inline-flex' : 'none';
        }
        legTbody += `<tr style="background:var(--success-bg); font-weight:800;">
          <td colspan="5" class="bold" style="font-size:13.5px; color:var(--success);">OFFICIAL CLOSING BALANCE IN GGL STATEMENT:</td>
          <td class="num bold" style="font-size:15px; color:var(--success);">${closingBalText}</td>
          <td style="color:var(--success);">${closingBal < 0 ? `Advance Credit (GGL Owes ${escHtml(firmName)})` : (closingBal === 0 ? 'Nil / Balanced' : 'Debit Balance')}</td>
        </tr>`;
        const legEl = document.getElementById('ledger-tbody');
        if (legEl) legEl.innerHTML = legTbody;
      } catch (errLedger) {
        console.error('Error in renderDashboard ledger:', errLedger);
      }

      // 5. Tonnage ARD Table (FY 2026–27 Only)
      try {
        const ton = appState.tonnage || { items: [], qtr_total: 0, annual_total: 0, total_tonnage: 0 };
        if (document.getElementById('ton-tab-qtr')) document.getElementById('ton-tab-qtr').textContent = fmt(ton.qtr_total);
        if (document.getElementById('ton-tab-annual')) document.getElementById('ton-tab-annual').textContent = fmt(ton.annual_total);
        if (document.getElementById('ton-tab-total')) document.getElementById('ton-tab-total').textContent = fmt(ton.total_tonnage);
        if (document.getElementById('ton-tab-desc')) {
          document.getElementById('ton-tab-desc').innerHTML = `In this financial year, <strong>${escHtml(firmName)}</strong> has received <strong>${ton.items.length} Quarterly ARD Credit Notes</strong> totaling <strong>${fmt(ton.qtr_total)}</strong> based on quarterly tonnage business with GGL. <strong>Annual ARD for FY 2026–27 has not been received yet</strong> (annual incentives are settled by GGL at year-end). These tonnage incentives are tracked in this dedicated section in your favor and are <strong>strictly separated</strong> from monthly invoice overbilling.`;
        }

        let tonTbody = '';
        (ton.items || []).forEach(t => {
          let docHtml = t.doc && t.doc.startsWith('2026') ? pdfLink(t.doc, t.doc, 'pdf-pill-cn') : t.doc;
          tonTbody += `<tr>
            <td class="bold">${t.scope}</td>
            <td class="center">${t.dt}</td>
            <td class="bold mono">${docHtml}</td>
            <td>${t.desc}</td>
            <td class="center bold">${t.ton}</td>
            <td class="center">${t.rate}</td>
            <td class="num bold" style="color:var(--success)">${fmt(t.amt)}</td>
            <td class="center"><span class="badge badge-success">${t.st}</span></td>
          </tr>`;
        });
        tonTbody += `<tr style="background:var(--table-stripe);">
          <td class="bold" style="color:var(--text-muted)">FY 2026–27 Annual</td>
          <td class="center">-</td>
          <td class="bold mono">-</td>
          <td style="color:var(--text-muted)">Annual Tonnage Incentive (Float & Mirror) — Not received yet / Finalized at year-end</td>
          <td class="center bold">-</td>
          <td class="center">Annual Incentive</td>
          <td class="num bold" style="color:var(--text-muted)">₹0.00</td>
          <td class="center"><span class="badge badge-warning">AWAITING YEAR-END</span></td>
        </tr>`;
        tonTbody += `<tr style="background:var(--table-header); font-weight:800;">
          <td colspan="6" class="bold">TOTAL TONNAGE INCENTIVES RECEIVED IN FY 2026–27:</td>
          <td class="num bold" style="color:var(--success); font-size:15px;">${fmt(ton.total_tonnage)}</td>
          <td class="center"><span class="badge badge-success">ALL CREDITED</span></td>
        </tr>`;
        const tonEl = document.getElementById('tonnage-tbody');
        if (tonEl) tonEl.innerHTML = tonTbody;
      } catch (errTon) {
        console.error('Error in renderDashboard tonnage:', errTon);
      }
    }

    function switchTab(tab, btn) {
      if ((tab === 'users' || tab === 'audit-log') && !isAdminUser()) {
        alert('Only Administrators can access Users & Audit Log.');
        return;
      }
      if (tab === 'firms' && !isPlatformOwner()) {
        alert('Only the Platform Owner can access SaaS Firms Manager.');
        return;
      }
      document.querySelectorAll('.tab-btn').forEach(b => b.classList.remove('active'));
      const tabBtnMap = {
        'monthly': 0, 'invoices': 1, 'cd': 2, 'tonnage': 3, 'ggl-ledger': 4, 'users': 5, 'audit-log': 6, 'firms': 7, 'account': 8
      };
      let target = btn;
      if (!target && typeof event !== 'undefined' && event && event.target) {
        const clickedTab = event.target.closest('.tab-btn');
        if (clickedTab) target = clickedTab;
      }
      if (target) {
        target.classList.add('active');
      } else {
        const allBtns = document.querySelectorAll('#main-tabs-nav .tab-btn');
        if (tabBtnMap[tab] !== undefined && allBtns[tabBtnMap[tab]]) {
          allBtns[tabBtnMap[tab]].classList.add('active');
        }
      }
      const tabMapEls = {
        'monthly': document.getElementById('tab-monthly'),
        'invoices': document.getElementById('tab-invoices'),
        'cd': document.getElementById('tab-cd'),
        'tonnage': document.getElementById('tab-tonnage'),
        'ggl-ledger': document.getElementById('tab-ggl-ledger'),
        'users': document.getElementById('tab-users'),
        'audit-log': document.getElementById('tab-audit-log'),
        'firms': document.getElementById('tab-firms'),
        'account': document.getElementById('tab-account')
      };
      
      Object.keys(tabMapEls).forEach(k => {
        const el = tabMapEls[k];
        if (el) {
          el.style.display = (k === tab) ? 'block' : 'none';
        }
      });

      if (tab === 'users') {
        const uMsg = document.getElementById('users-msg');
        if (uMsg) { uMsg.style.display = 'none'; uMsg.textContent = ''; }
        loadUsersTable();
      } else if (tab === 'audit-log') {
        loadAuditLogTable();
      } else if (tab === 'firms') {
        const fMsg = document.getElementById('firms-msg');
        if (fMsg) { fMsg.style.display = 'none'; fMsg.textContent = ''; }
        loadFirmsTable();
      } else if (tab === 'account') {
        const pMsg = document.getElementById('pwd-msg');
        if (pMsg) { pMsg.style.display = 'none'; pMsg.textContent = ''; }
      }
      if (!btn) {
        const nav = document.getElementById('main-tabs-nav');
        if (nav) nav.scrollIntoView({ behavior: 'auto', block: 'start' });
      }
    }

    function onUnifiedDragOver(e) {
      e.preventDefault();
      const card = document.getElementById('unified-upload-card');
      if (card) { card.style.borderColor = 'var(--primary)'; card.style.background = 'var(--primary-glow-subtle)'; }
    }
    function onUnifiedDragLeave(e) {
      const card = document.getElementById('unified-upload-card');
      if (card) { card.style.borderColor = ''; card.style.background = ''; }
    }
    function onUnifiedDrop(e) {
      e.preventDefault();
      onUnifiedDragLeave(e);
      if (!canEditRates()) {
        showToast(false, '🔒 Read-Only Access: Only Admin or Editor accounts can upload documents.');
        return;
      }
      const files = e.dataTransfer && e.dataTransfer.files;
      if (files && files.length > 0) {
        uploadFile({ files: [files[0]], value: '' }, '/api/upload-document');
      }
    }

    async function uploadFile(input, endpoint) {
      if (!canEditRates()) {
        alert('🔒 Read-Only Access: Only authorized Admin or Editor accounts can upload documents.');
        input.value = '';
        return;
      }
      if (!input.files || input.files.length === 0) return;
      const file = input.files[0];
      const formData = new FormData();
      formData.append('file', file);

      const chip = document.getElementById('unified-upload-chip');
      const origChip = chip ? chip.innerHTML : '';
      if (chip) chip.innerHTML = '⏳ Auto-Detecting &amp; Processing...';
      
      try {
        const targetEp = endpoint || '/api/upload-document';
        const uploadUrl = `${targetEp}${targetEp.includes('?') ? '&' : '?'}fy=${encodeURIComponent(getActiveFy())}`;
        const res = await fetch(uploadUrl, { method: 'POST', body: formData });
        if (res.status === 401) { window.location.href = '/login'; return; }
        const result = await res.json();
        if (result.success) {
          const syncSuffix = result.cloud_synced ? ' & Backed Up to Cloud ☁️' : '';
          const dtype = result.detected_type || (endpoint === '/api/upload-bill' ? 'bill' : (endpoint === '/api/upload-ledger' ? 'ledger' : 'cn'));
          if (dtype === 'bill' && result.invoice) {
            await loadState(0, true);
            openRateModal(result.invoice.invoice_no);
            const ledNote = result.in_ledger === false ? ' (Latest Ledger Missing — upload newer statement later)' : '';
            const rateNote = result.invoice.rates_assumed ? ' • auto-calculated with recent assumed rate' : '';
            showToast(true, `✅ Detected Tax Invoice #${result.invoice.invoice_no}${rateNote}${ledNote}${syncSuffix}`);
          } else if (dtype === 'ledger') {
            await loadState(0, true);
            showToast(true, `✅ Detected GGL Statement — ${result.message || 'updated'}${syncSuffix}`);
          } else if (result.credit_note) {
            await loadState(0, true);
            const ledNote = result.in_ledger === false ? ' (Latest Ledger Missing — upload newer statement later)' : '';
            showToast(true, `✅ Detected Credit Note #${result.credit_note.cn_no} (${result.credit_note.cn_type}) — calculated & reconciled${ledNote}${syncSuffix}`);
          } else {
            await loadState(0, true);
            showToast(true, `✅ Document uploaded & reconciled${syncSuffix}`);
          }
        } else {
          if (result.is_duplicate) {
            alert('⚠️ DUPLICATE DOCUMENT DETECTED & DECLINED:\\n\\n' + result.error);
          } else {
            alert('❌ Upload failed: ' + (result.error || 'Unknown error'));
          }
        }
      } catch (e) {
        alert('Upload error: ' + e);
      } finally {
        if (chip && origChip) chip.innerHTML = origChip;
      }
      input.value = '';
    }

    function onFeRateChange() {
      if (!currentInvoiceNo || !appState || !appState.invoices[currentInvoiceNo]) return;
      const inv = appState.invoices[currentInvoiceNo];
      const rateVal = parseFloat(document.getElementById('modalAgreedFeRate').value);
      if (!isNaN(rateVal) && inv.total_sqmm > 0) {
        const amt = Math.round(rateVal * inv.total_sqmm * 100) / 100;
        document.getElementById('modalAgreedFe').value = amt.toFixed(2);
      } else if (document.getElementById('modalAgreedFeRate').value.trim() === '') {
        document.getElementById('modalAgreedFe').value = '';
      }
      updateFeLiveCalc();
    }

    function onFeAmtChange() {
      if (!currentInvoiceNo || !appState || !appState.invoices[currentInvoiceNo]) return;
      const inv = appState.invoices[currentInvoiceNo];
      const amtVal = parseFloat(document.getElementById('modalAgreedFe').value);
      if (!isNaN(amtVal) && inv.total_sqmm > 0) {
        const rate = (amtVal / inv.total_sqmm).toFixed(4);
        document.getElementById('modalAgreedFeRate').value = parseFloat(rate);
      } else if (document.getElementById('modalAgreedFe').value.trim() === '') {
        document.getElementById('modalAgreedFeRate').value = '';
      }
      updateFeLiveCalc();
    }

    function resetFeToBilled() {
      if (!currentInvoiceNo || !appState || !appState.invoices[currentInvoiceNo]) return;
      const inv = appState.invoices[currentInvoiceNo];
      const feRateBilled = (inv.fe_rate_billed !== undefined && inv.fe_rate_billed !== null) ? inv.fe_rate_billed : (inv.total_sqmm > 0 ? (inv.fe / inv.total_sqmm) : 0);
      document.getElementById('modalAgreedFeRate').value = feRateBilled ? parseFloat(feRateBilled.toFixed(2)) : '';
      document.getElementById('modalAgreedFe').value = (inv.fe !== undefined && inv.fe !== null) ? inv.fe : '';
      updateFeLiveCalc();
    }

    function updateFeLiveCalc() {
      if (!currentInvoiceNo || !appState || !appState.invoices[currentInvoiceNo]) return;
      const inv = appState.invoices[currentInvoiceNo];
      const billedFe = inv.fe || 0;
      const amtInput = parseFloat(document.getElementById('modalAgreedFe').value);
      const calcEl = document.getElementById('modalFeLiveCalc');
      if (!calcEl) return;
      
      if (!isNaN(amtInput) && Math.abs(amtInput - billedFe) > 0.05) {
        const diffBase = billedFe - amtInput;
        const diffGst = diffBase * 1.18;
        const diffRate = (inv.total_sqmm > 0) ? (diffBase / inv.total_sqmm).toFixed(2) : '0.00';
        calcEl.innerHTML = `<span style="color:var(--warning); font-weight:700;">💡 Custom F&E Overcharge Reversal:</span> ₹${diffRate}/SQMM → Claim: <strong>₹${diffGst.toLocaleString('en-IN', {minimumFractionDigits:2, maximumFractionDigits:2})}</strong> (inc. 18% GST). <em>Audited separately from glass RD.</em>`;
      } else {
        calcEl.innerHTML = `<span class="badge" style="background:#f1f5f9; color:#475569; font-size:11px;">Default Rate from Invoice (Standard Billed Rate — No Surcharge Overcharge)</span>`;
      }
    }

    function onPmsRateChange() {
      if (!currentInvoiceNo || !appState || !appState.invoices[currentInvoiceNo]) return;
      const inv = appState.invoices[currentInvoiceNo];
      const rateVal = parseFloat(document.getElementById('modalAgreedPmsRate').value);
      if (!isNaN(rateVal) && inv.total_sqmm > 0) {
        const amt = Math.round(rateVal * inv.total_sqmm * 100) / 100;
        document.getElementById('modalAgreedPms').value = amt.toFixed(2);
      } else if (document.getElementById('modalAgreedPmsRate').value.trim() === '') {
        document.getElementById('modalAgreedPms').value = '';
      }
      updatePmsLiveCalc();
    }

    function onPmsAmtChange() {
      if (!currentInvoiceNo || !appState || !appState.invoices[currentInvoiceNo]) return;
      const inv = appState.invoices[currentInvoiceNo];
      const amtVal = parseFloat(document.getElementById('modalAgreedPms').value);
      if (!isNaN(amtVal) && inv.total_sqmm > 0) {
        const rate = (amtVal / inv.total_sqmm).toFixed(4);
        document.getElementById('modalAgreedPmsRate').value = parseFloat(rate);
      } else if (document.getElementById('modalAgreedPms').value.trim() === '') {
        document.getElementById('modalAgreedPmsRate').value = '';
      }
      updatePmsLiveCalc();
    }

    function resetPmsToBilled() {
      if (!currentInvoiceNo || !appState || !appState.invoices[currentInvoiceNo]) return;
      const inv = appState.invoices[currentInvoiceNo];
      const pmsRateBilled = (inv.pms_rate_billed !== undefined && inv.pms_rate_billed !== null) ? inv.pms_rate_billed : (inv.total_sqmm > 0 ? (inv.pms / inv.total_sqmm) : 0);
      document.getElementById('modalAgreedPmsRate').value = pmsRateBilled ? parseFloat(pmsRateBilled.toFixed(2)) : '';
      document.getElementById('modalAgreedPms').value = (inv.pms !== undefined && inv.pms !== null) ? inv.pms : '';
      updatePmsLiveCalc();
    }

    function updatePmsLiveCalc() {
      if (!currentInvoiceNo || !appState || !appState.invoices[currentInvoiceNo]) return;
      const inv = appState.invoices[currentInvoiceNo];
      const billedPms = inv.pms || 0;
      if (billedPms <= 0) return;
      const amtInput = parseFloat(document.getElementById('modalAgreedPms').value);
      const calcEl = document.getElementById('modalPmsLiveCalc');
      if (!calcEl) return;
      
      if (!isNaN(amtInput) && Math.abs(amtInput - billedPms) > 0.05) {
        const diffBase = billedPms - amtInput;
        const diffGst = diffBase * 1.18;
        const diffRate = (inv.total_sqmm > 0) ? (diffBase / inv.total_sqmm).toFixed(2) : '0.00';
        calcEl.innerHTML = `<span style="color:var(--warning); font-weight:700;">💡 Custom PMS Overcharge Reversal:</span> ₹${diffRate}/SQMM → Claim: <strong>₹${diffGst.toLocaleString('en-IN', {minimumFractionDigits:2, maximumFractionDigits:2})}</strong> (inc. 18% GST). <em>Audited separately from glass RD.</em>`;
      } else {
        calcEl.innerHTML = `<span class="badge" style="background:#f1f5f9; color:#475569; font-size:11px;">Default Rate from Invoice (Standard Billed Rate — No Surcharge Overcharge)</span>`;
      }
    }

    function openRateModal(invNo) {
      if (!canEditRates()) {
        alert('🔒 Read-Only Access: Only authorized Admin or Editor accounts can modify discussed rates.');
        return;
      }
      currentInvoiceNo = invNo;
      const inv = appState.invoices[invNo];
      if (!inv) return;
      
      document.getElementById('modalTitle').textContent = `✏️ Enter Discussed Rates & Surcharges for Invoice #${inv.invoice_no} (${inv.invoice_date})`;
      const assumedBanner = inv.rates_assumed
        ? `<div style="margin-top:8px; padding:7px 10px; border-radius:6px; background:var(--warning-bg); border:1px solid var(--warning-border); color:var(--warning); font-size:11.5px; font-weight:700;">💡 Pre-filled with your most recent discussed rates (Assumed). Edit any item to enter the actual discussed rate — clicking Save without changing a rate keeps its <strong>Assumed Rate</strong> label.</div>`
        : '';
      document.getElementById('modalInvSummary').innerHTML = `
        <strong>Total Bill Amount:</strong> ${fmt(inv.total_amount)} &nbsp;|&nbsp; 
        <strong>F&E:</strong> ${fmt(inv.fe)} &nbsp;|&nbsp; 
        <strong>PMS:</strong> ${fmt(inv.pms)} &nbsp;|&nbsp; 
        <strong>INS:</strong> ${fmt(inv.ins)} &nbsp;|&nbsp; 
        <strong>Total SQMM:</strong> ${fmtQty(inv.total_sqmm)}
        ${assumedBanner}
      `;

      // F&E Surcharge Display & Inputs
      const billedFe = inv.fe || 0;
      const feRateBilled = (inv.fe_rate_billed !== undefined && inv.fe_rate_billed !== null) ? inv.fe_rate_billed : (inv.total_sqmm > 0 ? (billedFe / inv.total_sqmm) : 0);
      document.getElementById('modalBilledFe').textContent = fmt(billedFe);
      document.getElementById('modalFeRateBilled').textContent = `(Billed: ₹${feRateBilled.toFixed(2)}/SQMM)`;
      
      let agreedFeRate = '';
      let agreedFeAmt = '';
      if (inv.fe_is_custom && inv.agreed_fe_rate !== undefined && inv.agreed_fe_rate !== null) {
        agreedFeRate = inv.agreed_fe_rate;
        agreedFeAmt = (inv.agreed_fe !== undefined && inv.agreed_fe !== null) ? inv.agreed_fe : '';
      } else {
        agreedFeRate = feRateBilled ? parseFloat(feRateBilled.toFixed(2)) : '';
        agreedFeAmt = (inv.fe !== undefined && inv.fe !== null) ? inv.fe : '';
      }
      document.getElementById('modalAgreedFeRate').value = agreedFeRate;
      document.getElementById('modalAgreedFe').value = agreedFeAmt;
      
      // Matching F&E CNs
      const feCns = Object.values(appState.credit_notes || {}).filter(c => {
        let matchesInv = Boolean(c.ref_invoice && inv.invoice_no && (inv.invoice_no.includes(c.ref_invoice) || c.ref_invoice.includes(inv.invoice_no)));
        let isFe = c.cn_type === 'FE_ADJ' || (c.desc || '').includes('F&E') || (c.desc || '').includes('EDIFF');
        return matchesInv && isFe;
      });
      if (feCns.length > 0) {
        document.getElementById('modalFeCnNote').innerHTML = feCns.map(c => 
          `<span class="badge badge-success" style="font-size:11px;">⛽ Refund CN #${c.cn_no} (${fmt(c.total_amount)}) Settled</span>`
        ).join(' ');
      } else {
        document.getElementById('modalFeCnNote').innerHTML = '';
      }
      updateFeLiveCalc();

      // PMS Surcharge Display & Inputs
      const billedPms = inv.pms || 0;
      const pmsSectionEl = document.getElementById('modalPmsSection');
      if (billedPms > 0) {
        if (pmsSectionEl) pmsSectionEl.style.display = 'block';
        const pmsRateBilled = (inv.pms_rate_billed !== undefined && inv.pms_rate_billed !== null) ? inv.pms_rate_billed : (inv.total_sqmm > 0 ? (billedPms / inv.total_sqmm) : 0);
        document.getElementById('modalBilledPms').textContent = fmt(billedPms);
        document.getElementById('modalPmsRateBilled').textContent = `(Billed: ₹${pmsRateBilled.toFixed(2)}/SQMM)`;
        
        let agreedPmsRate = '';
        let agreedPmsAmt = '';
        if (inv.pms_is_custom && inv.agreed_pms_rate !== undefined && inv.agreed_pms_rate !== null) {
          agreedPmsRate = inv.agreed_pms_rate;
          agreedPmsAmt = (inv.agreed_pms !== undefined && inv.agreed_pms !== null) ? inv.agreed_pms : '';
        } else {
          agreedPmsRate = pmsRateBilled ? parseFloat(pmsRateBilled.toFixed(2)) : '';
          agreedPmsAmt = (inv.pms !== undefined && inv.pms !== null) ? inv.pms : '';
        }
        document.getElementById('modalAgreedPmsRate').value = agreedPmsRate;
        document.getElementById('modalAgreedPms').value = agreedPmsAmt;

        const pmsCns = Object.values(appState.credit_notes || {}).filter(c => {
          let matchesInv = Boolean(c.ref_invoice && inv.invoice_no && (inv.invoice_no.includes(c.ref_invoice) || c.ref_invoice.includes(inv.invoice_no)));
          let isPms = c.cn_type === 'PMS_RET' || (c.desc || '').includes('PMS');
          return matchesInv && isPms;
        });
        if (pmsCns.length > 0) {
          document.getElementById('modalPmsCnNote').innerHTML = pmsCns.map(c => 
            `<span class="badge badge-success" style="font-size:11px;">🥈 Refund CN #${c.cn_no} (${fmt(c.total_amount)}) Settled</span>`
          ).join(' ');
        } else {
          document.getElementById('modalPmsCnNote').innerHTML = '';
        }
        updatePmsLiveCalc();
      } else {
        if (pmsSectionEl) pmsSectionEl.style.display = 'none';
      }

      let tbody = '';
      inv.items.forEach(it => {
        const rateVal = (it.agreed_rate !== null && it.agreed_rate !== undefined) ? it.agreed_rate : '';
        const srcTag = it.rate_source === 'assumed'
          ? `<div style="font-size:10px; color:var(--warning); font-weight:700; margin-top:3px;">Assumed (Recent Rate)</div>`
          : '';
        tbody += `<tr>
          <td class="center">#${it.sr}</td>
          <td><strong>${it.desc}</strong></td>
          <td class="center bold">${it.mm}mm</td>
          <td class="center">${it.width} × ${it.length}</td>
          <td class="num">${it.qty}</td>
          <td class="num bold">${fmtQty(it.sqmm)}</td>
          <td class="num" style="color:var(--text-muted)">${fmt(it.b_rate)}</td>
          <td class="center">
            <input type="number" step="0.5" class="rate-input" data-sr="${it.sr}" value="${rateVal}" placeholder="e.g. 95">
            ${srcTag}
          </td>
        </tr>`;
      });
      document.getElementById('modalItemsTbody').innerHTML = tbody;
      const confirmWrap = document.getElementById('modalConfirmAssumedWrap');
      const confirmChk = document.getElementById('modalConfirmAssumedChk');
      if (confirmChk) confirmChk.checked = false;
      if (confirmWrap) confirmWrap.style.display = inv.rates_assumed ? 'block' : 'none';
      const saveStatusEl = document.getElementById('modalSaveStatus');
      if (saveStatusEl) { saveStatusEl.style.display = 'none'; saveStatusEl.textContent = ''; }
      const saveBtn = document.getElementById('saveRatesBtn');
      if (saveBtn) { saveBtn.disabled = false; saveBtn.innerHTML = '💾 Save Rates & Update Ledger'; }
      document.getElementById('rateModal').style.display = 'flex';
      
      // Auto-focus first input and support Enter-to-save
      setTimeout(() => {
        document.querySelectorAll('#rateModal input.rate-input').forEach(inp => {
          inp.onkeydown = (ev) => {
            if (ev.key === 'Enter') {
              ev.preventDefault();
              saveAgreedRates();
            }
          };
        });
        const first = document.querySelector('#modalItemsTbody input.rate-input');
        if (first) first.focus();
      }, 60);
    }

    function closeModal() {
      document.getElementById('rateModal').style.display = 'none';
      currentInvoiceNo = null;
    }

    function showModalStatus(ok, txt) {
      const el = document.getElementById('modalSaveStatus');
      if (!el) return;
      el.style.display = 'block';
      el.style.background = ok ? 'rgba(16,185,129,0.16)' : 'rgba(239,68,68,0.16)';
      el.style.color = ok ? 'var(--success)' : 'var(--danger)';
      el.style.border = ok ? '1px solid rgba(52,211,153,0.4)' : '1px solid rgba(248,113,113,0.4)';
      el.textContent = txt;
    }

    async function saveAgreedRates() {
      if (!canEditRates()) {
        alert('🔒 Read-Only Access: You do not have permission to save rates.');
        return;
      }
      if (!currentInvoiceNo) return;
      const saveBtn = document.getElementById('saveRatesBtn');
      if (saveBtn && saveBtn.disabled) return;

      const inv = appState.invoices[currentInvoiceNo];
      const inputs = document.querySelectorAll('#modalItemsTbody input.rate-input');
      const rates = {};
      for (const inp of inputs) {
        const sr = inp.dataset.sr;
        const raw = inp.value.trim();
        if (raw === '') {
          rates[sr] = null;
        } else {
          const val = parseFloat(raw);
          if (!Number.isFinite(val) || val < 0) {
            showModalStatus(false, `⚠️ Invalid rate for item #${sr}. Please enter a valid positive number.`);
            return;
          }
          rates[sr] = val;
        }
      }

      const agreedFeRateVal = document.getElementById('modalAgreedFeRate').value.trim();
      let agreed_fe_rate = agreedFeRateVal === '' ? null : parseFloat(agreedFeRateVal);
      if (agreedFeRateVal !== '' && !Number.isFinite(agreed_fe_rate)) agreed_fe_rate = null;

      const agreedFeVal = document.getElementById('modalAgreedFe').value.trim();
      let agreed_fe = agreedFeVal === '' ? null : parseFloat(agreedFeVal);
      if (agreedFeVal !== '' && !Number.isFinite(agreed_fe)) agreed_fe = null;

      const agreedPmsRateVal = document.getElementById('modalAgreedPmsRate').value.trim();
      let agreed_pms_rate = agreedPmsRateVal === '' ? null : parseFloat(agreedPmsRateVal);
      if (agreedPmsRateVal !== '' && !Number.isFinite(agreed_pms_rate)) agreed_pms_rate = null;

      const agreedPmsVal = document.getElementById('modalAgreedPms').value.trim();
      let agreed_pms = agreedPmsVal === '' ? null : parseFloat(agreedPmsVal);
      if (agreedPmsVal !== '' && !Number.isFinite(agreed_pms)) agreed_pms = null;

      // If user kept the default billed rate (within 0.006 rounding), clear custom so it stays default
      if (inv) {
        const feRateBilled = (inv.fe_rate_billed !== undefined && inv.fe_rate_billed !== null) ? inv.fe_rate_billed : (inv.total_sqmm > 0 ? (inv.fe / inv.total_sqmm) : 0);
        if (agreed_fe_rate !== null && Math.abs(agreed_fe_rate - feRateBilled) <= 0.006) {
          agreed_fe_rate = null;
          agreed_fe = null;
        }
        const pmsRateBilled = (inv.pms_rate_billed !== undefined && inv.pms_rate_billed !== null) ? inv.pms_rate_billed : (inv.total_sqmm > 0 ? (inv.pms / inv.total_sqmm) : 0);
        if (agreed_pms_rate !== null && Math.abs(agreed_pms_rate - pmsRateBilled) <= 0.006) {
          agreed_pms_rate = null;
          agreed_pms = null;
        }
      }

      if (saveBtn) {
        saveBtn.disabled = true;
        saveBtn.innerHTML = '⏳ Saving &amp; Syncing...';
      }
      showModalStatus(true, '⏳ Saving rates, recalculating ledger, and updating audit log...');

      const confirmChk = document.getElementById('modalConfirmAssumedChk');
      const confirm_unchanged = Boolean(confirmChk && confirmChk.checked);
      try {
        const res = await fetch('/api/save-rates', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({
            fy: getActiveFy(),
            invoice_no: currentInvoiceNo,
            rates,
            agreed_fe_rate,
            agreed_fe,
            agreed_pms_rate,
            agreed_pms,
            confirm_unchanged
          })
        });
        if (res.status === 401) { window.location.href = '/login'; return; }
        const ans = await res.json();
        if (ans.success) {
          const savedInv = currentInvoiceNo;
          if (ans.state) {
            appState = ans.state;
            renderDashboard();
          } else {
            await loadState(0, true);
          }
          closeModal();
          const syncSuffix = ans.cloud_synced ? ' & Backed Up to Cloud ☁️' : ' (Saved Locally 💾)';
          showToast(true, `✅ Invoice #${savedInv} rates saved${syncSuffix}`);
        } else {
          showModalStatus(false, '❌ Error saving rates: ' + (ans.error || 'Unknown error'));
        }
      } catch (e) {
        showModalStatus(false, '❌ Network error: ' + e);
      } finally {
        if (saveBtn) {
          saveBtn.disabled = false;
          saveBtn.innerHTML = '💾 Save Rates & Update Ledger';
        }
      }
    }

    async function logoutUser() {
      try {
        await fetch('/api/logout', { method: 'POST' });
      } catch (e) {}
      window.location.href = '/login';
    }

    async function submitPasswordChange() {
      const current_password = document.getElementById('pwdCurrent').value;
      const new_password = document.getElementById('pwdNew').value;
      const confirm = document.getElementById('pwdConfirm').value;
      const msg = document.getElementById('pwd-msg');
      const showMsg = (ok, txt) => {
        msg.style.display = 'block';
        msg.style.background = ok ? 'rgba(16,185,129,0.14)' : 'rgba(239,68,68,0.14)';
        msg.style.color = ok ? 'var(--success)' : 'var(--danger)';
        msg.style.border = ok ? '1px solid rgba(52,211,153,0.35)' : '1px solid rgba(248,113,113,0.35)';
        msg.textContent = txt;
      };
      if (!current_password || !new_password) {
        showMsg(false, 'Please enter both current and new password.');
        return;
      }
      if (new_password !== confirm) {
        showMsg(false, 'New password and confirmation do not match.');
        return;
      }
      try {
        const res = await fetch('/api/change-password', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ current_password, new_password })
        });
        if (res.status === 401) { window.location.href = '/login'; return; }
        const data = await res.json();
        if (data.success) {
          showMsg(true, '✅ ' + (data.message || 'Password updated successfully!'));
          ['pwdCurrent', 'pwdNew', 'pwdConfirm'].forEach(id => {
            const el = document.getElementById(id);
            if (el) el.value = '';
          });
        } else {
          showMsg(false, '❌ ' + (data.error || 'Failed to update password'));
        }
      } catch (e) {
        showMsg(false, 'Network error: ' + e);
      }
    }

    function showUsersMsg(ok, txt) {
      const msg = document.getElementById('users-msg');
      if (!msg) return;
      msg.style.display = 'block';
      msg.style.background = ok ? 'rgba(16,185,129,0.14)' : 'rgba(239,68,68,0.14)';
      msg.style.color = ok ? 'var(--success)' : 'var(--danger)';
      msg.style.border = ok ? '1px solid rgba(52,211,153,0.35)' : '1px solid rgba(248,113,113,0.35)';
      msg.textContent = txt;
    }

    async function loadUsersTable() {
      const tbody = document.getElementById('users-tbody');
      if (!tbody) return;
      try {
        const res = await fetch('/api/users');
        if (res.status === 401) { window.location.href = '/login'; return; }
        const data = await res.json();
        if (!data.success) {
          tbody.innerHTML = `<tr><td colspan="6" class="center" style="color:var(--danger);">${escHtml(data.error || 'Failed to load users')}</td></tr>`;
          return;
        }
        const me = getCurrentUser() ? getCurrentUser().username : '';
        let html = '';
        (data.users || []).forEach(u => {
          const isSelf = u.username === me;
          const lastLogin = u.last_login ? u.last_login.replace('T', ' ').slice(0, 16) : 'Never';
          html += `<tr>
            <td class="mono bold">${escHtml(u.username)} ${isSelf ? '<span class="badge badge-info" style="font-size:9px;">YOU</span>' : ''}</td>
            <td>
              <div>${escHtml(u.name || u.username)}</div>
              ${u.email ? `<div style="font-size:11px; color:var(--text-muted);">${escHtml(u.email)}</div>` : ''}
            </td>
            <td>
              <select class="rate-input" style="padding:4px 8px; width:130px; text-align:left;" onchange="updateUserRole('${escHtml(u.username)}', this.value)">
                <option value="admin" ${u.role === 'admin' ? 'selected' : ''}>🛡️ Admin</option>
                <option value="editor" ${u.role === 'editor' ? 'selected' : ''}>✏️ Editor</option>
                <option value="viewer" ${u.role === 'viewer' ? 'selected' : ''}>👁️ Viewer</option>
              </select>
            </td>
            <td class="center">
              <span class="badge ${u.active ? 'badge-success' : 'badge-danger'}">${u.active ? 'Active' : 'Disabled'}</span>
            </td>
            <td style="font-size:11.5px; color:var(--text-muted);">${escHtml(lastLogin)}</td>
            <td class="center" style="white-space:nowrap;">
              <button class="btn btn-primary-sm" style="padding:4px 8px; font-size:11px;" onclick="sendUserInviteLink('${escHtml(u.username)}')" title="Generate / Email One-Time Password Reset Link">🔗 Reset Link</button>
              <button class="btn btn-primary-sm" style="padding:4px 8px; font-size:11px; margin-left:4px;" onclick="resetUserPassword('${escHtml(u.username)}')" title="Set Password Directly">🔑 Set Pwd</button>
              ${!isSelf ? `<button class="btn btn-primary-sm" style="padding:4px 8px; font-size:11px; margin-left:4px;" onclick="toggleUserActive('${escHtml(u.username)}', ${!u.active})">${u.active ? '⏸ Disable' : '▶ Enable'}</button>` : ''}
              ${!isSelf ? `<button class="btn btn-primary-sm" style="padding:4px 8px; font-size:11px; margin-left:4px; border-color:rgba(248,113,113,0.4); color:var(--danger);" onclick="deleteUserAccount('${escHtml(u.username)}')">🗑</button>` : ''}
            </td>
          </tr>`;
        });
        tbody.innerHTML = html || '<tr><td colspan="6" class="center">No users found</td></tr>';
      } catch (e) {
        tbody.innerHTML = `<tr><td colspan="6" class="center" style="color:var(--danger);">Error loading users</td></tr>`;
      }
    }

    async function sendUserInviteLink(username) {
      try {
        const res = await fetch('/api/users/invite-link', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ username })
        });
        if (res.status === 401) { window.location.href = '/login'; return; }
        const data = await res.json();
        if (data.success) {
          const emNote = data.emailed ? ' (also emailed automatically)' : ' (copy link below to share)';
          showUsersMsg(true, `🔗 One-time password link for '${username}'${emNote}: ${data.reset_url}`);
          if (navigator.clipboard && navigator.clipboard.writeText) {
            navigator.clipboard.writeText(data.reset_url).catch(() => {});
          }
        } else {
          showUsersMsg(false, '❌ ' + (data.error || 'Could not create link'));
        }
      } catch (e) {
        showUsersMsg(false, 'Network error: ' + e);
      }
    }

    async function createUserAccount() {
      const username = document.getElementById('newUsername').value.trim();
      const name = document.getElementById('newDisplayName').value.trim();
      const email = document.getElementById('newUserEmail') ? document.getElementById('newUserEmail').value.trim() : '';
      const role = document.getElementById('newUserRole').value;
      const password = document.getElementById('newUserPwd').value;
      if (!username || (!password && !email)) {
        showUsersMsg(false, 'Login ID and either Password or Email are required.');
        return;
      }
      try {
        const res = await fetch('/api/users/create', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ username, name: name || username, email, role, password })
        });
        if (res.status === 401) { window.location.href = '/login'; return; }
        const data = await res.json();
        if (data.success) {
          document.getElementById('newUsername').value = '';
          document.getElementById('newDisplayName').value = '';
          if (document.getElementById('newUserEmail')) document.getElementById('newUserEmail').value = '';
          document.getElementById('newUserPwd').value = '';
          const linkNote = data.invite_url ? ` · Onboarding Link${data.emailed ? ' (Emailed)' : ''}: ${data.invite_url}` : '';
          showUsersMsg(true, `✅ Created user '${data.user.username}' (${data.user.role.toUpperCase()})${linkNote}`);
          loadUsersTable();
        } else {
          showUsersMsg(false, '❌ ' + (data.error || 'Could not create user'));
        }
      } catch (e) {
        showUsersMsg(false, 'Network error: ' + e);
      }
    }

    async function updateUserRole(username, role) {
      try {
        const res = await fetch('/api/users/update', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ username, role })
        });
        if (res.status === 401) { window.location.href = '/login'; return; }
        const data = await res.json();
        if (data.success) {
          showUsersMsg(true, `✅ Updated '${username}' role to '${role.toUpperCase()}'.`);
        } else {
          showUsersMsg(false, '❌ ' + (data.error || 'Update failed'));
        }
        loadUsersTable();
      } catch (e) {
        showUsersMsg(false, 'Network error: ' + e);
      }
    }

    async function toggleUserActive(username, active) {
      try {
        const res = await fetch('/api/users/update', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ username, active })
        });
        if (res.status === 401) { window.location.href = '/login'; return; }
        const data = await res.json();
        if (data.success) {
          showUsersMsg(true, `✅ User '${username}' is now ${active ? 'Active' : 'Disabled'}.`);
        } else {
          showUsersMsg(false, '❌ ' + (data.error || 'Status update failed'));
        }
        loadUsersTable();
      } catch (e) {
        showUsersMsg(false, 'Network error: ' + e);
      }
    }

    async function resetUserPassword(username) {
      const pwd = prompt(`Enter new password for '${username}' (min 4 characters):`);
      if (pwd === null) return;
      if (pwd.length < 4) {
        showUsersMsg(false, 'Password must be at least 4 characters.');
        return;
      }
      try {
        const res = await fetch('/api/users/update', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ username, new_password: pwd })
        });
        if (res.status === 401) { window.location.href = '/login'; return; }
        const data = await res.json();
        if (data.success) {
          showUsersMsg(true, `✅ Password reset successfully for '${username}'.`);
        } else {
          showUsersMsg(false, '❌ ' + (data.error || 'Password reset failed'));
        }
      } catch (e) {
        showUsersMsg(false, 'Network error: ' + e);
      }
    }

    async function deleteUserAccount(username) {
      if (!confirm(`Delete user '${username}'? Active sessions for this account will be revoked immediately.`)) return;
      try {
        const res = await fetch('/api/users/delete', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ username })
        });
        if (res.status === 401) { window.location.href = '/login'; return; }
        const data = await res.json();
        if (data.success) {
          showUsersMsg(true, `✅ Deleted user '${username}'.`);
          loadUsersTable();
        } else {
          showUsersMsg(false, '❌ ' + (data.error || 'Delete failed'));
        }
      } catch (e) {
        showUsersMsg(false, 'Network error: ' + e);
      }
    }

    let _auditTimer = null;
    let _lastAuditEntries = [];
    function debounceAuditSearch() {
      if (_auditTimer) clearTimeout(_auditTimer);
      _auditTimer = setTimeout(() => loadAuditLogTable(), 250);
    }

    async function loadAuditLogTable() {
      const tbody = document.getElementById('audit-log-tbody');
      const cloudPill = document.getElementById('audit-cloud-pill');
      if (!tbody) return;
      const cat = document.getElementById('auditCategoryFilter') ? document.getElementById('auditCategoryFilter').value : 'all';
      const q = document.getElementById('auditSearchInput') ? document.getElementById('auditSearchInput').value.trim() : '';
      try {
        const url = `/api/audit-log?category=${encodeURIComponent(cat)}&q=${encodeURIComponent(q)}`;
        const res = await fetch(url, { cache: 'no-store' });
        if (res.status === 401) { window.location.href = '/login'; return; }
        const data = await res.json();
        if (!data.success) {
          tbody.innerHTML = `<tr><td colspan="7" class="center" style="color:var(--danger);">${escHtml(data.error || 'Access denied')}</td></tr>`;
          return;
        }
        if (cloudPill && data.cloud_sync) {
          if (data.cloud_sync.enabled) {
            cloudPill.className = 'badge badge-success';
            cloudPill.textContent = `☁️ Cloud Sync: ${data.cloud_sync.repo}`;
          } else {
            cloudPill.className = 'badge badge-warning';
            cloudPill.textContent = '💾 Local Mode (Cloud Sync Off)';
          }
        }
        _lastAuditEntries = data.entries || [];
        if (_lastAuditEntries.length === 0) {
          tbody.innerHTML = '<tr><td colspan="7" class="center" style="color:var(--text-muted); padding:26px;">No matching audit entries recorded yet. Any rate save, upload, or user change will appear here automatically.</td></tr>';
          return;
        }
        let html = '';
        _lastAuditEntries.forEach(entry => {
          const actionColors = {
            'RATE_UPDATE': 'badge-info',
            'RATE_RESTORE': 'badge-warning',
            'UPLOAD_BILL': 'badge-success',
            'UPLOAD_CN': 'badge-success',
            'UPLOAD_LEDGER': 'badge-success',
            'USER_CREATE': 'badge-info',
            'USER_UPDATE': 'badge-warning',
            'USER_DELETE': 'badge-danger',
            'PASSWORD_CHANGE': 'badge-warning'
          };
          const bClass = actionColors[entry.action] || 'badge-info';
          let changesHtml = `<div style="font-weight:700; margin-bottom:4px;">${escHtml(entry.summary || '')}</div>`;
          if (Array.isArray(entry.changes) && entry.changes.length > 0) {
            changesHtml += entry.changes.map(c => `
              <div style="font-size:11.5px; color:var(--text-muted); margin-top:2px;">
                <span style="color:var(--text); font-weight:600;">${escHtml(c.label)}:</span>
                <span class="mono" style="color:var(--danger);">${escHtml(c.old_value)}</span>
                <span style="margin:0 4px;">→</span>
                <span class="mono" style="color:var(--success); font-weight:700;">${escHtml(c.new_value)}</span>
              </div>
            `).join('');
          }
          const cloudHtml = entry.cloud_synced
            ? `<span class="badge badge-success" title="${escHtml(entry.cloud_info || 'Backed up to Cloud')}">☁️ Cloud Saved</span>`
            : `<span class="badge badge-warning" title="${escHtml(entry.cloud_info || 'Local Disk Only')}">💾 Local Only</span>`;
          const restoreHtml = (entry.snapshot && entry.snapshot.invoice_no)
            ? `<button class="btn btn-primary-sm" style="padding:4px 8px; font-size:11px;" onclick="restoreAuditSnapshot('${escHtml(entry.id)}', '${escHtml(entry.target)}')" title="Restore exact rates from before this change">↩️ Restore Prior</button>`
            : `<span style="color:var(--text-dim); font-size:11px;">-</span>`;

          html += `<tr>
            <td class="mono" style="font-size:11.5px; white-space:nowrap;">${escHtml(entry.timestamp_ist || entry.timestamp_utc)}</td>
            <td>
              <div style="font-weight:700;">${escHtml(entry.user_name || entry.username)}</div>
              <div style="font-size:10.5px; color:var(--text-muted);" class="mono">${escHtml(entry.username)} (${escHtml((entry.role || '').toUpperCase())})</div>
            </td>
            <td class="center"><span class="badge ${bClass}">${escHtml(entry.action)}</span></td>
            <td class="bold mono" style="font-size:11.5px;">${escHtml(entry.target || '-')}</td>
            <td>${changesHtml}</td>
            <td class="center">${cloudHtml}</td>
            <td class="center">${restoreHtml}</td>
          </tr>`;
        });
        tbody.innerHTML = html;
      } catch (e) {
        tbody.innerHTML = `<tr><td colspan="7" class="center" style="color:var(--danger);">Error loading audit log: ${escHtml(e)}</td></tr>`;
      }
    }

    async function restoreAuditSnapshot(entryId, targetLabel) {
      if (!confirm(`Restore ${targetLabel} back to the exact rates recorded BEFORE this change?`)) return;
      try {
        const res = await fetch('/api/audit-log/restore', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ entry_id: entryId, fy: getActiveFy() })
        });
        if (res.status === 401) { window.location.href = '/login'; return; }
        const data = await res.json();
        if (data.success) {
          if (data.state) {
            appState = data.state;
            renderDashboard();
          } else {
            await loadState(0, true);
          }
          loadAuditLogTable();
          showToast(true, `↩️ ${data.message || 'Prior rates restored'}${data.cloud_synced ? ' & Synced ☁️' : ''}`);
        } else {
          showToast(false, '❌ ' + (data.error || 'Restore failed'));
        }
      } catch (e) {
        showToast(false, 'Network error: ' + e);
      }
    }

    function exportAuditCsv() {
      if (!_lastAuditEntries || _lastAuditEntries.length === 0) {
        showToast(false, 'No audit entries loaded to export.');
        return;
      }
      const escCsv = v => '"' + String(v || '').replace(/"/g, '""') + '"';
      const rows = [['Timestamp (IST)', 'Username', 'Display Name', 'Role', 'Action', 'Target', 'Summary', 'Changes', 'Cloud Synced', 'IP']];
      _lastAuditEntries.forEach(e => {
        const ch = (e.changes || []).map(c => `${c.label}: ${c.old_value} -> ${c.new_value}`).join(' | ');
        rows.push([e.timestamp_ist, e.username, e.user_name, e.role, e.action, e.target, e.summary, ch, e.cloud_synced ? 'YES' : 'NO', e.client_ip]);
      });
      const csv = rows.map(r => r.map(escCsv).join(',')).join('\\n');
      const blob = new Blob([csv], { type: 'text/csv;charset=utf-8;' });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      const fid = (getFirmMeta().firm_id || 'ggl_recon').replace(/[^a-zA-Z0-9_-]/g, '_');
      a.download = `${fid}_Audit_Log_${new Date().toISOString().slice(0,10)}.csv`;
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      URL.revokeObjectURL(url);
    }

    // ---- SaaS Multi-Firm Management (Platform Owner Only) ----
    function showFirmsMsg(ok, txt) {
      const el = document.getElementById('firms-msg');
      if (!el) return;
      el.style.display = 'block';
      el.style.background = ok ? 'rgba(16,185,129,0.14)' : 'rgba(239,68,68,0.14)';
      el.style.color = ok ? 'var(--success)' : 'var(--danger)';
      el.style.border = ok ? '1px solid rgba(52,211,153,0.35)' : '1px solid rgba(248,113,113,0.35)';
      el.textContent = txt;
    }

    function autoSlugFirmId() {
      const nm = document.getElementById('newFirmName');
      const idEl = document.getElementById('newFirmId');
      if (!nm || !idEl) return;
      if (!idEl.dataset.touched) {
        idEl.value = nm.value.toLowerCase().replace(/[^a-z0-9]+/g, '_').replace(/^_+|_+$/g, '').slice(0, 32);
      }
    }

    function copyPortalUrl(path) {
      const fullUrl = window.location.origin + path;
      if (navigator.clipboard && navigator.clipboard.writeText) {
        navigator.clipboard.writeText(fullUrl).then(() => showToast(true, `📋 Copied portal link: ${fullUrl}`));
      } else {
        prompt('Copy this Client Firm Login Link:', fullUrl);
      }
    }

    async function loadFirmsTable() {
      if (!isPlatformOwner()) return;
      const tbody = document.getElementById('firms-tbody');
      if (!tbody) return;
      try {
        const res = await fetch('/api/firms', { cache: 'no-store' });
        if (res.status === 401) { window.location.href = '/login'; return; }
        const data = await res.json();
        if (!data.success) {
          tbody.innerHTML = `<tr><td colspan="7" class="center" style="color:var(--danger);">${escHtml(data.error)}</td></tr>`;
          return;
        }
        let html = '';
        (data.firms || []).forEach(f => {
          const portalPath = f.firm_id === 'mehta_impex' ? '/login' : `/firm/${encodeURIComponent(f.firm_id)}`;
          const primaryTag = f.is_primary ? ' <span class="badge badge-info" style="font-size:9.5px; margin-left:4px;">PRIMARY</span>' : '';
          const lockInfo = f.customer_no ? `<span class="badge badge-success" style="font-size:10px;">🔒 ${escHtml(f.customer_no)}</span>` : '<span style="color:var(--text-muted);">-</span>';
          const gstNote = f.gstin ? `<div style="font-size:10.5px; color:var(--text-muted);">${escHtml(f.gstin)}</div>` : '';
          const fysNote = (f.active_fys && f.active_fys.length) ? `<div style="font-size:10.5px; color:var(--text-muted); margin-top:2px;">FYs: ${escHtml(f.active_fys.join(', '))}</div>` : '';
          html += `<tr>
            <td>
              <div style="font-weight:800;">${escHtml(f.firm_name)}${primaryTag}</div>
              <div style="font-size:11px; color:var(--text-muted);">${escHtml(f.tagline || '-')}</div>
            </td>
            <td class="mono bold">${escHtml(f.firm_id)}</td>
            <td class="mono">${lockInfo}${gstNote}</td>
            <td class="center" style="font-size:11.5px;">
              <strong>${f.user_count || 0}</strong> Users · <strong>${f.invoice_count || 0}</strong> Inv · <strong>${f.cn_count || 0}</strong> CN
              ${fysNote}
            </td>
            <td style="font-size:11.5px;">
              <a href="${portalPath}" target="_blank" class="pdf-pill" style="font-size:11px;">🔗 ${escHtml(portalPath)}</a>
              <button class="btn btn-primary-sm" style="padding:3px 7px; font-size:10.5px; margin-left:4px;" onclick="copyPortalUrl('${portalPath}')">📋 Copy</button>
            </td>
            <td class="center">
              <span class="badge ${f.active ? 'badge-success' : 'badge-danger'}">${f.active ? 'Active' : 'Suspended'}</span>
            </td>
            <td class="center" style="white-space:nowrap;">
              <button class="btn btn-primary-sm" style="padding:4px 8px; font-size:11px;" onclick="sendFirmInviteLink('${escHtml(f.firm_id)}')" title="Generate / Email Admin Onboarding Link">🔗 Invite</button>
              <button class="btn btn-primary-sm" style="padding:4px 8px; font-size:11px; margin-left:4px;" onclick="editFirmPrompt('${escHtml(f.firm_id)}', '${escHtml(f.firm_name)}', '${escHtml(f.tagline || '')}', '${escHtml(f.customer_no || '')}', '${escHtml(f.gstin || '')}')">✏️ Edit</button>
              ${!f.is_primary ? `<button class="btn btn-primary-sm" style="padding:4px 8px; font-size:11px; margin-left:4px;" onclick="toggleFirmActive('${escHtml(f.firm_id)}', ${!f.active})">${f.active ? '⏸ Suspend' : '▶ Activate'}</button>` : ''}
            </td>
          </tr>`;
        });
        tbody.innerHTML = html || '<tr><td colspan="7" class="center">No firms configured</td></tr>';
      } catch (e) {
        tbody.innerHTML = `<tr><td colspan="7" class="center" style="color:var(--danger);">Error loading firms: ${escHtml(e)}</td></tr>`;
      }
    }

    async function sendFirmInviteLink(firm_id) {
      try {
        const res = await fetch('/api/firms/invite-link', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ firm_id })
        });
        if (res.status === 401) { window.location.href = '/login'; return; }
        const data = await res.json();
        if (data.success) {
          const emNote = data.emailed ? ' (emailed automatically)' : ' (copy link below to share)';
          showFirmsMsg(true, `🔗 Onboarding / Reset Link for '${firm_id}' (${data.username})${emNote}: ${data.reset_url}`);
          if (navigator.clipboard && navigator.clipboard.writeText) {
            navigator.clipboard.writeText(data.reset_url).catch(() => {});
          }
        } else {
          showFirmsMsg(false, '❌ ' + (data.error || 'Could not generate invite link'));
        }
      } catch (e) {
        showFirmsMsg(false, 'Network error: ' + e);
      }
    }

    async function createSaaSFirm() {
      const firm_name = document.getElementById('newFirmName').value.trim();
      const firm_id = document.getElementById('newFirmId').value.trim();
      const tagline = document.getElementById('newFirmTagline').value.trim();
      const customer_no = document.getElementById('newFirmCustNo').value.trim();
      const gstin = document.getElementById('newFirmGstin') ? document.getElementById('newFirmGstin').value.trim() : '';
      const admin_username = document.getElementById('newFirmAdminUser').value.trim();
      const admin_email = document.getElementById('newFirmAdminEmail') ? document.getElementById('newFirmAdminEmail').value.trim() : '';
      const admin_password = document.getElementById('newFirmAdminPwd').value;
      if (!firm_name || !firm_id || !admin_username || (!admin_password && !admin_email)) {
        showFirmsMsg(false, 'Firm Name, Firm ID, Admin Login ID, and Password (or Admin Email) are required.');
        return;
      }
      try {
        const res = await fetch('/api/firms/create', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ firm_id, firm_name, tagline, customer_no, gstin, admin_username, admin_email, admin_password })
        });
        if (res.status === 401) { window.location.href = '/login'; return; }
        const data = await res.json();
        if (data.success) {
          document.getElementById('newFirmName').value = '';
          document.getElementById('newFirmId').value = '';
          delete document.getElementById('newFirmId').dataset.touched;
          document.getElementById('newFirmTagline').value = '';
          document.getElementById('newFirmCustNo').value = '';
          if (document.getElementById('newFirmGstin')) document.getElementById('newFirmGstin').value = '';
          document.getElementById('newFirmAdminUser').value = '';
          if (document.getElementById('newFirmAdminEmail')) document.getElementById('newFirmAdminEmail').value = '';
          document.getElementById('newFirmAdminPwd').value = '';
          const portalUrl = window.location.origin + `/firm/${encodeURIComponent(data.firm.firm_id)}`;
          const invNote = data.invite_url ? ` · Onboarding Link${data.emailed ? ' (Emailed)' : ''}: ${data.invite_url}` : '';
          showFirmsMsg(true, `✅ Created firm '${data.firm.firm_name}'! Portal URL: ${portalUrl} (Login ID: ${data.admin_user.username})${invNote}`);
          loadFirmsTable();
        } else {
          showFirmsMsg(false, '❌ ' + (data.error || 'Could not create firm'));
        }
      } catch (e) {
        showFirmsMsg(false, 'Network error: ' + e);
      }
    }

    async function toggleFirmActive(firm_id, active) {
      try {
        const res = await fetch('/api/firms/update', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ firm_id, active })
        });
        if (res.status === 401) { window.location.href = '/login'; return; }
        const data = await res.json();
        if (data.success) {
          showFirmsMsg(true, `✅ Firm '${firm_id}' is now ${active ? 'Active' : 'Suspended'}.`);
          loadFirmsTable();
        } else {
          showFirmsMsg(false, '❌ ' + (data.error || 'Update failed'));
        }
      } catch (e) {
        showFirmsMsg(false, 'Network error: ' + e);
      }
    }

    async function editFirmPrompt(firm_id, curName, curTagline, curCustNo, curGstin = '') {
      const firm_name = prompt('Firm Display Name:', curName);
      if (firm_name === null) return;
      const tagline = prompt('Location / Tagline:', curTagline);
      if (tagline === null) return;
      const customer_no = prompt('GGL Customer No. (for PDF Lock):', curCustNo);
      if (customer_no === null) return;
      const gstin = prompt('Firm GSTIN (optional PDF Lock):', curGstin);
      if (gstin === null) return;
      try {
        const res = await fetch('/api/firms/update', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ firm_id, firm_name, tagline, customer_no, gstin })
        });
        if (res.status === 401) { window.location.href = '/login'; return; }
        const data = await res.json();
        if (data.success) {
          showFirmsMsg(true, `✅ Updated details for '${data.firm.firm_name}'.`);
          loadFirmsTable();
          if (firm_id === getFirmMeta().firm_id) await loadState(0, true);
        } else {
          showFirmsMsg(false, '❌ ' + (data.error || 'Update failed'));
        }
      } catch (e) {
        showUsersMsg && showFirmsMsg(false, 'Network error: ' + e);
      }
    }

    const newFirmIdInput = document.getElementById('newFirmId');
    if (newFirmIdInput) {
      newFirmIdInput.addEventListener('input', () => { newFirmIdInput.dataset.touched = '1'; });
    }

    // Modal UX: Close on Escape key press or clicking backdrop
    window.addEventListener('keydown', (e) => {
      if (e.key === 'Escape') {
        closeModal();
      }
    });
    const rateModalEl = document.getElementById('rateModal');
    if (rateModalEl) {
      rateModalEl.addEventListener('click', (e) => {
        if (e.target === rateModalEl) closeModal();
      });
    }

    // Render immediately from embedded initial data without network delay
    if (appState) {
      renderDashboard();
    } else {
      loadState();
    }
  </script>
</body>
</html>
"""

def _snapshot_invoice_rates(inv: dict) -> dict:
    return {
        'invoice_no': inv.get('invoice_no'),
        'rates': {str(it['sr']): it.get('agreed_rate') for it in inv.get('items', [])},
        'agreed_fe_rate': inv.get('agreed_fe_rate'),
        'agreed_fe': inv.get('agreed_fe'),
        'fe_diff_gst': inv.get('fe_diff_gst', 0.0),
        'agreed_pms_rate': inv.get('agreed_pms_rate'),
        'agreed_pms': inv.get('agreed_pms'),
        'pms_diff_gst': inv.get('pms_diff_gst', 0.0),
        'actual_total': inv.get('actual_total'),
        'diff_overbilled': inv.get('diff_overbilled'),
    }


def _build_invoice_rate_changes(prev_snap: dict, new_inv: dict) -> list:
    changes = []
    for it in new_inv.get('items', []):
        sr_str = str(it['sr'])
        old_r = prev_snap.get('rates', {}).get(sr_str)
        new_r = it.get('agreed_rate')
        if old_r != new_r:
            changes.append({
                'field': f'item_{sr_str}',
                'label': f"Sr#{sr_str} {it.get('desc', '')} ({it.get('mm')}mm)",
                'old_value': f"₹{old_r}" if old_r is not None else 'Not Set',
                'new_value': f"₹{new_r}" if new_r is not None else 'Not Set',
            })

    old_fe_rate = prev_snap.get('agreed_fe_rate')
    new_fe_rate = new_inv.get('agreed_fe_rate')
    old_fe_amt = prev_snap.get('agreed_fe')
    new_fe_amt = new_inv.get('agreed_fe')
    if old_fe_rate != new_fe_rate or old_fe_amt != new_fe_amt:
        old_fe_lbl = f"₹{old_fe_rate}/sqmm (₹{old_fe_amt:,.2f})" if old_fe_rate is not None and old_fe_amt is not None else 'Default (Billed)'
        new_fe_lbl = f"₹{new_fe_rate}/sqmm (₹{new_fe_amt:,.2f})" if new_fe_rate is not None and new_fe_amt is not None else 'Default (Billed)'
        if old_fe_lbl != new_fe_lbl:
            changes.append({'field': 'agreed_fe', 'label': 'F&E Surcharge Rate', 'old_value': old_fe_lbl, 'new_value': new_fe_lbl})
    if prev_snap.get('fe_diff_gst', 0.0) != new_inv.get('fe_diff_gst', 0.0):
        changes.append({
            'field': 'fe_diff_gst',
            'label': 'F&E Overcharge Claim (inc. GST)',
            'old_value': f"₹{prev_snap.get('fe_diff_gst', 0.0):,.2f}",
            'new_value': f"₹{new_inv.get('fe_diff_gst', 0.0):,.2f}",
        })

    old_pms_rate = prev_snap.get('agreed_pms_rate')
    new_pms_rate = new_inv.get('agreed_pms_rate')
    old_pms_amt = prev_snap.get('agreed_pms')
    new_pms_amt = new_inv.get('agreed_pms')
    if old_pms_rate != new_pms_rate or old_pms_amt != new_pms_amt:
        old_pms_lbl = f"₹{old_pms_rate}/sqmm (₹{old_pms_amt:,.2f})" if old_pms_rate is not None and old_pms_amt is not None else 'Default (Billed)'
        new_pms_lbl = f"₹{new_pms_rate}/sqmm (₹{new_pms_amt:,.2f})" if new_pms_rate is not None and new_pms_amt is not None else 'Default (Billed)'
        if old_pms_lbl != new_pms_lbl:
            changes.append({'field': 'agreed_pms', 'label': 'PMS Metal Surcharge Rate', 'old_value': old_pms_lbl, 'new_value': new_pms_lbl})
    if prev_snap.get('pms_diff_gst', 0.0) != new_inv.get('pms_diff_gst', 0.0):
        changes.append({
            'field': 'pms_diff_gst',
            'label': 'PMS Metal Overcharge Claim (inc. GST)',
            'old_value': f"₹{prev_snap.get('pms_diff_gst', 0.0):,.2f}",
            'new_value': f"₹{new_inv.get('pms_diff_gst', 0.0):,.2f}",
        })

    old_act = prev_snap.get('actual_total')
    new_act = new_inv.get('actual_total')
    if old_act != new_act:
        changes.append({
            'field': 'actual_total',
            'label': 'Expected Invoice Cost',
            'old_value': f"₹{old_act:,.2f}" if old_act is not None else '-',
            'new_value': f"₹{new_act:,.2f}" if new_act is not None else '-',
        })

    old_ov = prev_snap.get('diff_overbilled')
    new_ov = new_inv.get('diff_overbilled')
    if old_ov != new_ov:
        changes.append({
            'field': 'diff_overbilled',
            'label': 'Glass RD Overbilled',
            'old_value': f"₹{old_ov:,.2f}" if old_ov is not None else '-',
            'new_value': f"₹{new_ov:,.2f}" if new_ov is not None else '-',
        })
    return changes


RESET_PASSWORD_HTML = """<!DOCTYPE html>
<html lang="en" data-theme="dark">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title>Set Password | GGL-Recon</title>
  <style>
    body { margin:0; min-height:100vh; display:flex; align-items:center; justify-content:center; padding:24px; background:#060B17; color:#F1F5F9; font-family:system-ui,-apple-system,sans-serif; }
    .card { width:100%; max-width:440px; background:rgba(13,21,40,0.94); border:1px solid rgba(56,189,248,0.28); border-radius:20px; padding:32px; box-shadow:0 24px 60px rgba(0,0,0,0.5); }
    h1 { margin:0 0 8px; font-size:22px; }
    p { margin:0 0 18px; font-size:13px; color:#94A3B8; line-height:1.5; }
    label { display:block; font-size:11px; font-weight:700; text-transform:uppercase; color:#94A3B8; margin-bottom:6px; }
    input { width:100%; box-sizing:border-box; padding:11px 12px; border-radius:10px; border:1px solid rgba(148,163,184,0.24); background:rgba(30,43,76,0.55); color:#F1F5F9; font-size:14px; margin-bottom:14px; }
    button { width:100%; padding:12px; border-radius:10px; border:none; background:linear-gradient(135deg,#0284C7,#2563EB); color:white; font-weight:700; font-size:14px; cursor:pointer; }
    .msg { padding:10px 12px; border-radius:10px; font-size:12.5px; margin-bottom:14px; display:none; }
    .err { background:rgba(239,68,68,0.16); border:1px solid rgba(248,113,113,0.4); color:#FCA5A5; }
    .ok { background:rgba(16,185,129,0.16); border:1px solid rgba(52,211,153,0.4); color:#6EE7B7; }
    a { color:#38BDF8; text-decoration:none; font-weight:700; }
  </style>
</head>
<body>
  <div class="card">
    <h1>🔐 __RESET_TITLE__</h1>
    <p>__RESET_SUBTITLE__</p>
    <div id="reset-msg" class="msg __INIT_MSG_CLASS__" style="display:__INIT_MSG_DISP__;">__INIT_MSG_TEXT__</div>
    <form id="reset-form" style="display:__FORM_DISP__;" onsubmit="completeReset(event)">
      <input type="hidden" id="reset-token" value="__RESET_TOKEN__">
      <label for="pwd1">New Password (min 4 characters)</label>
      <input type="password" id="pwd1" minlength="4" required autofocus placeholder="Enter new password">
      <label for="pwd2">Confirm Password</label>
      <input type="password" id="pwd2" minlength="4" required placeholder="Re-enter password">
      <button type="submit" id="save-btn">✅ Save Password &amp; Continue</button>
    </form>
    <div style="margin-top:16px; text-align:center; font-size:12.5px;"><a href="__LOGIN_URL__">← Back to Sign In</a></div>
  </div>
  <script>
    async function completeReset(e) {
      e.preventDefault();
      const box = document.getElementById('reset-msg');
      const p1 = document.getElementById('pwd1').value;
      const p2 = document.getElementById('pwd2').value;
      if (p1 !== p2) {
        box.className = 'msg err'; box.textContent = 'Passwords do not match.'; box.style.display = 'block'; return;
      }
      const btn = document.getElementById('save-btn');
      btn.disabled = true; btn.textContent = '⏳ Saving Password...';
      try {
        const res = await fetch('/api/reset-password', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ token: document.getElementById('reset-token').value, new_password: p1 })
        });
        const data = await res.json();
        if (data.success) {
          box.className = 'msg ok';
          box.textContent = '✅ Password saved! Redirecting to login...';
          box.style.display = 'block';
          document.getElementById('reset-form').style.display = 'none';
          setTimeout(() => { window.location.href = data.redirect_url || '/login'; }, 1200);
        } else {
          box.className = 'msg err';
          box.textContent = '⚠️ ' + (data.error || 'Could not reset password.');
          box.style.display = 'block';
          btn.disabled = false; btn.textContent = '✅ Save Password & Continue';
        }
      } catch (err) {
        box.className = 'msg err'; box.textContent = 'Network error.'; box.style.display = 'block';
        btn.disabled = false; btn.textContent = '✅ Save Password & Continue';
      }
    }
  </script>
</body>
</html>
"""


def _render_login_html(firm_meta=None):
    """Render login HTML customized either for flagship Mehta Impex or a specific SaaS client firm."""
    if firm_meta and firm_meta.get('firm_id') != PRIMARY_FIRM_ID:
        esc_name = html_lib.escape(firm_meta.get('firm_name') or firm_meta['firm_id'])
        esc_fid = html_lib.escape(firm_meta['firm_id'])
        esc_tag = html_lib.escape(firm_meta.get('tagline') or 'Client Enterprise Workspace')
        brand_tag = f"{esc_name.upper()} · GGL-RECON"
        portal_sub = f"{esc_name} ({esc_tag}) · Isolated Workspace"
        heading = f"Sign in to {esc_name}"
        subtitle = "Isolated client workspace — all invoices, credit notes &amp; ledgers belong strictly to your firm."
        if not firm_meta.get('active', True):
            firm_input = (
                f'<input type="hidden" id="firm_id" name="firm_id" value="{esc_fid}">'
                f'<div style="margin-bottom:16px;padding:10px 12px;border-radius:10px;border:1px solid rgba(248,113,113,0.4);background:rgba(248,113,113,0.12);color:#FCA5A5;font-size:12px;">'
                f'⛔ Workspace <strong>{esc_name}</strong> ({esc_fid}) is currently suspended. Contact Platform Owner.'
                f'</div>'
            )
        else:
            firm_input = (
                f'<input type="hidden" id="firm_id" name="firm_id" value="{esc_fid}">'
                f'<div style="display:flex;align-items:center;justify-content:space-between;gap:10px;margin-bottom:16px;padding:10px 12px;border-radius:10px;border:1px solid var(--border-strong);background:rgba(56,189,248,0.08);font-size:12px;">'
                f'<span>🏢 Workspace: <strong>{esc_name}</strong> <code style="opacity:0.85;">({esc_fid})</code></span>'
                f'<a href="/login?switch=1" style="color:var(--accent);font-weight:700;text-decoration:none;font-size:11.5px;white-space:nowrap;">Switch Firm →</a>'
                f'</div>'
            )
        title_str = f"Sign In | {esc_name} — GGL-Recon"
    else:
        brand_tag = 'MEHTA IMPEX · GGL ENTERPRISE'
        portal_sub = 'GGL-Recon Multi-Firm Portal · Flagship: Mehta Impex'
        heading = 'Sign in to GGL-Recon'
        subtitle = 'Mehta Impex flagship workspace &amp; authorized client firm portals'
        firm_input = (
            '<details style="margin-bottom:16px;border:1px solid var(--border);border-radius:10px;padding:8px 12px;background:var(--surface);">'
            '<summary style="cursor:pointer;font-size:12px;font-weight:700;color:var(--text-muted);user-select:none;">'
            '🏢 Client Firm Workspace? <span style="font-weight:500;">(Optional — leave blank for Mehta Impex)</span>'
            '</summary>'
            '<div class="form-group" style="margin-top:10px;margin-bottom:4px;">'
            '<label for="firm_id"><span>Firm / Company ID</span></label>'
            '<div class="input-wrap">'
            '<span class="input-icon">🏢</span>'
            '<input type="text" id="firm_id" name="firm_id" placeholder="e.g. xyz (leave blank for Mehta Impex)" autocomplete="organization">'
            '</div>'
            '</div>'
            '</details>'
        )
        title_str = 'Sign In | Mehta Impex — GGL-Recon Audit System'

    return (
        LOGIN_HTML
        .replace('<title>Sign In | GGL-Recon Audit System</title>', f'<title>{title_str}</title>', 1)
        .replace('__LOGIN_BRAND_TAG__', brand_tag)
        .replace('__LOGIN_PORTAL_SUB__', portal_sub)
        .replace('__LOGIN_HEADING__', heading)
        .replace('__LOGIN_SUBTITLE__', subtitle)
        .replace('__LOGIN_FIRM_INPUT__', firm_input)
    )


def _record_and_sync(user, action, category, target, summary, changes=None, snapshot=None, sync_paths=None, client_ip='unknown', ctx=None, root_sync_paths=None):
    """Write persistent firm-scoped admin audit log entry, save rolling local snapshot, and atomically sync to cloud vault."""
    target_ctx = ctx or get_tenant_context((user or {}).get('firm_id', PRIMARY_FIRM_ID), DEFAULT_FY) or PRIMARY_CTX
    t_audit = target_ctx['audit_logger']
    sync_prefix = target_ctx.get('sync_prefix', '')
    sync_enabled = cloud_sync.is_enabled()

    # Save rolling local snapshot before cloud push on state/security changes
    tenant_manager.save_rolling_backup(target_ctx['firm_id'], action, fy_id=target_ctx.get('fy', DEFAULT_FY))

    entry = t_audit.record(
        user=user,
        action=action,
        category=category,
        target=target,
        summary=summary,
        changes=changes or [],
        snapshot=snapshot,
        client_ip=client_ip,
        cloud_synced=sync_enabled,
        cloud_info=('Synced to private GitHub vault' if sync_enabled else 'Saved to local disk + rolling snapshot'),
    )
    tenant_rel_paths = list(sync_paths or [])
    if 'audit_log.json' not in tenant_rel_paths:
        tenant_rel_paths.append('audit_log.json')

    final_paths = []
    for p in tenant_rel_paths:
        clean_p = p.lstrip('/')
        full_rel = f"{sync_prefix}{clean_p}" if (sync_prefix and not clean_p.startswith(sync_prefix)) else clean_p
        if full_rel not in final_paths:
            final_paths.append(full_rel)
    for rp in (root_sync_paths or []):
        clean_rp = rp.lstrip('/')
        if clean_rp not in final_paths:
            final_paths.append(clean_rp)

    if sync_enabled:
        synced, sync_info = cloud_sync.push_files(
            DATA_DIR,
            final_paths,
            f"[{action}] [{target_ctx['firm_id']}/{target_ctx.get('fy', DEFAULT_FY)}] {target} by {(user or {}).get('username', 'system')}"
        )
        if not synced:
            t_audit.mark_cloud_status(entry['id'], False, f"Queued for auto-retry ({sync_info})")
        return entry, synced, sync_info
    return entry, False, 'Local disk + rolling snapshot'


def _build_app_base_url(handler) -> str:
    env_url = os.environ.get('APP_BASE_URL', '').strip().rstrip('/')
    if env_url:
        return env_url
    host = (handler.headers.get('Host') or f"127.0.0.1:{PORT}").strip()
    proto = (handler.headers.get('X-Forwarded-Proto') or '').strip().lower()
    if proto not in ('http', 'https'):
        proto = 'https' if 'onrender.com' in host.lower() else 'http'
    return f"{proto}://{host}"


def _deliver_reset_or_invite(base_url: str, target_user: dict, firm_meta: dict, raw_token: str, purpose: str = 'onboarding'):
    reset_url = f"{base_url}/reset-password?token={quote(raw_token)}"
    to_email = (target_user or {}).get('email', '').strip()
    firm_name = (firm_meta or {}).get('firm_name') or (target_user or {}).get('firm_id', 'GGL-Recon')
    fid = (firm_meta or {}).get('firm_id') or PRIMARY_FIRM_ID
    portal_url = f"{base_url}/login" if fid == PRIMARY_FIRM_ID else f"{base_url}/firm/{quote(fid)}"
    uname = (target_user or {}).get('username', '')
    emailed = False
    email_info = 'No email address on account'

    if to_email and mailer.is_configured():
        subj = (
            f"Welcome to {firm_name} on GGL-Recon — Set Your Password"
            if purpose == 'onboarding'
            else f"{firm_name} GGL-Recon Password Reset Request"
        )
        txt = (
            f"Hello {target_user.get('name', uname)},\n\n"
            f"Workspace: {firm_name} ({fid})\n"
            f"Login ID: {uname}\n"
            f"Portal URL: {portal_url}\n\n"
            f"Use this secure single-use link to set your password:\n{reset_url}\n\n"
            f"If you did not request this, you can safely ignore this message."
        )
        emailed, email_info = mailer.send_email(to_email, subj, txt)
    elif to_email:
        email_info = 'SMTP not configured on server — copy link to share'
    return reset_url, emailed, email_info


def _verify_and_lock_customer_pdf(ctx: dict, parsed_doc: dict, user: dict, client_ip: str):
    """Enforce strict GGL Customer Code & GSTIN PDF lock per firm; auto-lock on 1st verified PDF if unset."""
    fid = ctx['firm_id']
    meta = ctx['meta']
    parsed_cno = normalize_customer_no(parsed_doc.get('customer_no', ''))
    parsed_gst = (parsed_doc.get('gstin') or '').strip().upper()
    exp_cno = normalize_customer_no(meta.get('customer_no', ''))
    exp_gst = (meta.get('gstin') or '').strip().upper()

    if exp_cno and parsed_cno and parsed_cno != exp_cno:
        msg = (
            f"Customer Code PDF Lock: Uploaded PDF belongs to GGL Customer No. #{parsed_cno}, "
            f"whereas '{meta.get('firm_name')}' is locked to #{exp_cno}. Upload rejected."
        )
        _record_and_sync(
            user, 'UPLOAD_BLOCKED_LOCK', 'security', f"GGL Customer #{parsed_cno}",
            msg,
            changes=[
                {'field': 'expected_customer_no', 'label': 'Workspace Customer No.', 'old_value': exp_cno, 'new_value': parsed_cno}
            ],
            ctx=ctx, client_ip=client_ip,
        )
        return False, msg, []

    if exp_gst and parsed_gst and parsed_gst != exp_gst:
        msg = (
            f"GSTIN PDF Lock: Uploaded PDF has buyer GSTIN {parsed_gst}, "
            f"whereas '{meta.get('firm_name')}' is locked to {exp_gst}. Upload rejected."
        )
        _record_and_sync(
            user, 'UPLOAD_BLOCKED_LOCK', 'security', f"GSTIN {parsed_gst}",
            msg,
            changes=[
                {'field': 'expected_gstin', 'label': 'Workspace GSTIN', 'old_value': exp_gst, 'new_value': parsed_gst}
            ],
            ctx=ctx, client_ip=client_ip,
        )
        return False, msg, []

    root_sync = []
    if parsed_cno and not exp_cno:
        conflict = tenant_manager.find_firm_by_customer_no(parsed_cno, exclude_firm_id=fid)
        if conflict:
            msg = (
                f"Customer Code PDF Lock: GGL Customer No. #{parsed_cno} belongs to another registered firm "
                f"('{conflict.get('firm_name')}'). Upload rejected to prevent cross-firm data mixing."
            )
            _record_and_sync(
                user, 'UPLOAD_BLOCKED_LOCK', 'security', f"GGL Customer #{parsed_cno}",
                msg, ctx=ctx, client_ip=client_ip,
            )
            return False, msg, []
        upd, u_err = tenant_manager.update_firm(fid, customer_no=parsed_cno, gstin=(parsed_gst if (parsed_gst and not exp_gst) else None))
        if upd and not u_err:
            ctx['meta'] = upd
            root_sync.append('firms.json')
    elif parsed_gst and not exp_gst:
        upd, u_err = tenant_manager.update_firm(fid, gstin=parsed_gst)
        if upd and not u_err:
            ctx['meta'] = upd
            root_sync.append('firms.json')

    return True, None, root_sync


def get_full_state_dict(user=None, ctx=None):
    target_ctx = ctx or get_tenant_context((user or {}).get('firm_id', PRIMARY_FIRM_ID), DEFAULT_FY) or PRIMARY_CTX
    t_engine = target_ctx['engine']
    with target_ctx['mutation_lock']:
        t_engine.load()
        monthly = t_engine.get_monthly_reconciliation()
        audit = t_engine.get_audit_report()
        tonnage = t_engine.get_tonnage_incentives()
        ledger_25_26 = {}
        if os.path.exists(t_engine.data_file):
            try:
                with open(t_engine.data_file) as f:
                    s_data = json.load(f)
                    ledger_25_26 = s_data.get('ledger_25_26', {})
            except Exception:
                pass

        cd_tracker = t_engine.get_cd_tracker_data()
        safety = t_engine.validate_safety_integrity()
    return {
        'current_user': user,
        'firm': target_ctx['meta'],
        'fy': target_ctx.get('fy', DEFAULT_FY),
        'fy_label': target_ctx.get('fy_label', 'FY 2026–27'),
        'ledger_pdf_name': target_ctx.get('ledger_pdf_name', 'GGL_LEDGER_26_27.pdf'),
        'cloud_sync': cloud_sync.get_status(),
        'smtp_configured': mailer.is_configured(),
        'roles': ROLES,
        'invoices': t_engine.invoices,
        'credit_notes': t_engine.credit_notes,
        'ledger': t_engine.ledger,
        'ledger_25_26': ledger_25_26,
        'audit': audit,
        'safety': safety,
        'monthly': monthly,
        'cd_tracker': cd_tracker,
        'tonnage': tonnage
    }

class RequestHandler(BaseHTTPRequestHandler):
    def _send_security_headers(self):
        self.send_header('X-Content-Type-Options', 'nosniff')
        self.send_header('X-Frame-Options', 'SAMEORIGIN')
        self.send_header('Referrer-Policy', 'same-origin')
        self.send_header('Permissions-Policy', 'camera=(), microphone=(), geolocation=()')

    def _get_client_ip(self):
        cf_ip = (self.headers.get('CF-Connecting-IP') or '').strip()
        if cf_ip:
            return cf_ip
        return self.client_address[0] if self.client_address else 'unknown'

    def _cookie_security_flags(self):
        proto = (self.headers.get('X-Forwarded-Proto') or '').strip().lower()
        return '; Secure' if proto == 'https' else ''

    def _verify_same_origin(self):
        """Block cross-origin CSRF POST requests when Origin or Referer header is present."""
        expected_host = (self.headers.get('X-Forwarded-Host') or self.headers.get('Host') or '').split(',')[0].strip().lower()
        origin = (self.headers.get('Origin') or '').strip()
        referer = (self.headers.get('Referer') or '').strip()
        check_url = origin or referer
        if not check_url or not expected_host:
            return True
        try:
            netloc = urlparse(check_url).netloc.lower()
            if netloc and netloc != expected_host:
                return False
        except Exception:
            return False
        return True

    def _get_session_token(self):
        raw_cookie = self.headers.get('Cookie', '')
        if not raw_cookie:
            return None
        cookie = SimpleCookie()
        try:
            cookie.load(raw_cookie)
        except Exception:
            return None
        morsel = cookie.get('ggl_session')
        return morsel.value if morsel else None

    def _get_current_user(self):
        token = self._get_session_token()
        if not token:
            return None
        return auth_manager.get_session_user(token, tenant_manager=tenant_manager)

    def _get_current_tenant_context(self, user, fy_id: str = DEFAULT_FY):
        if not user:
            return None
        ctx = get_tenant_context(user.get('firm_id'), fy_id=fy_id or DEFAULT_FY)
        if not ctx or not ctx['meta'].get('active', True):
            return None
        return ctx

    def _send_json(self, status, payload, extra_headers=None):
        self.send_response(status)
        self.send_header('Content-Type', 'application/json')
        self.send_header('Cache-Control', 'no-cache, no-store, must-revalidate')
        self._send_security_headers()
        if extra_headers:
            for k, v in extra_headers:
                self.send_header(k, v)
        self.end_headers()
        self.wfile.write(json.dumps(payload).encode('utf-8'))

    def _read_json_body(self):
        try:
            raw_len = self.headers.get('Content-Length', '0')
            content_length = int(raw_len)
        except ValueError:
            return None, ('Invalid Content-Length header', 400)
        if content_length < 0 or content_length > MAX_JSON_BYTES:
            return None, (f'JSON payload too large (max {MAX_JSON_BYTES} bytes)', 413)
        try:
            body = self.rfile.read(content_length).decode('utf-8') if content_length > 0 else '{}'
            parsed = json.loads(body)
            if not isinstance(parsed, dict):
                return None, ('JSON root must be an object', 400)
            return parsed, None
        except Exception as e:
            return None, (f'Invalid JSON payload: {str(e)}', 400)

    def _parse_multipart_file(self):
        """Parse multipart/form-data file upload using stdlib email.parser (Python 3.9-3.13+ safe)."""
        content_type = self.headers.get('Content-Type', '')
        if 'multipart/form-data' not in content_type.lower():
            return None, ('Expected multipart/form-data upload', 400)
        try:
            content_length = int(self.headers.get('Content-Length', '0'))
        except ValueError:
            return None, ('Invalid Content-Length header', 400)
        if content_length <= 0:
            return None, ('Empty upload payload', 400)
        if content_length > MAX_UPLOAD_BYTES:
            return None, (f'File exceeds maximum allowed size ({MAX_UPLOAD_BYTES // (1024*1024)} MB)', 413)

        raw_body = self.rfile.read(content_length)
        header_block = f"Content-Type: {content_type}\r\nMIME-Version: 1.0\r\n\r\n".encode('utf-8')
        try:
            msg = BytesParser(policy=email_policy).parsebytes(header_block + raw_body)
            if not msg.is_multipart():
                return None, ('Malformed multipart upload body', 400)
            for part in msg.iter_parts():
                if part.get_param('name', header='content-disposition') == 'file':
                    payload = part.get_payload(decode=True)
                    return payload or b'', None
            return None, ('No file was selected for upload. Please choose a valid PDF file.', 400)
        except Exception as e:
            return None, (f'Failed to parse upload request: {str(e)}', 400)

    def _redirect(self, location):
        self.send_response(302)
        self.send_header('Location', location)
        self.send_header('Cache-Control', 'no-cache, no-store, must-revalidate')
        self._send_security_headers()
        self.end_headers()

    def _require_auth_api(self, permission=None):
        user = self._get_current_user()
        if not user:
            self._send_json(401, {'success': False, 'error': 'Authentication required. Please sign in.'})
            return None
        if permission and not auth_manager.has_permission(user, permission):
            self._send_json(403, {'success': False, 'error': f"Access denied: '{permission}' permission required (your role: {user.get('role')})."})
            return None
        return user

    def do_HEAD(self):
        parsed_path = urlparse(self.path).path
        if parsed_path in ('/', '/index.html') and not self._get_current_user():
            self._redirect('/login')
            return
        if parsed_path.startswith('/firm/'):
            slug = parsed_path[len('/firm/'):].strip('/')
            fid = normalize_firm_id(slug) if ('/' not in slug) else ''
            if not fid or not tenant_manager.get_firm(fid):
                self.send_error(404, 'Firm workspace not found')
                return
        self.send_response(200)
        self.send_header('Content-Type', 'text/html; charset=utf-8')
        self._send_security_headers()
        self.end_headers()

    def do_GET(self):
        parsed_url = urlparse(self.path)
        parsed_path = parsed_url.path
        query_params = parse_qs(parsed_url.query)

        if parsed_path == '/login':
            if self._get_current_user() and query_params.get('switch', ['0'])[0] != '1':
                self._redirect('/')
                return
            self.send_response(200)
            self.send_header('Content-Type', 'text/html; charset=utf-8')
            self.send_header('Cache-Control', 'no-cache, no-store, must-revalidate')
            self._send_security_headers()
            self.end_headers()
            self.wfile.write(_render_login_html(None).encode('utf-8'))
        elif parsed_path.startswith('/firm/'):
            slug = parsed_path[len('/firm/'):].strip('/')
            if not slug or '/' in slug:
                self.send_error(404, 'Firm workspace not found')
                return
            fid = normalize_firm_id(slug)
            firm_meta = tenant_manager.get_firm(fid)
            if not firm_meta:
                self.send_error(404, f'Firm workspace "{slug}" not found')
                return
            cur_user = self._get_current_user()
            if cur_user and cur_user.get('firm_id') == firm_meta['firm_id'] and query_params.get('switch', ['0'])[0] != '1':
                self._redirect('/')
                return
            self.send_response(200)
            self.send_header('Content-Type', 'text/html; charset=utf-8')
            self.send_header('Cache-Control', 'no-cache, no-store, must-revalidate')
            self._send_security_headers()
            self.end_headers()
            self.wfile.write(_render_login_html(firm_meta).encode('utf-8'))
        elif parsed_path == '/reset-password':
            tok = query_params.get('token', [''])[0].strip()
            meta, t_err = auth_manager.validate_reset_token(tok)
            if t_err or not meta:
                html_out = (
                    RESET_PASSWORD_HTML
                    .replace('__RESET_TITLE__', 'Link Expired or Invalid')
                    .replace('__RESET_SUBTITLE__', 'Please ask your firm Administrator or use Forgot Password on the login page to request a new link.')
                    .replace('__INIT_MSG_CLASS__', 'err')
                    .replace('__INIT_MSG_DISP__', 'block')
                    .replace('__INIT_MSG_TEXT__', html_lib.escape(t_err or 'Invalid token.'))
                    .replace('__FORM_DISP__', 'none')
                    .replace('__RESET_TOKEN__', '')
                    .replace('__LOGIN_URL__', '/login')
                )
            else:
                f_meta = tenant_manager.get_firm(meta['firm_id']) or {}
                f_name = html_lib.escape(f_meta.get('firm_name') or meta['firm_id'])
                u_disp = html_lib.escape(f"{meta['name']} ({meta['username']})")
                l_url = '/login' if meta['firm_id'] == PRIMARY_FIRM_ID else f"/firm/{quote(meta['firm_id'])}"
                html_out = (
                    RESET_PASSWORD_HTML
                    .replace('__RESET_TITLE__', f"Set Password — {f_name}")
                    .replace('__RESET_SUBTITLE__', f"Setting password for account <strong>{u_disp}</strong> in <strong>{f_name}</strong>.")
                    .replace('__INIT_MSG_CLASS__', 'ok')
                    .replace('__INIT_MSG_DISP__', 'none')
                    .replace('__INIT_MSG_TEXT__', '')
                    .replace('__FORM_DISP__', 'block')
                    .replace('__RESET_TOKEN__', html_lib.escape(tok))
                    .replace('__LOGIN_URL__', l_url)
                )
            self.send_response(200)
            self.send_header('Content-Type', 'text/html; charset=utf-8')
            self.send_header('Cache-Control', 'no-cache, no-store, must-revalidate')
            self._send_security_headers()
            self.end_headers()
            self.wfile.write(html_out.encode('utf-8'))
        elif parsed_path == '/' or parsed_path == '/index.html':
            user = self._get_current_user()
            ctx = self._get_current_tenant_context(user)
            if not user or not ctx:
                self._redirect('/login')
                return
            self.send_response(200)
            self.send_header('Content-Type', 'text/html; charset=utf-8')
            self.send_header('Cache-Control', 'no-cache, no-store, must-revalidate')
            self._send_security_headers()
            self.end_headers()
            state_data = get_full_state_dict(user=user, ctx=ctx)
            state_json = json.dumps(state_data)
            esc_firm_title = html_lib.escape(ctx['meta'].get('firm_name') or 'Dashboard')
            rendered_html = (
                HTML_CONTENT
                .replace('<title>GGL-Recon | Gujarat Guardian Rate Difference & Ledger Audit</title>',
                         f'<title>GGL-Recon | {esc_firm_title} — Rate Difference &amp; Ledger Audit</title>', 1)
                .replace('/* __INITIAL_STATE_JSON__ */', f"window.INITIAL_DATA = {state_json};")
            )
            self.wfile.write(rendered_html.encode('utf-8'))
        elif parsed_path == '/favicon.ico':
            self.send_response(204)
            self._send_security_headers()
            self.end_headers()
        elif parsed_path == '/api/health':
            self._send_json(200, {'status': 'ok', 'time': datetime.now().isoformat()})
        elif parsed_path == '/api/state':
            user = self._require_auth_api('view')
            if not user:
                return
            req_fy = query_params.get('fy', [DEFAULT_FY])[0]
            ctx = self._get_current_tenant_context(user, fy_id=req_fy)
            if not ctx:
                self._send_json(403, {'success': False, 'error': 'Firm workspace is inactive or missing.'})
                return
            state_data = get_full_state_dict(user=user, ctx=ctx)
            self._send_json(200, state_data)
        elif parsed_path == '/api/users':
            user = self._require_auth_api('manage_users')
            if not user:
                return
            self._send_json(200, {'success': True, 'users': auth_manager.list_users(firm_id=user['firm_id']), 'roles': ROLES})
        elif parsed_path == '/api/firms':
            user = self._require_auth_api('manage_firms')
            if not user:
                return
            if not user.get('is_platform_owner'):
                self._send_json(403, {'success': False, 'error': 'Only the Platform Owner can manage SaaS firms.'})
                return
            tenant_manager.reload()
            user_counts = auth_manager.count_users_by_firm()
            firms_out = []
            for f_meta in tenant_manager.list_firms():
                f_ctx = get_tenant_context(f_meta['firm_id'])
                inv_cnt = 0
                cn_cnt = 0
                if f_ctx:
                    with f_ctx['mutation_lock']:
                        f_ctx['engine'].load()
                        inv_cnt = len(f_ctx['engine'].invoices)
                        cn_cnt = len(f_ctx['engine'].credit_notes)
                row = dict(f_meta)
                row['user_count'] = user_counts.get(f_meta['firm_id'], 0)
                row['invoice_count'] = inv_cnt
                row['cn_count'] = cn_cnt
                firms_out.append(row)
            self._send_json(200, {'success': True, 'firms': firms_out})
        elif parsed_path == '/api/audit-log':
            user = self._require_auth_api('manage_users')
            if not user:
                return
            ctx = self._get_current_tenant_context(user)
            if not ctx:
                self._send_json(403, {'success': False, 'error': 'Firm workspace is inactive or missing.'})
                return
            cat = query_params.get('category', ['all'])[0]
            q = query_params.get('q', [''])[0]
            entries = ctx['audit_logger'].list_entries(category=cat, search=q, limit=300)
            self._send_json(200, {
                'success': True,
                'entries': entries,
                'cloud_sync': cloud_sync.get_status(),
            })
        elif parsed_path == '/api/backup-json':
            user = self._require_auth_api('manage_users')
            if not user:
                return
            req_fy = query_params.get('fy', ['all'])[0]
            ctx = self._get_current_tenant_context(user, fy_id=DEFAULT_FY)
            if not ctx:
                self._send_json(403, {'success': False, 'error': 'Firm workspace is inactive or missing.'})
                return
            fys_to_dump = tenant_manager.get_firm_fys(ctx['firm_id']) if req_fy == 'all' else [normalize_fy_id(req_fy) or DEFAULT_FY]
            fy_states = {}
            with ctx['mutation_lock']:
                for fy_item in fys_to_dump:
                    f_ctx = get_tenant_context(ctx['firm_id'], fy_item)
                    if f_ctx:
                        f_ctx['engine'].load()
                        fy_states[fy_item] = {
                            'invoices': f_ctx['engine'].invoices,
                            'credit_notes': f_ctx['engine'].credit_notes,
                            'ledger': f_ctx['engine'].ledger,
                        }
                primary_state = fy_states.get(DEFAULT_FY) or next(iter(fy_states.values()), {})
                backup_payload = {
                    'firm': ctx['meta'],
                    'exported_at': datetime.now().isoformat(),
                    'exported_by': user.get('username'),
                    'recon_state': primary_state,
                    'fy_states': fy_states,
                    'audit_log': ctx['audit_logger'].list_entries(limit=1000),
                }
            raw_bytes = json.dumps(backup_payload, indent=2).encode('utf-8')
            self.send_response(200)
            self.send_header('Content-Type', 'application/json')
            fname_prefix = 'GGL_Recon_Backup' if ctx['firm_id'] == PRIMARY_FIRM_ID else f"GGL_Recon_Backup_{ctx['firm_id']}"
            self.send_header('Content-Disposition', f'attachment; filename="{fname_prefix}_{datetime.now().strftime("%Y%m%d")}.json"')
            self.send_header('Cache-Control', 'no-cache, no-store, must-revalidate')
            self._send_security_headers()
            self.end_headers()
            self.wfile.write(raw_bytes)
        elif parsed_path == '/api/backup-zip':
            user = self._require_auth_api('manage_users')
            if not user:
                return
            ctx = self._get_current_tenant_context(user, fy_id=DEFAULT_FY)
            if not ctx:
                self._send_json(403, {'success': False, 'error': 'Firm workspace is inactive or missing.'})
                return
            buf = io.BytesIO()
            tdir = ctx['data_dir']
            fid = ctx['firm_id']
            fys = tenant_manager.get_firm_fys(fid)
            with ctx['mutation_lock']:
                with zipfile.ZipFile(buf, 'w', compression=zipfile.ZIP_DEFLATED) as zf:
                    manifest = {
                        'firm': ctx['meta'],
                        'financial_years': fys,
                        'exported_at': datetime.now().isoformat(),
                        'exported_by': user.get('username'),
                        'cloud_sync': cloud_sync.get_status(),
                    }
                    zf.writestr('manifest.json', json.dumps(manifest, indent=2))
                    for fy_item in fys:
                        rel_s = tenant_manager.get_state_rel_name(fy_item)
                        full_s = os.path.join(tdir, rel_s)
                        if os.path.isfile(full_s):
                            zf.write(full_s, arcname=rel_s)
                    audit_p = os.path.join(tdir, 'audit_log.json')
                    if os.path.isfile(audit_p):
                        zf.write(audit_p, arcname='audit_log.json')
                    pdf_dir = ctx['pdf_store_dir']
                    if os.path.isdir(pdf_dir):
                        for fn in sorted(os.listdir(pdf_dir)):
                            fp = os.path.join(pdf_dir, fn)
                            if os.path.isfile(fp) and fn.lower().endswith('.pdf'):
                                zf.write(fp, arcname=f"pdf_store/{fn}")
            zip_bytes = buf.getvalue()
            self.send_response(200)
            self.send_header('Content-Type', 'application/zip')
            fname_prefix = 'GGL_Full_Backup' if fid == PRIMARY_FIRM_ID else f"GGL_Full_Backup_{fid}"
            self.send_header('Content-Disposition', f'attachment; filename="{fname_prefix}_{datetime.now().strftime("%Y%m%d")}.zip"')
            self.send_header('Cache-Control', 'no-cache, no-store, must-revalidate')
            self._send_security_headers()
            self.end_headers()
            self.wfile.write(zip_bytes)
        elif parsed_path == '/api/view-pdf':
            user = self._get_current_user()
            ctx = self._get_current_tenant_context(user)
            if not user or not ctx:
                self._redirect('/login')
                return
            raw_doc = query_params.get('doc', [''])[0].strip()
            if '..' in raw_doc or '/' in raw_doc or '\\' in raw_doc or '\x00' in raw_doc:
                self.send_error(400, "Invalid document parameter")
                return
            clean_doc = os.path.basename(raw_doc).strip()
            if not clean_doc or clean_doc in ['.', '..']:
                self.send_error(400, "Invalid document parameter")
                return

            t_pdf_dir = ctx['pdf_store_dir']
            pdf_path = os.path.join(t_pdf_dir, f"{clean_doc}.pdf")
            if not os.path.exists(pdf_path) and os.path.isdir(t_pdf_dir):
                for f in os.listdir(t_pdf_dir):
                    if clean_doc and (clean_doc in f or f.startswith(clean_doc)):
                        pdf_path = os.path.join(t_pdf_dir, f)
                        break

            real_store = os.path.realpath(t_pdf_dir)
            real_target = os.path.realpath(pdf_path)
            is_inside = False
            try:
                is_inside = os.path.commonpath([real_store, real_target]) == real_store and real_target != real_store
            except ValueError:
                is_inside = False

            if is_inside and os.path.isfile(real_target):
                self.send_response(200)
                self.send_header('Content-Type', 'application/pdf')
                self.send_header('Content-Disposition', f'inline; filename="{os.path.basename(real_target)}"')
                self.send_header('Cache-Control', 'private, max-age=3600')
                self._send_security_headers()
                self.end_headers()
                with open(real_target, 'rb') as f:
                    self.wfile.write(f.read())
            else:
                self.send_error(404, f"PDF for document {clean_doc} not found")
        elif parsed_path == '/api/download-excel':
            user = self._get_current_user()
            req_fy = query_params.get('fy', [DEFAULT_FY])[0]
            ctx = self._get_current_tenant_context(user, fy_id=req_fy)
            if not user or not ctx:
                self._redirect('/login')
                return
            fy_meta = dict(ctx['meta'])
            fy_meta['fy_label'] = ctx['fy_label']
            with ctx['mutation_lock']:
                ctx['engine'].load()
                generate_reconciliation_workbook(ctx['engine'], ctx['excel_path'], firm_meta=fy_meta)
            if os.path.exists(ctx['excel_path']):
                self.send_response(200)
                self.send_header('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
                dl_name = f"GGL_Master_Reconciliation_{ctx['fy']}.xlsx" if (ctx['firm_id'] == PRIMARY_FIRM_ID and ctx['fy'] != DEFAULT_FY) else ('GGL_Master_Reconciliation.xlsx' if ctx['firm_id'] == PRIMARY_FIRM_ID else f"GGL_Master_Reconciliation_{ctx['firm_id']}_{ctx['fy']}.xlsx")
                self.send_header('Content-Disposition', f'attachment; filename="{dl_name}"')
                self._send_security_headers()
                self.end_headers()
                with open(ctx['excel_path'], 'rb') as f:
                    self.wfile.write(f.read())
            else:
                self.send_error(404, "Excel file not found")
        elif parsed_path == '/api/download-claim-pdf':
            user = self._get_current_user()
            req_fy = query_params.get('fy', [DEFAULT_FY])[0]
            ctx = self._get_current_tenant_context(user, fy_id=req_fy)
            if not user or not ctx:
                self._redirect('/login')
                return
            fy_meta = dict(ctx['meta'])
            fy_meta['fy_label'] = ctx['fy_label']
            with ctx['mutation_lock']:
                ctx['engine'].load()
                generate_monthly_claim_pdf(ctx['engine'], ctx['claim_pdf_path'], firm_meta=fy_meta)
            if os.path.exists(ctx['claim_pdf_path']):
                self.send_response(200)
                self.send_header('Content-Type', 'application/pdf')
                dl_pdf_name = 'GGL_Rate_Difference_Claim_Report_FY26-27.pdf' if (ctx['firm_id'] == PRIMARY_FIRM_ID and ctx['fy'] == DEFAULT_FY) else f"GGL_Rate_Difference_Claim_Report_{ctx['firm_id']}_{ctx['fy']}.pdf"
                self.send_header('Content-Disposition', f'inline; filename="{dl_pdf_name}"')
                self.send_header('Cache-Control', 'no-cache, no-store, must-revalidate')
                self._send_security_headers()
                self.end_headers()
                with open(ctx['claim_pdf_path'], 'rb') as f:
                    self.wfile.write(f.read())
            else:
                self.send_error(500, "Error generating claim PDF")
        else:
            self.send_error(404)

    def do_POST(self):
        parsed_path = urlparse(self.path).path
        if not self._verify_same_origin():
            self._send_json(403, {'success': False, 'error': 'Cross-origin request blocked (CSRF protection).'})
            return

        if parsed_path == '/api/login':
            req, err = self._read_json_body()
            if err:
                msg, code = err
                self._send_json(code, {'success': False, 'error': msg})
                return
            res, auth_err = auth_manager.authenticate(
                req.get('username', ''),
                req.get('password', ''),
                remember=bool(req.get('remember', False)),
                client_ip=self._get_client_ip(),
                firm_id=req.get('firm_id', ''),
                tenant_manager=tenant_manager,
            )
            if auth_err:
                if res and res.get('rate_limited'):
                    self._send_json(429, {'success': False, 'error': auth_err}, extra_headers=[('Retry-After', str(res.get('retry_after', 60)))])
                else:
                    self._send_json(401, {'success': False, 'error': auth_err})
                return
            sec_flag = self._cookie_security_flags()
            cookie_val = f"ggl_session={res['token']}; Path=/; HttpOnly; SameSite=Lax; Max-Age={res['ttl']}{sec_flag}"
            self._send_json(200, {'success': True, 'user': res['user']}, extra_headers=[('Set-Cookie', cookie_val)])
            return

        if parsed_path == '/api/logout':
            token = self._get_session_token()
            if token:
                auth_manager.logout(token)
            sec_flag = self._cookie_security_flags()
            clear_cookie = f"ggl_session=; Path=/; HttpOnly; SameSite=Lax; Max-Age=0{sec_flag}"
            self._send_json(200, {'success': True}, extra_headers=[('Set-Cookie', clear_cookie)])
            return

        if parsed_path == '/api/change-password':
            user = self._require_auth_api('view')
            if not user:
                return
            ctx = self._get_current_tenant_context(user)
            if not ctx:
                self._send_json(403, {'success': False, 'error': 'Firm workspace is inactive or missing.'})
                return
            req, err = self._read_json_body()
            if err:
                msg, code = err
                self._send_json(code, {'success': False, 'error': msg})
                return
            ok, msg = auth_manager.change_own_password(
                user['username'],
                req.get('current_password', ''),
                req.get('new_password', ''),
                firm_id=user['firm_id'],
            )
            if ok:
                _, synced, sync_info = _record_and_sync(
                    user, 'PASSWORD_CHANGE', 'security', f"User '{user['username']}'",
                    f"Account '{user['username']}' updated its password.",
                    ctx=ctx,
                    root_sync_paths=['users.json'],
                    client_ip=self._get_client_ip(),
                )
                self._send_json(200, {'success': True, 'message': msg, 'cloud_synced': synced})
            else:
                self._send_json(400, {'success': False, 'error': msg})
            return

        if parsed_path == '/api/forgot-password':
            req, err = self._read_json_body()
            if err:
                msg, code = err
                self._send_json(code, {'success': False, 'error': msg})
                return
            match_user = auth_manager.lookup_user_for_reset(
                username=req.get('username', ''),
                email=req.get('email', ''),
                firm_id=req.get('firm_id', ''),
                tenant_manager=tenant_manager,
            )
            if match_user and mailer.is_configured():
                raw_tok, u_pub, tok_err = auth_manager.create_reset_token(
                    match_user['username'], firm_id=match_user['firm_id'], purpose='reset', ttl_seconds=1800
                )
                if raw_tok and not tok_err:
                    f_ctx = get_tenant_context(match_user['firm_id'], DEFAULT_FY) or PRIMARY_CTX
                    _deliver_reset_or_invite(
                        _build_app_base_url(self), u_pub, f_ctx['meta'], raw_tok, purpose='reset'
                    )
                    _record_and_sync(
                        u_pub, 'PASSWORD_RESET_EMAIL', 'security', f"User '{u_pub['username']}'",
                        f"Sent self-service password reset email to registered address.",
                        ctx=f_ctx, root_sync_paths=['users.json'], client_ip=self._get_client_ip(),
                    )
            self._send_json(200, {
                'success': True,
                'message': 'If that Login ID and registered email match an active account (and SMTP email is configured), a reset link has been sent. Otherwise ask your firm Admin for a one-time reset link.'
            })
            return

        if parsed_path == '/api/reset-password':
            req, err = self._read_json_body()
            if err:
                msg, code = err
                self._send_json(code, {'success': False, 'error': msg})
                return
            u_done, r_err = auth_manager.complete_reset_password(
                req.get('token', ''),
                req.get('new_password', ''),
            )
            if r_err or not u_done:
                self._send_json(400, {'success': False, 'error': r_err or 'Invalid or expired token.'})
                return
            f_ctx = get_tenant_context(u_done['firm_id'], DEFAULT_FY) or PRIMARY_CTX
            _record_and_sync(
                u_done, 'PASSWORD_RESET', 'security', f"User '{u_done['username']}'",
                f"Account '{u_done['username']}' completed password setup/reset via one-time link.",
                ctx=f_ctx, root_sync_paths=['users.json'], client_ip=self._get_client_ip(),
            )
            redir = '/login' if u_done['firm_id'] == PRIMARY_FIRM_ID else f"/firm/{quote(u_done['firm_id'])}"
            self._send_json(200, {'success': True, 'redirect_url': redir})
            return

        if parsed_path == '/api/users/create':
            user = self._require_auth_api('manage_users')
            if not user:
                return
            ctx = self._get_current_tenant_context(user)
            if not ctx:
                self._send_json(403, {'success': False, 'error': 'Firm workspace is inactive or missing.'})
                return
            req, err = self._read_json_body()
            if err:
                msg, code = err
                self._send_json(code, {'success': False, 'error': msg})
                return
            email_val = (req.get('email') or '').strip().lower()
            pwd_val = req.get('password') or ''
            auto_gen = False
            if not pwd_val and email_val:
                pwd_val = os.urandom(12).hex()
                auto_gen = True
            created, c_err = auth_manager.create_user(
                req.get('username', ''),
                req.get('name', ''),
                req.get('role', 'viewer'),
                pwd_val,
                firm_id=user['firm_id'],
                email=email_val,
            )
            if c_err:
                self._send_json(400, {'success': False, 'error': c_err})
            else:
                invite_url = None
                emailed = False
                if auto_gen or email_val:
                    raw_tok, _, _ = auth_manager.create_reset_token(
                        created['username'], firm_id=user['firm_id'], purpose='onboarding', ttl_seconds=86400
                    )
                    if raw_tok:
                        invite_url, emailed, _ = _deliver_reset_or_invite(
                            _build_app_base_url(self), created, ctx['meta'], raw_tok, purpose='onboarding'
                        )
                _record_and_sync(
                    user, 'USER_CREATE', 'security', f"User '{created['username']}'",
                    f"Created user '{created['username']}' with role '{created['role']}'.",
                    changes=[{'field': 'role', 'label': 'Initial Role', 'old_value': '-', 'new_value': created['role']}],
                    ctx=ctx,
                    root_sync_paths=['users.json'],
                    client_ip=self._get_client_ip(),
                )
                self._send_json(200, {'success': True, 'user': created, 'invite_url': invite_url, 'emailed': emailed})
            return

        if parsed_path == '/api/users/invite-link':
            user = self._require_auth_api('manage_users')
            if not user:
                return
            ctx = self._get_current_tenant_context(user)
            if not ctx:
                self._send_json(403, {'success': False, 'error': 'Firm workspace is inactive or missing.'})
                return
            req, err = self._read_json_body()
            if err:
                msg, code = err
                self._send_json(code, {'success': False, 'error': msg})
                return
            raw_tok, target_u, t_err = auth_manager.create_reset_token(
                req.get('username', ''), firm_id=user['firm_id'], purpose='reset', ttl_seconds=86400
            )
            if t_err or not raw_tok:
                self._send_json(400, {'success': False, 'error': t_err or 'Could not create link.'})
                return
            reset_url, emailed, email_info = _deliver_reset_or_invite(
                _build_app_base_url(self), target_u, ctx['meta'], raw_tok, purpose='reset'
            )
            _record_and_sync(
                user, 'USER_RESET_LINK', 'security', f"User '{target_u['username']}'",
                f"Generated 24h password reset link for '{target_u['username']}' (emailed={emailed}).",
                ctx=ctx, root_sync_paths=['users.json'], client_ip=self._get_client_ip(),
            )
            self._send_json(200, {'success': True, 'reset_url': reset_url, 'emailed': emailed, 'email_info': email_info})
            return

        if parsed_path == '/api/users/update':
            user = self._require_auth_api('manage_users')
            if not user:
                return
            ctx = self._get_current_tenant_context(user)
            if not ctx:
                self._send_json(403, {'success': False, 'error': 'Firm workspace is inactive or missing.'})
                return
            req, err = self._read_json_body()
            if err:
                msg, code = err
                self._send_json(code, {'success': False, 'error': msg})
                return
            fid = user['firm_id']
            target_uname = (req.get('username', '') or '').strip().lower()
            before_user = next((u for u in auth_manager.list_users(firm_id=fid) if u['username'] == target_uname), None)
            updated, u_err = auth_manager.update_user(
                user['username'],
                req.get('username', ''),
                role=req.get('role'),
                name=req.get('name'),
                active=req.get('active'),
                new_password=req.get('new_password'),
                firm_id=fid,
                email=req.get('email'),
            )
            if u_err:
                self._send_json(400, {'success': False, 'error': u_err})
            else:
                changes = []
                if before_user:
                    if before_user.get('role') != updated.get('role'):
                        changes.append({'field': 'role', 'label': 'Role', 'old_value': before_user.get('role'), 'new_value': updated.get('role')})
                    if before_user.get('active') != updated.get('active'):
                        changes.append({'field': 'active', 'label': 'Status', 'old_value': str(before_user.get('active')), 'new_value': str(updated.get('active'))})
                if req.get('new_password'):
                    changes.append({'field': 'password', 'label': 'Password Reset', 'old_value': '****', 'new_value': 'Updated by Admin'})
                _record_and_sync(
                    user, 'USER_UPDATE', 'security', f"User '{updated['username']}'",
                    f"Updated user '{updated['username']}' settings.",
                    changes=changes,
                    ctx=ctx,
                    root_sync_paths=['users.json'],
                    client_ip=self._get_client_ip(),
                )
                self._send_json(200, {'success': True, 'user': updated})
            return

        if parsed_path == '/api/users/delete':
            user = self._require_auth_api('manage_users')
            if not user:
                return
            ctx = self._get_current_tenant_context(user)
            if not ctx:
                self._send_json(403, {'success': False, 'error': 'Firm workspace is inactive or missing.'})
                return
            req, err = self._read_json_body()
            if err:
                msg, code = err
                self._send_json(code, {'success': False, 'error': msg})
                return
            ok, msg = auth_manager.delete_user(user['username'], req.get('username', ''), firm_id=user['firm_id'])
            if ok:
                target_u = (req.get('username', '') or '').strip().lower()
                _record_and_sync(
                    user, 'USER_DELETE', 'security', f"User '{target_u}'",
                    f"Deleted user account '{target_u}'.",
                    ctx=ctx,
                    root_sync_paths=['users.json'],
                    client_ip=self._get_client_ip(),
                )
                self._send_json(200, {'success': True, 'message': msg})
            else:
                self._send_json(400, {'success': False, 'error': msg})
            return

        if parsed_path == '/api/firms/create':
            user = self._require_auth_api('manage_firms')
            if not user:
                return
            if not user.get('is_platform_owner'):
                self._send_json(403, {'success': False, 'error': 'Only the Platform Owner can onboard SaaS firms.'})
                return
            req, err = self._read_json_body()
            if err:
                msg, code = err
                self._send_json(code, {'success': False, 'error': msg})
                return
            admin_uname = (req.get('admin_username') or '').strip().lower()
            admin_email = (req.get('admin_email') or '').strip().lower()
            admin_pwd = req.get('admin_password') or ''
            admin_name = (req.get('admin_name') or '').strip()
            auto_gen = False
            if not admin_pwd and admin_email:
                admin_pwd = os.urandom(12).hex()
                auto_gen = True
            if not admin_uname or not admin_uname.replace('_', '').replace('-', '').replace('.', '').isalnum():
                self._send_json(400, {'success': False, 'error': 'Initial Admin Login ID must be alphanumeric (letters, numbers, _, -, . allowed).'})
                return
            if len(admin_pwd) < 4:
                self._send_json(400, {'success': False, 'error': 'Initial Admin Password must be at least 4 characters (or supply an Admin Email).'})
                return

            created_firm, f_err = tenant_manager.create_firm(
                req.get('firm_id', ''),
                req.get('firm_name', ''),
                tagline=req.get('tagline', ''),
                customer_no=req.get('customer_no', ''),
                gstin=req.get('gstin', ''),
            )
            if f_err:
                self._send_json(400, {'success': False, 'error': f_err})
                return

            new_fid = created_firm['firm_id']
            new_admin, u_err = auth_manager.create_user(
                admin_uname,
                admin_name or f"{created_firm['firm_name']} Admin",
                'admin',
                admin_pwd,
                firm_id=new_fid,
                email=admin_email,
            )
            if u_err:
                self._send_json(400, {'success': False, 'error': u_err})
                return

            new_ctx = get_tenant_context(new_fid, DEFAULT_FY)
            new_prefix = new_ctx['sync_prefix'] if new_ctx else f"tenants/{new_fid}/"
            invite_url = None
            emailed = False
            if auto_gen or admin_email:
                raw_tok, _, _ = auth_manager.create_reset_token(
                    new_admin['username'], firm_id=new_fid, purpose='onboarding', ttl_seconds=86400
                )
                if raw_tok:
                    invite_url, emailed, _ = _deliver_reset_or_invite(
                        _build_app_base_url(self), new_admin, created_firm, raw_tok, purpose='onboarding'
                    )
            if new_ctx:
                new_ctx['audit_logger'].record(
                    user={'username': 'platform', 'name': 'Platform Provisioner', 'role': 'admin'},
                    action='FIRM_PROVISIONED',
                    category='security',
                    target=f"Firm '{created_firm['firm_name']}' ({new_fid})",
                    summary=f"Isolated SaaS workspace provisioned with initial admin '{new_admin['username']}'.",
                    changes=[{'field': 'firm_id', 'label': 'Workspace ID', 'old_value': '-', 'new_value': new_fid}],
                    client_ip=self._get_client_ip(),
                    cloud_synced=cloud_sync.is_enabled(),
                )
            _record_and_sync(
                user, 'SAAS_FIRM_CREATE', 'security', f"Firm '{created_firm['firm_name']}' ({new_fid})",
                f"Onboarded SaaS client firm '{created_firm['firm_name']}' (ID: {new_fid}, Admin: {new_admin['username']}).",
                changes=[
                    {'field': 'firm_id', 'label': 'Firm ID', 'old_value': '-', 'new_value': new_fid},
                    {'field': 'admin_username', 'label': 'Admin User', 'old_value': '-', 'new_value': new_admin['username']},
                ],
                ctx=PRIMARY_CTX,
                root_sync_paths=[
                    'firms.json',
                    'users.json',
                    f"{new_prefix}recon_state.json",
                    f"{new_prefix}audit_log.json",
                ],
                client_ip=self._get_client_ip(),
            )
            self._send_json(200, {'success': True, 'firm': created_firm, 'admin_user': new_admin, 'invite_url': invite_url, 'emailed': emailed})
            return

        if parsed_path == '/api/firms/invite-link':
            user = self._require_auth_api('manage_firms')
            if not user or not user.get('is_platform_owner'):
                if user:
                    self._send_json(403, {'success': False, 'error': 'Only Platform Owner allowed.'})
                return
            req, err = self._read_json_body()
            if err:
                msg, code = err
                self._send_json(code, {'success': False, 'error': msg})
                return
            fid = normalize_firm_id(req.get('firm_id', ''))
            f_meta = tenant_manager.get_firm(fid)
            if not f_meta:
                self._send_json(404, {'success': False, 'error': 'Firm not found.'})
                return
            f_admins = [u for u in auth_manager.list_users(firm_id=fid) if u.get('role') == 'admin' and u.get('active', True)]
            if not f_admins:
                self._send_json(400, {'success': False, 'error': f"No active admin user found in firm '{fid}'."})
                return
            target_admin = f_admins[0]
            raw_tok, target_pub, t_err = auth_manager.create_reset_token(
                target_admin['username'], firm_id=fid, purpose='onboarding', ttl_seconds=86400
            )
            if t_err or not raw_tok:
                self._send_json(400, {'success': False, 'error': t_err or 'Could not create invite link.'})
                return
            reset_url, emailed, email_info = _deliver_reset_or_invite(
                _build_app_base_url(self), target_pub, f_meta, raw_tok, purpose='onboarding'
            )
            _record_and_sync(
                user, 'SAAS_INVITE_LINK', 'security', f"Firm '{fid}' ({target_pub['username']})",
                f"Generated onboarding/reset link for '{target_pub['username']}' in firm '{fid}' (emailed={emailed}).",
                ctx=PRIMARY_CTX, root_sync_paths=['users.json'], client_ip=self._get_client_ip(),
            )
            self._send_json(200, {'success': True, 'username': target_pub['username'], 'reset_url': reset_url, 'emailed': emailed, 'email_info': email_info})
            return

        if parsed_path == '/api/firms/add-fy':
            user = self._require_auth_api('edit_rates')
            if not user:
                return
            ctx = self._get_current_tenant_context(user)
            if not ctx:
                self._send_json(403, {'success': False, 'error': 'Firm workspace is inactive or missing.'})
                return
            req, err = self._read_json_body()
            if err:
                msg, code = err
                self._send_json(code, {'success': False, 'error': msg})
                return
            new_fy, fy_err = tenant_manager.add_firm_fy(ctx['firm_id'], req.get('fy', ''))
            if fy_err:
                self._send_json(400, {'success': False, 'error': fy_err})
                return
            new_ctx = get_tenant_context(ctx['firm_id'], new_fy)
            _record_and_sync(
                user, 'FY_CREATED', 'security', f"Financial Year {fy_display_label(new_fy)}",
                f"Opened isolated Financial Year workspace {fy_display_label(new_fy)} for '{ctx['meta'].get('firm_name')}'.",
                ctx=new_ctx,
                sync_paths=[new_ctx['state_rel']],
                root_sync_paths=['firms.json'],
                client_ip=self._get_client_ip(),
            )
            self._send_json(200, {'success': True, 'fy': new_fy, 'fy_label': fy_display_label(new_fy)})
            return

        if parsed_path == '/api/firms/update':
            user = self._require_auth_api('manage_firms')
            if not user:
                return
            if not user.get('is_platform_owner'):
                self._send_json(403, {'success': False, 'error': 'Only the Platform Owner can update SaaS firms.'})
                return
            req, err = self._read_json_body()
            if err:
                msg, code = err
                self._send_json(code, {'success': False, 'error': msg})
                return
            fid = req.get('firm_id', '')
            updated_firm, f_err = tenant_manager.update_firm(
                fid,
                firm_name=req.get('firm_name'),
                tagline=req.get('tagline'),
                customer_no=req.get('customer_no'),
                gstin=req.get('gstin'),
                fy_label=req.get('fy_label'),
                active=req.get('active'),
            )
            if f_err:
                self._send_json(400, {'success': False, 'error': f_err})
                return
            if req.get('active') is False:
                auth_manager.revoke_firm_sessions(updated_firm['firm_id'])
            get_tenant_context(updated_firm['firm_id'], DEFAULT_FY)
            _record_and_sync(
                user, 'SAAS_FIRM_UPDATE', 'security', f"Firm '{updated_firm['firm_name']}' ({updated_firm['firm_id']})",
                f"Updated SaaS firm '{updated_firm['firm_name']}' (Active: {updated_firm.get('active', True)}).",
                ctx=PRIMARY_CTX,
                root_sync_paths=['firms.json'],
                client_ip=self._get_client_ip(),
            )
            self._send_json(200, {'success': True, 'firm': updated_firm})
            return

        if parsed_path == '/api/audit-log/restore':
            user = self._require_auth_api('manage_users')
            if not user:
                return
            req, err = self._read_json_body()
            if err:
                msg, code = err
                self._send_json(code, {'success': False, 'error': msg})
                return
            ctx = self._get_current_tenant_context(user, fy_id=req.get('fy', DEFAULT_FY))
            if not ctx:
                self._send_json(403, {'success': False, 'error': 'Firm workspace is inactive or missing.'})
                return
            entry_id = req.get('entry_id', '')
            entry = ctx['audit_logger'].get_entry(entry_id)
            if not entry or not entry.get('snapshot') or not entry['snapshot'].get('invoice_no'):
                self._send_json(404, {'success': False, 'error': 'Restorable rate snapshot not found for this entry.'})
                return
            snap = entry['snapshot']
            inv_no = snap['invoice_no']
            t_engine = ctx['engine']
            with ctx['mutation_lock']:
                t_engine.load()
                if inv_no not in t_engine.invoices:
                    self._send_json(404, {'success': False, 'error': f"Invoice #{inv_no} not found in {ctx['fy_label']}."})
                    return

                cur_inv = t_engine.invoices[inv_no]
                cur_snapshot = _snapshot_invoice_rates(cur_inv)

                t_engine.set_agreed_rates_and_surcharges(
                    inv_no,
                    rates=snap.get('rates', {}),
                    agreed_fe_rate=snap.get('agreed_fe_rate'),
                    agreed_fe=snap.get('agreed_fe'),
                    agreed_pms_rate=snap.get('agreed_pms_rate'),
                    agreed_pms=snap.get('agreed_pms'),
                )
                fy_meta = dict(ctx['meta'])
                fy_meta['fy_label'] = ctx['fy_label']
                generate_reconciliation_workbook(t_engine, ctx['excel_path'], firm_meta=fy_meta)
                new_inv = t_engine.invoices[inv_no]
                changes = _build_invoice_rate_changes(cur_snapshot, new_inv)

                _, synced, sync_info = _record_and_sync(
                    user, 'RATE_RESTORE', 'rates',
                    f"Invoice #{inv_no} ({new_inv.get('month_key', '')})",
                    f"Restored Invoice #{inv_no} rates from audit entry {entry.get('timestamp_ist', entry_id)}.",
                    changes=changes,
                    snapshot=cur_snapshot,
                    sync_paths=[ctx['state_rel']],
                    ctx=ctx,
                    client_ip=self._get_client_ip(),
                )
                state_out = get_full_state_dict(user=user, ctx=ctx)
            self._send_json(200, {
                'success': True,
                'message': f"Restored Invoice #{inv_no} rates",
                'cloud_synced': synced,
                'cloud_info': sync_info,
                'state': state_out,
            })
            return

        if parsed_path == '/api/save-rates':
            user = self._require_auth_api('edit_rates')
            if not user:
                return
            req, err = self._read_json_body()
            if err:
                msg, code = err
                self._send_json(code, {'success': False, 'error': msg})
                return
            ctx = self._get_current_tenant_context(user, fy_id=req.get('fy', DEFAULT_FY))
            if not ctx:
                self._send_json(403, {'success': False, 'error': 'Firm workspace is inactive or missing.'})
                return

            inv_no = req.get('invoice_no')
            rates = req.get('rates', {})
            agreed_fe_rate = req.get('agreed_fe_rate')
            agreed_fe = req.get('agreed_fe')
            agreed_pms_rate = req.get('agreed_pms_rate')
            agreed_pms = req.get('agreed_pms')
            confirm_unchanged = bool(req.get('confirm_unchanged', False))

            t_engine = ctx['engine']
            with ctx['mutation_lock']:
                t_engine.load()
                if not inv_no or inv_no not in t_engine.invoices:
                    self._send_json(404, {'success': False, 'error': f"Invoice #{inv_no} not found in {ctx['fy_label']}."})
                    return

                prev_inv = t_engine.invoices[inv_no]
                old_snapshot = _snapshot_invoice_rates(prev_inv)

                try:
                    t_engine.set_agreed_rates_and_surcharges(
                        inv_no,
                        rates=rates,
                        agreed_fe_rate=agreed_fe_rate,
                        agreed_fe=agreed_fe,
                        agreed_pms_rate=agreed_pms_rate,
                        agreed_pms=agreed_pms,
                        confirm_unchanged=confirm_unchanged
                    )
                    fy_meta = dict(ctx['meta'])
                    fy_meta['fy_label'] = ctx['fy_label']
                    generate_reconciliation_workbook(t_engine, ctx['excel_path'], firm_meta=fy_meta)
                    new_inv = t_engine.invoices[inv_no]
                    changes = _build_invoice_rate_changes(old_snapshot, new_inv)

                    m_key = new_inv.get('month_key') or new_inv.get('invoice_date', '')[:7]
                    if not changes and old_snapshot.get('rates_assumed') and not new_inv.get('rates_assumed'):
                        changes.append({
                            'field': 'rate_source',
                            'label': 'Rate Confirmation',
                            'old_value': 'Assumed (Recent Rate)',
                            'new_value': 'Confirmed by User',
                        })
                    summary_txt = (
                        ', '.join(f"{c['label']}: {c['old_value']} → {c['new_value']}" for c in changes[:3])
                        if changes else f"Saved Invoice #{inv_no} ({m_key}) rates (no net change)."
                    )
                    _, synced, sync_info = _record_and_sync(
                        user,
                        'RATE_UPDATE',
                        'rates',
                        f"Invoice #{inv_no} ({m_key})",
                        summary_txt,
                        changes=changes,
                        snapshot=old_snapshot if changes else None,
                        sync_paths=[ctx['state_rel']],
                        ctx=ctx,
                        client_ip=self._get_client_ip(),
                    )
                    res = {
                        'success': True,
                        'cloud_synced': synced,
                        'cloud_info': sync_info,
                        'state': get_full_state_dict(user=user, ctx=ctx),
                    }
                except Exception as e:
                    res = {'success': False, 'error': f'Error saving agreed rates: {str(e)}'}

            self._send_json(200, res)

        elif parsed_path in ['/api/upload-document', '/api/upload-bill', '/api/upload-cn', '/api/upload-ledger']:
            user = self._require_auth_api('upload_docs')
            if not user:
                return
            query_p = parse_qs(urlparse(self.path).query)
            req_fy = query_p.get('fy', [DEFAULT_FY])[0]
            ctx = self._get_current_tenant_context(user, fy_id=req_fy)
            if not ctx:
                self._send_json(403, {'success': False, 'error': 'Firm workspace is inactive or missing.'})
                return
            file_bytes, up_err = self._parse_multipart_file()
            if up_err:
                msg, code = up_err
                self._send_json(code if code == 413 else 200, {'success': False, 'error': msg})
                return

            if not file_bytes or len(file_bytes) == 0:
                self._send_json(200, {'success': False, 'error': 'The uploaded file is empty (0 bytes). Please upload a valid GGL PDF document.'})
                return

            if not file_bytes.startswith(b'%PDF'):
                self._send_json(200, {'success': False, 'error': 'Invalid file format: Only official PDF files (file must begin with %PDF) are accepted.'})
                return

            t_engine = ctx['engine']
            t_pdf_dir = ctx['pdf_store_dir']
            t_upload_dir = ctx['upload_dir']
            os.makedirs(t_pdf_dir, exist_ok=True)
            os.makedirs(t_upload_dir, exist_ok=True)

            with ctx['mutation_lock']:
                t_engine.load()
                # 1. Byte-level hash check against existing firm-scoped PDF store
                incoming_hash = hashlib.sha256(file_bytes).hexdigest()
                for existing_file in os.listdir(t_pdf_dir):
                    existing_path = os.path.join(t_pdf_dir, existing_file)
                    if os.path.isfile(existing_path):
                        try:
                            with open(existing_path, 'rb') as ef:
                                if hashlib.sha256(ef.read()).hexdigest() == incoming_hash:
                                    res = {
                                        'success': False,
                                        'is_duplicate': True,
                                        'error': f"Identical PDF Detected: This file matches '{existing_file}' already stored in your workspace. Upload declined to protect record consistency."
                                    }
                                    self._send_json(200, res)
                                    return
                        except Exception:
                            pass

                filename = f"upload_{datetime.now().strftime('%Y%m%d_%H%M%S_%f')}.pdf"
                dest_path = os.path.join(t_upload_dir, filename)
                with open(dest_path, 'wb') as f:
                    f.write(file_bytes)

                try:
                    # Determine document type (auto-detect for unified /api/upload-document)
                    if parsed_path == '/api/upload-bill':
                        doc_kind = 'bill'
                    elif parsed_path == '/api/upload-cn':
                        doc_kind = 'cn'
                    elif parsed_path == '/api/upload-ledger':
                        doc_kind = 'ledger'
                    else:
                        try:
                            doc_kind = classify_pdf_type(dest_path)
                        except Exception as e:
                            self._send_json(200, {'success': False, 'error': f"Failed to inspect PDF: {str(e)}"})
                            return

                    if not doc_kind:
                        self._send_json(200, {
                            'success': False,
                            'error': 'Unrecognized PDF format: Please upload an official GGL Tax Invoice, Credit Note, or Statement of Account PDF.'
                        })
                        return

                    res = {'success': False, 'error': 'Unable to process document.'}
                    if doc_kind == 'bill':
                        try:
                            inv = parse_invoice_pdf(dest_path)
                        except Exception as e:
                            res = {'success': False, 'error': f"Failed to parse invoice PDF: {str(e)}. Please check if file is damaged or password-protected."}
                            inv = None

                        if inv:
                            inv_no = inv.get('invoice_no')
                            inv_fy = infer_fy_from_date(inv.get('invoice_date', ''))
                            ok_lock, lock_err, lock_sync = _verify_and_lock_customer_pdf(ctx, inv, user, self._get_client_ip())
                            if not ok_lock:
                                res = {'success': False, 'is_customer_locked': True, 'error': lock_err}
                            elif inv_fy and inv_fy != ctx['fy']:
                                res = {
                                    'success': False,
                                    'error': f"Financial Year Mismatch: Invoice #{inv_no} is dated {inv.get('invoice_date')} ({fy_display_label(inv_fy)}), whereas your workspace is viewing {ctx['fy_label']}. Please open or switch to {fy_display_label(inv_fy)} at the top first."
                                }
                            elif not inv_no:
                                res = {'success': False, 'error': 'Could not extract a valid invoice number from the uploaded PDF.'}
                            elif inv_no in t_engine.invoices:
                                existing = t_engine.invoices[inv_no]
                                res = {
                                    'success': False,
                                    'is_duplicate': True,
                                    'error': f"Duplicate Bill: Invoice #{inv_no} dated {existing.get('invoice_date')} (₹{existing.get('total_amount', 0):,.2f}) already exists in your records. Upload declined to protect ledger consistency."
                                }
                            else:
                                t_engine.add_invoice(inv)
                                fy_meta = dict(ctx['meta'])
                                fy_meta['fy_label'] = ctx['fy_label']
                                generate_reconciliation_workbook(t_engine, ctx['excel_path'], firm_meta=fy_meta)
                                shutil.copyfile(dest_path, os.path.join(t_pdf_dir, f"{inv_no}.pdf"))
                                up_date = datetime.now().strftime('%Y-%m-%d')
                                inv_changes = [
                                    {'field': 'invoice_no', 'label': 'Invoice Number', 'old_value': '-', 'new_value': f"#{inv_no}"},
                                    {'field': 'invoice_date', 'label': 'Invoice Date', 'old_value': '-', 'new_value': inv.get('invoice_date', '-')},
                                    {'field': 'uploaded_on', 'label': 'Uploaded On', 'old_value': '-', 'new_value': up_date},
                                    {'field': 'total_amount', 'label': 'Total Billed Amount', 'old_value': '-', 'new_value': f"₹{inv.get('total_amount', 0):,.2f} ({inv.get('total_sqmm', 0):,.2f} sqmm)"},
                                ]
                                if inv.get('rates_assumed'):
                                    assumed_str = ', '.join(
                                        f"Sr#{it.get('sr')} {it.get('mm')}mm {it.get('item_type')}: ₹{it.get('agreed_rate')}"
                                        for it in inv.get('items', [])
                                    )
                                    inv_changes.append({
                                        'field': 'assumed_rates',
                                        'label': 'Auto-Applied Assumed Rate',
                                        'old_value': 'None',
                                        'new_value': f"{assumed_str} (Expected Cost ₹{inv.get('actual_total', 0):,.2f})",
                                    })
                                _, synced, sync_info = _record_and_sync(
                                    user, 'UPLOAD_BILL', 'uploads', f"Invoice #{inv_no} ({inv.get('month_key', '')})",
                                    f"Uploaded Invoice #{inv_no} ({ctx['fy_label']}, Invoice Date: {inv.get('invoice_date')}, Uploaded On: {up_date}, Amount: ₹{inv.get('total_amount', 0):,.2f}).",
                                    changes=inv_changes,
                                    sync_paths=[ctx['state_rel'], f"pdf_store/{inv_no}.pdf"],
                                    ctx=ctx,
                                    root_sync_paths=lock_sync,
                                    client_ip=self._get_client_ip(),
                                )
                                inv_in_ledger = any(
                                    e.get('type') == 'INV' and str(e.get('doc_no', '')).strip() == str(inv_no).strip()
                                    for e in (t_engine.ledger.get('entries', []) if t_engine.ledger else [])
                                )
                                res = {'success': True, 'detected_type': 'bill', 'invoice': inv, 'in_ledger': inv_in_ledger, 'cloud_synced': synced}

                    elif doc_kind == 'cn':
                        try:
                            cn = parse_credit_note_pdf(dest_path)
                        except Exception as e:
                            res = {'success': False, 'error': f"Failed to parse credit note PDF: {str(e)}. Please check if file is damaged or password-protected."}
                            cn = None

                        if cn:
                            cn_no = cn.get('cn_no')
                            ok_lock, lock_err, lock_sync = _verify_and_lock_customer_pdf(ctx, cn, user, self._get_client_ip())
                            if not ok_lock:
                                res = {'success': False, 'is_customer_locked': True, 'error': lock_err}
                            elif not cn_no:
                                res = {'success': False, 'error': 'Could not extract a valid credit note number from the uploaded PDF.'}
                            elif cn_no in t_engine.credit_notes:
                                existing = t_engine.credit_notes[cn_no]
                                res = {
                                    'success': False,
                                    'is_duplicate': True,
                                    'error': f"Duplicate Credit Note: CN #{cn_no} dated {existing.get('cn_date')} (₹{existing.get('total_amount', 0):,.2f}) already exists in your records. Upload declined to prevent duplicate credit entries."
                                }
                            else:
                                t_engine.add_credit_note(cn)
                                fy_meta = dict(ctx['meta'])
                                fy_meta['fy_label'] = ctx['fy_label']
                                generate_reconciliation_workbook(t_engine, ctx['excel_path'], firm_meta=fy_meta)
                                shutil.copyfile(dest_path, os.path.join(t_pdf_dir, f"{cn_no}.pdf"))
                                up_date = datetime.now().strftime('%Y-%m-%d')
                                cn_changes = [
                                    {'field': 'cn_no', 'label': 'Credit Note Number', 'old_value': '-', 'new_value': f"#{cn_no}"},
                                    {'field': 'cn_date', 'label': 'CN Date', 'old_value': '-', 'new_value': cn.get('cn_date', '-')},
                                    {'field': 'uploaded_on', 'label': 'Uploaded On', 'old_value': '-', 'new_value': up_date},
                                    {'field': 'cn_type', 'label': 'Type / Ref Invoice', 'old_value': '-', 'new_value': f"{cn.get('cn_type', '-')} / {cn.get('ref_invoice') or cn.get('target_month') or '-'}"},
                                    {'field': 'total_amount', 'label': 'Credit Amount', 'old_value': '-', 'new_value': f"₹{cn.get('total_amount', 0):,.2f}"},
                                ]
                                _, synced, sync_info = _record_and_sync(
                                    user, 'UPLOAD_CN', 'uploads', f"CN #{cn_no} ({cn.get('cn_type', '')})",
                                    f"Uploaded Credit Note #{cn_no} ({ctx['fy_label']}, CN Date: {cn.get('cn_date')}, Uploaded On: {up_date}, Amount: ₹{cn.get('total_amount', 0):,.2f}).",
                                    changes=cn_changes,
                                    sync_paths=[ctx['state_rel'], f"pdf_store/{cn_no}.pdf"],
                                    ctx=ctx,
                                    root_sync_paths=lock_sync,
                                    client_ip=self._get_client_ip(),
                                )
                                cn_in_ledger = any(
                                    e.get('type') == 'CNT' and str(e.get('doc_no', '')).strip() == str(cn_no).strip()
                                    for e in (t_engine.ledger.get('entries', []) if t_engine.ledger else [])
                                )
                                res = {'success': True, 'detected_type': 'cn', 'credit_note': cn, 'in_ledger': cn_in_ledger, 'cloud_synced': synced}

                    else:  # ledger
                        try:
                            ledger_data = parse_ledger_pdf(dest_path)
                        except Exception as e:
                            res = {'success': False, 'error': f"Failed to parse ledger statement PDF: {str(e)}. Please check if file is damaged or password-protected."}
                            ledger_data = None

                        if ledger_data:
                            existing_entries = t_engine.ledger.get('entries', []) if t_engine.ledger else []
                            new_entries = ledger_data.get('entries', [])
                            ok_lock, lock_err, lock_sync = _verify_and_lock_customer_pdf(ctx, ledger_data, user, self._get_client_ip())

                            if not ok_lock:
                                res = {'success': False, 'is_customer_locked': True, 'error': lock_err}
                            elif not new_entries:
                                res = {'success': False, 'error': 'Could not extract valid ledger transactions from the uploaded PDF.'}
                            elif existing_entries and existing_entries == new_entries:
                                last_dt = existing_entries[-1].get('date', '')
                                res = {
                                    'success': False,
                                    'is_duplicate': True,
                                    'error': f"Identical Statement: This statement already contains all {len(existing_entries)} transactions up to {last_dt} (Closing Balance: ₹{t_engine.ledger.get('closing_balance', 0):,.2f}). No new entries found."
                                }
                            elif existing_entries and len(new_entries) < len(existing_entries) and all(e in existing_entries for e in new_entries):
                                last_dt = existing_entries[-1].get('date', '')
                                res = {
                                    'success': False,
                                    'is_duplicate': True,
                                    'error': f"Older Statement Detected: The uploaded statement only has {len(new_entries)} transactions, while your active ledger already has {len(existing_entries)} transactions up to {last_dt}. Upload declined to prevent rolling back newer records."
                                }
                            else:
                                prev_cnt = len(existing_entries)
                                prev_cb = t_engine.ledger.get('closing_balance', 0.0) if t_engine.ledger else 0.0
                                diff_count = max(0, len(new_entries) - prev_cnt)

                                t_engine.set_ledger(ledger_data)
                                fy_meta = dict(ctx['meta'])
                                fy_meta['fy_label'] = ctx['fy_label']
                                generate_reconciliation_workbook(t_engine, ctx['excel_path'], firm_meta=fy_meta)
                                l_pdf_name = ctx['ledger_pdf_name']
                                shutil.copyfile(dest_path, os.path.join(t_pdf_dir, l_pdf_name))
                                history_name = f"{l_pdf_name[:-4]}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.pdf"
                                shutil.copyfile(dest_path, os.path.join(t_pdf_dir, history_name))

                                cb = ledger_data.get('closing_balance', 0.0)
                                cb_str = f"-₹{abs(cb):,.2f} Cr" if cb < 0 else f"₹{cb:,.2f} Dr"
                                prev_cb_str = f"-₹{abs(prev_cb):,.2f} Cr" if prev_cb < 0 else f"₹{prev_cb:,.2f} Dr"
                                up_date = datetime.now().strftime('%Y-%m-%d')
                                audit_rpt = t_engine.get_audit_report()
                                m_invs = audit_rpt.get('missing_invs', [])
                                m_cns = audit_rpt.get('missing_cns', [])
                                pending_parts = []
                                if m_invs:
                                    pending_parts.append(f"{len(m_invs)} Invoice(s): {', '.join('#' + str(x.get('doc_no')) for x in m_invs)}")
                                if m_cns:
                                    pending_parts.append(f"{len(m_cns)} Credit Note(s): {', '.join('#' + str(x.get('doc_no')) for x in m_cns)}")
                                pending_suffix = f" Pending upload — {'; '.join(pending_parts)}." if pending_parts else " All invoices & credit notes matched!"
                                msg = (
                                    f"GGL Statement updated successfully! {diff_count} new transaction(s) incorporated. Updated closing balance: {cb_str}.{pending_suffix}"
                                    if diff_count > 0
                                    else f"GGL Statement of Account updated successfully with {len(new_entries)} transactions.{pending_suffix}"
                                )
                                led_changes = [
                                    {'field': 'uploaded_on', 'label': 'Uploaded On', 'old_value': '-', 'new_value': up_date},
                                    {'field': 'tx_count', 'label': 'Ledger Transactions', 'old_value': str(prev_cnt), 'new_value': str(len(new_entries))},
                                    {'field': 'closing_balance', 'label': 'Closing Balance', 'old_value': prev_cb_str, 'new_value': cb_str},
                                ]
                                _, synced, sync_info = _record_and_sync(
                                    user, 'UPLOAD_LEDGER', 'uploads', f"GGL Official Statement ({ctx['fy_label']})",
                                    msg,
                                    changes=led_changes,
                                    sync_paths=[ctx['state_rel'], f"pdf_store/{l_pdf_name}", f"pdf_store/{history_name}"],
                                    ctx=ctx,
                                    root_sync_paths=lock_sync,
                                    client_ip=self._get_client_ip(),
                                )
                                res = {'success': True, 'detected_type': 'ledger', 'ledger': ledger_data, 'message': msg, 'cloud_synced': synced}
                finally:
                    if os.path.exists(dest_path):
                        try:
                            os.remove(dest_path)
                        except Exception:
                            pass

            self._send_json(200, res)
        else:
            self._send_json(404, {'success': False, 'error': 'Unknown API endpoint'})

class ThreadedHTTPServer(ThreadingMixIn, HTTPServer):
    daemon_threads = True

def run():
    server = ThreadedHTTPServer(('0.0.0.0', PORT), RequestHandler)
    print(f"GGL-Recon Web Dashboard running at http://localhost:{PORT}")
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass
    server.server_close()

if __name__ == '__main__':
    run()
