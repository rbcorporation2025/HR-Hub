"""
HR Hub - Hiring Automation System
Changes v2:
  - Offer letter: upload PDF file directly (base64 in Sheets, real attachment in email)
  - Interview Type dropdown: On-site / Virtual / Telephonic
  - Email template editor in Settings with live preview
  - CV viewer: opens resume in in-app modal (no new tab needed)
"""

from flask import Flask, request, jsonify, render_template_string
import gspread
from google.oauth2.service_account import Credentials
import smtplib, ssl, os, json, base64
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.base import MIMEBase
from email import encoders

app = Flask(__name__)

SCOPES       = ["https://spreadsheets.google.com/feeds","https://www.googleapis.com/auth/drive"]
SHEET_NAME   = "HR_Hub_Candidates"
SETTINGS_SHEET = "Settings"

CANDIDATE_HEADERS = [
    "Name","Address","Email","Contact No.","Resume PDF URL",
    "Shortlisted","Interview Date","Interview Time","Interview Type",
    "Selected","Offer Letter Filename","Offer Letter Data",
    "Email Sent (Shortlist)","Email Sent (Selected)"
]

DEFAULT_SHORTLIST_TPL = """<div style="font-family:'Segoe UI',Arial,sans-serif;max-width:600px;margin:0 auto;">
  <div style="background:linear-gradient(135deg,#6c63ff,#4a42e8);padding:36px;text-align:center;border-radius:12px 12px 0 0;">
    <h1 style="color:white;font-size:24px;margin:0;">&#127881; You've been Shortlisted!</h1>
  </div>
  <div style="background:white;padding:36px;border-radius:0 0 12px 12px;">
    <p style="font-size:15px;color:#222;">Dear <strong>{{name}}</strong>,</p>
    <p style="color:#555;line-height:1.8;">We are delighted to inform you that you have been <strong style="color:#6c63ff;">shortlisted</strong> at <strong>{{company}}</strong>.</p>
    <div style="background:#f0eeff;border-left:4px solid #6c63ff;border-radius:8px;padding:20px;margin:24px 0;">
      <p style="font-weight:700;color:#333;margin:0 0 10px;">Interview Details</p>
      <p style="color:#444;margin:4px 0;"><strong>Date:</strong> {{interview_date}}</p>
      <p style="color:#444;margin:4px 0;"><strong>Time:</strong> {{interview_time}}</p>
      <p style="color:#444;margin:4px 0;"><strong>Mode:</strong> {{interview_type}}</p>
    </div>
    <p style="color:#555;line-height:1.8;">Please reply to confirm your attendance.</p>
    <p style="color:#555;margin-top:24px;">Warm regards,<br><strong>{{hr_name}}</strong><br>{{company}}</p>
  </div>
</div>"""

DEFAULT_SELECTED_TPL = """<div style="font-family:'Segoe UI',Arial,sans-serif;max-width:600px;margin:0 auto;">
  <div style="background:linear-gradient(135deg,#00d97e,#00a862);padding:36px;text-align:center;border-radius:12px 12px 0 0;">
    <h1 style="color:white;font-size:24px;margin:0;">&#127942; Congratulations &#8212; You're Selected!</h1>
  </div>
  <div style="background:white;padding:36px;border-radius:0 0 12px 12px;">
    <p style="font-size:15px;color:#222;">Dear <strong>{{name}}</strong>,</p>
    <p style="color:#555;line-height:1.8;">We are thrilled to offer you a position at <strong>{{company}}</strong>!</p>
    <div style="background:#f0fff8;border-left:4px solid #00d97e;border-radius:8px;padding:20px;margin:24px 0;">
      <p style="font-weight:700;color:#333;margin:0 0 8px;">Your Offer Letter</p>
      <p style="color:#444;margin:0;">Please find your offer letter attached. Kindly review and confirm your acceptance.</p>
    </div>
    <p style="color:#555;line-height:1.8;">We are excited to have you on board!</p>
    <p style="color:#555;margin-top:24px;">With warm regards,<br><strong>{{hr_name}}</strong><br>{{company}}</p>
  </div>
</div>"""

# ── Google Sheets ──────────────────────────────────────────────────────────────

def get_gc():
    creds_json = os.environ.get("GOOGLE_CREDENTIALS_JSON")
    if not creds_json:
        raise Exception("GOOGLE_CREDENTIALS_JSON env var not set.")
    creds = Credentials.from_service_account_info(json.loads(creds_json), scopes=SCOPES)
    return gspread.authorize(creds)

def get_or_create_spreadsheet():
    gc = get_gc()
    try:
        sh = gc.open(SHEET_NAME)
        ws = sh.worksheet("Candidates")
        existing = ws.row_values(1)
        for h in CANDIDATE_HEADERS:
            if h not in existing:
                ws.update_cell(1, len(existing)+1, h)
                existing.append(h)
    except gspread.SpreadsheetNotFound:
        sh = gc.create(SHEET_NAME)
        ws = sh.sheet1; ws.title = "Candidates"
        ws.append_row(CANDIDATE_HEADERS)
        ss = sh.add_worksheet(title=SETTINGS_SHEET, rows=20, cols=2)
        ss.append_row(["Key","Value"])
        for k,v in [("hr_email",""),("hr_password",""),("hr_name","HR Team"),
                    ("company","Our Company"),
                    ("shortlist_template", DEFAULT_SHORTLIST_TPL),
                    ("selected_template",  DEFAULT_SELECTED_TPL)]:
            ss.append_row([k,v])
    return sh

def candidates_ws():
    return get_or_create_spreadsheet().worksheet("Candidates")

def settings_ws():
    return get_or_create_spreadsheet().worksheet(SETTINGS_SHEET)

def read_settings():
    cfg = {}
    for r in settings_ws().get_all_records():
        cfg[r.get("Key","")] = r.get("Value","")
    cfg.setdefault("shortlist_template", DEFAULT_SHORTLIST_TPL)
    cfg.setdefault("selected_template",  DEFAULT_SELECTED_TPL)
    return cfg

def save_settings_data(cfg):
    ws = settings_ws()
    records = ws.get_all_records()
    headers = ws.row_values(1)
    val_col = headers.index("Value")+1
    existing = [r.get("Key","") for r in records]
    for key,val in cfg.items():
        if key in existing:
            ws.update_cell(existing.index(key)+2, val_col, val)
        else:
            ws.append_row([key,val])

def update_field(email, field, value):
    ws = candidates_ws()
    headers = ws.row_values(1)
    if field not in headers: return
    col = headers.index(field)+1
    for i,r in enumerate(ws.get_all_records()):
        if r.get("Email")==email:
            ws.update_cell(i+2, col, value); return

def append_candidate(data):
    ws = candidates_ws()
    headers = ws.row_values(1)
    ws.append_row([data.get(h,"") for h in headers])

def render_tpl(tpl, **kw):
    for k,v in kw.items():
        tpl = tpl.replace("{{"+k+"}}", str(v))
    return tpl

# ── Email ──────────────────────────────────────────────────────────────────────

def send_email(to_email, subject, html_body, pdf_b64=None, pdf_filename=None, cfg=None):
    cfg = cfg or read_settings()
    msg = MIMEMultipart("mixed")
    msg["Subject"] = subject
    msg["From"]    = f"{cfg.get('hr_name','HR Team')} <{cfg['hr_email']}>"
    msg["To"]      = to_email
    msg.attach(MIMEText(html_body,"html"))
    if pdf_b64 and pdf_filename:
        try:
            part = MIMEBase("application","pdf")
            part.set_payload(base64.b64decode(pdf_b64))
            encoders.encode_base64(part)
            part.add_header("Content-Disposition", f'attachment; filename="{pdf_filename}"')
            msg.attach(part)
        except Exception as ex:
            print(f"Attachment error: {ex}")
    ctx = ssl.create_default_context()
    with smtplib.SMTP_SSL("smtp.gmail.com",465,context=ctx) as s:
        s.login(cfg["hr_email"], cfg["hr_password"])
        s.sendmail(cfg["hr_email"], to_email, msg.as_string())

# ── HTML ───────────────────────────────────────────────────────────────────────

HTML = r"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>HR Hub</title>
<link href="https://fonts.googleapis.com/css2?family=Syne:wght@700;800&family=DM+Sans:wght@400;500;600&display=swap" rel="stylesheet">
<style>
:root{--bg:#0d0d14;--surface:#13131f;--card:#1a1a2e;--accent:#6c63ff;--a2:#ff6584;--green:#00d97e;--yellow:#f7c948;--text:#e8e8f0;--muted:#6a6a90;--border:#252540;}
*{box-sizing:border-box;margin:0;padding:0;}
body{background:var(--bg);color:var(--text);font-family:'DM Sans',sans-serif;min-height:100vh;}
.shell{display:flex;min-height:100vh;}
.sidebar{width:226px;background:var(--surface);border-right:1px solid var(--border);padding:22px 14px;display:flex;flex-direction:column;gap:4px;position:fixed;height:100vh;overflow-y:auto;}
.main{margin-left:226px;padding:30px 34px;flex:1;}
.logo{font-family:'Syne',sans-serif;font-size:22px;font-weight:800;color:var(--accent);margin-bottom:24px;padding-left:4px;}
.logo span{color:var(--a2);}
.nav-item{padding:10px 13px;border-radius:9px;cursor:pointer;font-size:13px;font-weight:500;color:var(--muted);transition:all .15s;display:flex;align-items:center;gap:9px;border-left:3px solid transparent;}
.nav-item:hover,.nav-item.active{background:var(--card);color:var(--text);}
.nav-item.active{border-left-color:var(--accent);}
.page{display:none;}.page.active{display:block;}
h1{font-family:'Syne',sans-serif;font-size:24px;font-weight:800;margin-bottom:4px;}
.subtitle{color:var(--muted);font-size:13px;margin-bottom:22px;}
.stats{display:grid;grid-template-columns:repeat(4,1fr);gap:13px;margin-bottom:24px;}
.stat{background:var(--card);border:1px solid var(--border);border-radius:13px;padding:18px;text-align:center;}
.stat-num{font-family:'Syne',sans-serif;font-size:28px;font-weight:800;}
.stat-label{font-size:10px;color:var(--muted);margin-top:4px;text-transform:uppercase;letter-spacing:.5px;}
.stat.t .stat-num{color:var(--accent);}.stat.s .stat-num{color:var(--yellow);}.stat.sel .stat-num{color:var(--green);}
.card{background:var(--card);border:1px solid var(--border);border-radius:15px;padding:22px;margin-bottom:18px;}
.card-title{font-family:'Syne',sans-serif;font-size:11px;font-weight:700;margin-bottom:14px;color:var(--muted);text-transform:uppercase;letter-spacing:.7px;}
.table-wrap{overflow-x:auto;border-radius:13px;border:1px solid var(--border);}
table{width:100%;border-collapse:collapse;font-size:13px;}
th{background:var(--surface);padding:10px 14px;text-align:left;font-family:'Syne',sans-serif;font-size:10px;font-weight:700;color:var(--muted);border-bottom:1px solid var(--border);white-space:nowrap;text-transform:uppercase;letter-spacing:.4px;}
td{padding:10px 14px;border-bottom:1px solid var(--border);vertical-align:middle;}
tr:last-child td{border-bottom:none;}tr:hover td{background:rgba(108,99,255,.04);}
.badge{display:inline-block;padding:3px 9px;border-radius:20px;font-size:11px;font-weight:600;}
.b-short{background:rgba(247,201,72,.15);color:var(--yellow);}
.b-sel{background:rgba(0,217,126,.15);color:var(--green);}
.b-pend{background:rgba(106,106,144,.12);color:var(--muted);}
.b-rej{background:rgba(255,101,132,.15);color:var(--a2);}
.b-sent{background:rgba(0,217,126,.12);color:var(--green);}
.b-no{background:rgba(106,106,144,.12);color:var(--muted);}
.b-onsite{background:rgba(108,99,255,.15);color:var(--accent);}
.b-virtual{background:rgba(0,217,126,.15);color:var(--green);}
.b-phone{background:rgba(247,201,72,.15);color:var(--yellow);}
.btn{padding:7px 15px;border-radius:7px;border:none;cursor:pointer;font-size:13px;font-weight:600;transition:all .15s;font-family:'DM Sans',sans-serif;white-space:nowrap;}
.btn-p{background:var(--accent);color:#fff;}.btn-p:hover{background:#5a52e0;transform:translateY(-1px);}
.btn-g{background:var(--green);color:#061a0d;}.btn-g:hover{background:#00bf70;}
.btn-y{background:var(--yellow);color:#1a1600;}.btn-y:hover{background:#deb030;}
.btn-o{background:transparent;border:1px solid var(--border);color:var(--text);}.btn-o:hover{border-color:var(--accent);color:var(--accent);}
.btn-r{background:rgba(255,101,132,.12);color:var(--a2);border:1px solid rgba(255,101,132,.25);}.btn-r:hover{background:rgba(255,101,132,.22);}
.btn-sm{padding:5px 11px;font-size:12px;}
.btn:disabled{opacity:.3;cursor:not-allowed;transform:none!important;}
.form-grid{display:grid;grid-template-columns:1fr 1fr;gap:13px;}
.fg{display:flex;flex-direction:column;gap:5px;}
.fg label{font-size:10.5px;font-weight:700;color:var(--muted);text-transform:uppercase;letter-spacing:.5px;}
.fg input,.fg select,.fg textarea{background:var(--surface);border:1px solid var(--border);border-radius:7px;padding:9px 12px;color:var(--text);font-size:13px;font-family:'DM Sans',sans-serif;transition:border-color .15s;width:100%;}
.fg input:focus,.fg select:focus,.fg textarea:focus{outline:none;border-color:var(--accent);}
.fg select option{background:var(--card);}
.fg textarea{resize:vertical;}
/* File upload */
.upload-area{background:var(--surface);border:2px dashed var(--border);border-radius:9px;padding:16px;text-align:center;cursor:pointer;transition:all .15s;position:relative;overflow:hidden;}
.upload-area:hover,.upload-area.drag{border-color:var(--accent);background:rgba(108,99,255,.06);}
.upload-area input{position:absolute;inset:0;opacity:0;cursor:pointer;width:100%;height:100%;}
.upload-area .uico{font-size:22px;margin-bottom:5px;}
.upload-area .utxt{font-size:12px;color:var(--muted);}
.file-prev{display:flex;align-items:center;gap:9px;background:var(--surface);border:1px solid var(--border);border-radius:8px;padding:9px 13px;margin-top:7px;}
.file-prev .fn{font-size:13px;flex:1;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;color:var(--green);}
.file-prev .fs{font-size:11px;color:var(--muted);}
.section-header{display:flex;align-items:flex-start;justify-content:space-between;margin-bottom:20px;}
.flex-gap{display:flex;gap:9px;align-items:center;}
.modal-overlay{position:fixed;inset:0;background:rgba(0,0,0,.8);display:none;align-items:center;justify-content:center;z-index:500;padding:16px;}
.modal-overlay.show{display:flex;}
.modal{background:var(--card);border:1px solid var(--border);border-radius:16px;padding:26px;width:600px;max-height:92vh;overflow-y:auto;}
.modal h2{font-family:'Syne',sans-serif;font-size:17px;font-weight:800;margin-bottom:18px;}
.modal-footer{display:flex;gap:9px;justify-content:flex-end;margin-top:20px;}
/* CV modal */
#cv-modal .cv-inner{width:92vw;max-width:980px;height:88vh;display:flex;flex-direction:column;background:var(--card);border:1px solid var(--border);border-radius:16px;padding:18px;overflow:hidden;}
#cv-modal iframe{flex:1;border:none;border-radius:9px;width:100%;background:#fff;}
/* Settings tabs */
.stab-bar{display:flex;gap:4px;border-bottom:1px solid var(--border);margin-bottom:20px;}
.stab{padding:9px 16px;cursor:pointer;font-size:13px;font-weight:600;color:var(--muted);border-bottom:2px solid transparent;margin-bottom:-1px;transition:all .15s;}
.stab:hover{color:var(--text);}.stab.active{color:var(--accent);border-bottom-color:var(--accent);}
.stab-content{display:none;}.stab-content.active{display:block;}
.tag-chips{display:flex;flex-wrap:wrap;gap:7px;margin-bottom:12px;}
.tag-chip{background:rgba(108,99,255,.12);color:var(--accent);border:1px solid rgba(108,99,255,.22);border-radius:6px;padding:4px 10px;font-size:11px;font-weight:600;cursor:pointer;transition:all .12s;}
.tag-chip:hover{background:rgba(108,99,255,.24);}
.tpl-preview{background:var(--surface);border:1px solid var(--border);border-radius:9px;padding:14px;margin-top:12px;}
.tpl-preview-label{font-size:10px;color:var(--muted);text-transform:uppercase;letter-spacing:.6px;margin-bottom:8px;font-weight:700;}
.tpl-preview-inner{background:#fff;border-radius:7px;padding:12px;font-size:12px;}
#toast{position:fixed;bottom:22px;right:22px;background:var(--card);border:1px solid var(--border);border-radius:11px;padding:12px 18px;font-size:13px;font-weight:500;display:none;z-index:1000;max-width:330px;box-shadow:0 8px 30px rgba(0,0,0,.55);}
#toast.success{border-color:var(--green);color:var(--green);}#toast.error{border-color:var(--a2);color:var(--a2);}
#toast.show{display:block;animation:fi .2s;}
@keyframes fi{from{opacity:0;transform:translateY(7px)}to{opacity:1;transform:translateY(0)}}
.empty{text-align:center;padding:44px 20px;color:var(--muted);}
.empty .big{font-size:32px;margin-bottom:8px;}
.info-box{background:var(--surface);border:1px solid var(--border);border-radius:9px;padding:13px 15px;font-size:12px;color:var(--muted);line-height:1.9;margin-top:14px;}
.info-box strong{color:var(--text);}
</style>
</head>
<body>
<div class="shell">
<nav class="sidebar">
  <div class="logo">HR<span>Hub</span></div>
  <div class="nav-item active" onclick="showPage('dashboard',this)">📊 Dashboard</div>
  <div class="nav-item" onclick="showPage('candidates',this)">👥 Candidates</div>
  <div class="nav-item" onclick="showPage('shortlisted',this)">✅ Shortlisted</div>
  <div class="nav-item" onclick="showPage('selected',this)">🎉 Selected</div>
  <div class="nav-item" onclick="showPage('settings',this)">⚙️ Settings</div>
</nav>
<div class="main">

<!-- DASHBOARD -->
<div id="page-dashboard" class="page active">
  <h1>Dashboard</h1><p class="subtitle">Live hiring pipeline · Google Sheets</p>
  <div class="stats">
    <div class="stat t"><div class="stat-num" id="s-total">—</div><div class="stat-label">Total</div></div>
    <div class="stat s"><div class="stat-num" id="s-short">—</div><div class="stat-label">Shortlisted</div></div>
    <div class="stat sel"><div class="stat-num" id="s-sel">—</div><div class="stat-label">Selected</div></div>
    <div class="stat"><div class="stat-num" id="s-pend" style="color:var(--muted)">—</div><div class="stat-label">Pending</div></div>
  </div>
  <div class="card">
    <div class="card-title">Recent Candidates</div>
    <div id="recent-list"><div class="empty" style="padding:24px"><div class="big">⏳</div>Loading…</div></div>
  </div>
</div>

<!-- CANDIDATES -->
<div id="page-candidates" class="page">
  <div class="section-header">
    <div><h1>All Candidates</h1><p class="subtitle">Manage your full pipeline</p></div>
    <div class="flex-gap">
      <button class="btn btn-o" onclick="loadData()">↺ Refresh</button>
      <button class="btn btn-p" onclick="openAdd()">+ Add Candidate</button>
    </div>
  </div>
  <div class="table-wrap">
    <table><thead><tr>
      <th>#</th><th>Name</th><th>Email</th><th>Contact</th>
      <th>Resume</th><th>Shortlisted</th><th>Selected</th><th>Actions</th>
    </tr></thead><tbody id="all-tbody"></tbody></table>
  </div>
</div>

<!-- SHORTLISTED -->
<div id="page-shortlisted" class="page">
  <div class="section-header">
    <div><h1>Shortlisted</h1><p class="subtitle">Send interview invitations</p></div>
    <button class="btn btn-y" onclick="sendAll('shortlist')">📧 Send All Pending</button>
  </div>
  <div class="table-wrap">
    <table><thead><tr>
      <th>Name</th><th>Email</th><th>Date</th><th>Time</th>
      <th>Interview Type</th><th>Email Status</th><th>Action</th>
    </tr></thead><tbody id="short-tbody"></tbody></table>
  </div>
</div>

<!-- SELECTED -->
<div id="page-selected" class="page">
  <div class="section-header">
    <div><h1>Selected</h1><p class="subtitle">Send offer letters with PDF attachment</p></div>
    <button class="btn btn-g" onclick="sendAll('selected')">📧 Send All Pending</button>
  </div>
  <div class="table-wrap">
    <table><thead><tr>
      <th>Name</th><th>Email</th><th>Offer Letter</th><th>Email Status</th><th>Action</th>
    </tr></thead><tbody id="sel-tbody"></tbody></table>
  </div>
</div>

<!-- SETTINGS -->
<div id="page-settings" class="page">
  <h1>Settings</h1><p class="subtitle">Saved directly to Google Sheets</p>
  <div class="stab-bar">
    <div class="stab active" onclick="showStab('gmail',this)">📧 Gmail</div>
    <div class="stab" onclick="showStab('tpl-shortlist',this)">✅ Shortlist Email</div>
    <div class="stab" onclick="showStab('tpl-selected',this)">🎉 Offer Email</div>
  </div>

  <!-- Gmail tab -->
  <div id="stab-gmail" class="stab-content active" style="max-width:560px;">
    <div class="card">
      <div class="card-title">Gmail Configuration</div>
      <div class="form-grid">
        <div class="fg"><label>HR Gmail</label><input type="email" id="cfg-email" placeholder="hr@company.com"></div>
        <div class="fg"><label>App Password</label><input type="password" id="cfg-pass" placeholder="xxxx xxxx xxxx xxxx"></div>
        <div class="fg"><label>Sender Name</label><input id="cfg-name" placeholder="HR Team"></div>
        <div class="fg"><label>Company Name</label><input id="cfg-company" placeholder="Acme Corp"></div>
      </div>
      <div style="margin-top:16px;display:flex;gap:9px;">
        <button class="btn btn-p" onclick="saveConfig()">Save Settings</button>
        <button class="btn btn-o" onclick="testEmail()">Send Test Email</button>
      </div>
      <div class="info-box">
        <strong>Gmail App Password:</strong><br>
        1. myaccount.google.com → Security<br>
        2. Enable 2-Step Verification<br>
        3. Search "App passwords" → Create for Mail<br>
        4. Paste 16-char password above
      </div>
    </div>
  </div>

  <!-- Shortlist template tab -->
  <div id="stab-tpl-shortlist" class="stab-content" style="max-width:780px;">
    <div class="card">
      <div class="card-title">Shortlist / Interview Invitation Email Template</div>
      <p style="font-size:12px;color:var(--muted);margin-bottom:10px;">Click a variable chip to insert it at the cursor. HTML is supported.</p>
      <div class="tag-chips">
        <span class="tag-chip" onclick="insertTag('tpl-s-body','{{name}}')">{{name}}</span>
        <span class="tag-chip" onclick="insertTag('tpl-s-body','{{company}}')">{{company}}</span>
        <span class="tag-chip" onclick="insertTag('tpl-s-body','{{interview_date}}')">{{interview_date}}</span>
        <span class="tag-chip" onclick="insertTag('tpl-s-body','{{interview_time}}')">{{interview_time}}</span>
        <span class="tag-chip" onclick="insertTag('tpl-s-body','{{interview_type}}')">{{interview_type}}</span>
        <span class="tag-chip" onclick="insertTag('tpl-s-body','{{hr_name}}')">{{hr_name}}</span>
      </div>
      <div class="fg">
        <label>Email Body (HTML)</label>
        <textarea id="tpl-s-body" style="min-height:220px;font-family:monospace;font-size:12px;line-height:1.5;" oninput="previewTpl('s')"></textarea>
      </div>
      <div class="tpl-preview">
        <div class="tpl-preview-label">Live Preview</div>
        <div class="tpl-preview-inner" id="prev-s"></div>
      </div>
      <div style="margin-top:14px;display:flex;gap:9px;">
        <button class="btn btn-p" onclick="saveTpl('shortlist','s')">Save Template</button>
        <button class="btn btn-o" onclick="resetTpl('shortlist','s')">Reset Default</button>
      </div>
    </div>
  </div>

  <!-- Offer template tab -->
  <div id="stab-tpl-selected" class="stab-content" style="max-width:780px;">
    <div class="card">
      <div class="card-title">Offer Letter / Selected Email Template</div>
      <p style="font-size:12px;color:var(--muted);margin-bottom:10px;">The offer letter PDF will be attached automatically. HTML is supported.</p>
      <div class="tag-chips">
        <span class="tag-chip" onclick="insertTag('tpl-o-body','{{name}}')">{{name}}</span>
        <span class="tag-chip" onclick="insertTag('tpl-o-body','{{company}}')">{{company}}</span>
        <span class="tag-chip" onclick="insertTag('tpl-o-body','{{hr_name}}')">{{hr_name}}</span>
      </div>
      <div class="fg">
        <label>Email Body (HTML)</label>
        <textarea id="tpl-o-body" style="min-height:220px;font-family:monospace;font-size:12px;line-height:1.5;" oninput="previewTpl('o')"></textarea>
      </div>
      <div class="tpl-preview">
        <div class="tpl-preview-label">Live Preview</div>
        <div class="tpl-preview-inner" id="prev-o"></div>
      </div>
      <div style="margin-top:14px;display:flex;gap:9px;">
        <button class="btn btn-p" onclick="saveTpl('selected','o')">Save Template</button>
        <button class="btn btn-o" onclick="resetTpl('selected','o')">Reset Default</button>
      </div>
    </div>
  </div>
</div>

</div><!-- /main -->
</div><!-- /shell -->

<!-- Add/Edit Candidate Modal -->
<div class="modal-overlay" id="add-modal">
<div class="modal">
  <h2 id="modal-title">Add Candidate</h2>
  <div class="form-grid">
    <div class="fg" style="grid-column:1/-1"><label>Full Name</label><input id="f-name" placeholder="John Doe"></div>
    <div class="fg" style="grid-column:1/-1"><label>Address</label><input id="f-addr" placeholder="123 Main St, City"></div>
    <div class="fg"><label>Email</label><input type="email" id="f-email" placeholder="john@gmail.com"></div>
    <div class="fg"><label>Contact No.</label><input id="f-contact" placeholder="9876543210"></div>
    <div class="fg" style="grid-column:1/-1">
      <label>Resume PDF URL <span style="color:var(--muted);font-weight:400;text-transform:none;font-size:11px;">(Google Drive shareable link)</span></label>
      <input id="f-resume" placeholder="https://drive.google.com/file/d/...">
    </div>
    <div class="fg"><label>Shortlisted</label>
      <select id="f-short">
        <option value="Pending">Pending</option>
        <option value="Shortlisted">Shortlisted</option>
        <option value="Not Shortlisted">Not Shortlisted</option>
      </select>
    </div>
    <div class="fg"><label>Interview Type</label>
      <select id="f-itype">
        <option value="">— Select —</option>
        <option value="On-site">🏢 On-site</option>
        <option value="Virtual">💻 Virtual</option>
        <option value="Telephonic">📞 Telephonic</option>
      </select>
    </div>
    <div class="fg"><label>Interview Date</label><input type="date" id="f-idate"></div>
    <div class="fg"><label>Interview Time</label><input type="time" id="f-itime"></div>
    <div class="fg"><label>Selected</label>
      <select id="f-sel">
        <option value="Pending">Pending</option>
        <option value="Selected">Selected</option>
        <option value="Rejected">Rejected</option>
      </select>
    </div>
    <div class="fg" style="grid-column:1/-1">
      <label>Offer Letter PDF <span style="color:var(--muted);font-weight:400;text-transform:none;font-size:11px;">(uploaded file · sent as real email attachment)</span></label>
      <div class="upload-area" id="offer-drop" ondragover="dragOver(event)" ondragleave="dragLeave(event)" ondrop="dropFile(event)">
        <input type="file" id="f-offer-file" accept=".pdf" onchange="handleFile(event)">
        <div class="uico">📄</div>
        <div class="utxt">Click to upload or drag & drop PDF here (max 5MB)</div>
      </div>
      <div id="offer-prev" style="display:none;" class="file-prev">
        <span style="font-size:18px;">📄</span>
        <span class="fn" id="offer-fname"></span>
        <span class="fs" id="offer-fsize"></span>
        <button class="btn btn-r btn-sm" onclick="clearOffer()">✕</button>
      </div>
      <div id="offer-exist" style="display:none;margin-top:7px;font-size:12px;color:var(--green);">✓ Offer letter already on file — upload new to replace</div>
    </div>
  </div>
  <div class="modal-footer">
    <button class="btn btn-o" onclick="closeModal()">Cancel</button>
    <button class="btn btn-p" id="save-btn" onclick="saveCandidate()">Add Candidate</button>
  </div>
</div>
</div>

<!-- CV Viewer Modal -->
<div class="modal-overlay" id="cv-modal" onclick="closeCv(event)">
<div class="cv-inner">
  <div style="display:flex;align-items:center;justify-content:space-between;margin-bottom:11px;flex-shrink:0;">
    <h2 style="margin:0;font-family:'Syne',sans-serif;font-size:16px;" id="cv-title">Resume Viewer</h2>
    <div class="flex-gap">
      <a id="cv-link" href="#" target="_blank" class="btn btn-o btn-sm">↗ Open in Tab</a>
      <button class="btn btn-r btn-sm" onclick="closeCvModal()">✕ Close</button>
    </div>
  </div>
  <iframe id="cv-frame" src="" style="flex:1;border:none;border-radius:9px;background:#fff;width:100%;"></iframe>
</div>
</div>

<div id="toast"></div>

<script>
let candidates=[], editEmail=null, offerB64=null, offerFname=null;

async function loadData(){
  try{ const r=await fetch('/api/candidates'); candidates=await r.json(); renderAll(); }
  catch(e){ showToast('Load failed: '+e.message,'error'); }
}

function renderAll(){
  document.getElementById('s-total').textContent=candidates.length;
  document.getElementById('s-short').textContent=candidates.filter(c=>c.Shortlisted==='Shortlisted').length;
  document.getElementById('s-sel').textContent=candidates.filter(c=>c.Selected==='Selected').length;
  document.getElementById('s-pend').textContent=candidates.filter(c=>!c.Shortlisted||c.Shortlisted==='Pending').length;

  const recent=[...candidates].slice(-6).reverse();
  document.getElementById('recent-list').innerHTML=recent.length
    ?`<table style="width:100%;border-collapse:collapse;font-size:13px;">
       <tr style="color:var(--muted);font-size:11px;font-family:'Syne',sans-serif;">
         <th style="text-align:left;padding:7px 0;font-weight:700;">Name</th>
         <th style="text-align:left;">Email</th><th style="text-align:left;">Status</th>
       </tr>
       ${recent.map(c=>`<tr>
         <td style="padding:7px 0;font-weight:500;">${c.Name||'—'}</td>
         <td style="color:var(--muted);font-size:12px;">${c.Email||'—'}</td>
         <td>${sb(c.Shortlisted||'Pending','short')}</td>
       </tr>`).join('')}
      </table>`
    :'<div class="empty"><div class="big">📋</div>No candidates yet</div>';

  const at=document.getElementById('all-tbody');
  if(!candidates.length){at.innerHTML='<tr><td colspan="8"><div class="empty"><div class="big">👥</div>No candidates yet</div></td></tr>';}
  else at.innerHTML=candidates.map((c,i)=>`<tr>
    <td style="color:var(--muted)">${i+1}</td>
    <td><strong>${c.Name||'—'}</strong></td>
    <td style="color:var(--muted);font-size:12px;">${c.Email||'—'}</td>
    <td>${c['Contact No.']||'—'}</td>
    <td>${c['Resume PDF URL']
      ?`<button class="btn btn-sm btn-o" onclick="openCv('${esc(c['Resume PDF URL'])}','${esc(c.Name)}')">👁 View CV</button>`
      :'<span style="color:var(--muted);font-size:12px;">—</span>'}</td>
    <td>${sb(c.Shortlisted||'Pending','short')}</td>
    <td>${sb(c.Selected||'Pending','sel')}</td>
    <td><button class="btn btn-sm btn-o" onclick="openEdit('${esc(c.Email)}')">✏ Edit</button></td>
  </tr>`).join('');

  const sl=candidates.filter(c=>c.Shortlisted==='Shortlisted');
  const st=document.getElementById('short-tbody');
  if(!sl.length){st.innerHTML='<tr><td colspan="7"><div class="empty"><div class="big">✅</div>No shortlisted candidates</div></td></tr>';}
  else st.innerHTML=sl.map(c=>`<tr>
    <td><strong>${c.Name||'—'}</strong></td>
    <td style="color:var(--muted);font-size:12px;">${c.Email||'—'}</td>
    <td>${c['Interview Date']||'—'}</td>
    <td>${c['Interview Time']||'—'}</td>
    <td>${itBadge(c['Interview Type'])}</td>
    <td>${sentBadge(c['Email Sent (Shortlist)'])}</td>
    <td><button class="btn btn-sm btn-y" onclick="sendEmail('shortlist','${esc(c.Email)}')" ${c['Email Sent (Shortlist)']==='Yes'?'disabled':''}>📧 Send</button></td>
  </tr>`).join('');

  const sel=candidates.filter(c=>c.Selected==='Selected');
  const selt=document.getElementById('sel-tbody');
  if(!sel.length){selt.innerHTML='<tr><td colspan="5"><div class="empty"><div class="big">🎉</div>No selected candidates</div></td></tr>';}
  else selt.innerHTML=sel.map(c=>`<tr>
    <td><strong>${c.Name||'—'}</strong></td>
    <td style="color:var(--muted);font-size:12px;">${c.Email||'—'}</td>
    <td>${c['Offer Letter Filename']
      ?`<span style="font-size:12px;color:var(--green);">📄 ${c['Offer Letter Filename']}</span>`
      :'<span style="color:var(--a2);font-size:12px;">⚠ No file uploaded</span>'}</td>
    <td>${sentBadge(c['Email Sent (Selected)'])}</td>
    <td><button class="btn btn-sm btn-g" onclick="sendEmail('selected','${esc(c.Email)}')" ${c['Email Sent (Selected)']==='Yes'?'disabled':''}>📧 Send Offer</button></td>
  </tr>`).join('');
}

function sb(v,t){
  if(t==='short'){
    if(v==='Shortlisted') return`<span class="badge b-short">Shortlisted</span>`;
    if(v==='Not Shortlisted') return`<span class="badge b-rej">Not Shortlisted</span>`;
    return`<span class="badge b-pend">Pending</span>`;
  }
  if(v==='Selected') return`<span class="badge b-sel">Selected</span>`;
  if(v==='Rejected') return`<span class="badge b-rej">Rejected</span>`;
  return`<span class="badge b-pend">Pending</span>`;
}
function itBadge(v){
  if(v==='On-site')    return`<span class="badge b-onsite">🏢 On-site</span>`;
  if(v==='Virtual')    return`<span class="badge b-virtual">💻 Virtual</span>`;
  if(v==='Telephonic') return`<span class="badge b-phone">📞 Telephonic</span>`;
  return`<span class="badge b-pend">—</span>`;
}
function sentBadge(v){return v==='Yes'?`<span class="badge b-sent">✓ Sent</span>`:`<span class="badge b-no">Not Sent</span>`;}

// ── CV viewer ──────────────────────────────────────────────────────────────────
function openCv(url,name){
  let embed=url;
  const m=url.match(/\/d\/([a-zA-Z0-9_-]+)/);
  if(m) embed=`https://drive.google.com/file/d/${m[1]}/preview`;
  document.getElementById('cv-title').textContent=(name||'Candidate')+' — Resume';
  document.getElementById('cv-frame').src=embed;
  document.getElementById('cv-link').href=url;
  document.getElementById('cv-modal').classList.add('show');
}
function closeCvModal(){document.getElementById('cv-modal').classList.remove('show');document.getElementById('cv-frame').src='';}
function closeCv(e){if(e.target===document.getElementById('cv-modal')) closeCvModal();}

// ── Send ───────────────────────────────────────────────────────────────────────
async function sendEmail(type,email){
  showToast('Sending…','');
  const r=await fetch('/api/send-'+type,{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({email})});
  const d=await r.json();
  showToast(d.message,d.success?'success':'error');
  if(d.success) loadData();
}
async function sendAll(type){
  const key=type==='shortlist'?'Shortlisted':'Selected';
  const sKey=type==='shortlist'?'Email Sent (Shortlist)':'Email Sent (Selected)';
  const val=type==='shortlist'?'Shortlisted':'Selected';
  const pending=candidates.filter(c=>c[key]===val&&c[sKey]!=='Yes');
  if(!pending.length){showToast('No pending emails','error');return;}
  for(const c of pending) await sendEmail(type,c.Email);
}

// ── Add/Edit modal ─────────────────────────────────────────────────────────────
function openAdd(){
  editEmail=null;offerB64=null;offerFname=null;
  document.getElementById('modal-title').textContent='Add Candidate';
  document.getElementById('save-btn').textContent='Add Candidate';
  ['f-name','f-addr','f-email','f-contact','f-resume','f-idate','f-itime'].forEach(id=>document.getElementById(id).value='');
  document.getElementById('f-short').value='Pending';
  document.getElementById('f-sel').value='Pending';
  document.getElementById('f-itype').value='';
  clearOffer();
  document.getElementById('offer-exist').style.display='none';
  document.getElementById('add-modal').classList.add('show');
}
function openEdit(email){
  const c=candidates.find(x=>x.Email===email);if(!c) return;
  editEmail=email;offerB64=null;offerFname=null;
  document.getElementById('modal-title').textContent='Edit Candidate';
  document.getElementById('save-btn').textContent='Save Changes';
  document.getElementById('f-name').value=c.Name||'';
  document.getElementById('f-addr').value=c.Address||'';
  document.getElementById('f-email').value=c.Email||'';
  document.getElementById('f-contact').value=c['Contact No.']||'';
  document.getElementById('f-resume').value=c['Resume PDF URL']||'';
  document.getElementById('f-short').value=c.Shortlisted||'Pending';
  document.getElementById('f-idate').value=c['Interview Date']||'';
  document.getElementById('f-itime').value=c['Interview Time']||'';
  document.getElementById('f-itype').value=c['Interview Type']||'';
  document.getElementById('f-sel').value=c.Selected||'Pending';
  clearOffer();
  document.getElementById('offer-exist').style.display=c['Offer Letter Filename']?'block':'none';
  document.getElementById('add-modal').classList.add('show');
}
function closeModal(){document.getElementById('add-modal').classList.remove('show');}

// ── File upload ────────────────────────────────────────────────────────────────
function dragOver(e){e.preventDefault();document.getElementById('offer-drop').classList.add('drag');}
function dragLeave(){document.getElementById('offer-drop').classList.remove('drag');}
function dropFile(e){e.preventDefault();dragLeave();const f=e.dataTransfer.files[0];if(f) processFile(f);}
function handleFile(e){const f=e.target.files[0];if(f) processFile(f);}
function processFile(file){
  if(!file.name.toLowerCase().endsWith('.pdf')){showToast('Please upload a PDF file','error');return;}
  if(file.size>5*1024*1024){showToast('File too large (max 5MB)','error');return;}
  const r=new FileReader();
  r.onload=()=>{
    offerB64=r.result.split(',')[1]; offerFname=file.name;
    document.getElementById('offer-fname').textContent=file.name;
    document.getElementById('offer-fsize').textContent=(file.size/1024).toFixed(0)+'KB';
    document.getElementById('offer-prev').style.display='flex';
    document.getElementById('offer-drop').style.display='none';
    document.getElementById('offer-exist').style.display='none';
  };
  r.readAsDataURL(file);
}
function clearOffer(){
  offerB64=null;offerFname=null;
  document.getElementById('offer-prev').style.display='none';
  document.getElementById('offer-drop').style.display='block';
  document.getElementById('f-offer-file').value='';
}

async function saveCandidate(){
  const data={
    Name:document.getElementById('f-name').value,
    Address:document.getElementById('f-addr').value,
    Email:document.getElementById('f-email').value,
    'Contact No.':document.getElementById('f-contact').value,
    'Resume PDF URL':document.getElementById('f-resume').value,
    Shortlisted:document.getElementById('f-short').value,
    'Interview Date':document.getElementById('f-idate').value,
    'Interview Time':document.getElementById('f-itime').value,
    'Interview Type':document.getElementById('f-itype').value,
    Selected:document.getElementById('f-sel').value,
    'Offer Letter Filename':offerFname||'',
    'Offer Letter Data':offerB64||'',
  };
  if(editEmail) data._original_email=editEmail;
  const url=editEmail?'/api/update-candidate':'/api/add-candidate';
  showToast('Saving…','');
  const r=await fetch(url,{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify(data)});
  const d=await r.json();
  showToast(d.message,d.success?'success':'error');
  if(d.success){closeModal();loadData();}
}

// ── Settings ───────────────────────────────────────────────────────────────────
function showStab(id,el){
  document.querySelectorAll('.stab-content').forEach(e=>e.classList.remove('active'));
  document.querySelectorAll('.stab').forEach(e=>e.classList.remove('active'));
  document.getElementById('stab-'+id).classList.add('active');el.classList.add('active');
}
async function saveConfig(){
  const cfg={hr_email:document.getElementById('cfg-email').value,hr_password:document.getElementById('cfg-pass').value,hr_name:document.getElementById('cfg-name').value,company:document.getElementById('cfg-company').value};
  const r=await fetch('/api/save-config',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify(cfg)});
  const d=await r.json();showToast(d.message,d.success?'success':'error');
}
async function testEmail(){
  showToast('Sending test…','');
  const r=await fetch('/api/test-email',{method:'POST'});const d=await r.json();
  showToast(d.message,d.success?'success':'error');
}
async function loadConfig(){
  try{
    const r=await fetch('/api/config');const cfg=await r.json();
    document.getElementById('cfg-email').value=cfg.hr_email||'';
    document.getElementById('cfg-name').value=cfg.hr_name||'';
    document.getElementById('cfg-company').value=cfg.company||'';
    document.getElementById('tpl-s-body').value=cfg.shortlist_template||'';
    document.getElementById('tpl-o-body').value=cfg.selected_template||'';
    previewTpl('s');previewTpl('o');
  }catch(e){}
}
function previewTpl(id){
  const html=(document.getElementById('tpl-'+id+'-body').value||'')
    .replace(/{{name}}/g,'Jane Doe').replace(/{{company}}/g,'Acme Corp')
    .replace(/{{interview_date}}/g,'15 Mar 2025').replace(/{{interview_time}}/g,'10:00 AM')
    .replace(/{{interview_type}}/g,'On-site').replace(/{{hr_name}}/g,'HR Team');
  document.getElementById('prev-'+id).innerHTML=html;
}
async function saveTpl(type,id){
  const key=type==='shortlist'?'shortlist_template':'selected_template';
  const val=document.getElementById('tpl-'+id+'-body').value;
  const r=await fetch('/api/save-config',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({[key]:val})});
  const d=await r.json();showToast(d.message,d.success?'success':'error');
}
async function resetTpl(type,id){
  const r=await fetch('/api/default-template?type='+type);const d=await r.json();
  document.getElementById('tpl-'+id+'-body').value=d.template;previewTpl(id);
}
function insertTag(taId,tag){
  const ta=document.getElementById(taId);
  const s=ta.selectionStart,e=ta.selectionEnd;
  ta.value=ta.value.slice(0,s)+tag+ta.value.slice(e);
  ta.selectionStart=ta.selectionEnd=s+tag.length;ta.focus();
  previewTpl(taId.includes('-s-')?'s':'o');
}

function showPage(n,el){
  document.querySelectorAll('.page').forEach(p=>p.classList.remove('active'));
  document.querySelectorAll('.nav-item').forEach(x=>x.classList.remove('active'));
  document.getElementById('page-'+n).classList.add('active');el.classList.add('active');
}
function showToast(msg,type){
  const t=document.getElementById('toast');t.textContent=msg;t.className='show '+(type||'');
  clearTimeout(t._t);t._t=setTimeout(()=>t.className='',3800);
}
function esc(s){return(s||'').replace(/'/g,"\\'");}

loadData();loadConfig();
</script>
</body></html>"""

# ── API routes ─────────────────────────────────────────────────────────────────

@app.route("/")
def index():
    return render_template_string(HTML)

@app.route("/api/candidates")
def api_candidates():
    try:
        rows = candidates_ws().get_all_records()
        for r in rows:
            r.pop("Offer Letter Data","")  # strip large b64 from list view
        return jsonify(rows)
    except Exception as e:
        return jsonify({"error":str(e)}),500

@app.route("/api/add-candidate",methods=["POST"])
def api_add():
    try:
        data=request.json
        data.setdefault("Email Sent (Shortlist)","No")
        data.setdefault("Email Sent (Selected)","No")
        append_candidate(data)
        return jsonify({"success":True,"message":"Candidate added!"})
    except Exception as e:
        return jsonify({"success":False,"message":str(e)})

@app.route("/api/update-candidate",methods=["POST"])
def api_update():
    try:
        data=request.json
        orig=data.pop("_original_email",data.get("Email"))
        ws=candidates_ws()
        headers=ws.row_values(1)
        records=ws.get_all_records()
        for i,r in enumerate(records):
            if r.get("Email")==orig:
                if not data.get("Offer Letter Data"):
                    data["Offer Letter Data"]    = r.get("Offer Letter Data","")
                    data["Offer Letter Filename"]= data.get("Offer Letter Filename") or r.get("Offer Letter Filename","")
                row=[data.get(h,r.get(h,"")) for h in headers]
                end=chr(64+min(len(headers),26))
                ws.update(f"A{i+2}:{end}{i+2}",[row])
                return jsonify({"success":True,"message":"Candidate updated!"})
        return jsonify({"success":False,"message":"Candidate not found"})
    except Exception as e:
        return jsonify({"success":False,"message":str(e)})

@app.route("/api/config")
def api_config():
    try:
        cfg=read_settings(); cfg.pop("hr_password",None); return jsonify(cfg)
    except Exception as e:
        return jsonify({"error":str(e)}),500

@app.route("/api/save-config",methods=["POST"])
def api_save_config():
    try:
        save_settings_data(request.json)
        return jsonify({"success":True,"message":"Settings saved!"})
    except Exception as e:
        return jsonify({"success":False,"message":str(e)})

@app.route("/api/default-template")
def api_default_tpl():
    t=request.args.get("type","shortlist")
    return jsonify({"template": DEFAULT_SHORTLIST_TPL if t=="shortlist" else DEFAULT_SELECTED_TPL})

@app.route("/api/test-email",methods=["POST"])
def api_test():
    try:
        cfg=read_settings()
        if not cfg.get("hr_email"):
            return jsonify({"success":False,"message":"Configure HR email in Settings first!"})
        send_email(cfg["hr_email"],"✅ HR Hub Test Email",
            f'<div style="font-family:Arial;padding:24px;"><h2 style="color:#6c63ff;">HR Hub is working! ✅</h2><p>Gmail config is correct.</p><p><em>{cfg.get("company","")}</em></p></div>',
            cfg=cfg)
        return jsonify({"success":True,"message":"Test email sent to "+cfg["hr_email"]})
    except Exception as e:
        return jsonify({"success":False,"message":str(e)})

@app.route("/api/send-shortlist",methods=["POST"])
def api_send_shortlist():
    try:
        email=request.json.get("email")
        records=candidates_ws().get_all_records()
        c=next((r for r in records if r.get("Email")==email),None)
        if not c: return jsonify({"success":False,"message":"Candidate not found"})
        cfg=read_settings()
        body=render_tpl(cfg.get("shortlist_template",DEFAULT_SHORTLIST_TPL),
            name=c.get("Name","Candidate"), company=cfg.get("company","Our Company"),
            interview_date=c.get("Interview Date","TBD"),
            interview_time=c.get("Interview Time","TBD"),
            interview_type=c.get("Interview Type","TBD"),
            hr_name=cfg.get("hr_name","HR Team"))
        send_email(email, f"🎉 Interview Invitation — {cfg.get('company','')}", body, cfg=cfg)
        update_field(email,"Email Sent (Shortlist)","Yes")
        return jsonify({"success":True,"message":f"Shortlist email sent to {c.get('Name','')}!"})
    except Exception as e:
        return jsonify({"success":False,"message":str(e)})

@app.route("/api/send-selected",methods=["POST"])
def api_send_selected():
    try:
        email=request.json.get("email")
        records=candidates_ws().get_all_records()
        c=next((r for r in records if r.get("Email")==email),None)
        if not c: return jsonify({"success":False,"message":"Candidate not found"})
        cfg=read_settings()
        body=render_tpl(cfg.get("selected_template",DEFAULT_SELECTED_TPL),
            name=c.get("Name","Candidate"), company=cfg.get("company","Our Company"),
            hr_name=cfg.get("hr_name","HR Team"))
        send_email(email, f"🏆 Offer Letter — Welcome to {cfg.get('company','')}!", body,
            pdf_b64=c.get("Offer Letter Data") or None,
            pdf_filename=c.get("Offer Letter Filename") or "Offer_Letter.pdf",
            cfg=cfg)
        update_field(email,"Email Sent (Selected)","Yes")
        return jsonify({"success":True,"message":f"Offer email sent to {c.get('Name','')}!"})
    except Exception as e:
        return jsonify({"success":False,"message":str(e)})

if __name__=="__main__":
    port=int(os.environ.get("PORT",5000))
    print(f"\n✅ HR Hub → http://localhost:{port}\n")
    app.run(host="0.0.0.0",port=port,debug=False)
