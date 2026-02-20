"""
╔══════════════════════════════════════════════════════════════╗
║   RANSOMWARE SIMULATION — Flask Control Panel               ║
║   [TRAINING ONLY] เข้าถึงได้เฉพาะ localhost                 ║
╚══════════════════════════════════════════════════════════════╝

ติดตั้ง: pip install flask
รัน    : python app.py
เปิด   : http://localhost:5000
"""

import os
import json
import random
import string
import threading
import queue
from datetime import datetime
from pathlib import Path
from flask import Flask, render_template, request, jsonify, Response, abort

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from docx import Document
from docx.shared import Pt, RGBColor

app = Flask(__name__)
app.config['TEMPLATES_AUTO_RELOAD'] = True
# ── Localhost-only guard ─────────────────────────────────────
@app.before_request
def localhost_only():
    if request.remote_addr not in ("127.0.0.1", "::1"):
        abort(403)

# ── Shared state ─────────────────────────────────────────────
log_queues: dict[str, queue.Queue] = {}
active_jobs: dict[str, bool] = {}

ENCRYPTED_EXT   = ".CRYPTD"
LOG_FILE        = "simulation_log.json"
TARGET_EXTENSIONS = [
    ".xlsx", ".xls", ".csv",
    ".docx", ".doc", ".pdf",
    ".pptx", ".ppt",
    ".txt", ".zip", ".png", ".jpg",
]

# ── Real file creators ───────────────────────────────────────

HEADER_FILL  = PatternFill("solid", fgColor="1F3864")
HEADER_FONT  = Font(bold=True, color="FFFFFF", size=11)
SUBROW_FILL  = PatternFill("solid", fgColor="D9E1F2")
BORDER_SIDE  = Side(style="thin", color="BFBFBF")
CELL_BORDER  = Border(left=BORDER_SIDE, right=BORDER_SIDE,
                      top=BORDER_SIDE, bottom=BORDER_SIDE)

def _style_header(ws, row, cols):
    for col in range(1, cols + 1):
        c = ws.cell(row=row, column=col)
        c.fill, c.font, c.border = HEADER_FILL, HEADER_FONT, CELL_BORDER
        c.alignment = Alignment(horizontal="center", vertical="center")

def _style_row(ws, row, cols, shade=False):
    for col in range(1, cols + 1):
        c = ws.cell(row=row, column=col)
        if shade: c.fill = SUBROW_FILL
        c.border = CELL_BORDER
        c.alignment = Alignment(vertical="center")

def make_xlsx_financial(path):
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = "Q1 Financial Report"
    ws.column_dimensions["A"].width = 28
    for col in ["B","C","D"]: ws.column_dimensions[col].width = 18
    ws.row_dimensions[1].height = 28

    ws.append(["Department", "Budget (THB)", "Actual (THB)", "Variance (%)"])
    _style_header(ws, 1, 4)

    rows = [
        ("IT Infrastructure",  4_500_000,  4_123_000),
        ("Human Resources",    2_800_000,  2_650_000),
        ("Marketing",          3_200_000,  3_410_000),
        ("Operations",         5_100_000,  4_980_000),
        ("R&D",                6_000_000,  5_750_000),
    ]
    for i, (dept, budget, actual) in enumerate(rows, start=2):
        var = round((actual - budget) / budget * 100, 2)
        ws.append([dept, budget, actual, var])
        _style_row(ws, i, 4, shade=(i % 2 == 0))
        ws.cell(i, 4).number_format = '0.00"%"'
        for col in [2, 3]:
            ws.cell(i, col).number_format = '#,##0'

    ws.append([])
    ws.append(["⚠ SIMULATION FILE — FOR TRAINING PURPOSES ONLY"])
    ws.cell(ws.max_row, 1).font = Font(color="FF0000", italic=True)

    wb.save(path)

def make_xlsx_hr(path):
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = "Employee Database"
    for col, w in zip(["A","B","C","D","E","F"], [8,22,18,18,16,20]):
        ws.column_dimensions[col].width = w
    ws.row_dimensions[1].height = 26

    ws.append(["EmpID","Full Name","Department","Position","Salary (THB)","Start Date"])
    _style_header(ws, 1, 6)

    employees = [
        (1001,"Somchai Jaidee","IT","System Administrator",55000,"01/03/2021"),
        (1002,"Nattaya Somboon","HR","HR Manager",62000,"15/06/2019"),
        (1003,"Prawit Nakorn","Finance","Senior Accountant",58000,"20/01/2020"),
        (1004,"Siriporn Thong","Marketing","Marketing Lead",60000,"10/09/2022"),
        (1005,"Krit Wongsa","IT","Network Engineer",52000,"05/11/2021"),
        (1006,"Malee Chaiya","Operations","Operations Manager",70000,"01/07/2018"),
    ]
    for i, emp in enumerate(employees, start=2):
        ws.append(list(emp))
        _style_row(ws, i, 6, shade=(i % 2 == 0))
        ws.cell(i, 5).number_format = '#,##0'

    ws.append([])
    ws.append(["⚠ SIMULATION FILE — FOR TRAINING PURPOSES ONLY"])
    ws.cell(ws.max_row, 1).font = Font(color="FF0000", italic=True)
    wb.save(path)

def make_xlsx_payroll(path):
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = "Payroll March 2025"
    for col, w in zip(["A","B","C","D","E","F"],[8,22,16,16,16,16]):
        ws.column_dimensions[col].width = w
    ws.row_dimensions[1].height = 26

    ws.append(["EmpID","Full Name","Base Salary","Bonus","Deduction","Net Pay"])
    _style_header(ws, 1, 6)

    data = [
        (1001,"Somchai Jaidee",    55000,5000,3500,56500),
        (1002,"Nattaya Somboon",   62000,8000,4200,65800),
        (1003,"Prawit Nakorn",     58000,6000,3800,60200),
        (1004,"Siriporn Thong",    60000,7000,4000,63000),
        (1005,"Krit Wongsa",       52000,4000,3200,52800),
        (1006,"Malee Chaiya",      70000,10000,5000,75000),
    ]
    for i, row in enumerate(data, start=2):
        ws.append(list(row))
        _style_row(ws, i, 6, shade=(i % 2 == 0))
        for col in range(3, 7):
            ws.cell(i, col).number_format = '#,##0'

    ws.append([])
    ws.append(["⚠ SIMULATION FILE — FOR TRAINING PURPOSES ONLY"])
    ws.cell(ws.max_row, 1).font = Font(color="FF0000", italic=True)
    wb.save(path)

def make_xlsx_server(path):
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = "Server Inventory"
    for col, w in zip(["A","B","C","D","E","F"],[20,16,18,14,14,16]):
        ws.column_dimensions[col].width = w
    ws.row_dimensions[1].height = 26

    ws.append(["Hostname","IP Address","OS","CPU Cores","RAM (GB)","Status"])
    _style_header(ws, 1, 6)

    servers = [
        ("DC01-PROD","192.168.1.10","Windows Server 2022",16,64,"Active"),
        ("FILE01-PROD","192.168.1.11","Windows Server 2019",8,32,"Active"),
        ("WEB01-PROD","192.168.1.20","Ubuntu 22.04 LTS",8,16,"Active"),
        ("DB01-PROD","192.168.1.30","Windows Server 2022",32,128,"Active"),
        ("BACKUP01","192.168.1.50","Windows Server 2019",4,16,"Active"),
        ("DEV01","192.168.2.10","Ubuntu 22.04 LTS",4,8,"Dev"),
    ]
    for i, row in enumerate(servers, start=2):
        ws.append(list(row))
        _style_row(ws, i, 6, shade=(i % 2 == 0))
        status_cell = ws.cell(i, 6)
        if row[-1] == "Active":
            status_cell.font = Font(color="00B050", bold=True)

    ws.append([])
    ws.append(["⚠ SIMULATION FILE — FOR TRAINING PURPOSES ONLY"])
    ws.cell(ws.max_row, 1).font = Font(color="FF0000", italic=True)
    wb.save(path)

def make_xlsx_kpi(path):
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = "KPI Dashboard Q1"
    for col, w in zip(["A","B","C","D","E"],[28,16,16,16,18]):
        ws.column_dimensions[col].width = w
    ws.row_dimensions[1].height = 26

    ws.append(["KPI Metric","Target","Actual","Achievement (%)","Status"])
    _style_header(ws, 1, 5)

    kpis = [
        ("System Uptime (%)",       99.9,  99.95, 100.05, "✅ Achieved"),
        ("Incident Response (hrs)",  2.0,   1.8,  110.00, "✅ Achieved"),
        ("Patch Compliance (%)",    95.0,  91.2,   96.00, "⚠ Below Target"),
        ("User Satisfaction Score",  4.5,   4.6,  102.22, "✅ Achieved"),
        ("Security Training (%)",   100.0,  87.0,   87.00, "❌ Missed"),
    ]
    for i, row in enumerate(kpis, start=2):
        ws.append(list(row))
        _style_row(ws, i, 5, shade=(i % 2 == 0))
        ws.cell(i, 4).number_format = '0.00"%"'
        status_cell = ws.cell(i, 5)
        if "✅" in row[-1]:   status_cell.font = Font(color="00B050", bold=True)
        elif "⚠" in row[-1]: status_cell.font = Font(color="FF8C00", bold=True)
        else:                  status_cell.font = Font(color="FF0000", bold=True)

    ws.append([])
    ws.append(["⚠ SIMULATION FILE — FOR TRAINING PURPOSES ONLY"])
    ws.cell(ws.max_row, 1).font = Font(color="FF0000", italic=True)
    wb.save(path)

def make_xlsx_asset(path):
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = "Asset Register"
    for col, w in zip(["A","B","C","D","E","F"],[14,24,18,16,18,14]):
        ws.column_dimensions[col].width = w
    ws.row_dimensions[1].height = 26

    ws.append(["Asset ID","Description","Category","Assigned To","Purchase Date","Value (THB)"])
    _style_header(ws, 1, 6)

    assets = [
        ("AST-001","Dell PowerEdge R740 Server","Server","IT Dept","12/03/2021",350000),
        ("AST-002","Cisco Catalyst 9300 Switch","Network","IT Dept","05/06/2020",180000),
        ("AST-003","HP EliteBook 840 G9","Laptop","Somchai J.","20/01/2023",45000),
        ("AST-004","Fortinet FortiGate 100F","Firewall","IT Dept","15/08/2022",220000),
        ("AST-005","Synology RS3621xs+ NAS","Storage","IT Dept","01/11/2021",120000),
    ]
    for i, row in enumerate(assets, start=2):
        ws.append(list(row))
        _style_row(ws, i, 6, shade=(i % 2 == 0))
        ws.cell(i, 6).number_format = '#,##0'

    ws.append([])
    ws.append(["⚠ SIMULATION FILE — FOR TRAINING PURPOSES ONLY"])
    ws.cell(ws.max_row, 1).font = Font(color="FF0000", italic=True)
    wb.save(path)

def _make_docx_base(title, subtitle="⚠ SIMULATION FILE — FOR TRAINING PURPOSES ONLY"):
    doc = Document()
    h = doc.add_heading(title, level=1)
    h.runs[0].font.color.rgb = RGBColor(0x1F, 0x38, 0x64)
    doc.add_paragraph(f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    p = doc.add_paragraph(subtitle)
    p.runs[0].font.color.rgb = RGBColor(0xFF, 0x00, 0x00)
    p.runs[0].font.italic = True
    doc.add_paragraph("")
    return doc

def make_docx_ir_plan(path):
    doc = _make_docx_base("Incident Response Plan v3.0")
    sections = [
        ("1. Purpose", "This document outlines the procedures for responding to cybersecurity incidents, including ransomware attacks, data breaches, and unauthorized access."),
        ("2. Scope", "This plan applies to all IT systems, networks, and data assets managed by the organization."),
        ("3. Incident Classification", "• P1 Critical: Full system compromise, ransomware, data breach\n• P2 High: Partial compromise, malware detection\n• P3 Medium: Suspicious activity, policy violation\n• P4 Low: Minor issues, false positives"),
        ("4. Response Procedures", "Step 1: Detection & Identification\nStep 2: Containment — isolate affected systems\nStep 3: Eradication — remove threat\nStep 4: Recovery — restore from clean backup\nStep 5: Post-Incident Review"),
        ("5. Contact Information", "IT Security Team: security@company.local\nIT Manager: it.manager@company.local\nEmergency Hotline: 02-xxx-xxxx"),
    ]
    for heading, body in sections:
        doc.add_heading(heading, level=2)
        doc.add_paragraph(body)
    doc.save(path)

def make_docx_sop(path):
    doc = _make_docx_base("SOP: IT Security Operations v2.0")
    sections = [
        ("1. Password Policy", "• Minimum 12 characters\n• Must contain uppercase, lowercase, numbers, and symbols\n• Change every 90 days\n• No password reuse for last 10 passwords"),
        ("2. Patch Management", "• Critical patches: deploy within 48 hours\n• High patches: deploy within 7 days\n• Medium/Low: monthly patch cycle\n• Test in UAT environment before production"),
        ("3. Backup Procedures", "• Daily incremental backup at 02:00\n• Weekly full backup every Sunday at 00:00\n• Monthly backup retained for 12 months\n• Test restore quarterly"),
        ("4. Access Control", "• Principle of least privilege\n• MFA required for all privileged accounts\n• Quarterly access review\n• Immediate revocation upon termination"),
    ]
    for heading, body in sections:
        doc.add_heading(heading, level=2)
        doc.add_paragraph(body)
    doc.save(path)

def make_docx_meeting(path):
    doc = _make_docx_base("Board Meeting Minutes — March 2025")
    doc.add_heading("Attendees", level=2)
    doc.add_paragraph("• CEO: Khun Wichai Sombat\n• CTO: Khun Araya Pongpan\n• IT Manager: Khun Somchai Jaidee\n• CFO: Khun Malee Chaiya")
    doc.add_heading("Agenda Items", level=2)
    items = [
        ("1. Cybersecurity Budget Review", "Board approved THB 2.5M budget for security infrastructure upgrades including EDR deployment and SOC services."),
        ("2. IT Roadmap 2025-2026", "CTO presented digital transformation roadmap. Cloud migration phase 1 approved."),
        ("3. Compliance Update", "ISO 27001 certification audit scheduled for Q3 2025."),
        ("4. Action Items", "• IT Manager to submit vendor shortlist by 31 March\n• CFO to release budget by 5 April\n• CTO to finalize cloud migration plan by 15 April"),
    ]
    for heading, body in items:
        doc.add_heading(heading, level=3)
        doc.add_paragraph(body)
    doc.save(path)

def make_docx_perf(path):
    doc = _make_docx_base("Performance Review Report 2024")
    doc.add_heading("IT Department — Annual Performance Summary", level=2)
    doc.add_paragraph("Overall department performance rating: Exceeds Expectations (4.2/5.0)")
    doc.add_heading("Key Achievements", level=2)
    doc.add_paragraph("• Successfully migrated 3 legacy systems to cloud\n• Reduced incident response time by 35%\n• Achieved 99.95% system uptime\n• Completed ISO 27001 gap assessment")
    doc.add_heading("Areas for Improvement", level=2)
    doc.add_paragraph("• Security awareness training completion rate (87% vs 100% target)\n• Patch compliance rate needs improvement\n• Documentation backlog to be cleared in Q1 2025")
    doc.save(path)

# Map: (subfolder, filename) → creator function
FILE_CREATORS = {
    ("Finance",    "Q1_Financial_Report_2025.xlsx"):    make_xlsx_financial,
    ("Finance",    "Payroll_March_2025.xlsx"):           make_xlsx_payroll,
    ("Finance",    "Budget_Planning_FY2025.xlsx"):       make_xlsx_kpi,      # reuse styled xlsx
    ("HR",         "Employee_Database_2025.xlsx"):       make_xlsx_hr,
    ("HR",         "Performance_Review_2024.docx"):      make_docx_perf,
    ("IT",         "Server_Inventory_2025.xlsx"):        make_xlsx_server,
    ("IT",         "Incident_Response_Plan_v3.docx"):    make_docx_ir_plan,
    ("IT",         "Firewall_Rules_Backup.txt"):         None,
    ("Management", "KPI_Dashboard_2025.xlsx"):           make_xlsx_kpi,
    ("Management", "Board_Meeting_Minutes_Mar2025.docx"):make_docx_meeting,
    ("Operations", "Asset_Register_Hardware.xlsx"):      make_xlsx_asset,
    ("Operations", "SOP_IT_Security_v2.docx"):           make_docx_sop,
    ("Operations", "Vendor_List_2025.xlsx"):             make_xlsx_asset,    # reuse styled xlsx
}

# ── Helpers ──────────────────────────────────────────────────
def new_job_id():
    return ''.join(random.choices(string.ascii_lowercase + string.digits, k=8))

def push(q: queue.Queue, event: str, data: str):
    q.put(f"event: {event}\ndata: {json.dumps({'msg': data, 'time': datetime.now().strftime('%H:%M:%S')})}\n\n")

def done(q: queue.Queue):
    q.put(f"event: done\ndata: {{}}\n\n")

# ── Routes ───────────────────────────────────────────────────
@app.route("/")
def index():
    return render_template("index.html")

@app.route("/sportzone")
def sportzone():
    return render_template("sportzone_th.html")

@app.route("/api/generate", methods=["POST"])
def api_generate():
    folder = request.json.get("folder", "").strip()
    if not folder:
        return jsonify({"error": "กรุณาระบุ Target Folder"}), 400

    job_id = new_job_id()
    q = queue.Queue()
    log_queues[job_id] = q

    def run():
        try:
            base = Path(folder)
            base.mkdir(parents=True, exist_ok=True)
            push(q, "log", f"📁 สร้างโฟลเดอร์: {folder}")
            push(q, "log", "")
            total = 0
            current_sub = None
            for (subfolder, fname), creator in FILE_CREATORS.items():
                sub = base / subfolder
                sub.mkdir(exist_ok=True)
                if subfolder != current_sub:
                    push(q, "log", f"📂 {subfolder}/")
                    current_sub = subfolder
                fpath = sub / fname
                try:
                    if creator is None:
                        # plain text fallback (e.g. .txt)
                        with open(fpath, "w", encoding="utf-8") as f:
                            f.write("# SIMULATION FILE — FOR TRAINING PURPOSES ONLY\n"
                                    f"Generated: {datetime.now().isoformat()}\n")
                    else:
                        creator(fpath)
                    push(q, "log", f"   ✅ {fname}")
                    total += 1
                except Exception as e:
                    push(q, "log", f"   ❌ {fname}: {e}")
            push(q, "log", "")
            push(q, "log", f"✔ สร้างไฟล์ Dummy เสร็จสิ้น: {total} ไฟล์")
        except Exception as e:
            push(q, "log", f"❌ Error: {e}")
        finally:
            done(q)

    threading.Thread(target=run, daemon=True).start()
    return jsonify({"job_id": job_id})


@app.route("/api/encrypt", methods=["POST"])
def api_encrypt():
    folder = request.json.get("folder", "").strip()
    if not folder:
        return jsonify({"error": "กรุณาระบุ Target Folder"}), 400

    job_id = new_job_id()
    q = queue.Queue()
    log_queues[job_id] = q

    def run():
        try:
            folder_path = Path(folder)
            if not folder_path.exists():
                push(q, "log", f"❌ ไม่พบโฟลเดอร์: {folder}")
                done(q); return

            victim_id = ''.join(random.choices(string.ascii_uppercase + string.digits, k=12))
            push(q, "log", f"🔴 เริ่ม Simulation Encrypt")
            push(q, "log", f"   Victim ID: {victim_id}")
            push(q, "log", f"   Target: {folder}")
            push(q, "log", "")

            log = {"victim_id": victim_id, "timestamp": datetime.now().isoformat(),
                   "target_folder": str(folder_path.resolve()), "files": []}
            count = 0

            for fp in folder_path.rglob("*"):
                if not fp.is_file(): continue
                if fp.suffix.lower() not in TARGET_EXTENSIONS: continue
                if fp.suffix == ENCRYPTED_EXT: continue

                new_fp = fp.with_name(fp.name + ENCRYPTED_EXT)
                try:
                    fp.rename(new_fp)
                    log["files"].append({"original": str(fp), "encrypted": str(new_fp)})
                    push(q, "log", f"🔒 {fp.name}  →  {new_fp.name}")
                    count += 1
                except Exception as e:
                    push(q, "log", f"⚠ SKIP {fp.name}: {e}")

            # save log
            log_path = folder_path / LOG_FILE
            with open(log_path, "w", encoding="utf-8") as f:
                json.dump(log, f, ensure_ascii=False, indent=2)

            # README
            readme = folder_path / "README_DECRYPT.txt"
            with open(readme, "w", encoding="utf-8") as f:
                f.write(f"""

!!! YOUR FILES HAVE BEEN ENCRYPTED !!!              
DarkVault Ransomware v3.1                 

All your important files have been encrypted
with strong encryption.

You cannot recover your files without a
unique decryption key.

VICTIM ID : {victim_id}
DATE      : {datetime.now().strftime('%Y-%m-%d %H:%M:%S')} UTC+7

To recover your files:
1. Send 0.15 BTC to the address below
2. Contact us with your Victim ID

Bitcoin Address:
1A2B3C4D5E6F7G8H9I0JXXXX

If you attempt to modify or restore files
without our tool, your data may be lost permanently.

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
⚠⚠⚠  SIMULATION ONLY — FOR TRAINING PURPOSES  ⚠⚠⚠
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
""")

            push(q, "log", "")
            push(q, "log", f"📄 สร้าง README_DECRYPT.txt แล้ว")
            push(q, "log", f"✔ Simulation เสร็จสิ้น: {count} ไฟล์ถูก 'เข้ารหัส'")
        except Exception as e:
            push(q, "log", f"❌ Error: {e}")
        finally:
            done(q)

    threading.Thread(target=run, daemon=True).start()
    return jsonify({"job_id": job_id})


@app.route("/api/restore", methods=["POST"])
def api_restore():
    folder = request.json.get("folder", "").strip()
    if not folder:
        return jsonify({"error": "กรุณาระบุ Target Folder"}), 400

    job_id = new_job_id()
    q = queue.Queue()
    log_queues[job_id] = q

    def run():
        try:
            folder_path = Path(folder)
            log_path = folder_path / LOG_FILE
            push(q, "log", f"🟢 เริ่ม Restore Files")
            push(q, "log", f"   Target: {folder}")
            push(q, "log", "")

            restored = 0

            if log_path.exists():
                push(q, "log", "📋 ใช้ Log File (แม่นยำ)")
                with open(log_path, "r", encoding="utf-8") as f:
                    log = json.load(f)
                push(q, "log", f"   Victim ID: {log.get('victim_id','?')}")
                push(q, "log", "")
                for entry in log["files"]:
                    enc = Path(entry["encrypted"])
                    orig = Path(entry["original"])
                    if enc.exists():
                        try:
                            enc.rename(orig)
                            push(q, "log", f"✅ {enc.name}  →  {orig.name}")
                            restored += 1
                        except Exception as e:
                            push(q, "log", f"❌ {enc.name}: {e}")
                    else:
                        push(q, "log", f"⚠ ไม่พบ: {enc.name}")
            else:
                push(q, "log", "⚠ ไม่พบ Log File — Scan นามสกุล .CRYPTD")
                for fp in folder_path.rglob(f"*{ENCRYPTED_EXT}"):
                    if not fp.is_file(): continue
                    orig = fp.with_name(fp.name[:-len(ENCRYPTED_EXT)])
                    try:
                        fp.rename(orig)
                        push(q, "log", f"✅ {fp.name}  →  {orig.name}")
                        restored += 1
                    except Exception as e:
                        push(q, "log", f"❌ {fp.name}: {e}")

            # cleanup
            for fname in [LOG_FILE, "README_DECRYPT.txt"]:
                fpath = folder_path / fname
                if fpath.exists():
                    fpath.unlink()
                    push(q, "log", f"🗑 ลบ {fname} แล้ว")

            push(q, "log", "")
            push(q, "log", f"✔ กู้คืนเสร็จสิ้น: {restored} ไฟล์")
        except Exception as e:
            push(q, "log", f"❌ Error: {e}")
        finally:
            done(q)

    threading.Thread(target=run, daemon=True).start()
    return jsonify({"job_id": job_id})


@app.route("/api/stream/<job_id>")
def stream(job_id):
    q = log_queues.get(job_id)
    if not q:
        return Response("data: {}\n\n", mimetype="text/event-stream")

    def generate():
        while True:
            try:
                msg = q.get(timeout=30)
                yield msg
                if msg.startswith("event: done"):
                    log_queues.pop(job_id, None)
                    break
            except queue.Empty:
                yield "event: ping\ndata: {}\n\n"

    return Response(generate(), mimetype="text/event-stream",
                    headers={"Cache-Control": "no-cache", "X-Accel-Buffering": "no"})


if __name__ == "__main__":
    print("""
╔══════════════════════════════════════════╗
║  Ransomware Simulation — Control Panel  ║
║  [TRAINING ONLY]                        ║
╠══════════════════════════════════════════╣
║  URL: http://localhost:5000             ║
║  เข้าถึงได้เฉพาะ localhost เท่านั้น      ║
╚══════════════════════════════════════════╝
""")
    app.run(host="127.0.0.1", port=5000, debug=False)
    # Change debug=False if on production