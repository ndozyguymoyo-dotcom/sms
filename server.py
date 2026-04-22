#!/usr/bin/env python3
"""
Fourzero Digital - Agency Command Centre
Flask + SQLite backend. Run: python server.py
"""
import sqlite3, json, os, datetime, webbrowser, threading, time, io, csv
from flask import Flask, jsonify, request, send_from_directory, send_file, Response

BASE = os.path.dirname(os.path.abspath(__file__))
DB   = os.path.join(BASE, 'fourzero.db')
STATIC = os.path.join(BASE, 'static')

app = Flask(__name__, static_folder=STATIC, static_url_path='')

def db():
    c = sqlite3.connect(DB); c.row_factory = sqlite3.Row
    c.execute("PRAGMA journal_mode=WAL"); return c

def init_db():
    c = db()
    c.executescript("""
    CREATE TABLE IF NOT EXISTS leads(
      id TEXT PRIMARY KEY, name TEXT NOT NULL, specialty TEXT, hospital TEXT,
      suburb TEXT, phone TEXT, email TEXT, website TEXT, gbp_url TEXT,
      instagram TEXT, review_count INTEGER DEFAULT 0,
      outreach_stage TEXT DEFAULT 'Cold', audit_status TEXT DEFAULT 'Pending',
      tier_pitched TEXT DEFAULT 'TBD', priority_score INTEGER DEFAULT 3,
      notes TEXT, last_touched TEXT, created_at TEXT);
    CREATE TABLE IF NOT EXISTS activities(
      id TEXT PRIMARY KEY, lead_id TEXT, type TEXT, notes TEXT, ts TEXT);
    CREATE TABLE IF NOT EXISTS kpis(key TEXT PRIMARY KEY, value REAL DEFAULT 0);
    CREATE TABLE IF NOT EXISTS checklist(key TEXT PRIMARY KEY, done INTEGER DEFAULT 0);
    CREATE TABLE IF NOT EXISTS settings(key TEXT PRIMARY KEY, value TEXT);
    CREATE TABLE IF NOT EXISTS client_tasks(
      id TEXT PRIMARY KEY, lead_id TEXT NOT NULL, title TEXT NOT NULL,
      description TEXT, category TEXT, status TEXT DEFAULT 'Not Started',
      priority TEXT DEFAULT 'Medium', due_date TEXT, completed_at TEXT,
      created_at TEXT, updated_at TEXT, month_num INTEGER DEFAULT 1,
      recurring TEXT DEFAULT 'none');
    CREATE INDEX IF NOT EXISTS idx_tasks_lead ON client_tasks(lead_id);
    CREATE TABLE IF NOT EXISTS client_meta(
      lead_id TEXT PRIMARY KEY, onboarded_date TEXT, contract_start TEXT,
      contract_months INTEGER DEFAULT 6, monthly_fee INTEGER DEFAULT 7950,
      package_applied TEXT);
    """)
    c.commit(); c.close()

def rows(c, sql, p=()):
    return [dict(r) for r in c.execute(sql, p).fetchall()]

def ts(): return datetime.datetime.utcnow().isoformat()
import random, string
_ID_COUNTER = 0
def nid(prefix='L'):
    global _ID_COUNTER
    _ID_COUNTER += 1
    rand = ''.join(random.choices(string.ascii_uppercase + string.digits, k=4))
    return f"{prefix}{datetime.datetime.utcnow().strftime('%Y%m%d%H%M%S')}{_ID_COUNTER:05d}{rand}"

@app.after_request
def cors(r):
    r.headers['Access-Control-Allow-Origin'] = '*'
    r.headers['Access-Control-Allow-Headers'] = 'Content-Type'
    r.headers['Access-Control-Allow-Methods'] = 'GET,POST,PUT,DELETE,OPTIONS'
    return r

# ── Static ──
@app.route('/')
def index(): return send_from_directory(STATIC, 'index.html')

@app.route('/template.xlsx')
def template():
    """Download a proper Excel template with headers and examples"""
    try:
        import openpyxl
        from openpyxl.styles import Font, PatternFill, Alignment
    except ImportError:
        return jsonify({'error': 'openpyxl not installed'}), 500
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'Leads'
    headers = ['Name','Specialty','Hospital','Suburb','Phone','Email','Website','GBP URL','Instagram','Reviews','Stage','Audit','Tier','Priority','Notes']
    ws.append(headers)
    # Header styling
    for c in ws[1]:
        c.font = Font(bold=True, color='FFFFFF')
        c.fill = PatternFill('solid', fgColor='E8192C')
        c.alignment = Alignment(horizontal='left', vertical='center')
    # Example rows
    examples = [
        ['Dr Thando Mbeki','Gynaecologist','Netcare Sunninghill','Sunninghill','011 234 5678','thando@practice.co.za','https://drthando.co.za','','@drthando',42,'Cold','Pending','TBD',5,'High priority — close colleague of Dr Kakudji'],
        ['Dr Sarah van der Merwe','Dermatologist','Sandton Mediclinic','Sandton','011 567 8901','sarah@skinclinic.co.za','https://skinclinic.co.za','','@skinclinicjhb',87,'Cold','Pending','TBD',4,'Runs Botox clinic Fri only'],
        ['Dr Sipho Khumalo','Plastic Surgeon','Morningside Mediclinic','Morningside','011 789 0123','info@sipho.co.za','','','',23,'Cold','Pending','TBD',3,''],
    ]
    for row in examples: ws.append(row)
    # Column widths
    widths = [22,20,26,18,16,26,26,20,16,10,14,12,14,10,30]
    for i,w in enumerate(widths, 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w
    ws.row_dimensions[1].height = 22
    ws.freeze_panes = 'A2'
    buf = io.BytesIO(); wb.save(buf); buf.seek(0)
    return send_file(buf, as_attachment=True, download_name='fourzero_leads_template.xlsx',
                     mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')

# ── Leads ──
@app.route('/api/leads', methods=['GET'])
def list_leads():
    c = db(); d = rows(c, "SELECT * FROM leads ORDER BY created_at DESC"); c.close()
    return jsonify(d)

@app.route('/api/leads', methods=['POST'])
def create_lead():
    d = request.get_json() or {}; now = ts(); lid = d.get('id') or nid()
    c = db()
    c.execute("INSERT INTO leads VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
      (lid, d.get('name',''), d.get('specialty',''), d.get('hospital',''), d.get('suburb',''),
       d.get('phone',''), d.get('email',''), d.get('website',''), d.get('gbp_url',''),
       d.get('instagram',''), int(d.get('review_count') or 0),
       d.get('outreach_stage','Cold'), d.get('audit_status','Pending'),
       d.get('tier_pitched','TBD'), int(d.get('priority_score') or 3),
       d.get('notes',''), now, now))
    c.commit()
    r = dict(c.execute("SELECT * FROM leads WHERE id=?", (lid,)).fetchone()); c.close()
    return jsonify(r), 201

@app.route('/api/leads/<lid>', methods=['PUT'])
def update_lead(lid):
    d = request.get_json() or {}; now = ts()
    c = db()
    c.execute("""UPDATE leads SET name=?,specialty=?,hospital=?,suburb=?,phone=?,email=?,
      website=?,gbp_url=?,instagram=?,review_count=?,outreach_stage=?,audit_status=?,
      tier_pitched=?,priority_score=?,notes=?,last_touched=? WHERE id=?""",
      (d.get('name',''), d.get('specialty',''), d.get('hospital',''), d.get('suburb',''),
       d.get('phone',''), d.get('email',''), d.get('website',''), d.get('gbp_url',''),
       d.get('instagram',''), int(d.get('review_count') or 0),
       d.get('outreach_stage','Cold'), d.get('audit_status','Pending'),
       d.get('tier_pitched','TBD'), int(d.get('priority_score') or 3),
       d.get('notes',''), now, lid))
    c.commit()
    r = c.execute("SELECT * FROM leads WHERE id=?", (lid,)).fetchone()
    c.close(); return jsonify(dict(r)) if r else ('Not found', 404)

@app.route('/api/leads/<lid>', methods=['DELETE'])
def del_lead(lid):
    c = db(); c.execute("DELETE FROM activities WHERE lead_id=?", (lid,))
    c.execute("DELETE FROM leads WHERE id=?", (lid,))
    c.commit(); c.close(); return jsonify({'ok': True})

@app.route('/api/leads/bulk-delete', methods=['POST'])
def bulk_delete():
    ids = (request.get_json() or {}).get('ids', [])
    if not ids: return jsonify({'deleted': 0})
    c = db()
    ph = ','.join('?' * len(ids))
    c.execute(f"DELETE FROM activities WHERE lead_id IN ({ph})", ids)
    c.execute(f"DELETE FROM leads WHERE id IN ({ph})", ids)
    c.commit(); c.close(); return jsonify({'deleted': len(ids)})

@app.route('/api/leads/<lid>/stage', methods=['PUT'])
def update_stage(lid):
    """Lightweight stage-only update for drag-and-drop"""
    d = request.get_json() or {}
    new_stage = d.get('stage')
    if not new_stage: return jsonify({'error': 'stage required'}), 400
    now = ts()
    c = db()
    old = c.execute("SELECT outreach_stage FROM leads WHERE id=?", (lid,)).fetchone()
    if not old: c.close(); return jsonify({'error': 'not found'}), 404
    c.execute("UPDATE leads SET outreach_stage=?, last_touched=? WHERE id=?", (new_stage, now, lid))
    if old[0] != new_stage:
        c.execute("INSERT INTO activities VALUES (?,?,?,?,?)",
                  (nid('S'), lid, 'stage', f"Stage: {old[0]} → {new_stage} (drag)", now))
    c.commit(); c.close()
    return jsonify({'ok': True, 'from': old[0], 'to': new_stage})

# ── Excel / CSV Upload ──
@app.route('/api/upload', methods=['POST'])
def upload():
    if 'file' not in request.files:
        return jsonify({'error': 'No file uploaded'}), 400
    f = request.files['file']
    fname = (f.filename or '').lower()
    if not fname:
        return jsonify({'error': 'No filename'}), 400

    # Very permissive column name mapping — many variants accepted
    MAP = {
        # name
        'name':'name','dr name':'name','doctor':'name','doctor name':'name',
        'full name':'name','dr':'name','practitioner':'name','first name':'name',
        # specialty
        'specialty':'specialty','speciality':'specialty','spec':'specialty','type':'specialty',
        'category':'specialty','discipline':'specialty',
        # hospital
        'hospital':'hospital','practice':'hospital','clinic':'hospital','affiliation':'hospital',
        'workplace':'hospital','location name':'hospital',
        # suburb
        'suburb':'suburb','area':'suburb','location':'suburb','city':'suburb',
        'town':'suburb','region':'suburb',
        # phone
        'phone':'phone','tel':'phone','telephone':'phone','mobile':'phone',
        'cell':'phone','cellphone':'phone','contact':'phone','number':'phone',
        'contact number':'phone','phone number':'phone',
        # email
        'email':'email','e-mail':'email','email address':'email','mail':'email',
        # web
        'website':'website','url':'website','web':'website','site':'website','webpage':'website',
        # gbp
        'gbp':'gbp_url','gbp url':'gbp_url','google':'gbp_url','google maps':'gbp_url',
        'maps':'gbp_url','google business':'gbp_url',
        # ig
        'instagram':'instagram','ig':'instagram','insta':'instagram','instagram handle':'instagram',
        # reviews
        'reviews':'review_count','review count':'review_count','review_count':'review_count',
        'no of reviews':'review_count','rating count':'review_count',
        # stage
        'stage':'outreach_stage','outreach stage':'outreach_stage','status':'outreach_stage',
        'pipeline':'outreach_stage','pipeline stage':'outreach_stage',
        # audit
        'audit':'audit_status','audit status':'audit_status',
        # tier
        'tier':'tier_pitched','package':'tier_pitched','plan':'tier_pitched',
        'tier pitched':'tier_pitched','product':'tier_pitched',
        # priority
        'priority':'priority_score','score':'priority_score','priority score':'priority_score',
        'rating':'priority_score',
        # notes
        'notes':'notes','note':'notes','comments':'notes','comment':'notes',
        'remarks':'notes','observation':'notes','observations':'notes',
    }
    VALID_STAGES = {'cold':'Cold','emailed':'Emailed','fu1':'FU1','fu2':'FU2',
                    'break-up':'Break-up','breakup':'Break-up','responded':'Responded',
                    'meeting booked':'Meeting Booked','meeting':'Meeting Booked',
                    'proposal sent':'Proposal Sent','proposal':'Proposal Sent',
                    'closed-won':'Closed-Won','closed won':'Closed-Won','won':'Closed-Won',
                    'closed-lost':'Closed-Lost','closed lost':'Closed-Lost','lost':'Closed-Lost'}
    VALID_TIERS = {'essential':'Essential','ess':'Essential','basic':'Essential',
                   'professional':'Professional','pro':'Professional',
                   'authority':'Authority','auth':'Authority','premium':'Authority'}
    VALID_AUDIT = {'pending':'Pending','produced':'Produced','done':'Produced','sent':'Sent','delivered':'Sent'}

    def cell_str(v):
        if v is None: return ''
        s = str(v).strip()
        if s.lower() in ('none','nan','n/a','na','-','null',''): return ''
        return s

    def map_row(raw):
        out = {}
        for k, v in raw.items():
            if k is None: continue
            key = str(k).strip().lower()
            field = MAP.get(key)
            if not field: continue
            val = cell_str(v)
            if not val: continue
            if field == 'outreach_stage':
                out[field] = VALID_STAGES.get(val.lower(), 'Cold')
            elif field == 'tier_pitched':
                out[field] = VALID_TIERS.get(val.lower(), 'TBD')
            elif field == 'audit_status':
                out[field] = VALID_AUDIT.get(val.lower(), 'Pending')
            elif field == 'review_count':
                try: out[field] = int(float(val))
                except: out[field] = 0
            elif field == 'priority_score':
                try:
                    n = int(float(val))
                    out[field] = max(1, min(5, n))
                except: out[field] = 3
            else:
                out[field] = val
        return out

    leads_out = []
    try:
        content = f.read()
        if fname.endswith(('.xlsx', '.xlsm', '.xls')):
            try:
                import openpyxl
            except ImportError:
                return jsonify({'error': 'Excel support not installed. Run: pip install openpyxl'}), 500
            try:
                wb = openpyxl.load_workbook(io.BytesIO(content), read_only=True, data_only=True)
            except Exception as e:
                return jsonify({'error': f'Could not open Excel file: {e}. If this is an old .xls file, save it as .xlsx first.'}), 400
            ws = wb.active
            headers = None
            for i, row in enumerate(ws.iter_rows(values_only=True)):
                if not row or all(c is None for c in row): continue
                if headers is None:
                    headers = [cell_str(c).strip() for c in row]
                    continue
                raw = {headers[j]: (row[j] if j < len(row) else None) for j in range(len(headers))}
                mapped = map_row(raw)
                if mapped.get('name'): leads_out.append(mapped)
            wb.close()
        elif fname.endswith('.csv'):
            try:
                text = content.decode('utf-8-sig')
            except:
                try: text = content.decode('latin-1')
                except: return jsonify({'error': 'Could not decode CSV'}), 400
            reader = csv.DictReader(io.StringIO(text))
            for raw in reader:
                mapped = map_row(raw)
                if mapped.get('name'): leads_out.append(mapped)
        else:
            return jsonify({'error': f'Unsupported format: {fname}. Use .xlsx, .xls, or .csv'}), 400
    except Exception as e:
        return jsonify({'error': f'File read error: {e}'}), 500

    if not leads_out:
        return jsonify({'error': 'No valid rows found. Make sure row 1 has column headers like "Name" or "Doctor Name", and at least one data row has a name filled in.'}), 400

    c = db(); inserted = 0
    for l in leads_out:
        try:
            now = ts(); lid = nid()
            c.execute("INSERT INTO leads VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
              (lid, l.get('name',''), l.get('specialty',''), l.get('hospital',''), l.get('suburb',''),
               l.get('phone',''), l.get('email',''), l.get('website',''), l.get('gbp_url',''),
               l.get('instagram',''), int(l.get('review_count') or 0),
               l.get('outreach_stage','Cold'), l.get('audit_status','Pending'),
               l.get('tier_pitched','TBD'), int(l.get('priority_score') or 3),
               l.get('notes',''), now, now))
            inserted += 1
        except Exception as e:
            print(f"Skip row ({l.get('name','?')}): {e}")
    c.commit(); c.close()
    return jsonify({'ok': True, 'inserted': inserted, 'total': len(leads_out),
                    'preview': leads_out[:5]})

# ── Activities ──
@app.route('/api/activities', methods=['GET'])
def list_acts():
    lid = request.args.get('lead_id')
    c = db()
    if lid: d = rows(c, "SELECT * FROM activities WHERE lead_id=? ORDER BY ts DESC", (lid,))
    else: d = rows(c, "SELECT * FROM activities ORDER BY ts DESC LIMIT 300")
    c.close(); return jsonify(d)

@app.route('/api/activities', methods=['POST'])
def create_act():
    d = request.get_json() or {}; now = ts(); aid = nid('A')
    c = db()
    c.execute("INSERT INTO activities VALUES (?,?,?,?,?)",
              (aid, d['lead_id'], d.get('type','note'), d.get('notes',''), now))
    c.execute("UPDATE leads SET last_touched=? WHERE id=?", (now, d['lead_id']))
    if d.get('new_stage'):
        old = c.execute("SELECT outreach_stage FROM leads WHERE id=?", (d['lead_id'],)).fetchone()
        c.execute("UPDATE leads SET outreach_stage=? WHERE id=?", (d['new_stage'], d['lead_id']))
        if old:
            c.execute("INSERT INTO activities VALUES (?,?,?,?,?)",
                      (nid('S'), d['lead_id'], 'stage', f"Stage: {old[0]} → {d['new_stage']}", now))
    if d.get('new_audit'):
        c.execute("UPDATE leads SET audit_status=? WHERE id=?", (d['new_audit'], d['lead_id']))
    c.commit()
    r = dict(c.execute("SELECT * FROM activities WHERE id=?", (aid,)).fetchone()); c.close()
    return jsonify(r), 201

# ── KPIs / Checklist ──
@app.route('/api/kpis', methods=['GET'])
def get_kpis():
    c = db(); d = {r['key']:r['value'] for r in c.execute("SELECT * FROM kpis").fetchall()}; c.close()
    return jsonify(d)

@app.route('/api/kpis', methods=['POST'])
def save_kpis():
    c = db()
    for k,v in (request.get_json() or {}).items():
        c.execute("INSERT OR REPLACE INTO kpis VALUES (?,?)", (k, v))
    c.commit(); c.close(); return jsonify({'ok': True})

@app.route('/api/checklist', methods=['GET'])
def get_cl():
    c = db(); d = {r['key']:bool(r['done']) for r in c.execute("SELECT * FROM checklist").fetchall()}; c.close()
    return jsonify(d)

@app.route('/api/checklist/<key>', methods=['POST'])
def set_cl(key):
    c = db()
    c.execute("INSERT OR REPLACE INTO checklist VALUES (?,?)",
              (key, 1 if (request.get_json() or {}).get('done') else 0))
    c.commit(); c.close(); return jsonify({'ok': True})

@app.route('/api/settings', methods=['GET'])
def get_settings():
    c = db()
    d = {r['key']: r['value'] for r in c.execute("SELECT * FROM settings").fetchall()}
    c.close()
    return jsonify(d)

@app.route('/api/settings', methods=['POST'])
def save_settings():
    d = request.get_json() or {}
    c = db()
    for k, v in d.items():
        c.execute("INSERT OR REPLACE INTO settings VALUES (?, ?)", (k, str(v) if v is not None else ''))
    c.commit(); c.close()
    return jsonify({'ok': True})

# ── Package templates (monthly fulfillment tasks per tier) ──
PACKAGE_TEMPLATES = {
    'Essential': {
        'fee': 4950,
        'description': 'GBP optimisation · Basic local SEO · 4 posts/mo · Monthly report',
        'tasks': [
            ('GBP audit & optimisation', 'Monthly Google Business Profile check: photos, Q&A, services, categories. Fix any NAP inconsistencies.', 'GBP', 'High', 5, 'monthly'),
            ('Create 4 GBP posts', 'Title, 150-word body, CTA, image brief for each. Covers clinic news, health tips, procedure spotlights.', 'Content', 'High', 10, 'monthly'),
            ('Directory sync check', 'Medpages, Snymed, hospital directory, HPCSA. Flag any NAP issues.', 'Local SEO', 'Medium', 14, 'monthly'),
            ('Review request campaign', 'Send SMS/WhatsApp to 20 recent patients using approved template.', 'Reputation', 'Medium', 18, 'monthly'),
            ('3 Q&A entries on GBP', 'Pre-answer common patient questions — booking, hours, procedures, medical aid.', 'GBP', 'Low', 22, 'monthly'),
            ('Monthly performance report', 'One-page client report: GBP views, calls, directions, review velocity.', 'Analytics', 'High', 28, 'monthly'),
        ]
    },
    'Professional': {
        'fee': 7950,
        'description': 'Everything in Essential + Website updates · 2 blogs/mo · 8 social posts · Full analytics',
        'tasks': [
            ('GBP audit & optimisation', 'Monthly Google Business Profile check: photos, Q&A, services, categories. Fix any NAP inconsistencies.', 'GBP', 'High', 3, 'monthly'),
            ('Create 4 GBP posts', 'Title, 150-word body, CTA, image brief for each.', 'Content', 'High', 7, 'monthly'),
            ('Write 2 blog articles', '700–1000 words each. SA SEO-optimised. Client-approved topics. HPCSA-compliant.', 'Content', 'High', 12, 'monthly'),
            ('Publish 8 social posts', 'Instagram + Facebook. Mix: clinic news, health tips, behind-the-scenes, patient testimonials (consent required).', 'Social', 'High', 15, 'monthly'),
            ('Website content update', 'Add/refresh one service page, update doctor bio if needed, check all contact forms work.', 'Website', 'Medium', 18, 'monthly'),
            ('Directory sync & citations', 'Medpages, Snymed, hospital directory, HPCSA, 2 new local directories.', 'Local SEO', 'Medium', 20, 'monthly'),
            ('Review request campaign', 'SMS/WhatsApp to 30 recent patients. Follow up any 4-star reviews with 5-star ask.', 'Reputation', 'Medium', 22, 'monthly'),
            ('5 Q&A entries on GBP', 'Pre-answer common patient questions covering bookings, procedures, aftercare, medical aid.', 'GBP', 'Low', 24, 'monthly'),
            ('Monthly performance report', 'Full multi-page: GBP, website analytics (GA), social engagement, review velocity. Prep strategy call.', 'Analytics', 'High', 28, 'monthly'),
            ('Strategy call (30 min)', 'Walk client through month\'s results. Get next month priorities. Surface any blockers.', 'Client Success', 'High', 30, 'monthly'),
        ]
    },
    'Authority': {
        'fee': 12950,
        'description': 'Everything in Professional + Video content · Paid ads management · Referral programme · Weekly stand-ups',
        'tasks': [
            ('GBP audit & optimisation', 'Monthly Google Business Profile deep check: photos, Q&A, services, categories, competitor benchmark.', 'GBP', 'High', 3, 'monthly'),
            ('Create 6 GBP posts', 'Title, 150-word body, CTA, image/video brief for each. Weekly cadence.', 'Content', 'High', 7, 'monthly'),
            ('Write 4 blog articles', '700–1000 words each. SA SEO-optimised. Pillar + cluster strategy. HPCSA-compliant.', 'Content', 'High', 12, 'monthly'),
            ('Publish 12 social posts', 'Instagram + Facebook + LinkedIn. Mix content types. Stories and reels included.', 'Social', 'High', 15, 'monthly'),
            ('Produce 2 video pieces', 'Doctor-authored education videos, 60-90sec. Scripts, filming brief, post-production.', 'Video', 'High', 18, 'monthly'),
            ('Website content update', 'Add/refresh service pages, update case studies (consent required), optimise CTAs.', 'Website', 'Medium', 20, 'monthly'),
            ('Paid ads management', 'Google Ads + Meta campaigns. Daily budget management, A/B test creative, weekly optimisation.', 'Paid Ads', 'High', 22, 'monthly'),
            ('Directory sync & citations', 'Full citation audit. Medpages, Snymed, hospital, HPCSA + 5 new directories.', 'Local SEO', 'Medium', 20, 'monthly'),
            ('Review request campaign', 'SMS/WhatsApp to 50 recent patients. Automate 4-star → 5-star follow-up sequence.', 'Reputation', 'High', 22, 'monthly'),
            ('Referral programme touches', 'Outreach to 5 referring GPs. Send practice update with latest success metrics.', 'Referral', 'Medium', 25, 'monthly'),
            ('5 Q&A entries on GBP', 'Pre-answer common patient questions covering bookings, procedures, aftercare, medical aid.', 'GBP', 'Low', 24, 'monthly'),
            ('Monthly performance report', 'Executive dashboard: GBP, web analytics, social, ads ROI, review velocity, referral pipeline.', 'Analytics', 'High', 28, 'monthly'),
            ('Weekly stand-up calls', '15-min check-in every week. Covered: last week results, this week priorities, any blockers.', 'Client Success', 'High', 7, 'weekly'),
            ('Monthly strategy call (45 min)', 'Deep dive on month\'s results + next month roadmap. Decision-ready for the doctor.', 'Client Success', 'High', 30, 'monthly'),
        ]
    }
}

# ── Client Tasks CRUD ──
@app.route('/api/tasks', methods=['GET'])
def list_tasks():
    lid = request.args.get('lead_id')
    c = db()
    if lid:
        d = rows(c, "SELECT * FROM client_tasks WHERE lead_id=? ORDER BY month_num, due_date, priority DESC", (lid,))
    else:
        d = rows(c, "SELECT * FROM client_tasks ORDER BY due_date DESC LIMIT 500")
    c.close()
    return jsonify(d)

@app.route('/api/tasks', methods=['POST'])
def create_task():
    d = request.get_json() or {}
    now = ts(); tid = nid('T')
    c = db()
    c.execute("""INSERT INTO client_tasks VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)""",
      (tid, d.get('lead_id'), d.get('title',''), d.get('description',''),
       d.get('category','General'), d.get('status','Not Started'),
       d.get('priority','Medium'), d.get('due_date'), d.get('completed_at'),
       now, now, int(d.get('month_num') or 1), d.get('recurring','none')))
    c.commit()
    r = dict(c.execute("SELECT * FROM client_tasks WHERE id=?", (tid,)).fetchone())
    c.close()
    return jsonify(r), 201

@app.route('/api/tasks/<tid>', methods=['PUT'])
def update_task(tid):
    d = request.get_json() or {}; now = ts()
    c = db()
    # If marking done, stamp completed_at
    completed_at = d.get('completed_at')
    if d.get('status') == 'Done' and not completed_at:
        completed_at = now
    elif d.get('status') != 'Done':
        completed_at = None
    c.execute("""UPDATE client_tasks SET title=?, description=?, category=?, status=?,
      priority=?, due_date=?, completed_at=?, updated_at=?, month_num=?, recurring=? WHERE id=?""",
      (d.get('title',''), d.get('description',''), d.get('category','General'),
       d.get('status','Not Started'), d.get('priority','Medium'),
       d.get('due_date'), completed_at, now,
       int(d.get('month_num') or 1), d.get('recurring','none'), tid))
    c.commit()
    r = c.execute("SELECT * FROM client_tasks WHERE id=?", (tid,)).fetchone()
    c.close()
    return jsonify(dict(r)) if r else ('Not found', 404)

@app.route('/api/tasks/<tid>', methods=['DELETE'])
def del_task(tid):
    c = db(); c.execute("DELETE FROM client_tasks WHERE id=?", (tid,))
    c.commit(); c.close(); return jsonify({'ok': True})

@app.route('/api/tasks/<tid>/toggle', methods=['POST'])
def toggle_task(tid):
    """Quick toggle done/not done"""
    c = db()
    row = c.execute("SELECT status FROM client_tasks WHERE id=?", (tid,)).fetchone()
    if not row: c.close(); return jsonify({'error':'not found'}), 404
    new_status = 'Not Started' if row[0] == 'Done' else 'Done'
    now = ts()
    completed = now if new_status == 'Done' else None
    c.execute("UPDATE client_tasks SET status=?, completed_at=?, updated_at=? WHERE id=?",
              (new_status, completed, now, tid))
    c.commit()
    r = dict(c.execute("SELECT * FROM client_tasks WHERE id=?", (tid,)).fetchone())
    c.close()
    return jsonify(r)

# ── Client meta (package application, onboarding date) ──
@app.route('/api/client-meta/<lid>', methods=['GET'])
def get_client_meta(lid):
    c = db()
    row = c.execute("SELECT * FROM client_meta WHERE lead_id=?", (lid,)).fetchone()
    c.close()
    return jsonify(dict(row)) if row else jsonify({})

@app.route('/api/client-meta/<lid>', methods=['POST'])
def save_client_meta(lid):
    d = request.get_json() or {}
    c = db()
    c.execute("""INSERT OR REPLACE INTO client_meta (lead_id, onboarded_date, contract_start,
      contract_months, monthly_fee, package_applied) VALUES (?,?,?,?,?,?)""",
      (lid, d.get('onboarded_date') or ts()[:10], d.get('contract_start') or ts()[:10],
       int(d.get('contract_months') or 6), int(d.get('monthly_fee') or 7950),
       d.get('package_applied','')))
    c.commit(); c.close()
    return jsonify({'ok': True})

@app.route('/api/apply-package/<lid>', methods=['POST'])
def apply_package(lid):
    """Create all package tasks for Month 1 of a client's contract"""
    d = request.get_json() or {}
    tier = d.get('tier', 'Professional')
    start_date_str = d.get('start_date') or datetime.date.today().isoformat()
    months = int(d.get('months') or 6)
    if tier not in PACKAGE_TEMPLATES:
        return jsonify({'error': f'Unknown tier: {tier}'}), 400

    template = PACKAGE_TEMPLATES[tier]
    try:
        start = datetime.datetime.strptime(start_date_str, '%Y-%m-%d').date()
    except:
        start = datetime.date.today()

    c = db()
    # Remove any existing auto-generated tasks for this lead
    c.execute("DELETE FROM client_tasks WHERE lead_id=? AND description LIKE ?", (lid, '%[auto]%'))

    now = ts()
    count = 0
    # Generate tasks for each month of the contract
    for m in range(1, months + 1):
        month_start = start + datetime.timedelta(days=(m - 1) * 30)
        for (title, desc, cat, prio, day_offset, recurring) in template['tasks']:
            # For weekly recurring in month 1: create one per week (4x)
            if recurring == 'weekly':
                for week in range(4):
                    due = month_start + datetime.timedelta(days=7 * week)
                    c.execute("""INSERT INTO client_tasks VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)""",
                      (nid('T'), lid, f"{title} · Month {m} · Wk {week+1}",
                       f"{desc}\n\n[auto] Generated from {tier} package template.",
                       cat, 'Not Started', prio, due.isoformat(), None,
                       now, now, m, 'weekly'))
                    count += 1
            else:
                due = month_start + datetime.timedelta(days=day_offset - 1)
                c.execute("""INSERT INTO client_tasks VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)""",
                  (nid('T'), lid, f"{title} · Month {m}",
                   f"{desc}\n\n[auto] Generated from {tier} package template.",
                   cat, 'Not Started', prio, due.isoformat(), None,
                   now, now, m, recurring))
                count += 1

    # Update client meta and lead fee
    c.execute("""INSERT OR REPLACE INTO client_meta (lead_id, onboarded_date, contract_start,
      contract_months, monthly_fee, package_applied) VALUES (?,?,?,?,?,?)""",
      (lid, ts()[:10], start_date_str, months, template['fee'], tier))
    # Update the lead's tier too
    c.execute("UPDATE leads SET tier_pitched=? WHERE id=?", (tier, lid))
    c.commit(); c.close()
    return jsonify({'ok': True, 'tasks_created': count, 'tier': tier, 'fee': template['fee']})

@app.route('/api/packages', methods=['GET'])
def list_packages():
    """Return the package templates so the frontend can render them"""
    return jsonify({k: {'fee': v['fee'], 'description': v['description'],
                        'task_count': len(v['tasks']),
                        'categories': sorted(set(t[2] for t in v['tasks']))}
                    for k, v in PACKAGE_TEMPLATES.items()})


PLAYBOOK = [
    # Week 1 — Foundation
    ('Mon','Brand assets lockdown','Finalise letterhead, proposal template, email signatures. Set up Brand Kit folder. Install Apollo.io, Gmail, Sheets tracker.'),
    ('Tue','Hospital mapping','List every target hospital in Gauteng (Lenmed, Netcare, Life, Mediclinic, Clinix). Build Target Hospitals tab.'),
    ('Wed','Mass scrape Day 1','Target: 100 leads from GBP + Snymed + Medpages. End-of-day dedupe.'),
    ('Thu','Mass scrape Day 2','100 leads. Focus: dermatologists, plastic surgeons, orthopaedic surgeons, dentists, orthodontists.'),
    ('Fri','Mass scrape Day 3 + enrich','Final 100 leads. Enrich ALL 300 with website, GBP score, Instagram, problem snapshot.'),
    ('Sat','Build audit machine','Test AI audit pipeline using Dr Kakudji as QA benchmark. Produce first 5 real audits.'),
    ('Sun','Light batch + rest','Produce 10 more audits. Catch up on sleep. Calm before Week 2.'),
    # Week 2 — Audit & Outreach
    ('Mon','Audit sprint — 25 audits','2hrs morning: 12. 2hrs afternoon: 13. Each = AI pipeline run + 10-min polish.'),
    ('Tue','Audit sprint — 25 audits','Same rhythm. EOD: 60 total audits ready.'),
    ('Wed','First 30 emails + 30 audits','Send first 30 emails (Sequence A). Best leads first. Produce 30 new audits.'),
    ('Thu','30 more emails + 30 audits','60 emails out, 120 audits ready.'),
    ('Fri','30 more emails + 25 audits','90 emails out. Flag every reply as HOT.'),
    ('Sat','WhatsApp + final audits','Send WhatsApp to all with numbers. Finish to 150 audits.'),
    ('Sun','Reply processing + meeting prep','Respond personally to every reply. Book meetings for Week 3.'),
    # Week 3 — Calls & Close
    ('Mon','Follow-up wave 1 + 150 emails','Sequence B to non-responders. Blast final 150 cold emails.'),
    ('Tue','Cold call day — 30 calls','10am–12pm and 2pm–4pm. Target: 5 meetings booked.'),
    ('Wed','Discovery meetings (block 4)','4 consultations. 25 min max. Send proposal within 2 hours.'),
    ('Thu','Follow-up wave 2 + 30 calls','Sequence C (break-up email). 30 more dials on different specialty.'),
    ('Fri','Discovery meetings (block 4)','4 more consultations. Close hot ones — ask for commitment.'),
    ('Sat','Morning meetings + proposal polish','3 weekend discovery calls. Polish outstanding proposals.'),
    ('Sun','Rest + weekly review','Pipeline review: who signs next week. Plan Week 4.'),
    # Week 4 — Sign & Onboard
    ('Mon','Close week begins','Call every prospect with open proposal. Decision Assumption Close. Target: 8 signed.'),
    ('Tue','Onboarding blitz — batch 1','Onboard first 10 signed clients. 4 more closes.'),
    ('Wed','Closes + onboard batch 2','Hit 20 total signed. Onboard next 8. Setup Claude agents.'),
    ('Thu','Edge-case closes + final push','Call fence-sitters. Sweeten — only with contract signed THIS week. Target 26+.'),
    ('Fri','Final closes + Month 2 planning','Push to 30. Run delivery week 1 for early clients.'),
    ('Sat','Catch-up & buffer','Outstanding onboarding, asset collection, first content batch.'),
    ('Sun','Victory review + Month 2 roadmap','Review numbers. Celebrate. Plan Month 2.'),
]

def _ics_escape(s):
    return (s or '').replace('\\', '\\\\').replace(';', '\\;').replace(',', '\\,').replace('\n', '\\n')

@app.route('/api/calendar.ics')
def calendar_ics():
    """Generate iCalendar (.ics) for the 28-day playbook, anchored to start_date setting.
    Google Calendar can subscribe to this URL and pull all 28 day-tasks as all-day events."""
    c = db()
    row = c.execute("SELECT value FROM settings WHERE key='start_date'").fetchone()
    c.close()
    if row and row[0]:
        try:
            start = datetime.datetime.strptime(row[0], '%Y-%m-%d').date()
        except:
            start = datetime.date.today()
    else:
        start = datetime.date.today()

    lines = [
        'BEGIN:VCALENDAR',
        'VERSION:2.0',
        'PRODID:-//Fourzero Digital//Command Centre//EN',
        'CALSCALE:GREGORIAN',
        'METHOD:PUBLISH',
        'X-WR-CALNAME:Fourzero 28-Day Playbook',
        'X-WR-TIMEZONE:Africa/Johannesburg',
        'X-WR-CALDESC:Fourzero Digital 4-Week Agency Scale Playbook',
    ]
    stamp = datetime.datetime.utcnow().strftime('%Y%m%dT%H%M%SZ')
    for i, (dow, focus, detail) in enumerate(PLAYBOOK):
        day = start + datetime.timedelta(days=i)
        week_num = (i // 7) + 1
        next_day = day + datetime.timedelta(days=1)
        uid = f"fz-playbook-d{i+1}@fourzerodigital"
        summary = f"Week {week_num} · {focus}"
        desc = f"Day {i+1} of 28 — {detail}\\n\\nFrom your Fourzero 4-Week Scale Playbook."
        lines += [
            'BEGIN:VEVENT',
            f'UID:{uid}',
            f'DTSTAMP:{stamp}',
            f'DTSTART;VALUE=DATE:{day.strftime("%Y%m%d")}',
            f'DTEND;VALUE=DATE:{next_day.strftime("%Y%m%d")}',
            f'SUMMARY:{_ics_escape(summary)}',
            f'DESCRIPTION:{_ics_escape(desc)}',
            f'CATEGORIES:Fourzero,Playbook,Week {week_num}',
            'END:VEVENT',
        ]
    lines.append('END:VCALENDAR')
    body = '\r\n'.join(lines) + '\r\n'
    return Response(body, mimetype='text/calendar', headers={
        'Content-Disposition': 'attachment; filename="fourzero_playbook.ics"'
    })

# ── Stats (THE KEY FIX: derives all dashboard numbers from the leads table in real time) ──
@app.route('/api/stats')
def stats():
    c = db()
    total = c.execute("SELECT COUNT(*) FROM leads").fetchone()[0]
    audits = c.execute("SELECT COUNT(*) FROM leads WHERE audit_status IN ('Produced','Sent')").fetchone()[0]
    audits_sent = c.execute("SELECT COUNT(*) FROM leads WHERE audit_status='Sent'").fetchone()[0]
    emails = c.execute("SELECT COUNT(*) FROM activities WHERE type='email'").fetchone()[0]
    meetings = c.execute("SELECT COUNT(*) FROM leads WHERE outreach_stage IN ('Meeting Booked','Proposal Sent','Closed-Won')").fetchone()[0]
    closed = c.execute("SELECT COUNT(*) FROM leads WHERE outreach_stage='Closed-Won'").fetchone()[0]
    lost = c.execute("SELECT COUNT(*) FROM leads WHERE outreach_stage='Closed-Lost'").fetchone()[0]
    by_stage = rows(c, "SELECT outreach_stage, COUNT(*) as c FROM leads GROUP BY outreach_stage")
    by_spec = rows(c, "SELECT specialty, COUNT(*) as c FROM leads GROUP BY specialty ORDER BY c DESC")
    tier_c = rows(c, "SELECT tier_pitched, COUNT(*) as c FROM leads WHERE outreach_stage='Closed-Won' GROUP BY tier_pitched")
    stale = c.execute("""SELECT COUNT(*) FROM leads WHERE outreach_stage NOT IN ('Closed-Won','Closed-Lost')
      AND (last_touched IS NULL OR datetime(last_touched) < datetime('now','-7 days'))""").fetchone()[0]
    c.close()
    tv = {'Essential':4950,'Professional':7950,'Authority':12950,'TBD':7950}
    mrr = sum(t['c'] * tv.get(t['tier_pitched'],7950) for t in tier_c)
    close_rate = round((closed / (closed + lost) * 100) if (closed+lost) > 0 else 0, 1)
    return jsonify({
      'total': total, 'audits': audits, 'audits_sent': audits_sent,
      'emails': emails, 'meetings': meetings, 'closed': closed, 'lost': lost,
      'mrr': mrr, 'close_rate': close_rate, 'stale': stale,
      'by_stage': by_stage, 'by_spec': by_spec, 'tier_counts': tier_c
    })

# ── Export / Import JSON ──
@app.route('/api/export')
def export():
    c = db()
    payload = {
      'leads': rows(c, "SELECT * FROM leads"),
      'activities': rows(c, "SELECT * FROM activities"),
      'kpis': {r['key']:r['value'] for r in c.execute("SELECT * FROM kpis").fetchall()},
      'checklist': {r['key']:bool(r['done']) for r in c.execute("SELECT * FROM checklist").fetchall()}
    }
    c.close()
    buf = io.BytesIO(json.dumps(payload, indent=2).encode()); buf.seek(0)
    fn = f"fourzero_backup_{datetime.datetime.now().strftime('%Y%m%d_%H%M')}.json"
    return send_file(buf, as_attachment=True, download_name=fn, mimetype='application/json')

@app.route('/api/import', methods=['POST'])
def import_json():
    d = request.get_json() or {}; c = db()
    for l in d.get('leads', []):
        c.execute("INSERT OR REPLACE INTO leads VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
          (l.get('id') or nid(), l.get('name',''), l.get('specialty',''), l.get('hospital',''),
           l.get('suburb',''), l.get('phone',''), l.get('email',''), l.get('website',''),
           l.get('gbp_url',''), l.get('instagram',''), int(l.get('review_count') or 0),
           l.get('outreach_stage','Cold'), l.get('audit_status','Pending'),
           l.get('tier_pitched','TBD'), int(l.get('priority_score') or 3),
           l.get('notes',''), l.get('last_touched'), l.get('created_at') or ts()))
    for a in d.get('activities', []):
        c.execute("INSERT OR REPLACE INTO activities VALUES (?,?,?,?,?)",
          (a.get('id') or nid('A'), a.get('lead_id'), a.get('type','note'), a.get('notes',''), a.get('ts') or ts()))
    for k,v in d.get('kpis', {}).items():
        c.execute("INSERT OR REPLACE INTO kpis VALUES (?,?)", (k, v))
    for k,v in d.get('checklist', {}).items():
        c.execute("INSERT OR REPLACE INTO checklist VALUES (?,?)", (k, 1 if v else 0))
    c.commit(); c.close()
    return jsonify({'ok': True, 'leads': len(d.get('leads', []))})

# ── Target Hospitals reference data ──
_HOSPITALS_CACHE = None
def _load_hospitals():
    global _HOSPITALS_CACHE
    if _HOSPITALS_CACHE is not None: return _HOSPITALS_CACHE
    path = os.path.join(BASE, 'hospitals.json')
    if not os.path.exists(path):
        _HOSPITALS_CACHE = []
        return _HOSPITALS_CACHE
    with open(path) as f:
        _HOSPITALS_CACHE = json.load(f)
    return _HOSPITALS_CACHE

@app.route('/api/hospitals', methods=['GET'])
def list_hospitals():
    return jsonify(_load_hospitals())

# ── AUDIT: Build a pre-filled Claude.ai prompt from lead data ──
@app.route('/api/audit/prompt/<lid>', methods=['GET'])
def audit_prompt(lid):
    c = db()
    row = c.execute("SELECT * FROM leads WHERE id=?", (lid,)).fetchone()
    c.close()
    if not row: return jsonify({'error':'lead not found'}), 404
    l = dict(row)

    prompt = f"""You are producing a PROPOSAL-GRADE digital presence audit for a South African medical specialist, for Fourzero Digital to send to them cold. This is not a plain report — the output will be turned into a 7-page branded proposal with custom graphics. You must return complete, detailed JSON.

PRACTICE:
- Doctor: {l.get('name') or '[NAME]'}
- Specialty: {l.get('specialty') or '[SPECIALTY]'}
- Hospital/Practice: {l.get('hospital') or '[HOSPITAL]'}
- Suburb: {l.get('suburb') or '[SUBURB]'}

DIGITAL FOOTPRINT TO RESEARCH:
- Website: {l.get('website') or '[NONE KNOWN — search and note honestly]'}
- Google Business Profile: {l.get('gbp_url') or '[Search Google Maps for the practice]'}
- Instagram: {l.get('instagram') or '[Search for relevant handle]'}
- Known review count: {l.get('review_count') or 'unknown — check GBP'}

COMPETITIVE CONTEXT:
Research the 4 strongest other {l.get('specialty') or 'specialists'} in the {l.get('suburb') or 'area'} / Johannesburg catchment (different suburbs are fine — pick competitors by actual threat, not just proximity). Benchmark this practice honestly against them.

OUTPUT — RETURN VALID JSON ONLY, no preamble, no code fences:

{{
  "practice_name": "{l.get('name') or ''}",
  "overall_score": 4,
  "overall_verdict": "One-paragraph plain-SA-English verdict (2-3 sentences) suitable for a cover page.",
  "audit_snapshot": "One longer paragraph (3-4 sentences) summarising the state of the practice's digital presence, what's working, what's urgent. Goes in a highlighted callout box on page 1.",

  "dimensions": [
    {{"name": "Google Business Profile", "score": 0, "top_finding": "...", "evidence": "...", "competitor_comparison": "...", "business_impact": "...", "fix_priority": "high"}},
    {{"name": "Website SEO", "score": 0, "top_finding": "...", "evidence": "...", "competitor_comparison": "...", "business_impact": "...", "fix_priority": "high"}},
    {{"name": "Local SEO", "score": 0, "top_finding": "...", "evidence": "...", "competitor_comparison": "...", "business_impact": "...", "fix_priority": "medium"}},
    {{"name": "Content Depth", "score": 0, "top_finding": "...", "evidence": "...", "competitor_comparison": "...", "business_impact": "...", "fix_priority": "high"}},
    {{"name": "Social Media", "score": 0, "top_finding": "...", "evidence": "...", "competitor_comparison": "...", "business_impact": "...", "fix_priority": "medium"}},
    {{"name": "Online Reputation", "score": 0, "top_finding": "...", "evidence": "...", "competitor_comparison": "...", "business_impact": "...", "fix_priority": "high"}},
    {{"name": "Conversion Infrastructure", "score": 0, "top_finding": "...", "evidence": "...", "competitor_comparison": "...", "business_impact": "...", "fix_priority": "medium"}},
    {{"name": "Competitive Gap", "score": 0, "top_finding": "...", "evidence": "...", "competitor_comparison": "...", "business_impact": "...", "fix_priority": "high"}}
  ],

  "working_points": [
    "List of 3-5 concrete things the practice IS doing well (for the WHAT'S WORKING green box)"
  ],
  "missing_points": [
    "List of 4-6 concrete things the practice is MISSING (for the WHAT'S MISSING red box)"
  ],

  "practice_metrics": {{
    "review_count": 57,
    "rating_stars": "4.0",
    "has_website": false,
    "has_social": false,
    "gbp_active": true
  }},

  "competitors": [
    {{"name": "COMPETITOR A", "location": "Sandton", "score": 82, "review_count": 142, "rating": "4.5★", "has_website": "YES", "has_social": "YES"}},
    {{"name": "COMPETITOR B", "location": "Rosebank", "score": 71, "review_count": 89, "rating": "4.2★", "has_website": "YES", "has_social": "YES"}},
    {{"name": "COMPETITOR C", "location": "Melrose", "score": 60, "review_count": 73, "rating": "3.8★", "has_website": "YES", "has_social": "NO"}},
    {{"name": "COMPETITOR D", "location": "Fourways", "score": 55, "review_count": 61, "rating": "4.1★", "has_website": "YES", "has_social": "NO"}}
  ],

  "gap_analysis": "The Gap You Must Close — one paragraph (3-4 sentences) on what the top competitor is doing that this practice is losing patients to. Name the competitor.",
  "competitive_advantage": "Your Competitive Advantage — one paragraph (3-4 sentences) on what this practice ALREADY has that beats the market. Turn an existing asset into a strength.",

  "recommended_package": "Professional",

  "growth_projection": [
    {{"label": "Website Visitors/month", "now": 0, "after": 1200}},
    {{"label": "Google Ranking Position", "now": 0, "after": 3}},
    {{"label": "Social Followers", "now": 0, "after": 800}},
    {{"label": "Monthly Enquiries", "now": 0, "after": 25}},
    {{"label": "Review Count", "now": 57, "after": 130}},
    {{"label": "Digital Score", "now": 40, "after": 90}}
  ],

  "roi_table": [
    {{"metric": "Monthly Website Visitors", "without": "0", "with_6mo": "800 – 1,200 organic"}},
    {{"metric": "Google Ranking ({l.get('specialty') or 'specialist'} {l.get('suburb') or 'area'})", "without": "Not found online", "with_6mo": "Page 1, Top 3"}},
    {{"metric": "Social Media Followers", "without": "0", "with_6mo": "500 – 1,000+"}},
    {{"metric": "Monthly Patient Enquiries", "without": "Word of mouth only", "with_6mo": "+15 – 30 online leads"}},
    {{"metric": "Google Review Count", "without": "57 (static)", "with_6mo": "100 – 130+"}},
    {{"metric": "Brand Authority Score", "without": "40 / 100", "with_6mo": "72 – 80 / 100"}}
  ],

  "total_estimated_opportunity": "R15-30K per month in additional patient enquiries"
}}

RULES:
- HPCSA compliance: NO medical outcome claims, NO guaranteed ranking claims.
- SA English. No buzzwords. Plain, direct, evidence-based.
- For competitors: use real names you find, or anonymise as "Competitor A / B / C / D" — NEVER invent fake names.
- All numbers must be defensible estimates based on Johannesburg market norms for this specialty.
- If something is not verifiable, lower the score and say so.
- practice_metrics values must match reality — if no website found, has_website = false.
"""
    return jsonify({'prompt': prompt, 'lead': l})


# ── AUDIT: Generate a PROPOSAL-GRADE .docx with branded imagery ──
@app.route('/api/audit/docx/<lid>', methods=['POST'])
def audit_docx(lid):
    try:
        from docx import Document
        from docx.shared import Pt, Inches, RGBColor, Cm, Emu
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        from docx.enum.table import WD_ALIGN_VERTICAL
        from docx.oxml.ns import qn
        from docx.oxml import OxmlElement
        import audit_images as aimg
    except ImportError as e:
        return jsonify({'error': f'Missing package: {e}. Run: pip install python-docx pillow'}), 500

    d = request.get_json() or {}
    audit = d.get('audit') or {}

    c = db()
    row = c.execute("SELECT * FROM leads WHERE id=?", (lid,)).fetchone()
    c.close()
    if not row: return jsonify({'error':'lead not found'}), 404
    l = dict(row)

    # ── Helpers for cell shading + rich cells ──
    def shade_cell(cell, hex_color):
        tc_pr = cell._tc.get_or_add_tcPr()
        shd = OxmlElement('w:shd')
        shd.set(qn('w:val'), 'clear')
        shd.set(qn('w:color'), 'auto')
        shd.set(qn('w:fill'), hex_color)
        tc_pr.append(shd)

    def set_cell_margins(cell, top=80, left=120, bottom=80, right=120):
        tc_pr = cell._tc.get_or_add_tcPr()
        tc_mar = OxmlElement('w:tcMar')
        for edge, val in (('top',top),('left',left),('bottom',bottom),('right',right)):
            n = OxmlElement(f'w:{edge}')
            n.set(qn('w:w'), str(val))
            n.set(qn('w:type'), 'dxa')
            tc_mar.append(n)
        tc_pr.append(tc_mar)

    def rgb(r,g,b): return RGBColor(r,g,b)
    RED = rgb(0xE8, 0x19, 0x2C)
    DARK = rgb(0x1A, 0x1D, 0x21)
    MUTED = rgb(0x7A, 0x82, 0x8C)
    GREEN = rgb(0x10, 0xB9, 0x81)

    # ── Document setup ──
    doc = Document()
    # Narrower margins for a more magazine-style layout
    for s in doc.sections:
        s.top_margin = Cm(1.2)
        s.bottom_margin = Cm(1.2)
        s.left_margin = Cm(1.5)
        s.right_margin = Cm(1.5)

    style = doc.styles['Normal']
    style.font.name = 'Calibri'
    style.font.size = Pt(10.5)
    # Tight paragraph spacing
    style.paragraph_format.space_before = Pt(0)
    style.paragraph_format.space_after = Pt(4)
    style.paragraph_format.line_spacing = 1.15

    content_width_inches = 7.0  # fits within the tighter margins on US Letter

    # ── Header table (FOURZERO logo area | red contact bar) ──
    def add_header_band():
        hdr = doc.add_table(rows=1, cols=2)
        hdr.autofit = False
        hdr.columns[0].width = Inches(3.0)
        hdr.columns[1].width = Inches(3.5)
        left = hdr.rows[0].cells[0]; right = hdr.rows[0].cells[1]
        left.width = Inches(3.0); right.width = Inches(3.5)
        shade_cell(left, '1A1D21')
        shade_cell(right, 'E8192C')
        set_cell_margins(left, top=200, bottom=200, left=240, right=120)
        set_cell_margins(right, top=200, bottom=200, left=120, right=240)
        # Left = FOURZERO DIGITAL
        lp = left.paragraphs[0]
        lr = lp.add_run('FOURZERO DIGITAL')
        lr.bold = True; lr.font.size = Pt(16); lr.font.color.rgb = rgb(255,255,255)
        # Right = contact info, right-aligned
        rp = right.paragraphs[0]
        rp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        r1 = rp.add_run('fourzerodigital.co.za\n')
        r1.bold = True; r1.font.size = Pt(11); r1.font.color.rgb = rgb(255,255,255)
        r2 = rp.add_run('info@fourzerodigital.co.za  |  +27 (0) 65 120 9129')
        r2.font.size = Pt(9); r2.font.color.rgb = rgb(255,255,255)

    def add_thin_red_bar():
        # A thin horizontal red bar, done via a single-cell table
        t = doc.add_table(rows=1, cols=1)
        t.autofit = False
        t.columns[0].width = Inches(content_width_inches)
        c0 = t.rows[0].cells[0]; c0.width = Inches(content_width_inches)
        shade_cell(c0, 'E8192C')
        set_cell_margins(c0, top=10, bottom=10, left=0, right=0)
        c0.paragraphs[0].add_run(' ').font.size = Pt(2)

    def add_section_heading(number, title):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(8)
        p.paragraph_format.space_after = Pt(6)
        nr = p.add_run(f'{number}  ')
        nr.bold = True; nr.font.size = Pt(22); nr.font.color.rgb = RED
        tr = p.add_run(f'SECTION {["","ONE","TWO","THREE","FOUR","FIVE","SIX"][int(number)]} — {title}')
        tr.bold = True; tr.font.size = Pt(15); tr.font.color.rgb = DARK
        # Thin line under
        line = doc.add_paragraph()
        line.paragraph_format.space_before = Pt(0)
        line.paragraph_format.space_after = Pt(10)
        pPr = line._p.get_or_add_pPr()
        pBdr = OxmlElement('w:pBdr')
        bot = OxmlElement('w:bottom')
        bot.set(qn('w:val'), 'single')
        bot.set(qn('w:sz'), '8')
        bot.set(qn('w:space'), '1')
        bot.set(qn('w:color'), 'E8192C')
        pBdr.append(bot)
        pPr.append(pBdr)

    def add_page_footer_manual(page_num, total_pages=7):
        """NO-OP — real footer is attached to the section below."""
        pass

    def install_section_footer(total_pages=7):
        """Attach a proper Word footer (auto-pinned to bottom of every page)."""
        section = doc.sections[0]
        footer = section.footer
        # Clear any default paragraph
        for p in footer.paragraphs:
            p.clear()
        # Top border line
        fp = footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pPr = fp._p.get_or_add_pPr()
        pBdr = OxmlElement('w:pBdr')
        top = OxmlElement('w:top')
        top.set(qn('w:val'), 'single')
        top.set(qn('w:sz'), '4')
        top.set(qn('w:space'), '4')
        top.set(qn('w:color'), 'D1D5DB')
        pBdr.append(top)
        pPr.append(pBdr)
        # Footer text with auto PAGE field
        r1 = fp.add_run(f"Fourzero Digital  ·  Confidential Proposal  ·  {l.get('name') or ''}, {l.get('specialty') or ''}  ·  Page ")
        r1.font.size = Pt(9); r1.font.color.rgb = MUTED
        # Add live PAGE field
        fldChar1 = OxmlElement('w:fldChar'); fldChar1.set(qn('w:fldCharType'), 'begin')
        instr = OxmlElement('w:instrText'); instr.set(qn('xml:space'), 'preserve'); instr.text = 'PAGE'
        fldChar2 = OxmlElement('w:fldChar'); fldChar2.set(qn('w:fldCharType'), 'end')
        page_run = fp.add_run()
        page_run.font.size = Pt(9); page_run.font.color.rgb = DARK; page_run.bold = True
        page_run._r.append(fldChar1); page_run._r.append(instr); page_run._r.append(fldChar2)
        # " of N"
        r3 = fp.add_run(f'  of  {total_pages}')
        r3.font.size = Pt(9); r3.font.color.rgb = MUTED

    def page_break_before_next_heading(paragraph):
        paragraph.paragraph_format.page_break_before = True

    # ══════════════════════════════════════════════
    # PAGE 1 — COVER
    # ══════════════════════════════════════════════
    install_section_footer(total_pages=7)
    add_header_band()
    doc.add_paragraph()
    doc.add_paragraph()
    # Big "DIGITAL PRESENCE" title
    title = doc.add_paragraph()
    title.paragraph_format.space_before = Pt(20)
    t1 = title.add_run('DIGITAL PRESENCE')
    t1.bold = True; t1.font.size = Pt(44); t1.font.color.rgb = DARK
    title2 = doc.add_paragraph()
    t2 = title2.add_run('PROPOSAL')
    t2.bold = True; t2.font.size = Pt(44); t2.font.color.rgb = RED
    # Thin divider
    div = doc.add_paragraph()
    pPr = div._p.get_or_add_pPr()
    pBdr = OxmlElement('w:pBdr')
    bot = OxmlElement('w:bottom')
    bot.set(qn('w:val'), 'single'); bot.set(qn('w:sz'), '8'); bot.set(qn('w:space'), '1'); bot.set(qn('w:color'), '1A1D21')
    pBdr.append(bot); pPr.append(pBdr)
    # Prepared for
    pf = doc.add_paragraph()
    pfr = pf.add_run('PREPARED EXCLUSIVELY FOR')
    pfr.bold = True; pfr.font.size = Pt(9); pfr.font.color.rgb = MUTED
    pn = doc.add_paragraph()
    pnr = pn.add_run(f"{l.get('name') or ''}  ·  {l.get('specialty') or ''}  ·  {l.get('hospital') or ''}")
    pnr.bold = True; pnr.font.size = Pt(16); pnr.font.color.rgb = DARK
    meta = doc.add_paragraph()
    mr = meta.add_run(f"{datetime.datetime.now().strftime('%d %B %Y')}  ·  Prepared by Fourzero Digital  ·  Digital Growth Proposal")
    mr.italic = True; mr.font.size = Pt(10); mr.font.color.rgb = MUTED
    doc.add_paragraph()

    # Audit Snapshot callout box (native Word 2-cell table: left red bar + right content)
    snap = doc.add_table(rows=1, cols=2)
    snap.autofit = False
    snap.columns[0].width = Inches(0.15); snap.columns[1].width = Inches(content_width_inches - 0.15)
    snap_l = snap.rows[0].cells[0]; snap_r = snap.rows[0].cells[1]
    snap_l.width = Inches(0.15); snap_r.width = Inches(content_width_inches - 0.15)
    shade_cell(snap_l, 'E8192C')
    shade_cell(snap_r, 'FEF3C7')  # yellow-soft
    set_cell_margins(snap_l, top=120, bottom=120, left=20, right=20)
    set_cell_margins(snap_r, top=180, bottom=180, left=240, right=240)
    snap_l.paragraphs[0].add_run(' ').font.size = Pt(2)
    ttl_p = snap_r.paragraphs[0]
    ttl_r = ttl_p.add_run('AUDIT SNAPSHOT\n')
    ttl_r.bold = True; ttl_r.font.size = Pt(11); ttl_r.font.color.rgb = DARK
    snap_body = audit.get('audit_snapshot') or audit.get('overall_verdict') or 'Summary pending.'
    body_r = ttl_p.add_run(snap_body)
    body_r.font.size = Pt(10.5); body_r.font.color.rgb = rgb(0x4A, 0x50, 0x58)

    # Footer pinned to bottom — let natural flow take us there; don't add spacers
    add_page_footer_manual(1)

    # ══════════════════════════════════════════════
    # PAGE 2 — YOUR CURRENT DIGITAL FOOTPRINT
    # ══════════════════════════════════════════════
    p2_break = doc.add_paragraph()
    p2_break.paragraph_format.page_break_before = True
    p2_break.add_run(' ').font.size = Pt(1)
    add_header_band()
    doc.add_paragraph()
    add_section_heading('01', 'YOUR CURRENT DIGITAL FOOTPRINT')

    intro = doc.add_paragraph()
    intro_r = intro.add_run(
        'We audited your practice across every major online channel. Below is a full breakdown of where you stand right now — and why urgent action is required.'
    )
    intro_r.font.size = Pt(11); intro_r.font.color.rgb = rgb(0x4A, 0x50, 0x58)
    doc.add_paragraph()

    # Hero banner image
    try:
        dims = audit.get('dimensions', [])
        lead_data = {
            'name': l.get('name',''), 'specialty': l.get('specialty',''),
            'hospital': l.get('hospital',''), 'suburb': l.get('suburb',''),
            'prep_date': datetime.datetime.now().strftime('%B %Y'),
        }
        hero_png = aimg.render_hero_banner(lead_data, dims, audit.get('overall_score', 4))
        doc.add_picture(hero_png, width=Inches(content_width_inches))
    except Exception as e:
        doc.add_paragraph(f'[hero banner render failed: {e}]')
    doc.add_paragraph()

    # WHAT'S WORKING / WHAT'S MISSING two-column box
    working = audit.get('working_points') or []
    missing = audit.get('missing_points') or []
    ww = doc.add_table(rows=1, cols=2)
    ww.autofit = False
    ww.columns[0].width = Inches(content_width_inches/2 - 0.1)
    ww.columns[1].width = Inches(content_width_inches/2 - 0.1)
    left, right = ww.rows[0].cells
    left.width = Inches(content_width_inches/2 - 0.1)
    right.width = Inches(content_width_inches/2 - 0.1)
    shade_cell(left, 'E8F7EF')
    shade_cell(right, 'FEF0F2')
    set_cell_margins(left, top=220, bottom=220, left=260, right=200)
    set_cell_margins(right, top=220, bottom=220, left=260, right=200)
    # Working title
    wt = left.paragraphs[0]
    wt_r = wt.add_run("WHAT'S WORKING")
    wt_r.bold = True; wt_r.font.size = Pt(11); wt_r.font.color.rgb = GREEN
    for pt in working:
        p = left.add_paragraph()
        pr = p.add_run(f'–  {pt}')
        pr.font.size = Pt(10.5); pr.font.color.rgb = rgb(0x2E, 0x2E, 0x2E)
    # Missing title
    mt = right.paragraphs[0]
    mt_r = mt.add_run("WHAT'S MISSING")
    mt_r.bold = True; mt_r.font.size = Pt(11); mt_r.font.color.rgb = RED
    for pt in missing:
        p = right.add_paragraph()
        pr = p.add_run(f'•  {pt}')
        pr.font.size = Pt(10.5); pr.font.color.rgb = rgb(0x2E, 0x2E, 0x2E)
    doc.add_paragraph()

    # Stats strip image
    try:
        # Compute stats dynamically where possible
        metrics = audit.get('practice_metrics') or {}
        review_count = metrics.get('review_count', l.get('review_count') or 0)
        rating = metrics.get('rating_stars', '4.0')
        stats = [
            {'value':'97%','label':'of patients search\nonline before booking'},
            {'value':'3.5x','label':'more enquiries with\na professional website'},
            {'value':'68%','label':'of clicks go to the\nTop 3 Google results'},
            {'value': f'{rating}★', 'label': f'Current review rating\n— {review_count} reviews'},
            {'value':'R7,950','label':'per month to dominate\nyour local market'},
        ]
        stats_png = aimg.render_metric_stats_strip(stats)
        doc.add_picture(stats_png, width=Inches(content_width_inches))
    except Exception as e:
        doc.add_paragraph(f'[stats strip render failed: {e}]')

    add_page_footer_manual(2)

    # ══════════════════════════════════════════════
    # PAGE 3 — COMPETITIVE LANDSCAPE
    # ══════════════════════════════════════════════
    p3 = doc.add_paragraph()
    p3.paragraph_format.page_break_before = True
    p3.add_run(' ').font.size = Pt(1)
    add_header_band()
    doc.add_paragraph()
    add_section_heading('02', 'YOUR COMPETITIVE LANDSCAPE')

    comp_intro = doc.add_paragraph()
    ci_r = comp_intro.add_run(
        f"We analysed {len(audit.get('competitors', []))} other {l.get('specialty','specialists').lower()} in your catchment area. "
        "The findings are stark: every one of your competitors is actively investing in online presence. Here is how the market looks right now."
    )
    ci_r.font.size = Pt(11); ci_r.font.color.rgb = rgb(0x4A, 0x50, 0x58)
    doc.add_paragraph()

    # Competitive landscape image
    try:
        metrics = audit.get('practice_metrics') or {}
        client_block = {
            'name': l.get('name',''),
            'location': l.get('suburb','') or '—',
            'score': int(audit.get('overall_score', 4) * 10),
            'metrics': {
                'Reviews': metrics.get('review_count', l.get('review_count') or 0),
                'Rating': f"{metrics.get('rating_stars','4.0')}★",
                'Website': 'YES' if metrics.get('has_website') else 'NO',
                'Social': 'YES' if metrics.get('has_social') else 'NO',
            }
        }
        competitors = []
        for comp in audit.get('competitors', [])[:4]:
            competitors.append({
                'name': comp.get('name', ''),
                'location': comp.get('location', ''),
                'score': comp.get('score', 0),
                'metrics': {
                    'Reviews': comp.get('review_count', 0),
                    'Rating': comp.get('rating', '—'),
                    'Website': comp.get('has_website', '—'),
                    'Social': comp.get('has_social', '—'),
                }
            })
        # Pad to 4 competitors if needed
        while len(competitors) < 4:
            competitors.append({'name':f'COMPETITOR {chr(65+len(competitors))}','location':'—','score':0,'metrics':{}})
        cl_png = aimg.render_competitive_landscape(client_block, competitors)
        doc.add_picture(cl_png, width=Inches(content_width_inches))
    except Exception as e:
        doc.add_paragraph(f'[competitive landscape render failed: {e}]')
    doc.add_paragraph()

    # Gap + Advantage boxes
    gap = audit.get('gap_analysis', '')
    adv = audit.get('competitive_advantage', '')
    ga = doc.add_table(rows=1, cols=2)
    ga.autofit = False
    ga.columns[0].width = Inches(content_width_inches/2 - 0.1)
    ga.columns[1].width = Inches(content_width_inches/2 - 0.1)
    gl, gr = ga.rows[0].cells
    gl.width = Inches(content_width_inches/2 - 0.1); gr.width = Inches(content_width_inches/2 - 0.1)
    shade_cell(gl, 'FEF0F2'); shade_cell(gr, 'E8F7EF')
    set_cell_margins(gl, top=220, bottom=220, left=260, right=240)
    set_cell_margins(gr, top=220, bottom=220, left=260, right=240)
    gl_t = gl.paragraphs[0]
    glt_r = gl_t.add_run('The Gap You Must Close\n')
    glt_r.bold = True; glt_r.font.size = Pt(11); glt_r.font.color.rgb = RED
    glt_b = gl_t.add_run(gap); glt_b.font.size = Pt(10.5)
    gr_t = gr.paragraphs[0]
    grt_r = gr_t.add_run('Your Competitive Advantage\n')
    grt_r.bold = True; grt_r.font.size = Pt(11); grt_r.font.color.rgb = GREEN
    grt_b = gr_t.add_run(adv); grt_b.font.size = Pt(10.5)

    add_page_footer_manual(3)

    # ══════════════════════════════════════════════
    # PAGE 4 — OUR RECOMMENDATION (Professional Package)
    # ══════════════════════════════════════════════
    p4 = doc.add_paragraph()
    p4.paragraph_format.page_break_before = True
    p4.add_run(' ').font.size = Pt(1)
    add_header_band()
    doc.add_paragraph()
    add_section_heading('03', 'OUR RECOMMENDATION')

    # Big red package banner
    banner = doc.add_table(rows=1, cols=1)
    banner.autofit = False
    banner.columns[0].width = Inches(content_width_inches)
    bc = banner.rows[0].cells[0]; bc.width = Inches(content_width_inches)
    shade_cell(bc, 'E8192C')
    set_cell_margins(bc, top=400, bottom=400, left=200, right=200)
    bp = bc.paragraphs[0]; bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    b1 = bp.add_run(f"{(audit.get('recommended_package','Professional')).upper()} PACKAGE\n")
    b1.bold = True; b1.font.size = Pt(26); b1.font.color.rgb = rgb(255,255,255)
    b2 = bp.add_run('R7,950 per month  ·  excl. VAT\n')
    b2.bold = True; b2.font.size = Pt(14); b2.font.color.rgb = rgb(255,255,255)
    b3 = bp.add_run('The ideal balance of reach, quality, and ROI — built for established specialists serious about growth.')
    b3.italic = True; b3.font.size = Pt(10.5); b3.font.color.rgb = rgb(255,255,255)
    doc.add_paragraph()

    # Deliverable × Value table
    dv_h = doc.add_paragraph()
    dv_h_r = dv_h.add_run('DELIVERABLES — WHAT YOU GET EVERY MONTH')
    dv_h_r.bold = True; dv_h_r.font.size = Pt(11); dv_h_r.font.color.rgb = DARK
    dv = doc.add_table(rows=1, cols=2)
    dv.style = 'Light Grid Accent 1'
    dv.autofit = False
    dv.columns[0].width = Inches(2.3); dv.columns[1].width = Inches(content_width_inches - 2.3)
    hdr = dv.rows[0].cells
    hdr[0].width = Inches(2.3); hdr[1].width = Inches(content_width_inches - 2.3)
    hdr[0].text = ''; hdr[1].text = ''
    h0p = hdr[0].paragraphs[0]; h0r = h0p.add_run('DELIVERABLE'); h0r.bold = True; h0r.font.size = Pt(10)
    h1p = hdr[1].paragraphs[0]; h1r = h1p.add_run('WHAT IT MEANS FOR YOUR PRACTICE'); h1r.bold = True; h1r.font.size = Pt(10)
    shade_cell(hdr[0], '1A1D21'); shade_cell(hdr[1], '1A1D21')
    for cell in hdr:
        for p in cell.paragraphs:
            for run in p.runs: run.font.color.rgb = rgb(255,255,255)
    deliverables = [
        ('Full 5-Page Professional Website', 'Custom-designed: Home · About · Services · Conditions · Contact with appointment booking integration. Mobile-first, Google Analytics, speed-optimised.'),
        ('SEO — 15 Target Keywords', "First-page rankings for '" + (l.get('specialty','').lower() or 'specialist') + " " + (l.get('suburb','Johannesburg') or 'Johannesburg') + "', 'skin specialist Johannesburg', 'acne treatment near me' and 12 more high-intent searches."),
        ('Google Business Profile Overhaul', 'Complete optimisation: updated photos, service categories, weekly posts, Q&A management and professional responses to all reviews.'),
        ('Medical Directory Listings (10+)', 'Consistent practice info across Healthnews, Doctify, MyMed, Netcare, Discovery Health directory and 5+ more.'),
        ('3 Social Posts/week + Reels', 'Branded skincare and treatment content on Instagram and Facebook. Educate, engage and grow a local following.'),
        ('2 Blog Articles/month', 'SEO-optimised long-form content targeting patient questions. Builds Google authority and drives consistent organic traffic.'),
        ('Detailed Monthly Reporting', 'Full dashboard: website visitors, keyword rankings, review growth, social reach and new enquiries — with written insights.'),
        ('24-Hour Response Time', 'Dedicated WhatsApp/email support. All change requests and queries answered within one business day.'),
    ]
    for title_txt, body_txt in deliverables:
        row = dv.add_row().cells
        row[0].width = Inches(2.3); row[1].width = Inches(content_width_inches - 2.3)
        set_cell_margins(row[0], top=80, bottom=80, left=160, right=160)
        set_cell_margins(row[1], top=80, bottom=80, left=160, right=160)
        tp = row[0].paragraphs[0]
        tp.paragraph_format.space_before = Pt(0); tp.paragraph_format.space_after = Pt(0)
        tp_r = tp.add_run(title_txt); tp_r.bold = True; tp_r.font.size = Pt(9.5)
        bp = row[1].paragraphs[0]
        bp.paragraph_format.space_before = Pt(0); bp.paragraph_format.space_after = Pt(0)
        bp_r = bp.add_run(body_txt); bp_r.font.size = Pt(9.5)

    add_page_footer_manual(4)

    # ══════════════════════════════════════════════
    # PAGE 5 — ALL PACKAGES AT A GLANCE
    # ══════════════════════════════════════════════
    p5 = doc.add_paragraph()
    p5.paragraph_format.page_break_before = True
    p5.add_run(' ').font.size = Pt(1)
    add_header_band()
    doc.add_paragraph()
    add_section_heading('04', 'ALL PACKAGES AT A GLANCE')

    intro5 = doc.add_paragraph()
    intro5_r = intro5.add_run(
        'We offer three packages designed for different stages of practice growth. '
        f"The {audit.get('recommended_package','Professional')} Package is highlighted as the right fit for your current situation and goals."
    )
    intro5_r.font.size = Pt(11); intro5_r.font.color.rgb = rgb(0x4A, 0x50, 0x58)
    doc.add_paragraph()

    # Package cards image
    try:
        pc_png = aimg.render_package_cards(audit.get('recommended_package','Professional'))
        doc.add_picture(pc_png, width=Inches(content_width_inches))
    except Exception as e:
        doc.add_paragraph(f'[package cards render failed: {e}]')
    doc.add_paragraph()

    # Comparison table (native Word)
    comp_t = doc.add_table(rows=9, cols=4)
    comp_t.style = 'Light Grid Accent 1'
    comp_t.autofit = False
    for col_i, w in enumerate([2.0, 1.5, 1.5, 1.5]):
        comp_t.columns[col_i].width = Inches(w)
        for cell in comp_t.columns[col_i].cells:
            cell.width = Inches(w)
    headers = ['SERVICE FEATURE', 'ESSENTIAL\nR4,950/mo', 'PROFESSIONAL\nR7,950/mo  ★', 'AUTHORITY\nR12,950/mo']
    for i, h in enumerate(headers):
        cell = comp_t.rows[0].cells[i]
        shade_cell(cell, 'FEF0F2' if i == 2 else '1A1D21')
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(h); r.bold = True; r.font.size = Pt(9.5)
        r.font.color.rgb = RED if i == 2 else rgb(255,255,255)
        set_cell_margins(cell, top=140, bottom=140)
    features = [
        ('GBP Optimisation', '✓', '✓', '✓'),
        ('Medical Listings', '10+ platforms', '10+ platforms', '10+ platforms'),
        ('SEO Keywords', '5 keywords', '15 keywords', '30 keywords'),
        ('Website', 'Landing Page', 'Full 5-Page Site', 'Full Site + Portal'),
        ('Social Media', '1 post/week', '3 posts + Reels', 'Daily + Reels + Ads'),
        ('Blog Content', '1/month', '2/month', '4/month'),
        ('Monthly Reporting', 'Basic', 'Detailed', 'Strategy Call Incl.'),
        ('Response Time', '48 hours', '24 hours', 'Same Day'),
    ]
    for i, row in enumerate(features):
        cells = comp_t.rows[i+1].cells
        for j, v in enumerate(row):
            cells[j].width = Inches([2.0, 1.5, 1.5, 1.5][j])
            if j == 2:  # Pro column highlighted
                shade_cell(cells[j], 'FEF0F2')
            p = cells[j].paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.CENTER
            r = p.add_run(v)
            r.font.size = Pt(10)
            if j == 0: r.bold = True
            if j == 2: r.bold = True; r.font.color.rgb = RED
            set_cell_margins(cells[j], top=120, bottom=120)

    doc.add_paragraph()
    fn = doc.add_paragraph()
    fn_r = fn.add_run('All packages include onboarding, brand asset collection and a strategy alignment call in month one. Minimum 3-month commitment. No lock-in after the initial period.')
    fn_r.italic = True; fn_r.font.size = Pt(9.5); fn_r.font.color.rgb = MUTED

    add_page_footer_manual(5)

    # ══════════════════════════════════════════════
    # PAGE 6 — RETURN ON INVESTMENT
    # ══════════════════════════════════════════════
    p6 = doc.add_paragraph()
    p6.paragraph_format.page_break_before = True
    p6.add_run(' ').font.size = Pt(1)
    add_header_band()
    doc.add_paragraph()
    add_section_heading('05', 'RETURN ON INVESTMENT')

    roi_intro = doc.add_paragraph()
    ri_r = roi_intro.add_run(
        'The real question is not what R7,950/month costs you — it is what doing nothing costs you every single month while competitors grow their patient base online.'
    )
    ri_r.font.size = Pt(11); ri_r.font.color.rgb = rgb(0x4A, 0x50, 0x58)
    doc.add_paragraph()

    # Growth chart image
    try:
        growth_png = aimg.render_growth_chart(audit.get('growth_projection') or [])
        doc.add_picture(growth_png, width=Inches(content_width_inches))
    except Exception as e:
        doc.add_paragraph(f'[growth chart render failed: {e}]')
    doc.add_paragraph()

    # ROI comparison table
    roi_data = audit.get('roi_table') or []
    roi_t = doc.add_table(rows=len(roi_data) + 1, cols=3)
    roi_t.style = 'Light Grid Accent 1'
    roi_t.autofit = False
    for col_i, w in enumerate([2.3, 2.0, 2.2]):
        roi_t.columns[col_i].width = Inches(w)
        for cell in roi_t.columns[col_i].cells:
            cell.width = Inches(w)
    headers = ['METRIC', 'WITHOUT FOURZERO (NOW)', 'WITH PROFESSIONAL PACKAGE — 6 MONTHS']
    for i, h in enumerate(headers):
        cell = roi_t.rows[0].cells[i]
        shade_cell(cell, '1A1D21')
        p = cell.paragraphs[0]
        r = p.add_run(h); r.bold = True; r.font.size = Pt(9.5); r.font.color.rgb = rgb(255,255,255)
        set_cell_margins(cell, top=140, bottom=140)
    for i, row_data in enumerate(roi_data):
        cells = roi_t.rows[i+1].cells
        metric = row_data.get('metric', '')
        without = row_data.get('without', '')
        with_6mo = row_data.get('with_6mo', '')
        for j, v in enumerate([metric, without, with_6mo]):
            cells[j].width = Inches([2.3, 2.0, 2.2][j])
            p = cells[j].paragraphs[0]
            r = p.add_run(v)
            r.font.size = Pt(10)
            if j == 0: r.bold = True
            if j == 1: r.font.color.rgb = RED
            if j == 2: r.bold = True; r.font.color.rgb = GREEN
            set_cell_margins(cells[j], top=120, bottom=120)

    doc.add_paragraph()
    disc = doc.add_paragraph()
    disc_r = disc.add_run('Projections based on comparable medical practices in the Johannesburg metro onboarded over the past 18 months. Individual results vary depending on competitive environment and content quality.')
    disc_r.italic = True; disc_r.font.size = Pt(9); disc_r.font.color.rgb = MUTED

    add_page_footer_manual(6)

    # ══════════════════════════════════════════════
    # PAGE 7 — NEXT STEPS
    # ══════════════════════════════════════════════
    p7 = doc.add_paragraph()
    p7.paragraph_format.page_break_before = True
    p7.add_run(' ').font.size = Pt(1)
    add_header_band()
    doc.add_paragraph()
    add_section_heading('06', 'NEXT STEPS')

    ns_intro = doc.add_paragraph()
    ns_r = ns_intro.add_run('Getting started is simple. We move quickly so you start seeing measurable results in the first 30 days.')
    ns_r.font.size = Pt(11); ns_r.font.color.rgb = rgb(0x4A, 0x50, 0x58)
    doc.add_paragraph()

    # Steps table
    steps = [
        ('STEP 01', 'Sign Proposal', 'Digital agreement via email — 5 minutes. We confirm your package and kick off immediately.'),
        ('STEP 02', 'Onboarding Call', '30-minute strategy call. We gather your brand assets, photos, practice info and content direction.'),
        ('STEP 03', 'Month 1 Delivery', 'Website wireframes, GBP overhaul, social profile setup, first blog article — all within 30 days.'),
        ('STEP 04', 'Monthly Rhythm', 'End-of-month report: traffic, rankings, leads. We review together and adjust strategy as needed.'),
    ]
    stp_t = doc.add_table(rows=len(steps), cols=2)
    stp_t.autofit = False
    stp_t.columns[0].width = Inches(1.2)
    stp_t.columns[1].width = Inches(content_width_inches - 1.2)
    for i, (num, title, body) in enumerate(steps):
        cells = stp_t.rows[i].cells
        cells[0].width = Inches(1.2)
        cells[1].width = Inches(content_width_inches - 1.2)
        shade_cell(cells[0], 'F3F4F6')
        set_cell_margins(cells[0], top=200, bottom=200, left=200, right=120)
        set_cell_margins(cells[1], top=200, bottom=200, left=260, right=200)
        c0 = cells[0].paragraphs[0]
        c0.alignment = WD_ALIGN_PARAGRAPH.CENTER
        c0_r = c0.add_run(num); c0_r.bold = True; c0_r.font.size = Pt(10); c0_r.font.color.rgb = RED
        c1 = cells[1].paragraphs[0]
        c1_t = c1.add_run(f'{title}\n'); c1_t.bold = True; c1_t.font.size = Pt(11); c1_t.font.color.rgb = DARK
        c1_b = c1.add_run(body); c1_b.font.size = Pt(10); c1_b.font.color.rgb = rgb(0x4A, 0x50, 0x58)
    doc.add_paragraph()

    # Milestone cards (3 across)
    mlst = doc.add_table(rows=1, cols=3)
    mlst.autofit = False
    for i, w in enumerate([content_width_inches/3-0.08]*3):
        mlst.columns[i].width = Inches(w)
    mlst_data = [
        ('MONTH 1', 'Website live  ·  GBP overhauled  ·  Social accounts set up  ·  First blog published'),
        ('MONTH 2–3', 'SEO gaining traction  ·  Growing social following  ·  First page-1 keyword rankings appearing'),
        ('MONTH 4–6', f"Consistent online leads  ·  100+ reviews  ·  Recognised as a leading {l.get('specialty','specialist').lower()} in {l.get('suburb','your area')}"),
    ]
    for i, (ttl, body) in enumerate(mlst_data):
        cell = mlst.rows[0].cells[i]
        cell.width = Inches(content_width_inches/3-0.08)
        shade_cell(cell, '1A1D21')
        set_cell_margins(cell, top=240, bottom=240, left=220, right=200)
        p = cell.paragraphs[0]
        tr = p.add_run(f'{ttl}\n')
        tr.bold = True; tr.font.size = Pt(12); tr.font.color.rgb = rgb(255,255,255)
        br = p.add_run(body); br.font.size = Pt(9.5); br.font.color.rgb = rgb(0xC8, 0xC8, 0xC8)
    doc.add_paragraph()

    # Big CTA banner
    cta = doc.add_table(rows=1, cols=1)
    cta.autofit = False
    cta.columns[0].width = Inches(content_width_inches)
    cb = cta.rows[0].cells[0]; cb.width = Inches(content_width_inches)
    shade_cell(cb, 'E8192C')
    set_cell_margins(cb, top=400, bottom=400, left=300, right=300)
    cp = cb.paragraphs[0]
    cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    c1 = cp.add_run(f"Ready to become the dominant {l.get('specialty','specialist').lower()} in {l.get('suburb','your area')}?\n")
    c1.bold = True; c1.font.size = Pt(16); c1.font.color.rgb = rgb(255,255,255)
    c2 = cp.add_run(f'Activate your {audit.get("recommended_package","Professional")} Package today.\n\n')
    c2.font.size = Pt(12); c2.font.color.rgb = rgb(255,255,255)
    c3 = cp.add_run('info@fourzerodigital.co.za   ·   fourzerodigital.co.za   ·   +27 (0) 65 120 9129')
    c3.bold = True; c3.font.size = Pt(10); c3.font.color.rgb = rgb(255,255,255)
    doc.add_paragraph()
    disc7 = doc.add_paragraph()
    disc7_r = disc7.add_run('This proposal is valid for 14 days from the date of issue. Pricing excludes VAT. All growth projections are estimates based on comparable client outcomes and are not guaranteed.')
    disc7_r.italic = True; disc7_r.font.size = Pt(9); disc7_r.font.color.rgb = MUTED

    add_page_footer_manual(7)

    # ── Save & return ──
    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    safe_name = ''.join(ch if ch.isalnum() or ch in '_- ' else '_' for ch in (l.get('name') or 'audit')).strip().replace(' ', '_')
    filename = f"Fourzero_Proposal_{safe_name}_{datetime.datetime.now().strftime('%Y%m%d')}.docx"
    return send_file(buf, as_attachment=True, download_name=filename,
                     mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document')


if __name__ == '__main__':
    init_db()
    print("\n" + "="*50)
    print("  FOURZERO DIGITAL - Command Centre")
    print("="*50)
    print("  Local:   http://localhost:5000")
    print("  Network: http://0.0.0.0:5000")
    print(f"  DB:      {DB}")
    print("="*50 + "\n")
    def _o(): time.sleep(1.3); webbrowser.open('http://localhost:5000')
    threading.Thread(target=_o, daemon=True).start()
    app.run(host='0.0.0.0', port=5000, debug=False, use_reloader=False)
