import os, sqlite3, smtplib, ssl, shutil, csv, io
from datetime import date
from email.message import EmailMessage
from functools import wraps
from flask import Flask, render_template, request, redirect, url_for, flash, send_from_directory, Response, session
from werkzeug.security import generate_password_hash, check_password_hash
from werkzeug.utils import secure_filename
from openpyxl import load_workbook, Workbook

BASE=os.path.dirname(os.path.abspath(__file__)); DB=os.path.join(BASE,"it_contracts.db")
UPLOADS=os.path.join(BASE,"uploads"); BACKUPS=os.path.join(BASE,"backups")
os.makedirs(UPLOADS,exist_ok=True); os.makedirs(BACKUPS,exist_ok=True)
app=Flask(__name__); app.secret_key=os.environ.get("SECRET_KEY","CHANGE-THIS-SECRET")
CATEGORIES=["Contract","AMC","Domain","SSL Certificate","Software License","Warranty","Internet","Firewall","CCTV","Cloud","Other"]

def db():
    c=sqlite3.connect(DB); c.row_factory=sqlite3.Row; return c
def init_db():
    c=db()
    c.execute("""CREATE TABLE IF NOT EXISTS users(id INTEGER PRIMARY KEY AUTOINCREMENT,username TEXT UNIQUE NOT NULL,password_hash TEXT NOT NULL)""")
    c.execute("""CREATE TABLE IF NOT EXISTS items(id INTEGER PRIMARY KEY AUTOINCREMENT,name TEXT NOT NULL,category TEXT NOT NULL,vendor TEXT,contract_no TEXT,start_date TEXT,expiry_date TEXT NOT NULL,cost REAL,owner TEXT,vendor_contact TEXT,email TEXT,reminder_days TEXT DEFAULT '90,60,30,15,7,1',notes TEXT,document TEXT,created_at TEXT DEFAULT CURRENT_TIMESTAMP)""")
    if not c.execute("SELECT id FROM users LIMIT 1").fetchone():
        c.execute("INSERT INTO users(username,password_hash) VALUES(?,?)",("admin",generate_password_hash(os.environ.get("ADMIN_PASSWORD","Admin@123"))))
    c.commit(); c.close()
def login_required(f):
    @wraps(f)
    def w(*a,**k):
        if not session.get("user"): return redirect(url_for("login",next=request.path))
        return f(*a,**k)
    return w
def days_left(x):
    try:return (date.fromisoformat(x)-date.today()).days
    except:return 999999
def status(x):
    d=days_left(x)
    return "Expired" if d<0 else "Critical" if d<=7 else "Expiring Soon" if d<=30 else "Active"
def enrich(rows): return [dict(r)|{"days":days_left(r["expiry_date"]),"status":status(r["expiry_date"])} for r in rows]

@app.route("/login",methods=["GET","POST"])
def login():
    if request.method=="POST":
        c=db(); u=c.execute("SELECT * FROM users WHERE username=?",(request.form["username"],)).fetchone(); c.close()
        if u and check_password_hash(u["password_hash"],request.form["password"]):
            session["user"]=u["username"]; return redirect(request.args.get("next") or url_for("index"))
        flash("Invalid username or password","danger")
    return render_template("login.html")
@app.route("/logout")
def logout(): session.clear(); return redirect(url_for("login"))
@app.route("/change-password",methods=["GET","POST"])
@login_required
def change_password():
    if request.method=="POST":
        if request.form["new_password"]!=request.form["confirm"]: flash("Passwords do not match","danger")
        else:
            c=db(); c.execute("UPDATE users SET password_hash=? WHERE username=?",(generate_password_hash(request.form["new_password"]),session["user"])); c.commit(); c.close()
            flash("Password changed. Please log in again.","success"); session.clear(); return redirect(url_for("login"))
    return render_template("change_password.html")

@app.route("/")
@login_required
def index():
    q=request.args.get("q","").strip(); cat=request.args.get("category",""); vendor=request.args.get("vendor","")
    c=db(); sql="SELECT * FROM items WHERE 1=1"; args=[]
    if q: sql+=" AND (name LIKE ? OR vendor LIKE ? OR contract_no LIKE ? OR owner LIKE ?)"; args += [f"%{q}%"]*4
    if cat: sql+=" AND category=?"; args.append(cat)
    if vendor: sql+=" AND vendor=?"; args.append(vendor)
    rows=c.execute(sql+" ORDER BY expiry_date",args).fetchall()
    vendors=[r[0] for r in c.execute("SELECT DISTINCT vendor FROM items WHERE vendor IS NOT NULL AND vendor<>'' ORDER BY vendor").fetchall()]
    c.close(); return render_template("index.html",items=enrich(rows),categories=CATEGORIES,vendors=vendors,q=q,cat=cat,vendor=vendor)

@app.route("/add",methods=["GET","POST"])
@login_required
def add():
    return edit_item(None)
@app.route("/edit/<int:item_id>",methods=["GET","POST"])
@login_required
def edit(item_id): return edit_item(item_id)
def edit_item(item_id):
    c=db(); old=c.execute("SELECT * FROM items WHERE id=?",(item_id,)).fetchone() if item_id else None
    if request.method=="POST":
        f=request.form; doc=request.files.get("document"); filename=old["document"] if old else ""
        if doc and doc.filename:
            filename=secure_filename(doc.filename); doc.save(os.path.join(UPLOADS,filename))
        vals=(f["name"],f["category"],f.get("vendor"),f.get("contract_no"),f.get("start_date"),f["expiry_date"],f.get("cost") or None,f.get("owner"),f.get("vendor_contact"),f.get("email"),f.get("reminder_days") or "90,60,30,15,7,1",f.get("notes"),filename)
        if old:c.execute("""UPDATE items SET name=?,category=?,vendor=?,contract_no=?,start_date=?,expiry_date=?,cost=?,owner=?,vendor_contact=?,email=?,reminder_days=?,notes=?,document=? WHERE id=?""",vals+(item_id,))
        else:c.execute("""INSERT INTO items(name,category,vendor,contract_no,start_date,expiry_date,cost,owner,vendor_contact,email,reminder_days,notes,document) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?)""",vals)
        c.commit(); c.close(); flash("Record saved.","success"); return redirect(url_for("index"))
    c.close(); return render_template("form.html",item=old,categories=CATEGORIES)

@app.route("/delete/<int:item_id>",methods=["POST"])
@login_required
def delete(item_id):
    c=db(); c.execute("DELETE FROM items WHERE id=?",(item_id,)); c.commit(); c.close(); flash("Record deleted.","success"); return redirect(url_for("index"))

@app.route("/import",methods=["GET","POST"])
@login_required
def import_excel():
    if request.method=="POST":
        f=request.files.get("excel")
        if not f or not f.filename.lower().endswith((".xlsx",".xlsm")): flash("Please upload an Excel .xlsx file.","danger"); return redirect(url_for("import_excel"))
        wb=load_workbook(f,read_only=True,data_only=True); ws=wb.active; headers=[str(x.value).strip() if x.value is not None else "" for x in next(ws.iter_rows())]
        required=["Name","Category","Expiry Date"]; missing=[x for x in required if x not in headers]
        if missing: flash("Missing columns: "+", ".join(missing),"danger"); return redirect(url_for("import_excel"))
        c=db(); count=0
        for row in ws.iter_rows(min_row=2,values_only=True):
            d=dict(zip(headers,row))
            if not d.get("Name") or not d.get("Expiry Date"): continue
            exp=d["Expiry Date"]
            if hasattr(exp,"strftime"): exp=exp.strftime("%Y-%m-%d")
            else: exp=str(exp)[:10]
            vals=(str(d.get("Name")),str(d.get("Category") or "Other"),d.get("Vendor"),d.get("Contract No"),str(d.get("Start Date") or "")[:10],exp,d.get("Cost"),d.get("Owner"),d.get("Vendor Contact"),d.get("Email"),str(d.get("Reminder Days") or "90,60,30,15,7,1"),d.get("Notes"),d.get("Document"))
            c.execute("""INSERT INTO items(name,category,vendor,contract_no,start_date,expiry_date,cost,owner,vendor_contact,email,reminder_days,notes,document) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?)""",vals); count+=1
        c.commit(); c.close(); flash(f"Imported {count} records.","success"); return redirect(url_for("index"))
    return render_template("import.html")

@app.route("/template.xlsx")
@login_required
def template_xlsx():
    wb=Workbook(); ws=wb.active; ws.title="IT Contracts"
    headers=["Name","Category","Vendor","Contract No","Start Date","Expiry Date","Cost","Owner","Vendor Contact","Email","Reminder Days","Notes","Document"]; ws.append(headers)
    ws.append(["Example FortiGate AMC","Firewall","Vendor Name","FG-001","2026-04-01","2027-03-31",120000,"IT Team","9999999999","it@example.com","90,60,30,15,7,1","Replace example",""])
    p=os.path.join(BASE,"IT_Contract_Import_Template.xlsx"); wb.save(p)
    return send_from_directory(BASE,"IT_Contract_Import_Template.xlsx",as_attachment=True)

@app.route("/reports")
@login_required
def reports():
    c=db(); vendors=c.execute("""SELECT COALESCE(vendor,'Unassigned') vendor,COUNT(*) total,SUM(CASE WHEN expiry_date<date('now') THEN 1 ELSE 0 END) expired,SUM(CASE WHEN expiry_date>=date('now') AND expiry_date<=date('now','+30 day') THEN 1 ELSE 0 END) expiring,SUM(COALESCE(cost,0)) cost FROM items GROUP BY vendor ORDER BY total DESC""").fetchall(); c.close()
    return render_template("reports.html",vendors=vendors)

@app.route("/backup")
@login_required
def backup():
    stamp=date.today().isoformat()+"_"+str(__import__("time").time()).replace(".","")
    dest=os.path.join(BACKUPS,"IT_Contracts_Backup_"+stamp+".zip")
    shutil.make_archive(dest[:-4],"zip",BASE)
    return send_from_directory(BACKUPS,os.path.basename(dest),as_attachment=True)

def send_email(to,subject,body):
    host=os.environ.get("SMTP_HOST"); port=int(os.environ.get("SMTP_PORT","587")); user=os.environ.get("SMTP_USER"); pwd=os.environ.get("SMTP_PASSWORD"); sender=os.environ.get("SMTP_FROM",user)
    if not all([host,user,pwd,sender,to]): return False
    msg=EmailMessage(); msg["From"]=sender; msg["To"]=to; msg["Subject"]=subject; msg.set_content(body)
    with smtplib.SMTP(host,port,timeout=20) as s:s.starttls(context=ssl.create_default_context()); s.login(user,pwd); s.send_message(msg)
    return True
@app.route("/send-reminders")
@login_required
def reminders():
    c=db(); rows=c.execute("SELECT * FROM items").fetchall(); c.close(); sent=0
    for r in rows:
        d=days_left(r["expiry_date"])
        try: days=[int(x.strip()) for x in (r["reminder_days"] or "").split(",")]
        except: days=[]
        if d in days and r["email"]:
            body=f"""IT Renewal Reminder\n\nItem: {r['name']}\nCategory: {r['category']}\nVendor: {r['vendor'] or '-'}\nExpiry: {r['expiry_date']}\nDays remaining: {d}\n\nPlease initiate renewal action."""
            try: sent += 1 if send_email(r["email"],f"IT Renewal Reminder: {r['name']} ({d} days)",body) else 0
            except Exception as e: print(e)
    flash(f"Reminder run complete. Emails sent: {sent}.","success"); return redirect(url_for("index"))

@app.route("/export.xlsx")
@login_required
def export_xlsx():
    c=db(); rows=c.execute("SELECT * FROM items ORDER BY expiry_date").fetchall(); c.close()
    wb=Workbook(); ws=wb.active; ws.title="IT Contracts"; headers=["Name","Category","Vendor","Contract No","Start Date","Expiry Date","Cost","Owner","Vendor Contact","Email","Reminder Days","Notes","Document"]; ws.append(headers)
    for r in rows: ws.append([r[h.lower().replace(" ","_")] if h.lower().replace(" ","_") in r.keys() else "" for h in headers])
    bio=io.BytesIO(); wb.save(bio); bio.seek(0); return Response(bio.getvalue(),mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",headers={"Content-Disposition":"attachment; filename=IT_Contracts.xlsx"})

@app.route("/download/<path:name>")
@login_required
def download(name): return send_from_directory(UPLOADS,name,as_attachment=True)

init_db()
if __name__=="__main__": app.run(host="0.0.0.0",port=5000,debug=False)
