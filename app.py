from flask import Flask, render_template, request, jsonify, send_file
import json, os, sqlite3, io, csv
from datetime import datetime
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
BASE=os.path.dirname(os.path.abspath(__file__)); DB=os.path.join(BASE,"safety_performance.db"); SEED=os.path.join(BASE,"seed_data.json")
app=Flask(__name__); app.secret_key=os.environ.get("SAFECORE_SECRET_KEY","change-this-local-dashboard-secret")
def connect():
 c=sqlite3.connect(DB); c.row_factory=sqlite3.Row; return c
def metrics(): return json.load(open(SEED,encoding="utf-8"))["metrics"]
def init_db():
 seed=json.load(open(SEED,encoding="utf-8"))
 with connect() as c:
  c.execute("CREATE TABLE IF NOT EXISTS monthly_records(id INTEGER PRIMARY KEY AUTOINCREMENT,month TEXT UNIQUE NOT NULL,payload TEXT NOT NULL,updated_at TEXT NOT NULL)")
  if c.execute("SELECT COUNT(*) FROM monthly_records").fetchone()[0]==0:
   for rec in seed["records"]: c.execute("INSERT INTO monthly_records(month,payload,updated_at) VALUES(?,?,?)",(rec["month"],json.dumps(rec),datetime.now().isoformat(timespec="seconds")))
@app.route("/")
def index(): return render_template("index.html",metrics=metrics())
@app.route("/api/data")
def data():
 with connect() as c: rows=c.execute("SELECT id,month,payload,updated_at FROM monthly_records ORDER BY id").fetchall()
 return jsonify({"metrics":metrics(),"records":[{"id":r["id"],"updated_at":r["updated_at"],**json.loads(r["payload"])} for r in rows]})
@app.route("/api/records",methods=["POST"])
def save():
 d=request.get_json(force=True); month=(d.get("month") or "").strip()
 if not month:return jsonify(error="Month is required"),400
 rec={"month":month}
 for m in metrics():
  k=m["name"]
  try: rec[k]=float(d.get(k,0) or 0)
  except (ValueError,TypeError): return jsonify(error="Invalid numeric value: "+k),400
 with connect() as c: c.execute("INSERT INTO monthly_records(month,payload,updated_at) VALUES(?,?,?) ON CONFLICT(month) DO UPDATE SET payload=excluded.payload,updated_at=excluded.updated_at",(month,json.dumps(rec),datetime.now().isoformat(timespec="seconds")))
 return jsonify(ok=True,message=month+" saved successfully.")
@app.route("/export.csv")
def csv_export():
 ms=metrics()
 with connect() as c: rows=c.execute("SELECT payload FROM monthly_records ORDER BY id").fetchall()
 out=io.StringIO(); w=csv.DictWriter(out,fieldnames=["month"]+[m["name"] for m in ms]); w.writeheader()
 for r in rows:w.writerow(json.loads(r["payload"]))
 return app.response_class(out.getvalue(),mimetype="text/csv",headers={"Content-Disposition":"attachment; filename=safety_performance_export.csv"})
@app.route("/export.xlsx")
def xlsx_export():
 ms=metrics()
 with connect() as c: rows=c.execute("SELECT payload FROM monthly_records ORDER BY id").fetchall()
 wb=Workbook(); ws=wb.active; ws.title="Monthly Data"; ws.append(["Month"]+[m["name"] for m in ms])
 for r in rows:
  p=json.loads(r["payload"]); ws.append([p["month"]]+[p.get(m["name"],0) for m in ms])
 for x in ws[1]:x.font=Font(bold=True,color="FFFFFF");x.fill=PatternFill("solid",fgColor="14243A")
 ws.freeze_panes="B2";ws.auto_filter.ref=ws.dimensions
 bio=io.BytesIO();wb.save(bio);bio.seek(0);return send_file(bio,as_attachment=True,download_name="safety_performance_export.xlsx")
if __name__=="__main__":init_db();app.run(host="127.0.0.1",port=5055,debug=False)
