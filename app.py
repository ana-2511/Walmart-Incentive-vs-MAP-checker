"""
Walmart Incentive MAP Checker
-----------------------------
1. Upload a Walmart Incentives Report (.xlsx)
2. Filter by Incentive Type (default: Walmart Funded Incentive)
3. Pulls MAP price and quantity for those SKUs from the
   `products` table (VV_live_inv) in Metabase
4. Flags SKUs where MAP > New Price and exports an Excel sheet

Run:  python app.py   then open http://127.0.0.1:5050
"""
import io
import json
import os
import re
import time
import traceback
import uuid
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime

import pandas as pd
import requests
from flask import Flask, jsonify, request, send_file
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))


# ----------------------------------------------------------------- config
def load_env(path=os.path.join(HERE, ".env")):
    if os.path.exists(path):
        with open(path, encoding="utf-8") as f:
            for line in f:
                line = line.strip()
                if not line or line.startswith("#") or "=" not in line:
                    continue
                k, v = line.split("=", 1)
                os.environ.setdefault(k.strip(), v.strip().strip('"').strip("'"))


load_env()
CFG = {
    "url": os.environ.get("METABASE_URL", "").rstrip("/"),
    "user": os.environ.get("METABASE_USER", ""),
    "password": os.environ.get("METABASE_PASSWORD", ""),
    "database": os.environ.get("METABASE_DATABASE", "VV_live_inv"),
    "table": os.environ.get("METABASE_TABLE", "products"),
}
VERIFY_SSL = os.environ.get("METABASE_VERIFY_SSL", "true").lower() != "false"

app = Flask(__name__)
STORE = {}  # token -> dict(report=DataFrame, result=bytes)


# --------------------------------------------------------- report parsing
REPORT_COLS = {
    "sku": ["sku id", "sku"],
    "item_id": ["item id"],
    "item_name": ["item name", "product name"],
    "new_price": ["new price", "target price"],
    "incentive_type": ["incentive type"],
    "referral_fee": ["reduced referral fee"],
    "start_date": ["start date"],
    "status": ["incentive status"],
    "condition": ["item condition"],
}


def parse_report(file_bytes):
    xl = pd.ExcelFile(io.BytesIO(file_bytes))
    sheet = next((s for s in xl.sheet_names if s.lower() == "incentives"), None)
    candidates = [sheet] if sheet else xl.sheet_names
    for s in candidates:
        raw = pd.read_excel(xl, sheet_name=s, header=None, dtype=object)
        for i in range(min(len(raw), 30)):
            vals = [str(v).strip().lower() for v in raw.iloc[i].tolist()]
            if "sku id" in vals and "new price" in vals and "incentive type" in vals:
                header = vals
                body = raw.iloc[i + 1:].reset_index(drop=True)
                body.columns = range(body.shape[1])
                out = pd.DataFrame()
                for key, names in REPORT_COLS.items():
                    idx = next((header.index(n) for n in names if n in header), None)
                    out[key] = body[idx] if idx is not None else None
                out["sku"] = out["sku"].astype(str).str.strip()
                # drop the description / technical-name rows under the header
                out["new_price"] = pd.to_numeric(out["new_price"], errors="coerce")
                out = out[out["sku"].ne("") & out["sku"].ne("nan") & out["new_price"].notna()]
                out["incentive_type"] = out["incentive_type"].astype(str).str.strip()
                return out.reset_index(drop=True)
    raise ValueError("Could not find the Incentives table (needs 'SKU ID', 'New Price', 'Incentive Type' headers).")


# --------------------------------------------------------------- metabase
class Metabase:
    def __init__(self, url, user, password):
        self.url = url
        self.s = requests.Session()
        self.s.verify = VERIFY_SSL
        r = self.s.post(f"{url}/api/session", json={"username": user, "password": password}, timeout=60)
        if r.status_code != 200:
            raise RuntimeError(f"Metabase login failed ({r.status_code}): {r.text[:300]}")
        self.s.headers["X-Metabase-Session"] = r.json()["id"]

    def get(self, path, **kw):
        r = self.s.get(f"{self.url}{path}", timeout=120, **kw)
        r.raise_for_status()
        return r.json()

    def find_table(self, db_hint, table_name):
        """Find `table_name` where db name OR schema matches db_hint."""
        hint = db_hint.lower().replace(" ", "_")
        tables = self.get("/api/table")
        hits = [t for t in tables if str(t.get("name", "")).lower() == table_name.lower()]
        if not hits:
            raise RuntimeError(f"No table named '{table_name}' visible to this Metabase user.")

        def score(t):
            db = str((t.get("db") or {}).get("name", "")).lower().replace(" ", "_")
            sch = str(t.get("schema") or "").lower().replace(" ", "_")
            return 2 if hint in (db, sch) else (1 if hint in db or hint in sch else 0)

        hits.sort(key=score, reverse=True)
        if score(hits[0]) == 0 and len(hits) > 1:
            names = [f"{(t.get('db') or {}).get('name')}.{t.get('schema')}.{t['name']}" for t in hits]
            raise RuntimeError(f"Several '{table_name}' tables found and none matches '{db_hint}': {names}")
        return hits[0]

    def fields(self, table_id):
        meta = self.get(f"/api/table/{table_id}/query_metadata")
        return meta["db_id"], [{"id": f["id"], "name": f["name"], "display": f.get("display_name")} for f in meta["fields"]]

    def query(self, db_id, table_id, field_ids, field_names, sku_fid, skus, log=print,
              chunk=1000, workers=4):
        """Fetch only the SKUs we need, in parallel batches. Each batch is a filtered CSV export
        (no 2000-row cap, no whole-table download limit); falls back to /api/dataset per batch."""
        base = {"database": db_id, "type": "query",
                "query": {"source-table": table_id, "fields": [["field", fid, None] for fid in field_ids]}}
        # also send upper/lower variants so a case-sensitive database still matches
        values = sorted({v for sk in skus for v in (sk, sk.upper(), sk.lower())})
        parts = [values[i:i + chunk] for i in range(0, len(values), chunk)]
        self.method = set()

        def one(part):
            q = json.loads(json.dumps(base))
            q["query"]["filter"] = ["=", ["field", sku_fid, None], *part]
            try:
                df = self._export_csv(q)
                df.columns = field_names
                self.method.add("filtered CSV export")
                return df
            except Exception as e:
                log(f"  CSV export failed for a batch ({e}); using /api/dataset")
                self.method.add("/api/dataset")
                return self._dataset_rows(q, field_names)

        frames = []
        with ThreadPoolExecutor(workers) as ex:
            for i, df in enumerate(ex.map(one, parts), 1):
                frames.append(df)
                log(f"  batch {i}/{len(parts)}: {len(df)} rows")
        return pd.concat(frames, ignore_index=True) if frames else pd.DataFrame(columns=field_names)

    def _dataset_rows(self, q, field_names):
        r = self.s.post(f"{self.url}/api/dataset", json=q, timeout=600)
        r.raise_for_status()
        js = r.json()
        if js.get("status") == "failed" or js.get("error"):
            raise RuntimeError(f"Metabase query error: {js.get('error')}")
        rows = js["data"]["rows"]
        vals = q["query"]["filter"][2:]
        if len(rows) >= 2000 and len(vals) > 1:   # possibly truncated -> split
            mid = len(vals) // 2
            out = []
            for half in (vals[:mid], vals[mid:]):
                q2 = json.loads(json.dumps(q)); q2["query"]["filter"] = ["=", q["query"]["filter"][1], *half]
                out.append(self._dataset_rows(q2, field_names))
            return pd.concat(out, ignore_index=True)
        return pd.DataFrame(rows, columns=field_names)

    def _export_csv(self, q):
        url = f"{self.url}/api/dataset/csv"
        attempts = [
            dict(data={"query": json.dumps(q), "format_rows": "false"}),          # most versions
            dict(json={"query": q, "format_rows": False}),                         # newer JSON body
        ]
        last = None
        for kw in attempts:
            r = self.s.post(url, timeout=900, **kw)
            if r.status_code in (200, 202) and r.content:
                text = r.content.decode("utf-8-sig", errors="replace")
                if text.lstrip().startswith("{") and '"error"' in text[:500]:
                    last = text[:300]
                    continue
                return pd.read_csv(io.StringIO(text), dtype=str, keep_default_na=False)
            last = f"HTTP {r.status_code}: {r.text[:300]}"
        raise RuntimeError(last)


def guess(fields, patterns):
    names = [f["name"] for f in fields]
    for p in patterns:
        for n in names:
            if re.fullmatch(p, n, re.I):
                return n
    for p in patterns:
        for n in names:
            if re.search(p, n, re.I):
                return n
    return ""


GUESSES = {
    "sku": [r"sku", r"seller_?sku", r"vendor_?sku", r"walmart_?sku", r"sku"],
    "map": [r"map", r"map_?price", r"min.*advert.*price", r"\bmap\b", r"map"],
    "quantity": [r"quantity", r"qty", r"available_?qty", r"inventory", r"qty|quantity|stock"],
}


# ------------------------------------------------------------------ excel
def build_excel(sheets, meta):
    """sheets: dict of sheet name -> DataFrame. Rows whose Status says MAP > New Price are shaded red."""
    buf = io.BytesIO()
    red = PatternFill("solid", fgColor="FDE2E1")
    with pd.ExcelWriter(buf, engine="openpyxl") as xw:
        for name, df in sheets.items():
            df.to_excel(xw, sheet_name=name, index=False)
        pd.DataFrame(list(meta.items()), columns=["Item", "Value"]).to_excel(xw, sheet_name="Summary", index=False)
        head_fill = PatternFill("solid", fgColor="1F3864")
        for ws in xw.book.worksheets:
            for c in ws[1]:
                c.font = Font(bold=True, color="FFFFFF")
                c.fill = head_fill
                c.alignment = Alignment(vertical="center", wrap_text=True)
            ws.freeze_panes = "A2"
            if ws.max_row > 1:
                ws.auto_filter.ref = ws.dimensions
            for i, col in enumerate(ws.iter_cols(min_row=1, max_row=min(ws.max_row, 300)), 1):
                w = max(len(str(c.value)) if c.value is not None else 0 for c in col)
                ws.column_dimensions[get_column_letter(i)].width = min(max(10, w + 2), 60)
            hdr = [c.value for c in ws[1]]
            for name, fmt in [("New Price", "$#,##0.00"), ("MAP", "$#,##0.00"),
                              ("MAP - New Price", "$#,##0.00"), ("% Below MAP", "0.0%")]:
                if name in hdr:
                    j = hdr.index(name) + 1
                    for r in range(2, ws.max_row + 1):
                        ws.cell(r, j).number_format = fmt
            if "Status" in hdr and ws.title != "MAP > New Price":
                j = hdr.index("Status") + 1
                for r in range(2, ws.max_row + 1):
                    if ws.cell(r, j).value == "MAP > New Price":
                        for c in ws[r]:
                            c.fill = red
    return buf.getvalue()


# ----------------------------------------------------------------- routes
@app.errorhandler(Exception)
def on_error(e):
    tb = traceback.format_exc()
    print(tb, flush=True)
    where = [l.strip() for l in tb.splitlines() if l.strip().startswith('File') and 'app.py' in l]
    return jsonify(error=f"{type(e).__name__}: {e}" + (f"  [{where[-1]}]" if where else "")), 500

@app.get("/")
def index():
    with open(os.path.join(HERE, "index.html"), encoding="utf-8") as f:
        return f.read()


@app.get("/api/config")
def config():
    return jsonify({k: v for k, v in CFG.items() if k != "password"} | {"has_password": bool(CFG["password"])})


@app.post("/api/upload")
def upload():
    f = request.files.get("file")
    if not f:
        return jsonify(error="No file uploaded"), 400
    try:
        df = parse_report(f.read())
    except Exception as e:
        return jsonify(error=str(e)), 400
    token = uuid.uuid4().hex
    STORE[token] = {"report": df, "filename": f.filename}
    types = df["incentive_type"].value_counts().to_dict()
    return jsonify(token=token, rows=len(df), types=types)


def _mb(body):
    return Metabase(body.get("url") or CFG["url"], body.get("user") or CFG["user"],
                    body.get("password") or CFG["password"])


@app.post("/api/columns")
def columns():
    body = request.json or {}
    try:
        mb = _mb(body)
        t = mb.find_table(body.get("database") or CFG["database"], body.get("table") or CFG["table"])
        db_id, flds = mb.fields(t["id"])
    except Exception as e:
        return jsonify(error=str(e)), 400
    return jsonify(
        table=f"{(t.get('db') or {}).get('name')} / {t.get('schema')} / {t['name']}",
        fields=[f["name"] for f in flds],
        guess={k: guess(flds, p) for k, p in GUESSES.items()},
    )


@app.post("/api/run")
def run():
    body = request.json or {}
    st = STORE.get(body.get("token"))
    if not st:
        return jsonify(error="Upload the report again (session expired)."), 400
    rep = st["report"]
    types = body.get("types") or []
    sel = rep[rep["incentive_type"].isin(types)].copy()
    if sel.empty:
        return jsonify(error="No rows for the selected incentive type(s)."), 400
    m = body.get("mapping") or {}
    for k in ("sku", "map", "quantity"):
        if not m.get(k):
            return jsonify(error=f"Choose the Metabase column for '{k}'."), 400
    try:
        mb = _mb(body)
        t = mb.find_table(body.get("database") or CFG["database"], body.get("table") or CFG["table"])
        db_id, flds = mb.fields(t["id"])
        by_name = {f["name"]: f["id"] for f in flds}
        wanted = list(dict.fromkeys([m["sku"], m["map"], m["quantity"]]))
        ids = [by_name[n] for n in wanted]
        skus = sorted(set(sel["sku"]))
        t0 = time.time()
        mbdf = mb.query(db_id, t["id"], ids, wanted, by_name[m["sku"]], skus)
        fetch_secs = round(time.time() - t0, 1)
        raw_rows = len(mbdf)
    except Exception as e:
        return jsonify(error=str(e)), 400

    mbdf["_sku"] = mbdf[m["sku"]]
    mbdf["MAP"] = mbdf[m["map"]]
    mbdf["Quantity"] = mbdf[m["quantity"]]
    mbdf["_key"] = mbdf["_sku"].astype(str).str.strip().str.upper()
    dup_count = int(mbdf["_key"].duplicated().sum())
    mbdf = mbdf.drop_duplicates("_key")
    for c in ("MAP", "Quantity"):
        mbdf[c] = pd.to_numeric(mbdf[c].astype(str).str.replace(r"[$,\s]", "", regex=True), errors="coerce")

    sel["_key"] = sel["sku"].str.upper()
    merged = sel.merge(mbdf[["_key", "MAP", "Quantity"]], on="_key", how="left")
    found = merged["_key"].isin(mbdf["_key"])
    merged["MAP - New Price"] = (merged["MAP"] - merged["new_price"]).round(2)
    merged["% Below MAP"] = (merged["MAP - New Price"] / merged["MAP"]).where(merged["MAP"] > 0).round(4)

    out_cols = {"sku": "SKU ID", "item_id": "Item ID", "item_name": "Item Name", "incentive_type": "Incentive Type",
                "status": "Incentive Status", "start_date": "Start Date", "new_price": "New Price"}
    view = merged.rename(columns=out_cols)[list(out_cols.values()) + ["MAP", "Quantity", "MAP - New Price", "% Below MAP"]]
    flagged = view[found & (merged["MAP"] > merged["new_price"])].sort_values("MAP - New Price", ascending=False)
    missing = view[~found][list(out_cols.values())]
    status = pd.Series("OK (MAP <= New Price)", index=merged.index)
    status[found & merged["MAP"].isna()] = "MAP blank in Metabase"
    status[~found] = "Not in Metabase"
    status[found & (merged["MAP"] > merged["new_price"])] = "MAP > New Price"
    full = view.copy()
    full.insert(0, "Status", status.values)
    order = {"MAP > New Price": 0, "MAP blank in Metabase": 1, "OK (MAP <= New Price)": 2, "Not in Metabase": 3}
    full = (full.assign(_o=full["Status"].map(order))
                .sort_values(["_o", "MAP - New Price"], ascending=[True, False]).drop(columns="_o"))

    meta = {
        "Report file": st["filename"],
        "Generated": datetime.now().strftime("%Y-%m-%d %H:%M"),
        "Metabase table": f"{(t.get('db') or {}).get('name')} / {t.get('schema')} / {t['name']}",
        "Incentive type(s)": ", ".join(types),
        "SKUs after filter": len(sel),
        "Found in Metabase": int(found.sum()),
        "Not found in Metabase": int((~found).sum()),
        "Found but MAP blank": int((found & merged["MAP"].isna()).sum()),
        "MAP > New Price (flagged)": len(flagged),
        "Duplicate SKU rows in Metabase (first kept)": dup_count,
        "Metabase fetch time (s)": fetch_secs,
        "Metabase rows fetched": raw_rows,
        "Fetch method": ", ".join(sorted(mb.method)),
    }
    st["result"] = {
        "flagged": build_excel({"MAP > New Price": flagged}, meta),
        "full": build_excel({"Full Worked Sheet": full, "MAP > New Price": flagged,
                             "Not in Metabase": missing}, meta),
    }
    preview = json.loads(flagged.head(500).replace([float("inf"), float("-inf")], None)
                         .to_json(orient="values", date_format="iso"))
    meta = {k: (v.item() if hasattr(v, "item") else v) for k, v in meta.items()}
    return jsonify(summary=meta, columns=list(flagged.columns), rows=preview)


@app.get("/api/download/<token>/<kind>")
def download(token, kind):
    st = STORE.get(token)
    if not st or "result" not in st or kind not in st["result"]:
        return "Run the check first", 404
    label = "MAP_above_NewPrice" if kind == "flagged" else "Full_Worked_Sheet"
    name = f"{label}_{datetime.now():%Y-%m-%d_%H%M}.xlsx"
    return send_file(io.BytesIO(st["result"][kind]), as_attachment=True, download_name=name,
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5050))
    print(f"\n  Walmart MAP Checker running at  http://127.0.0.1:{port}\n")
    app.run(host="127.0.0.1", port=port, debug=False)
