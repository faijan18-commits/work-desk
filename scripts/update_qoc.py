#!/usr/bin/env python3
"""
My Work Desk — QOC dashboard updater (Part A of the daily report).
Runs in GitHub Actions (cloud). Two input paths, tried in order:
  Option B: the 6 LeverEDGE TSO QOC+ .xlsx files (2 per RS) emailed to faijan.labs.
  Option A: the latest "HUL Daily Report" mail in faijan.labs (Part A parsed from it).
Computes the QOC Part-A blocks, encrypts them with DATA_KEY, writes qoc.enc + qoc.hash.
(Option C = manual upload inside the app; handled in the browser, not here.)

Env vars:
  GMAIL_USER, GMAIL_APP_PASSWORD  -> Gmail IMAP login (faijan.labs app password)
  DATA_KEY                        -> password that locks/unlocks the data
  QOC_LOCAL_DIR (optional)        -> folder of .xlsx files; skips IMAP (for testing Option B)
  QOC_REPORT_FILE (optional)      -> a .txt of the report body; tests Option A
"""
import os, io, re, json, base64, hashlib, datetime, email, imaplib, glob
import openpyxl
from cryptography.hazmat.primitives.kdf.pbkdf2 import PBKDF2HMAC
from cryptography.hazmat.primitives import hashes
from cryptography.hazmat.primitives.ciphers.aead import AESGCM

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ENC_PATH   = os.environ.get("QOC_ENC_PATH",   os.path.join(ROOT, "qoc.enc"))
HASH_PATH  = os.environ.get("QOC_HASH_PATH",  os.path.join(ROOT, "qoc.hash"))
# Per-RS carry-forward store (encrypted). Lets a partial update (e.g. an RS on
# leave) keep each RS's last value instead of dropping it. Reset on a new MOC.
STORE_PATH = os.environ.get("QOC_STORE_PATH", os.path.join(ROOT, "qoc_store.enc"))
# Closed-month archive (encrypted): on MOC rollover the just-closed board is
# saved here so the app can still show past months. Keeps the last 12.
ARCHIVE_PATH = os.environ.get("QOC_ARCHIVE_PATH", os.path.join(ROOT, "qoc_archive.enc"))

RS_NAMES = {"10C253": "Dhruva Enterprise", "101458": "Om Agencies", "10C711": "Confiance",
            "10C676": "Monolistic", "134083": "Khemani"}
RS_ORDER = ["10C253", "101458", "10C711", "10C676", "134083"]   # preferred display order for known RS

def rs_name(code):
    # Known RS -> friendly name; any new RS shows by its code until you add it above.
    return RS_NAMES.get(code, code)

def rs_order_from_files(files):
    # RS list built from whatever QOC files arrived: known RS first, then any new codes.
    codes = {c for (c, _plg) in files}
    known = [c for c in RS_ORDER if c in codes]
    extra = sorted(c for c in codes if c not in RS_ORDER)
    return known + extra
# Summary parameter -> (block key, display name, kind)
BLOCKS = [
    ("Sales",                 "sales",     "Sales",                    "money"),
    ("Sales - MD",            "sales_md",  "Sales - MD",               "money"),
    ("Total Assortment(TA)",  "ta",        "Total Assortment (TA)",    "count"),
    ("MD-Total Assortment",   "md_ta",     "MD-Total Assortment",      "count"),
    ("Launch Packs (IQ)",     "launch_iq", "Launch Packs (IQ)",        "count"),
]
ECO_PARAM, S2B_PARAM = "ECO", "Schedule to Billing(S2B)"

def pfind(d, base):
    # Match a parameter by its base name, tolerating suffixes like "(With N-2 MOC Return)".
    if base in d: return d[base]
    for k in d:
        if k.startswith(base + "("): return d[k]
    return None

def pct(a, t):
    return round(a / t * 100, 1) if t else 0.0

# ---------------- Option B: read QOC .xlsx files ----------------
def summary_totals(xbytes):
    """Return {param: (tgt, ach)} for the 'Total' Wini channel, plus detected PLG."""
    wb = openpyxl.load_workbook(io.BytesIO(xbytes), data_only=True)
    s = wb["TSO QOC Summary"]
    out = {}
    for i in range(2, s.max_row + 1):
        p = s.cell(i, 2).value; ch = s.cell(i, 3).value
        if p is None: continue
        if str(ch).strip() == "Total":
            out[str(p).strip()] = (s.cell(i, 4).value or 0, s.cell(i, 5).value or 0)
    # detect PP vs D+F+NUTS from the TA Detail PLG column
    plg = "DFN"
    try:
        ta = wb["TA Detail"]
        vals = {str(ta.cell(i, 5).value).strip().upper() for i in range(2, min(ta.max_row, 80) + 1) if ta.cell(i, 5).value}
        if "PP" in vals and not (vals & {"DETS", "FNB", "HFD", "DF + NUTS"}): plg = "PP"
    except Exception:
        pass
    return out, plg

def compute_from_files(files):
    """files: dict {(rs_code, 'PP'|'DFN'): summary_dict}"""
    def val(code, plg, param):
        d = files.get((code, plg))
        if not d: return (0.0, 0.0)
        hit = pfind(d, param)
        if not hit: return (0.0, 0.0)
        t, a = hit; return (float(t or 0), float(a or 0))
    order = rs_order_from_files(files)
    blocks = []
    for param, key, name, kind in BLOCKS:
        rows = []
        for code in order:
            ppt, ppa = val(code, "PP", param); dft, dfa = val(code, "DFN", param)
            tt, ta_ = ppt + dft, ppa + dfa
            rows.append(dict(rs=rs_name(code),
                pp_t=round(ppt), pp_a=round(ppa), pp_p=pct(ppa, ppt),
                df_t=round(dft), df_a=round(dfa), df_p=pct(dfa, dft),
                t_t=round(tt),  t_a=round(ta_), t_p=pct(ta_, tt)))
        tot = dict(rs="GRAND TOTAL")
        for k in ("pp_t","pp_a","df_t","df_a","t_t","t_a"):
            tot[k] = sum(r[k] for r in rows)
        tot["pp_p"]=pct(tot["pp_a"],tot["pp_t"]); tot["df_p"]=pct(tot["df_a"],tot["df_t"]); tot["t_p"]=pct(tot["t_a"],tot["t_t"])
        blocks.append(dict(key=key, name=name, kind=kind, rows=rows, total=tot))
    # ECO & S2B (RS-level; identical across a RS's two files)
    erows = []
    for code in order:
        d = files.get((code, "PP")) or files.get((code, "DFN")) or {}
        et, ea = pfind(d, ECO_PARAM) or (0, 0); st, sa = pfind(d, S2B_PARAM) or (0, 0)
        et, ea, st, sa = float(et or 0), float(ea or 0), float(st or 0), float(sa or 0)
        erows.append(dict(rs=rs_name(code), eco_t=round(et), eco_a=round(ea), eco_p=pct(ea, et),
                          s2b_t=round(st), s2b_a=round(sa), s2b_p=pct(sa, st)))
    etot = dict(rs="GRAND TOTAL")
    for k in ("eco_t","eco_a","s2b_t","s2b_a"): etot[k]=sum(r[k] for r in erows)
    etot["eco_p"]=pct(etot["eco_a"],etot["eco_t"]); etot["s2b_p"]=pct(etot["s2b_a"],etot["s2b_t"])
    return {"blocks": blocks, "eco_s2b": {"rows": erows, "total": etot}}

def gather_files_from_dir(d):
    files = {}
    for f in sorted(glob.glob(os.path.join(d, "*.xlsx"))):
        m = re.search(r"LeverEDGE_([0-9A-Za-z]+)_", os.path.basename(f))
        if not m: continue
        code = m.group(1)
        summ, plg = summary_totals(open(f, "rb").read())
        files[(code, plg)] = summ
    return files

def gather_files_from_gmail(M, days=20):
    since = (datetime.date.today() - datetime.timedelta(days=days)).strftime("%d-%b-%Y")
    typ, data = M.uid("SEARCH", None, f'(SINCE {since})')
    uids = data[0].split() if typ == "OK" else []
    files = {}; seen = {}
    for uid in reversed(uids):  # newest first
        typ, data = M.uid("FETCH", uid, "(RFC822)")
        if typ != "OK" or not data or not data[0]: continue
        msg = email.message_from_bytes(data[0][1])
        for part in msg.walk():
            fn = part.get_filename() or ""
            if fn.lower().endswith(".xlsx") and "tsoqoc" in fn.lower():
                m = re.search(r"LeverEDGE_([0-9A-Za-z]+)_", fn)
                if not m: continue
                code = m.group(1)
                payload = part.get_payload(decode=True)
                if not payload: continue
                try: summ, plg = summary_totals(payload)
                except Exception: continue
                if (code, plg) in files: continue  # keep newest
                files[(code, plg)] = summ
    return files

# ---------------- Option A: parse the daily report mail ----------------
def _num(s):
    s = re.sub(r"[*₹%,\s]", "", s or "")
    if s in ("", "-", "–"): return 0.0
    try: return float(s)
    except Exception: return 0.0

def html_to_pipes(html):
    import html as _h
    s = html
    s = re.sub(r"(?is)<br\\s*/?>", "\n", s)
    s = re.sub(r"(?i)</t[dh]>", " | ", s)
    s = re.sub(r"(?i)<tr[^>]*>", "\n| ", s)
    s = re.sub(r"(?i)</(h1|h2|h3|h4|p|div|table)>", "\n", s)
    s = re.sub(r"(?s)<[^>]+>", "", s)
    s = _h.unescape(s)
    s = re.sub(r"[ \t]+", " ", s)
    return s

def compute_from_report(body):
    rskey = {"Dhruva Enterprise": "10C253", "Om Agencies": "101458", "Confiance": "10C711"}
    def grab(rows, label):
        for ln in rows:
            if re.match(r"\s*\|\s*\*?" + re.escape(label), ln):
                return [c.strip() for c in ln.strip().strip("|").split("|")]
        return None
    hdr_map = [("Sales - MD","sales_md"),("Sales","sales"),("MD-Total Assortment","md_ta"),
               ("Total Assortment","ta"),("Launch Packs (IQ)","launch_iq")]
    lines = body.splitlines()
    # split into sections by block header lines
    secs = {}
    cur = None
    for ln in lines:
        t = ln.strip()
        for lbl, key in hdr_map:
            if t == lbl or t.startswith(lbl + " "):
                cur = key; secs[key] = []; break
        else:
            if "ECO" in t and ("S2B" in t or "S2D" in t): cur = "eco_s2b"; secs[cur] = []
        if cur and ln.lstrip().startswith("|"):
            secs.setdefault(cur, []).append(ln)
    blocks = []
    name_kind = {"sales":("Sales","money"),"sales_md":("Sales - MD","money"),
                 "ta":("Total Assortment (TA)","count"),"md_ta":("MD-Total Assortment","count"),
                 "launch_iq":("Launch Packs (IQ)","count")}
    for key in ["sales","sales_md","ta","md_ta","launch_iq"]:
        rows = []
        for code in RS_ORDER:
            cells = grab(secs.get(key, []), RS_NAMES[code])
            if not cells or len(cells) < 10:
                nums = [0]*9
            else:
                nums = [_num(c) for c in cells[1:10]]
            ppt,ppa,_,dft,dfa,_,tt,ta_,_ = nums
            rows.append(dict(rs=RS_NAMES[code], pp_t=round(ppt),pp_a=round(ppa),pp_p=pct(ppa,ppt),
                df_t=round(dft),df_a=round(dfa),df_p=pct(dfa,dft),
                t_t=round(tt),t_a=round(ta_),t_p=pct(ta_,tt)))
        tot=dict(rs="GRAND TOTAL")
        for k in ("pp_t","pp_a","df_t","df_a","t_t","t_a"): tot[k]=sum(r[k] for r in rows)
        tot["pp_p"]=pct(tot["pp_a"],tot["pp_t"]); tot["df_p"]=pct(tot["df_a"],tot["df_t"]); tot["t_p"]=pct(tot["t_a"],tot["t_t"])
        nm,kd=name_kind[key]; blocks.append(dict(key=key,name=nm,kind=kd,rows=rows,total=tot))
    erows=[]
    for code in RS_ORDER:
        cells = grab(secs.get("eco_s2b", []), RS_NAMES[code])
        nums = [_num(c) for c in cells[1:7]] if cells and len(cells)>=7 else [0]*6
        et,ea,_,st,sa,_ = nums
        erows.append(dict(rs=RS_NAMES[code],eco_t=round(et),eco_a=round(ea),eco_p=pct(ea,et),
            s2b_t=round(st),s2b_a=round(sa),s2b_p=pct(sa,st)))
    etot=dict(rs="GRAND TOTAL")
    for k in ("eco_t","eco_a","s2b_t","s2b_a"): etot[k]=sum(r[k] for r in erows)
    etot["eco_p"]=pct(etot["eco_a"],etot["eco_t"]); etot["s2b_p"]=pct(etot["s2b_a"],etot["s2b_t"])
    return {"blocks":blocks,"eco_s2b":{"rows":erows,"total":etot}}

def fetch_report_from_gmail(M, days=20):
    since = (datetime.date.today() - datetime.timedelta(days=days)).strftime("%d-%b-%Y")
    typ, data = M.uid("SEARCH", None, f'(SINCE {since} SUBJECT "HUL Daily Report")')
    uids = data[0].split() if typ == "OK" else []
    for uid in reversed(uids):
        typ, data = M.uid("FETCH", uid, "(RFC822)")
        if typ != "OK" or not data or not data[0]: continue
        msg = email.message_from_bytes(data[0][1])
        mdate = msg.get("Date", ""); plain = ""; html = ""
        for part in msg.walk():
            ct = part.get_content_type()
            if ct == "text/plain" and not plain:
                plain = part.get_payload(decode=True).decode("utf-8", "ignore")
            elif ct == "text/html" and not html:
                html = part.get_payload(decode=True).decode("utf-8", "ignore")
        body = plain if ("| *" in plain or "Sales" in plain and "|" in plain) else (html_to_pipes(html) if html else plain)
        if body: return body, mdate
    return None, ""

def moc_now():
    today = datetime.date.today()
    mm = today.month if today.day < 23 else (today.month % 12) + 1
    yy = today.year + (1 if (today.day >= 23 and today.month == 12) else 0)
    return datetime.date(yy, mm, 1).strftime("%b %Y")

def encrypt(plaintext, password, iters=150000):
    salt=os.urandom(16); iv=os.urandom(12)
    key=PBKDF2HMAC(algorithm=hashes.SHA256(), length=32, salt=salt, iterations=iters).derive(password.encode())
    ct=AESGCM(key).encrypt(iv, plaintext.encode(), None)
    b64=lambda b: base64.b64encode(b).decode()
    return {"v":1,"kdf":"PBKDF2-SHA256","iter":iters,"salt":b64(salt),"iv":b64(iv),"ct":b64(ct)}

def decrypt(enc, password):
    d=lambda s: base64.b64decode(s)
    key=PBKDF2HMAC(algorithm=hashes.SHA256(), length=32, salt=d(enc["salt"]), iterations=int(enc["iter"])).derive(password.encode())
    return AESGCM(key).decrypt(d(enc["iv"]), d(enc["ct"]), None).decode()

def load_store(password):
    """Prior per-RS store: {moc, files:{'code|plg':{param:[t,a]}}, meta:{code:{date}}}."""
    try:
        enc = json.load(open(STORE_PATH)); return json.loads(decrypt(enc, password))
    except Exception:
        return {"moc": "", "files": {}, "meta": {}}

def save_store(store, password):
    open(STORE_PATH, "w").write(json.dumps(encrypt(json.dumps(store, ensure_ascii=False), password)))

def load_archive(password):
    try:
        return json.loads(decrypt(json.load(open(ARCHIVE_PATH)), password))
    except Exception:
        return {"months": {}}

def save_archive(arch, password):
    open(ARCHIVE_PATH, "w").write(json.dumps(encrypt(json.dumps(arch, ensure_ascii=False), password)))

def _moc_key(lbl):
    try: return datetime.datetime.strptime(lbl, "%b %Y")
    except Exception: return datetime.datetime.min

def archive_closed_month(closed_moc, password):
    """Save the current (about-to-be-replaced) board under the closing month."""
    if not closed_moc or not os.path.exists(ENC_PATH):
        return
    try:
        closed = json.loads(decrypt(json.load(open(ENC_PATH)), password))
    except Exception:
        return
    arch = load_archive(password); months = arch.setdefault("months", {})
    months[closed_moc] = closed
    for old in sorted(months, key=_moc_key)[:-12]:   # keep newest 12
        months.pop(old, None)
    save_archive(arch, password)

def main():
    key = os.environ.get("DATA_KEY", "")
    ist = datetime.timezone(datetime.timedelta(hours=5, minutes=30))
    source = ""; data = None; mdate = ""; rs_status = None; store = None
    new_files = None; report_body = None

    if os.environ.get("QOC_LOCAL_DIR"):
        new_files = gather_files_from_dir(os.environ["QOC_LOCAL_DIR"]); source = "QOC files (local)"
    elif os.environ.get("QOC_REPORT_FILE"):
        report_body = open(os.environ["QOC_REPORT_FILE"], encoding="utf-8").read(); source = "daily report (local)"
    else:
        M = imaplib.IMAP4_SSL("imap.gmail.com"); M.login(os.environ["GMAIL_USER"], os.environ["GMAIL_APP_PASSWORD"])
        try: M.select('"[Gmail]/All Mail"')
        except Exception: M.select("INBOX")
        new_files = gather_files_from_gmail(M)
        # Daily-report fallback only when there are no files AND no stored data for this MOC
        probe = load_store(key)
        has_stored = (probe.get("moc") == moc_now() and probe.get("files"))
        if not new_files and not has_stored:
            report_body, mdate = fetch_report_from_gmail(M)
            if report_body: source = "daily report mail"
        M.logout()

    if report_body is not None and not new_files:
        data = compute_from_report(report_body)
    elif new_files is not None:
        # ---- per-RS carry-forward merge: update the RS that arrived, keep the rest ----
        store = load_store(key)
        cur = moc_now()
        if store.get("moc") != cur:            # new MOC -> archive the closed month, then start fresh
            archive_closed_month(store.get("moc"), key)
            store = {"moc": cur, "files": {}, "meta": {}}
        today = datetime.datetime.now(ist).strftime("%d %b")
        updated = set()
        for (code, plg), summ in new_files.items():
            store["files"][f"{code}|{plg}"] = summ
            store["meta"].setdefault(code, {})["date"] = today
            updated.add(code)
        if store["files"]:
            merged = {}
            for k, v in store["files"].items():
                c, plg = k.split("|"); merged[(c, plg)] = v
            data = compute_from_files(merged)
            order = rs_order_from_files(merged)
            rs_status = [{"rs": rs_name(c), "code": c,
                          "date": store["meta"].get(c, {}).get("date", ""),
                          "fresh": c in updated} for c in order]
            if not source: source = "QOC files"

    if not data:
        print("No QOC input found (no files, no report mail)."); return

    # Hash the numbers only (ignore volatile rs_status), so unchanged data doesn't churn
    data_hash = hashlib.sha256(json.dumps(data, sort_keys=True).encode()).hexdigest()
    old_hash = open(HASH_PATH).read().strip() if os.path.exists(HASH_PATH) else ""
    if data_hash == old_hash:
        print("No change in QOC data — skipping."); return

    out = dict(data)
    if rs_status is not None: out["rs_status"] = rs_status
    payload = {"updated_at": datetime.datetime.now(ist).strftime("%d %b %Y, %I:%M %p IST"),
               "ts": int(datetime.datetime.now(datetime.timezone.utc).timestamp() * 1000),
               "mail_date": mdate, "source": source, "moc": moc_now(), **out}
    enc = encrypt(json.dumps(payload, ensure_ascii=False), key)
    open(ENC_PATH, "w").write(json.dumps(enc)); open(HASH_PATH, "w").write(data_hash)
    if store is not None: save_store(store, key)
    gt = data["blocks"][0]["total"]
    extra = ""
    if rs_status is not None:
        fresh = [s["rs"].split()[0] for s in rs_status if s["fresh"]]
        carried = [s["rs"].split()[0] for s in rs_status if not s["fresh"]]
        extra = f" | fresh: {', '.join(fresh) or '-'}; carried: {', '.join(carried) or '-'}"
    print(f"Updated QOC ({source}) — Sales RS-Total {gt['t_p']}% (tgt {gt['t_t']}, ach {gt['t_a']}){extra}")

if __name__ == "__main__":
    main()
