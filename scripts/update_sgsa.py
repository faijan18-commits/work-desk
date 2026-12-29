#!/usr/bin/env python3
"""
My Work Desk — SGSA FF updater (runs in GitHub Actions, cloud only).
Reads the latest "Secondary Tracker" .xlsb from faijan.labs Gmail (forwarded
from Outlook by Power Automate), computes the 3 SGSA tables, encrypts them
with DATA_KEY, and writes sgsa.enc + sgsa.hash to the repo root.

Env vars:
  GMAIL_USER, GMAIL_APP_PASSWORD  -> Gmail IMAP login (app password)
  DATA_KEY                        -> password that locks/unlocks the data
  SGSA_LOCAL_FILE (optional)      -> a local .xlsb path; skips IMAP (for testing)
"""
import os, sys, io, json, base64, hashlib, datetime, email, imaplib, re
import pandas as pd, numpy as np
from cryptography.hazmat.primitives.kdf.pbkdf2 import PBKDF2HMAC
from cryptography.hazmat.primitives import hashes
from cryptography.hazmat.primitives.ciphers.aead import AESGCM

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ENC_PATH  = os.path.join(ROOT, "sgsa.enc")
HASH_PATH = os.path.join(ROOT, "sgsa.hash")

# ---------------- fetch latest Secondary Tracker .xlsb PER MOC ----------------
def fetch_all_mocs_from_gmail():
    user = os.environ["GMAIL_USER"]; pw = os.environ["GMAIL_APP_PASSWORD"]
    M = imaplib.IMAP4_SSL("imap.gmail.com")
    M.login(user, pw)
    M.select("INBOX")
    uids = []
    try:  # Gmail-specific powerful search
        typ, data = M.uid("SEARCH", None, "X-GM-RAW",
                          '"has:attachment filename:xlsb (Secondary_Tracker OR \\"Secondary Update\\" OR \\"Secondary Tracker\\")"')
        if typ == "OK":
            uids = data[0].split()
    except Exception as e:
        print("X-GM-RAW search failed, falling back:", e)
    if not uids:  # fallback: recent messages, filter in code
        since = (datetime.date.today() - datetime.timedelta(days=25)).strftime("%d-%b-%Y")
        typ, data = M.uid("SEARCH", None, f'(SINCE {since})')
        uids = data[0].split() if typ == "OK" else []
    found = {}   # MOC label -> (payload, fn, mdate); keep the newest mail per MOC
    for uid in reversed(uids):  # newest first
        typ, data = M.uid("FETCH", uid, "(RFC822)")
        if typ != "OK" or not data or not data[0]:
            continue
        msg = email.message_from_bytes(data[0][1])
        mdate = msg.get("Date", "")
        for part in msg.walk():
            fn = part.get_filename()
            if fn and fn.lower().endswith(".xlsb") and "secondary" in fn.lower():
                label = moc_from_name(fn) or "Unknown"
                if label in found:
                    continue  # already have a newer file for this MOC
                payload = part.get_payload(decode=True)
                if payload:
                    found[label] = (payload, fn, mdate)
    M.logout()
    if not found:
        raise RuntimeError("No Secondary Tracker .xlsb found in faijan.labs inbox.")
    return found

# ---------------- compute the 3 SGSA tables ----------------
def compute(xlsb_bytes):
    df = pd.read_excel(io.BytesIO(xlsb_bytes), sheet_name="RS BASE ", engine="pyxlsb", header=0)
    df.columns = [str(c).strip() for c in df.columns]
    # Older trackers (early-2026) lack Channel / primary columns — tolerate them.
    if "Channel" not in df.columns: df["Channel"] = "DC"
    if "Basepack Plg" not in df.columns: df["Basepack Plg"] = ""
    for c in ["PRI TGT","PRI ACH","SEC TGT","SEC ACH","Yest Ach"]:
        df[c] = pd.to_numeric(df[c], errors="coerce").fillna(0.0) if c in df.columns else 0.0
    for c in ["Area","Channel","Basepack Plg","Emp Name"]:
        df[c] = df[c].astype(str).str.strip()
    sg = df[(df["Area"].str.upper()=="SGSA") & (df["Emp Name"]!="") & (df["Emp Name"].str.lower()!="nan")].copy()
    sg["grp"] = np.where(sg["Basepack Plg"].str.upper()=="PP", "PP", "D+F+NUTS")
    isofm = sg["Channel"].astype(str).str.upper().eq("OFM")  # "NON OFM"/"DC"/blank all = DC side

    pct = lambda a,t: round(a/t*100,1) if t else 0.0
    def agg(d):
        return dict(pri_tgt=round(float(d["PRI TGT"].sum()),1), pri_ach=round(float(d["PRI ACH"].sum()),1),
                    sec_tgt=round(float(d["SEC TGT"].sum()),1), sec_ach=round(float(d["SEC ACH"].sum()),1),
                    yest=round(float(d["Yest Ach"].sum()),1))
    def row(a):
        a["pri_pct"]=pct(a["pri_ach"],a["pri_tgt"]); a["sec_pct"]=pct(a["sec_ach"],a["sec_tgt"])
        a["yest_pct"]=pct(a["yest"],a["sec_tgt"]); return a

    tables = {}
    for key, g in [("dc_dfn","D+F+NUTS"), ("dc_pp","PP")]:
        sub = sg[(~isofm) & (sg["grp"]==g)]
        rows = []
        for e, d in sub.groupby("Emp Name"):
            r = row({**agg(d), "emp": e})
            rs = [row({**agg(rd), "rs": str(rn).strip()}) for rn, rd in d.groupby("RS Name")]
            rs.sort(key=lambda z: -z["sec_tgt"]); r["rs"] = rs
            rows.append(r)
        rows.sort(key=lambda r: -r["sec_tgt"])
        tables[key] = {"rows": rows, "total": row(agg(sub))}
    ofm = sg[isofm]; orows = []
    for e, d in sorted(ofm.groupby("Emp Name"), key=lambda kv: -kv[1]["SEC TGT"].sum()):
        for g, gd in d.groupby("grp"):
            a = row(agg(gd)); a.update(emp=e, group=g, is_tot=False)
            grs = [row({**agg(rd), "rs": str(rn).strip()}) for rn, rd in gd.groupby("RS Name")]
            grs.sort(key=lambda z: -z["sec_tgt"]); a["rs"] = grs
            orows.append(a)
        rs = [row({**agg(rd), "rs": str(rn).strip()}) for rn, rd in d.groupby("RS Name")]
        rs.sort(key=lambda z: -z["sec_tgt"])
        t = row(agg(d)); t.update(emp=e, group="Total", is_tot=True, rs=rs); orows.append(t)
    tables["ofm"] = {"rows": orows, "total": row(agg(ofm))}
    return tables

def moc_from_name(fn):
    m = re.search(r"MOC[ _]?(\d{2})[\u2019'_ ]?(\d{2,4})", fn or "")
    if m:
        mm, yy = int(m.group(1)), int(m.group(2)); yy = yy if yy >= 100 else 2000 + yy
        try:
            return datetime.date(yy, mm, 1).strftime("%b %Y")
        except Exception:
            pass
    return ""

def moc_ym(fn):
    m = re.search(r"MOC[ _]?(\d{2})[\u2019'_ ]?(\d{2,4})", fn or "")
    if m:
        _y = int(m.group(2)); return ((_y if _y >= 100 else 2000 + _y), int(m.group(1)))
    return (0, 0)

# ---------------- encrypt ----------------
def encrypt(plaintext, password, iters=150000):
    salt=os.urandom(16); iv=os.urandom(12)
    key=PBKDF2HMAC(algorithm=hashes.SHA256(), length=32, salt=salt, iterations=iters).derive(password.encode())
    ct=AESGCM(key).encrypt(iv, plaintext.encode(), None)
    b64=lambda b: base64.b64encode(b).decode()
    return {"v":1,"kdf":"PBKDF2-SHA256","iter":iters,"salt":b64(salt),"iv":b64(iv),"ct":b64(ct)}

def main():
    local = os.environ.get("SGSA_LOCAL_FILE")
    if local:
        fn = os.path.basename(local)
        files = { (moc_from_name(fn) or "Current"): (open(local,"rb").read(), fn, "") }
    else:
        files = fetch_all_mocs_from_gmail()
        # The live SGSA tab only needs the running MOC + the just-closed one.
        # Keep the 2 newest by MOC month so historical finals (forwarded for the
        # History feature) don't clutter the tab or break on old formats.
        files = dict(sorted(files.items(), key=lambda kv: moc_ym(kv[1][1]), reverse=True)[:2])

    ist = datetime.timezone(datetime.timedelta(hours=5, minutes=30))
    bymoc = {}
    for label, (xlsb, fn, mdate) in files.items():
        bymoc[label] = {"mail_date": mdate, "source_file": fn, "moc": label,
                        "ym": list(moc_ym(fn)), "tables": compute(xlsb)}

    data_hash = hashlib.sha256(json.dumps(bymoc, sort_keys=True).encode()).hexdigest()
    old_hash = open(HASH_PATH).read().strip() if os.path.exists(HASH_PATH) else ""
    if data_hash == old_hash:
        print("No change in SGSA data — skipping."); return

    order = sorted(bymoc.keys(), key=lambda L: tuple(bymoc[L]["ym"]), reverse=True)  # newest first
    # Month rollover: if the newest MOC file is the FINAL report, that MOC is closed.
    # Show it as "(final)" and put the NEXT calendar month on top as the (pending) current.
    newest_final = bool(re.search(r"final", bymoc[order[0]]["source_file"] or "", re.I))
    if newest_final:
        closed = order[0]
        ny, nm = bymoc[closed]["ym"]
        ny, nm = (ny + 1, 1) if nm == 12 else (ny, nm + 1)
        cur = datetime.date(ny, nm, 1).strftime("%b %Y")
        # Live tab shows ONLY current (pending) + the just-closed month.
        # Older months stay in History (keeps the app light).
        bymoc = {closed: bymoc[closed]}
        bymoc[cur] = {"mail_date": "", "source_file": "", "moc": cur,
                      "ym": [ny, nm], "pending": True, "tables": {}}
        moclist = [{"code": cur, "label": cur, "ym": [ny, nm], "pending": True},
                   {"code": closed, "label": closed + " (final)", "ym": bymoc[closed]["ym"]}]
    else:
        moclist = [{"code": L, "label": L + (" (final)" if i > 0 else ""), "ym": bymoc[L]["ym"]}
                   for i, L in enumerate(order)]
    payload = {"updated_at": datetime.datetime.now(ist).strftime("%d %b %Y, %I:%M %p IST"),
               "moclist": moclist, "bymoc": bymoc}
    enc = encrypt(json.dumps(payload, ensure_ascii=False), os.environ["DATA_KEY"])
    open(ENC_PATH,"w").write(json.dumps(enc))
    open(HASH_PATH,"w").write(data_hash)
    nt = bymoc[order[0]]["tables"]
    print(f"Updated SGSA — {len(order)} MOC(s): {', '.join(order)}. Newest {order[0]}: "
          f"DC D+F+NUTS {nt['dc_dfn']['total']['sec_pct']}%, DC PP {nt['dc_pp']['total']['sec_pct']}%, "
          f"OFM {nt['ofm']['total']['sec_pct']}%")

if __name__ == "__main__":
    main()
