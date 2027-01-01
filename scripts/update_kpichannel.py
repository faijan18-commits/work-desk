#!/usr/bin/env python3
"""
My Work Desk — KPI channel data (PSP visibility + H&B V Score + Channel WOA) updater.

Reads THREE LeverEDGE reports emailed to faijan.labs and writes one encrypted feed:
  kpichannel.enc -> per RS:
     psp    : {osa, sos, asset, promo, score, outlets}   (PSP Tracker .xlsb)
     vscore : {plan, precomp, pct, outlets}               (H&B V Score .xlsx, large)
     woa    : {target_outlets, achieved, pct}             (HB Channel Update .xlsx)

Per-RS + per-metric CARRY-FORWARD: a metric whose source file isn't present this run
keeps its last value, so a routine build never wipes a metric.

Env: GMAIL_USER, GMAIL_APP_PASSWORD, DATA_KEY, (optional) MOC_LABEL
"""
import os, io, re, json, base64, hashlib, datetime, email, imaplib, tempfile
import openpyxl
from pyxlsb import open_workbook as open_xlsb
from cryptography.hazmat.primitives.kdf.pbkdf2 import PBKDF2HMAC
from cryptography.hazmat.primitives import hashes
from cryptography.hazmat.primitives.ciphers.aead import AESGCM

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
KC_ENC = os.environ.get("KC_ENC_PATH", os.path.join(ROOT, "kpichannel.enc"))

RS_NAMES = {"10C253": "Dhruva", "101458": "Om", "10C711": "Confiance"}
RS_ORDER = ["10C253", "101458", "10C711"]
MY = set(RS_NAMES)

def encrypt(plaintext, password, iters=150000):
    salt=os.urandom(16); iv=os.urandom(12)
    key=PBKDF2HMAC(algorithm=hashes.SHA256(), length=32, salt=salt, iterations=iters).derive(password.encode())
    ct=AESGCM(key).encrypt(iv, plaintext.encode(), None)
    b=lambda x: base64.b64encode(x).decode()
    return {"v":1,"kdf":"PBKDF2-SHA256","iter":iters,"salt":b(salt),"iv":b(iv),"ct":b(ct)}

def decrypt(enc, password):
    d=lambda s: base64.b64decode(s)
    key=PBKDF2HMAC(algorithm=hashes.SHA256(), length=32, salt=d(enc["salt"]), iterations=int(enc["iter"])).derive(password.encode())
    return AESGCM(key).decrypt(d(enc["iv"]), d(enc["ct"]), None).decode()

def norm(x):
    if x is None: return ""
    s=str(x).strip()
    return s[:-2] if s.endswith(".0") else s

def _num(v):
    return v if isinstance(v,(int,float)) else None

# ---------------- PSP Tracker (.xlsb) ----------------
def parse_psp(xb):
    cols=["OSA_Tgt","OSA_Ach","SOS_tgt","SOS_Ach","Asset_Tgt","Asset_Ach","Promo_Tgt","Promo_Ach"]
    agg={rc:{c:0.0 for c in cols} for rc in MY}; outl={rc:set() for rc in MY}
    with tempfile.NamedTemporaryFile(suffix=".xlsb", delete=False) as tf:
        tf.write(xb); path=tf.name
    try:
        with open_xlsb(path) as wb:
            with wb.get_sheet("BASE") as s:
                hdr=None
                for i,row in enumerate(s.rows()):
                    vals=[c.v for c in row]
                    if i==0:
                        hdr={h:j for j,h in enumerate(vals)}; continue
                    rcj=hdr.get("rs_code")
                    rc=norm(vals[rcj]) if (rcj is not None and rcj<len(vals)) else ""
                    if rc not in MY: continue
                    for c in cols:
                        j=hdr.get(c)
                        if j is not None and j<len(vals):
                            v=_num(vals[j])
                            if v is not None: agg[rc][c]+=v
                    oc=hdr.get("outlet_code")
                    if oc is not None and oc<len(vals): outl[rc].add(norm(vals[oc]))
    finally:
        try: os.unlink(path)
        except Exception: pass
    res={}
    for rc in MY:
        a=agg[rc]
        pct=lambda t,c: (round(100*a[c]/a[t],1) if a[t] else None)
        osa=pct("OSA_Tgt","OSA_Ach"); sos=pct("SOS_tgt","SOS_Ach")
        ast=pct("Asset_Tgt","Asset_Ach"); pro=pct("Promo_Tgt","Promo_Ach")
        comps=[x for x in (osa,sos,ast,pro) if x is not None]
        score=round(sum(comps)/len(comps),1) if comps else None
        if comps or outl[rc]:
            res[rc]={"osa":osa,"sos":sos,"asset":ast,"promo":pro,"score":score,"outlets":len(outl[rc])}
    return res

# ---------------- HB Channel Update (.xlsx) -> WOA ----------------
def parse_channel(xb):
    wb=openpyxl.load_workbook(io.BytesIO(xb), read_only=True, data_only=True)
    tot={rc:0 for rc in MY}; ach={rc:0 for rc in MY}
    def do(sheet, hdr_row):
        if sheet not in wb.sheetnames: return
        ws=wb[sheet]
        try: ws.reset_dimensions()
        except Exception: pass
        hdr=None
        for i,row in enumerate(ws.iter_rows(values_only=True)):
            r=list(row)
            if i==hdr_row:
                hdr={}
                for j,c in enumerate(r):
                    if c is not None: hdr[str(c).strip()]=j
                continue
            if hdr is None: continue
            rccol=hdr.get("RS  Code", hdr.get("RS Code", hdr.get("rs code")))
            ptcol=hdr.get("prog_type"); ttcol=hdr.get("Total Target"); tacol=hdr.get("Total Ach")
            if rccol is None or ttcol is None: continue
            rc=norm(r[rccol]) if rccol<len(r) else ""
            if rc not in MY: continue
            pt=str(r[ptcol]).strip().lower() if (ptcol is not None and ptcol<len(r) and r[ptcol] is not None) else ""
            if "tgt" not in pt and "target" not in pt: continue
            tt=_num(r[ttcol]) if ttcol<len(r) else None
            ta=_num(r[tacol]) if (tacol is not None and tacol<len(r)) else None
            if tt is None or tt<=0: continue
            tot[rc]+=1
            if ta is not None and ta>=tt: ach[rc]+=1
    do("Base Pharma Retail",2); do("WS Base Working",0)
    wb.close()
    res={}
    for rc in MY:
        if tot[rc]>0:
            res[rc]={"target_outlets":tot[rc],"achieved":ach[rc],"pct":round(100*ach[rc]/tot[rc],1)}
    return res

# ---------------- H&B V Score (.xlsx, large) ----------------
def parse_vscore(xb):
    wb=openpyxl.load_workbook(io.BytesIO(xb), read_only=True, data_only=True)
    if "Base" not in wb.sheetnames: wb.close(); return {}
    ws=wb["Base"]
    try: ws.reset_dimensions()
    except Exception: pass
    hdr=None; agg={rc:[0.0,0.0] for rc in MY}; outl={rc:set() for rc in MY}
    for row in ws.iter_rows(values_only=True):
        r=list(row)
        if hdr is None:
            names=[str(c).strip() for c in r if c is not None]
            if "rs_code" in names:
                hdr={str(c).strip():j for j,c in enumerate(r) if c is not None}
            continue
        rcj=hdr.get("rs_code")
        rc=norm(r[rcj]) if (rcj is not None and rcj<len(r)) else ""
        if rc not in MY: continue
        pvj=hdr.get("plan_visit"); pcj=hdr.get("pre_compliance_visit")
        pv=_num(r[pvj]) if (pvj is not None and pvj<len(r)) else None
        pc=_num(r[pcj]) if (pcj is not None and pcj<len(r)) else None
        if pv is not None: agg[rc][0]+=pv
        if pc is not None: agg[rc][1]+=pc
        oc=hdr.get("outlet_code")
        if oc is not None and oc<len(r): outl[rc].add(norm(r[oc]))
    wb.close()
    res={}
    for rc in MY:
        pv,pc=agg[rc]
        if pv>0:
            res[rc]={"plan":int(pv),"precomp":int(pc),"pct":round(100*pc/pv,1),"outlets":len(outl[rc])}
    return res

# ---------------- Gmail gather ----------------
def classify(fn):
    low=fn.lower()
    if "psp" in low: return "psp"
    if "channel" in low: return "channel"
    if "v_score" in low or "vscore" in low or "v score" in low: return "vscore"
    return None

def gather(M, days=45):
    since=(datetime.date.today()-datetime.timedelta(days=days)).strftime("%d-%b-%Y")
    crit='(SINCE %s (OR SUBJECT "PSP" (OR SUBJECT "Channel" (OR SUBJECT "V Score" (OR SUBJECT "VScore" SUBJECT "KPI")))))' % since
    typ,data=M.uid("SEARCH",None,crit)
    uids=data[0].split() if (typ=="OK" and data and data[0]) else []
    if not uids:
        typ,data=M.uid("SEARCH",None,f'(SINCE {since})'); uids=data[0].split() if typ=="OK" else []
    found={}
    for uid in reversed(uids):
        typ,data=M.uid("FETCH",uid,"(RFC822)")
        if typ!="OK" or not data or not data[0]: continue
        msg=email.message_from_bytes(data[0][1])
        for part in msg.walk():
            fn=(part.get_filename() or ""); low=fn.lower()
            if not (low.endswith(".xlsx") or low.endswith(".xlsb")): continue
            kind=classify(fn)
            if not kind or kind in found: continue
            pl=part.get_payload(decode=True)
            if pl: found[kind]=pl
    return found

def _load_prev(path, key):
    try: return json.loads(decrypt(json.load(open(path)), key))
    except Exception: return {"rs":{}}

def _assemble(prev, psp_res, ch_res, v_res):
    """Merge fresh metrics over previous, per-RS per-metric carry-forward."""
    prev_rs=prev.get("rs",{})
    rs_map={}
    for rc in RS_NAMES:
        p=prev_rs.get(rc,{})
        obj={"name":RS_NAMES[rc],
             "psp":    psp_res.get(rc, p.get("psp")),
             "vscore": v_res.get(rc,  p.get("vscore")),
             "woa":    ch_res.get(rc, p.get("woa"))}
        if obj["psp"] or obj["vscore"] or obj["woa"]:
            rs_map[rc]=obj
    return rs_map

def main():
    key=os.environ.get("DATA_KEY","")
    prev=_load_prev(KC_ENC, key)
    found={}
    # Drive (primary source) — read the shared Drive folder first
    try:
        import cloud_input
        for fn, data in cloud_input.drive_files():
            low=fn.lower()
            if not (low.endswith(".xlsx") or low.endswith(".xlsb")): continue
            kind=classify(fn)
            if kind and kind not in found: found[kind]=data
    except Exception as ex:
        print("  ! drive:", ex)
    # Gmail (fallback) — fill any kind not already found in Drive
    try:
        M=imaplib.IMAP4_SSL("imap.gmail.com"); M.login(os.environ["GMAIL_USER"], os.environ["GMAIL_APP_PASSWORD"])
        try: M.select('"[Gmail]/All Mail"')
        except Exception: M.select("INBOX")
        for k,v in gather(M).items(): found.setdefault(k,v)
        M.logout()
    except Exception as ex:
        print("  ! gmail:", ex)

    psp_res=parse_psp(found["psp"])        if "psp" in found      else {}
    ch_res =parse_channel(found["channel"]) if "channel" in found  else {}
    v_res  =parse_vscore(found["vscore"])   if "vscore" in found   else {}

    rs_map=_assemble(prev, psp_res, ch_res, v_res)
    if not rs_map:
        print("No KPI channel data (no fresh mail, no prior store)."); return

    moc=os.environ.get("MOC_LABEL","Jan 2027")
    ist=datetime.timezone(datetime.timedelta(hours=5,minutes=30))
    order=[c for c in RS_ORDER if c in rs_map]+[c for c in rs_map if c not in RS_ORDER]
    payload={"moc":moc,
             "updated_at":datetime.datetime.now(ist).strftime("%Y-%m-%d"),
             "synced":"synced "+datetime.datetime.now(ist).strftime("%d %b %Y, %I:%M %p IST"),
             "ts":int(datetime.datetime.now(datetime.timezone.utc).timestamp()*1000),
             "order":order,"rs":rs_map}
    h=hashlib.sha256(json.dumps(rs_map, sort_keys=True, default=str).encode()).hexdigest()
    if h==prev.get("_hash",""):
        print("KPI channel: no change."); return
    payload["_hash"]=h
    open(KC_ENC,"w").write(json.dumps(encrypt(json.dumps(payload,ensure_ascii=False), key)))
    fresh=[k for k in ("psp","channel","vscore") if k in found]
    print(f"KPI channel: written ({len(rs_map)} RS; fresh: {','.join(fresh) or '-'})")

if __name__=="__main__": main()
