#!/usr/bin/env python3
"""
My Work Desk — RSSM (salesman-wise BEP + ETE earning) updater.

Reads the LeverEDGE "IQ ETE BEP Earning Report" xlsx (ONE per RS) emailed to
faijan.labs, parses the two salesman-level summary sheets:
  * "BEP RSSP Level Report"  -> Total BEP Published / Ach / Earnings per salesman
  * "RSSP Level Report"      -> Total ETE Published / Ach / Earnings per salesman
joins them by Employee Code, and writes rssm.enc (encrypted with DATA_KEY).

The RS code is read from the attachment filename (e.g. LeverEDGE_10C253_...).
Per-RS CARRY-FORWARD: if a given RS has no fresh file this run, its last data is
kept, so a routine build never wipes an RS that wasn't re-sent.

A mail counts when an attachment filename ends .xlsx and contains "earning"
and ("bep" or "ete").  Env: GMAIL_USER, GMAIL_APP_PASSWORD, DATA_KEY
"""
import os, io, re, json, base64, hashlib, datetime, email, imaplib
import openpyxl
from cryptography.hazmat.primitives.kdf.pbkdf2 import PBKDF2HMAC
from cryptography.hazmat.primitives import hashes
from cryptography.hazmat.primitives.ciphers.aead import AESGCM

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ENC_PATH = os.environ.get("RSSM_ENC_PATH", os.path.join(ROOT, "rssm.enc"))

RS_NAMES = {"10C253": "Dhruva", "101458": "Om", "10C711": "Confiance", "10C676": "Monolistic"}
RS_ORDER = ["10C253", "101458", "10C676", "10C711"]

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

def num(v):
    try: return float(v)
    except (TypeError, ValueError): return 0.0

def _sheet_rows(wb, name):
    if name not in wb.sheetnames: return []
    ws=wb[name]
    try: ws.reset_dimensions()
    except Exception: pass
    return list(ws.iter_rows(values_only=True))

def _find_header(rows):
    """Return index of the header row (has 'Sr No' in col 0)."""
    for i, r in enumerate(rows):
        if r and str(r[0]).strip() == "Sr No": return i
    return -1

def _parse_summary(rows, pub_i, ach_i, earn_i, emp_i=2, name_i=1, type_i=3):
    """Parse a *RSSP Level* summary sheet -> {emp_code: {...}}. Skips footer/total rows."""
    hi=_find_header(rows)
    out={}
    if hi < 0: return out
    for r in rows[hi+1:]:
        if not r: continue
        sr=r[0]
        # data rows have a numeric Sr No; footer/total rows don't
        if not (isinstance(sr,(int,float)) or (isinstance(sr,str) and sr.strip().isdigit())): continue
        emp=str(r[emp_i]).strip() if r[emp_i] is not None else ""
        name=re.sub(r"\s*-SMN\d+\s*$","",str(r[name_i]).strip()) if r[name_i] else ""
        name=re.sub(r"\s{2,}"," ",name).strip()
        if not name: continue
        out[emp or name]={
            "nm":name,
            "ch":(str(r[type_i]).strip() if r[type_i] else ""),
            "pub":round(num(r[pub_i])), "ach":round(num(r[ach_i])), "earn":round(num(r[earn_i]),1),
        }
    return out

def parse_earning(xbytes):
    """Return (salesmen list, meta) for one RS earning file."""
    wb=openpyxl.load_workbook(io.BytesIO(xbytes), read_only=True, data_only=True)
    # meta: date + MOC ref from any summary sheet top
    date_s=""; moc=""
    for nm in wb.sheetnames:
        for r in _sheet_rows(wb, nm)[:6]:
            for c in (r or []):
                if isinstance(c,str) and re.match(r"\d{2}/\d{2}/\d{4}", c.strip()): date_s=c.strip()
        if date_s: break
    bep=_parse_summary(_sheet_rows(wb,"BEP RSSP Level Report"), 4,5,6)
    ete=_parse_summary(_sheet_rows(wb,"RSSP Level Report"), 4,5,6)
    # MOC ref lives in the detail sheets (col 'MOC Ref'); grab first
    for nm in ("BEP Earning Report","Outlet Pack Level Report"," ETE Earning Master"):
        rr=_sheet_rows(wb, nm); hi=_find_header(rr)
        if hi>=0:
            for r in rr[hi+1:]:
                if r and isinstance(r[1],str) and re.match(r"\d{1,2}/\d{4}", str(r[1]).strip()):
                    moc=str(r[1]).strip(); break
        if moc: break
    wb.close()
    emps=sorted(set(bep)|set(ete))
    sm=[]
    for e in emps:
        b=bep.get(e,{}); x=ete.get(e,{})
        nm=b.get("nm") or x.get("nm") or e
        if nm.lower()=="vacant": continue
        sm.append({"emp":e,"nm":nm,"ch":(b.get("ch") or x.get("ch") or ""),
                   "bp":b.get("pub",0),"ba":b.get("ach",0),"be":b.get("earn",0),
                   "ep":x.get("pub",0),"ea":x.get("ach",0),"ee":x.get("earn",0)})
    # sort by total earning desc
    sm.sort(key=lambda s:(s["be"]+s["ee"]), reverse=True)
    return sm, {"date":date_s,"moc":moc}

def rs_from_name(fn):
    for code in RS_NAMES:
        if code in fn: return code
    return None

def gather(M, days=45):
    """Return {rs_code: (xbytes, mail_date)} — newest earning file per RS.

    An .xlsx attachment qualifies when EITHER its filename looks like an earning
    report (has 'earning' and 'bep'/'ete') OR the email subject flags it
    (contains 'rssm', 'earning', 'bep' or 'ete').  The RS is always taken from
    the attachment filename (must contain the RS code), so several RS files can
    ride in one 'RSSM' email.
    """
    since=(datetime.date.today()-datetime.timedelta(days=days)).strftime("%d-%b-%Y")
    # Narrow to likely messages by subject so we don't fetch the whole (large) mailbox.
    crit='(SINCE %s (OR SUBJECT "RSSM" (OR SUBJECT "Earning" SUBJECT "BEP")))' % since
    typ,data=M.uid("SEARCH",None,crit)
    uids=data[0].split() if (typ=="OK" and data and data[0]) else []
    if not uids:  # fallback: broad scan if the subject narrowing found nothing
        typ,data=M.uid("SEARCH",None,f'(SINCE {since})'); uids=data[0].split() if typ=="OK" else []
    found={}
    for uid in reversed(uids):
        typ,data=M.uid("FETCH",uid,"(RFC822)")
        if typ!="OK" or not data or not data[0]: continue
        msg=email.message_from_bytes(data[0][1])
        subj=(msg.get("Subject") or "").lower()
        subj_hit=any(k in subj for k in ("rssm","earning"," bep"," ete","bep ","ete "))
        for part in msg.walk():
            fn=(part.get_filename() or "")
            low=fn.lower()
            if not low.endswith(".xlsx"): continue
            fn_hit=("earning" in low and ("bep" in low or "ete" in low))
            if not (fn_hit or subj_hit): continue
            code=rs_from_name(fn)
            if code and code not in found:
                payload=part.get_payload(decode=True)
                if payload: found[code]=(payload, msg.get("Date",""))
    return found

def main():
    key=os.environ.get("DATA_KEY","")
    # load prior payload for carry-forward
    prev={"rs":{}}
    try: prev=json.loads(decrypt(json.load(open(ENC_PATH)), key))
    except Exception: pass
    rs_map=dict(prev.get("rs",{}))

    M=imaplib.IMAP4_SSL("imap.gmail.com"); M.login(os.environ["GMAIL_USER"], os.environ["GMAIL_APP_PASSWORD"])
    try: M.select('"[Gmail]/All Mail"')
    except Exception: M.select("INBOX")
    found=gather(M); M.logout()

    fresh=[]
    for code,(xb,mdate) in found.items():
        try:
            sm, meta=parse_earning(xb)
        except Exception as ex:
            print(f"  ! {code}: parse failed ({ex})"); continue
        if not sm: continue
        rs_map[code]={"name":RS_NAMES.get(code,code),"date":meta["date"],"moc":meta["moc"],
                      "mail_date":mdate,"sm":sm}
        fresh.append(RS_NAMES.get(code,code))

    if not rs_map:
        print("No RSSM earning data (no fresh mail, no prior store)."); return

    order=[c for c in RS_ORDER if c in rs_map]+[c for c in rs_map if c not in RS_ORDER]
    # headline MOC = most recent RS moc present
    mocs=[rs_map[c].get("moc","") for c in order if rs_map[c].get("moc")]
    ist=datetime.timezone(datetime.timedelta(hours=5,minutes=30))
    payload={"updated_at":datetime.datetime.now(ist).strftime("%d %b %Y, %I:%M %p IST"),
             "ts":int(datetime.datetime.now(datetime.timezone.utc).timestamp()*1000),
             "moc":(mocs[0] if mocs else ""),"order":order,"rs":rs_map}

    data_hash=hashlib.sha256(json.dumps({c:rs_map[c]["sm"] for c in order}, sort_keys=True).encode()).hexdigest()
    old=prev.get("_hash","")
    if data_hash==old and not found:
        print("No change in RSSM — skipping."); return
    payload["_hash"]=data_hash
    open(ENC_PATH,"w").write(json.dumps(encrypt(json.dumps(payload,ensure_ascii=False),key)))
    carried=[RS_NAMES.get(c,c) for c in order if RS_NAMES.get(c,c) not in fresh]
    tot_b=sum(s["be"] for c in order for s in rs_map[c]["sm"])
    tot_e=sum(s["ee"] for c in order for s in rs_map[c]["sm"])
    print(f"Updated RSSM — {len(order)} RS, {sum(len(rs_map[c]['sm']) for c in order)} salesmen. "
          f"BEP earn \u20b9{tot_b:.0f}, ETE earn \u20b9{tot_e:.0f}. fresh: {', '.join(fresh) or '-'}; carried: {', '.join(carried) or '-'}")

if __name__=="__main__": main()
