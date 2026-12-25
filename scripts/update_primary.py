#!/usr/bin/env python3
"""
My Work Desk — Primary reports updater.
Reads the Primary Reports pivot (xlsb) emailed to faijan.labs and builds:
  - day-level primary per RS (all RS)  -> distributor x day
  - category totals (DETS/FNB/PP/...)  -> value + qty per category / cluster
Encrypts with DATA_KEY, writes primary.enc + primary.hash.

A mail counts when an attachment filename contains "primary".
Env: GMAIL_USER, GMAIL_APP_PASSWORD, DATA_KEY
"""
import os, io, re, json, base64, hashlib, datetime, email, imaplib
from pyxlsb import open_workbook
from cryptography.hazmat.primitives.kdf.pbkdf2 import PBKDF2HMAC
from cryptography.hazmat.primitives import hashes
from cryptography.hazmat.primitives.ciphers.aead import AESGCM

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ENC_PATH  = os.environ.get("PRIMARY_ENC_PATH",  os.path.join(ROOT, "primary.enc"))
HASH_PATH = os.environ.get("PRIMARY_HASH_PATH", os.path.join(ROOT, "primary.hash"))

def encrypt(plaintext, password, iters=150000):
    salt=os.urandom(16); iv=os.urandom(12)
    key=PBKDF2HMAC(algorithm=hashes.SHA256(), length=32, salt=salt, iterations=iters).derive(password.encode())
    ct=AESGCM(key).encrypt(iv, plaintext.encode(), None)
    b64=lambda b: base64.b64encode(b).decode()
    return {"v":1,"kdf":"PBKDF2-SHA256","iter":iters,"salt":b64(salt),"iv":b64(iv),"ct":b64(ct)}

def num(v): return float(v) if isinstance(v,(int,float)) else 0.0
def code_str(v):
    if isinstance(v,float) and v.is_integer(): return str(int(v))
    return str(v).strip() if v is not None else ""

def rows_of(wb, name):
    with wb.get_sheet(name) as sh:
        return [[c.v for c in row] for row in sh.rows()]

def parse_day_level(wb, sheet):
    rows=rows_of(wb, sheet)
    hidx=None
    for i,r in enumerate(rows):
        cells=[str(x).strip().lower() if x is not None else '' for x in r]
        if 'rs_code' in cells and 'rs_name' in cells: hidx=i; break
    if hidx is None: return [], []
    hdr=rows[hidx]
    # date columns: header text like " Date 20261221 Sale"
    dates=[]; dcols=[]
    for j,h in enumerate(hdr):
        if h is None: continue
        m=re.search(r'(\d{8})', str(h))
        if m and j>=5: dates.append(m.group(1)); dcols.append(j)
    out=[]; cluster=''
    for r in rows[hidx+1:]:
        if not r or len(r)<5: continue
        if r[1] in (None,'') and r[2] in (None,''): continue
        nm=str(r[2] or '')
        if 'total' in nm.lower(): continue
        if r[0] not in (None,''): cluster=str(r[0])
        days=[round(num(r[j]),2) for j in dcols]
        tot=round(sum(days),2)
        if tot==0 and not any(days):
            pass
        out.append({"cl":cluster,"code":code_str(r[1]),"name":nm,
                    "town":str(r[3] or ''),"dist":str(r[4] or ''),
                    "d":days,"tot":tot})
    return dates, out

def parse_category(wb, sheet):
    """U+R+ sheet: Cluster Code, New Area, Price List, Value in lacs, Qty in CLD."""
    rows=rows_of(wb, sheet)
    hidx=None
    for i,r in enumerate(rows):
        cells=[str(x).strip().lower() if x is not None else '' for x in r]
        if 'price list' in cells and any('value' in c for c in cells): hidx=i; break
    if hidx is None: return {}, []
    cat_tot={}; clusters={}; cluster=''; area=''
    for r in rows[hidx+1:]:
        if not r or len(r)<5: continue
        if r[0] not in (None,''): cluster=str(r[0])
        if r[1] not in (None,''): area=str(r[1])
        pl=str(r[2] or '').strip()
        if not pl or 'total' in pl.lower() or 'total' in str(r[0] or '').lower(): continue
        val=round(num(r[3]),2); qty=round(num(r[4]))
        if val==0 and qty==0: continue
        c=cat_tot.setdefault(pl,{"val":0,"qty":0}); c["val"]=round(c["val"]+val,2); c["qty"]+=qty
        cc=clusters.setdefault(cluster,{}); d=cc.setdefault(pl,{"val":0,"qty":0}); d["val"]=round(d["val"]+val,2); d["qty"]+=qty
    clist=[{"cluster":k,"cats":v} for k,v in clusters.items()]
    return cat_tot, clist

def gather(M, days=20):
    since=(datetime.date.today()-datetime.timedelta(days=days)).strftime("%d-%b-%Y")
    typ,data=M.uid("SEARCH",None,f'(SINCE {since})'); uids=data[0].split() if typ=="OK" else []
    for uid in reversed(uids):
        typ,data=M.uid("FETCH",uid,"(RFC822)")
        if typ!="OK" or not data or not data[0]: continue
        msg=email.message_from_bytes(data[0][1])
        for part in msg.walk():
            fn=(part.get_filename() or "")
            if fn.lower().endswith(".xlsb") and "primary" in fn.lower():
                payload=part.get_payload(decode=True)
                if payload: return payload, msg.get("Date","")
    return None, ""

def build(xbytes):
    with open_workbook(io.BytesIO(xbytes)) as wb:
        sheets=wb.sheets
        day_sheet=next((s for s in sheets if 'day level' in s.lower()), None)
        cat_sheet=next((s for s in sheets if 'rs & sku' in s.lower() or 'retails' in s.lower()), None)
        dates, rows = parse_day_level(wb, day_sheet) if day_sheet else ([],[])
        cat_tot, clusters = parse_category(wb, cat_sheet) if cat_sheet else ({},[])
    return {"dates":dates,"rows":rows,"cat_totals":cat_tot,"clusters":clusters}

def main():
    key=os.environ.get("DATA_KEY","")
    M=imaplib.IMAP4_SSL("imap.gmail.com"); M.login(os.environ["GMAIL_USER"], os.environ["GMAIL_APP_PASSWORD"])
    try: M.select('"[Gmail]/All Mail"')
    except Exception: M.select("INBOX")
    xb,mdate=gather(M); M.logout()
    if not xb: print("No Primary mail found."); return
    body=build(xb)
    if not body["rows"] and not body["cat_totals"]: print("Primary parsed but empty."); return
    ist=datetime.timezone(datetime.timedelta(hours=5,minutes=30))
    payload={"updated_at":datetime.datetime.now(ist).strftime("%d %b %Y, %I:%M %p IST"),
             "ts":int(datetime.datetime.now(datetime.timezone.utc).timestamp()*1000),
             "mail_date":mdate, **body}
    core=json.dumps({"dates":body["dates"],"rows":body["rows"],"cat_totals":body["cat_totals"]},sort_keys=True)
    data_hash=hashlib.sha256(core.encode()).hexdigest()
    old=open(HASH_PATH).read().strip() if os.path.exists(HASH_PATH) else ""
    if data_hash==old: print(f"No change in Primary ({len(body['rows'])} RS) — skipping."); return
    open(ENC_PATH,"w").write(json.dumps(encrypt(json.dumps(payload,ensure_ascii=False),key)))
    open(HASH_PATH,"w").write(data_hash)
    print(f"Updated Primary — {len(body['rows'])} RS across {len(body['dates'])} days; categories: {', '.join(body['cat_totals'].keys())}")

if __name__=="__main__": main()
