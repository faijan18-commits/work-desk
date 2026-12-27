#!/usr/bin/env python3
"""
My Work Desk — Primary RS x SKU x Value builder.

The daily "Primary Reports" xlsb contains the full RS-level detail in a hidden
pivot cache (sheet "U+R+ MT Retails RS & SKU wise"). The visible sheet is
collapsed to cluster/category, so we read the pivot CACHE instead:

  1. fetch the Primary xlsb from faijan.labs (attachment name contains "primary")
  2. convert xlsb -> xlsx with LibreOffice (turns the binary pivot cache into XML)
  3. find the cache whose fields include rs_code + Basepack Name + Value in lacs
  4. aggregate Value (lacs) + Qty by (rs_code, rs_name, basepack)
  5. encrypt -> primary_rssku.enc / .hash

Env: GMAIL_USER, GMAIL_APP_PASSWORD, DATA_KEY
Optional: PRIMARY_XLSB (local file, skips Gmail — for testing)
"""
import os, io, re, json, base64, hashlib, datetime, email, imaplib, glob, subprocess, tempfile, shutil
import xml.etree.ElementTree as ET
from collections import defaultdict
from cryptography.hazmat.primitives.kdf.pbkdf2 import PBKDF2HMAC
from cryptography.hazmat.primitives import hashes
from cryptography.hazmat.primitives.ciphers.aead import AESGCM

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ENC_PATH  = os.environ.get("RSSKU_ENC_PATH",  os.path.join(ROOT, "primary_rssku.enc"))
HASH_PATH = os.environ.get("RSSKU_HASH_PATH", os.path.join(ROOT, "primary_rssku.hash"))
NS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"

def encrypt(plaintext, password, iters=150000):
    salt=os.urandom(16); iv=os.urandom(12)
    key=PBKDF2HMAC(algorithm=hashes.SHA256(), length=32, salt=salt, iterations=iters).derive(password.encode())
    ct=AESGCM(key).encrypt(iv, plaintext.encode(), None)
    b64=lambda b: base64.b64encode(b).decode()
    return {"v":1,"kdf":"PBKDF2-SHA256","iter":iters,"salt":b64(salt),"iv":b64(iv),"ct":b64(ct)}

def tag(e): return e.tag.split('}')[-1]
def cstr(v):
    if v is None: return ""
    try:
        f=float(v)
        if f.is_integer(): return str(int(f))
    except Exception: pass
    return str(v).strip()
def fnum(v):
    try: return float(v)
    except Exception: return 0.0

def fetch_primary_xlsb():
    local=os.environ.get("PRIMARY_XLSB")
    if local:
        return open(local,"rb").read(), "local:"+os.path.basename(local)
    M=imaplib.IMAP4_SSL("imap.gmail.com"); M.login(os.environ["GMAIL_USER"], os.environ["GMAIL_APP_PASSWORD"])
    try: M.select('"[Gmail]/All Mail"')
    except Exception: M.select("INBOX")
    since=(datetime.date.today()-datetime.timedelta(days=20)).strftime("%d-%b-%Y")
    typ,data=M.uid("SEARCH",None,f'(SINCE {since})'); uids=data[0].split() if typ=="OK" else []
    for uid in reversed(uids):
        typ,data=M.uid("FETCH",uid,"(RFC822)")
        if typ!="OK" or not data or not data[0]: continue
        msg=email.message_from_bytes(data[0][1])
        for part in msg.walk():
            fn=(part.get_filename() or "")
            if fn.lower().endswith(".xlsb") and "primary" in fn.lower():
                payload=part.get_payload(decode=True)
                if payload:
                    M.logout(); return payload, msg.get("Date","")
    M.logout(); return None, ""

def to_xlsx(xbytes):
    """Convert xlsb bytes -> xlsx path using LibreOffice headless."""
    tmp=tempfile.mkdtemp(prefix="prim_")
    src=os.path.join(tmp,"primary.xlsb"); open(src,"wb").write(xbytes)
    prof=os.path.join(tmp,"loprofile")
    subprocess.run(["soffice","--headless","--nologo","--nofirststartwizard",
                    f"-env:UserInstallation=file://{prof}",
                    "--convert-to","xlsx","--outdir",tmp,src],
                   check=True, timeout=600,
                   stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    outs=glob.glob(os.path.join(tmp,"*.xlsx"))
    if not outs: raise RuntimeError("LibreOffice produced no xlsx")
    return outs[0], tmp

def pick_cache(xlsx_path):
    """Return (definition_xml_bytes, records_xml_bytes) for the cache that has
    rs_code + Basepack Name + Value in lacs."""
    import zipfile
    with zipfile.ZipFile(xlsx_path) as z:
        defs=sorted([n for n in z.namelist() if re.match(r'xl/pivotCache/pivotCacheDefinition\d+\.xml$', n)])
        for dname in defs:
            dx=z.read(dname)
            root=ET.fromstring(dx)
            cf=root.find(f"{NS}cacheFields")
            if cf is None: continue
            names=[f.get("name") for f in cf.findall(f"{NS}cacheField")]
            low=[(n or "").lower() for n in names]
            if "rs_code" in low and "basepack name" in low and "value in lacs" in low:
                num=re.search(r'(\d+)\.xml$', dname).group(1)
                rname=f"xl/pivotCache/pivotCacheRecords{num}.xml"
                if rname in z.namelist():
                    return dx, z.read(rname)
    raise RuntimeError("No RS x SKU x Value cache found in workbook")

def build(xbytes):
    xlsx, tmp = to_xlsx(xbytes)
    try:
        ddata, rdata = pick_cache(xlsx)
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
    # fields + shared items
    root=ET.fromstring(ddata); cf=root.find(f"{NS}cacheFields")
    names=[]; shared=[]
    for fld in cf.findall(f"{NS}cacheField"):
        names.append(fld.get("name"))
        si=fld.find(f"{NS}sharedItems"); items=[]
        if si is not None:
            for it in si: items.append(None if tag(it)=="m" else it.get("v"))
        shared.append(items)
    low=[(n or "").lower() for n in names]
    RS_C=low.index("rs_code"); RS_N=low.index("rs_name"); BP=low.index("basepack name")
    VAL=low.index("value in lacs"); QTY=low.index("qty in cld")
    nf=len(names)
    # aggregate (rs_code, rs_name, basepack) -> [value, qty]
    agg=defaultdict(lambda:[0.0,0.0]); rsname={}
    for _,r in ET.iterparse(io.BytesIO(rdata)):
        if tag(r)!="r": continue
        vals=[]
        for ch in r:
            t=tag(ch)
            if t=="x":
                i=int(ch.get("v")); fp=len(vals); si=shared[fp] if fp<nf else []
                vals.append(si[i] if 0<=i<len(si) else None)
            elif t=="m": vals.append(None)
            else: vals.append(ch.get("v"))
        r.clear()
        if len(vals)!=nf: continue
        rc=cstr(vals[RS_C]); bp=cstr(vals[BP])
        if not rc and not bp: continue
        rn=cstr(vals[RS_N])
        if rc and rn: rsname.setdefault(rc, rn)
        a=agg[(rc,bp)]; a[0]+=fnum(vals[VAL]); a[1]+=fnum(vals[QTY])
    return agg, rsname

def decrypt(env, password):
    d=lambda s: base64.b64decode(s)
    key=PBKDF2HMAC(algorithm=hashes.SHA256(), length=32, salt=d(env["salt"]),
                   iterations=env.get("iter",150000)).derive(password.encode())
    return AESGCM(key).decrypt(d(env["iv"]), d(env["ct"]), None).decode()

def load_prev_totals(key):
    """Previous distinct snapshot's per-(rs,sku) TOTAL value, for delta. -> (dict, prev_updated)."""
    if not os.path.exists(ENC_PATH): return {}, ""
    try:
        env=json.load(open(ENC_PATH)); obj=json.loads(decrypt(env, key))
        prev={}
        for r in obj.get("rs",[]):
            rc=r.get("c","")
            for sx in r.get("sk",[]):            # sk = [bp, total_val, total_qty, (delta_val)]
                prev[(rc, sx[0])]=sx[1]
        return prev, obj.get("updated_at","")
    except Exception as e:
        print("prev-snapshot load failed (delta will be blank):", e); return {}, ""

def main():
    key=os.environ.get("DATA_KEY","")
    xb,mdate=fetch_primary_xlsb()
    if not xb: print("No Primary mail found."); return
    agg,rsname=build(xb)
    if not agg: print("Primary RSxSKU parsed but empty."); return
    # change detection on the cumulative totals
    core=json.dumps(sorted([f"{rc}|{bp}|{round(v,2)}" for (rc,bp),(v,q) in agg.items()
                            if abs(v)>=0.005 or abs(q)>=0.5]), separators=(",",":"))
    data_hash=hashlib.sha256(core.encode()).hexdigest()
    old=open(HASH_PATH).read().strip() if os.path.exists(HASH_PATH) else ""
    if data_hash==old:
        print("No change in Primary RSxSKU — skipping."); return
    # delta = this snapshot's total minus the previous distinct snapshot (= "bought in last update")
    prev, prev_upd = load_prev_totals(key)
    byrs=defaultdict(list)
    for (rc,bp),(v,q) in agg.items():
        if abs(v)<0.005 and abs(q)<0.5: continue
        entry=[bp, round(v,2), round(q,1)]
        if prev:                                   # only when we have a previous snapshot to diff
            dval=round(v-prev.get((rc,bp),0.0),2)
            if abs(dval)>=0.005: entry.append(dval)   # 4th = last-update delta value (omitted when 0)
        byrs[rc].append(entry)
    rs=[]
    for rc,skus in byrs.items():
        skus.sort(key=lambda x:-x[1])
        tot=round(sum(s[1] for s in skus),2)
        dtot=round(sum((s[3] if len(s)>3 else 0.0) for s in skus),2)
        rs.append({"c":rc,"n":rsname.get(rc,""),"t":tot,"d":dtot,"sk":skus})
    rs.sort(key=lambda x:-x["t"])
    any_delta=any(len(sx)>3 for r in rs for sx in r["sk"])   # true only when something actually changed
    ist=datetime.timezone(datetime.timedelta(hours=5,minutes=30))
    payload={"updated_at":datetime.datetime.now(ist).strftime("%d %b %Y, %I:%M %p IST"),
             "mail_date":mdate, "prev_updated":prev_upd, "has_delta":any_delta, "rs":rs}
    txt=json.dumps(payload, ensure_ascii=False, separators=(",",":"))
    open(ENC_PATH,"w").write(json.dumps(encrypt(txt,key)))
    open(HASH_PATH,"w").write(data_hash)
    nsku=sum(len(r["sk"]) for r in rs)
    print(f"Updated Primary RSxSKU — {len(rs)} RS, {nsku} rows, delta_vs={prev_upd or 'none(baseline)'} ({len(txt)/1e6:.2f} MB)")

if __name__=="__main__": main()
