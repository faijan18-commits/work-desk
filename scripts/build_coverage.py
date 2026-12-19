#!/usr/bin/env python3
# ============================================================================
#  build_coverage.py  —  Work Desk "Outlets" data builder
#  Produces one compact coverage.json for the mobile app from the Full Dashboard
#  source files + its extract cache. Run from the Full Dashboard folder:
#      python engine\build_coverage.py
#  Reuses engine/_extract_cache.pkl for aggregate trends; does a light
#  outlet-level pass over the last 13 monthly files for per-outlet metrics.
#  Resumable: checkpoints to engine/_coverage_ckpt.pkl; re-run until it says DONE.
# ============================================================================
import os, re, sys, glob, json, time, pickle, warnings, subprocess
warnings.filterwarnings("ignore")
def log(*a): print(*a, flush=True)
def ensure(pkg, imp=None):
    try: __import__(imp or pkg)
    except Exception: subprocess.run([sys.executable,"-m","pip","install","--quiet",pkg])
ensure("python-calamine","python_calamine")
from python_calamine import CalamineWorkbook

ENGINE = os.path.dirname(os.path.abspath(__file__))
FOLDER = os.path.dirname(ENGINE)
OUT    = os.path.join(FOLDER, "coverage.json")
CKPT   = os.path.join(ENGINE, "_coverage_ckpt.pkl")
N_MONTHS = 13          # months of per-outlet history to carry (12 sparkline + current)
TIME_BUDGET = 150      # seconds per run before checkpoint+exit (device_bash safe)

def cln(v): return "" if v is None else re.sub(r"\s+"," ",str(v).strip())
def cn(x):  return re.sub(r"\.0$","",str(x).strip())
def rows_of(path, sheet=None):
    wb=CalamineWorkbook.from_path(path)
    sn=sheet if (sheet and sheet in wb.sheet_names) else wb.sheet_names[0]
    return wb.get_sheet_by_name(sn).to_python(skip_empty_area=False)

# ---------------- discovery ----------------
pm_files, beat_files = {}, {}
for f in glob.glob(os.path.join(FOLDER,"**","*.xlsx"),recursive=True):
    b=os.path.basename(f)
    m=re.match(r"LeverEDGE_([^_]+)_Party Master", b)
    if m: pm_files.setdefault(m.group(1),[]).append(f)
    m=re.match(r"LeverEDGE_([^_]+)_BEAT_MAPPING", b, re.I)
    if m: beat_files.setdefault(m.group(1),[]).append(f)
newest=lambda fl: max(fl,key=os.path.getmtime)
RS=sorted(set(pm_files)&set(beat_files))
PM_FILE={r:newest(pm_files[r]) for r in RS}
BEAT_FILE={r:newest(beat_files[r]) for r in RS}
MONTHLY=[]
for f in glob.glob(os.path.join(FOLDER,"**","Trend","*","*","*.xlsx"),recursive=True):
    m=re.search(r"([0-9A-Za-z]+)\s+M(\d\d)-(\d{4})",os.path.basename(f))
    if m and m.group(1) in RS: MONTHLY.append((m.group(1),int(m.group(3)),int(m.group(2)),f))
MONTHLY=sorted(set(MONTHLY),key=lambda x:(x[1],x[2]))
ALLYM=sorted({(y,mo) for _,y,mo,_ in MONTHLY})
KEEPYM=ALLYM[-N_MONTHS:]                     # last 13 (y,m)
L3YM=set(ALLYM[-3:])                          # last 3 for L3MRR / UBC / split
YM_LABELS=[f"{y}-{mo:02d}" for (y,mo) in KEEPYM]
SGSA_FILE=newest(glob.glob(os.path.join(FOLDER,"**","SGSA*.xlsx"),recursive=True))
log("RS:",RS,"| months kept:",YM_LABELS,"| L3:",sorted(L3YM))

# ---------------- SGSA -> group map (Dets / PP / Foods) ----------------
SGSA={}
sg=rows_of(SGSA_FILE)
hr=next((i for i,r in enumerate(sg[:6]) if any(str(x).strip()=="Basepack Code" for x in r)),1)
I={h:i for i,h in enumerate(sg[hr])}
for r in sg[hr+1:]:
    c=cn(r[I["Basepack Code"]]) if "Basepack Code" in I else ""
    if not c: continue
    g=lambda k:(str(r[I[k]]).strip() if k in I and I[k]<len(r) else "")
    SGSA[c]={"plg2":(g("PLG2") or "").upper(),"cat":g("internal category"),"brand":g("brand")}
SOAP_RX=re.compile(r"\b(lux|lifebuoy|liril|pears|hamam|santoor|breeze|glow bar|bar soap)\b|dove.*(soap|bathing|beauty bar)",re.I)
def grp_of(code,desc):
    if SOAP_RX.search(desc or ""): return "Dets"      # his rule: soaps -> Dets
    s=SGSA.get(code)
    if not s: return "Other"
    p2=s["plg2"]
    if p2 in ("PP-A","PP-B"): return "PP"
    if p2=="DETS": return "Dets"
    if p2 in ("FNB","NUTS"): return "Foods"
    if p2=="PRO": return "Dets"
    return "Other"

# ---------------- party master + beat mapping ----------------
def load_pm(path):
    data=rows_of(path,"Party Master Report")
    hr=next((i for i,r in enumerate(data[:15]) if sum(1 for cc in r if cc not in (None,""))>=30),0)
    hdr=[cln(x) for x in data[hr]]; idx={h.upper():i for i,h in enumerate(hdr)}
    gi=lambda n: idx.get(n.upper())
    keys=["HUL Code","PARTY NAME","Beat","ADDRESS","PRIMARY CHANNEL","WiNi Channel","CATEGORY","CLASS","TYPE","TIER","Shikhar Outlet"]
    ci={k:gi(k) for k in keys}
    recs={}
    for r in data[hr+1:]:
        h=ci["HUL Code"]; hul=cln(r[h]) if h is not None and h<len(r) else ""
        if not hul: continue
        recs[hul.upper()]={k:(cln(r[ci[k]]) if ci[k] is not None and ci[k]<len(r) else "") for k in ci}
    return recs
def load_beat(path):
    data=rows_of(path,"Outlet Service Info")
    idx={cln(h):i for i,h in enumerate(data[0])}
    g=lambda row,n:(cln(row[idx[n]]) if n in idx and idx[n]<len(row) else "")
    out=[]
    for r in data[1:]:
        if not r or r[0] in (None,""): continue
        out.append({"hul":g(r,"Outlet HUL Code").upper(),"plg":g(r,"New PLG"),"beat":g(r,"New Beat Name"),
                    "scode":g(r,"RSSP Code"),"sname":g(r,"RSSP Name"),"day":g(r,"Servicing Day")})
    return out
def is_placeholder(code,name):
    c=str(code).strip().upper(); n=str(name).strip().lower()
    if not c and not n: return False
    if c.startswith("NME") or c=="SMMSSAPP": return True
    if n in ("vacant","ss salesman","na","n/a"): return True
    if "manual billing" in n or "substockist" in n or "sub stockist" in n or "dummy" in n: return True
    if n.startswith("nme_") or n.startswith("nme "): return True
    return False

OUTLET={}   # hul -> master dict
for rs in RS:
    pm=load_pm(PM_FILE[rs])
    for hul,rec in pm.items():
        OUTLET[hul]={"h":hul,"rs":rs,"n":rec["PARTY NAME"],"ch":rec["PRIMARY CHANNEL"] or rec["WiNi Channel"],
                     "cls":rec["CLASS"],"cat":rec["CATEGORY"],"typ":rec["TYPE"],"tier":rec["TIER"],
                     "addr":rec["ADDRESS"],"beat_m":rec["Beat"],"shikhar":rec["Shikhar Outlet"],
                     "sms":{}, "beats":set(),"days":set(),"plgs":set()}
    for b in load_beat(BEAT_FILE[rs]):
        o=OUTLET.get(b["hul"])
        if not o: continue
        sc,sn=b["scode"],b["sname"]
        if is_placeholder(sc,sn): sc,sn="",""
        if sc:
            role="RSP" if sc.upper().startswith("RSP") else "Salesman"
            o["sms"][sc]={"code":sc,"name":sn,"role":role}
        if b["beat"]: o["beats"].add(b["beat"])
        if b["day"]:  o["days"].add(b["day"])
        if b["plg"]:  o["plgs"].add(b["plg"])
PMSET=set(OUTLET)
log("outlets:",len(PMSET))

# ---------------- outlet-level pass over last 13 months (resumable) ----------------
mv={}; ubcm={}; split={}; done=set()
if os.path.exists(CKPT):
    try:
        cp=pickle.load(open(CKPT,"rb"))
        if cp.get("keep")==YM_LABELS:
            mv=cp["mv"]; ubcm=cp["ubcm"]; split=cp["split"]; done=set(tuple(x) for x in cp["done"])
            log(f"resuming — {len(done)}/{len(KEEPYM)*len(RS)} month-files already read")
    except Exception as e: log("ckpt skip:",e)
def hdr_row(data):
    return next((i for i,r in enumerate(data[:12]) if r and str(r[0]).strip()=="Basepack Desc"),5)
todo=[(rs,y,mo,p) for (rs,y,mo,p) in MONTHLY if (y,mo) in set(KEEPYM) and (rs,y,mo) not in done]
t0=time.time(); read_now=0
for rs,y,mo,path in todo:
    if time.time()-t0>TIME_BUDGET: break
    ym=f"{y}-{mo:02d}"; data=rows_of(path); h=hdr_row(data); inL3=(y,mo) in L3YM
    for r in data[h+1:]:
        if len(r)<3: continue
        desc,oc,v=r[0],r[1],r[2]
        if not isinstance(v,(int,float)): continue
        oc=(oc if isinstance(oc,str) else str(oc)).upper()
        if oc not in PMSET: continue
        v=float(v)
        mv.setdefault(oc,{}); mv[oc][ym]=mv[oc].get(ym,0.0)+v
        if inL3 and v>0:
            s=desc if isinstance(desc,str) else str(desc)
            code=re.split(r"[:\-]",s,1)[0].strip()
            ubcm.setdefault(oc,{}); ubcm[oc][ym]=ubcm[oc].get(ym,0)+1
            split.setdefault(oc,{"Dets":0.0,"PP":0.0,"Foods":0.0,"Other":0.0})
            split[oc][grp_of(code,s)]+=v
    done.add((rs,y,mo)); read_now+=1
    log(f"  read {rs} {ym} ({round(time.time()-t0,1)}s)")
# save checkpoint
pickle.dump({"keep":YM_LABELS,"mv":mv,"ubcm":ubcm,"split":split,"done":list(done)},open(CKPT+".tmp","wb"))
os.replace(CKPT+".tmp",CKPT)
remaining=len(KEEPYM)*len(RS)-len(done)
if remaining>0:
    log(f"\n>>> read {read_now} files this run; {remaining} month-files left. RUN AGAIN to continue.")
    sys.exit(0)
log("outlet pass complete.")

# ---------------- aggregates from the existing extract cache ----------------
agg={"rs_series":{}, "rs_name":{}, "channels":{}, "salesmen_series":{}}
try:
    cd=pickle.load(open(os.path.join(ENGINE,"_extract_cache.pkl"),"rb"))
    T=cd["TREND"]; allm=sorted({(r["y"],r["m"]) for r in T})
    agg["months_all"]=[f"{y}-{m:02d}" for (y,m) in allm]
    for rs in RS:
        bym={ (r["y"],r["m"]):r for r in T if r["rs"]==rs }
        agg["rs_series"][rs]=[round(bym[(y,m)]["total"],1) if (y,m) in bym else 0 for (y,m) in allm]
    # latest-month channel split (territory)
    lastm=allm[-1]; chan={}
    for r in T:
        if (r["y"],r["m"])==lastm:
            for c,v in r["bychan"].items(): chan[c]=round(chan.get(c,0)+v,1)
    agg["channels"]=chan
    # salesman monthly from CUBEREC (cube window)
    smidx=cd["SMIDX"]; inv={v:k for k,v in smidx.items()}
    cubem=sorted(cd["CUBEREC"].keys(), key=lambda t:(t[1],t[2]))
    cube_labels=sorted({f"{y}-{m:02d}" for (_,y,m) in cd["CUBEREC"]})
    agg["cube_months"]=cube_labels
    sm_series={}
    for (rs,y,m),rec in cd["CUBEREC"].items():
        lab=f"{y}-{m:02d}"
        tot={}
        for k,v in rec.get("smSku",{}).items():
            smi=int(k.split(",")[0]); tot[smi]=tot.get(smi,0)+v
        for smi,v in tot.items():
            key=inv.get(smi,"")
            sm_series.setdefault(key,{})[lab]=round(v,1)
    agg["salesmen_series"]=sm_series
except Exception as e:
    log("aggregate (cache) note:",e)

# ---------------- assemble compact coverage.json ----------------
def l3avg(d):  # average over the L3 months actually present
    vals=[d.get(f"{y:04d}-{m:02d}",0) for (y,m) in sorted(L3YM)]
    return round(sum(vals)/3.0,2)
def round1(x): return round(x,1)
outlets=[]
for hul,o in OUTLET.items():
    tr=[round1(mv.get(hul,{}).get(lab,0)) for lab in YM_LABELS]
    l3=round(sum(mv.get(hul,{}).get(f"{y:04d}-{m:02d}",0) for (y,m) in sorted(L3YM))/3.0,2)
    ub=round(sum(ubcm.get(hul,{}).get(f"{y:04d}-{m:02d}",0) for (y,m) in sorted(L3YM))/3.0,1)
    sp=split.get(hul,{"Dets":0,"PP":0,"Foods":0,"Other":0})
    sms=list(o["sms"].values())
    outlets.append({"h":hul,"n":o["n"],"rs":o["rs"],"ch":o["ch"],"cls":o["cls"],"cat":o["cat"],
        "addr":o["addr"],"beats":sorted(o["beats"]),"days":sorted(o["days"]),"plgs":sorted(o["plgs"]),
        "sms":[{"c":s["code"],"n":s["name"],"r":s["role"]} for s in sms],
        "l3":l3,"ubc":ub,"split":{k:round(v/3.0,2) for k,v in sp.items()},"tr":tr})
# salesman rollup
SM={}
for hul,o in OUTLET.items():
    l3=round(sum(mv.get(hul,{}).get(f"{y:04d}-{m:02d}",0) for (y,m) in sorted(L3YM))/3.0,2)
    for s in o["sms"].values():
        key=(o["rs"],s["code"])
        d=SM.setdefault(key,{"code":s["code"],"name":s["name"],"rs":o["rs"],"role":s["role"],
                             "outlets":0,"beats":set(),"days":{}, "l3":0.0})
        d["outlets"]+=1; d["l3"]+=l3
        for b in o["beats"]: d["beats"].add(b)
        for dy in o["days"]: d["days"][dy]=d["days"].get(dy,0)+1
salesmen=[{"code":d["code"],"name":d["name"],"rs":d["rs"],"role":d["role"],"outlets":d["outlets"],
           "beats":len(d["beats"]),"days":d["days"],"l3":round(d["l3"],1)} for d in SM.values()]
salesmen.sort(key=lambda x:-x["l3"])
# gaps: outlets with no salesman
gaps=[{"h":o["h"],"n":o["n"],"rs":o["rs"],"beats":sorted(o["beats"])} for o in OUTLET.values() if not o["sms"]]

cov={"generated":time.strftime("%Y-%m-%d %H:%M"),"months":YM_LABELS,
     "rs":{rs:rs for rs in RS},"outlets":outlets,"salesmen":salesmen,"gaps":gaps,"agg":agg,
     "counts":{"outlets":len(outlets),"salesmen":len([s for s in salesmen if s['role']=='Salesman']),
               "rsp":len([s for s in salesmen if s['role']=='RSP']),"unmapped":len(gaps)}}
json.dump(cov, open(OUT,"w",encoding="utf-8"), ensure_ascii=False, separators=(",",":"))
sz=os.path.getsize(OUT)/1e6
log(f"\nDONE -> coverage.json ({sz:.1f} MB) | outlets {len(outlets)} | salesmen {len(salesmen)} | unmapped {len(gaps)}")
