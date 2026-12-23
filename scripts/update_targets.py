#!/usr/bin/env python3
"""
My Work Desk — Secondary TARGET-CHANGE detector (runs in GitHub Actions, cloud).
ASMs sometimes quietly change SGSA secondary targets after they finalise (~25th).
Each run this snapshots every employee's (and each RS's) secondary target for the
current MOC, compares against the previous snapshot, and records any change as an
alert -> alerts.enc (read by the app's Alerts feed) + optional Telegram message.

Env vars:
  GMAIL_USER, GMAIL_APP_PASSWORD  -> Gmail IMAP login (app password)
  DATA_KEY                        -> password that locks/unlocks the data
  SGSA_LOCAL_FILE (optional)      -> a local .xlsb path; skips IMAP (for testing)
  TELEGRAM_TOKEN, TELEGRAM_CHAT   -> optional; send a Telegram message per change
"""
import os, io, json, base64, hashlib, datetime, re, urllib.request, urllib.parse
import pandas as pd, numpy as np
from cryptography.hazmat.primitives.kdf.pbkdf2 import PBKDF2HMAC
from cryptography.hazmat.primitives import hashes
from cryptography.hazmat.primitives.ciphers.aead import AESGCM

ROOT      = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SNAP_PATH = os.path.join(ROOT, "targets_snapshot.json")
ALERTS_JSON = os.path.join(ROOT, "alerts.json")
ALERTS_ENC  = os.path.join(ROOT, "alerts.enc")
ALERTS_HASH = os.path.join(ROOT, "alerts.hash")
IST = datetime.timezone(datetime.timedelta(hours=5, minutes=30))

# reuse the SGSA fetch + MOC helpers so parsing stays identical
import importlib.util
_spec = importlib.util.spec_from_file_location("update_sgsa", os.path.join(os.path.dirname(os.path.abspath(__file__)), "update_sgsa.py"))
_sgsa = importlib.util.module_from_spec(_spec); _spec.loader.exec_module(_sgsa)

def encrypt(plaintext, password, iters=150000):
    salt=os.urandom(16); iv=os.urandom(12)
    key=PBKDF2HMAC(algorithm=hashes.SHA256(), length=32, salt=salt, iterations=iters).derive(password.encode())
    ct=AESGCM(key).encrypt(iv, plaintext.encode(), None)
    b64=lambda b: base64.b64encode(b).decode()
    return {"v":1,"kdf":"PBKDF2-SHA256","iter":iters,"salt":b64(salt),"iv":b64(iv),"ct":b64(ct)}

def compute_targets(xlsb_bytes):
    """Return {key: sec_tgt} where key = '<emp>|<group>|<channel>' plus per-RS '(RS) <name>|RS|'."""
    df = pd.read_excel(io.BytesIO(xlsb_bytes), sheet_name="RS BASE ", engine="pyxlsb", header=0)
    df.columns = [str(c).strip() for c in df.columns]
    df["SEC TGT"] = pd.to_numeric(df["SEC TGT"], errors="coerce").fillna(0)
    for c in ["Area","Channel","Basepack Plg","Emp Name"]:
        df[c] = df[c].astype(str).str.strip()
    sg = df[(df["Area"].str.upper()=="SGSA") & (df["Emp Name"]!="") & (df["Emp Name"].str.lower()!="nan")].copy()
    sg["grp"] = np.where(sg["Basepack Plg"].str.upper()=="PP", "PP", "D+F+NUTS")
    out = {}
    g = sg.groupby(["Emp Name","grp","Channel"])["SEC TGT"].sum()
    for (emp, grp, ch), v in g.items():
        out[f"{emp}|{grp}|{ch}"] = round(float(v), 1)
    if "RS Name" in sg.columns:
        sg["RS Name"] = sg["RS Name"].astype(str).str.strip()
        for rs, v in sg.groupby("RS Name")["SEC TGT"].sum().items():
            if rs and rs.lower() != "nan":
                out[f"(RS) {rs}|RS|"] = round(float(v), 1)
    return out

def _telegram(text):
    tok = os.environ.get("TELEGRAM_TOKEN"); chat = os.environ.get("TELEGRAM_CHAT")
    if not tok or not chat: return
    try:
        data = urllib.parse.urlencode({"chat_id": chat, "text": text, "disable_web_page_preview": "true"}).encode()
        urllib.request.urlopen(f"https://api.telegram.org/bot{tok}/sendMessage", data=data, timeout=15)
    except Exception as e:
        print("Telegram send failed (ignored):", e)

def main():
    local = os.environ.get("SGSA_LOCAL_FILE")
    if local:
        xlsb = open(local, "rb").read(); fn = os.path.basename(local)
    else:
            xlsb, fn, _ = (lambda m: m[sorted(m, key=lambda L: _sgsa.moc_ym(m[L][1]), reverse=True)[0]])(_sgsa.fetch_all_mocs_from_gmail())
    moc = _sgsa.moc_from_name(fn) or "current"
    cur = compute_targets(xlsb)

    snap = {}
    if os.path.exists(SNAP_PATH):
        try: snap = json.load(open(SNAP_PATH))
        except Exception: snap = {}
    prev = snap.get(moc, {})

    now = datetime.datetime.now(IST)
    after25 = (now.day >= 25) or (now.day <= 20)   # window where targets should already be frozen
    changes = []
    if prev:   # only diff when we have a baseline for this MOC
        for k, newv in cur.items():
            oldv = prev.get(k)
            if oldv is None or abs(newv - oldv) <= 0.05:
                continue
            emp, group, ch = (k.split("|") + ["", "", ""])[:3]
            who = emp + (f" ({group})" if group and group != "RS" else "")
            if group == "RS": who = emp  # already "(RS) name"
            scope = (f" [{ch}]" if ch else "")
            delta = round(newv - oldv, 1)
            pct = round((newv - oldv) / oldv * 100, 1) if oldv else None
            changes.append({
                "ts": now.strftime("%Y-%m-%dT%H:%M:%S%z"),
                "type": "target_change", "moc": moc,
                "title": f"Secondary target changed: {who}{scope}  {oldv}L \u2192 {newv}L",
                "detail": f"MOC {moc} \u00b7 {delta:+}L ({pct:+}%)" + ("  \u2014 after finalize" if after25 else ""),
                "emp": emp, "group": group, "channel": ch,
                "old": oldv, "new": newv, "delta": delta, "pct": pct, "after25": after25,
            })

    # refresh snapshot for this MOC
    snap[moc] = cur
    json.dump(snap, open(SNAP_PATH, "w"), ensure_ascii=False, indent=0)

    feed = {"updated_at": now.strftime("%d %b %Y, %I:%M %p IST"), "alerts": []}
    if os.path.exists(ALERTS_JSON):
        try: feed = json.load(open(ALERTS_JSON))
        except Exception: pass
    if changes:
        feed["alerts"] = (changes + feed.get("alerts", []))[:200]
        feed["updated_at"] = now.strftime("%d %b %Y, %I:%M %p IST")

    new_hash = hashlib.sha256(json.dumps(feed.get("alerts", []), sort_keys=True).encode()).hexdigest()
    old_hash = open(ALERTS_HASH).read().strip() if os.path.exists(ALERTS_HASH) else ""
    if changes or not os.path.exists(ALERTS_ENC) or new_hash != old_hash:
        json.dump(feed, open(ALERTS_JSON, "w"), ensure_ascii=False)
        enc = encrypt(json.dumps(feed, ensure_ascii=False), os.environ["DATA_KEY"])
        open(ALERTS_ENC, "w").write(json.dumps(enc))
        open(ALERTS_HASH, "w").write(new_hash)

    for c in changes:
        _telegram("\u26a0\ufe0f " + c["title"] + "\n" + c["detail"])

    if not prev:
        print(f"Seeded target snapshot for MOC {moc} ({len(cur)} targets) — no alerts on first run.")
    else:
        print(f"{len(changes)} target change(s) detected for MOC {moc}.")

if __name__ == "__main__":
    main()
