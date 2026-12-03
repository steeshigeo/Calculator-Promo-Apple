#!/usr/bin/env python3
"""Baca daftar staff dari Google Sheet (kolom C = nama, kolom D = NIK) -> staff.json.
NIK TIDAK disimpan; yang disimpan hanya hash PBKDF2 (per-staff salt).
Pakai:  python staff_sync.py                 (unduh dari Google Sheet)
        python staff_sync.py file.csv        (uji lokal)
Env: STAFF_SHEET_ID, STAFF_GID (opsional), STAFF_JSON (default staff.json)"""
import csv, hashlib, io, json, os, re, secrets, sys, urllib.request
from datetime import datetime, timezone

SHEET_ID = os.environ.get("STAFF_SHEET_ID", "1_lvhYAt2RozrhqMWCzFVvm8bCPm4yunnYcie4nM55U4")
GID = os.environ.get("STAFF_GID", "0")   # gid=0 = tab Recap
OUT = os.environ.get("STAFF_JSON", "staff.json")
ITER = 150000

def norm_name(s): return re.sub(r"\s+", " ", str(s or "")).strip().lower()
def norm_nik(s):
    s = re.sub(r"\s+", "", str(s or ""))
    return s[:-2] if re.fullmatch(r"\d+\.0", s) else s
def h(nik, salt): return hashlib.pbkdf2_hmac("sha256", nik.encode(), bytes.fromhex(salt), ITER).hex()

def read_csv():
    if len(sys.argv) > 1: return open(sys.argv[1], encoding="utf-8-sig").read()
    url = f"https://docs.google.com/spreadsheets/d/{SHEET_ID}/export?format=csv" + (f"&gid={GID}" if GID else "")
    with urllib.request.urlopen(url, timeout=60) as r: return r.read().decode("utf-8-sig")

def main():
    rows = list(csv.reader(io.StringIO(read_csv())))
    old = {}
    try:
        for e in json.load(open(OUT, encoding="utf-8")).get("list", []): old.setdefault(norm_name(e["n"]), []).append(e)
    except Exception: pass
    out, seen, skipped = [], set(), 0
    for r in rows:
        if len(r) < 4: continue
        name, nik = re.sub(r"\s+", " ", r[2]).strip(), norm_nik(r[3])
        if not name or not nik or not re.fullmatch(r"[A-Za-z0-9]{4,}", nik) or not any(c.isdigit() for c in nik):
            skipped += 1; continue          # header / baris kosong
        k = (norm_name(name), nik)
        if k in seen: continue
        seen.add(k)
        prev = next((e for e in old.get(norm_name(name), []) if h(nik, e["salt"]) == e["hash"]), None)
        salt = prev["salt"] if prev else secrets.token_hex(16)   # salt lama dipakai ulang bila NIK sama
        out.append({"n": name, "salt": salt, "hash": h(nik, salt)})
    prev_list = None
    try: prev_list = json.load(open(OUT, encoding="utf-8"))
    except Exception: pass
    same = prev_list and prev_list.get("list") == out
    data = {"v": 1, "iter": ITER, "count": len(out),
            "updated_at": prev_list["updated_at"] if same else datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"),
            "list": out}
    if not same:
        json.dump(data, open(OUT, "w", encoding="utf-8"), ensure_ascii=False, separators=(",", ":"))
    print(f"STAFF: {len(out)} staff ({'berubah' if not same else 'tidak berubah'}), {skipped} baris dilewati")
    if not out: sys.exit("Tidak ada staff terbaca. Cek kolom C (nama) dan D (NIK) serta akses sheet.")
main()
