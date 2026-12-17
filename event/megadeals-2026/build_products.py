#!/usr/bin/env python3
"""Jana products.js untuk section produk page Megadeals.

Topikal 360 : senarai tetap (ikut score.testpaper.com.my/megadeals-2026), cover dalam img/megadeals/covers/
RPH & RPT   : semua produk "RPH & RPT 2027" dari agent/products.json (refresh automatik oleh workflow agent)
Guna: python3 event/megadeals-2026/build_products.py
"""
import json, os, re

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", ".."))
P = json.load(open(os.path.join(ROOT, "agent", "products.json")))["products"]
by = {p["code"]: p for p in P}

TOPIKAL = [
    ("TP3402", "Ujian Diagnostik Transisi Tahun 1", "100 soalan literasi & numerasi asas untuk semak kemahiran awal anak.",
     ["Bahasa Melayu", "Bahasa Inggeris", "Matematik", "Pendidikan Islam / Jawi"]),
    ("TP3415", "Tahun 2", "42 set PBD · 7 subjek", None),
    ("TP3416", "Tahun 3", "42 set PBD · 7 subjek", None),
    ("TP3417", "Tahun 4", "54 set PBD · 9 subjek", None),
    ("TP3418", "Tahun 5", "54 set PBD · 9 subjek", None),
    ("TP3419", "Tahun 6", "54 set PBD · 9 subjek", None),
    ("TP3588", "Tingkatan 2", "29 set PBD · 5 subjek", None),
    ("TP3589", "Tingkatan 3", "29 set PBD · 5 subjek", None),
]
ISI = {  # kandungan modul (dari page score)
    7: ["Bahasa Melayu · 6 set", "Bahasa Inggeris · 6 set", "Matematik · 6 set", "Sains · 6 set",
        "Pendidikan Islam · 6 set", "Pendidikan Muzik · 6 set", "Pendidikan Seni Visual · 6 set"],
}
sc = os.path.join(os.path.dirname(__file__), "topikal.json")
if os.path.exists(sc):
    for t in json.load(open(sc)):
        ISI[t["path"].split("/")[0]] = t["isi"]


def rel(url):
    return url.replace("https://shop.testpaper.com.my/", "")


HARGA = {"TP3402": ("15.00", "15.00")}  # override harga (asal, jual) untuk page Megadeals

top = []
for code, h, sub, isi in TOPIKAL:
    p = by.get(code)
    if not p:
        continue
    top.append({"c": code, "h": h, "s": sub, "o": HARGA.get(code, (p["price"],))[0], "n": HARGA.get(code, (0, p["selling_price"]))[1],
                "i": isi or ISI.get(code, []), "u": rel(p["url"])})

rph = []
for p in P:
    if not p["name"].startswith("RPH & RPT 2027"):
        continue
    nm = p["name"].split(":", 1)[1].strip()
    kat = "SK" if nm.startswith("SK ") else "SMK"
    lv = (p["levels"] or [""])[0]
    rph.append({"c": p["code"], "n": nm, "k": "KP2027" if lv == "Tingkatan 1" else kat, "l": lv,
                "s": (p["subjects"] or [""])[0], "p": p["selling_price"],
                "t": p["image"].rsplit("/", 1)[1], "u": rel(p["url"])})
rph.sort(key=lambda r: (r["k"], r["l"], r["s"], r["n"]))

KELAS = [  # (tahun, kod, tajuk, keterangan) - gambar: img/megadeals/covers/<kod>.webp
    ("Tahun 6", "AL3594", "Kelas Fast-Track PKSK 2027", "Bersama Cikgu Nurul · Jan – Sept 2027 · 8:30–9:30 malam via Zoom"),
    ("Tahun 6", "AL3602", "AIP Academic Phase Tahun 6", "Foundation · 50 jam bersama Cikgu Mazlina · 21 Dis – 2 Feb via Zoom"),
    ("Tahun 5", "AL3596", "Kelas Cemerlang UASA Tahun 5", "5 tutor subjek · Jan – Sept 2027 · 8:30–9:30 malam via Zoom"),
    ("Tahun 5", "AL3601", "AIP Academic Phase Tahun 5", "Foundation · 41 jam bersama Cikgu Mazlina · 23 Dis – 23 Jan via Zoom"),
    ("Tahun 4", "AL3595", "Kelas Cemerlang MPT4 2027", "5 tutor subjek · Jan – Sept 2027 · 8:30–9:30 malam via Zoom"),
    ("Tahun 4", "AL3600", "AIP Academic Phase Tahun 4", "Foundation · 41 jam bersama Cikgu Mazlina · 23 Dis – 23 Jan via Zoom"),
]
kelas = []
for lv, code, h, sub in KELAS:
    p = by.get(code)
    if p:
        kelas.append({"lv": lv, "c": code, "h": h, "s": sub, "o": p["price"], "n": p["selling_price"], "u": rel(p["url"])})

out = os.path.join(os.path.dirname(__file__), "products.js")
open(out, "w").write("window.MD_PRODUCTS=" + json.dumps({"topikal": top, "rph": rph, "kelas": kelas}, ensure_ascii=False, separators=(",", ":")) + ";\n")
print(f"{len(kelas)} kelas, {len(top)} topikal, {len(rph)} RPH -> {out}")
