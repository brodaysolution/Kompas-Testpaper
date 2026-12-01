#!/usr/bin/env python3
"""Tarik semua produk shop.testpaper.com.my -> products.json, products.csv, products.js

Guna: python3 refresh_products.py
Endpoint: POST https://shop.testpaper.com.my/api/list (sama seperti halaman carian laman).
"""
import csv, json, os, re, sys, time, urllib.request
from datetime import datetime, timezone

API = "https://shop.testpaper.com.my/api/list"
BASE = "https://shop.testpaper.com.my"
VIEWS = ["modules", "activity", "digital", "merchandise"]
LIMIT = 200
DELAY = 1.5  # saat antara permintaan
OUT = os.path.dirname(os.path.abspath(__file__))


def post(payload):
    req = urllib.request.Request(
        API, data=json.dumps(payload).encode(), method="POST",
        headers={"Content-Type": "application/json", "Accept": "application/json",
                 "User-Agent": "Mozilla/5.0 (agent-catalog-refresh)"})
    for attempt in range(4):
        try:
            with urllib.request.urlopen(req, timeout=60) as r:
                return json.load(r)["data"]
        except Exception as e:
            print(f"  ralat ({e}), cuba semula...", file=sys.stderr)
            time.sleep(5 * (attempt + 1))
    raise SystemExit("Gagal mendapatkan data")


def jenis(name, cats):
    t = (name + " " + " ".join(cats)).lower()
    out = []
    for key, label in [("kombo", "Kombo"), ("combo", "Kombo"), ("rph", "RPH"),
                       ("rancangan pengajaran", "RPH"), ("diagnostik", "Diagnostik"),
                       ("simulasi", "Simulasi"), ("modul", "Modul"), ("module", "Modul")]:
        if key in t and label not in out:
            out.append(label)
    return out


def tahap_sort(levels):
    m = re.search(r"(Tahun|Tingkatan)\s*(\d)", " ".join(levels))
    return m.group(0) if m else ""


def make_thumbs(rows):
    """Buat thumbnail WebP kecil (thumbs/<id>.webp). Hanya muat turun yang belum ada."""
    try:
        from PIL import Image
    except ImportError:
        print("Pillow tiada: pip install pillow (thumbnail dilangkau)", file=sys.stderr)
        for r in rows:
            r["thumb"] = ""
        return
    import io
    d = os.path.join(OUT, "thumbs")
    os.makedirs(d, exist_ok=True)
    todo = []
    for r in rows:
        img = r.get("image") or ""
        tid = re.sub(r"[^0-9A-Za-z_-]", "", img.rstrip("/").rsplit("/", 1)[-1]) if img else ""
        r["thumb"] = tid
        if tid and not os.path.exists(os.path.join(d, tid + ".webp")):
            todo.append((tid, img))

    def one(job):
        tid, img = job
        try:
            req = urllib.request.Request(img, headers={"User-Agent": "Mozilla/5.0 (agent-catalog-refresh)"})
            with urllib.request.urlopen(req, timeout=90) as resp:
                im = Image.open(io.BytesIO(resp.read())).convert("RGB")
            im.thumbnail((120, 160))
            im.save(os.path.join(d, tid + ".webp"), "WEBP", quality=60, method=6)
            time.sleep(0.3)
            return True
        except Exception as e:
            print(f"  thumbnail gagal {tid}: {e}", file=sys.stderr)
            return False

    from concurrent.futures import ThreadPoolExecutor
    made = 0
    print(f"Thumbnail perlu dibuat: {len(todo)}")
    with ThreadPoolExecutor(max_workers=4) as ex:
        for n, ok in enumerate(ex.map(one, todo), 1):
            made += ok
            if n % 100 == 0:
                print(f"  thumbnail {n}/{len(todo)}", flush=True)
    print(f"Thumbnail baru: {made}")


def main():
    rows, seen = [], set()
    for view in VIEWS:
        page = 1
        while True:
            d = post({"view": view, "category": "search", "title": "", "search": None,
                      "filters": None, "sort": {"type": "latest", "orderBy": None},
                      "limit": LIMIT, "page": page})
            items = d.get("products") or []
            print(f"{view} halaman {page}: {len(items)} (jumlah {d.get('total_modules')})")
            for p in items:
                if p["code"] in seen:
                    continue
                seen.add(p["code"])
                tg = p.get("taggings") or {}
                cats = tg.get("Categories") or []
                levels = tg.get("Levels") or []
                rows.append({
                    "code": p["code"],
                    "name": p["name"],
                    "product_type": p.get("product_type"),
                    "jenis": jenis(p["name"], cats) or (["Modul"] if p.get("product_type") == "Modules" else [p.get("product_type") or ""]),
                    "categories": cats,
                    "levels": levels,
                    "subjects": tg.get("Subjects") or [],
                    "assessments": tg.get("Assessments") or [],
                    "schools": tg.get("Schools") or [],
                    "variation": p.get("variation"),
                    "price": p.get("base_price"),
                    "selling_price": p.get("base_selling_price"),
                    "percent_off": p.get("base_percent_off"),
                    "image": p.get("image"),
                    "url": f"{BASE}/{(p.get('product_type') or view).lower()}/{p['code']}/details/{p['slug']}",
                })
            if len(items) < LIMIT:
                break
            page += 1
            time.sleep(DELAY)
        time.sleep(DELAY)

    stamp = datetime.now(timezone.utc).isoformat(timespec="seconds")
    with open(os.path.join(OUT, "products.json"), "w", encoding="utf-8") as f:
        json.dump({"updated": stamp, "count": len(rows), "products": rows}, f, ensure_ascii=False, indent=1)
    make_thumbs(rows)
    # products.js: versi ringkas untuk page (medan pendek, hanya yang digunakan)
    slim = [{"c": r["code"], "n": r["name"], "u": r["url"][len(BASE) + 1:],
             "l": r["levels"], "s": r["subjects"], "g": r["categories"], "j": r["jenis"],
             "a": r["assessments"], "p": r["selling_price"],
             "i": r["thumb"]} for r in rows]
    with open(os.path.join(OUT, "products.js"), "w", encoding="utf-8") as f:
        f.write("window.PRODUCTS_DATA=")
        json.dump({"updated": stamp, "count": len(rows), "products": slim}, f, ensure_ascii=False, separators=(",", ":"))
        f.write(";\n")
    cols = list(rows[0].keys())
    with open(os.path.join(OUT, "products.csv"), "w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=cols)
        w.writeheader()
        for r in rows:
            w.writerow({k: " | ".join(v) if isinstance(v, list) else v for k, v in r.items()})
    print(f"Siap: {len(rows)} produk ({stamp})")


if __name__ == "__main__":
    main()
