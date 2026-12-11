#!/usr/bin/env python3
"""Dump data KFA (SATUSEHAT) ke Excel. Contoh: python3 kfa_dump.py --limit 200  |  python3 kfa_dump.py --all --prod"""
import argparse, http.client, json, ssl, time, urllib.error, urllib.parse, urllib.request
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime
from pathlib import Path

import certifi
from openpyxl import Workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Font

ROOT = Path(__file__).parent

def use_environment(name):
    """"sandbox" memakai .env, "production" memakai .env.prod. Output dan cache dipisah."""
    global ENVIRONMENT, HOST, ENV_FILE, OUT, CACHE
    host, env_file = {"sandbox": ("https://api-satusehat-stg.dto.kemkes.go.id", ".env"),
                      "production": ("https://api-satusehat.kemkes.go.id", ".env.prod")}[name]
    ENVIRONMENT, HOST, ENV_FILE = name, host, ROOT / env_file
    OUT = ROOT / "output" / name
    CACHE = OUT / ".cache_farmasi_detail.jsonl"  # progres --all, agar bisa dilanjutkan


use_environment("sandbox")
WORKERS = 4  # request detail paralel; batas laju API tidak didokumentasikan

ALKES_COLS = {"KFA Code": 14, "Nama Alkes KFA": 50, "Kategori": 38, "Sub Kategori": 47, "Jenis": 32,
              "Sub Jenis": 20, "Kelas Risiko": 9, "Izin Edar": 27, "Satuan": 9, "Status": 12}
FARMASI_COLS = {"POAK Code (94)": 15, "Nama POAK (Kemasan)": 21, "POA Code (93)": 14, "Nama POA (Aktual)": 39,
                "Produsen (Manufaktur)": 22, "Pendaftar (Registrar)": 20, "POV Code (92)": 14,
                "Nama POV (Virtual)": 39, "BZA Code (91)": 23, "Zat Aktif & Kekuatan": 36,
                "Harga (Rp)": 10, "Status": 12}


def status(item):
    return "Aktif" if item.get("active") else "Tidak Aktif"


def alkes_row(t):
    name = lambda key: (t.get(key) or {}).get("name")
    return [t.get("kfa_code"), t.get("name"), name("kategori"), name("sub_kategori"), name("jenis"),
            name("sub_jenis"), t.get("med_dev_kelas_risiko"), name("klasifikasi_izin"), t.get("uom_name"),
            status(t)]


def farmasi_rows(p):
    """Satu produk (93) menjadi satu baris per kemasan (94)."""
    pov = p.get("product_template") or {}
    zat = p.get("active_ingredients") or []
    codes = "; ".join(z["kfa_code"] for z in zat if z.get("kfa_code"))
    strengths = "; ".join(" ".join(filter(None, [z.get("zat_aktif"), z.get("kekuatan_zat_aktif")])) for z in zat)
    rows = []
    for k in p.get("packaging_ids") or []:
        if not k.get("kfa_code"):  # API mengirim kemasan kosong untuk produk tanpa kemasan
            continue
        price = k.get("pack_price") or 0  # file contoh menulis 0, bukan kosong
        if isinstance(price, float) and price.is_integer():
            price = int(price)
        rows.append([k.get("kfa_code"), k.get("name"), p.get("kfa_code"), p.get("name"), p.get("manufacturer"),
                     p.get("registrar"), pov.get("kfa_code"), pov.get("name"), codes, strengths, price, status(p)])
    return rows


class Api:
    def __init__(self):
        env = {}
        for line in ENV_FILE.read_text(encoding="utf-8-sig").splitlines():  # -sig: Notepad menambah BOM
            if "=" in line and not line.lstrip().startswith("#"):
                k, v = line.split("=", 1)
                env[k.strip()] = v.strip().strip("\"'")
        self.creds = {"client_id": env["KFA_CLIENT_ID"], "client_secret": env["KFA_CLIENT_SECRET"]}
        # CA sistem ditambah certifi: sebagian instalasi Python tidak mengenal root sertifikat sandbox
        self.tls = ssl.create_default_context()
        self.tls.load_verify_locations(certifi.where())
        self.token = None

    def send(self, path, data=None, headers=None):
        req = urllib.request.Request(HOST + path, data=data, headers={"User-Agent": "kfa-dump", **(headers or {})})
        with urllib.request.urlopen(req, timeout=60, context=self.tls) as res:
            return json.load(res)

    def login(self):
        res = self.send("/oauth2/v1/accesstoken?grant_type=client_credentials",
                        urllib.parse.urlencode(self.creds).encode(),
                        {"Content-Type": "application/x-www-form-urlencoded"})
        self.token = res["access_token"]

    def call(self, path, body=None):
        for attempt in range(4):
            try:
                if not self.token:
                    self.login()
                headers = {"Authorization": f"Bearer {self.token}"}
                if body is not None:
                    headers["Content-Type"] = "application/json"
                return self.send(path, None if body is None else json.dumps(body).encode(), headers)
            except urllib.error.HTTPError as e:
                if e.code == 401:
                    self.token = None
                elif e.code != 429 and e.code < 500:
                    raise
                error = e
            except (OSError, http.client.HTTPException, ValueError) as e:  # jaringan / respons bukan JSON
                error = e
            time.sleep(2 ** attempt)
        raise error


def dump_alkes(api, limit):
    """limit=None berarti semua. API hanya mengirim yang aktif kalau `active` tidak diisi."""
    rows = {}
    for active in (True, False):
        page, total = 1, 0
        while limit is None or len(rows) < limit:
            res = api.call("/kfa-v3/alkes/template", {"page": page, "size": 100, "active": active})
            # data ada di tingkat atas, bukan meta.data seperti contoh di dokumentasi
            data = res.get("data")
            if not data:
                break
            total = res["meta"]["item_count"]
            rows.update((t["kfa_code"], alkes_row(t)) for t in data)
            if page % 20 == 0:
                print(f"  alkes: {len(rows)} baris", flush=True)
            page += 1
        if limit is None:
            print(f"  alkes active={active}: API melaporkan {total}")
    return list(rows.values())[:limit]


def load_cache():
    cache = {}
    if CACHE.exists():
        for line in CACHE.read_text().splitlines():
            try:
                entry = json.loads(line)
                cache[entry["code"]] = entry["result"]
            except ValueError:  # baris kosong atau terpotong saat proses dihentikan
                pass
    return cache


def dump_farmasi(api, limit):
    full = limit is None
    cache = load_cache() if full else {}
    if cache:
        print(f"  melanjutkan: {len(cache)} produk sudah tersimpan")

    def fetch(code):
        # daftar tidak memuat packaging_ids, jadi harus ambil detail per produk
        query = urllib.parse.urlencode({"identifier": "kfa", "code": code})
        try:
            return code, api.call("/kfa-v2/products?" + query).get("result") or {}, None
        except urllib.error.HTTPError as e:
            return code, None, e.code

    rows, seen, failed, empty, page, total, passes = [], set(), [], 0, 1, 0, 1
    if full:
        CACHE.parent.mkdir(parents=True, exist_ok=True)
    with ThreadPoolExecutor(WORKERS) as pool:
        while full or len(rows) < limit:
            res = api.call(f"/kfa-v2/products/all?page={page}&size=100&product_type=farmasi")
            data = (res.get("items") or {}).get("data")
            if not data:
                # daftar bisa bergeser selagi diambil, jadi sisir ulang kalau ada yang terlewat
                if full and len(seen) < total and passes < 3:
                    page, passes = 1, passes + 1
                    continue
                break
            total = res["total"]
            codes = [c for c in dict.fromkeys(i.get("kfa_code") for i in data) if c not in seen]
            seen.update(codes)
            fetched = list(pool.map(fetch, [c for c in codes if c not in cache]))
            new = {code: result for code, result, error in fetched if error is None}
            failed += [(code, error) for code, _, error in fetched if error is not None]
            if full and new:
                with CACHE.open("a") as f:
                    f.write("\n" + "".join(json.dumps({"code": c, "result": r}) + "\n" for c, r in new.items()))
            cache.update(new)
            for code in codes:
                if code in cache:
                    product = farmasi_rows(cache[code])
                    empty += not product
                    rows += product
            if page % 10 == 0:
                print(f"  farmasi: {len(seen)}/{total} produk, {len(rows)} baris", flush=True)
            page += 1
    print(f"  farmasi: API melaporkan {total} produk, diproses {len(seen)}, "
          f"tanpa kemasan {empty}, gagal {len(failed)}")
    for code, error in failed[:20]:
        print(f"    gagal {code!r}: HTTP {error}")
    if full and not failed:
        CACHE.unlink(missing_ok=True)
    elif full:
        print("    jalankan lagi dengan --all untuk mencoba ulang yang gagal")
    return rows[:limit]


def output_path(content, fetched_at):
    """Contoh: output/sandbox/kfa_alkes_template_sandbox_2026-12-11_1556WIB.xlsx"""
    zone = fetched_at.tzname() or ""
    if not (zone.isalpha() and len(zone) <= 5):  # Windows memberi nama panjang berspasi
        zone = f"{fetched_at:%z}"
    return OUT / f"kfa_{content}_{ENVIRONMENT}_{fetched_at:%Y-%m-%d_%H%M}{zone}.xlsx"


def write_xlsx(path, sheet, cols, rows):
    wb = Workbook()
    ws = wb.active
    ws.title = sheet
    ws.append(list(cols))
    for cell, width in zip(ws[1], cols.values()):
        cell.font = Font(bold=True)
        ws.column_dimensions[cell.column_letter].width = width
    for r, row in enumerate(rows, start=2):
        for c, value in enumerate(row, start=1):
            if value is None or value == "" or value is False:
                continue
            cell = ws.cell(r, c, ILLEGAL_CHARACTERS_RE.sub("", str(value))[:32767])
            cell.data_type = "s"  # nama yang diawali "=" tidak boleh jadi formula
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    print(f"{path.relative_to(ROOT)}: {len(rows)} baris")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--limit", type=int, default=200, help="jumlah baris per file (default 200)")
    parser.add_argument("--all", action="store_true", help="ambil semua data (abaikan --limit)")
    parser.add_argument("--prod", action="store_true", help="ambil dari produksi memakai .env.prod")
    args = parser.parse_args()
    use_environment("production" if args.prod else "sandbox")
    limit = None if args.all else args.limit
    api = Api()
    for content, sheet, cols, dump in (
            ("alkes_template", "Master Alkes KFA", ALKES_COLS, dump_alkes),
            ("farmasi_kemasan", "KFA Farmasi Mapping", FARMASI_COLS, dump_farmasi)):
        rows = dump(api, limit)
        fetched_at = datetime.now().astimezone()  # waktu data selesai diambil
        write_xlsx(output_path(content, fetched_at), sheet, cols, rows)
