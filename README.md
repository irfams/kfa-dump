# KFA Dump

Mengambil data **Kamus Farmasi dan Alat Kesehatan (KFA)** dari API SATUSEHAT dan menyimpannya ke Excel, dengan format yang sama seperti file di `reference/`.

| Hasil | Satu baris mewakili | Perkiraan jumlah (produksi, 11 Des 2026) |
|---|---|---|
| Alkes | satu template alat kesehatan (kode `32…`) | 21.423 baris |
| Farmasi | satu kemasan obat (kode `94…`) | 29.918 baris |

## Kebutuhan

- **Python 3** (diuji dengan 3.14.2 di macOS). Linux dan Windows didukung oleh kodenya, tetapi belum diuji langsung.
- Paket di `requirements.txt`: `openpyxl` dan `certifi`.
- **Kredensial API SATUSEHAT** (client ID dan client secret), lihat [dokumentasi KFA](https://satusehat.kemkes.go.id/platform/docs/id/master-data/kfa/rest-api-kfa/).

## Instalasi

macOS / Linux:

```bash
python3 -m venv .venv
```

```bash
source .venv/bin/activate
```

```bash
pip install -r requirements.txt
```

Windows (PowerShell):

```powershell
py -m venv .venv
```

```powershell
.venv\Scripts\Activate.ps1
```

```powershell
pip install -r requirements.txt
```

Di Windows, ganti `python3` pada contoh-contoh di bawah dengan `python`.

## Konfigurasi

Salin `.env.example` menjadi file kredensial, lalu isi nilainya:

```bash
cp .env.example .env
```

```bash
cp .env.example .env.prod
```

| Lingkungan | File | Host |
|---|---|---|
| Sandbox (default) | `.env` | `api-satusehat-stg.dto.kemkes.go.id` |
| Produksi (`--prod`) | `.env.prod` | `api-satusehat.kemkes.go.id` |

Isi keduanya sama formatnya:

```
KFA_CLIENT_ID=isi_client_id
KFA_CLIENT_SECRET=isi_client_secret
```

> Kredensial bersifat rahasia. Jangan di-commit atau dibagikan. File `.env*` sudah diabaikan lewat `.gitignore`.

## Cara pakai

Jalankan dari folder proyek.

Sampel 200 baris per file dari sandbox:

```bash
python3 kfa_dump.py
```

Sampel dengan jumlah tertentu:

```bash
python3 kfa_dump.py --limit 50
```

Dump penuh dari sandbox:

```bash
python3 kfa_dump.py --all
```

Dump penuh dari produksi:

```bash
python3 kfa_dump.py --all --prod
```

| Opsi | Fungsi |
|---|---|
| `--limit N` | Jumlah baris per file (default 200) |
| `--all` | Ambil semua data, abaikan `--limit` |
| `--prod` | Pakai produksi dan `.env.prod` |

Setiap run mengambil alkes dulu, lalu farmasi. Dump penuh makan waktu sekitar 20 menit, hampir semuanya untuk farmasi.

Mode sampel hanya berisi alkes yang aktif (yang aktif diambil lebih dulu). Alkes tidak aktif baru masuk pada dump penuh.

## Hasil

```
output/
├── sandbox/
└── production/
    ├── kfa_alkes_template_production_2026-12-11_1711WIB.xlsx
    └── kfa_farmasi_kemasan_production_2026-12-11_1731WIB.xlsx
```

Format nama: `kfa_<jenis data>_<lingkungan>_<tanggal>_<jam><zona>.xlsx`. Waktunya adalah saat data selesai diambil. File lama tidak ditimpa, kecuali dua run selesai di menit yang sama.

Semua nilai disimpan sebagai teks, supaya kode tidak berubah jadi angka dan nama yang diawali `=` tidak dianggap formula.

### Kolom alkes (sheet `Master Alkes KFA`)

Sumber: `POST /kfa-v3/alkes/template`

| Kolom | Field API |
|---|---|
| KFA Code | `kfa_code` |
| Nama Alkes KFA | `name` |
| Kategori | `kategori.name` |
| Sub Kategori | `sub_kategori.name` |
| Jenis | `jenis.name` |
| Sub Jenis | `sub_jenis.name` |
| Kelas Risiko | `med_dev_kelas_risiko` |
| Izin Edar | `klasifikasi_izin.name` |
| Satuan | `uom_name` |
| Status | `active` → `Aktif` / `Tidak Aktif` |

### Kolom farmasi (sheet `KFA Farmasi Mapping`)

Sumber: `GET /kfa-v2/products/all?product_type=farmasi` untuk daftar produk, lalu `GET /kfa-v2/products?identifier=kfa&code=…` per produk untuk mendapatkan kemasannya.

| Kolom | Field API (dari detail produk) |
|---|---|
| POAK Code (94) | `packaging_ids[].kfa_code` |
| Nama POAK (Kemasan) | `packaging_ids[].name` |
| POA Code (93) | `kfa_code` |
| Nama POA (Aktual) | `name` |
| Produsen (Manufaktur) | `manufacturer` |
| Pendaftar (Registrar) | `registrar` |
| POV Code (92) | `product_template.kfa_code` |
| Nama POV (Virtual) | `product_template.name` |
| BZA Code (91) | `active_ingredients[].kfa_code`, digabung `; ` |
| Zat Aktif & Kekuatan | `zat_aktif` + `kekuatan_zat_aktif`, digabung `; ` |
| Harga (Rp) | `packaging_ids[].pack_price`, `0` jika kosong |
| Status | `active` milik produk → `Aktif` / `Tidak Aktif` |

Produk tanpa kemasan tidak menjadi baris (4.404 produk pada dump 11 Des 2026).

## Ketahanan proses

- **Token** diambil otomatis dan diperbarui saat kedaluwarsa (HTTP 401).
- **Retry** sampai 4 kali dengan jeda bertambah untuk error jaringan, HTTP 429, dan 5xx.
- **Paralel:** detail farmasi diambil 4 request sekaligus (`WORKERS` di `kfa_dump.py`).
- **Resume:** pada `--all`, detail farmasi disimpan di `output/<lingkungan>/.cache_farmasi_detail.jsonl`. Jika proses terputus, jalankan perintah yang sama untuk melanjutkan. Cache dihapus otomatis setelah selesai tanpa kegagalan. Alkes selalu diambil dari awal.
- **Sisir ulang:** jika jumlah produk yang diproses kurang dari yang dilaporkan API (daftar bergeser selagi diambil), daftar disisir lagi, maksimal 3 putaran. Bagian ini belum teruji lewat dump penuh.

Untuk memaksa data farmasi diambil ulang seluruhnya, hapus file cache tersebut sebelum menjalankan `--all`. Cache lama berarti data lama, walaupun nama file memakai waktu baru.

Setelah selesai, cek baris ringkasan di terminal: jumlah `diproses` harus sama dengan yang dilaporkan API, dan `gagal` harus 0.

## Catatan kualitas data

Berasal dari API, disalin apa adanya:

- Sekitar 47 **kode kemasan ganda** di farmasi. Jangan anggap kode `94…` unik saat impor ke database.
- Sekitar 36% baris farmasi **berharga 0**.
- **Urutan zat aktif** dari API tidak selalu sama dengan file contoh. Saat membandingkan, urutkan dulu.
- Sebagian produk tidak punya produsen atau pendaftar, dan sebagian alkes tidak punya kategori atau sub jenis.

Perbandingan rinci dengan file contoh ada di [output/gap_analysis_sandbox_2026-12-11.md](output/gap_analysis_sandbox_2026-12-11.md). Angkanya dari sandbox, dan selisih di produksi hampir sama.

## Beda API asli dengan dokumentasi

- Respons alkes menaruh data di `data` tingkat atas, bukan `meta.data`.
- Tanpa parameter `active`, endpoint alkes hanya mengembalikan yang aktif. Script meminta `true` dan `false` terpisah.
- Daftar produk farmasi tidak memuat `packaging_ids`, sehingga detail harus diambil per produk.

## Tes

```bash
python3 test_kfa_dump.py
```

Mencetak `OK` jika konversi produk farmasi ke baris Excel benar. Tes ini tidak memanggil API.

## Troubleshooting

| Gejala | Penyebab dan solusi |
|---|---|
| `FileNotFoundError: .env` atau `.env.prod` | File kredensial belum ada di folder proyek |
| `KeyError: 'KFA_CLIENT_ID'` | Nama variabel di file kredensial salah |
| `HTTP Error 401` terus-menerus | Client ID/secret salah, atau kredensial sandbox dipakai di produksi (atau sebaliknya) |
| `CERTIFICATE_VERIFY_FAILED` | Perbarui certifi (`pip install -U certifi`). Jika ada proxy kantor yang menyadap TLS, pasang CA-nya di sistem. Jangan matikan verifikasi sertifikat |
| `ModuleNotFoundError` | Aktifkan venv, lalu `pip install -r requirements.txt` |
| Ada produk `gagal` di ringkasan | Jalankan ulang perintah `--all` yang sama |

## Struktur proyek

| Path | Isi |
|---|---|
| `kfa_dump.py` | Script utama |
| `test_kfa_dump.py` | Tes |
| `.env.example` | Contoh file kredensial |
| `.env`, `.env.prod` | Kredensial (rahasia, tidak masuk git) |
| `requirements.txt` | Dependensi Python |
| `reference/` | File contoh format acuan |
| `output/` | Hasil dump dan laporan |
