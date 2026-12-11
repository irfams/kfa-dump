# KFA Dump

Alat baris perintah untuk mengunduh data **Kamus Farmasi dan Alat Kesehatan (KFA)** dari API SATUSEHAT ke file Excel untuk pemetaan data di sistem fasyankes.

> Proyek komunitas, **tidak berafiliasi** dengan Kementerian Kesehatan RI atau SATUSEHAT.

| File yang dihasilkan | Satu baris mewakili | Jumlah (produksi, 11 Des 2026) |
|---|---|---|
| Alat kesehatan | satu template alkes (kode `32…`) | 21.423 baris |
| Farmasi | satu kemasan obat (kode `94…`) | 29.918 baris |

Kode KFA farmasi punya empat tingkat, dikenali dari dua angka pertamanya:

| Awalan | Singkatan di kolom | Arti |
|---|---|---|
| `91` | BZA | zat aktif |
| `92` | POV | produk virtual (zat, kekuatan, dan bentuk sediaan, tanpa merek) |
| `93` | POA | produk aktual (merek atau produsen tertentu) |
| `94` | POAK | kemasan dari produk aktual |

## Daftar isi

- [Mulai cepat](#mulai-cepat)
- [Cara pakai](#cara-pakai)
- [Format hasil](#format-hasil)
- [Perilaku saat gagal atau terputus](#perilaku-saat-gagal-atau-terputus)
- [Catatan tentang data dan API](#catatan-tentang-data-dan-api)
- [Troubleshooting](#troubleshooting)
- [Kontribusi](#kontribusi)
- [Keamanan](#keamanan)
- [Disclaimer](#disclaimer)
- [Lisensi](#lisensi)

## Mulai cepat

**Yang dibutuhkan:** Python 3 dan kredensial API SATUSEHAT (client ID dan client secret). Cara mendapatkannya ada di [dokumentasi KFA](https://satusehat.kemkes.go.id/platform/docs/id/master-data/kfa/rest-api-kfa/).

Diuji dengan Python 3.14 di macOS. Linux dan Windows belum diuji langsung.

Clone repositori ini, lalu masuk ke foldernya:

```bash
git clone https://github.com/irfans18/kfa-dump.git
```

```bash
cd kfa-dump
```

### macOS / Linux

```bash
python3 -m venv .venv
```

```bash
source .venv/bin/activate
```

```bash
pip install -r requirements.txt
```

```bash
cp .env.example .env
```

### Windows (PowerShell)

```powershell
py -m venv .venv
```

```powershell
.venv\Scripts\Activate.ps1
```

```powershell
pip install -r requirements.txt
```

```powershell
copy .env.example .env
```

Di Windows, ganti `python3` pada contoh di bawah dengan `python`.

### Isi kredensial

Buka `.env` dan isi:

```
KFA_CLIENT_ID=isi_client_id
KFA_CLIENT_SECRET=isi_client_secret
```

Lalu coba ambil 5 baris:

```bash
python3 kfa_dump.py --limit 5
```

Hasilnya muncul di `output/sandbox/`.

## Cara pakai

| Perintah | Hasil |
|---|---|
| `python3 kfa_dump.py` | Sampel 200 baris per file dari sandbox |
| `python3 kfa_dump.py --limit 50` | Sampel 50 baris |
| `python3 kfa_dump.py --all` | Semua data dari sandbox |
| `python3 kfa_dump.py --all --prod` | Semua data dari produksi |

| Opsi | Fungsi |
|---|---|
| `--limit N` | Jumlah baris per file (default 200) |
| `--all` | Ambil semua data, abaikan `--limit` |
| `--prod` | Pakai produksi |

| Lingkungan | File kredensial | Host |
|---|---|---|
| Sandbox (default) | `.env` | `api-satusehat-stg.dto.kemkes.go.id` |
| Produksi (`--prod`) | `.env.prod` | `api-satusehat.kemkes.go.id` |

Untuk produksi, salin `.env.example` menjadi `.env.prod` dan isi dengan kredensial produksi.

Dump penuh makan waktu sekitar 20 menit, hampir semuanya untuk farmasi.

Alkes aktif diambil lebih dulu, jadi sampel di bawah 19.849 baris hanya berisi alkes aktif (angka per 11 Des 2026).

## Format hasil

```
output/
├── sandbox/
└── production/
    ├── kfa_alkes_template_production_2026-12-11_1711WIB.xlsx
    └── kfa_farmasi_kemasan_production_2026-12-11_1731WIB.xlsx
```

Nama file: `kfa_<jenis data>_<lingkungan>_<tanggal>_<jam><zona>.xlsx`, dengan waktu saat data selesai diambil. Semua nilai disimpan sebagai teks, supaya kode tidak berubah jadi angka dan nama yang diawali `=` tidak dianggap formula.

### Alat kesehatan (sheet `Master Alkes KFA`)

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

### Farmasi (sheet `KFA Farmasi Mapping`)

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

Produk tanpa kemasan tidak menjadi baris (4.404 produk pada 11 Des 2026).

## Perilaku saat gagal atau terputus

- Token diperbarui otomatis saat kedaluwarsa.
- Request dicoba maksimal 4 kali dengan jeda bertambah untuk error jaringan, HTTP 429, dan 5xx.
- Detail farmasi diambil 4 request sekaligus (`WORKERS` di `kfa_dump.py`).
- Dump farmasi penuh bisa dilanjutkan kalau terputus. Pada `--all`, detail farmasi disimpan di `output/<lingkungan>/.cache_farmasi_detail.jsonl`. Jalankan perintah yang sama untuk melanjutkan. Cache dihapus otomatis setelah selesai tanpa kegagalan. Alkes selalu diambil dari awal.
- Kalau daftar produk bergeser selagi diambil dan ada yang terlewat, daftar disisir lagi (maksimal 3 putaran). Bagian ini belum teruji lewat dump penuh.

Cache lama berarti data lama, walaupun nama file memakai waktu baru. Hapus file cache kalau ingin mengambil ulang semuanya.

Setelah selesai, cek ringkasan di terminal: jumlah `diproses` harus sama dengan yang dilaporkan API, dan `gagal` harus 0.

## Catatan tentang data dan API

Data disalin apa adanya dari API. Yang perlu diperhatikan sebelum impor ke database:

- Sekitar 47 **kode kemasan ganda** di farmasi, jadi kode `94…` tidak bisa dianggap unik.
- Sekitar 36% baris farmasi **berharga 0**.
- **Urutan zat aktif** bisa berubah dari waktu ke waktu. Urutkan dulu saat membandingkan.
- Sebagian baris tidak punya produsen, pendaftar, kategori, atau sub jenis.

Perilaku API yang berbeda dari dokumentasi resminya:

- Respons alkes menaruh data di `data` tingkat atas, bukan `meta.data`.
- Tanpa parameter `active`, endpoint alkes hanya mengembalikan yang aktif.
- Daftar produk farmasi tidak memuat `packaging_ids`, sehingga detail harus diambil per produk.

## Troubleshooting

| Gejala | Penyebab dan solusi |
|---|---|
| `FileNotFoundError: .env` atau `.env.prod` | File kredensial belum dibuat |
| `KeyError: 'KFA_CLIENT_ID'` | Nama variabel di file kredensial salah |
| `HTTP Error 401` terus-menerus | Client ID/secret salah, atau kredensial tertukar antara sandbox dan produksi |
| `CERTIFICATE_VERIFY_FAILED` | `pip install -U certifi`. Kalau ada proxy kantor yang menyadap TLS, pasang CA-nya di sistem. Jangan matikan verifikasi sertifikat |
| `ModuleNotFoundError` | Aktifkan venv, lalu `pip install -r requirements.txt` |
| Ada produk `gagal` di ringkasan | Jalankan ulang perintah `--all` yang sama |

## Kontribusi

Issue dan pull request diterima. Laporan hasil uji di Linux atau Windows sangat membantu.

Sebelum mengirim pull request, jalankan tes (tidak memanggil API):

```bash
python3 test_kfa_dump.py
```

| Path | Isi |
|---|---|
| `kfa_dump.py` | Script utama |
| `test_kfa_dump.py` | Tes |
| `.env.example` | Contoh file kredensial |
| `requirements.txt` | Dependensi Python |

Jangan sertakan kredensial atau hasil dump di issue maupun pull request.

## Keamanan

Kredensial SATUSEHAT bersifat rahasia dan terikat pada satu Organization ID. File `.env` dan `.env.prod` sudah diabaikan lewat `.gitignore`. Kalau kredensial pernah terekspos, segera minta penggantian ke pengelola SATUSEHAT Platform.

## Disclaimer

Data KFA dikelola oleh Kementerian Kesehatan RI, dan penggunaannya tunduk pada ketentuan SATUSEHAT Platform. Alat ini disediakan apa adanya; periksa hasilnya sebelum dipakai untuk keperluan klinis atau transaksi.

## Lisensi

[MIT](LICENSE). Lisensi ini berlaku untuk kode, bukan untuk data KFA yang diunduh.
