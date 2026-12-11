from datetime import datetime, timedelta, timezone

from kfa_dump import farmasi_rows, output_path

for name, expected in (("WIB", "_1556WIB.xlsx"), ("SE Asia Standard Time", "_1556+0700.xlsx")):
    when = datetime(2026, 12, 11, 15, 56, tzinfo=timezone(timedelta(hours=7), name))
    assert output_path("x", when).name.endswith(expected), "nama file harus aman di semua OS"

rows = farmasi_rows({
    "kfa_code": "93", "name": "Obat", "active": False,
    "active_ingredients": [{"kfa_code": "91a", "zat_aktif": "A", "kekuatan_zat_aktif": "1 mg"},
                           {"kfa_code": "91b", "zat_aktif": "B", "kekuatan_zat_aktif": None}],
    "packaging_ids": [{"kfa_code": "94a", "name": "Dus", "pack_price": 58000.0},
                      {"kfa_code": "94b", "name": "Botol", "pack_price": None},
                      {"kfa_code": None}],
})
assert [r[0] for r in rows] == ["94a", "94b"], "kemasan tanpa kode harus dibuang"
assert rows[0][8:] == ["91a; 91b", "A 1 mg; B", 58000, "Tidak Aktif"]
assert rows[1][10] == 0
print("OK")
