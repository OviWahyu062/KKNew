"""Monitoring Persediaan BIMA. Jalankan dengan streamlit run app.py pada Python 3.12."""
import calendar
import datetime as dt
import io
import re

import streamlit as st

# Pembaca Excel, pemetaan sumber dan ekspor
TR = "Material Nama Unit Plant Site Gerak PO Dokumen Posting Qty Nilai Quantity Jenis"
TC = [0, 1, 2, 3, 4, 5, 7, 9, 10, 14, 15, 17]
S = {
    "MB5B": (
        "1. Inventory",
        1,
        [2, 3, 4, 5, 6, 7, 12],
        "Material Nama Unit Plant Qty Nilai Jenis",
    ),
    "MB51": ("Mutasi Persediaan", 1, TC + [31], TR),
    "Material": ("Master Material", 1, [0, 6, 7], "Material Kategori Subkategori"),
    "Plant": ("Plant", 1, [0, 1, 5, 6], "Plant Site Gudang Area"),
    "Awal": ("3. Mutasi Persediaan", 2, [1, 2], "Site Saldo"),
    "Riwayat": ("mutasi", 1, TC + [37], TR),
    "Lokasi": ("Update Dashboard Persediaan", 1, [1, 2, 0], "Plant Gudang Area"),
    "Centra": ("DATA CENTRA", 1, [5, 7, 32, 38], "Material Gudang Tanggal Peralihan"),
    "ME5A": ("ME5A", 1, [7, 31], "PO Vendor"),
    "ZMM078": ("ZMM078", 1, [3, 9, 15, 2], "PO Material Plant Dasar"),
    "AwalSerap": (
        "REKAP SITE",
        5,
        list(range(4, 20)),
        "Tahun Area Site Saldo " + " ".join("M" + str(i) for i in range(1, 13)),
    ),
    "Target": (
        "REKAP NILAI SITE & AREA",
        5,
        list(range(18, 32)),
        "Area Site " + " ".join("M" + str(i) for i in range(1, 13)),
    ),
    "AwalNon": (
        "PENYERAPAN BULANAN",
        4,
        [0, 1] + list(range(2, 36, 3)),
        "Area Site " + " ".join("M" + str(i) for i in range(12)),
    ),
    "Cakupan": (
        "PENYERAPAN BULANAN",
        4,
        [0, 1] + list(range(3, 34, 3)),
        "Area Site " + " ".join("M" + str(i) for i in range(1, 12)),
    ),
    "Plan": (
        "PLAN",
        6,
        [2, 3] + list(range(8, 38)) + [39],
        "Site Material " + " ".join("H" + str(i) for i in range(1, 31)) + " Alasan",
    ),
    "Minimum": (
        "Minimum Stock",
        1,
        list(range(1, 11)),
        "Site " + " ".join("M" + str(i) for i in range(4, 13)),
    ),
    "Tren": (
        "Data new",
        2,
        [3, 4] + list(range(5, 53)),
        "Gudang Tahun " + " ".join("W" + str(i) for i in range(1, 49)),
    ),
}


def kosong():
    import pandas as pd
    return {k: pd.DataFrame(columns=v[3].split()) for k, v in S.items()}


def pilih(k, raw):
    import pandas as pd
    sheet, start, idx, cols = S[k]
    raw = raw.fillna("")
    if k == "Lokasi":
        raw = raw.iloc[:65]
    if k in ("AwalNon", "Cakupan"):
        raw = raw.iloc[:64]
    if k == "Target":
        raw = raw.iloc[:76]
    if k == "Awal":
        raw = raw.iloc[:66]
    if k == "Tren":
        raw = raw.iloc[:132]
    x = raw.iloc[start:].reindex(columns=idx, fill_value="").copy()
    x.columns = cols.split()
    if k == "Cakupan":
        for c in x.columns[2:]:
            x[c] = x[c].astype("string").fillna("").str.strip().ne("").astype(int)
    if k == "AwalSerap":
        x = x[pd.to_numeric(x.Tahun, errors="coerce").notna()]
    if k == "Target":
        x = x[x.Area.astype(str).str.lower().str.startswith("area ")]
    if k == "Tren":
        x = x[(x.Gudang != "Total") & pd.to_numeric(x.Tahun, errors="coerce").notna()]
    return x[x.iloc[:, 0].astype("string").fillna("").str.strip().ne("")].reset_index(drop=True)


def baca(files, info=lambda x: None):
    import pandas as pd
    try:
        from python_calamine import CalamineWorkbook
    except ModuleNotFoundError as exc:
        if exc.name != "python_calamine":
            raise
        raise RuntimeError(
            "Pembaca Excel belum terpasang di server (python-calamine). "
            "Sertakan requirements.txt di folder app.py pada repository, "
            "lalu tunggu pemasangan dependensi sebelum mengunggah kembali."
        ) from exc
    data = kosong()
    asal = {}
    asal_template = {}
    pengganti = set()
    for file in files:
        file.seek(0)
        book = CalamineWorkbook.from_filelike(file)
        try:
            for name in book.sheet_names:
                for k, (sheet, _, _, cols) in S.items():
                    normalized_name = name.strip()
                    template = re.fullmatch(
                        r"input[\s_]+" + re.escape(k), normalized_name, flags=re.IGNORECASE
                    ) is not None
                    if not template and normalized_name != sheet:
                        continue
                    info("Membaca " + name)
                    sh = book.get_sheet_by_name(name)
                    if sh.height * sh.width > 45000000:
                        raise ValueError("Rentang terlalu besar di " + name)
                    if template and sh.start == (0, 0):
                        from itertools import islice
                        rows = iter(sh.iter_rows())
                        chunks = []
                        while batch := list(islice(rows, 8000)):
                            chunks.append(pd.DataFrame(batch))
                        if not chunks:
                            continue
                        raw = pd.concat(chunks, ignore_index=True)
                        del chunks
                    else:
                        raw = pd.DataFrame(sh.to_python(skip_empty_area=False))
                    if raw.empty:
                        continue
                    raw = raw.fillna("")
                    if template:
                        header = raw.iloc[0].astype(str).str.strip()
                        duplicate = header[header.ne("") & header.duplicated()].unique()
                        if len(duplicate):
                            raise ValueError(
                                f"{name}: nama kolom ganda: {', '.join(duplicate)}. "
                                "Gunakan satu kolom untuk setiap nama."
                            )
                        missing = [c for c in cols.split() if c not in header.values]
                        if missing:
                            raise ValueError(
                                f"{name}: kolom wajib belum tersedia: {', '.join(missing)}. "
                                "Gunakan template input yang sesuai."
                            )
                        raw.columns = header
                        x = raw.iloc[1:][cols.split()].copy()
                        x = x[x.iloc[:, 0].astype("string").fillna("").str.strip().ne("")]
                    else:
                        x = pilih(k, raw)
                    if x.empty:
                        continue
                    if k in asal:
                        if template and not asal_template[k]:
                            pengganti.add(k)
                        elif not template and asal_template[k]:
                            pengganti.add(k)
                            continue
                        else:
                            raise ValueError(
                                "Sumber ganda untuk " + k + ". Pilih satu versi."
                            )
                    data[k] = x.reset_index(drop=True)
                    asal[k] = name
                    asal_template[k] = template
                    del raw, sh
        finally:
            book.close()
    if not asal:
        raise ValueError(
            "Nama sheet tidak dikenali. Gunakan Input_MB5B / Input MB5B, "
            "Input_MB51 / Input MB51, atau nama sheet workbook asli."
        )
    if pengganti:
        info("Template pengganti dipakai untuk " + ", ".join(sorted(pengganti)))
    return data




# Perhitungan persediaan dan pemeriksaan
K = ["Material", "Plant", "Jenis"]
A = ["Area", "Site"]
UMUR = ["0–3 bulan", ">3–6 bulan", ">6–9 bulan", ">9–12 bulan", ">1 tahun"]
NP = "NON PENYELENGGARA"
MOV = {
    **dict.fromkeys(["101", "102"], "Pembelian"),
    **dict.fromkeys(["201", "202", "281", "282"], "Penjualan"),
    **dict.fromkeys(["122", "123"], "Retur"),
    **dict.fromkeys(["303", "304", "309"], "Transfer Stock"),
}


def angka(s):
    import numpy as np
    import pandas as pd
    missing = s.astype("string").fillna("").str.strip().eq("")
    x = pd.to_numeric(s.mask(missing), errors="coerce")
    finite = pd.Series(np.isfinite(x.to_numpy(dtype=float, na_value=np.nan)), index=s.index)
    bad = ~missing & (x.isna() | ~finite)
    if bad.any():
        raise ValueError(f"Kolom {s.name} harus berisi angka berhingga, periksa {s[bad].iloc[0]}")
    return x.fillna(0).astype(float)


def tanggal(s):
    import pandas as pd
    z = s.astype("string").fillna("").str.strip()
    mask = z.str.fullmatch(r"\d{5}(?:\.\d+)?")
    indo = z.str.fullmatch(r"\d{1,2}[-/]\d{1,2}[-/]\d{4}(?:[ T].*)?")
    y = pd.to_datetime(z.mask(mask | indo), format="mixed", dayfirst=False, errors="coerce")
    y.loc[indo] = pd.to_datetime(
        z[indo], dayfirst=True, format="mixed", errors="coerce"
    )
    y.loc[mask] = pd.to_datetime(z[mask].astype(float), unit="D", origin="1899-12-30", errors="coerce")
    return y.dt.normalize()


def ambil(x, ref, key, col):
    return x[key].map(ref.drop_duplicates(key).set_index(key)[col])


def total(x, key, cols):
    return x.groupby(key, as_index=False, dropna=False)[cols].sum()


def nilai(a, t):
    import numpy as np
    return np.select(
        [t <= 0, a >= t, a >= 0.9 * t, a >= 0.8 * t, a >= 0.7 * t],
        [0, 100, 90, 80, 70],
        60,
    )


def banding(x, y):
    return x.sub(y, fill_value=0)


def validasi_master(x, key, cols, nama):
    """Count conflicting keys; lookup keeps the original first-row source behavior."""
    if x.empty:
        return 0
    counts = x.groupby(key, dropna=False)[cols].nunique(dropna=False)
    conflict = counts.gt(1).any(axis=1)
    return int(conflict.sum())


def hitung(data, cut):
    import numpy as np
    import pandas as pd
    cut = pd.Timestamp(cut)
    if pd.isna(cut):
        raise ValueError("Tanggal posisi stok tidak valid.")
    cut = cut.normalize()
    yr, m = cut.year, cut.month
    D = kosong()
    for k, x in data.items():
        if k not in S:
            raise ValueError(f"Sumber {k} tidak dikenali.")
        if not isinstance(x, pd.DataFrame):
            raise ValueError(f"Sumber {k} harus berupa tabel.")
        if not x.columns.is_unique:
            raise ValueError(f"Sumber {k} memiliki nama kolom ganda.")
        expected = S[k][3].split()
        missing = [c for c in expected if c not in x.columns]
        if missing:
            raise ValueError(f"Sumber {k}: kolom wajib belum tersedia: {', '.join(missing)}.")
        D[k] = x[expected].copy()
    out = {}
    cek = []

    def cat(s, n):
        if n:
            cek.append([s, int(n)])

    for k, x in D.items():
        if k in ["MB5B", "MB51", "Riwayat"]:
            for col in ["Material", "Plant", "Qty", "Nilai", "Jenis"] + (
                ["Posting", "Quantity", "Gerak"] if k != "MB5B" else []
            ):
                if x[col].astype("string").fillna("").str.strip().eq("").any():
                    raise ValueError(
                        f"{k} memiliki {col} kosong. Lengkapi sebelum diproses."
                    )
        for c in x:
            if (
                c in ["Qty", "Nilai", "Quantity", "Saldo", "Tahun"]
                or c[0] in "MWH"
                and c[1:].isdigit()
            ):
                x[c] = angka(x[c])
            elif c in ["Posting", "Tanggal"]:
                x[c] = tanggal(x[c])
            else:
                x[c] = (
                    x[c]
                    .fillna("")
                    .astype(str)
                    .str.strip()
                    .str.replace(r"^([0-9]+)\.0$", r"\1", regex=True)
                )
        if k in ["MB5B", "MB51", "Riwayat"]:
            x["Jenis"] = x.Jenis.str.upper()
            invalid = ~x.Jenis.isin(["INV", "KON"])
            if invalid.any():
                raise ValueError(
                    f"{k}: Jenis harus INV atau KON, periksa {x.loc[invalid, 'Jenis'].iloc[0]!r}."
                )
    for source, key, cols in [
        ("Plant", ["Plant"], ["Site", "Gudang", "Area"]),
        ("Material", ["Material"], ["Kategori", "Subkategori"]),
        ("Lokasi", ["Plant"], ["Gudang", "Area"]),
        ("ME5A", ["PO"], ["Vendor"]),
    ]:
        cat(
            f"Master {source}: kunci dengan referensi berbeda; "
            "menggunakan baris pertama sesuai urutan sumber",
            validasi_master(D[source], key, cols, source),
        )
    # A blank transaction Site should use the known Plant master. Keep any
    # nonblank source Site unchanged, including the historical naming policy.
    for source in ["MB51", "Riwayat"]:
        x = D[source]
        x["Site"] = x.Site.where(
            x.Site.ne(""), ambil(x, D["Plant"], "Plant", "Site").fillna("")
        )
    for k in [
        "MB5B",
        "MB51",
        "Plant",
        "Awal",
        "Riwayat",
        "AwalSerap",
        "Target",
        "AwalNon",
        "Material",
        "Lokasi",
        "ME5A",
        "ZMM078",
    ]:
        if D[k].empty:
            cat("Sumber kosong: " + k, 1)
    for k in ["MB5B", "MB51", "Riwayat"]:
        x = D[k]
        if x.Jenis.eq("").any():
            raise ValueError(k + " memerlukan Jenis INV/KON.")
        if k != "MB5B" and x.Posting.isna().any():
            raise ValueError("Tanggal Posting tidak valid di " + k)
    inv, b, h, pl, loc = D["MB5B"], D["MB51"], D["Riwayat"], D["Plant"], D["Lokasi"]
    if inv.empty or b.empty:
        raise ValueError("MB5B dan MB51 diperlukan.")
    loc = pd.concat(
        [loc, pl[["Plant", "Gudang", "Area"]]], ignore_index=True
    ).drop_duplicates("Plant")
    for x in [inv, b]:
        for c in ["Area", "Gudang"]:
            x[c] = ambil(x, pl, "Plant", c).fillna("")
        for c in ["Kategori", "Subkategori"]:
            x[c] = ambil(x, D["Material"], "Material", c).fillna("")
        cat("Plant tanpa area " + ("MB5B" if x is inv else "MB51"), x.Area.eq("").sum())
    nama = pd.concat([b[["Plant", "Site"]], pl[["Plant", "Site"]]])
    nama = nama[nama.Site.ne("")].drop_duplicates("Plant")
    inv["Site"] = ambil(inv, nama, "Plant", "Site").fillna("")
    inv["Harga"] = inv.Nilai.div(inv.Qty.replace(0, np.nan)).fillna(0)
    cat("Kunci harga ganda, memakai baris pertama", inv.duplicated(K).sum())
    cat("Material tanpa kategori inventori", inv.Kategori.eq("").sum())
    out["Inventory"] = inv
    out["Stok per lokasi"] = total(inv, ["Area", "Gudang", "Plant"], ["Nilai"])
    out["Kategori"] = total(inv, ["Kategori", "Subkategori"], ["Nilai"])
    b = b[(b.Posting.dt.year == yr) & (b.Posting <= cut)].copy()
    if b.empty:
        raise ValueError(
            "MB51 tidak memuat transaksi pada tahun dan tanggal yang dipilih."
        )
    b["Bulan"] = b.Posting.dt.month
    b["Movement"] = b.Gerak.map(MOV).fillna("Lainnya")
    b["Tipe"] = np.where(b.Nilai < 0, "Out", "In")
    b["Masuk"] = b.Nilai.clip(lower=0)
    b["Keluar"] = (-b.Nilai).clip(lower=0)
    b["QtyJual"] = b.Qty.clip(upper=0)
    b["QtyBeli"] = b.Quantity.clip(lower=0)
    b["HargaBeli"] = b.Masuk.div(b.QtyBeli.replace(0, np.nan)).fillna(0)
    b["HargaJual"] = b.Keluar.div(b.QtyJual.replace(0, np.nan)).fillna(0)
    cat("Movement di luar daftar Excel", b.Movement.eq("Lainnya").sum())
    out["Transaksi"] = b
    mon = (
        b.groupby("Bulan")[["Masuk", "Keluar"]]
        .sum()
        .reindex(range(1, m + 1), fill_value=0)
    )
    mon["Akhir"] = D["Awal"].Saldo.sum() + (mon.Masuk - mon.Keluar).cumsum()
    mon["Awal"] = mon.Akhir - mon.Masuk + mon.Keluar
    mon["Perubahan"] = (mon.Akhir / mon.Awal.replace(0, np.nan) - 1).fillna(0)
    out["Mutasi bulanan"] = mon.reset_index()
    site = pd.concat(
        [
            D["Awal"].groupby("Site").Saldo.sum(),
            b.groupby("Site")[["Masuk", "Keluar"]].sum(),
            b.pivot_table(
                index="Site", columns="Movement", values="Nilai", aggfunc="sum"
            ),
            inv.groupby("Site").Nilai.sum().rename("MB5B"),
        ],
        axis=1,
    ).fillna(0)
    site["Akhir"] = site.Saldo + site.Masuk - site.Keluar
    site["Selisih"] = site.Akhir - site.MB5B
    site["ITO"] = (
        -site.get("Penjualan", pd.Series(0, index=site.index))
        / ((site.Saldo + site.Akhir) / 2).replace(0, np.nan)
    ).fillna(0)
    site = site.reset_index()
    site["Area"] = ambil(
        site, pd.concat([b[["Site", "Area"]], pl[["Site", "Area"]]]), "Site", "Area"
    ).fillna("")
    out["Mutasi site"] = site
    out["Mutasi area"] = total(
        site, ["Area"], ["Saldo", "Masuk", "Keluar", "Akhir", "MB5B", "Selisih"]
    )
    cols = S["Riwayat"][3].split()
    prior = h[h.Posting.dt.year < yr]
    cur = h[(h.Posting.dt.year == yr) & (h.Posting <= cut)]

    def sidik(x):
        return np.sort(pd.util.hash_pandas_object(x[cols], index=False).to_numpy())

    if len(cur) == len(b) and np.array_equal(sidik(cur), sidik(b)):
        t = pd.concat([prior, cur], ignore_index=True)
    else:
        cat("Riwayat tahun ini berbeda atau kosong, menggunakan MB51", 1)
        t = pd.concat([prior, b[cols]], ignore_index=True)
    t = t.sort_values(K + ["Posting"], kind="stable", ignore_index=True)
    for c in ["Area", "Gudang"]:
        t[c] = ambil(t, loc, "Plant", c).fillna("")
    t["Masuk"] = t.Qty.clip(lower=0).where(t.Nilai != 0, 0)
    t["Keluar"] = t.Qty.clip(upper=0).where(t.Nilai != 0, 0)
    g = t.groupby(K, sort=False)
    t["TotalKeluar"] = -g.Keluar.transform("sum")
    t["Akumulasi"] = g.Masuk.cumsum()
    t["Sisa"] = np.minimum(t.Masuk, (t.Akumulasi - t.TotalKeluar).clip(lower=0))
    t = t.merge(inv[K + ["Harga"]].drop_duplicates(K), how="left", on=K, validate="m:1")
    cat("Sisa tanpa harga MB5B", ((t.Sisa > 0) & t.Harga.isna()).sum())
    t.Harga = t.Harga.fillna(0)
    t["Jumlah"] = t.Sisa * t.Harga
    c = D["Centra"].drop_duplicates(["Material", "Gudang"])
    t = t.merge(c, how="left", on=["Material", "Gudang"], validate="m:1")
    old = t.Posting.dt.year.eq(2024)
    t["Beli"] = t.Posting.where(~old, t.Tanggal)
    cat("Sisa tanpa tanggal CENTRA", ((t.Sisa > 0) & t.Beli.isna()).sum())
    t["Tahun"] = t.Beli.dt.year.fillna(0).astype(int)
    t["Hari"] = (cut - t.Beli).dt.days
    t["Umur"] = (
        pd.cut(t.Hari, [-np.inf, 90, 180, 270, 365, np.inf], labels=UMUR)
        .astype(object)
        .fillna("Belum diketahui")
    )
    t["Peralihan"] = t.Peralihan.where(old, "Bukan Peralihan").fillna("Bukan Peralihan")
    t.loc[(t.Jenis == "KON") | (t.Dokumen == "4900198053"), "Peralihan"] = "EII"
    vendor = ambil(t, D["ME5A"], "PO", "Vendor")
    cat(
        "PO tidak ditemukan di ME5A, default penyelenggara",
        ((t.PO != "") & vendor.isna()).sum(),
    )
    t["Pengadaan"] = np.select(
        [t.PO.eq(""), vendor.fillna("").ne("")], ["MIGRASI", NP], "PENYELENGGARA"
    )
    keys = ["PO", "Material", "Plant"]
    t = t.merge(D["ZMM078"].drop_duplicates(keys), how="left", on=keys, validate="m:1")
    cat(
        "PO tanpa dasar ZMM078, default Nota Dinas",
        ((t.PO != "") & t.Dasar.isna()).sum(),
    )
    t["Dasar"] = t.Dasar.fillna("NOTA DINAS").where(t.PO.ne(""), "MIGRASI")
    out["Detail umur"] = t
    s = t[t.Sisa > 0].copy()
    out["Umur"] = total(s, ["Umur"], ["Jumlah"])
    out["Umur"]["Proporsi"] = (
        out["Umur"].Jumlah / s.Jumlah.sum() if s.Jumlah.sum() else 0
    )
    out["Umur"] = (
        out["Umur"]
        .sort_values("Umur", key=lambda a: a.map(dict(zip(UMUR, range(5)))))
        .reset_index(drop=True)
    )
    skip = set(D["Lokasi"].Plant.head(3))
    if len(loc) >= 4:
        o = out["Umur"].copy()
        o["Excel baris 72"] = o.Umur.map(
            s[~s.Plant.isin(skip)].groupby("Umur").Jumlah.sum()
        ).fillna(0)
        o["Terlewat"] = o.Jumlah - o["Excel baris 72"]
        out["Kontrol umur"] = o
    out["Umur site"] = total(s, A + ["Plant", "Tahun", "Umur"], ["Jumlah"])
    out["Pengadaan"] = total(s, ["Pengadaan", "Dasar"], ["Jumlah"])
    rec = pd.concat(
        [
            inv.groupby(K)[["Qty", "Nilai"]].sum(),
            s.groupby(K)[["Sisa", "Jumlah"]].sum(),
        ],
        axis=1,
    ).fillna(0)
    rec["BedaQty"] = rec.Sisa - rec.Qty
    rec["BedaRp"] = rec.Jumlah - rec.Nilai
    out["Selisih stok"] = rec[
        (rec.BedaQty.abs() > 1e-6) | (rec.BedaRp.abs() > 0.01)
    ].reset_index()
    cat("Selisih stok per kunci", len(out["Selisih stok"]))
    cat("Site dengan selisih di atas Rp1", (site.Selisih.abs() > 1).sum())
    lanjutan(D, out, t, s, yr, m, cat)
    if b.Posting.max().month != m:
        cat("Tidak ada mutasi pada bulan cut off", 1)
    if abs(mon.Akhir.iloc[-1] - inv.Nilai.sum()) > 1:
        cat("Selisih nilai mutasi dan MB5B di atas Rp1", 1)
    out["Sumber"] = pd.DataFrame(
        [[k, len(v), str(cut.date())] for k, v in D.items()],
        columns=["Input", "Baris", "Cut off"],
    )
    out["Kontrol"] = pd.DataFrame(cek, columns=["Catatan", "Jumlah"])
    return out


def lanjutan(D, out, t, s, yr, m, cat):
    import numpy as np
    import pandas as pd
    a = D["AwalSerap"]
    yy = A + ["Tahun"]
    old = total(s[s.Tahun.between(2019, yr - 1)], yy, ["Jumlah"])
    a = a[a.Tahun.between(2019, yr - 1)].copy()
    a["Sebelumnya"] = a[["M" + str(i) for i in range(1, m)]].sum(axis=1)
    v = total(a, yy, ["Saldo", "Sebelumnya"]).merge(old, how="outer", on=yy).fillna(0)
    v["BulanIni"] = v.Jumlah - v.Saldo - v.Sebelumnya
    v["Realisasi"] = v.Saldo - v.Jumlah
    out["Serap tahun"] = v
    for label, key in [("site", A), ("area", ["Area"])]:
        r = total(v, key, ["Saldo", "Jumlah", "BulanIni", "Realisasi"])
        target = D["Target"]
        target = target[target.Site.eq("") if label == "area" else target.Site.ne("")]
        r = r.merge(
            total(target, key, ["M" + str(m)]).rename(columns={"M" + str(m): "Target"}),
            how="outer",
            on=key,
        ).fillna(0)
        r["Capaian"] = r.Realisasi / r.Target.replace(0, np.nan)
        r["Skor"] = nilai(r.Realisasi, r.Target)
        cat("Target nol atau kosong " + label, r.Target.eq(0).sum())
        out["Kinerja " + label] = r
    ns = s[s.Pengadaan == NP]
    out["Non umur"] = total(ns, ["Area", "Umur"], ["Jumlah"])
    out["Non detail"] = total(
        ns, A + ["Material", "Nama", "Unit", "Umur"], ["Sisa", "Jumlah"]
    )
    beli = t[
        (t.Pengadaan == NP)
        & (t.Tahun == yr)
        & (t.Posting.dt.month == m)
        & t.Gerak.isin(["101", "102"])
    ]
    n = total(D["AwalNon"], A, ["M" + str(m - 1)]).rename(
        columns={"M" + str(m - 1): "Awal"}
    )
    n = (
        n.merge(
            total(beli, A, ["Nilai"]).rename(columns={"Nilai": "Pembelian"}),
            how="outer",
            on=A,
        )
        .merge(total(ns, A, ["Jumlah"]), how="outer", on=A)
        .fillna(0)
    )
    n["Penyerapan"] = n.Jumlah - n.Awal - n.Pembelian
    cak = D["Cakupan"]
    col = "M" + str(m)
    if len(cak) and col in cak and cak[col].sum() > 0:
        n = n.merge(cak[A + [col]].drop_duplicates(A), on=A, how="left")
        n["PembelianExcel"] = n.Pembelian.where(n[col].eq(1), 0)
        n.drop(columns=col, inplace=True)
    else:
        n["PembelianExcel"] = n.Pembelian
    n["PenyerapanExcel"] = n.Jumlah - n.Awal - n.PembelianExcel
    n["Selisih"] = n.Pembelian - n.PembelianExcel
    cat("Site dengan pembelian di luar cakupan Excel", n.Selisih.ne(0).sum())
    out["Non site"] = n
    out["Non area"] = total(
        n,
        ["Area"],
        [
            "Awal",
            "Pembelian",
            "Penyerapan",
            "Jumlah",
            "PembelianExcel",
            "PenyerapanExcel",
            "Selisih",
        ],
    )
    plan = D["Plan"]
    days = ["H" + str(i) for i in range(1, 31)]
    plans = plan.groupby(["Site", "Material"], as_index=False).agg(
        {**dict.fromkeys(days, "sum"), "Alasan": "first"}
    )
    q = total(ns[ns.Hari > 365], A + ["Material", "Nama", "Unit"], ["Sisa", "Jumlah"])
    q = q.merge(plans, how="left", on=["Site", "Material"])
    q[days] = q[days].fillna(0)
    q["SetelahPlan"] = q.Sisa - q[days].sum(axis=1)
    cat("Rencana melebihi sisa stok", q.SetelahPlan.lt(0).sum())
    out["Rencana"] = q
    out["Rencana baru"] = q[["Site", "Material"] + days + ["Alasan"]].copy()
    out["Minimum"] = D["Minimum"]
    z = D["Tren"].melt(["Gudang", "Tahun"], var_name="Minggu", value_name="Nilai")
    z["Minggu"] = z.Minggu.str[1:].astype(int)
    z = z[(z.Tahun < yr) | ((z.Tahun == yr) & (z.Minggu < m * 4))]
    z = z[(z.Minggu % 4 == 0)]
    z["Bulan"] = z.Minggu // 4
    current = out["Mutasi site"][["Site", "Akhir"]].copy()
    current["Gudang"] = ambil(
        current,
        pd.concat([t[["Site", "Gudang"]], D["Plant"][["Site", "Gudang"]]]),
        "Site",
        "Gudang",
    ).fillna("")
    current["Gudang"] = current.Gudang.where(current.Gudang.ne(""), current.Site)
    current = current.rename(columns={"Akhir": "Nilai"}).assign(Tahun=yr, Bulan=m)
    out["Mingguan sumber"] = D["Tren"]
    out["Dashboard"] = pd.concat([z, current], ignore_index=True)[
        ["Tahun", "Bulan", "Gudang", "Nilai"]
    ]


# Simulasi fiktif
def contoh():
    d = kosong()

    def add(k, *vals):
        d[k].loc[len(d[k])] = list(vals) + [""] * (len(d[k].columns) - len(vals))

    add("Plant", "P01", "Site Contoh", "Gudang Utama", "Area 1")
    add("Lokasi", "P01", "Gudang Utama", "Area 1")
    add("Material", "A01", "Mekanik", "Filter")
    add("MB5B", "A01", "Filter", "PC", "P01", 12, 12000000, "INV")
    add("Awal", "Site Contoh", 10000000)

    def trx(k, gerak, po, nomor, tgl, qty):
        add(
            k,
            "A01",
            "Filter",
            "PC",
            "P01",
            "Site Contoh",
            gerak,
            po,
            nomor,
            tgl,
            qty,
            qty * 1000000,
            qty,
            "INV",
        )

    trx("Riwayat", "101", "P1", "D1", "2025-05-01", 10)
    trx("MB51", "201", "", "D2", "2026-11-10", -3)
    trx("MB51", "101", "P2", "D3", "2026-11-11", 5)
    for p in ["P1", "P2"]:
        add("ME5A", p, "Vendor Contoh")
        add("ZMM078", p, "A01", "P01", "WORK ORDER")
    add("AwalSerap", 2025, "Area 1", "Site Contoh", 10000000, *([0] * 12))
    for site in ["Site Contoh", ""]:
        add("Target", "Area 1", site, *[i * 300000 for i in range(1, 13)])
    add("AwalNon", "Area 1", "Site Contoh", *([10000000] * 12))
    add("Plan", "Site Contoh", "A01", 2)
    return d


# Presentation, exports, and session helpers.
import json
import math
import re
from html import escape
from zoneinfo import ZoneInfo

import altair as alt
import numpy as np
import pandas as pd

APP_VERSION = "2.0.1"
RUNTIME_REQUIREMENTS = (
    "streamlit==1.52.2",
    "pandas==2.2.3",
    "numpy==2.3.5",
    "altair==6.4.0",
    "python-calamine==0.11.0",
    "XlsxWriter==3.3.5",
)


def missing_excel_packages():
    """Check the two Excel dependencies before rendering uploads or templates."""
    from importlib.util import find_spec
    return [
        package for module, package in [
            ("python_calamine", "python-calamine"),
            ("xlsxwriter", "XlsxWriter"),
        ] if find_spec(module) is None
    ]


def render_dependency_setup(missing):
    st.title("Persiapan aplikasi")
    st.error("Dependensi Excel belum terpasang di server: " + ", ".join(missing) + ".")
    st.write(
        "File Excel belum diperiksa. Lengkapi pemasangan aplikasi terlebih dahulu "
        "agar pembacaan workbook dan pembuatan template dapat berjalan."
    )
    st.markdown(
        "1. Letakkan **requirements.txt** dalam folder yang sama dengan **app.py** "
        "pada repository yang terhubung ke Streamlit.\n"
        "2. Simpan perubahan ke branch yang dipakai aplikasi dan tunggu proses pemasangan.\n"
        "3. Jika aplikasi belum diperbarui, buka **Manage app → Reboot app**.\n"
        "4. Setelah selesai, unggah kembali workbook."
    )
    contents = "# Python 3.12\n" + "\n".join(RUNTIME_REQUIREMENTS) + "\n"
    st.download_button(
        "Unduh requirements.txt", contents.encode("utf-8"), "requirements.txt",
        mime="text/plain", key="dependency_requirements",
    )
    with st.expander("Isi dependensi yang perlu dipasang"):
        st.code(contents, language="text")

BULAN = "Januari Februari Maret April Mei Juni Juli Agustus September Oktober November Desember".split()
RATIO_COLS = {"Perubahan", "Capaian", "Proporsi"}
MONEY_COLS = {
    "Nilai", "Harga", "HargaBeli", "HargaJual", "Saldo", "Awal", "Akhir",
    "Masuk", "Keluar", "MB5B", "Selisih", "Jumlah", "BedaRp", "Target",
    "Realisasi", "BulanIni", "Sebelumnya", "Pembelian", "Penjualan", "Retur",
    "Transfer Stock", "Lainnya", "Penyerapan", "PenyerapanExcel",
    "PembelianExcel", "Excel baris 72", "Terlewat",
}
SOURCE_LABELS = {
    "MB5B": "Posisi stok / MB5B", "MB51": "Mutasi tahun berjalan / MB51",
    "Material": "Master material", "Plant": "Master plant dan site",
    "Awal": "Saldo awal tahun", "Riwayat": "Riwayat transaksi",
    "Lokasi": "Pemetaan gudang", "Centra": "Tanggal peralihan CENTRA",
    "ME5A": "Pemetaan PO dan vendor", "ZMM078": "Dasar pengadaan",
    "AwalSerap": "Saldo awal penyerapan", "Target": "Target penyerapan",
    "AwalNon": "Saldo nonpenyelenggara", "Cakupan": "Cakupan laporan asal",
    "Plan": "Rencana penyerapan 30 hari", "Minimum": "Minimum stok",
    "Tren": "Riwayat mingguan",
}
COLUMN_HELP = {
    "Nilai": "Nilai dalam rupiah, tanpa pembulatan pada perhitungan.",
    "Jumlah": "Pada tabel umur: sisa kuantitas × harga MB5B. Pada tabel kontrol: jumlah temuan.",
    "Sisa": "Kuantitas tersisa berdasarkan perhitungan FIFO pada kode sumber.",
    "BedaQty": "Sisa kuantitas hasil umur dikurangi kuantitas MB5B.",
    "BedaRp": "Nilai hasil umur dikurangi nilai MB5B.",
    "Selisih": "Perhatikan konteks tabel. Mutasi: saldo akhir dikurangi MB5B.",
    "Perubahan": "Perubahan saldo akhir terhadap saldo awal bulan.",
    "Capaian": "Realisasi dibagi target. Target nol ditampilkan kosong.",
    "Proporsi": "Proporsi nilai pada seluruh tabel asal. Tidak dihitung ulang oleh filter tabel.",
    "ITO": "Rasio penjualan terhadap rata-rata stok sesuai rumus sumber.",
    "BulanIni": "Mengikuti tanda pada workbook asal; penurunan stok dapat bernilai negatif.",
    "Penyerapan": "Mengikuti tanda pada workbook asal; negatif berarti pengurangan stok.",
    "HargaJual": "Mengikuti konvensi tanda pada kode asal.",
}


def angka_id(value, n=2):
    if pd.isna(value):
        return "—"
    return f"{float(value):,.{n}f}".translate(str.maketrans(",.", ".,"))


def rupiah(value):
    return "Rp" + angka_id(value)


def singkat(value):
    if pd.isna(value):
        return "—"
    unit, scale = next(
        (u, s) for u, s in [("miliar", 1e9), ("juta", 1e6), ("ribu", 1e3), ("", 1)]
        if abs(value) >= s or s == 1
    )
    return ("Rp" + angka_id(value / scale, 2 if scale > 1 else 0) + " " + unit).strip()


def periode(value):
    return f"{value.day} {BULAN[value.month - 1]} {value.year}"


def _csv_literal(value):
    if isinstance(value, str) and re.match(r"^[\s\x00-\x1f]*[=+\-@]", value):
        return "'" + value
    return value


def safe_csv_bytes(frame):
    """Keep numeric cells numeric and neutralize formulas in text cells/headers."""
    export = frame.copy()
    for col in export.select_dtypes(include=["object", "string", "category"]):
        export[col] = export[col].astype(object).map(_csv_literal)
    export.columns = [_csv_literal(str(col)) for col in export.columns]
    return export.to_csv(index=False, date_format="%Y-%m-%d").encode("utf-8-sig")


def ekspor(tabel, template=False):
    """Export typed Excel cells with filter, frozen headers, and usable number formats."""
    if not tabel:
        raise ValueError("Pilih sedikitnya satu tabel untuk diekspor.")
    from importlib.util import find_spec
    if find_spec("xlsxwriter") is None:
        raise RuntimeError(
            "Pembuat Excel belum terpasang di server (XlsxWriter). "
            "Lengkapi requirements.txt dan tunggu pemasangan dependensi."
        )
    buf = io.BytesIO()
    with pd.ExcelWriter(
        buf, engine="xlsxwriter",
        datetime_format="dd/mm/yyyy", date_format="dd/mm/yyyy",
        engine_kwargs={"options": {"strings_to_formulas": False, "strings_to_urls": False}},
    ) as writer:
        book = writer.book
        header = book.add_format({
            "bold": True, "bg_color": "#12334C", "font_color": "white",
            "valign": "vcenter", "text_wrap": True, "bottom": 1,
            "bottom_color": "#20B6A5",
        })
        numeric = book.add_format({"num_format": "#,##0.00;[Red](#,##0.00);–"})
        percent = book.add_format({"num_format": "0.00%;[Red](0.00%);–"})
        integer = book.add_format({"num_format": "0"})
        used_names = set()
        for original_name, frame in tabel.items():
            if frame.columns.duplicated().any():
                raise ValueError(f"Tabel {original_name} memiliki nama kolom ganda.")
            if len(frame) > 1_048_575 or len(frame.columns) > 16_384:
                raise ValueError(
                    f"Tabel {original_name} melampaui batas Excel. Persempit filter atau unduh CSV."
                )
            prefix = "Input_" if template else ""
            stem = re.sub(r"[\[\]:*?/\\]", "_", prefix + str(original_name)).strip("'") or "Data"
            name = stem[:31]
            suffix = 2
            while name.casefold() in used_names:
                ending = f"_{suffix}"
                name = stem[:31 - len(ending)] + ending
                suffix += 1
            used_names.add(name.casefold())
            frame.to_excel(writer, sheet_name=name, index=False, header=False, startrow=1)
            ws = writer.sheets[name]
            ws.hide_gridlines(2)
            ws.freeze_panes(1, 1)
            ws.set_row(0, 32)
            ws.set_zoom(90)
            for j, col in enumerate(frame.columns):
                ws.write_string(0, j, str(col), header)
                series = frame[col]
                width = 30 if col in {"Nama", "Site", "Gudang", "Catatan", "Alasan"} else 20
                width = min(42, max(width, len(str(col)) + 3))
                fmt = None
                if pd.api.types.is_numeric_dtype(series):
                    fmt = percent if col in RATIO_COLS or col in frame.attrs.get("ratio_columns", []) else (
                        integer if col in {"Tahun", "Bulan", "Minggu", "Hari", "Baris", "Skor"}
                        else numeric
                    )
                ws.set_column(j, j, width, fmt)
            if len(frame.columns):
                ws.autofilter(0, 0, len(frame), len(frame.columns) - 1)
            ws.set_tab_color("#0D9488")
            ws.set_landscape()
            ws.fit_to_pages(1, 0)
            ws.repeat_rows(0)
    return buf.getvalue()


def render_table(frame, key=None, height=440, pinned=None):
    """Formatting is display-only: sorting, filtering and exports retain native dtypes."""
    cfg = {}
    pins = set(pinned or [])
    for col in frame.columns:
        series = frame[col]
        help_text = COLUMN_HELP.get(col)
        if pd.api.types.is_datetime64_any_dtype(series):
            cfg[col] = st.column_config.DatetimeColumn(
                str(col), format="DD/MM/YYYY", help=help_text, pinned=col in pins,
            )
        elif pd.api.types.is_numeric_dtype(series) and not pd.api.types.is_bool_dtype(series):
            fmt = "percent" if col in RATIO_COLS or col in frame.attrs.get("ratio_columns", []) else (
                "%d" if col in {"Tahun", "Bulan", "Minggu", "Hari", "Baris", "Skor"}
                else "localized"
            )
            cfg[col] = st.column_config.NumberColumn(
                str(col), format=fmt, help=help_text, pinned=col in pins,
            )
        else:
            cfg[col] = st.column_config.Column(
                str(col), help=help_text, pinned=col in pins,
                width="large" if col in {"Catatan", "Alasan"} else None,
            )
    return st.dataframe(
        frame, hide_index=True, width="stretch",
        height=max(100, min(height, 40 + 35 * max(len(frame), 1))),
        column_config=cfg, key=key,
    )


def gaya():
    st.markdown("""
    <style>
    :root { --ink:#152f46; --muted:#5d7182; --accent:#087f75; --line:#e1e8ef; }
    .stApp { background:#f5f7fb; color:var(--ink); }
    [data-testid="stHeader"] { background:rgba(245,247,251,.94); }
    .stMainBlockContainer { max-width:1510px; padding:2.25rem 2.65rem 3.5rem; }
    [data-testid="stSidebar"] { background:#fff; border-right:1px solid var(--line); }
    [data-testid="stSidebar"] > div:first-child { padding-top:1.35rem; }
    .stApp h1,.stApp h2,.stApp h3 { color:#12334c; letter-spacing:-.035em; }
    .stApp h1 { font-size:2.1rem; font-weight:750; padding-bottom:.45rem; }
    .stApp h2 { font-size:1.5rem; }
    .stApp h3 { font-size:1.12rem; letter-spacing:-.02em; }
    [data-testid="stCaptionContainer"] p { color:#5d7182; }
    [data-testid="stVerticalBlockBorderWrapper"] > div { border-radius:14px; }
    [data-testid="stVerticalBlockBorderWrapper"] { background:transparent; }
    [data-testid="stExpander"] details { background:#fff; border:1px solid var(--line); border-radius:12px; }
    [data-testid="stFileUploaderDropzone"] { border:1.5px dashed #a3c9c9; background:#f7fbfa; border-radius:12px; }
    [data-testid="stMetric"] { background:white; border:1px solid var(--line); border-radius:14px; padding:17px 18px; }
    [data-testid="stMetricValue"] { font-size:1.7rem; letter-spacing:-.04em; }
    .stApp button { border-radius:9px; }
    .stApp button[kind="primary"] { background:#087f75; border-color:#087f75; }
    .stApp button[kind="primary"]:hover { background:#06675f; border-color:#06675f; }
    [data-testid="stDataFrame"] { border-radius:10px; overflow:hidden; }
    .brand { display:flex; gap:11px; align-items:center; padding:0 0 15px; }
    .brand-icon { display:flex; width:40px; height:42px; align-items:center; justify-content:center; background:#087f75; color:white; border-radius:11px; font-size:23px; font-weight:800; }
    .brand-title { font-size:23px; font-weight:850; letter-spacing:.07em; color:#12334c; line-height:1.15; }
    .brand-sub { font-size:11px; color:#728394; letter-spacing:.08em; text-transform:uppercase; margin-top:4px; }
    .side-section { font-size:10px; font-weight:750; color:#7890a2; letter-spacing:.13em; margin:20px 0 6px; }
    .st-key-app_nav [role="radiogroup"] { gap:5px; }
    .st-key-app_nav label[data-baseweb="radio"] { padding:10px 12px; margin:0; border-radius:9px; width:100%; }
    .st-key-app_nav label[data-baseweb="radio"]:has(input:checked) { background:#e8f5f2; }
    .st-key-app_nav label[data-baseweb="radio"]:has(input:checked) p { color:#076a60; font-weight:700; }
    .st-key-app_nav label[data-baseweb="radio"]:hover { background:#f1f6f8; }
    .crumb { color:#6f8496; font-size:11px; font-weight:700; letter-spacing:.12em; margin:7px 0 19px; }
    .hero { background:linear-gradient(120deg,#112d45,#164a57); border-radius:20px; padding:36px 40px; margin:4px 0 25px; color:white; position:relative; overflow:hidden; }
    .hero:after { content:""; position:absolute; width:220px; height:220px; border:45px solid rgba(105,221,196,.09); border-radius:50%; right:-25px; top:-50px; }
    .eyebrow { color:#86e3cb; font-size:11px; letter-spacing:.15em; font-weight:700; }
    .hero-title { font-size:clamp(27px,3vw,39px); font-weight:750; line-height:1.15; letter-spacing:-.04em; margin:10px 0 13px; max-width:690px; position:relative; z-index:1; }
    .hero-description { color:#d6e8ed; max-width:620px; font-size:15px; line-height:1.7; position:relative; z-index:1; }
    .hero-tags { display:flex; flex-wrap:wrap; gap:9px; margin-top:22px; position:relative; z-index:1; }
    .hero-tags span { border:1px solid #527e87; border-radius:6px; padding:4px 9px; font-size:11px; color:#e2f2f2; }
    .status-chip { display:inline-block; padding:5px 9px; border-radius:6px; background:#edf8f4; color:#0c7767; font-size:11px; font-weight:700; margin-bottom:4px; }
    .status-chip.demo { background:#fff5e1; color:#9a6517; }
    .kpi-grid { display:grid; grid-template-columns:repeat(4,minmax(0,1fr)); gap:14px; margin:19px 0 25px; }
    .kpi { background:white; border:1px solid var(--line); border-radius:14px; padding:19px 20px; border-top:3px solid #dce8ee; }
    .kpi:first-child { background:#143b50; border-color:#143b50; color:white; border-top-color:#42c6ad; }
    .kpi-label { font-size:12px; color:#637a8b; font-weight:650; }
    .kpi-value { font-size:clamp(20px,1.8vw,30px); font-weight:780; letter-spacing:-.045em; margin:10px 0 8px; white-space:nowrap; }
    .kpi-note { font-size:11px; line-height:1.55; color:#637a8b; }
    .kpi:first-child .kpi-label,.kpi:first-child .kpi-note { color:#c6e3e8; }
    .footnote { border-top:1px solid var(--line); padding-top:12px; margin-top:20px; color:#8293a1; font-size:11px; }
    .instruction { display:flex; align-items:flex-start; gap:12px; margin:15px 0; }
    .stepno { flex:0 0 26px; height:26px; display:flex; align-items:center; justify-content:center; border-radius:8px; color:#0b756d; background:#e8f5f2; font-size:12px; font-weight:750; }
    .instruction b { display:block; font-size:13px; color:#23475d; }
    .instruction p { font-size:12px; color:#6c8091; margin:4px 0; }
    @media (max-width:1100px) { .kpi-grid{grid-template-columns:repeat(2,minmax(0,1fr));} .stMainBlockContainer{padding:2rem 1.5rem 3rem;} }
    @media (max-width:650px) { .stMainBlockContainer{padding:1.3rem .9rem 2rem;} .hero{padding:25px;} .hero:after{display:none;} .kpi-grid{gap:9px;} .kpi{padding:14px;} .kpi-value{font-size:20px;white-space:normal;} .stApp h1{font-size:1.7rem;} }
    </style>
    """, unsafe_allow_html=True)


def kpi_cards(items):
    cards = []
    for label, value, note in items:
        cards.append(
            '<div class="kpi" title="' + escape(rupiah(value), quote=True) + '">'
            '<div class="kpi-label">' + escape(label) + '</div>'
            '<div class="kpi-value">' + escape(singkat(value)) + '</div>'
            '<div class="kpi-note">' + escape(note) + '</div></div>'
        )
    st.markdown('<div class="kpi-grid">' + "".join(cards) + "</div>", unsafe_allow_html=True)


def scoped(frame, areas=None, sites=None):
    mask = pd.Series(True, index=frame.index)
    if areas and "Area" in frame:
        mask &= frame.Area.isin(areas)
    if sites and "Site" in frame:
        mask &= frame.Site.isin(sites)
    return frame.loc[mask].copy()


def scope_monthly(results, cut, areas=None, sites=None):
    transactions = scoped(results["Transaksi"], areas, sites)
    balances = scoped(results["Mutasi site"], areas, sites)
    month = (
        transactions.groupby("Bulan")[["Masuk", "Keluar"]].sum()
        .reindex(range(1, cut.month + 1), fill_value=0)
    )
    month["Akhir"] = balances.Saldo.sum() + (month.Masuk - month.Keluar).cumsum()
    month["Awal"] = month.Akhir - month.Masuk + month.Keluar
    return month.reset_index()


def _reset_view_keys():
    for key in list(st.session_state):
        if str(key).startswith(("ex_", "dash_", "edit_", "export_", "replace_")):
            del st.session_state[key]


def commit_dataset(data, result, cut, simulation, filenames, action="Muat data"):
    ss = st.session_state
    ss.update(
        data=data, hasil=result, cut=cut, sim=simulation, filenames=filenames,
        revision=ss.get("revision", 0) + 1, pending_nav="Ringkasan",
        reset_views_pending=True,
        loaded_at=dt.datetime.now(ZoneInfo("Asia/Jakarta")).strftime("%d/%m/%Y %H:%M"),
        audit=[{"Waktu": dt.datetime.now(ZoneInfo("Asia/Jakarta")).isoformat(timespec="seconds"),
                "Tindakan": action, "Sumber": ", ".join(filenames),
                "Baris": sum(len(frame) for frame in data.values())}],
        flash="Data berhasil diproses. Anda dapat mengatur tampilan di Jelajah Data.",
    )
    ss.pop("undo", None)


def process_upload(files, cut, simulation=False):
    with st.status("Menyiapkan laporan", expanded=True) as status:
        if simulation:
            cut = dt.date(2026, 11, 30)
            data = contoh_lengkap()
            filenames = ["Demo fiktif · November 2026"]
            st.write("Membuka contoh 4 area untuk mencoba filter dan pivot.")
        else:
            data = baca(files, st.write)
            filenames = [getattr(file, "name", "Workbook Excel") for file in files]
        status.update(label="Menghitung stok, umur, dan penyerapan")
        result = hitung(data, cut)
        commit_dataset(data, result, cut, simulation, filenames)
        status.update(label="Laporan siap", state="complete", expanded=False)
    st.rerun()


def go_explorer():
    st.session_state["app_nav"] = "Jelajah Data"


@st.cache_data(show_spinner=False)
def template_bytes(kind):
    return ekspor(kosong() if kind == "empty" else contoh_lengkap(), template=True)


# Data fiktif untuk demonstrasi antarmuka; tidak mewakili data PT BIMA.
def contoh_lengkap():
    """Buat simulasi 30 November 2026, empat area dan delapan site fiktif.

    Menggunakan kontrak input ``kosong()`` / ``S`` yang sama dengan workbook.
    Ada 384 transaksi unik: 24 saldo awal dan 360 mutasi tahun berjalan.
    Riwayat sengaja mencakup salinan mutasi MB51, seperti sumber operasional.
    Harga tetap per material; seluruh saldo, FIFO, dan nilai umur direkonsiliasi.
    """
    d = kosong()
    rows = {key: [] for key in d}

    def add(key, *values):
        columns = list(d[key].columns)
        if len(values) > len(columns):
            raise ValueError("Kolom simulasi berlebih untuk " + key)
        rows[key].append(list(values) + [""] * (len(columns) - len(values)))

    materials = [
        ("DEMO-M001", "Filter Oli Demo", "Mekanik", "Filter", 450_000, "INV"),
        ("DEMO-M002", "Relay Kontrol Demo", "Elektrik", "Relay", 1_250_000, "INV"),
        ("DEMO-M003", "Selang Hidraulik Demo", "Hidraulik", "Selang", 2_400_000, "KON"),
    ]
    for material, _, category, subcategory, _, _ in materials:
        add("Material", material, category, subcategory)

    area_targets = {"Area " + str(i): [0.0] * 12 for i in range(1, 5)}
    for site_index in range(8):
        site_no = site_index + 1
        area_index = site_index // 2
        area = "Area " + str(area_index + 1)
        site = f"Site Contoh {site_no:02d}"
        plant = f"DEMO-P{site_no:02d}"
        warehouse = f"Gudang Demo {site_no:02d}"
        add("Plant", plant, site, warehouse, area)
        add("Lokasi", plant, warehouse, area)

        opening = 0
        opening_non = 0
        monthly_consumption = 0
        balance_changes = [0] * 12
        non_changes = [0] * 12

        for material_index, material_info in enumerate(materials):
            material, name, _, _, price, kind = material_info
            initial_qty = 45 + 3 * site_index + 5 * material_index
            monthly_out = 1 + (site_index + material_index) % 3
            non_provider = material_index != 1
            opening += initial_qty * price
            opening_non += initial_qty * price if non_provider else 0
            monthly_consumption += monthly_out * price
            remaining_qty = initial_qty

            def transaction(month, quantity, movement, opening_row=False):
                po = (
                    f"DEMO-PO-{site_no:02d}-{material_index + 1}-{month:02d}"
                    if quantity > 0 else ""
                )
                document = (
                    f"DEMO-DOC-{site_no:02d}-{material_index + 1}-"
                    f"{'AWAL' if opening_row else str(month).zfill(2)}-{movement}"
                )
                posting = "2025-05-12" if opening_row else f"2026-{month:02d}-{'12' if quantity > 0 else '22'}"
                values = [
                    material, name, "PC", plant, site, movement, po, document,
                    posting, quantity, quantity * price, quantity, kind,
                ]
                add("Riwayat", *values)
                if not opening_row:
                    add("MB51", *values)
                if po:
                    # Sesuai aturan mesin: vendor terisi = nonpenyelenggara.
                    vendor = f"Vendor Demo {site_no:02d}" if non_provider else ""
                    add("ME5A", po, vendor)
                    add("ZMM078", po, material, plant,
                        "WORK ORDER" if non_provider else "NOTA DINAS")

            transaction(0, initial_qty, "101", opening_row=True)
            for month in range(1, 12):
                if month in (2, 5, 8, 11):
                    bought_qty = 7 + site_index + material_index * 2 + month // 3
                    transaction(month, bought_qty, "101")
                    remaining_qty += bought_qty
                    balance_changes[month - 1] += bought_qty * price
                    if non_provider:
                        non_changes[month - 1] += bought_qty * price
                transaction(month, -monthly_out, "201")
                remaining_qty -= monthly_out
                balance_changes[month - 1] -= monthly_out * price
                if non_provider:
                    non_changes[month - 1] -= monthly_out * price

            add("MB5B", material, name, "PC", plant,
                remaining_qty, remaining_qty * price, kind)
            if non_provider:
                plan = [0] * 30
                plan[4], plan[11], plan[18], plan[25] = 1, 1, 1, 1
                add("Plan", site, material, *plan,
                    "Simulasi pemakaian bertahap stok lama")

        add("Awal", site, opening)
        add("AwalSerap", 2025, area, site, opening,
            *([-monthly_consumption] * 11 + [0]))
        target_factor = (0.9, 1.1, 1.25, 0.8)[area_index]
        targets = [round(monthly_consumption * target_factor * month)
                   for month in range(1, 13)]
        add("Target", area, site, *targets)
        area_targets[area] = [a + b for a, b in zip(area_targets[area], targets)]

        balances = [opening]
        non_balances = [opening_non]
        for month in range(11):
            balances.append(balances[-1] + balance_changes[month])
            non_balances.append(non_balances[-1] + non_changes[month])
        add("AwalNon", area, site, *non_balances)
        add("Cakupan", area, site, *([1] * 11))
        add("Minimum", site, *([round(opening * 0.25)] * 9))

        # W4, W8, ... menyimpan posisi akhir bulan untuk grafik histori.
        prior_weeks = [opening if week >= 20 else 0 for week in range(1, 49)]
        add("Tren", warehouse, 2025, *prior_weeks)
        current_weeks = []
        for week in range(1, 49):
            month = (week - 1) // 4 + 1
            start_value = balances[min(month - 1, 11)]
            end_value = balances[min(month, 11)]
            fraction = ((week - 1) % 4 + 1) / 4
            current_weeks.append(round(start_value + (end_value - start_value) * fraction))
        add("Tren", warehouse, 2026, *current_weeks)

    for area, targets in area_targets.items():
        add("Target", area, "", *targets)
    for key, values in rows.items():
        d[key] = pd.DataFrame(values, columns=d[key].columns)
    return d


# Jelajah Data: filter, pivot, grafik, dan tampilan tersimpan.
EX_GROUPS = {
    "Stok & mutasi": ["Inventory", "Transaksi", "Mutasi site", "Mutasi area", "Mutasi bulanan", "Stok per lokasi", "Kategori"],
    "Umur persediaan": ["Detail umur", "Umur", "Umur site", "Pengadaan"],
    "Penyerapan": ["Kinerja area", "Kinerja site", "Serap tahun"],
    "Nonpenyelenggara": ["Non detail", "Non site", "Non area", "Non umur", "Rencana", "Rencana baru"],
    "Riwayat & pemeriksaan": ["Dashboard", "Mingguan sumber", "Minimum", "Kontrol", "Selisih stok", "Kontrol umur", "Sumber"],
}
EX_NOTES = {
    "Inventory": "Posisi stok MB5B pada tanggal laporan. Nilai dan kuantitas mengikuti sumber inventori.",
    "Transaksi": "Seluruh mutasi pada tahun laporan sampai tanggal posisi stok. Nilai negatif menunjukkan arus keluar.",
    "Detail umur": "Riwayat pembentuk umur persediaan. Gunakan kondisi Sisa > 0 untuk melihat stok yang masih tersisa.",
    "Umur site": "Nilai stok tersisa berdasarkan area, site, tahun pembelian, dan kelompok umur.",
    "Kinerja area": "Capaian adalah Realisasi ÷ Target. Rata-rata capaian antararea bukan capaian gabungan tertimbang.",
    "Kinerja site": "Capaian adalah Realisasi ÷ Target. Target kosong menghasilkan capaian kosong, bukan nol persen.",
    "Non site": "Penyerapan negatif mengikuti konvensi workbook asal dan menunjukkan pengurangan stok.",
    "Non area": "PembelianExcel mengikuti cakupan workbook asal; Pembelian mencakup seluruh site.",
    "Rencana": "Rencana harian H1–H30 mengurangi sisa kuantitas. Nilai SetelahPlan negatif perlu diperiksa.",
    "Mutasi bulanan": "Saldo awal + masuk − keluar = saldo akhir. Perubahan adalah rasio terhadap saldo awal bulan.",
    "Selisih stok": "BedaQty dan BedaRp membandingkan hasil umur dengan posisi MB5B per material, plant, dan jenis.",
    "Dashboard": "Riwayat bulanan bersumber dari minggu ke-4 dalam setiap bulan, ditambah posisi laporan saat ini.",
}
EX_EMPTY = "(Kosong / belum diisi)"
EX_NONE = "— Tidak digunakan —"
EX_AGGREGATIONS = ["Total", "Rata-rata", "Jumlah baris", "Nilai terkecil", "Nilai terbesar", "Jumlah unik"]
EX_NON_ADDITIVE = {"Tahun", "Bulan", "Minggu", "Hari", "ITO", "Harga", "HargaBeli", "HargaJual", "Capaian", "Proporsi", "Perubahan", "Skor"}
EX_RATIOS = {"Capaian", "Proporsi", "Perubahan"}


def ex_numeric_columns(frame):
    return [c for c in frame.columns if pd.api.types.is_numeric_dtype(frame[c]) and not pd.api.types.is_bool_dtype(frame[c])]


def ex_metric_default(frame):
    numeric = ex_numeric_columns(frame)
    return next((c for c in ["Nilai", "Jumlah", "Akhir", "Saldo", "Realisasi", "Sisa", "Qty"] if c in numeric), next((c for c in numeric if c not in EX_NON_ADDITIVE), numeric[0] if numeric else None))


def ex_filter_frame(frame, query="", categories=None, numeric_rules=None, date_rule=None):
    """Apply literal AND filters without changing source values or numeric dtypes."""
    mask = pd.Series(True, index=frame.index)
    if query and query.strip():
        matched = pd.Series(False, index=frame.index)
        for col in frame.columns:
            matched |= frame[col].astype("string").str.contains(query.strip(), case=False, regex=False, na=False)
        mask &= matched
    for col, selected in (categories or {}).items():
        if not selected:
            continue
        if col not in frame:
            raise ValueError(f"Kolom filter {col} tidak tersedia.")
        text = frame[col].astype("string")
        blank = text.isna() | text.str.strip().eq("").fillna(False)
        mask &= text.fillna("").isin([v for v in selected if v != EX_EMPTY]) | (blank & (EX_EMPTY in selected))
    operations = {
        "Sama dengan": lambda s, a, b: s.eq(a),
        "Tidak sama dengan": lambda s, a, b: s.ne(a) & s.notna(),
        "Lebih dari": lambda s, a, b: s.gt(a),
        "Minimal": lambda s, a, b: s.ge(a),
        "Kurang dari": lambda s, a, b: s.lt(a),
        "Maksimal": lambda s, a, b: s.le(a),
        "Di antara": lambda s, a, b: s.between(a, b, inclusive="both"),
        "Kosong": lambda s, a, b: s.isna(),
        "Terisi": lambda s, a, b: s.notna(),
    }
    for rule in numeric_rules or []:
        col, op = rule.get("column"), rule.get("operator")
        if col not in ex_numeric_columns(frame) or op not in operations:
            raise ValueError("Kolom atau kondisi angka tidak dikenali.")
        low, high = rule.get("value", 0.0), rule.get("upper", 0.0)
        if op == "Di antara" and low > high:
            raise ValueError("Batas bawah kondisi angka tidak boleh melebihi batas atas.")
        mask &= operations[op](frame[col], low, high).fillna(False)
    if date_rule:
        col = date_rule.get("column")
        if col not in frame:
            raise ValueError("Kolom tanggal tidak tersedia.")
        try:
            if not date_rule.get("start") or not date_rule.get("end"):
                raise ValueError("missing date")
            lo, hi = pd.Timestamp(date_rule["start"]), pd.Timestamp(date_rule["end"])
            if pd.isna(lo) or pd.isna(hi):
                raise ValueError("missing date")
        except (ValueError, TypeError, KeyError) as error:
            raise ValueError("Rentang tanggal harus berisi tanggal awal dan akhir yang valid.") from error
        if lo > hi:
            raise ValueError("Tanggal awal tidak boleh melewati tanggal akhir.")
        dates = pd.to_datetime(frame[col], errors="coerce").dt.normalize()
        mask &= dates.between(lo.normalize(), hi.normalize(), inclusive="both").fillna(False)
    return frame.loc[mask].copy()


def ex_sort_frame(frame, columns=None, descending=None):
    valid = [c for c in columns or [] if c in frame]
    if not valid:
        return frame.copy()
    desc = set(descending or [])
    return frame.sort_values(valid, ascending=[c not in desc for c in valid], na_position="last", kind="stable")


def ex_aggregate(frame, value, aggregation):
    if aggregation == "Jumlah baris":
        return len(frame)
    if value not in frame:
        return None
    series = frame[value]
    if aggregation == "Total":
        if value in EX_NON_ADDITIVE:
            raise ValueError(f"{value} tidak dijumlahkan. Pilih rata-rata, minimum, atau maksimum.")
        return series.sum(min_count=1)
    if aggregation == "Rata-rata":
        return series.mean()
    if aggregation == "Nilai terkecil":
        return series.min()
    if aggregation == "Nilai terbesar":
        return series.max()
    if aggregation == "Jumlah unik":
        return series.nunique(dropna=True)
    raise ValueError("Jenis perhitungan tidak dikenali.")


def ex_pivot_frame(frame, rows, column=None, value=None, aggregation="Total", max_columns=60):
    """Build a pivot on every filtered row. Blank groups remain visible."""
    rows = list(dict.fromkeys(rows or []))
    if not rows or len(rows) > 3 or any(c not in frame for c in rows):
        raise ValueError("Pilih satu sampai tiga kolom pengelompokan yang tersedia.")
    if column == EX_NONE:
        column = None
    if column and (column not in frame or column in rows):
        raise ValueError("Kolom pivot harus tersedia dan berbeda dari pengelompokan baris.")
    if aggregation not in EX_AGGREGATIONS:
        raise ValueError("Jenis perhitungan tidak dikenali.")
    if aggregation != "Jumlah baris" and value not in frame:
        raise ValueError("Pilih nilai yang akan dihitung.")
    if aggregation in {"Total", "Rata-rata", "Nilai terkecil", "Nilai terbesar"} and value not in ex_numeric_columns(frame):
        raise ValueError("Perhitungan ini membutuhkan kolom angka.")
    if aggregation == "Total" and value in EX_NON_ADDITIVE:
        raise ValueError(f"{value} adalah rasio, harga satuan, atau penanda waktu; pilih perhitungan selain Total.")
    title = "Jumlah baris" if aggregation == "Jumlah baris" else f"{aggregation} · {value}"
    ratio_metric = value in EX_RATIOS and aggregation not in {"Jumlah baris", "Jumlah unik"}
    if frame.empty:
        empty = pd.DataFrame(columns=rows + [title])
        empty.attrs["ratio_columns"] = [title] if ratio_metric else []
        return empty
    keys = rows + ([column] if column else [])
    work = frame[list(dict.fromkeys(keys + ([value] if value else [])))].copy()
    metric_column = "__ex_metric_value"
    while metric_column in work:
        metric_column += "_"
    if value:
        work[metric_column] = frame[value]
    for key in keys:
        raw = work[key]
        empty = raw.isna() | raw.astype("string").str.strip().eq("").fillna(False)
        work[key] = raw.astype(object).where(~empty, EX_EMPTY)
    if column and work[column].nunique(dropna=False) + len(rows) > max_columns:
        raise ValueError(f"Pivot melebihi batas {max_columns} kolom. Batasi filter atau pilih kolom pivot dengan kategori lebih sedikit.")
    grouped = work.groupby(keys, dropna=False, observed=True, sort=False)
    if aggregation == "Jumlah baris":
        calculated = grouped.size()
    elif aggregation == "Total":
        calculated = grouped[metric_column].sum(min_count=1)
    elif aggregation == "Jumlah unik":
        calculated = grouped[metric_column].nunique(dropna=True)
    else:
        calculated = grouped[metric_column].agg({"Rata-rata": "mean", "Nilai terkecil": "min", "Nilai terbesar": "max"}[aggregation])
    if not column:
        result = calculated.rename(title).reset_index()
        result.attrs["ratio_columns"] = [title] if ratio_metric else []
        return result
    result = calculated.unstack(column, fill_value=0 if aggregation in {"Total", "Jumlah baris", "Jumlah unik"} else None)
    result = result.reindex(columns=sorted(result.columns, key=lambda v: str(v)))
    reserved = set(rows)
    headers = []
    for old in result.columns:
        label = str(old)
        candidate, suffix = label, 2
        while candidate in reserved:
            candidate = f"{label} ({suffix})"
            suffix += 1
        reserved.add(candidate)
        headers.append(candidate)
    result.columns = headers
    result = result.reset_index()
    result.attrs["ratio_columns"] = headers if ratio_metric else []
    return result


def ex_prefix(table):
    return "ex_view_" + table + "__"


def ex_default_settings(frame):
    cols = list(frame.columns)
    numeric = ex_numeric_columns(frame)
    metric = ex_metric_default(frame)
    dims = [c for c in cols if c not in numeric or c in {"Bulan", "Tahun", "Minggu"}]
    preferred = next((c for c in ["Area", "Site", "Umur", "Kategori", "Bulan", "Gudang"] if c in dims), dims[0] if dims else cols[0])
    default_cols = [c for c in ["Area", "Site", "Plant", "Material", "Nama", "Jenis", "Qty", "Nilai", "Kategori", "Subkategori", "Gudang", "Umur", "Sisa", "Jumlah", "Posting", "Gerak", "PO"] if c in cols]
    if len(cols) <= 16:
        default_cols = cols
    elif not default_cols:
        default_cols = cols[:16]
    default = {
        "query": "", "facets": [c for c in ["Area", "Site", "Jenis"] if c in cols],
        "columns": default_cols, "sort": [], "descending": [], "page_size": 50,
        "page": 1, "metric": metric, "metric_agg": "Rata-rata" if metric in EX_NON_ADDITIVE else "Total",
        "number_count": 0, "date_column": EX_NONE,
        "pivot_rows": [preferred], "pivot_column": EX_NONE, "pivot_value": metric or cols[0],
        "pivot_agg": "Rata-rata" if metric in EX_NON_ADDITIVE else ("Total" if metric else "Jumlah baris"),
        "chart_dimension": preferred, "chart_value": metric or cols[0],
        "chart_agg": "Rata-rata" if metric in EX_NON_ADDITIVE else ("Total" if metric else "Jumlah baris"),
        "chart_type": "Batang", "chart_top": 10,
    }
    for slot in range(3):
        default.update({f"n{slot}_column": metric, f"n{slot}_operator": "Minimal", f"n{slot}_value": 0.0, f"n{slot}_upper": 0.0})
    return default


def ex_jsonable(value):
    if isinstance(value, (dt.date, dt.datetime, pd.Timestamp)):
        return value.isoformat()
    if isinstance(value, (list, tuple)):
        return [ex_jsonable(item) for item in value]
    if isinstance(value, dict):
        return {str(k): ex_jsonable(v) for k, v in value.items()}
    if isinstance(value, np.generic):
        return value.item()
    return value


def ex_snapshot(table, frame):
    prefix = ex_prefix(table)
    settings = ex_default_settings(frame)
    for key in st.session_state:
        if key.startswith(prefix):
            field = key[len(prefix):]
            if field in settings or field.startswith("facet_") or field == "date_range":
                settings[field] = ex_jsonable(st.session_state[key])
    return {"version": 1, "table": table, "settings": settings}


def ex_validate_view(payload, results):
    """Validate a portable JSON preset; never interpret code or arbitrary objects."""
    if not isinstance(payload, dict) or type(payload.get("version")) is not int or payload.get("version") != 1:
        raise ValueError("Format tampilan tidak dikenali. Gunakan berkas JSON versi 1 dari aplikasi ini.")
    table = payload.get("table")
    if not isinstance(table, str) or table not in results:
        raise ValueError("Tabel dalam tampilan tersimpan belum tersedia pada laporan ini.")
    incoming = payload.get("settings")
    if not isinstance(incoming, dict) or not all(isinstance(key, str) for key in incoming):
        raise ValueError("Pengaturan tampilan harus berupa objek JSON.")
    frame = results[table]
    defaults = ex_default_settings(frame)
    clean = dict(defaults)
    numeric = ex_numeric_columns(frame)
    valid = set(frame.columns)
    active_rules = incoming.get("number_count", 0)
    if type(active_rules) is not int or not 0 <= active_rules <= 3:
        raise ValueError("Jumlah kondisi angka harus bilangan bulat antara nol dan tiga.")
    operators = ["Sama dengan", "Tidak sama dengan", "Lebih dari", "Minimal", "Kurang dari", "Maksimal", "Di antara", "Kosong", "Terisi"]
    for slot in range(active_rules):
        chosen = incoming.get(f"n{slot}_column")
        if not isinstance(chosen, str) or chosen not in numeric:
            raise ValueError("Kolom pada kondisi angka tersimpan tidak tersedia. Perbarui tampilan pada sumber asal atau atur kembali filter.")
        operator = incoming.get(f"n{slot}_operator")
        if not isinstance(operator, str) or operator not in operators:
            raise ValueError("Kondisi angka pada tampilan tersimpan tidak lengkap atau tidak dikenali.")
        for suffix in ([] if operator in {"Kosong", "Terisi"} else ["value", "upper"] if operator == "Di antara" else ["value"]):
            threshold = incoming.get(f"n{slot}_{suffix}")
            if type(threshold) not in {int, float} or not math.isfinite(threshold):
                raise ValueError("Batas kondisi angka tersimpan harus angka yang valid.")
        if operator == "Di antara" and incoming[f"n{slot}_value"] > incoming[f"n{slot}_upper"]:
            raise ValueError("Batas bawah kondisi angka tidak boleh melebihi batas atas.")
    active_date = incoming.get("date_column", EX_NONE)
    if active_date != EX_NONE and (not isinstance(active_date, str) or active_date not in valid or not pd.api.types.is_datetime64_any_dtype(frame[active_date])):
        raise ValueError("Kolom tanggal pada tampilan tersimpan tidak tersedia pada laporan ini.")
    if active_date != EX_NONE:
        date_range = incoming.get("date_range")
        if not isinstance(date_range, (list, tuple)) or len(date_range) != 2:
            raise ValueError("Filter tanggal tersimpan harus memiliki tanggal awal dan akhir yang lengkap.")
        try:
            if not all(isinstance(value, (str, dt.date)) for value in date_range):
                raise ValueError("wrong date type")
            parsed_range = [dt.date.fromisoformat(str(value)) for value in date_range]
            if parsed_range[0] > parsed_range[1]:
                raise ValueError("reversed dates")
        except (ValueError, TypeError) as error:
            raise ValueError("Rentang tanggal tersimpan tidak valid. Gunakan dua tanggal YYYY-MM-DD yang berurutan.") from error
        clean["date_range"] = parsed_range
    for key, value in incoming.items():
        if key.startswith("facet_") and value and key[6:] not in valid:
            raise ValueError(f"Kolom filter {key[6:]} tidak tersedia. Filter tersimpan tidak diterapkan agar cakupan data tidak berubah tanpa diketahui.")
    list_fields = {"columns", "sort", "descending", "facets", "pivot_rows"}
    col_fields = {"metric", "pivot_value", "chart_value", "chart_dimension"} | {f"n{i}_column" for i in range(3)}
    for key, value in incoming.items():
        if key in list_fields and (not isinstance(value, list) or not all(isinstance(v, str) for v in value)):
            raise ValueError(f"Pengaturan {key} harus berupa daftar nama kolom.")
        if key.startswith("facet_") and (not isinstance(value, list) or not all(isinstance(v, (str, int, float)) and not isinstance(v, bool) for v in value)):
            raise ValueError("Pilihan filter kategori harus berupa daftar nilai sederhana.")
        if key in col_fields | {"pivot_column", "date_column", "metric_agg", "pivot_agg", "chart_agg", "chart_type", "query"} and value is not None and not isinstance(value, str):
            raise ValueError(f"Pengaturan {key} harus berupa teks.")
        if key in list_fields and isinstance(value, list):
            clean[key] = list(dict.fromkeys(v for v in value[:1000] if isinstance(v, str) and v in valid))
        elif key.startswith("facet_") and key[6:] in valid and isinstance(value, list):
            clean[key] = [str(v) for v in value[:2000] if isinstance(v, (str, int, float))][:2000]
        elif key in col_fields and isinstance(value, str) and value in valid:
            if key == "metric" or key.startswith("n"):
                if value in numeric:
                    clean[key] = value
            else:
                clean[key] = value
        elif key in {"pivot_column", "date_column"} and isinstance(value, str) and (value == EX_NONE or value in valid):
            clean[key] = value
        elif key in {"metric_agg", "pivot_agg", "chart_agg"} and value in EX_AGGREGATIONS:
            clean[key] = value
        elif key == "query" and isinstance(value, str):
            clean[key] = value[:1000]
        elif key == "page_size" and value in [25, 50, 100, 250, 500]:
            clean[key] = int(value)
        elif key == "number_count" and type(value) is int and 0 <= value <= 3:
            clean[key] = value
        elif key == "chart_top" and value in [5, 10, 15, 20, 30, 50]:
            clean[key] = int(value)
        elif key == "chart_type" and value in ["Batang", "Garis"]:
            clean[key] = value
        elif re.fullmatch(r"n[0-2]_(value|upper)", key) and isinstance(value, (int, float)) and math.isfinite(value):
            clean[key] = float(value)
        elif re.fullmatch(r"n[0-2]_operator", key) and value in ["Sama dengan", "Tidak sama dengan", "Lebih dari", "Minimal", "Kurang dari", "Maksimal", "Di antara", "Kosong", "Terisi"]:
            clean[key] = value
        elif key == "date_range" and active_date == EX_NONE and isinstance(value, list) and len(value) == 2:
            try:
                clean[key] = [dt.date.fromisoformat(str(v)[:10]) for v in value]
            except (ValueError, TypeError):
                pass
    clean["pivot_rows"] = clean["pivot_rows"][:3]
    clean["page"] = 1
    if not clean["columns"]:
        clean["columns"] = defaults["columns"]
    if not clean["pivot_rows"]:
        clean["pivot_rows"] = defaults["pivot_rows"]
    return {"version": 1, "table": table, "settings": clean}


def ex_restore_settings(table, frame, settings):
    prefix = ex_prefix(table)
    for field, value in settings.items():
        key = prefix + field
        if key not in st.session_state:
            if field == "date_range" and isinstance(value, (tuple, list)):
                try:
                    value = tuple(dt.date.fromisoformat(str(v)[:10]) for v in value)
                except (ValueError, TypeError):
                    continue
            st.session_state[key] = value


def ex_reset_view(table):
    prefix = ex_prefix(table)
    for key in list(st.session_state):
        if key.startswith(prefix) or key.startswith("ex_export_" + table):
            del st.session_state[key]
    st.session_state.setdefault("ex_live_views", {}).pop(table, None)


def ex_select(label, options, key, default=None, **kwargs):
    options = list(options)
    if not options:
        return None
    if st.session_state.get(key) not in options:
        st.session_state[key] = default if default in options else options[0]
    return st.selectbox(label, options, key=key, **kwargs)


def ex_multiselect(label, options, key, default=None, **kwargs):
    options = list(options)
    current = st.session_state.get(key, default or [])
    if not isinstance(current, list):
        current = list(current) if isinstance(current, tuple) else []
    clean = [v for v in current if v in options]
    st.session_state[key] = clean
    return st.multiselect(label, options, key=key, **kwargs)


def ex_export_controls(frame, table, mode, revision, view, cutoff):
    token = "ex_export_" + table + "_" + mode
    settings = dict(view.get("settings", {}))
    settings.pop("page", None)
    signature = json.dumps({"revision": revision, "table": table, "mode": mode, "settings": settings}, sort_keys=True, ensure_ascii=False, default=str)
    c1, c2, c3 = st.columns([1.2, 1, 1])
    if c1.button("Siapkan unduhan " + ("pivot" if mode == "pivot" else "hasil filter"), key=token + "_prepare", disabled=frame.empty, icon=":material/download:", width="stretch"):
        try:
            with st.spinner("Menyiapkan seluruh baris hasil pilihan…"):
                info = pd.DataFrame({"Pengaturan": ["Tabel", "Tanggal posisi", "Isi", "Baris", "Pengaturan tampilan"], "Nilai": [table, str(cutoff), mode, str(len(frame)), json.dumps(view, ensure_ascii=False, default=str)]})
                payload = {"signature": signature, "csv": safe_csv_bytes(frame), "xlsx": None}
                try:
                    payload["xlsx"] = ekspor({"Hasil": frame, "Pengaturan": info})
                except ValueError as error:
                    payload["excel_error"] = str(error)
                st.session_state[token] = payload
        except (ValueError, TypeError, OverflowError) as error:
            st.error(f"Unduhan belum dapat disiapkan: {error}")
    ready = st.session_state.get(token, {})
    if ready.get("signature") == signature:
        filename = re.sub(r"[^A-Za-z0-9_-]+", "_", table).strip("_") + "_" + mode
        if ready.get("xlsx") is not None:
            c2.download_button("Excel", ready["xlsx"], filename + ".xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key=token + "_xlsx", width="stretch")
        elif ready.get("excel_error"):
            c2.caption("Excel belum tersedia.")
        c3.download_button("CSV", ready["csv"], filename + ".csv", "text/csv", key=token + "_csv", width="stretch")
        if ready.get("excel_error"):
            st.warning("CSV tetap tersedia. " + ready["excel_error"])
    st.caption("Unduhan mencakup seluruh baris hasil filter dan urutan kolom pilihan; tidak terbatas pada halaman tabel.")


def ex_pagination(frame, prefix, page_size=50):
    pages = max(1, math.ceil(len(frame) / page_size))
    key = prefix + "page"
    st.session_state[key] = min(max(1, int(st.session_state.get(key, 1))), pages)
    left, right = st.columns([4, 1])
    page = right.number_input("Halaman", min_value=1, max_value=pages, step=1, key=key)
    start = (page - 1) * page_size
    left.caption(f"Baris {angka_id(start + 1 if len(frame) else 0, 0)}–{angka_id(min(start + page_size, len(frame)), 0)} dari {angka_id(len(frame), 0)} · halaman {page} / {pages}")
    return frame.iloc[start:start + page_size]


def ex_render_pivot(frame, table, prefix, revision, cutoff):
    st.caption("Susun ringkasan seperti PivotTable. Perhitungan menggunakan seluruh hasil filter di atas.")
    a, b = st.columns([1.4, 1])
    with a:
        rows = ex_multiselect("Kelompok baris (maksimal 3)", list(frame.columns), prefix + "pivot_rows", max_selections=3)
    with b:
        column = ex_select("Pecah ke kolom", [EX_NONE] + [c for c in frame if c not in rows], prefix + "pivot_column")
    a, b = st.columns(2)
    with a:
        aggregation = ex_select("Perhitungan pivot", EX_AGGREGATIONS, prefix + "pivot_agg")
    values = list(frame.columns) if aggregation in {"Jumlah baris", "Jumlah unik"} else ex_numeric_columns(frame)
    if aggregation == "Total":
        values = [c for c in values if c not in EX_NON_ADDITIVE]
    with b:
        value = ex_select("Nilai pivot", values, prefix + "pivot_value", disabled=aggregation == "Jumlah baris")
    if not rows:
        st.info("Pilih sedikitnya satu kelompok baris untuk membuat pivot.")
        return
    if value in EX_RATIOS and aggregation == "Rata-rata":
        st.info("Rata-rata rasio dihitung sederhana per baris. Ini tidak sama dengan membagi total realisasi dengan total target.")
    try:
        pivot = ex_pivot_frame(frame, rows, column, value, aggregation)
    except ValueError as error:
        st.warning(str(error))
        return
    if pivot.empty:
        st.info("Belum ada baris untuk diringkas. Longgarkan filter di atas.")
        return
    st.caption(f"{angka_id(len(pivot), 0)} kelompok · {len(pivot.columns)} kolom · {aggregation}" + (f" {value}" if aggregation != "Jumlah baris" else ""))
    page = ex_pagination(pivot, prefix + "pivot_", 100)
    render_table(page, key=prefix + "pivot_grid", height=min(540, 42 + 35 * max(1, len(page))))
    ex_export_controls(pivot, table, "pivot", revision, ex_snapshot(table, frame), cutoff)


def ex_render_chart(frame, prefix):
    import altair as alt
    st.caption("Atur sumbu dan perhitungan. Grafik selalu memakai seluruh hasil filter, termasuk baris di halaman berikutnya.")
    a, b, c = st.columns(3)
    with a:
        dimension = ex_select("Kelompok / sumbu", list(frame.columns), prefix + "chart_dimension")
    with b:
        aggregation = ex_select("Perhitungan grafik", EX_AGGREGATIONS, prefix + "chart_agg")
    values = list(frame.columns) if aggregation in {"Jumlah baris", "Jumlah unik"} else ex_numeric_columns(frame)
    if aggregation == "Total":
        values = [c for c in values if c not in EX_NON_ADDITIVE]
    with c:
        value = ex_select("Nilai grafik", values, prefix + "chart_value", disabled=aggregation == "Jumlah baris")
    a, b = st.columns(2)
    ordered_dimension = bool(dimension and (pd.api.types.is_datetime64_any_dtype(frame[dimension]) or pd.api.types.is_numeric_dtype(frame[dimension])))
    with a:
        chart_type = ex_select("Jenis grafik", ["Batang", "Garis"] if ordered_dimension else ["Batang"], prefix + "chart_type")
    with b:
        top = ex_select("Jumlah kelompok ditampilkan", [5, 10, 15, 20, 30, 50], prefix + "chart_top", 10)
    if frame.empty or not dimension:
        st.info("Tidak ada data untuk digambarkan. Longgarkan filter di atas.")
        return
    if value in EX_RATIOS and aggregation == "Rata-rata":
        st.caption("Rata-rata rasio bersifat sederhana per baris dan bukan capaian tertimbang.")
    try:
        chart_data = ex_pivot_frame(frame, [dimension], value=value, aggregation=aggregation)
    except ValueError as error:
        st.warning(str(error))
        return
    metric = chart_data.columns[-1]
    groups = len(chart_data)
    ratio_metric = value in EX_RATIOS and aggregation not in {"Jumlah baris", "Jumlah unik"}
    metric_axis = alt.Axis(format=".0%") if ratio_metric else alt.Axis()
    tooltip_format = ".2%" if ratio_metric else ",.2f"
    if chart_type == "Garis":
        chart_data = chart_data[chart_data[dimension].ne(EX_EMPTY)].sort_values(dimension).tail(top)
        st.caption(f"Menampilkan {len(chart_data)} dari {groups} kelompok terakhir menurut {dimension}.")
        axis_type = "temporal" if pd.api.types.is_datetime64_any_dtype(frame[dimension]) else "quantitative"
        chart = alt.Chart(chart_data).mark_line(point=True, strokeWidth=3, color="#087F8C").encode(
            x=alt.X(field=dimension, type=axis_type, title=dimension),
            y=alt.Y(field=metric, type="quantitative", title=metric, scale=alt.Scale(zero=False), axis=metric_axis),
            tooltip=[alt.Tooltip(field=dimension, type=axis_type), alt.Tooltip(field=metric, type="quantitative", format=tooltip_format)],
        ).properties(height=330)
    else:
        chart_data = chart_data.sort_values(metric, ascending=False, na_position="last", kind="stable").head(top)
        chart_data[dimension] = chart_data[dimension].astype(str)
        st.caption(f"Menampilkan {len(chart_data)} dari {groups} kelompok dengan nilai terbesar. Kelompok lain tetap ada dalam hasil filter dan pivot.")
        chart = alt.Chart(chart_data).mark_bar(color="#087F8C", cornerRadiusEnd=4).encode(
            x=alt.X(field=metric, type="quantitative", title=metric, axis=metric_axis),
            y=alt.Y(field=dimension, type="nominal", title=None, sort="-x", axis=alt.Axis(labelLimit=220)),
            tooltip=[alt.Tooltip(field=dimension, type="nominal"), alt.Tooltip(field=metric, type="quantitative", format=tooltip_format)],
        ).properties(height=max(250, min(800, len(chart_data) * 30)))
    st.altair_chart(chart, width="stretch")


def render_explorer(results, cutoff, revision=0):
    st.caption("Pilih data, susun tampilan, lalu lihat tabel, pivot, atau grafik dengan filter yang sama.")
    ss = st.session_state
    live = ss.setdefault("ex_live_views", {})
    pending = ss.pop("ex_pending_view", None)
    if pending:
        try:
            pending = ex_validate_view(pending, results)
            target = pending["table"]
            ex_reset_view(target)
            ss["ex_table"] = target
            ss["ex_group"] = next((g for g, tables in EX_GROUPS.items() if target in tables), "Semua laporan")
            ex_restore_settings(target, results[target], pending["settings"])
            live[target] = pending
            ss["ex_notice"] = "Tampilan berhasil dimuat. Filter menyesuaikan data yang tersedia."
        except (ValueError, TypeError, KeyError) as error:
            st.error(f"Tampilan belum dapat dimuat: {error}")
    if ss.pop("ex_notice", None):
        st.success("Tampilan berhasil dimuat. Filter menyesuaikan data yang tersedia.")
    available_groups = [g for g, tables in EX_GROUPS.items() if any(t in results for t in tables)] + ["Semua laporan"]
    a, b = st.columns([1, 2])
    with a:
        group = ex_select("Kelompok laporan", available_groups, "ex_group")
    tables = list(results) if group == "Semua laporan" else [t for t in EX_GROUPS[group] if t in results]
    with b:
        table = ex_select("Tabel sumber analisis", tables, "ex_table")
    if not table:
        st.info("Laporan belum tersedia.")
        return
    frame = results[table]
    if not len(frame.columns):
        st.info("Tabel ini belum mempunyai kolom.")
        return
    prefix = ex_prefix(table)
    saved_live = live.get(table, {}).get("settings", ex_default_settings(frame))
    ex_restore_settings(table, frame, saved_live)
    if table in EX_NOTES:
        st.caption(EX_NOTES[table])
    with st.expander("Tampilan tersimpan · simpan, muat, atau pindahkan pengaturan"):
        st.caption("Simpanan sesi berlaku selama sesi terbuka. Unduh JSON untuk memakainya kembali; berkas ini berisi pengaturan, tanpa isi tabel.")
        saved = ss.setdefault("ex_saved_views", {})
        a, b, c = st.columns([2, 1, 1])
        name = a.text_input("Nama tampilan", placeholder="Contoh: Stok lama Area 1", key="ex_save_name", max_chars=80)
        if b.button("Simpan tampilan", key="ex_save", width="stretch", disabled=not name.strip()):
            saved[name.strip()] = ex_snapshot(table, frame)
            st.success("Tampilan disimpan di sesi ini.")
        c.button("Reset tampilan", key="ex_reset", on_click=ex_reset_view, args=(table,), width="stretch")
        if saved:
            a, b = st.columns([3, 1])
            selected = a.selectbox("Tampilan milik sesi ini", list(saved), key="ex_saved_selected")
            if b.button("Muat tampilan", key="ex_load", width="stretch"):
                ss["ex_pending_view"] = saved[selected]
                st.rerun()
        a, b = st.columns(2)
        with a:
            st.download_button("Unduh pengaturan JSON", json.dumps(ex_snapshot(table, frame), indent=2, ensure_ascii=False, default=str).encode("utf-8"), "Tampilan_BIMA.json", "application/json", key="ex_json_download", width="stretch")
        with b:
            imported = st.file_uploader("Muat pengaturan JSON", type=["json"], key="ex_json_upload")
            if imported is not None and st.button("Terapkan berkas tampilan", key="ex_json_apply"):
                try:
                    if imported.size > 256_000:
                        raise ValueError("Berkas pengaturan terlalu besar; batas 256 KB.")
                    payload = json.loads(imported.getvalue().decode("utf-8-sig"))
                    ss["ex_pending_view"] = ex_validate_view(payload, results)
                    st.rerun()
                except (ValueError, TypeError, KeyError, UnicodeError) as error:
                    st.error(f"Pengaturan tidak valid: {error}")
    query = st.text_input("Cari pada semua kolom", placeholder="Nama material, nomor PO, site, atau kata lain…", key=prefix + "query")
    numeric = ex_numeric_columns(frame)
    dates = [c for c in frame if pd.api.types.is_datetime64_any_dtype(frame[c])]
    categories = [c for c in frame if (c not in numeric and c not in dates) or c in {"Tahun", "Bulan", "Minggu"}]
    categories = [c for c in categories if frame[c].nunique(dropna=False) <= 2000]
    with st.expander("Atur filter", expanded=True):
        facets = ex_multiselect("Kolom kategori yang ingin difilter", categories, prefix + "facets")
        selected_categories = {}
        for first in range(0, len(facets), 3):
            slots = st.columns(3)
            for slot, col in zip(slots, facets[first:first + 3]):
                text = frame[col].astype("string")
                blank = text.isna() | text.str.strip().eq("").fillna(False)
                options = sorted(text[~blank].dropna().unique().tolist(), key=lambda v: str(v).casefold())
                if blank.any():
                    options = [EX_EMPTY] + options
                previous = ss.get(prefix + "facet_" + col, [])
                absent = [v for v in previous if isinstance(v, str) and v not in options]
                options += absent
                with slot:
                    selected_categories[col] = ex_multiselect(col, options, prefix + "facet_" + col, placeholder="Semua " + col.lower())
                    if absent:
                        st.caption("Pilihan belum ada pada data ini: " + ", ".join(absent[:5]) + ". Filter tetap diterapkan.")
        st.caption("Pilihan kosong berarti semua kategori. Untuk kolom dengan lebih dari 2.000 nilai unik, gunakan pencarian di atas.")
        rules = []
        if numeric:
            count = st.number_input("Jumlah kondisi angka", min_value=0, max_value=3, step=1, key=prefix + "number_count", help="Semua kondisi digabungkan dengan DAN. Kosong berbeda dari angka nol.")
            for slot in range(count):
                a, b, c, d = st.columns([1.2, 1.2, 1, 1])
                with a:
                    col = ex_select(f"Kolom angka {slot + 1}", numeric, prefix + f"n{slot}_column")
                with b:
                    operator = ex_select(f"Kondisi {slot + 1}", ["Sama dengan", "Tidak sama dengan", "Lebih dari", "Minimal", "Kurang dari", "Maksimal", "Di antara", "Kosong", "Terisi"], prefix + f"n{slot}_operator")
                with c:
                    low = st.number_input(f"Nilai {slot + 1}" + (" (rasio)" if col in EX_RATIOS else ""), key=prefix + f"n{slot}_value", format="%.4f", disabled=operator in {"Kosong", "Terisi"})
                with d:
                    high = st.number_input(f"Sampai {slot + 1}", key=prefix + f"n{slot}_upper", format="%.4f", disabled=operator != "Di antara")
                rules.append({"column": col, "operator": operator, "value": low, "upper": high})
            if any(rule["column"] in EX_RATIOS for rule in rules):
                st.caption("Filter rasio memakai nilai asli: 0,5 = 50%; 1 = 100%.")
        date_rule = None
        date_filter_incomplete = False
        if dates:
            a, b = st.columns(2)
            with a:
                date_col = ex_select("Kolom tanggal", [EX_NONE] + dates, prefix + "date_column")
            if date_col != EX_NONE:
                valid_dates = frame[date_col].dropna()
                if len(valid_dates):
                    earliest, latest = valid_dates.min().date(), valid_dates.max().date()
                    key = prefix + "date_range"
                    if key not in ss or not isinstance(ss[key], (tuple, list)):
                        ss[key] = (earliest, latest)
                    with b:
                        date_range = st.date_input("Rentang tanggal (inklusif)", key=key, format="DD/MM/YYYY")
                    if len(date_range) == 2:
                        date_rule = {"column": date_col, "start": date_range[0], "end": date_range[1]}
                    else:
                        date_filter_incomplete = True
                        st.warning("Lengkapi tanggal akhir. Hasil dan unduhan belum ditampilkan sampai rentang tanggal lengkap.")
                else:
                    date_filter_incomplete = True
                    st.warning("Kolom tanggal belum memiliki tanggal valid. Nonaktifkan filter tanggal atau perbaiki data sumber.")
    if date_filter_incomplete:
        live[table] = ex_snapshot(table, frame)
        return
    try:
        filtered = ex_filter_frame(frame, query, selected_categories, rules, date_rule)
    except ValueError as error:
        st.error(str(error))
        return
    with st.expander("Kolom, urutan, dan ringkasan angka", expanded=False):
        columns = ex_multiselect("Kolom tampil, sesuai urutan pilihan", list(frame.columns), prefix + "columns")
        a, b = st.columns(2)
        with a:
            sort = ex_multiselect("Urutkan berjenjang", list(frame.columns), prefix + "sort", help="Kolom pertama menjadi urutan utama; kolom berikutnya memecah nilai yang sama.")
        with b:
            descending = ex_multiselect("Kolom yang diurutkan menurun", sort, prefix + "descending", help="Kolom lain diurutkan menaik.")
        a, b, c = st.columns(3)
        with a:
            page_size = ex_select("Baris per halaman", [25, 50, 100, 250, 500], prefix + "page_size", 50)
        with b:
            metric = ex_select("Angka ringkasan", numeric, prefix + "metric") if numeric else None
        aggs = [a for a in EX_AGGREGATIONS if a != "Total" or metric not in EX_NON_ADDITIVE]
        with c:
            metric_agg = ex_select("Perhitungan ringkasan", aggs, prefix + "metric_agg") if numeric else "Jumlah baris"
    ordered = ex_sort_frame(filtered, sort, descending)
    a, b, c = st.columns([1, 1, 1.5])
    a.metric("Baris hasil filter", angka_id(len(filtered), 0))
    b.metric("Dari seluruh baris", angka_id(len(frame), 0))
    metric_value = ex_aggregate(filtered, metric, metric_agg)
    metric_text = "—" if metric_value is None or pd.isna(metric_value) else (angka_id(float(metric_value) * 100, 2) + "%" if metric in EX_RATIOS and metric_agg not in {"Jumlah baris", "Jumlah unik"} else angka_id(float(metric_value), 2 if metric_agg not in {"Jumlah baris", "Jumlah unik"} else 0))
    c.metric(f"{metric_agg}" + (f" · {metric}" if metric and metric_agg != "Jumlah baris" else ""), metric_text)
    table_tab, pivot_tab, chart_tab = st.tabs(["Tabel", "Pivot", "Grafik"])
    with table_tab:
        if not columns:
            st.info("Pilih setidaknya satu kolom di pengaturan tampilan.")
        elif ordered.empty:
            st.info("Tidak ada baris yang sesuai. Kosongkan pencarian atau longgarkan filter.")
        else:
            visible = ordered[columns]
            page = ex_pagination(visible, prefix, page_size)
            render_table(page, key=prefix + "grid", height=min(600, 42 + 35 * max(1, len(page))))
            st.caption("Klik judul kolom untuk pengurutan cepat pada halaman ini. Gunakan Urutkan berjenjang agar urutan semua halaman dan unduhan ikut berubah.")
            ex_export_controls(visible, table, "filter", revision, ex_snapshot(table, frame), cutoff)
    with pivot_tab:
        ex_render_pivot(filtered, table, prefix, revision, cutoff)
    with chart_tab:
        ex_render_chart(filtered, prefix)
    live[table] = ex_snapshot(table, frame)


# Screens. All business calculation is triggered only on load or explicit correction.
PAGES = ["Ringkasan", "Jelajah Data", "Koreksi Data", "Kualitas Data", "Ekspor Laporan"]


def render_sidebar(ready):
    with st.sidebar:
        st.markdown(
            '<div class="brand"><div class="brand-icon">B</div><div>'
            '<div class="brand-title">BIMA</div>'
            '<div class="brand-sub">Inventory workspace</div></div></div>',
            unsafe_allow_html=True,
        )
        st.caption("Monitoring persediaan")
        if ready:
            ss = st.session_state
            css = "status-chip demo" if ss.get("sim") else "status-chip"
            status = "DATA SIMULASI" if ss.get("sim") else "DATA UNGGAHAN"
            st.markdown(f'<span class="{css}">{status}</span>', unsafe_allow_html=True)
            st.markdown("**" + periode(ss.cut) + "**")
            st.markdown('<div class="side-section">RUANG KERJA</div>', unsafe_allow_html=True)
            nav = st.radio("Navigasi", PAGES, key="app_nav", label_visibility="collapsed")
            st.divider()
            st.caption(f"{len(ss.hasil)} tabel hasil · {sum(len(v) for v in ss.data.values()):,} baris sumber")
            with st.expander("Ganti data / periode", icon=":material/swap_horiz:"):
                new_cut = st.date_input(
                    "Tanggal posisi stok", value=ss.cut, format="DD/MM/YYYY", key="replace_cut",
                    help="Pastikan MB5B dan saldo awal sesuai dengan periode yang dipilih.",
                )
                files = st.file_uploader(
                    "Workbook pengganti", type=["xlsx"], accept_multiple_files=True,
                    key="replace_files",
                )
                if st.button("Proses workbook baru", disabled=not files, key="replace_run"):
                    try:
                        process_upload(files, new_cut)
                    except (ValueError, KeyError, OSError, RuntimeError) as exc:
                        st.error(f"Data pengganti belum dapat diproses: {exc}")
                st.caption("Hasil saat ini tetap tersedia jika pembacaan workbook baru gagal.")
                if st.button("Hitung ulang periode", key="replace_period"):
                    try:
                        result = hitung(ss.data, new_cut)
                        commit_dataset(
                            ss.data, result, new_cut, ss.get("sim", False),
                            ss.filenames, action="Ganti periode",
                        )
                        st.rerun()
                    except (ValueError, KeyError, RuntimeError) as exc:
                        st.error(f"Periode belum dapat diproses: {exc}")
            with st.expander("Berkas yang digunakan", icon=":material/folder_open:"):
                for filename in ss.get("filenames", []):
                    st.text(filename)
                st.caption("Diproses " + ss.get("loaded_at", "") + " WIB")
            st.caption("Perubahan disimpan selama sesi ini. Unduh salinan sumber untuk melanjutkan nanti.")
        else:
            nav = "Mulai"
            st.markdown('<div class="side-section">MULAI DALAM 3 LANGKAH</div>', unsafe_allow_html=True)
            for index, title, text in [
                ("1", "Siapkan sumber", "Unggah workbook atau coba simulasi."),
                ("2", "Atur analisis", "Pilih kolom, filter, pivot, dan grafik."),
                ("3", "Simpan hasil", "Unduh tabel pilihan atau seluruh laporan."),
            ]:
                st.markdown(
                    f'<div class="instruction"><span class="stepno">{index}</span>'
                    f'<div><b>{title}</b><p>{text}</p></div></div>', unsafe_allow_html=True,
                )
            st.divider()
            st.caption("Sumber wajib: MB5B dan MB51. Sumber pendukung melengkapi umur, target, dan rekonsiliasi.")
        st.markdown(f'<div class="footnote">PT BIMA · Persediaan {APP_VERSION}</div>', unsafe_allow_html=True)
    return nav


def render_landing():
    st.markdown(
        '<div class="hero"><div class="eyebrow">LOGISTIK / PERSEDIAAN</div>'
        '<div class="hero-title">Dari data persediaan,<br>menjadi keputusan yang jelas.</div>'
        '<div class="hero-description">Lihat posisi stok dan penyerapan, temukan material '
        'yang perlu ditindaklanjuti, lalu susun analisis sesuai kebutuhan Anda.</div>'
        '<div class="hero-tags"><span>Filter fleksibel</span><span>Pivot interaktif</span>'
        '<span>Koreksi & hitung ulang</span><span>Ekspor Excel</span></div></div>',
        unsafe_allow_html=True,
    )
    left, right = st.columns([1.5, 1], gap="large")
    with left.container(border=True):
        st.subheader("Mulai dari workbook Anda")
        st.caption("Pilih satu file template atau beberapa workbook asli sekaligus.")
        today = dt.datetime.now(ZoneInfo("Asia/Jakarta")).date()
        default_cut = today.replace(day=1) - dt.timedelta(days=1)
        cut = st.date_input(
            "Tanggal posisi stok", default_cut, format="DD/MM/YYYY", key="upload_cut",
            help="Posisi MB5B harus sesuai tanggal ini. Mutasi dihitung dari awal tahun hingga tanggal tersebut.",
        )
        files = st.file_uploader(
            "File sumber Excel", type=["xlsx"], accept_multiple_files=True, key="upload_files",
        )
        st.caption(
            "Nama sheet Input_MB5B maupun Input MB5B dikenali. "
            "Template terisi menjadi pengganti sumber asli yang sama."
        )
        if st.button(
            "Proses & buka dashboard", type="primary", width="stretch",
            disabled=not files, icon=":material/analytics:", key="upload_run",
        ):
            try:
                process_upload(files, cut)
            except Exception as exc:
                st.error(f"Workbook belum dapat diproses. {exc}")
                st.caption("Periksa nama sheet, kolom wajib, format angka, dan tanggal posisi stok.")
    with right.container(border=True):
        st.subheader("Jelajahi contoh terlebih dahulu")
        st.write("Coba semua fitur menggunakan data fiktif empat area dan delapan site.")
        st.caption("Periode simulasi: 30 November 2026. Data ini tidak menggambarkan persediaan PT BIMA.")
        if st.button(
            "Buka simulasi interaktif", width="stretch", type="secondary",
            icon=":material/arrow_forward:", key="load_demo",
        ):
            try:
                process_upload([], dt.date(2026, 11, 30), simulation=True)
            except Exception as exc:
                st.error(f"Simulasi belum dapat dibuka: {exc}")
        st.divider()
        st.markdown("**Template siap isi**")
        st.download_button(
            "Template kosong", template_bytes("empty"), "Template_Input_Persediaan.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            width="stretch", icon=":material/download:", key="empty_template",
        )
        st.download_button(
            "Contoh pengisian", template_bytes("demo"), "Contoh_Persediaan_Fiktif.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            width="stretch", icon=":material/download:", key="demo_template",
        )
    with st.expander("Panduan sumber dan kolom yang dikenali"):
        st.write(
            "Untuk susunan workbook yang berbeda, pindahkan data ke sheet Input_ pada template. "
            "Kode material, plant, PO, dan dokumen sebaiknya disimpan sebagai teks agar angka nol di depan tetap utuh."
        )
        guide = pd.DataFrame([
            {"Sumber": key, "Keterangan": SOURCE_LABELS[key], "Sheet asli": value[0],
             "Sheet template": "Input_" + key, "Kolom template": value[3],
             "Wajib": "Ya" if key in {"MB5B", "MB51"} else "Pendukung"}
            for key, value in S.items()
        ])
        render_table(guide, key="landing_sources", height=600)


def dashboard_filters(results):
    scope_rows = pd.concat(
        [results[name][["Area", "Site"]] for name in ["Inventory", "Mutasi site", "Kinerja site"]],
        ignore_index=True,
    ).drop_duplicates()
    available_areas = sorted(scope_rows.Area.dropna().astype(str).unique().tolist())
    if "dash_areas" in st.session_state:
        st.session_state.dash_areas = [
            item for item in st.session_state.dash_areas if item in available_areas
        ]
    with st.container(border=True):
        col1, col2, col3 = st.columns([1, 1.4, 1])
        with col1:
            areas = st.multiselect(
                "Area", available_areas, key="dash_areas", placeholder="Semua area",
                format_func=lambda value: value or "(Belum terpetakan)",
            )
        area_inventory = scoped(scope_rows, areas)
        available_sites = sorted(area_inventory.Site.dropna().astype(str).unique().tolist())
        if "dash_sites" in st.session_state:
            st.session_state.dash_sites = [
                item for item in st.session_state.dash_sites if item in available_sites
            ]
        with col2:
            sites = st.multiselect(
                "Site", available_sites, key="dash_sites", placeholder="Semua site",
                format_func=lambda value: value or "(Belum terpetakan)",
            )
        with col3:
            scale_label = st.selectbox(
                "Satuan grafik", ["Juta rupiah", "Miliar rupiah", "Rupiah"], key="dash_scale",
            )
        st.caption("Filter ini berlaku pada seluruh KPI, grafik, dan rincian di Ringkasan.")
    factor = {"Juta rupiah": 1e6, "Miliar rupiah": 1e9, "Rupiah": 1}[scale_label]
    return areas, sites, scale_label, factor


def render_overview(results, cut):
    areas, sites, scale_label, factor = dashboard_filters(results)
    inv = scoped(results["Inventory"], areas, sites)
    age = scoped(results["Detail umur"], areas, sites)
    age = age[age.Sisa > 0]
    performance = scoped(results["Kinerja site"], areas, sites)
    monthly = scope_monthly(results, cut, areas, sites)
    old_value = age.loc[age.Umur.eq(">1 tahun"), "Jumlah"].sum()
    age_value = age.Jumlah.sum()
    old_ratio = old_value / age_value if age_value else 0
    target = performance.Target.sum()
    actual = performance.Realisasi.sum()
    np_value = age.loc[age.Pengadaan.eq(NP), "Jumlah"].sum()
    kpi_cards([
        ("Nilai persediaan", inv.Nilai.sum(),
         f"{inv.Material.nunique()} material · {inv.Plant.nunique()} plant · sumber MB5B"),
        ("Stok di atas 1 tahun", old_value,
         f"{angka_id(old_ratio * 100, 1)}% dari nilai hasil umur"),
        ("Penyerapan stok lama", actual,
         f"{angka_id(actual / target * 100, 1)}% dari target site terpilih" if target
         else "Target site belum tersedia"),
        ("Nonpenyelenggara", np_value, "Sisa stok dari klasifikasi sumber"),
    ])
    delta = monthly.Akhir.iloc[-1] - inv.Nilai.sum()
    age_delta = age_value - inv.Nilai.sum()
    if abs(delta) > 1 or abs(age_delta) > 1:
        st.warning(
            f"Perlu rekonsiliasi pada cakupan terpilih: selisih mutasi–MB5B {rupiah(delta)}; "
            f"selisih umur–MB5B {rupiah(age_delta)}. Buka Kualitas Data untuk rincian."
        )
    if inv.empty:
        st.info("MB5B tidak memuat persediaan pada cakupan ini. Mutasi dan target yang tersedia tetap ditampilkan.")
    left, right = st.columns([1.55, 1], gap="medium")
    with left.container(border=True):
        title_col, select_col = st.columns([1.1, 1])
        title_col.subheader("Pergerakan persediaan")
        with select_col:
            mode = st.selectbox(
                "Tampilan mutasi", ["Saldo akhir", "Masuk & keluar"],
                label_visibility="collapsed", key="dash_trend_mode",
            )
        st.caption(f"Januari–{BULAN[cut.month - 1]} {cut.year} · {scale_label.lower()}")
        plot = monthly.copy()
        plot["Periode"] = pd.to_datetime({
            "year": [cut.year] * len(plot), "month": plot.Bulan.astype(int), "day": 1,
        })
        plot["NamaBulan"] = plot.Bulan.map(lambda value: BULAN[int(value) - 1])
        if mode == "Saldo akhir":
            plot["Saldo"] = plot.Akhir / factor
            plot["NilaiRupiah"] = plot.Akhir.map(rupiah)
            base = alt.Chart(plot).encode(
                x=alt.X("Periode:T", title=None, axis=alt.Axis(format="%b", labelAngle=0)),
                y=alt.Y("Saldo:Q", title=None, scale=alt.Scale(zero=False)),
                tooltip=[alt.Tooltip("NamaBulan:N", title="Bulan"),
                         alt.Tooltip("NilaiRupiah:N", title="Saldo akhir")],
            )
            chart = (
                base.mark_area(color="#27b69c", opacity=.10)
                + base.mark_line(color="#087f75", strokeWidth=3, point=alt.OverlayMarkDef(size=50))
            )
        else:
            flow = plot.melt(
                id_vars=["Periode", "NamaBulan"], value_vars=["Masuk", "Keluar"],
                var_name="Arus", value_name="Rupiah",
            )
            flow["Nilai"] = flow.Rupiah / factor
            chart = alt.Chart(flow).mark_bar(cornerRadiusTopLeft=3, cornerRadiusTopRight=3).encode(
                x=alt.X("Periode:T", title=None, axis=alt.Axis(format="%b")),
                xOffset="Arus:N", y=alt.Y("Nilai:Q", title=None),
                color=alt.Color("Arus:N", scale=alt.Scale(
                    domain=["Masuk", "Keluar"], range=["#087f75", "#dca552"]),
                    legend=alt.Legend(orient="bottom", title=None)),
                tooltip=["NamaBulan:N", "Arus:N", alt.Tooltip("Rupiah:Q", format=",.0f")],
            )
        st.altair_chart(chart.properties(height=260), width="stretch")
        last = monthly.iloc[-1]
        st.caption(
            f"Bulan ini · Masuk {singkat(last.Masuk)}  /  Keluar {singkat(last.Keluar)}"
        )
    with right.container(border=True):
        st.subheader("Umur persediaan")
        st.caption("Distribusi nilai sisa stok · " + scale_label.lower())
        age_groups = age.groupby("Umur", dropna=False).Jumlah.sum().reset_index()
        age_groups["Nilai"] = age_groups.Jumlah / factor
        age_groups["NilaiRupiah"] = age_groups.Jumlah.map(rupiah)
        chart = alt.Chart(age_groups).mark_bar(
            cornerRadiusEnd=5, height=22,
        ).encode(
            y=alt.Y("Umur:N", sort=UMUR + ["Belum diketahui"], title=None),
            x=alt.X("Nilai:Q", title=None),
            color=alt.Color("Umur:N", scale=alt.Scale(
                domain=UMUR + ["Belum diketahui"],
                range=["#087f75", "#3da69c", "#6d91b1", "#a1afc5", "#d49a42", "#a9b4be"],
            ), legend=None),
            tooltip=["Umur:N", alt.Tooltip("NilaiRupiah:N", title="Nilai")],
        )
        st.altair_chart(chart.properties(height=260), width="stretch")
        unknown = age.loc[age.Umur.eq("Belum diketahui"), "Jumlah"].sum()
        st.caption(
            f"Umur belum diketahui: {singkat(unknown)}" if unknown else
            "Kelompok umur mengikuti tanggal beli dan aturan FIFO pada sumber."
        )
    left, right = st.columns([1.05, 1.5], gap="medium")
    with left.container(border=True):
        title_col, select_col = st.columns([1.15, 1])
        title_col.subheader("Komposisi nilai stok")
        with select_col:
            dimension = st.selectbox(
                "Kelompok komposisi", ["Area", "Site", "Kategori", "Jenis"],
                key="dash_composition", label_visibility="collapsed",
            )
        ranking = inv.groupby(dimension, dropna=False).Nilai.sum().nlargest(10).reset_index()
        ranking["NilaiRp"] = ranking.Nilai.map(rupiah)
        ranking["Nilai"] = ranking.Nilai / factor
        chart = alt.Chart(ranking).mark_bar(
            color="#537d9e", cornerRadiusEnd=4, height=22,
        ).encode(
            y=alt.Y(f"{dimension}:N", title=None, sort="-x",
                    axis=alt.Axis(labelLimit=175)),
            x=alt.X("Nilai:Q", title=None),
            tooltip=[dimension, alt.Tooltip("NilaiRp:N", title="Nilai")],
        )
        st.altair_chart(chart.properties(height=240), width="stretch")
        st.caption("Maksimal 10 kelompok terbesar · " + scale_label.lower())
    with right.container(border=True):
        st.subheader("Capaian penyerapan per site")
        st.caption("Realisasi kumulatif stok lama terhadap target site pada bulan terpilih.")
        perf = performance[["Area", "Site", "Realisasi", "Target", "Capaian"]].copy()
        perf = perf.sort_values("Capaian", ascending=True, na_position="last")
        render_table(perf.head(10), key="dash_performance", height=300)
        if len(perf) > 10:
            st.caption(f"10 dari {len(perf)} site. Seluruh baris tersedia di Jelajah Data → Penyerapan.")
    with st.container(border=True):
        title, action = st.columns([3, 1])
        title.subheader("Material lama untuk ditinjau")
        with action:
            st.button("Jelajahi rincian", on_click=go_explorer, width="stretch",
                      icon=":material/table_view:", key="overview_explore")
        st.caption("10 material dengan nilai sisa terbesar dan umur di atas 1 tahun pada cakupan terpilih.")
        aged = age[age.Hari > 365]
        review = (
            aged.groupby(["Area", "Site", "Material", "Nama", "Unit"], dropna=False)[["Sisa", "Jumlah"]]
            .sum().reset_index().sort_values("Jumlah", ascending=False).head(10)
        )
        if review.empty:
            st.success("Tidak ada sisa stok berumur di atas 1 tahun pada cakupan ini.")
        else:
            render_table(review, key="dash_priority", height=350, pinned=["Material"])
    with st.expander("Cara membaca ringkasan dan cakupan angka"):
        st.markdown(
            "**Nilai persediaan** berasal dari MB5B. **Umur** berasal dari hasil FIFO "
            "dan dapat berbeda bila riwayat atau harga belum lengkap. **Penyerapan** menggunakan "
            "Kinerja site; target area pada workbook dapat berbeda dari jumlah target site. "
            "Sumber perhitungan tidak berubah saat filter tampilan digunakan."
        )
        st.markdown(
            "Tanggal posisi stok membatasi transaksi hingga tanggal tersebut. "
            "Pada tanggal yang belum akhir bulan, hasil merupakan posisi berjalan."
        )


def prepare_editor(frame, source):
    editable = frame.copy()
    configs = {}
    required = (
        {"Material", "Plant", "Qty", "Nilai", "Jenis"}
        | ({"Posting", "Quantity", "Gerak"} if source in {"MB51", "Riwayat"} else set())
    ) if source in {"MB5B", "MB51", "Riwayat"} else set()
    for col in editable:
        numeric = col in {"Qty", "Nilai", "Quantity", "Saldo", "Tahun"} or bool(re.fullmatch(r"[MWH]\d+", col))
        if numeric:
            editable[col] = pd.to_numeric(editable[col].replace("", np.nan), errors="coerce").astype(float)
            configs[col] = st.column_config.NumberColumn(
                col, required=col in required, format="localized",
                help="Masukkan angka tanpa awalan Rp. Sel kosong pada data pendukung dihitung sebagai nol.",
            )
        elif col in {"Posting", "Tanggal"}:
            editable[col] = tanggal(editable[col]).dt.date
            configs[col] = st.column_config.DateColumn(
                col, format="DD/MM/YYYY", required=col in required,
            )
        elif col == "Jenis" and source in {"MB5B", "MB51", "Riwayat"}:
            editable[col] = editable[col].fillna("").astype(str).str.upper()
            configs[col] = st.column_config.SelectboxColumn(
                col, options=["INV", "KON"], required=True,
            )
        else:
            editable[col] = editable[col].fillna("").astype(str)
            configs[col] = st.column_config.TextColumn(
                col, required=col in required, pinned=col in {"Material", "Plant"},
            )
    return editable, configs


def render_corrections(cut):
    ss = st.session_state
    st.info(
        "Edit sel atau tempel beberapa sel dari Excel, lalu pilih Terapkan & hitung ulang. "
        "Hasil laporan diperbarui hanya setelah seluruh data lolos pemeriksaan.",
        icon=":material/edit_note:",
    )
    source_col, size_col = st.columns([3, 1])
    with source_col:
        source = st.selectbox(
            "Sumber yang akan dikoreksi", list(S), format_func=lambda value: SOURCE_LABELS[value],
            key="edit_source",
        )
    with size_col:
        page_size = st.selectbox("Baris per halaman", [50, 100, 250, 500], index=1, key="edit_size")
    original = ss.data[source]
    pages = max(1, math.ceil(len(original) / page_size))
    page_key = f"edit_page_{source}_{page_size}"
    if ss.get(page_key, 1) > pages:
        ss[page_key] = pages
    one, two = st.columns([1, 4])
    with one:
        page = st.number_input("Halaman sumber", min_value=1, max_value=pages, step=1, key=page_key)
    start = (page - 1) * page_size
    end = min(start + page_size, len(original))
    with two:
        st.caption(
            f"Input_{source} · {angka_id(len(original), 0)} baris total · "
            f"baris {start + 1 if len(original) else 0}–{end}. "
            "Penambahan atau penghapusan hanya memengaruhi halaman ini."
        )
    editable, configs = prepare_editor(original.iloc[start:end], source)
    editable.index = pd.RangeIndex(start + 1, start + 1 + len(editable))
    with st.form(f"correction_form_{source}_{page}_{ss.revision}_{page_size}"):
        changed = st.data_editor(
            editable, column_config=configs, num_rows="dynamic", width="stretch",
            height=470, key=f"edit_grid_{source}_{page}_{ss.revision}_{page_size}",
        )
        note = st.text_input("Catatan perubahan (opsional)", max_chars=250,
                             placeholder="Contoh: koreksi tanggal posting sesuai dokumen sumber.")
        apply = st.form_submit_button("Terapkan & hitung ulang", type="primary")
    if apply:
        try:
            new_data = dict(ss.data)
            new_data[source] = pd.concat(
                [original.iloc[:start], changed, original.iloc[end:]], ignore_index=True,
            )
            with st.spinner("Memeriksa perubahan dan memperbarui hasil…"):
                result = hitung(new_data, cut)
            ss.undo = {"data": ss.data, "hasil": ss.hasil, "source": source}
            ss.data, ss.hasil = new_data, result
            ss.revision += 1
            ss.audit.append({
                "Waktu": dt.datetime.now(ZoneInfo("Asia/Jakarta")).isoformat(timespec="seconds"),
                "Tindakan": "Koreksi sumber", "Sumber": source, "Baris": len(new_data[source]),
                "Catatan": note.strip(),
            })
            ss.flash = f"Perubahan {source} diterapkan dan seluruh laporan telah dihitung ulang."
            st.rerun()
        except Exception as exc:
            st.error(f"Perubahan belum diterapkan: {exc}")
            st.caption("Hasil terakhir yang berhasil diproses masih digunakan.")
    a, b = st.columns([1.2, 2])
    with a:
        if st.button(
            "Urungkan perubahan terakhir", disabled="undo" not in ss,
            icon=":material/undo:", key="edit_undo",
        ):
            previous = ss.pop("undo")
            ss.data, ss.hasil = previous["data"], previous["hasil"]
            ss.revision += 1
            ss.audit.append({
                "Waktu": dt.datetime.now(ZoneInfo("Asia/Jakarta")).isoformat(timespec="seconds"),
                "Tindakan": "Urungkan koreksi", "Sumber": previous["source"],
                "Baris": len(ss.data[previous["source"]]),
            })
            ss.flash = "Perubahan terakhir berhasil diurungkan."
            st.rerun()
    with b:
        st.caption(
            "Hanya perubahan terakhir yang dapat diurungkan. Untuk menyimpan pekerjaan setelah "
            "sesi ditutup, unduh semua sumber melalui Ekspor Laporan."
        )
    with st.expander("Riwayat perubahan sesi"):
        render_table(pd.DataFrame(ss.audit), key="edit_audit", height=350)


def render_quality(results):
    inv = results["Inventory"].Nilai.sum()
    balance = results["Mutasi bulanan"].Akhir.iloc[-1]
    age = results["Umur"].Jumlah.sum()
    findings = results["Kontrol"]
    left, middle, right = st.columns(3)
    left.metric("Selisih mutasi–MB5B", singkat(balance - inv), help="Idealnya nol.")
    middle.metric("Selisih umur–MB5B", singkat(age - inv), help="Idealnya nol.")
    right.metric("Kunci stok berbeda", angka_id(len(results["Selisih stok"]), 0))
    st.caption("Pemeriksaan menggunakan seluruh data laporan. Filter pada Ringkasan atau Jelajah Data tidak diterapkan.")
    if findings.empty:
        st.success("Pemeriksaan yang tersedia tidak menemukan selisih atau kekurangan sumber.")
    else:
        st.warning(f"Ada {len(findings)} jenis catatan yang perlu ditinjau sebelum laporan digunakan.")
        render_table(findings, key="quality_findings", height=450)
    status = pd.DataFrame([
        {"Sumber": key, "Keterangan": SOURCE_LABELS[key], "Baris": len(frame),
         "Status": "Terisi" if len(frame) else "Kosong",
         "Kebutuhan": "Wajib" if key in {"MB5B", "MB51"} else "Pendukung"}
        for key, frame in st.session_state.data.items()
    ])
    tabs = st.tabs(["Kelengkapan sumber", "Selisih per material", "Rekonsiliasi per site", "Catatan rumus"])
    with tabs[0]:
        render_table(status, key="quality_sources", height=640)
        st.caption(
            "Sumber pendukung yang kosong dapat membatasi kualitas analisis umur, kategori, target, atau tren. "
            "Tidak semua sumber pendukung diwajibkan oleh mesin hitung."
        )
    with tabs[1]:
        rows = results["Selisih stok"]
        if rows.empty:
            st.success("Kuantitas dan nilai sisa stok sesuai MB5B pada setiap material/plant/jenis.")
        else:
            render_table(rows.head(500), key="quality_stock_diff", height=500)
            st.caption(f"Pratinjau {min(500, len(rows))} dari {len(rows)} baris. Semua baris tersedia di Jelajah Data.")
            st.download_button("Unduh seluruh selisih CSV", safe_csv_bytes(rows), "Selisih_Stok.csv", mime="text/csv")
    with tabs[2]:
        cols = ["Area", "Site", "Saldo", "Masuk", "Keluar", "Akhir", "MB5B", "Selisih"]
        rows = results["Mutasi site"][cols].sort_values(
            "Selisih", key=lambda values: values.abs(), ascending=False,
        )
        render_table(rows.head(500), key="quality_site_diff", height=500)
        if len(rows) > 500:
            st.caption(f"500 dari {len(rows)} site. Seluruhnya tersedia di Jelajah Data.")
    with tabs[3]:
        st.markdown(
            "- **Saldo akhir:** saldo awal + masuk − keluar.\n"
            "- **Sisa umur:** FIFO pada kode sumber, dinilai memakai harga MB5B.\n"
            "- **Tanggal peralihan:** transaksi 2024 tetap menggunakan tanggal CENTRA.\n"
            "- **Penyerapan:** tanda pada BulanIni dan Penyerapan mengikuti workbook asal.\n"
            "- **Rencana:** tetap memakai H1–H30 sesuai template, termasuk bulan dengan 31 hari.\n"
            "- **Target nol:** Capaian kosong; nilai Skor mengikuti rumus awal.\n"
            "- **Jenis pengadaan:** klasifikasi mengikuti ME5A dan ZMM078 pada kode awal."
        )
        st.caption(
            "Pemeriksaan ini tidak membuktikan kelengkapan transaksi di sistem asal. "
            "Pastikan file MB5B dan MB51 menggambarkan posisi yang sama."
        )


def render_exports(results, cut):
    ss = st.session_state
    st.caption(
        "Ekspor Laporan memuat tabel lengkap. Untuk hanya baris dan kolom pilihan, gunakan unduhan di Jelajah Data."
    )
    tab1, tab2, tab3 = st.tabs(["Laporan Excel", "Sumber untuk dilanjutkan", "Riwayat perubahan"])
    with tab1:
        presets = {
            "Ringkasan manajemen": ["Mutasi bulanan", "Mutasi area", "Umur", "Kinerja area", "Non area", "Kontrol"],
            "Stok & umur": ["Inventory", "Stok per lokasi", "Kategori", "Umur", "Umur site", "Selisih stok"],
            "Semua tabel": list(results),
            "Pilih sendiri": [],
        }
        with st.form("export_report_form"):
            preset = st.selectbox("Paket laporan", list(presets), key="export_preset")
            custom = st.multiselect(
                "Tabel untuk pilihan sendiri", list(results), key="export_custom",
                help="Digunakan saat paket Pilih sendiri dipilih.",
            )
            submitted = st.form_submit_button("Siapkan workbook", type="primary")
        if submitted:
            selected = custom if preset == "Pilih sendiri" else presets[preset]
            if not selected:
                st.warning("Pilih sedikitnya satu tabel.")
                ss.pop("export_report_payload", None)
            else:
                try:
                    with st.spinner("Menyusun workbook lengkap…"):
                        payload = ekspor({name: results[name] for name in selected if name in results})
                    ss.export_report_payload = (ss.revision, selected, payload)
                except Exception as exc:
                    ss.pop("export_report_payload", None)
                    st.error(f"Workbook belum dapat disiapkan: {exc}")
        prepared = ss.get("export_report_payload")
        if prepared and prepared[0] == ss.revision:
            st.success("Workbook siap: " + ", ".join(prepared[1]))
            st.download_button(
                "Unduh workbook yang disiapkan", prepared[2],
                f"Persediaan_{cut.isoformat()}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary", icon=":material/download:", key="download_report",
            )
            st.caption("Jika pilihan paket diubah, klik Siapkan workbook kembali untuk memperbarui unduhan.")
    with tab2:
        st.markdown("**Simpan semua koreksi untuk sesi berikutnya**")
        st.write(
            "Salinan ini berisi seluruh sumber terbaru dalam sheet Input_. "
            "Unggah kembali salinan tersebut dan gunakan tanggal posisi stok yang sama untuk melanjutkan."
        )
        if st.button("Siapkan salinan seluruh sumber", type="primary", key="export_sources_prepare"):
            try:
                with st.spinner("Menyiapkan salinan sumber…"):
                    ss.export_source_payload = (ss.revision, ekspor(ss.data, template=True))
            except Exception as exc:
                ss.pop("export_source_payload", None)
                st.error(f"Salinan belum dapat dibuat: {exc}")
        prepared = ss.get("export_source_payload")
        if prepared and prepared[0] == ss.revision:
            st.download_button(
                "Unduh sumber terbaru", prepared[1], f"Sumber_Persediaan_{cut.isoformat()}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key="download_sources", icon=":material/download:",
            )
        st.caption("Pengaturan filter/pivot disimpan terpisah sebagai berkas tampilan JSON di Jelajah Data.")
    with tab3:
        audit = pd.DataFrame(ss.audit)
        render_table(audit, key="export_audit_table", height=350)
        st.download_button(
            "Unduh riwayat perubahan CSV", safe_csv_bytes(audit),
            f"Riwayat_Koreksi_{cut.isoformat()}.csv", mime="text/csv",
        )
        st.caption("Riwayat hanya mencakup sesi ini; aplikasi belum menyimpan histori ke database.")


def main():
    st.set_page_config(
        page_title="BIMA | Persediaan", page_icon="📦", layout="wide",
        initial_sidebar_state="expanded",
    )
    missing_packages = missing_excel_packages()
    if missing_packages:
        render_dependency_setup(missing_packages)
        return
    gaya()
    ss = st.session_state
    if ss.pop("reset_views_pending", False):
        _reset_view_keys()
    pending_nav = ss.pop("pending_nav", None)
    if pending_nav:
        ss.app_nav = pending_nav
    ready = "hasil" in ss
    if ready and ss.get("app_nav") not in PAGES:
        ss.app_nav = "Ringkasan"
    nav = render_sidebar(ready)
    st.markdown('<div class="crumb">PT BIMA &nbsp; / &nbsp; LOGISTIK &nbsp; / &nbsp; PERSEDIAAN</div>',
                unsafe_allow_html=True)
    if not ready:
        render_landing()
        return
    subtitles = {
        "Ringkasan": "Posisi stok, umur material, dan capaian penyerapan dalam satu pandangan.",
        "Jelajah Data": "Susun tampilan sesuai pertanyaan Anda: pilih kolom, filter, pivot, lalu ekspor.",
        "Koreksi Data": "Perbaiki data sumber dan hitung ulang seluruh hasil dalam satu langkah.",
        "Kualitas Data": "Tinjau kelengkapan sumber serta kecocokan saldo, mutasi, dan umur persediaan.",
        "Ekspor Laporan": "Siapkan workbook pilihan dan simpan sumber yang telah dikoreksi.",
    }
    st.title(nav)
    st.caption(subtitles[nav])
    flash = ss.pop("flash", None)
    if flash:
        st.success(flash)
    if ss.get("sim"):
        st.caption("MODE SIMULASI · Seluruh site, material, vendor, dan angka pada contoh bersifat fiktif.")
    if ss.cut.day != calendar.monthrange(ss.cut.year, ss.cut.month)[1]:
        st.warning("Tanggal posisi stok belum akhir bulan. Hasil menunjukkan posisi berjalan sampai tanggal tersebut.")
    missing = ss.hasil["Sumber"].query("Baris == 0").Input.tolist()
    if missing and nav != "Kualitas Data":
        st.warning("Sumber pendukung belum lengkap: " + ", ".join(missing) + ". Tinjau Kualitas Data.")
    master_notes = ss.hasil["Kontrol"]
    master_notes = master_notes[master_notes.Catatan.str.startswith("Master ", na=False)]
    if not master_notes.empty and nav != "Kualitas Data":
        st.warning(
            "Ada referensi master yang berbeda untuk kode yang sama. "
            "Pemetaan mengikuti baris pertama sesuai kode awal. "
            "Rincian catatan tersedia di Kualitas Data."
        )
    if nav == "Ringkasan":
        render_overview(ss.hasil, ss.cut)
    elif nav == "Jelajah Data":
        render_explorer(ss.hasil, ss.cut, ss.revision)
    elif nav == "Koreksi Data":
        render_corrections(ss.cut)
    elif nav == "Kualitas Data":
        render_quality(ss.hasil)
    elif nav == "Ekspor Laporan":
        render_exports(ss.hasil, ss.cut)


if __name__ == "__main__":
    main()
