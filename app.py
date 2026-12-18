"""Monitoring Persediaan BIMA. Jalankan dengan streamlit run app.py pada Python 3.12."""
import calendar
import datetime as dt
import io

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
            x[c] = x[c].ne("").astype(int)
    if k == "AwalSerap":
        x = x[pd.to_numeric(x.Tahun, errors="coerce").notna()]
    if k == "Target":
        x = x[x.Area.astype(str).str.lower().str.startswith("area ")]
    if k == "Tren":
        x = x[(x.Gudang != "Total") & pd.to_numeric(x.Tahun, errors="coerce").notna()]
    return x[x.iloc[:, 0].ne("")].reset_index(drop=True)


def baca(files, info=lambda x: None):
    import pandas as pd
    from python_calamine import CalamineWorkbook
    data = kosong()
    asal = {}
    pengganti = set()
    for file in files:
        file.seek(0)
        book = CalamineWorkbook.from_filelike(file)
        for name in book.sheet_names:
            for k, (sheet, _, _, cols) in S.items():
                template = name == "Input_" + k
                if not template and name != sheet:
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
                if template:
                    raw.columns = raw.iloc[0]
                    x = raw.iloc[1:][cols.split()].copy()
                    x = x[x.iloc[:, 0] != ""]
                else:
                    x = pilih(k, raw)
                if x.empty:
                    continue
                if k in asal:
                    if template and not asal[k].startswith("Input_"):
                        pengganti.add(k)
                    elif not template and asal[k].startswith("Input_"):
                        pengganti.add(k)
                        continue
                    else:
                        raise ValueError(
                            "Sumber ganda untuk " + k + ". Pilih satu versi."
                        )
                data[k] = x.reset_index(drop=True)
                asal[k] = name
                del raw, sh
        book.close()
    if not asal:
        raise ValueError(
            "Nama sheet tidak dikenali. Gunakan template atau workbook asli."
        )
    if pengganti:
        info("Template pengganti dipakai untuk " + ", ".join(sorted(pengganti)))
    return data


def ekspor(tabel, template=False):
    import pandas as pd
    buf = io.BytesIO()
    with pd.ExcelWriter(
        buf,
        engine="xlsxwriter",
        engine_kwargs={
            "options": {"strings_to_formulas": False, "strings_to_urls": False}
        },
    ) as w:
        fmt = w.book.add_format(
            {
                "bold": True,
                "bg_color": "#104D51",
                "font_color": "white",
                "valign": "vcenter",
            }
        )
        for n, d in tabel.items():
            name = ("Input_" if template else "") + n
            d.to_excel(w, sheet_name=name, index=False, header=False, startrow=1)
            ws = w.sheets[name]
            ws.freeze_panes(1, 1)
            ws.set_row(0, 25)
            for j, c in enumerate(d):
                ws.write(0, j, str(c), fmt)
                ws.set_column(
                    j,
                    j,
                    (
                        32
                        if c in ["Site", "Nama", "Catatan", "Gudang"]
                        else max(17, len(str(c)) + 3)
                    ),
                )
            if len(d):
                ws.autofilter(0, 0, len(d), len(d.columns) - 1)
    return buf.getvalue()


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
    import pandas as pd
    x = pd.to_numeric(s, errors="coerce")
    bad = x.isna() & s.notna() & s.ne("")
    if bad.any():
        raise ValueError(f"Kolom {s.name} harus numerik, periksa {s[bad].iloc[0]}")
    return x.fillna(0).astype(float)


def tanggal(s):
    import pandas as pd
    z = s.astype(str).str.strip()
    mask = z.str.fullmatch(r"\d{5}(\.0+)?")
    y = pd.to_datetime(z.mask(mask), format="mixed", dayfirst=False, errors="coerce")
    indo = z.str.fullmatch(r"\d{1,2}[-/]\d{1,2}[-/]\d{4}")
    y.loc[indo] = pd.to_datetime(
        z[indo], dayfirst=True, format="mixed", errors="coerce"
    )
    y.loc[mask] = pd.to_datetime(z[mask].astype(float), unit="D", origin="1899-12-30")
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


def hitung(data, cut):
    import numpy as np
    import pandas as pd
    cut = pd.Timestamp(cut)
    yr, m = cut.year, cut.month
    D = {k: v.copy() for k, v in data.items()}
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
    nama = pd.concat([b[["Plant", "Site"]], pl[["Plant", "Site"]]]).drop_duplicates(
        "Plant"
    )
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


# Antarmuka dan format angka
import base64
from html import escape
BULAN="Januari Februari Maret April Mei Juni Juli Agustus September Oktober November Desember".split()
def angka_id(v,n=2):
    return f"{v:,.{n}f}".translate(str.maketrans(",.",".,"))
def rupiah(v):
    return "Rp"+angka_id(v)
def singkat(v):
    unit,skala=next((u,s) for u,s in [('miliar',1e9),('juta',1e6),('ribu',1e3),('',1)] if abs(v)>=s or s==1)
    return "Rp"+angka_id(v/skala,2 if skala>1 else 0)+" "+unit
def periode(d):
    return f"{d.day} {BULAN[d.month-1]} {d.year}"
def html(x):
    st.markdown(x,unsafe_allow_html=True)
def gaya():
    html("""<style>
    .stApp{background:#f4f7fa;color:#152f46}
    [data-testid=stHeader]{background:#f4f7faf0}
    .stMainBlockContainer{max-width:1320px;padding:3.9rem 3.8vw 4rem}
    .stApp h1,.stApp h2,.stApp h3{color:#112f46;letter-spacing:-.03em}
    .stApp h3{font-size:1.25rem;padding:0 0 .25rem}
    .stApp p,.stApp label{line-height:1.5}
    [data-testid=stCaptionContainer] p{color:#52687b;font-size:.9rem}
    [data-testid=stVerticalBlockBorderWrapper], [data-testid=stExpander] details{background:white;border:1px solid #dce5ed;border-radius:16px}
    [data-testid=stVerticalBlockBorderWrapper]{padding:1.35rem}
    [data-testid=stExpander] summary{padding:.8rem 1rem}
    [data-testid=stFileUploaderDropzone]{border:1.5px dashed #86bcb9;background:#f4fbfa;border-radius:12px;padding:1.25rem}
    .stApp button[kind=primary]{background:#086c66;border-color:#086c66;color:white;min-height:2.9rem}
    .stApp button[kind=primary]:hover{background:#04534e}
    .stApp button[kind=secondary],.stApp button[kind=secondaryFormSubmit]{background:white;color:#143550;border-color:#ccdae3}
    .stApp button{border-radius:9px;font-weight:600}
    .stApp [data-baseweb=select]>div,.stApp [data-baseweb=input]{background:#f4f7fa;border-color:#d8e3ea;color:#152f46}
    .mast{display:flex;align-items:center;gap:12px;margin:0 0 5px;color:#12364d}
    .mast strong{font-size:23px;font-weight:900;letter-spacing:.04em}
    .mast span{font-size:14px;border-left:1px solid #bccbd4;padding-left:14px;color:#52687b}
    .mast small{margin-left:auto;font-weight:650;color:#126861;font-size:13px}
    .hero{display:flex;align-items:center;justify-content:space-between;position:relative;overflow:hidden;background:radial-gradient(ellipse at 96% 65%,#125569,transparent 55%),linear-gradient(115deg,#0d253f,#103950);border-radius:18px;padding:32px 40px;color:white;min-height:180px}
    .hero .eyebrow{color:#79e0c9;letter-spacing:.13em;font-weight:700;font-size:12px}
    .hero .judul{font-size:clamp(27px,3vw,40px);font-weight:730;letter-spacing:-.038em;line-height:1.2;margin:8px 0}
    .hero .teks{color:#d5e6f0;line-height:1.5;font-size:16px;max-width:580px}
    .hero img{width:30%;max-width:305px;height:172px;object-fit:contain;margin:-25px 0}
    .statgrid{display:grid;grid-template-columns:repeat(4,1fr);gap:14px}
    .stat{background:white;border-radius:14px;padding:18px 20px;border:1px solid #dce5ed;min-width:0}
    .stat b{display:block;font-size:clamp(19px,1.85vw,27px);letter-spacing:-.04em;line-height:1.2;margin:10px 0 6px}
    .stat small,.hbar small{font-size:13px;color:#52687b}
    .stat .lab{font-size:14px;font-weight:600;color:#39566a}
    .stat:first-child{background:#113550;color:#fff;border-color:#113550}
    .stat:first-child .lab,.stat:first-child small{color:#c1e7ea}
    .hbar{padding-bottom:17px}.hbar .row{display:flex;align-items:baseline;justify-content:space-between;gap:6px;font-size:14px}
    .hbar .track{margin:6px 0 0;height:8px;border-radius:4px;background:#eaf0f5;overflow:hidden}
    .st-key-nav [role=radiogroup]{display:flex;flex-wrap:wrap;gap:4px;padding:5px;background:#e2ebf1;border-radius:12px}
    .st-key-nav [role=radiogroup] label{margin:0;justify-content:center;padding:7px 11px;border-radius:8px;flex-grow:1}
    .st-key-nav [role=radiogroup] label>div:first-child:not(:has(p)){position:absolute;opacity:0}
    .st-key-nav [role=radiogroup] label p{font-size:14px;font-weight:600;color:#38536a}
    .st-key-nav [role=radiogroup] label:has(input:checked){background:#fff;box-shadow:0 1px 4px #1831481a}
    .st-key-nav [role=radiogroup] label:has(input:checked) p{color:#046a62}
    .st-key-nav [role=radiogroup] label:focus-within{outline:2px solid #188778}
    @media(max-width:930px){.statgrid{grid-template-columns:repeat(2,1fr)}}
    @media(max-width:680px){.hero img,.mast span{display:none}.hero{padding:22px;min-height:0}.hero .teks{font-size:14px}.statgrid{gap:8px}.stat{padding:13px 10px}.stat b{font-size:17px}.stat .lab,.stat small{font-size:12px}.stMainBlockContainer{padding:3.8rem 14px 3rem}.st-key-nav [role=radiogroup] label{padding:6px}.st-key-nav [role=radiogroup] label p{font-size:13px}[data-testid=stVerticalBlockBorderWrapper]{padding:1rem}}
    @media(prefers-color-scheme:dark){.stApp{color-scheme:light}.stApp label p,.stApp [data-testid=stMarkdownContainer]>p,.stApp [data-baseweb] input,.stApp [data-baseweb=select] span{color:#16334a}.stApp button[kind=primary] p{color:white}}
    
    .hero,.statgrid{margin-bottom:18px}
    [class*="st-key-panel_"]{background:#fff!important;border-radius:16px!important;padding:1.3rem!important;border:1px solid #dae5ed!important}
    .st-key-nav [role=radiogroup] label>div:not(:has(p)){display:none!important}
    .st-key-nav [role=radiogroup]{width:100%;margin-bottom:6px}
    .st-key-nav [role=radiogroup] label>div:has(p){margin:0!important;padding:0!important}
    .st-key-nav label[data-baseweb=radio]>div:first-child{width:0!important;height:0!important;overflow:hidden!important;margin:0!important}
    .st-key-nav [role=radiogroup] label:hover{background:#f0f6f9}
    .st-key-panel_demo hr{margin:0.6rem 0}
    [data-testid=stCaptionContainer] p{color:#4f6476!important}
    @media(min-width:950px){.st-key-panel_age,.st-key-panel_trend{min-height:385px}.st-key-panel_demo,.st-key-panel_inputs{min-height:370px}}
    @media(max-width:680px){[class*="st-key-panel_"]{padding:1rem!important}.hero,.statgrid{margin-bottom:12px}}
    </style>""")
def seni():
    # Isometrik rak persediaan
    svg="""<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 320 185">
    <defs><pattern id="grid" width="60" height="30" patternUnits="userSpaceOnUse"><path d="M0 0L60 30M0 30L60 0" stroke="#92e6e1" stroke-opacity=".19" /></pattern></defs>
    <rect width="320" height="185" fill="url(#grid)"/>
    <path d="M48 117l110-54 110 54v8l-110 55-110-55Z" fill="#0b273e" stroke="#7fcfc7"/>
    <path d="M48 117l110-54 110 54-110 55Z" fill="#246579" stroke="#7fcfc7"/>"""
    for x,y,c in [(158,33,0),(109,57,0),(207,57,1),(158,81,0),(158,0,1),(109,24,0)]:
        top,left,right=('#ffd597','#efa450','#c7762e') if c else ('#9cf4df','#46bcb0','#218880')
        svg+=f'<g transform="translate({x},{y+13})"><path fill="{top}" d="M0 0l45 22-45 22-45-22Z"/><path fill="{left}" d="M-45 22L0 44v31l-45-22Z"/><path fill="{right}" d="M45 22L0 44v31l45-22Z"/><path fill="#fff" opacity=".58" d="M-26 13l45 22v10l9-5V30L-17 8Z"/><path stroke="#fff" stroke-width="3" d="M-37 45l14 7"/></g>'
    return base64.b64encode((svg+'</svg>').encode()).decode()
def bar(label,v,p,color):
    html(f'<div class="hbar"><div class="row"><span>{escape(label)}</span><b>{singkat(v)} &nbsp;<small>{angka_id(p*100,1)}%</small></b></div><div class="track"><div style="height:100%;background:{color};width:{max(0,min(p*100,100))}%"></div></div></div>')
def tampil(d):
    import pandas as pd
    v=d.head(1500).copy()
    if set(v.columns)==set(['Awal','Bulan','Masuk','Keluar','Akhir','Perubahan']):
        v=v[['Bulan','Awal','Masuk','Keluar','Akhir','Perubahan']]
    for c in v:
        if c in ('Perubahan','Capaian','Proporsi'):
            v[c]=v[c].map(lambda x:angka_id(x*100,2)+'%' if pd.notna(x) else 'N/A')
        elif c=='Bulan':
            v[c]=v[c].map(lambda x:BULAN[int(x)-1])
        elif c=='Tahun':
            v[c]=v[c].astype('Int64')
        elif pd.api.types.is_float_dtype(v[c]):
            v[c]=v[c].map(lambda x:angka_id(x) if pd.notna(x) else '')
    st.dataframe(v,hide_index=True,width="stretch",height=min(482,38+35*max(len(v),1)))
    if len(d)>1500:st.caption('Pratinjau 1.500 baris. File unduhan mencakup semua hasil filter.')
def main():
    st.set_page_config(page_title="BIMA | Monitoring persediaan",layout="wide")
    gaya()
    ss=st.session_state
    def reset():
        for k in ('hasil','data','unduh','pilihan','nav','cut','sim'):
            ss.pop(k,None)
        ss.versi=ss.get('versi',0)+1
    ready='hasil' in ss
    html('<div class="mast"><strong>BIMA</strong><span>Manajemen persediaan</span><small>'+('Simulasi · ' if ss.get('sim') else '')+(periode(ss.cut) if ready else 'Laporan bulanan')+'</small></div>')
    if not ready:
        html(f'<div class="hero"><div><div class="eyebrow">PERSEDIAAN &nbsp; / &nbsp; PT BIMA</div><div class="judul">Monitoring persediaan</div><div class="teks">Pantau pergerakan stok, umur material, dan capaian penyerapan di setiap area.</div></div><img alt="" src="data:image/svg+xml;base64,{seni()}"></div>')
        a,b=st.columns([1.48,1],gap="medium")
        with a.container(border=True,key="panel_inputs"): 
            st.subheader("Buat laporan")
            cut=st.date_input("Tanggal posisi stok",dt.date(2026,11,30),format="DD/MM/YYYY")
            files=st.file_uploader("File Excel",type=["xlsx"],accept_multiple_files=True)
            st.caption("Gunakan satu file input gabungan atau pilih kelima workbook asli sekaligus.")
            load=st.button("Proses laporan",type="primary",width="stretch",disabled=not files,icon=":material/analytics:")
        with b.container(border=True,key="panel_demo"): 
            st.subheader("Coba dengan data contoh")
            st.write("Lihat dashboard November 2026 dengan data fiktif sebelum mengunggah file perusahaan.")
            demo=st.button("Buka simulasi",icon=":material/play_circle:",width="stretch")
            st.divider()
            st.markdown("**Template dan panduan**")
            if st.checkbox("Siapkan template Excel"):
                @st.cache_data(show_spinner=False)
                def template():
                    return ekspor(kosong(),True),ekspor(contoh(),True)
                t,u=template()
                st.download_button("Template kosong",t,"Template_input.xlsx")
                st.download_button("Contoh pengisian",u,"Simulasi_November.xlsx")
            with st.expander("Lihat sumber dan kolom"):
                for name,(sheet,_,_,cols) in S.items():
                    st.markdown(f"**Input_{name}** · {sheet}")
                    st.caption(cols)
        st.caption("Simpan hasil sebelum menutup halaman. Gunakan server yang disetujui perusahaan untuk data internal.")
        if load or demo:
            try:
                with st.status("Membaca sumber data",expanded=True) as status:
                    cut=dt.date(2026,11,30) if demo else cut
                    data=contoh() if demo else baca(files,st.write)
                    status.update(label="Menghitung saldo dan mencocokkan transaksi")
                    result=hitung(data,cut)
                    ss.update(data=data,hasil=result,cut=cut,sim=demo)
                    status.update(label="Laporan siap",state="complete",expanded=False)
                st.rerun()
            except Exception as e:st.error(f"Periksa periode dan format sumber. {e}")
        return
    r=ss.hasil
    cut=ss.cut
    last=r["Mutasi bulanan"].iloc[-1]
    a,b=st.columns([4,1])
    with a:html('<div style="font-size:clamp(24px,3vw,34px);letter-spacing:-.035em;font-weight:730">Monitoring persediaan</div>')
    with b:
        with st.popover("Ganti data",icon=":material/swap_horiz:",width="stretch"):
            st.write("Unduh hasil yang ingin disimpan. Membuka sesi baru akan menghapus perubahan sesi ini.")
            st.button("Mulai sesi baru",on_click=reset)
    if any(r['Kontrol'].Catatan.str.startswith('Sumber kosong')):st.warning("Sumber belum lengkap. Periksa data yang kosong di menu Pemeriksaan.")
    if abs(last.Akhir-r['Inventory'].Nilai.sum())>1:st.error("Saldo mutasi dan MB5B berbeda. Periksa periode dan saldo awal.")
    if cut.day!=calendar.monthrange(cut.year,cut.month)[1]:st.warning("Posisi stok belum mencapai akhir bulan.")
    lama=r['Umur'].loc[r['Umur'].Umur=='>1 tahun','Jumlah'].sum()
    rasio=lama/r['Umur'].Jumlah.sum() if r['Umur'].Jumlah.sum() else 0
    ra=r['Kinerja area']
    target=ra.Target.sum()
    kartu=[('Saldo akhir',last.Akhir,f"{angka_id(last.Perubahan*100)}% dari awal bulan"),('Stok di atas 1 tahun',lama,f"{angka_id(rasio*100)}% dari nilai stok"),('Penyerapan stok lama',ra.Realisasi.sum(),f"{angka_id(ra.Realisasi.sum()/target*100,1)}% dari target" if target else 'Target belum tersedia'),('Nonpenyelenggara',r['Non area'].Jumlah.sum(),'Saldo akhir periode')]
    html('<div class="statgrid">'+''.join(f'<div title="{rupiah(v)}" class="stat"><div class="lab">{l}</div><b>{singkat(v)}</b><small>{txt}</small></div>' for l,v,txt in kartu)+'</div>')
    ops = {
        "Ringkasan": ["Mutasi bulanan", "Dashboard", "Mingguan sumber", "Minimum"],
        "Stok dan mutasi": [
            "Mutasi site",
            "Mutasi area",
            "Kategori",
            "Stok per lokasi",
            "Inventory",
            "Transaksi",
        ],
        "Umur": ["Umur", "Umur site", "Pengadaan", "Detail umur"],
        "Penyerapan": ["Kinerja area", "Kinerja site", "Serap tahun"],
        "Nonpenyelenggara": ["Non area", "Non site", "Non umur", "Non detail", "Rencana"],
        "Pemeriksaan": ["Kontrol", "Selisih stok", "Kontrol umur", "Sumber"],
        "Edit data": [], "Unduh": [],
    }
    nav=st.radio("Menu laporan",list(ops),horizontal=True,key="nav",label_visibility="collapsed")
    if nav == "Edit data":
        st.subheader("Koreksi data sumber")
        st.caption(
            "Template Input_ yang terisi menggantikan sheet asli untuk sumber yang sama. Unduh perubahan agar bisa dipakai lagi."
        )
        st.caption(
            "Pilih satu sumber, edit baris lalu simpan. Untuk data besar gunakan template. Nomor baris dihitung dari nol."
        )
        key = st.selectbox("Sumber yang akan diedit", list(S))
        df = ss.data[key]
        st.caption(f"{len(df):,} baris")
        page = st.number_input("Halaman", 1, max(1, (len(df) + 499) // 500), 1)
        start = (page - 1) * 500
        with st.form("ubah"):
            changes = st.data_editor(
                df.iloc[start : start + 500].fillna("").astype(str),
                num_rows="dynamic",
                width="stretch",
                key=f'edit_{key}_{page}_{ss.get("versi",0)}',
            )
            if st.form_submit_button("Simpan perubahan dan hitung ulang"):
            

                try:
                    import pandas as pd
                    new = dict(ss.data)
                    new[key] = pd.concat(
                        [df.iloc[:start], changes.fillna(""), df.iloc[start + 500 :]],
                        ignore_index=True,
                    )
                    result = hitung(new, cut)
                    ss.data, ss.hasil = new, result
                    ss.versi = ss.get("versi", 0) + 1
                    ss.pop("unduh", None)
                    st.rerun()
                except Exception as e:
                    st.error(str(e))
        if st.button("Siapkan salinan sumber ini"):
            st.download_button(
                "Unduh input " + key, ekspor({key: df}, True), f"Input_{key}.xlsx"
            )
        return
    if nav=="Ringkasan":
        import altair as alt
        a,b=st.columns([1.35,1],gap="medium")
        with a.container(border=True,key="panel_trend"): 
            st.subheader("Pergerakan saldo")
            mon=r['Mutasi bulanan'].copy()
            skala,unit=(1e9,"miliar") if mon.Akhir.abs().max()>=1e9 else (1e6,"juta")
            st.caption(f"Saldo akhir setiap bulan dalam {unit} rupiah")
            mon['Bulan']=mon.Bulan.map(lambda n:BULAN[int(n)-1][:3])
            mon['Saldo']=mon.Akhir/skala
            mon['Nilai']=mon.Akhir.map(rupiah)
            base=alt.Chart(mon).encode(x=alt.X("Bulan:N",sort=None,title=None,axis=alt.Axis(labelAngle=0,labelOverlap=True)),y=alt.Y("Saldo:Q",title=None,scale=alt.Scale(zero=False)),tooltip=['Bulan','Nilai'])
            g=base.mark_line(strokeWidth=3,color="#087d75",point=alt.OverlayMarkDef(filled=True,size=58,color="#087d75")).properties(height=235).configure_axis(labelColor="#456078",gridColor="#e4edf2",domain=False,ticks=False,labelPadding=8)
            st.altair_chart(g,width="stretch",theme=None)
            st.caption(f"Masuk {singkat(last.Masuk)}   ·   Keluar {singkat(last.Keluar)}")
        with b.container(border=True,key="panel_age"): 
            st.subheader('Umur persediaan')
            st.caption('Proporsi nilai stok per kelompok umur')
            umur=r['Umur'].set_index('Umur')
            labels=UMUR+(['Belum diketahui'] if 'Belum diketahui' in umur.index else [])
            with st.container(gap=None):
                for label,warna in zip(labels,['#147c75','#349997','#518bb7','#657596','#c27731','#a7b0b8']):
                    val=umur.loc[label,'Jumlah'] if label in umur.index else 0
                    bar(label,val,val/umur.Jumlah.sum() if umur.Jumlah.sum() else 0,warna)
        with st.expander('Bandingkan saldo akhir antartahun'):
            z=r['Dashboard'].pivot_table(index='Bulan',columns='Tahun',values='Nilai',aggfunc='sum')
            if not z.empty:
                z.columns=[str(int(c)) for c in z.columns]
                st.line_chart(z)
            else:st.caption('Riwayat belum tersedia.')
    elif nav=='Penyerapan':
        with st.container(border=True):
            st.subheader('Pencapaian target per area')
            for row in ra.itertuples():
                if row.Target>0:bar(str(row.Area),row.Realisasi,row.Capaian,"#097e74" if row.Capaian>=1 else "#bd742b")
                else:st.caption(f"{row.Area} · target belum tersedia")
        st.caption("Realisasi kumulatif positif menunjukkan pengurangan stok lama. Kolom BulanIni mengikuti tanda Excel.")
    elif nav == "Nonpenyelenggara":
        st.download_button(
            "Unduh lembar rencana 30 hari",
            ekspor({"Plan": r["Rencana baru"]}, True),
            "Input_Plan.xlsx",
        )
        st.info(
            "PembelianExcel mengikuti cakupan kolom pembelian laporan asal. Pembelian mencakup seluruh site. Nilai penyerapan negatif menunjukkan pengurangan stok. Edit jadwal melalui sumber Plan."
        )
    elif nav == "Pemeriksaan":
        st.write(
            "Saldo mutasi dikurangi MB5B", rupiah(last.Akhir - r["Inventory"].Nilai.sum())
        )
        st.write(
            "Nilai umur dikurangi MB5B",
            rupiah(r["Umur"].Jumlah.sum() - r["Inventory"].Nilai.sum()),
        )
        st.caption(
            "Kontrol umur membandingkan seluruh lokasi dengan cakupan baris 5–66 pada susunan asli November."
        )
    if nav != "Unduh":
        st.subheader("Rincian laporan")
        f1,f2=st.columns([1,2])
        n=f1.selectbox("Tabel",[k for k in ops[nav] if k in r])
        search=f2.text_input("Cari dalam tabel",placeholder="Kode material, site, PO, atau nama",key="cari_"+n)
        v = r[n]
        if "Area" in v:
            area = st.multiselect("Area", sorted(v.Area.dropna().unique()))
            if area:
                v = v[v.Area.isin(area)]

        if search:
            mask = None
            for c in v.select_dtypes(include=["object", "string"]):
                cond = (
                    v[c].astype(str).str.contains(search, case=False, regex=False, na=False)
                )
                mask = cond if mask is None else mask | cond
            if mask is not None:
                v = v[mask]
        st.caption(f"{angka_id(len(v),0)} baris  ·  Nilai dalam rupiah. Filter hanya berlaku pada tabel ini.")
        tampil(v)
        if len(v) and st.button("Siapkan CSV tabel terfilter"):
            csv = v.copy()
            for c in csv.select_dtypes(include=["object", "string"]):
                csv[c] = csv[c].astype(str).str.replace(r"^([=+@-])", r"'\1", regex=True)
            st.download_button(
                "Unduh CSV", csv.to_csv(index=False).encode("utf-8-sig"), n + ".csv"
            )
    else:
        st.subheader("Unduh laporan Excel")
        pilihan = st.multiselect(
            "Isi laporan Excel",
            list(r),
            default=[k for k in r if k not in ["Detail umur", "Transaksi", "Inventory"]],
            key="pilihan",
        )
        st.caption(
            "Detail transaksi dan umur berukuran besar. Gunakan CSV pada halaman tabel agar lebih hemat memori."
        )
        if st.button("Siapkan laporan", disabled=not pilihan):
            with st.spinner("Menyusun workbook"):
                ss.unduh = (pilihan, ekspor({k: r[k] for k in pilihan}))
        if "unduh" in ss and pilihan == ss.unduh[0]:
            st.download_button(
                "Unduh laporan Excel", ss.unduh[1], f"Persediaan_{cut}.xlsx", type="primary"
            )


if __name__ == "__main__":
    main()
