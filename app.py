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


S.update({
    "GI": ("RAW_GI", 4, list(range(9)), "Material Nama Plant Site Gerak Reservasi Posting Qty Nilai"),
    "MP": ("Kombinasi_MP", 4, list(range(4)), "Material Plant Site Nama"),
    "ParamGI": ("Parameter GI", 1, list(range(7)), "Awal Akhir Bulan HariPerBulan DasarInterval BatasFast BatasMedium"),
})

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


def normal(teks):
    import unicodedata
    return "".join(c for c in unicodedata.normalize("NFKC",str(teks)).casefold() if c.isalnum())


def sumber(nama):
    token=normal(nama)
    for k,(asli,_,_,_) in S.items():
        if k in ("GI", "MP", "ParamGI") and token != normal("Input_"+k):
            continue
        if token==normal("Input_"+k):
            yield k,True
        elif token==normal(asli):
            yield k,False
        elif k in ("MB5B","MB51") and token==normal(k):
            yield k,True


def tabel_input(rows, k, nama):
    import pandas as pd
    from itertools import islice
    cols=S[k][3].split()
    keys=[normal(c) for c in cols]
    count=0
    for row in islice(rows,12):
        labels=[normal(c) if c is not None else "" for c in row]
        if all(x in labels for x in keys):
            if any(labels.count(x)>1 for x in keys):
                raise ValueError(f"{nama} memiliki nama kolom ganda. Gunakan header template.")
            idx=[labels.index(x) for x in keys]
            break
        count+=sum(bool(v) for v in labels)
    else:
        if not count:
            return pd.DataFrame(columns=cols)
        raise ValueError(f"Header {nama} belum sesuai. Kolom yang diperlukan adalah {', '.join(cols)}.")
    def ambil_baris():
        for r in rows:
            if k in ("GI", "MP", "ParamGI") and (idx[0]>=len(r) or r[idx[0]] in ("",None)) and any(v not in ("",None) for v in r):
                raise ValueError(f"Kolom pertama {nama} kosong pada baris yang berisi data.")
            if idx[0]<len(r) and r[idx[0]] not in ("",None):
                yield [r[i] if i<len(r) and r[i] is not None else "" for i in idx]
    it=ambil_baris()
    parts=[]
    while batch:=list(islice(it,8000)):
        parts.append(pd.DataFrame(batch,columns=cols))
    return pd.concat(parts,ignore_index=True) if parts else pd.DataFrame(columns=cols)


def baca_workbook(file,info,cadangan=False):
    import pandas as pd
    file.seek(0)
    if cadangan:
        from openpyxl import load_workbook
        book=load_workbook(file,read_only=True,data_only=True,keep_links=False)
    else:
        from python_calamine import CalamineWorkbook
        book=CalamineWorkbook.from_filelike(file)
    try:
        names=book.sheetnames if cadangan else book.sheet_names
        found=[]
        for name in names:
            for k,template in sumber(name):
                info("Membaca "+name)
                if cadangan:
                    sh=book[name]
                    if (sh.max_row or 0)*(sh.max_column or 0)>45000000:
                        raise ValueError("Rentang terlalu besar di "+name)
                    sh.reset_dimensions()
                    rows=iter(sh.values)
                else:
                    sh=book.get_sheet_by_name(name)
                    if sh.height*sh.width>45000000:
                        raise ValueError("Rentang terlalu besar di "+name)
                    rows=iter(sh.iter_rows()) if template else None
                if template:
                    x=tabel_input(rows,k,name)
                elif cadangan:
                    raw=pd.DataFrame(rows).fillna("")
                    x=pilih(k,raw)
                    del raw
                else:
                    x=pilih(k,pd.DataFrame(sh.to_python(skip_empty_area=False)))
                if not x.empty:
                    found.append((k,template,x))
                del sh,rows
        return names,found
    finally:
        book.close()


def baca(files, info=lambda x: None, kompatibel=False):
    data=kosong()
    asal={}
    pengganti=set()
    for file in files:
        title=getattr(file,"name","Workbook")
        names,found=[],[]
        if not kompatibel:
            try:
                names,found=baca_workbook(file,info)
            except Exception:
                # Pembaca kedua memeriksa kembali berkas dari awal.
                pass
        if not found:
            info("Membaca struktur Excel dalam mode kompatibilitas")
            try:
                names,found=baca_workbook(file,info,True)
            except ValueError:
                raise
            except Exception as e:
                raise ValueError(f"{title} gagal dibuka. Simpan ulang sebagai Excel Workbook (.xlsx) tanpa kata sandi.") from e
        if not found:
            daftar=", ".join(names[:20]) or "tidak ada"
            if any(list(sumber(n)) for n in names):
                raise ValueError(f"{title} berisi sheet yang dikenali tetapi tidak ada baris data. Periksa isi di bawah header.")
            raise ValueError(f"{title} tidak memuat sheet input yang sesuai. Sheet terbaca: {daftar}. Gunakan Input_MB5B dan Input_MB51 atau workbook sumber.")
        for k,template,x in found:
            if k in asal:
                if asal[k]==template:
                    raise ValueError("Sumber ganda untuk "+k+". Pilih satu versi.")
                pengganti.add(k)
                if not template:
                    continue
            data[k]=x.reset_index(drop=True)
            asal[k]=template
    if pengganti:
        info("Template pengganti dipakai untuk "+", ".join(sorted(pengganti)))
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
            if " × " in name and len(d):
                money = w.book.add_format({"num_format": "#,##0.00"})
                bold = w.book.add_format(
                    {"bold": True, "bg_color": "#D8F2EF", "num_format": "#,##0.00"}
                )
                ws.set_column(0, 0, 34)
                ws.set_column(1, len(d.columns) - 1, 24, money)
                ws.set_row(len(d), 23, bold)
                ws.autofilter(0, 0, len(d) - 1, len(d.columns) - 1)
            elif len(d):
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



POLA = ["F (Fast Moving)", "M (Medium Moving)", "S (Slow Moving)", "N (Non Moving)"]


def hitung_pola(data, out, cat):
    """Hitung dari input mentah sesuai RAW_GI K, GI_Aggregat C:I dan FSN D:H."""
    import pandas as pd
    import numpy as np

    if all(data[k].empty for k in ("GI", "MP", "ParamGI")):
        return
    if any(data[k].empty for k in ("GI", "MP")) or len(data["ParamGI"]) != 1:
        raise ValueError("Lengkapi Input_GI, Input_MP dan satu baris Input_ParamGI.")
    p = data["ParamGI"]
    awal, akhir = [tanggal(p[c]).iloc[0] for c in ("Awal", "Akhir")]
    m, hari, dasar, fast, medium = pd.to_numeric(p.iloc[0, 2:], errors="coerce").astype(float)
    if not np.isfinite([m, hari, dasar, fast, medium]).all() or min(m, hari, dasar, medium) <= 0 or fast <= medium:
        raise ValueError("Periksa Input_ParamGI. Nilai harus positif dan BatasFast harus melebihi BatasMedium.")
    if (pd.isna(awal) or pd.isna(akhir) or awal.day != 1 or not akhir.is_month_end
            or (akhir.year - awal.year)*12 + akhir.month - awal.month + 1 != m):
        raise ValueError("Sesuaikan tanggal awal bulan, akhir bulan dan jumlah bulan di Input_ParamGI.")
    m = int(m)
    key = ["Material", "Plant"]
    g, mp = data["GI"].copy(), data["MP"].copy()
    for d in (g, mp):
        for c in key + (["Gerak", "Reservasi"] if d is g else []):
            d[c] = d[c].fillna("").astype(str).str.strip().str.upper().str.replace(r"^(\d+)\.0+$", r"\1", regex=True)
            if d[c].eq("").any():
                raise ValueError(f"Kolom {c} kosong di data GI atau MP. Periksa sumber.")
    if mp.duplicated(key).any():
        raise ValueError("Input_MP memiliki pasangan material dan plant ganda.")
    if not g.Gerak.isin(["201", "202"]).all():
        raise ValueError("Input_GI hanya menerima kode gerak 201 dan 202.")
    g["Posting"] = tanggal(g.Posting)
    if g.Posting.isna().any():
        raise ValueError("Periksa tanggal Posting pada Input_GI.")
    valid = g.Posting.between(awal, akhir)
    cat("GI di luar periode yang dikeluarkan", (~valid).sum())
    g = g.loc[valid].copy()
    if g.empty:
        raise ValueError("Tidak ada GI dalam periode Input_ParamGI.")
    cat("Bulan observasi tanpa baris GI", m - g.Posting.dt.to_period("M").nunique())
    for c in ["Qty", "Nilai"]:
        g[c] = pd.to_numeric(g[c], errors="coerce")
        if not np.isfinite(g[c]).all():
            raise ValueError(f"Input_GI memuat {c} kosong atau tidak valid.")
    # Kunci aktual Excel adalah material, plant dan reservasi, tanpa kuantitas.
    saldo = g.groupby(key + ["Reservasi"], sort=False).Nilai.transform("sum")
    g["Aktual"] = saldo.ne(0) & g.Gerak.eq("201")
    g["Balik"] = g.Gerak.eq("202")
    a = g.groupby(key, sort=False).agg(
        Transaksi=("Gerak", "size"), Reversal202=("Balik", "sum"),
        QtyNet=("Qty", "sum"), NilaiNet=("Nilai", "sum"), GIAktual=("Aktual", "sum")
    ).reset_index()
    a["QtyNet"] *= -1
    a["NilaiNet"] *= -1
    x = mp.merge(a, how="outer", on=key, validate="1:1", indicator=True)
    if (x._merge == "right_only").any():
        contoh_mp = x.loc[x._merge == "right_only", key].iloc[0]
        raise ValueError(f"Tambahkan pasangan GI ke Input_MP, termasuk {contoh_mp.Material} / {contoh_mp.Plant}.")
    x = x.drop(columns="_merge")
    x[a.columns[2:]] = x[a.columns[2:]].fillna(0)
    for c in ["Transaksi", "Reversal202", "GIAktual"]:
        x[c] = x[c].astype(int)
    x["IntervalHari"] = m * 30 / x.GIAktual.clip(lower=1)
    x["IntervalBulan"] = x.IntervalHari / hari
    x["FrekuensiTahunan"] = x.GIAktual * (12 / m)
    f, t = x.FrekuensiTahunan, x.IntervalBulan
    x["Pola"] = np.select([f.eq(0), (f > fast) & (t < 3*dasar),
                           (f >= medium) & (t <= 6*dasar)], [POLA[3], POLA[0], POLA[1]], default=POLA[2])
    out["Parameter GI"] = pd.DataFrame([[awal, akhir, m, hari, dasar, fast, medium]], columns=p.columns)
    out["GI_Aggregat"] = x[key + ["Transaksi", "Reversal202", "QtyNet", "NilaiNet", "GIAktual", "IntervalHari", "FrekuensiTahunan"]]
    out["FSN"] = x[["Material", "Plant", "Nama", "GIAktual", "FrekuensiTahunan", "IntervalHari", "IntervalBulan", "Pola", "Site", "Transaksi", "Reversal202", "QtyNet", "NilaiNet"]]
    out["Rekap FSMN"] = x.groupby("Pola").agg(Pasangan=("Plant","size"), GIAktual=("GIAktual","sum"),
                                              NilaiNet=("NilaiNet","sum")).reindex(POLA, fill_value=0).reset_index()


def hitung(data, cut):
    import numpy as np
    import pandas as pd

    cut = pd.Timestamp(cut)
    yr, m = cut.year, cut.month
    D = {k: v.copy() for k, v in data.items() if k not in ("GI", "MP", "ParamGI")}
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
    hitung_pola(data, out, cat)
    evaluasi_stok(out, cut)
    out["Sumber"] = pd.DataFrame(
        [[k, len(v), str(out["Parameter GI"].Akhir.iloc[0].date())
          if k in ("GI", "MP", "ParamGI") and "Parameter GI" in out else str(cut.date())]
         for k, v in data.items()],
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
    add("MP", "A01", "P01", "Site Contoh", "Filter")
    add("ParamGI", dt.date(2025,1,1), dt.date(2026,8,31), 20, 30, 1, 4, 2)
    for i in range(1, 9):
        add("GI", "A01", "Filter", "P01", "Site Contoh", "201", str(i), dt.date(2026,i,1), -1, -50000)
    return d


# Antarmuka dan format angka
import base64
from html import escape

BULAN = "Januari Februari Maret April Mei Juni Juli Agustus September Oktober November Desember".split()


def angka_id(v, n=2):
    return f"{v:,.{n}f}".translate(str.maketrans(",.", ".,"))


def rupiah(v):
    return "Rp" + angka_id(v)


def singkat(v):
    unit, skala = next(
        (u, s)
        for u, s in [("miliar", 1e9), ("juta", 1e6), ("ribu", 1e3), ("", 1)]
        if abs(v) >= s or s == 1
    )
    return "Rp" + angka_id(v / skala, 2 if skala > 1 else 0) + " " + unit


def periode(d):
    return f"{d.day} {BULAN[d.month - 1]} {d.year}"


def html(x):
    st.markdown(x, unsafe_allow_html=True)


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
    svg = """<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 320 185">
    <defs><pattern id="grid" width="60" height="30" patternUnits="userSpaceOnUse"><path d="M0 0L60 30M0 30L60 0" stroke="#92e6e1" stroke-opacity=".19" /></pattern></defs>
    <rect width="320" height="185" fill="url(#grid)"/>
    <path d="M48 117l110-54 110 54v8l-110 55-110-55Z" fill="#0b273e" stroke="#7fcfc7"/>
    <path d="M48 117l110-54 110 54-110 55Z" fill="#246579" stroke="#7fcfc7"/>"""
    for x, y, c in [
        (158, 33, 0),
        (109, 57, 0),
        (207, 57, 1),
        (158, 81, 0),
        (158, 0, 1),
        (109, 24, 0),
    ]:
        top, left, right = (
            ("#ffd597", "#efa450", "#c7762e")
            if c
            else ("#9cf4df", "#46bcb0", "#218880")
        )
        svg += f'<g transform="translate({x},{y + 13})"><path fill="{top}" d="M0 0l45 22-45 22-45-22Z"/><path fill="{left}" d="M-45 22L0 44v31l-45-22Z"/><path fill="{right}" d="M45 22L0 44v31l45-22Z"/><path fill="#fff" opacity=".58" d="M-26 13l45 22v10l9-5V30L-17 8Z"/><path stroke="#fff" stroke-width="3" d="M-37 45l14 7"/></g>'
    return base64.b64encode((svg + "</svg>").encode()).decode()


def bar(label, v, p, color):
    html(
        f'<div class="hbar"><div class="row"><span>{escape(label)}</span><b>{singkat(v)} &nbsp;<small>{angka_id(p * 100, 1)}%</small></b></div><div class="track"><div style="height:100%;background:{color};width:{max(0, min(p * 100, 100))}%"></div></div></div>'
    )


def vis_style():
    html("""<style>
    .bwrap{overflow:auto;border:1px solid #d4e1e9;border-radius:13px;background:white;max-height:525px}
    .bwrap table.bima{border-collapse:separate!important;border-spacing:0;width:100%;margin:0;font-size:14px;line-height:1.45;color:#193951;font-variant-numeric:tabular-nums}
    .bwrap table.bima :is(td,th){padding:12px 15px;white-space:nowrap;border:0;border-bottom:1px solid #e5edf2;text-align:left;vertical-align:middle}
    .bwrap table.bima th{background:#16384f;color:white;font-size:13px;font-weight:600;position:sticky;top:0;z-index:3}
    .bwrap table.bima td{background:white}
    .bwrap table.bima tr:nth-child(even) td{background:#f5f9fb}
    .bwrap table.bima tr:hover td{background:#e5f5f3}
    .bwrap table.bima .num{text-align:right}
    .bwrap table.bima td:first-child{position:sticky;left:0;z-index:1;font-weight:600;box-shadow:1px 0 #e4ebef;max-width:230px;white-space:normal;overflow-wrap:anywhere;min-width:92px}
    .bwrap table.bima th:first-child{left:0;z-index:4}
    .bwrap table.bima td.mainval{font-weight:680;color:#095d61}
    .bwrap table.bima .txt{white-space:normal;min-width:180px;max-width:340px;overflow-wrap:anywhere}
    .tagx{display:inline-block;border-radius:7px;padding:3px 8px;background:#e0f5ee;color:#075949;font-weight:650;font-size:13px;white-space:nowrap}
    .tagx.warn{background:#ffecd7;color:#924307}.tagx.neutral{background:#e4edf7;color:#234f80}
    .bline{height:4px;background:#dce7eb;border-radius:4px;overflow:hidden;margin-top:4px;min-width:78px}
    .bline i{height:100%;display:block;background:#15968c;border-radius:4px}
    .ins{border-left:4px solid #138578;background:#e1f3f0;color:#104e4e;padding:13px 17px;border-radius:0 10px 10px 0;font-size:15px;line-height:1.55;margin-bottom:6px}
    .ins.warn{border-color:#c67a2e;background:#fff1e1;color:#7f4311}
    .rank{display:flex;align-items:center;gap:12px;font-size:14px;line-height:1.35;color:#16384f;margin:0 0 14px}
    .rank .rankno{font-size:12px;color:#4f6982;letter-spacing:.04em;font-weight:600}
    .rank .name{flex:1;min-width:0;overflow-wrap:anywhere}
    .rank strong{font-size:14px;white-space:nowrap;text-align:right}
    .rank .bline{height:7px;margin-top:7px}
    .rank small{display:block;color:#587184;font-size:12px;font-weight:500}
    .st-key-nav [role=radiogroup] label{padding:6px 10px}
    .bwrap table.bima tbody tr:last-child td{border-bottom:none}
    .keyrow{display:flex;gap:14px;flex-wrap:wrap;margin:0 0 9px;font-size:13px;color:#36556a}
    .keyrow b{display:inline-block;height:10px;width:10px;border-radius:3px;margin-right:6px}
    .cellscale{display:flex;gap:5px;margin-top:6px}
    .cellscale span{flex:1;border-radius:5px;padding:10px 2px;text-align:center;min-width:55px}
    @media(max-width:650px){.bwrap table.bima :is(td,th){padding:9px 10px;font-size:13px}.bwrap table.bima td:first-child{max-width:125px}.rank strong,.rank{font-size:13px}.bwrap table.bima td.txt:first-child{min-width:100px}}
    </style>""")


def insight(x, warn=False):
    html('<div class="ins ' + ("warn" if warn else "") + '">' + escape(x) + "</div>")


def badge(x, cls=""):
    return f'<span class="tagx {cls}">{escape(str(x))}</span>'


def rule(v, col):
    return f'<div class="bline"><i style="width:{min(100, max(0, float(v))):.2f}%;background:{col}"></i></div>'


def head(c):
    return {
        "BulanIni": "Mutasi bulan ini",
        "Sebelumnya": "Mutasi sebelumnya",
        "Saldo": "Saldo awal",
        "Jumlah": "Jumlah",
        "MB5B": "Stok MB5B",
        "Awal": "Saldo awal",
        "Akhir": "Saldo akhir",
        "PembelianExcel": "Pembelian Excel",
        "PenyerapanExcel": "Penyerapan Excel",
        "BedaRp": "Selisih Rp",
        "BedaQty": "Selisih volume",
        "SetelahPlan": "Sisa setelah rencana",
        "Qty": "Kuantitas",
        "Harga": "Harga satuan",
        "Nilai": "Nilai",
        "Beli": "Tanggal beli",
        "Hari": "Umur (hari)",
        "TotalKeluar": "Total keluar",
        "ITO": "Perputaran stok",
        "QtyJual": "Volume keluar",
        "QtyBeli": "Volume masuk",
        "HargaJual": "Harga jual",
        "HargaBeli": "Harga beli",
    }.get(c, c)


def tampil(d, n, scale=1):
    import pandas as pd

    if d.empty:
        st.info(
            "Tidak ada baris yang sesuai."
            if n != "Selisih stok"
            else "Tidak ada selisih stok untuk pilihan ini."
        )
        return
    if n == "Inventory":
        top = ["Material", "Nama", "Gudang", "Area", "Nilai", "Qty", "Unit", "Harga"]
        d = d[top + [c for c in d if c not in top]]
    if n == "Mutasi bulanan":
        d = d[["Bulan", "Awal", "Masuk", "Keluar", "Akhir", "Perubahan"]]
    if n.startswith("Kinerja"):
        d = d.copy()
        d["Status"] = [
            "Tanpa target" if t <= 0 else "Tercapai" if a >= t else "Di bawah target"
            for a, t in zip(d.Realisasi, d.Target)
        ]
        d = d[
            ["Area"]
            + (["Site"] if "Site" in d else [])
            + [
                "Target",
                "Realisasi",
                "Capaian",
                "Status",
                "Skor",
                "Saldo",
                "Jumlah",
                "BulanIni",
            ]
        ]
    if n in (
        "Umur",
        "Non umur",
        "Umur site",
        "Non detail",
        "Non site",
        "Non area",
        "Serap tahun",
        "Kinerja site",
        "Kinerja area",
    ):
        d = d.rename(columns={"Jumlah": "Nilai stok"})
    cols = list(d)
    numeric = {c for c in cols if pd.api.types.is_numeric_dtype(d[c]) and c != "Bulan"}
    sortopts = ["Urutan sumber"] + cols
    key = "grid_" + n
    matrix = " × " in n
    with st.popover("Atur kolom dan urutan", icon=":material/tune:"):
        order = st.selectbox(
            "Urutkan menurut", sortopts, key=key + "col", format_func=head
        )
        desc = st.selectbox(
            "Urutan",
            ["Menurun", "Menaik"],
            disabled=order == sortopts[0],
            key=key + "desc",
        )
        size = st.selectbox(
            "Baris per halaman",
            [15, 30, 50, 100],
            index=3 if matrix else 1,
            key=key + "sz",
        )
        hidden = st.multiselect("Sembunyikan kolom", cols[1:], key=key + "hide")
        cols = [c for c in cols if c not in hidden]
    if order != sortopts[0]:
        d = d.sort_values(
            order, ascending=desc == "Menaik", kind="stable", na_position="last"
        )
    pages = (len(d) + size - 1) // size
    if pages > 1:
        p, caption = st.columns([1, 3])
        page = p.number_input("Halaman", 1, pages, 1, key=key + str(pages) + "page")
        caption.caption(
            f"Halaman {page} dari {angka_id(pages, 0)}. Geser tabel ke kanan untuk melihat kolom berikutnya."
        )
    else:
        page = 1
    first = (page - 1) * size
    v = d.iloc[first : first + size]
    emphasis = next(
        (
            z
            for z in [
                "Grand Total",
                "Akhir",
                "Realisasi",
                "Nilai stok",
                "Nilai",
                "Jumlah",
                "Sisa",
            ]
            if z in numeric and z in cols
        ),
        None,
    )
    peak = d[emphasis].abs().max() if emphasis else 0
    arr = ['<div class="bwrap" tabindex="0"><table class="bima"><thead><tr>']
    for col in cols:
        cls = "num" if col in numeric else ""
        arr.append(f'<th class="{cls}">{escape(head(col))}</th>')
    arr.append("</tr></thead><tbody>")
    for row in v[cols].itertuples(index=False, name=None):
        arr.append("<tr>")
        for col, val in zip(cols, row):
            css = "num" if col in numeric else ""
            if pd.isna(val) or val == "":
                s = "–"
            elif matrix and col in numeric:
                disp = angka_id(
                    val / scale, 0 if scale == 1 and float(val).is_integer() else 2
                )
                if val and abs(val / scale) < 0.005:
                    disp = "&lt;0,005" if val > 0 else "&gt;−0,005"
                s = f'<span title="{rupiah(val)}">{disp}</span>'
                if col == emphasis and peak > 0:
                    css += " mainval"
                    s += rule(abs(val) * 100 / peak, "#12877d")
            elif col == "Bulan":
                s = BULAN[int(val) - 1]
            elif col == "Status":
                s = badge(
                    val,
                    (
                        "warn"
                        if val == "Di bawah target"
                        else "neutral"
                        if val == "Tanpa target"
                        else ""
                    ),
                )
            elif col == "Umur":
                s = badge(val, "warn" if val == ">1 tahun" else "neutral")
            elif col in ("Proporsi", "Capaian", "Perubahan"):
                s = angka_id(val * 100) + "%"
                if col == "Perubahan":
                    s = badge(
                        ("↑ " if val > 0 else "↓ " if val < 0 else "")
                        + angka_id(abs(val) * 100)
                        + "%",
                        "neutral" if val >= 0 else "warn",
                    )
                elif col == "Capaian":
                    s = badge(s, "warn" if val < 1 else "")
                else:
                    s += rule(100 * val, "#168e84")
            elif col in numeric:
                s = (
                    str(int(val))
                    if col == "Tahun"
                    else angka_id(
                        val,
                        (
                            0
                            if col in ("Skor", "Hari", "Baris")
                            or (n == "Kontrol" and col == "Jumlah")
                            else 2
                        ),
                    )
                )
                if col == emphasis and peak > 0:
                    css += " mainval"
                    s += rule(
                        100 * abs(val) / peak, "#188e85" if val >= 0 else "#c97828"
                    )
                elif (
                    col in ("Selisih", "BedaRp", "BedaQty", "Terlewat")
                    and abs(val) > 0.01
                ):
                    s = badge(s, "warn")
            elif isinstance(val, dt.date):
                s = val.strftime("%d/%m/%Y")
            else:
                s = escape(str(val))
                if len(s) > 24:
                    css += " txt"
            arr.append(f'<td class="{css}">{s}</td>')
        arr.append("</tr>")
    arr.append("</tbody>")
    sums = set()
    if matrix:
        sums = numeric
    elif n in ("Inventory", "Stok per lokasi", "Kategori", "Transaksi"):
        sums = {"Nilai"}
    elif n in ("Mutasi area", "Mutasi site"):
        sums = {"Saldo", "Masuk", "Keluar", "Akhir", "MB5B"}
    elif n == "Mutasi bulanan":
        sums = {"Masuk", "Keluar"}
    elif n.startswith("Kinerja"):
        sums = {"Target", "Realisasi", "Nilai stok"}
    elif n in (
        "Umur",
        "Umur site",
        "Non area",
        "Non site",
        "Non detail",
        "Non umur",
        "Pengadaan",
    ):
        sums = {"Nilai stok", "Jumlah"}
    if sums.intersection(cols[1:]):
        arr.append("<tfoot><tr><td>Total</td>")
        for c in cols[1:]:
            cell = ""
            if c in sums and c in numeric:
                value = d[c].sum(min_count=1)
                if pd.notna(value):
                    disp = angka_id(
                        value / scale,
                        0 if scale == 1 and float(value).is_integer() else 2,
                    )
                    cell = f'<span title="{rupiah(value)}">{disp}</span>'
            arr.append(f'<td class="num">{cell}</td>')
        arr.append("</tr></tfoot>")
    arr.append("</table></div>")
    html("".join(arr))
    st.caption(
        f"Baris {angka_id(first + 1, 0)}–{angka_id(first + len(v), 0)} dari {angka_id(len(d), 0)}"
        + (
            f"  ·  Batang membandingkan {head(emphasis).lower()} dengan nilai absolut tertinggi."
            if emphasis and peak > 0
            else ""
        )
    )


def ranking(group, limit=5, color="#147f79"):
    s = group.sort_values(ascending=False)
    if s.empty or s.abs().max() == 0:
        st.caption("Belum ada nilai untuk ditampilkan.")
        return
    rows = []
    for i, (name, v) in enumerate(s.iloc[:limit].items(), 1):
        title = escape(str(name).removeprefix("BIMA Site ") or "Belum dipetakan")
        pct = angka_id(100 * v / s.sum(), 1) + "%" if s.sum() > 0 else ""
        rows.append(
            f'<div class="rank"><span class="rankno">{i:02d}</span><div class="name">{title}{rule(abs(v) * 100 / s.abs().max(), color)}</div><strong title="{rupiah(v)}">{singkat(v)}<small>{pct}</small></strong></div>'
        )
    html("".join(rows))


def legend(colors):
    html(
        '<div class="keyrow">'
        + "".join(
            f'<span><b style="background:{c}"></b>{escape(k)}</span>'
            for k, c in colors.items()
        )
        + "</div>"
    )


def plot(chart, h=225):
    st.altair_chart(
        chart.properties(height=h)
        .configure_axis(
            labelColor="#456078",
            gridColor="#e4edf2",
            domain=False,
            ticks=False,
            labelPadding=8,
            labelFontSize=12,
        )
        .configure_view(stroke=None),
        width="stretch",
        theme=None,
    )


def grouped(df, key, colors):
    import altair as alt

    data = df[[key] + list(colors)].melt(key, var_name="Jenis", value_name="Nominal")
    if data.empty:
        return
    base = 1e9 if data.Nominal.abs().max() >= 1e9 else 1e6
    data["Nilai"] = data.Nominal.map(rupiah)
    data["Skala"] = data.Nominal / base
    legend(colors)
    g = (
        alt.Chart(data)
        .mark_bar(cornerRadiusTopLeft=4, cornerRadiusTopRight=4)
        .encode(
            x=alt.X(
                key + ":N",
                title=None,
                sort=None,
                axis=alt.Axis(labelAngle=0, labelOverlap=True),
            ),
            xOffset=alt.XOffset("Jenis:N", sort=list(colors)),
            y=alt.Y("Skala:Q", title="Rp miliar" if base == 1e9 else "Rp juta"),
            color=alt.Color(
                "Jenis:N",
                scale=alt.Scale(domain=list(colors), range=list(colors.values())),
                legend=None,
            ),
            tooltip=[key + ":N", "Jenis:N", "Nilai:N"],
        )
    )
    plot(g)


def dua():
    a, b = st.columns([1.15, 1], gap="medium")
    return a.container(border=True, key="panel_kiri"), b.container(
        border=True, key="panel_kanan"
    )


def desain():
    html("""<style>
    [data-testid=stSidebar] [data-testid=stSidebarUserContent]{padding-inline:12px!important}
    .st-key-nav [data-testid=stRadioOption]>div>div:first-child:not([data-testid]){display:none!important}
    .st-key-nav [role=radiogroup] label p span[role=img]{font-size:19px!important}
    .st-key-nav [role=radiogroup] label p{line-height:1.55!important}
    .stApp [data-testid=stCaptionContainer]{opacity:1!important;color:#405a71!important}
    .st-key-nav label input[type=radio]{position:absolute!important;opacity:0!important;width:1px!important;height:1px!important}
    .st-key-nav [role=radiogroup] label p{font-size:14px!important;gap:7px!important}
    [data-testid=stSidebar] [data-testid=stIconMaterial]{color:#e2eef9}
    .stApp [data-testid=stCaptionContainer] p{color:#425d73!important;opacity:1!important}
    [data-testid=stSidebar] [data-testid=stSidebarCollapseButton] button{color:#fff}
    .bwrap{max-height:465px}
    .stMainBlockContainer{max-width:1510px;padding:3.8rem 3vw 4rem}
    .stApp{background:#f3f6fa}
    [data-testid=stSidebar]{background:#102a43;min-width:245px!important;max-width:265px!important}
    [data-testid=stSidebar] [data-testid=stSidebarUserContent]{padding:0 17px}
    [data-testid=stSidebar] button svg{color:#fff}
    .brand{display:flex;align-items:center;gap:12px;margin:4px 8px 32px;color:white;letter-spacing:.05em;font-size:23px;font-weight:800}
    .brand small{display:block;font-size:12px;color:#c5d9ec;font-weight:500;letter-spacing:0}
    .brand svg{width:40px}
    .st-key-nav [role=radiogroup]{display:flex;flex-direction:column;align-items:stretch;padding:0;gap:5px;background:none}
    .st-key-nav [role=radiogroup] label{padding:12px 10px;justify-content:flex-start}
    .st-key-nav [role=radiogroup] label p{color:#d7e4ef!important;font-size:15px;font-weight:500;display:flex;gap:10px;align-items:center}
    .st-key-nav [role=radiogroup] label:hover{background:#203e59}
    .st-key-nav [role=radiogroup] label:has(input:checked){background:#125b61;box-shadow:inset 3px 0 #62dec7}
    .st-key-nav [role=radiogroup] label:has(input:checked) p{color:white!important;font-weight:700}
    .st-key-nav [role=radiogroup] label:nth-last-child(2){margin-top:14px}
    .kicker{font-size:12px;letter-spacing:.12em;color:#08766d;font-weight:750}
    .title3{font-size:clamp(26px,2.4vw,36px);font-weight:760;letter-spacing:-.04em;line-height:1.35;margin:3px 0 6px}
    .statgrid{margin:0 0 16px;gap:12px}
    .stat{position:relative;padding:16px;box-shadow:0 3px 6px #20335304}
    .stat:first-child{background:linear-gradient(120deg,#123959,#11595f)}
    .stat b{font-size:clamp(19px,1.7vw,29px);font-variant-numeric:tabular-nums}
    .stat .lab:before,.dot3{content:"";display:inline-block;width:9px;height:9px;background:var(--clr,#55dec8);border-radius:3px;margin-right:8px}
    .stat:nth-child(2){--clr:#dd8c36}.stat:nth-child(3){--clr:#18897d}.stat:nth-child(4){--clr:#6573c8}
    .bwrap table.bima tbody td{font-size:14px;padding:11px 12px}
    .bwrap table.bima th{padding:13px 12px;background:#193c56;font-size:14px}
    .bwrap table.bima tfoot td{position:sticky;bottom:0;background:#d8f2ef!important;color:#064f50;font-weight:750;z-index:2;border-top:2px solid #84c4bb;padding:14px 12px}
    .bwrap table.bima tfoot td:first-child{z-index:4}
    .bwrap table.bima td.mainval{background:#eaf8f6}
    .bwrap table.bima tbody tr:hover td{background:#dceefc!important}
    .bwrap table.bima tbody tr:hover td:first-child{box-shadow:inset 4px 0 #158376}
    .ringbox{display:flex;gap:24px;align-items:center;flex-wrap:wrap;padding:16px 0;min-height:238px}
    .ring{width:156px;height:156px;border-radius:100%;display:grid;place-items:center;margin:auto}
    .hole{background:white;width:116px;height:116px;border-radius:50%;display:grid;align-content:center;text-align:center;font-size:13px;color:#52687b}
    .hole b{font-size:22px;color:#102e48;letter-spacing:-.04em}
    .shares{flex:1;min-width:165px}
    .share{display:flex;align-items:center;justify-content:space-between;gap:8px;font-size:14px;padding:8px 0;border-bottom:1px solid #e5edf2;font-variant-numeric:tabular-nums}
    .share small{display:block;padding-left:17px;color:#52687b;font-size:13px}
    .share b{white-space:nowrap}
    @media(max-width:1130px){.statgrid{grid-template-columns:repeat(2,1fr)}}
    @media(max-width:680px){.stMainBlockContainer{padding:3.8rem 13px 3rem}.stat{padding:12px}.stat b{font-size:17px}.statgrid{gap:8px}.bwrap table.bima td:first-child{max-width:114px;min-width:98px}.bwrap table.bima :is(th,td){font-size:13px!important;padding:10px!important}.ringbox{gap:10px}.stat .lab:before{display:none}}
    </style>""")


def rekap_pivot(data):
    result = {}
    for x, y in [("Gudang", "Area"), ("Kategori", "Area"), ("Gudang", "Kategori")]:
        m = data.groupby([x, y], sort=True)["Nilai"].sum().unstack(y)
        m["Grand Total"] = m.sum(axis=1)
        result[x + " × " + y] = m.sort_values(
            "Grand Total", ascending=False, kind="stable"
        ).reset_index()
    return result


def komposisi(s):
    if s.sum() <= 0 or (s < 0).any():
        ranking(s, len(s))
        return
    colors = ["#107e77", "#477ed2", "#695cc0", "#e39a39", "#8296a7", "#ac5784"]
    stops = []
    labels = []
    start = 0
    for i, (name, v) in enumerate(s.items()):
        color = colors[i % len(colors)]
        pct = 100 * v / s.sum()
        stops.append(f"{color} {start}% {start + pct}%")
        start += pct
        labels.append(
            f'<div class="share" title="{rupiah(v)}"><span><i class="dot3" style="--clr:{color}"></i>{escape(str(name))}<small>{singkat(v)}</small></span><b>{angka_id(pct, 1)}%</b></div>'
        )
    unit, scale = (
        ("miliar", 1e9)
        if s.sum() >= 1e9
        else ("juta", 1e6)
        if s.sum() >= 1e6
        else ("", 1)
    )
    html(
        f'<div class="ringbox"><div class="ring" style="background:conic-gradient({",".join(stops)})" title="{rupiah(s.sum())}"><div class="hole">Total<b>{angka_id(s.sum() / scale)}</b>Rp {unit}</div></div><div class="shares">{"".join(labels)}</div></div>'
    )



def grafik_3d(inv,cut,r=None):
    """Hanya kirim nilai agregat ke grafik, tanpa memuat pustaka dari internet."""
    import json
    views = {}
    def seri(key,title,df,col,amount="Nilai",caption="Total saldo",note="",order=None):
        if df.empty:
            return
        x=df[["Area",col,amount]].copy() if col!="Area" else df[["Area",amount]].copy()
        x["Kelompok"]=x[col].fillna("").astype(str).str.strip().replace("", "Belum dipetakan")
        x["Area"]=x["Area"].fillna("").astype(str).str.strip().replace("", "Belum dipetakan")
        data=x.groupby(["Area","Kelompok"],as_index=False)[amount].sum()
        views[key]=dict(title=title,caption=caption,note=note,order=order,
                        data=json.loads(data.to_json(orient="values",force_ascii=False)))
    seri("Area","Persediaan per area",inv,"Area",order=sorted(inv.Area.fillna("").unique()))
    seri("Gudang","Persediaan per gudang",inv,"Gudang",note="Urutan saldo terbesar. Skala tetap sama di setiap halaman.")
    seri("Kategori","Persediaan per kategori",inv,"Kategori")
    if r is not None:
        seri("Umur","Umur persediaan",r["Umur site"],"Umur","Jumlah","Nilai berdasarkan umur",
             "Mengikuti lokasi pada riwayat mutasi.",UMUR+["Belum diketahui"])
        if "Evaluasi stok" in r:
            e=r["Evaluasi stok"]
            akhir=r["Parameter GI"].Akhir.iloc[0]
            seri("FSMN","Nilai stok menurut pola GI",e,"Pola",note=f"Periode GI sampai {akhir:%d/%m/%Y}.",order=POLA+["Belum terpetakan"])
            seri("Prioritas","Prioritas evaluasi per plant",e,"Plant","PrioritasRp","Total prioritas evaluasi",
                 "Stok lama S/N yang memenuhi kriteria di menu Evaluasi Stok.")
    obj=dict(date=cut.strftime("%d.%m.%Y"),scope="Semua area" if r is not None else "Area dalam pivot",views=views)
    template=r"""<!doctype html><html lang="id"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>BIMA | Visualisasi persediaan 3D</title>
<style>
*{box-sizing:border-box}body{margin:0;font:14px/1.45 system-ui,sans-serif;color:#f1f8ff;font-variant-numeric:tabular-nums;background:#eef4f7}
main{max-width:1360px;margin:auto;border-radius:20px;overflow:hidden;background:radial-gradient(ellipse at 17% 35%,#103650 0,transparent 58%),#091e31;box-shadow:0 15px 40px #12334d1a}
header,footer,.flex,.tools,nav,.pair{display:flex;align-items:center;gap:10px}header,footer,.pair{justify-content:space-between}header{padding:21px 24px 15px;flex-wrap:wrap}.logo{display:flex;align-items:center;gap:12px}h1{font-size:22px;letter-spacing:-.6px;font-weight:650;margin:0}small,#note,.sub{color:#b1c8db;font-size:12px}.label{font-size:10px;font-weight:700;letter-spacing:1.65px;color:#76e6d1}.tools{flex-wrap:wrap}button,select{font:inherit;font-size:12px;color:#d6e6f0;background:#13344e;border:1px solid #31516a;border-radius:9px;padding:8px 12px;cursor:pointer}select{max-width:100%;color:white}button:hover,select:hover{border-color:#68dbc7}button:focus-visible,select:focus-visible{outline:2px solid #ffcf88}button:disabled{opacity:.45;cursor:default}nav{flex-wrap:wrap;padding:0 24px 15px;gap:5px;border-bottom:1px solid #ffffff1c}nav button{background:transparent;border-color:transparent;color:#b6cddd;font-weight:600}button[aria-pressed=true]{background:#93f1da;color:#0b3540;border-color:#93f1da}#layout{display:grid;grid-template-columns:minmax(0,1fr) minmax(275px,30%)}#scene{position:relative;min-width:0;padding:18px 12px 0}.stat{padding:0 12px;display:flex;justify-content:space-between;align-items:center;gap:10px}#total{font-size:clamp(21px,2.6vw,31px);font-weight:650;letter-spacing:-.9px}#unit{color:#b8d1df;font-size:12px}canvas{display:block;width:100%;height:325px;touch-action:pan-y;cursor:grab}canvas:active{cursor:grabbing}
aside{min-width:0;border-left:1px solid #ffffff19;background:#03152740;padding:21px 17px}.focus{font-size:16px;font-weight:650;margin-top:7px;overflow-wrap:anywhere}.amount{font-size:clamp(16px,1.6vw,21px);font-weight:650;color:#96f0df;margin:4px 0}.share{font-size:12px;color:#bbcde0;margin-bottom:15px}
#list{max-height:254px;overflow-y:auto;scrollbar-color:#45758b transparent;scrollbar-width:thin}#list button{display:block;width:100%;background:transparent;text-align:left;border:1px solid transparent;padding:8px;color:#c1d5e3}#list button:hover,#list button.active{background:#ffffff0c;border-color:#ffffff30;color:white}.pair span{white-space:nowrap;overflow:hidden;text-overflow:ellipsis;min-width:0}.pair b{font-weight:550;white-space:nowrap}.rail{height:4px;border-radius:3px;margin-top:7px;background:#294058;overflow:hidden}.rail i{display:block;height:100%}footer{border-top:1px solid #ffffff18;padding:14px 23px;flex-wrap:wrap}#note{flex:1;min-width:210px}.flex{gap:6px}.flex button{padding:7px 10px}#pos{font-size:11px;color:#c5d8ed}#pages[hidden]{display:none}#pages{justify-content:center;margin:0 auto 9px}
@media(min-width:1380px){body{padding:24px}}@media(max-width:760px){#layout{grid-template-columns:1fr}header,aside,footer{padding:14px}nav{padding:0 10px 12px;gap:2px}nav button{padding:6px 9px}.tools{gap:6px}#scene{padding:13px 3px 0}aside{border-left:0;border-top:1px solid #ffffff22}canvas{height:270px}#list{max-height:182px}.share{margin-bottom:5px}#unit{font-size:10px}h1{font-size:18px}#note{flex-basis:100%}#total{font-size:21px}}
</style></head><body><main>
<header><div class="logo"><svg width="36" height="40" viewBox="0 0 36 40" aria-hidden="true"><path fill="#86efdc" d="M18 1L35 10 18 19 1 10Z"/><path fill="#19b8ac" d="M1 13L16 21V39L1 30Z"/><path fill="#4b9acb" d="M20 21L35 13V30L20 39Z"/></svg><div><div class="label" id="date"></div><h1>Persediaan per area</h1></div></div>
<div class="tools"><select id="filter" aria-label="Filter area"></select><button id="motion">Jeda animasi</button><button id="reset">Atur ulang</button></div></header>
<nav aria-label="Dimensi persediaan"></nav>
<div id="layout"><div id="scene"><div class="stat"><div><small id="totalLabel">Total saldo</small><div id="total"></div></div><div id="unit"></div></div>
<canvas aria-label="Grafik batang 3D. Geser untuk memutar. Gunakan daftar untuk memilih nilai." role="img"></canvas>
<div id="pages" class="flex" hidden><button id="prev" aria-label="Sebelumnya">‹</button><span id="pos"></span><button id="next" aria-label="Berikutnya">›</button></div></div>
<aside><div class="label">RINCIAN PILIHAN</div><div class="focus" id="focus"></div><div class="amount" id="amount"></div><div class="share" id="share"></div><div id="list"></div></aside></div>
<footer><div id="note"></div><div class="flex"><button id="flat" aria-pressed="false">Tampak depan</button><button id="replay">Putar ulang</button></div></footer>
</main><script>
const cfg=__DATA__, $=x=>document.getElementById(x), cv=document.querySelector('canvas'),ctx=cv.getContext('2d');
const fmt=(n,k=2)=>n.toLocaleString('id-ID',{maximumFractionDigits:k}),rp=n=>'Rp'+fmt(n), abbr=n=>Math.abs(n)>=1e9?fmt(n/1e9)+' M':Math.abs(n)>=1e6?fmt(n/1e6)+' jt':Math.abs(n)>=1e3?fmt(n/1e3)+' rb':fmt(n);
const colors=['#20d7be','#58a6ff','#a495ff','#ffb762','#f885af','#6bdeef'];
let mode=0,all=[],rows=[],offset=0,selected=0,total=0,w,h,depth=0.30,drag=null,flat=false,disabled=matchMedia('(prefers-reduced-motion: reduce)').matches,run=!disabled,start=performance.now(),clock=0,previous=start,frame=0,zone=[],pageSize=6;
$('date').textContent='BIMA   /   '+cfg.date;
const opts=Object.keys(cfg.views);
let areas=[...new Set(Object.values(cfg.views).flatMap(v=>v.data.map(r=>r[0])))].sort();
$('filter').add(new Option(cfg.scope,''));
areas.forEach(v=>$('filter').add(new Option(v,v)));
$('filter').hidden=areas.length<2;
opts.forEach((s,i)=>{let b=document.createElement('button');b.textContent=s;b.onclick=()=>{mode=i;refresh()};document.querySelector('nav').append(b)});
function refresh(){
 const opt=opts[mode],v=cfg.views[opt],mapping=new Map();
 document.querySelector('h1').textContent=v.title;
 document.querySelectorAll('nav button').forEach((b,i)=>b.setAttribute('aria-pressed',i===mode));
 for(let [area,label,num] of v.data){
  if($('filter').value&&$('filter').value!==area)continue;
  mapping.set(label,(mapping.get(label)||0)+num)
 }
 all=[...mapping].map(([name,value])=>({name,value}));
 all.sort(v.order?(a,b)=>v.order.indexOf(a.name)-v.order.indexOf(b.name):(a,b)=>b.value-a.value);
 total=all.reduce((s,a)=>s+a.value,0);$('total').textContent=rp(total);$('totalLabel').textContent=v.caption;
 $('note').textContent=v.note+' Geser grafik untuk memutar. Pilih batang untuk melihat nominal.';
 $('unit').textContent='M = miliar · jt = juta';
 offset=0;page()
}
function page(){
 rows=all.slice(offset,offset+pageSize);$('pages').hidden=all.length<=pageSize;
 $('pos').textContent=(offset+1)+'–'+(offset+rows.length)+' dari '+all.length;
 $('prev').disabled=offset===0;$('next').disabled=offset+rows.length>=all.length;
 $('list').replaceChildren();
 rows.forEach((item,i)=>{
 let b=document.createElement('button'),line=document.createElement('div'),name=document.createElement('span'),val=document.createElement('b'),rail=document.createElement('div'),fill=document.createElement('i');
 line.className='pair';name.textContent=item.name;val.textContent=abbr(item.value);b.title=item.name+' • '+rp(item.value);
 line.append(name,val);rail.className='rail';fill.style.background=colors[i];fill.style.width=100*Math.abs(item.value)/Math.max(1,...all.map(d=>Math.abs(d.value)))+'%';
 rail.append(fill);b.append(line,rail);b.onclick=()=>choose(i);$('list').append(b)
 });choose(rows.reduce((j,d,i)=>d.value>rows[j].value?i:j,0));animate()
}
function choose(i){
 selected=i;let d=rows[i];$('focus').textContent=d?d.name:'Data tidak tersedia';$('amount').textContent=d?rp(d.value):'';
 $('share').textContent=d&&total>0?fmt(d.value/total*100)+'% dari total terpilih':'';
 Array.from($('list').children).forEach((b,j)=>{b.classList.toggle('active',i===j);b.setAttribute('aria-pressed',i===j)});draw()
}
function poly(points,fill,stroke){
 ctx.beginPath();points.forEach(([x,y],i)=>i?ctx.lineTo(x,y):ctx.moveTo(x,y));ctx.closePath();ctx.fillStyle=fill;ctx.fill();if(stroke){ctx.strokeStyle=stroke;ctx.stroke()}
}
function line(a,b,color){ctx.beginPath();ctx.moveTo(...a);ctx.lineTo(...b);ctx.strokeStyle=color;ctx.stroke()}
function label(t,x,y,color,font,max){ctx.fillStyle=color;ctx.font=font;ctx.textAlign='center';ctx.fillText(t,x,y,max)}
function draw(){
 if(!w||!h)return;
 ctx.clearRect(0,0,w,h);zone=[];if(!rows.length)return;
 const prog=run?1-(1-Math.min(1,Math.max(0,performance.now()-start)/1050))**3:1;
 const yaw=flat?0:depth+(run&&!drag?Math.sin(clock*.00062)*.075:0),pitch=flat?0:.235;
 const n=rows.length,step=Math.min(195,(w-32)/n),bw=Math.min(85,step*.53),thick=bw*.8;
 const width=step*n,cos=Math.cos(yaw),sin=Math.sin(yaw),base=h-48-Math.abs(width*sin*pitch)/2;
 const hi=Math.max(0,...all.map(d=>d.value)),lo=Math.min(0,...all.map(d=>d.value)),scale=(h-106-Math.abs(width*sin*pitch))/Math.max(hi-lo,1);
 const proj=(x,y,z)=>[w/2+x*cos+z*sin,base-(y-lo)*scale+(x*sin-z*cos)*pitch];
 const left=-width/2,right=width/2;
 poly([proj(left,0,-thick),proj(right,0,-thick),proj(right,0,thick),proj(left,0,thick)],'#19608033','#70c6eb33');
 for(let i=0;i<=n;i++)line(proj(left+step*i,0,-thick),proj(left+step*i,0,thick),'#a3d7ff30');
 for(let i=0;i<=4;i++)line(proj(left,0,(i/2-1)*thick),proj(right,0,(i/2-1)*thick),'#99d5ff24');
 for(let i=1;i<=4;i++)line(proj(left,hi*i/4,thick),proj(right,hi*i/4,thick),'#91c8e016');
 const indices=rows.map((d,i)=>i);if(yaw<0)indices.reverse();
 for(let i of indices){
 let x=left+(i+.5)*step,d=rows[i],col=colors[i],v=d.value*prog;
 let rect=y=>[proj(x-bw/2,y,-thick/2),proj(x+bw/2,y,-thick/2),proj(x+bw/2,y,thick/2),proj(x-bw/2,y,thick/2)];
 let b=rect(0),t=rect(v),mid=proj(x,0,0),top=proj(x,v,0),sel=selected===i;
 const g=ctx.createLinearGradient(mid[0],mid[1],top[0],top[1]-1);
 g.addColorStop(0,col+'48');g.addColorStop(.65,col+'c0');g.addColorStop(1,col);
 if(sel){ctx.shadowColor=col+'80';ctx.shadowBlur=19}
 poly([b[0],b[1],t[1],t[0]],g,col+'94');ctx.shadowBlur=0;
 const [j,k]=yaw>=0?[1,2]:[0,3];
 poly([b[j],b[k],t[k],t[j]],col+'8f',col+'c9');
 poly([b[j],b[k],t[k],t[j]],'#03243a55');
 if(!flat){let cap=v>=0?t:b;poly(cap,col,'#ffffffae');poly(cap,'#ffffff37')}
 line(t[0],t[1],'#ffffff9f');
 const px=mid[0],mw=step*cos-4,fs=Math.min(15,Math.max(10,step*.114));
 label(abbr(d.value),px,Math.min(...t.map(a=>a[1]),...b.map(a=>a[1]))-10,sel?'#fff':'#d8eafa','bold '+fs+'px system-ui',mw);
 let name=d.name.replace(/-AREA [1-4]$/,'').replace('Sparepart ','').replace('Consumable Part ','').replace('Tools Tools','Tools');
 if(name.length>Math.floor(mw/7))name=name.slice(0,Math.max(4,Math.floor(mw/7)-1))+'…';
 label(name,px,Math.max(...b.map(a=>a[1]),...t.map(a=>a[1]))+22,sel?col:'#cbe0ee','600 12px system-ui',mw);
 zone.push([px,i,Math.min(mid[1],top[1])-35,Math.max(mid[1],top[1])+36,mw/2])
 }
}
function loop(t){clock+=Math.min(45,t-previous);previous=t;draw();if(run&&!flat)frame=requestAnimationFrame(loop)}
function animate(){cancelAnimationFrame(frame);start=performance.now()-(flat?1300:0);$('motion').textContent=run?'Jeda animasi':'Aktifkan animasi';$('motion').disabled=flat;$('flat').setAttribute('aria-pressed',flat);loop(performance.now())}
$('filter').onchange=refresh;$('prev').onclick=()=>{offset-=pageSize;page()};$('next').onclick=()=>{offset+=pageSize;page()};
$('flat').onclick=()=>{flat=!flat;animate()};$('motion').onclick=()=>{if(run)depth+=Math.sin(clock*.00062)*.075;clock=0;run=!run;animate();start-=1200};
$('replay').onclick=()=>{flat=false;run=true;clock=0;animate()};
$('reset').onclick=()=>{mode=0;$('filter').value='';depth=.30;flat=false;run=!disabled;refresh()};
cv.onpointerdown=e=>{drag={x:e.clientX,y:e.clientY,d:depth,held:true};cv.setPointerCapture(e.pointerId)};
cv.onpointermove=e=>{if(!drag||flat)return;depth=Math.min(.68,Math.max(-.68,drag.d+(e.clientX-drag.x)*.005));draw()};
cv.onpointerup=e=>{if(drag&&Math.abs(e.clientX-drag.x)<6){let r=cv.getBoundingClientRect(),hit=zone.find(([x,i,y1,y2,m])=>Math.abs(e.clientX-r.left-x)<=m&&e.clientY-r.top>=y1&&e.clientY-r.top<=y2);if(hit)choose(hit[1])}drag=null};
cv.onpointercancel=()=>drag=null;
function resize(){w=cv.clientWidth;h=cv.clientHeight;const ratio=Math.min(2,devicePixelRatio||1);cv.width=w*ratio;cv.height=h*ratio;ctx.setTransform(ratio,0,0,ratio,0,0);let cap=w<430?4:6;if(pageSize!==cap){pageSize=cap;offset=0;page()}else draw()}
new ResizeObserver(resize).observe(cv);refresh();resize()
</script></body></html>
"""
    return template.replace("__DATA__",json.dumps(obj,ensure_ascii=False,separators=(",",":")).replace("<",r"\u003c"))


def tampil_3d(inv,cut,r=None):
    import streamlit.components.v1 as components
    html3d=grafik_3d(inv,cut,r)
    components.html(html3d,height=700,scrolling=True)
    if r is not None:
        st.download_button("Unduh visualisasi 3D interaktif",html3d.encode("utf-8"),f"BIMA_3D_{cut}.html",mime="text/html")
        st.caption("File HTML memuat semua area dalam laporan. Filter di grafik hanya mengubah tampilan.")
    else:
        st.caption("Grafik mengikuti filter pivot di atas. Pilihan di dalam grafik hanya mengubah grafik.")


def pivot(inv, cut):
    d = inv[["Gudang", "Area", "Kategori", "Nilai"]].copy()
    missing = "Belum dipetakan"
    for col in ["Gudang", "Area", "Kategori"]:
        d[col] = d[col].fillna("").str.strip().replace("", missing)
    for box, col in zip(st.columns(3), ["Area", "Gudang", "Kategori"]):
        sel = box.multiselect(
            col,
            sorted(d[col].unique()),
            placeholder="Semua " + col.lower(),
            key="pivot_" + col,
        )
        if sel:
            d = d[d[col].isin(sel)]
    if d.empty:
        st.info("Tidak ada persediaan yang sesuai. Hapus salah satu filter.")
        return
    if (d == missing).any().any():
        st.warning(
            "Ada baris tanpa pemetaan. Nilainya tetap masuk dalam total. Periksa Plant dan Master Material."
        )
    if st.toggle("Visualisasi 3D", value=True, key="grafik3dpivot"):
        tampil_3d(d,cut)
    s = d.groupby("Area").Nilai.sum()
    g = d.groupby("Gudang").Nilai.sum()
    l, h = dua()
    with l:
        st.subheader("Komposisi per area")
        komposisi(s)
    with h:
        st.subheader("Gudang dengan nilai tertinggi")
        st.caption(f"Peringkat {min(5, len(g))} teratas dari {len(g)} gudang terpilih")
        ranking(g, 5, "#477ed2")
    tables = rekap_pivot(d)
    a, b = st.columns([3, 1])
    n = a.selectbox("Susunan tabel", list(tables))
    mode = b.selectbox("Satuan", ["Rupiah", "Juta Rp", "Miliar Rp"])
    st.caption(
        f"{len(g)} gudang · {d.Kategori.nunique()} kategori · Total {rupiah(d.Nilai.sum())}. Sel kosong menandakan tidak ada data."
    )
    tampil(tables[n], n, {"Rupiah": 1, "Juta Rp": 1e6, "Miliar Rp": 1e9}[mode])
    out = {}
    for title, m in tables.items():
        total = m.iloc[:, 1:].sum()
        total[m.columns[0]] = "Grand Total"
        out[title] = m.copy()
        out[title].loc[len(m)] = total
    st.download_button(
        "Unduh 3 rekap Excel",
        ekspor(out),
        f"Pivot_Persediaan_{cut}.xlsx",
        icon=":material/download:",
    )
    st.caption(
        "Ketiga rekap mengikuti filter di atas dan menggunakan rupiah penuh. Sumber nilai dari MB5B, gudang dan area dari Plant, serta kategori dari Master Material."
    )


def evaluasi_stok(r, cut):
    """Satu baris per material dan plant. Nilai umur dihitung dahulu per jenis stok."""
    import pandas as pd
    import numpy as np
    if "FSN" not in r:
        return
    akhir = r["Parameter GI"].Akhir.iloc[0]
    cut = pd.Timestamp(cut)
    key = ["Material","Plant"]
    inv = r["Inventory"]
    age = r["Detail umur"]
    mb = r["Transaksi"]
    a = age.loc[age.Sisa.gt(0), K+["Hari","Jumlah"]].copy()
    a["Lama"] = a.Jumlah.where(a.Hari.gt(365),0)
    a["TanpaTanggal"] = a.Jumlah.where(a.Hari.isna() | a.Hari.lt(0),0)
    a = a.groupby(K,as_index=False)[["Jumlah","Lama","TanpaTanggal"]].sum()
    x = inv.groupby(K,as_index=False).agg(Nilai=("Nilai","sum"), Qty=("Qty","sum"),
        Unit=("Unit","first"), Nama=("Nama","first"), Site=("Site","first"),
        Area=("Area","first"),Kategori=("Kategori","first")).merge(a,on=K,how="left",validate="1:1")
    for c in ["Jumlah","Lama","TanpaTanggal"]:
        x[c] = x[c].fillna(0)
    x["CekUmur"] = (x.Nilai-x.Jumlah).abs().gt(1) | x.TanpaTanggal.gt(0) | x.Nilai.lt(0)
    x = x.groupby(key,as_index=False).agg(Nama=("Nama","first"),Site=("Site","first"),
        Area=("Area","first"),Kategori=("Kategori","first"),Unit=("Unit","first"),
        Qty=("Qty","sum"),Nilai=("Nilai","sum"),Lama=("Lama","sum"),CekUmur=("CekUmur","max"))
    x = x.merge(r["FSN"][key+["Pola","GIAktual","FrekuensiTahunan"]],on=key,how="left",validate="1:1")
    x["Pola"] = x.Pola.fillna("Belum terpetakan")
    # MB51 hanya untuk sinyal terbaru. Tidak mengubah klasifikasi GI berbasis reservasi.
    b = mb.loc[mb.Posting.gt(akhir) & mb.Posting.le(cut)]
    periode = pd.period_range(akhir+pd.Timedelta(days=1),cut,freq="M") if akhir<cut else []
    tersedia = bool(len(periode) and set(periode).issubset(set(b.Posting.dt.to_period("M"))))
    gi = b.loc[b.Gerak.isin(["201","202"])].groupby(key,as_index=False).agg(
        BarisGI=("Gerak","size"), NetKeluar=("Qty","sum"), TglTerakhir=("Posting","max"))
    x = x.merge(gi,on=key,how="left",validate="1:1")
    x["NetKeluar"] = -x.NetKeluar.fillna(0)
    x["BarisGI"] = x.BarisGI.fillna(0).astype(int)
    x["Aktivitas"] = np.select([x.NetKeluar.gt(0),x.BarisGI.gt(0)],
        ["Keluar neto","Periksa reversal"],default="Tanpa 201/202" if tersedia else "Cakupan terbatas")
    x["Lama"] = x.Lama.mask(x.CekUmur)
    sn = x.Pola.isin(POLA[2:])
    x["Tindakan"] = np.select([x.Nilai.le(0),x.Pola.eq("Belum terpetakan"),x.CekUmur,
        sn & x.NetKeluar.gt(0),sn & x.BarisGI.gt(0),sn & x.Lama.gt(0) & tersedia,
        sn & x.Lama.gt(0),sn,x.Pola.eq(POLA[0])],
        ["Periksa saldo","Lengkapi pemetaan","Rekonsiliasi umur","Perbarui pola GI",
         "Telusuri reversal","Evaluasi stok lama","Verifikasi periode GI","Pantau kebutuhan",
         "Periksa kecukupan"],default="Pantau berkala")
    x["PrioritasRp"] = x.Lama.where(x.Tindakan.eq("Evaluasi stok lama"),0)
    tujuan = x.loc[x.Pola.eq(POLA[0]) & x.NetKeluar.gt(0)].groupby(["Material","Unit"]).Plant.agg(", ".join)
    x["PlantPembanding"] = pd.MultiIndex.from_frame(x[["Material","Unit"]]).map(tujuan).fillna("")
    x.loc[x.PrioritasRp.eq(0),"PlantPembanding"] = ""
    x = x.sort_values(["PrioritasRp","Nilai"],ascending=False).reset_index(drop=True)
    r["Evaluasi stok"] = x
    r["Evaluasi plant"] = x.groupby(["Area","Plant","Site"],as_index=False).agg(
        Pasangan=("Material","size"),Saldo=("Nilai","sum"),PrioritasRp=("PrioritasRp","sum"),
        PeriksaUmur=("CekUmur","sum")).sort_values("PrioritasRp",ascending=False)



def dasbor_evaluasi(r, cut):
    import pandas as pd
    import json
    p = r["Parameter GI"].iloc[0]
    akhir = p.Akhir
    cut = pd.Timestamp(cut)
    d = r["Evaluasi stok"].copy()
    d["TglTerakhir"] = d.TglTerakhir.dt.strftime("%Y-%m-%d")
    post = (akhir + pd.Timedelta(days=1)).strftime("%d/%m/%Y")+" sampai "+cut.strftime("%d/%m/%Y") if cut>akhir else "tanpa periode lanjutan"
    payload = dict(cols=d.columns.tolist(),rows=json.loads(d.to_json(orient="values",force_ascii=False)),
                   start=p.Awal.strftime("%d/%m/%Y"),end=akhir.strftime("%d/%m/%Y"),cut=cut.strftime("%d/%m/%Y"),
                   post=post,warning="Cakupan MB51 terbatas. Pastikan setiap bulan tersedia." if d.Aktivitas.eq("Cakupan terbatas").any() else "")
    template = r"""<!doctype html><html lang="id"><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">
<title>BIMA | Evaluasi persediaan</title>
<style>
*{box-sizing:border-box}body{margin:0;background:#f2f6f7;color:#142f41;font:14px/1.5 system-ui,sans-serif;font-variant-numeric:tabular-nums}main{max-width:1380px;margin:auto;padding:18px}header{background:#103646;color:white;border-radius:16px;padding:22px 26px;display:flex;justify-content:space-between;align-items:center;gap:20px}header b{color:#77dfc7;letter-spacing:2px;font-size:12px}h1,h2,p{margin:0}h1{font-size:26px;font-weight:650;letter-spacing:-.7px}h2{font-size:17px;letter-spacing:-.25px}header p{font-size:13px;color:#d3e6ec}section,article{background:white;border:1px solid #dce6e8;border-radius:14px;padding:18px;min-width:0}section,.grid,.row{margin-top:14px}.row,.line{display:flex;align-items:center;gap:10px;flex-wrap:wrap}.line{justify-content:space-between}.grid{display:grid;grid-template-columns:1fr 1fr;gap:14px}.cards{grid-template-columns:repeat(4,1fr)}small,.muted,label{color:#526c79;font-size:12px}strong{display:block;font-size:clamp(19px,2vw,27px);line-height:1.3;margin:6px 0;letter-spacing:-.7px}article:first-child{border-top:3px solid #ba5925}article:first-child strong{color:#ac481d}button,input,select{font:inherit;min-width:0;border:1px solid #cbdadd;border-radius:8px;padding:8px 12px;background:white;color:#16384a}button,select{cursor:pointer}button:hover,select:hover{border-color:#118375;background:#effaf7}button.primary{background:#106e65;color:white;border-color:#106e65}button:disabled{opacity:.45;cursor:default}label{flex:1;min-width:125px}label select{display:block;width:100%;font-size:13px;margin-top:3px}.row{align-items:flex-end}.note{background:#e0f2ed;padding:15px 18px;border-radius:10px;margin-top:14px;color:#124e49}.bar{display:grid;width:100%;grid-template-columns:32% 1fr 24%;align-items:center;gap:9px;text-align:left;padding:7px 0;border:none;font-size:13px}.bar span{overflow:hidden;text-overflow:ellipsis;white-space:nowrap}.bar b{text-align:right;font-weight:600}.track{height:14px;background:#edf2f4;border-radius:4px;overflow:hidden;display:flex}.track i{display:block;height:100%}.chart{margin:13px 0}.scroll{overflow:auto;max-height:465px;margin-top:14px}table{width:100%;border-collapse:collapse;font-size:13px;text-align:right;white-space:nowrap}td,th{padding:10px;border-bottom:1px solid #e4ecee}th{position:sticky;top:0;background:#edf3f5;font-weight:600;z-index:1}td:first-child,th:first-child,td:nth-child(2),th:nth-child(2){text-align:left}td small{display:block;max-width:270px;overflow:hidden;text-overflow:ellipsis}td em{font-style:normal;color:#a3471b;font-weight:650}details{margin:12px 0}summary{cursor:pointer;color:#136d64;font-weight:600}input[type=range]{width:100%;padding:0;accent-color:#167971}footer{padding:18px 0;color:#59717e;font-size:12px}#find{flex:1}#mode{max-width:100%}#plan{margin-top:12px;color:#405c69}#rank{font-size:12px}#plants{min-height:120px}.num{color:#10726b;font-weight:700}
@media(max-width:900px){.cards{grid-template-columns:1fr 1fr}.grid:not(.cards){grid-template-columns:1fr}header{display:block}header p{margin-top:8px}}
@media(max-width:540px){main{padding:7px}section,article,header{padding:12px}.bar{font-size:11px;grid-template-columns:31% 1fr 30%}.grid{gap:7px}h1{font-size:21px}.row>*{max-width:100%}strong{font-size:17px}label{min-width:45%}}
</style>
<main>
<header><div><b>BIMA &nbsp; / &nbsp; PERSEDIAAN</b><h1>Prioritas evaluasi stok</h1></div><p id="dates"></p></header>
<div class="row">
<label>Area<select id="area"></select></label><label>Plant<select id="plant"></select></label><label>Kategori<select id="cat"></select></label><label>Pola GI<select id="pattern"></select></label><button id="reset">Atur ulang</button>
</div>
<div id="cards" class="grid cards"></div><div class="note" id="lead"></div>
<div class="grid">
<article><h2>Nilai stok menurut pola GI</h2><small>Oranye menunjukkan stok prioritas di dalam saldo. Hijau menunjukkan sisanya.</small><div class="chart" id="mix"></div><small>Klik baris untuk menyaring pola. Panjang batang mengikuti saldo terbesar.</small></article>
<article><div class="line"><h2>Lokasi dan kategori prioritas</h2><select id="rank"><option value="Plant">Plant</option><option value="Kategori">Kategori</option><option value="Area">Area</option></select></div><div id="plants" class="chart"></div><small id="concentration"></small></article>
</div>
<section><div class="line"><h2>Berapa banyak material yang bisa ditinjau?</h2><span id="rangeText" class="num"></span></div>
<p class="muted">Urutan berdasarkan nilai stok prioritas terbesar per pasangan material dan plant.</p><div class="row"><button onclick="setCap(50)">50 pasangan</button><button onclick="setCap(100)">100 pasangan</button><button onclick="setCap(500)">500 pasangan</button><button onclick="setCap(pool.length)">Semua</button><span id="threshold" class="muted"></span></div>
<div id="curve" style="margin-top:10px"></div>
<input id="limit" type="range" min="1" max="10000" value="100" aria-label="Jumlah pasangan yang ditinjau">
<div class="track"><i id="progress" style="background:#137c73"></i></div><div class="line" style="margin-top:10px"><span id="reach"></span><button id="top">Lihat daftar teratas</button></div></section>
<section id="detail"><div class="line"><h2>Daftar tindak lanjut</h2><button class="primary" id="download">Unduh CSV terfilter</button></div>
<div class="row"><select id="mode" aria-label="Jenis tindak lanjut"></select><input id="find" placeholder="Cari kode atau nama material" aria-label="Cari material"></div>
<p id="plan"></p><div class="scroll"><table><thead><tr><th>Material / deskripsi</th><th>Plant / site</th><th>Pola</th><th>Saldo (Rp)</th><th>Prioritas (Rp)</th><th>&gt;365 hari (Rp)</th><th>Stok</th><th>Keluar neto¹</th><th>Baris 201/202¹</th><th>Plant pembanding</th><th>Tindakan</th></tr></thead><tbody id="rows"></tbody></table></div>
<div class="line" style="margin-top:12px"><span id="total"></span><div><button id="prev">Sebelumnya</button> <button id="next">Berikutnya</button></div></div>
<details><summary>Dasar evaluasi dan keterbatasan</summary><p id="method"></p>
<p>Nilai prioritas hanya mencakup bagian stok Slow atau Non Moving berumur lebih dari 365 hari, tanpa baris 201/202 setelah periode GI, dan dengan nilai umur yang sesuai saldo per jenis stok dalam toleransi Rp1. Nilai tersebut belum memperhitungkan kebutuhan minimum, fungsi suku cadang kritis, atau rencana pemeliharaan.</p>
<p>Plant pembanding memakai kode material dan satuan yang sama, berkategori Fast Moving dan memiliki pengeluaran neto positif dalam periode lanjutan. Periksa spesifikasi, ketersediaan lokal, kebutuhan aktual, kepemilikan dan ongkos kirim sebelum memutuskan transfer. Pembanding dicari di semua area.</p></details></section>
<footer>PT BIMA &nbsp; / &nbsp; Data internal. Perhitungan per pasangan material dan plant menggabungkan jenis persediaan. Nominal tampilan dibulatkan. M = miliar, jt = juta.</footer></main>
<script>
const data=__PAYLOAD__, $=id=>document.getElementById(id), fmt=n=>Math.round(n).toLocaleString('id-ID'), money=n=>'Rp'+(Math.abs(n)>=1e9?(n/1e9).toLocaleString('id-ID',{maximumFractionDigits:2})+' M':Math.abs(n)>=1e6?(n/1e6).toLocaleString('id-ID',{maximumFractionDigits:2})+' jt':fmt(n)), pct=(n,t)=>t>0?(100*n/t).toLocaleString('id-ID',{maximumFractionDigits:2})+'%':'n/a',sum=(a,k)=>a.reduce((s,r)=>s+(r[k]||0),0), esc=s=>String(s??'').replace(/[&<>"']/g,c=>'&#'+c.charCodeAt(0)+';');
const all=data.rows.map(row=>Object.fromEntries(data.cols.map((k,i)=>[k,row[i]])));
$('dates').innerHTML='Stok per '+data.cut+'<br>GI '+data.start+' sampai '+data.end+'<br>¹ MB51 '+data.post;
$('method').textContent='¹ MB51 '+data.post+'. Keluar neto adalah kebalikan tanda jumlah Qty 201 dan 202. Angka ini hanya sinyal terbaru karena MB51 tidak mencocokkan reservasi seperti kertas kerja. '+data.warning;
const fields={area:'Area',plant:'Plant',cat:'Kategori',pattern:'Pola'}, modes={
'Evaluasi stok lama':'Cek stok fisik, daftar suku cadang kritis dan rencana pekerjaan sebelum menyetujui pembelian baru.',
'Bandingkan antarplant':'Hubungi plant pembanding untuk memeriksa kebutuhan dan kompatibilitas. Nilai prioritas adalah saldo lama yang perlu ditinjau, bukan nilai transfer.',
'Perbarui pola GI':'Ada pengeluaran neto setelah periode GI. Perbarui data GI dengan nomor reservasi sebelum mengubah klasifikasi.',
'Lengkapi pemetaan':'Cocokkan kode material dan plant dengan Input_MP serta riwayat GI. Jangan langsung masukkan ke Non Moving.',
'Telusuri reversal':'Periksa dokumen 201 dan pembatalan 202. Pengeluaran neto tidak positif.',
'Periksa kecukupan':'Bandingkan sisa stok dengan kebutuhan pemeliharaan, waktu pengadaan dan stok minimum.',
'Pantau kebutuhan':'Periksa rencana pemakaian berikutnya serta umur stok sebelum memesan ulang.',
'Pantau berkala':'Tinjau kembali frekuensi pada evaluasi bulanan.',
'Periksa saldo':'Periksa kuantitas dan nilai nol atau negatif pada MB5B.',
'Rekonsiliasi umur':'Cek saldo, harga dan tanggal perolehan sebelum memakai hasil umur.',
'Verifikasi periode GI':'Lengkapi riwayat MB51 setelah periode GI untuk menentukan prioritas.',
'Semua tindakan':'Semua pasangan pada cakupan terpilih, diurutkan berdasarkan nilai prioritas lalu saldo.'};
let subset=[],pool=[],list=[],page=0,cap=100;
function options(id,a){let el=$(id),old=el.value;el.replaceChildren();for(let v of a)el.add(new Option(v||'Semua',v));if(a.includes(old))el.value=old}
function bars(id,group,field){
 let max=Math.max(1,...group.map(o=>o.val));$(id).replaceChildren();
 for(let o of group){let btn=document.createElement('button');btn.className='bar';btn.title=o.desc+' • Rp'+fmt(o.val)+' / prioritas Rp'+fmt(o.old);
 btn.innerHTML='<span>'+esc(o.name)+'</span><div class="track"><i style="background:#cf682f;width:'+100*o.old/max+'%"></i><i style="background:#237c7c;width:'+100*Math.max(0,o.val-o.old)/max+'%"></i></div><b>'+money(o.val)+'</b>';
 btn.onclick=()=>{if(field==='area')$('plant').value='';$(field).value=$(field).value===o.key?'':o.key;render()};$(id).append(btn)}
 if(!group.length)$(id).textContent='Tidak ada nilai dalam kelompok ini.'
}
function render(){
 let a=all.filter(r=>!$('area').value||r.Area===$('area').value);
 options('plant',['',...new Set(a.map(r=>r.Plant).sort())]);
 subset=a.filter(r=>Object.entries(fields).every(([id,k])=>!$(id).value||r[k]===$(id).value));
 pool=subset.filter(r=>r.PrioritasRp>0);
 let total=sum(subset,'Nilai'),old=sum(pool,'PrioritasRp'),other=pool.filter(r=>r.PlantPembanding),missing=subset.filter(r=>r.Pola==='Belum terpetakan');
 let cards=[['Prioritas evaluasi',money(old),pct(old,total)+' dari saldo'],['Saldo terpilih',money(total),fmt(subset.length)+' pasangan'],['Ada plant pembanding',money(sum(other,'PrioritasRp')),fmt(other.length)+' pasangan prioritas'],['Belum terpetakan',money(sum(missing,'Nilai')),fmt(missing.length)+' pasangan']];
 $('cards').innerHTML=cards.map(([t,v,u])=>'<article><small>'+t+'</small><strong>'+v+'</strong><small>'+u+'</small></article>').join('');
 const group=k=>{let m=new Map();for(let r of subset){let v=m.get(r[k])||{key:r[k],name:r[k],desc:k==='Plant'?r.Site:r[k],val:0,old:0};v.val+=r.Nilai;v.old+=r.PrioritasRp;m.set(r[k],v)}return [...m.values()]};
 let leaders=group('Plant').sort((a,b)=>b.old-a.old),lead=leaders[0];
 $('lead').textContent=old?'Mulai dari '+lead.key+' ('+lead.desc+'). Nilai prioritasnya '+money(lead.old)+' atau '+pct(lead.old,old)+' dari total prioritas terpilih. Cek kebutuhan pemeliharaan sebelum menyetujui pembelian ulang.':(!subset.length?'Tidak ada hasil. Sesuaikan filter.':data.warning||'Tidak ada stok yang memenuhi kriteria prioritas. Periksa tindakan lain di bawah.');
 bars('mix',group('Pola').sort((a,b)=>b.val-a.val),'pattern');
 let k=$('rank').value,gs=group(k).filter(o=>o.old>0).sort((a,b)=>b.old-a.old),first=gs.slice(0,3);
 bars('plants',gs.slice(0,5).map(o=>({...o,val:o.old,name:k==='Plant'?o.key+' · '+o.desc.replace(/^BIMA Site /,''):o.name})),{Plant:'plant',Area:'area',Kategori:'cat'}[k]);
 $('concentration').textContent=old?first.length+' kelompok teratas mencakup '+pct(sum(first,'old'),old)+' dari nilai prioritas. Klik batang untuk menyaring.':'';
 $('limit').max=Math.max(1,pool.length);$('limit').value=Math.min(cap,pool.length)||1;$('limit').disabled=!pool.length;
 options('mode',Object.keys(modes).filter(k=>k==='Semua tindakan'||k==='Evaluasi stok lama'&&pool.length|| (k==='Bandingkan antarplant'?other.length:subset.some(r=>r.Tindakan===k))));
 if(pool.length&&!$('mode').value)$('mode').value='Evaluasi stok lama';
 reach();table()
}
function setCap(n){if(!pool.length)return;cap=Math.max(1,Math.min(pool.length,n));$('limit').value=cap;reach();$('mode').value='Evaluasi stok lama';$('find').value='';table(true)}
function curve(n){
 let total=sum(pool,'PrioritasRp'),val=0,points=['40,146'],pos=0,mark='',count=0;
 if(!total){$('curve').innerHTML='';$('threshold').textContent='';return}
 let step=Math.ceil(pool.length/450);
 pool.forEach((r,i)=>{
   val+=r.PrioritasRp;
   if(!count&&val>=.8*total)count=i+1;
   let x=40+720*(i+1)/pool.length,y=146-130*val/total;
   if(i%step===0||i===pool.length-1||i===n-1)points.push(x+','+y);
   if(i===n-1){pos=x;mark='<path d="M'+x+' 146 V'+y+'" stroke="#b64b19" stroke-width="2"/><circle cx="'+x+'" cy="'+y+'" r="5" fill="#b64b19" stroke="white"/>'}
 });
 $('threshold').textContent=fmt(count)+' pasangan terbesar mencakup sedikitnya 80% nilai prioritas.';
 $('curve').innerHTML='<svg viewBox="0 0 800 172" role="img" aria-label="Persentase kumulatif nilai prioritas dari pasangan terbesar sampai terkecil" style="width:100%;max-height:230px;display:block;font-size:12px;fill:#476276"><path d="M40 16H760 M40 81H760 M40 146H760" stroke="#dce6e8"/><text x="0" y="20">100%</text><text x="7" y="85">50%</text><text x="14" y="149">0%</text><polygon points="'+points.join(' ')+' 760,146" fill="#ccece5" opacity=".8"/><path d="M40 42H760" stroke="#679188" stroke-dasharray="4 4"/><polyline points="'+points.join(' ')+'" stroke="#087c72" stroke-width="2.5" fill="none"/>'+mark+'<text x="40" y="165">0</text><text x="400" y="165" text-anchor="middle">Jumlah pasangan yang ditinjau</text><text x="760" y="165" text-anchor="end">'+fmt(pool.length)+'</text></svg>'
}
function reach(){
 let n=Math.min(pool.length,cap),v=sum(pool.slice(0,n),'PrioritasRp');curve(n);
 $('rangeText').textContent=fmt(n)+' dari '+fmt(pool.length)+' pasangan';
 $('reach').textContent=n?money(v)+' atau '+pct(v,sum(pool,'PrioritasRp'))+' dari nilai prioritas.':'Belum ada prioritas untuk ditinjau.';
 $('progress').style.width=(100*v/(sum(pool,'PrioritasRp')||1))+'%';$('top').disabled=!n
}
function table(top=false){
 page=0;let mode=$('mode').value,q=$('find').value.trim().toLowerCase();
 list=top?pool.slice(0,cap):subset.filter(r=>(mode==='Semua tindakan'||(mode==='Bandingkan antarplant'?r.PlantPembanding:r.Tindakan===mode))&&(r.Material+' '+r.Nama).toLowerCase().includes(q));
 $('plan').textContent=(top?'Pilihan teratas sesuai kapasitas. ':'')+modes[mode];draw()
}
function draw(){
 $('rows').innerHTML=list.slice(page*20,page*20+20).map(r=>'<tr><td>'+esc(r.Material)+'<small title="'+esc(r.Nama)+'">'+esc(r.Nama)+'</small></td><td>'+esc(r.Plant)+'<small>'+esc(r.Site)+'</small></td><td>'+esc(r.Pola)+'</td><td>'+fmt(r.Nilai)+'</td><td><em>'+fmt(r.PrioritasRp)+'</em></td><td>'+(r.Lama==null?'Cek umur':fmt(r.Lama))+'</td><td>'+r.Qty.toLocaleString('id-ID')+' '+esc(r.Unit)+'</td><td>'+(data.warning&&!r.BarisGI?'n/a':r.NetKeluar.toLocaleString('id-ID'))+'</td><td>'+r.BarisGI+'</td><td>'+esc(r.PlantPembanding||'Tidak ada')+'</td><td>'+esc(r.Tindakan)+'</td></tr>').join('');
 $('prev').disabled=page===0;$('next').disabled=(page+1)*20>=list.length;$('download').disabled=!list.length;
 $('total').textContent=fmt(list.length)+' pasangan • Saldo '+money(sum(list,'Nilai'))+' • Prioritas '+money(sum(list,'PrioritasRp'))+' • Hal. '+(page+1)+'/'+Math.max(1,Math.ceil(list.length/20));
 document.querySelector('.scroll').scrollTop=0
}
for(let [id,k] of Object.entries(fields)){options(id,['',...new Set(all.map(r=>r[k]).sort())]);$(id).onchange=()=>{if(id==='area')$('plant').value='';render()}}
$('rank').onchange=render;$('mode').onchange=()=>table();$('find').oninput=()=>table();
$('limit').oninput=()=>{cap=+$('limit').value;reach();table()};
$('top').onclick=()=>{$('find').value='';$('mode').value='Evaluasi stok lama';table(true);$('detail').scrollIntoView({behavior:'smooth'})};
$('prev').onclick=()=>{page--;draw()};$('next').onclick=()=>{page++;draw()};
$('reset').onclick=()=>{for(let id of Object.keys(fields))$(id).value='';$('find').value='';$('mode').value='Evaluasi stok lama';$('rank').value='Plant';cap=100;render()};
$('download').onclick=()=>{
 const cell=v=>'"'+(typeof v==='string'&&/^[=+@-]/.test(v)?"'":"")+String(v??'').replaceAll('"','""')+'"';
 let csv=[data.cols.concat(['PosisiStok','AkhirGI','PeriodeMB51']),...list.map(r=>data.cols.map(c=>r[c]).concat([data.cut,data.end,data.post]))].map(row=>row.map(cell).join(';')).join('\r\n');
 const a=document.createElement('a');a.href=URL.createObjectURL(new Blob(['\ufeff'+csv],{type:'text/csv;charset=utf-8'}));a.download='Evaluasi_BIMA.csv';a.click();setTimeout(()=>URL.revokeObjectURL(a.href),1500)
};render()
</script></html>
"""
    return template.replace("__PAYLOAD__",json.dumps(payload,ensure_ascii=False,separators=(",",":")).replace("<",r"\u003c"))


def panel_evaluasi(r, cut):
    if "Evaluasi stok" not in r:
        st.info("Unggah file BIMA dengan Input_GI, Input_MP dan Input_ParamGI untuk evaluasi stok.")
        return
    import streamlit.components.v1 as components
    page = dasbor_evaluasi(r,cut)
    st.download_button("Unduh dasbor interaktif untuk penggunaan internal",page.encode("utf-8"),
                       f"Evaluasi_BIMA_{cut}.html",mime="text/html")
    st.caption("File HTML memuat seluruh data evaluasi. Gunakan CSV di dalam dasbor untuk mengambil hasil filter saja. Rekap plant dan detail lengkap tersedia di menu Unduh.")
    components.html(page,height=1350,scrolling=True)


def panel_pola(r, cut):
    if "FSN" not in r:
        st.info("Untuk menghitung pola pergerakan, unggah file gabungan berisi Input_GI, Input_MP dan Input_ParamGI.")
        return
    p = r["Parameter GI"].iloc[0]
    st.subheader(f"Pemakaian selama {p.Bulan} bulan")
    st.write(f"Periode GI {p.Awal:%d/%m/%Y} sampai {p.Akhir:%d/%m/%Y}. Posisi stok {cut:%d/%m/%Y}.")
    if p.Akhir.date() != cut:
        st.info("Periode GI mengikuti Input_ParamGI. Mengubah tanggal posisi stok tidak menggeser periode GI.")
    for row in r["Kontrol"].itertuples():
        if row.Catatan.startswith(("GI di luar", "Bulan observasi")):
            st.warning(f"{row.Catatan} sebanyak {row.Jumlah}. Periksa cakupan data.")
    df = r["FSN"]
    a, b = st.columns(2)
    plants = a.multiselect("Plant", sorted(df.Plant.unique()))
    q = b.text_input("Cari kode material atau deskripsi").strip()
    if plants:
        df = df[df.Plant.isin(plants)]
    if q:
        df = df[df.Material.str.contains(q, case=False, regex=False) |
                df.Nama.str.contains(q, case=False, regex=False, na=False)]
    st.caption(f"{angka_id(len(df),0)} pasangan material dan plant dengan {angka_id(df.GIAktual.sum(),0)} transaksi GI aktual.")
    for col, label in zip(st.columns(4), POLA):
        n = int(df.Pola.eq(label).sum())
        col.metric(label, angka_id(n,0))
        col.progress(n / max(1, len(df)), text=angka_id(100*n/max(1,len(df)),1)+"%")
    with st.expander("Cara membaca hasil"):
        st.write("Untuk setiap material, plant, dan nomor reservasi, aplikasi menjumlahkan nilai transaksi. Jika hasilnya nol, semua baris dalam kelompok itu dianggap batal. Jika ada saldo, setiap baris 201 dihitung sebagai pemakaian aktual.")
        st.write(f"Frekuensi tahunan = GI aktual × 12 / {p.Bulan}. Interval hari = {p.Bulan*30} / GI aktual. Jika tidak ada GI aktual, interval mengikuti nilai pengganti {p.Bulan*30} hari di Excel. Interval bulan = interval hari / {p.HariPerBulan:g}.")
        st.write(f"Fast memerlukan frekuensi > {p.BatasFast:g} dan interval < {3*p.DasarInterval:g} bulan. Medium berlaku untuk sisanya dengan frekuensi ≥ {p.BatasMedium:g} dan interval ≤ {6*p.DasarInterval:g} bulan. Frekuensi nol masuk Non Moving. Sisanya masuk Slow Moving.")
        st.write("QtyNet dan NilaiNet membalik tanda jumlah transaksi, termasuk pembatalan. NilaiNet dalam rupiah mencerminkan pemakaian selama periode GI.")
    pola = st.multiselect("Tampilkan detail kategori", POLA)
    if pola:
        df = df[df.Pola.isin(pola)]
    st.caption(f"Detail untuk {angka_id(len(df),0)} pasangan. Laporan Excel lengkap tersedia di menu Unduh.")
    if df.empty:
        st.info("Tidak ada pasangan yang cocok dengan filter.")
        return
    view = df[["Material","Plant","Pola","Nama","Site","GIAktual","FrekuensiTahunan","IntervalHari","IntervalBulan","Transaksi","Reversal202","QtyNet","NilaiNet"]]
    st.dataframe(view, hide_index=True, width="stretch", height=430)
    st.download_button("Unduh detail terfilter (CSV)", view.to_csv(index=False).encode("utf-8-sig"),
                       f"FSMN_{p.Akhir:%Y%m%d}.csv", mime="text/csv")


def main():
    st.set_page_config(page_title="BIMA | Monitoring persediaan", layout="wide")
    gaya()
    vis_style()
    desain()
    ss = st.session_state

    def reset():
        for k in ("hasil", "data", "unduh", "pilihan", "nav", "cut", "sim"):
            ss.pop(k, None)
        ss.versi = ss.get("versi", 0) + 1

    ready = "hasil" in ss
    if not ready:
        html(
            '<div class="mast"><strong>BIMA</strong><span>Manajemen persediaan</span><small>'
            + ("Simulasi · " if ss.get("sim") else "")
            + (periode(ss.cut) if ready else "Laporan bulanan · v3.4")
            + "</small></div>"
        )
    if not ready:
        html(
            f'<div class="hero"><div><div class="eyebrow">PERSEDIAAN &nbsp; / &nbsp; PT BIMA</div><div class="judul">Monitoring persediaan</div><div class="teks">Pantau pergerakan stok, umur material, dan capaian penyerapan di setiap area.</div></div><img alt="" src="data:image/svg+xml;base64,{seni()}"></div>'
        )
        a, b = st.columns([1.48, 1], gap="medium")
        with a.container(border=True, key="panel_inputs"):
            st.subheader("Buat laporan")
            cut = st.date_input(
                "Tanggal posisi stok", dt.date(2026, 11, 30), format="DD/MM/YYYY"
            )
            files = st.file_uploader(
                "File Excel", type=["xlsx"], accept_multiple_files=True
            )
            st.caption(
                "Unggah satu file BIMA gabungan. Menu Pola Pergerakan menggunakan Input_GI, Input_MP dan Input_ParamGI. File BIMA lama tetap bisa dipakai untuk laporan stok."
            )
            kompatibel = st.checkbox(
                "Mode kompatibilitas Excel",
                help="Aktifkan jika nama sheet tidak dikenali. Pembacaan dapat memerlukan waktu lebih lama.",
            )
            load = st.button(
                "Proses laporan",
                type="primary",
                width="stretch",
                disabled=not files,
                icon=":material/analytics:",
            )
        with b.container(border=True, key="panel_demo"):
            st.subheader("Coba dengan data contoh")
            st.write(
                "Lihat dashboard November 2026 dengan data fiktif sebelum mengunggah file perusahaan."
            )
            demo = st.button(
                "Buka simulasi", icon=":material/play_circle:", width="stretch"
            )
            st.divider()
            st.markdown("**Template dan panduan**")
            if st.checkbox("Siapkan template Excel"):

                @st.cache_data(show_spinner=False)
                def template():
                    return ekspor(kosong(), True), ekspor(contoh(), True)

                t, u = template()
                st.download_button("Template kosong", t, "Template_input.xlsx")
                st.download_button("Contoh pengisian", u, "Simulasi_November.xlsx")
            with st.expander("Lihat sumber dan kolom"):
                for name, (sheet, _, _, cols) in S.items():
                    st.markdown(f"**Input_{name}** · {sheet}")
                    st.caption(cols)
        st.caption(
            "Simpan hasil sebelum menutup halaman. Gunakan server yang disetujui perusahaan untuk data internal."
        )
        if load or demo:
            try:
                with st.status("Membaca sumber data", expanded=True) as status:
                    cut = dt.date(2026, 11, 30) if demo else cut
                    data = contoh() if demo else baca(files, st.write, kompatibel)
                    status.update(label="Menghitung saldo dan mencocokkan transaksi")
                    result = hitung(data, cut)
                    ss.update(data=data, hasil=result, cut=cut, sim=demo)
                    status.update(
                        label="Laporan siap", state="complete", expanded=False
                    )
                st.rerun()
            except Exception as e:
                st.error(f"{e}")
        return
    r = ss.hasil
    cut = ss.cut
    last = r["Mutasi bulanan"].iloc[-1]
    ops = {
        "Ringkasan": ["Mutasi bulanan", "Dashboard", "Mingguan sumber", "Minimum"],
        "Visualisasi 3D": [],
        "Evaluasi Stok": [],
        "Pivot Persediaan": [],
        "Pola Pergerakan": [],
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
        "Nonpenyelenggara": [
            "Non area",
            "Non site",
            "Non umur",
            "Non detail",
            "Rencana",
        ],
        "Pemeriksaan": ["Kontrol", "Selisih stok", "Kontrol umur", "Sumber"],
        "Edit data": [],
        "Unduh": [],
    }
    icons = dict(
        zip(
            ops,
            "space_dashboard view_in_ar insights pivot_table_chart timeline swap_vert history track_changes inventory_2 fact_check edit_note download".split(),
        )
    )
    with st.sidebar:
        html(
            '<div class="brand"><svg viewBox="0 0 40 40"><path fill="#60dac7" d="M2 11L20 1L38 11L20 21Z"/><path fill="#24a69b" d="M2 15L18 24V40L2 31Z"/><path fill="#d4fbf1" d="M38 15L22 24V40L38 31Z"/></svg><div>BIMA<small>Manajemen persediaan</small></div></div>'
        )
        nav = st.radio(
            "Menu laporan",
            list(ops),
            format_func=lambda x: f":material/{icons[x]}:  {x}",
            key="nav",
            label_visibility="collapsed",
        )
        st.divider()
        with st.popover("Ganti data", icon=":material/swap_horiz:", width="stretch"):
            st.write("Unduh perubahan yang ingin disimpan sebelum membuka sesi baru.")
            st.button("Mulai sesi baru", on_click=reset)
    judul = {
        "Ringkasan": "Ringkasan persediaan",
        "Umur": "Umur persediaan",
        "Penyerapan": "Penyerapan stok lama",
        "Nonpenyelenggara": "Stok nonpenyelenggara",
        "Pemeriksaan": "Pemeriksaan data",
    }.get(nav, nav)
    status = "SIMULASI" if ss.get("sim") else "PT BIMA"
    html(
        f'<div class="kicker">{status} &nbsp; / &nbsp; {periode(cut).upper()}</div><div class="title3">{judul}</div>'
    )
    if any(r["Kontrol"].Catatan.str.startswith("Sumber kosong")):
        st.warning(
            "Sumber belum lengkap. Periksa data yang kosong di menu Pemeriksaan."
        )
    if abs(last.Akhir - r["Inventory"].Nilai.sum()) > 1:
        st.error("Saldo mutasi dan MB5B berbeda. Periksa periode dan saldo awal.")
    if cut.day != calendar.monthrange(cut.year, cut.month)[1]:
        st.warning("Posisi stok belum mencapai akhir bulan.")
    lama = r["Umur"].loc[r["Umur"].Umur == ">1 tahun", "Jumlah"].sum()
    rasio = lama / r["Umur"].Jumlah.sum() if r["Umur"].Jumlah.sum() else 0
    ra = r["Kinerja area"]
    target = ra.Target.sum()
    kartu = [
        (
            "Saldo akhir",
            last.Akhir,
            f"{angka_id(last.Perubahan * 100)}% dari awal bulan",
        ),
        ("Stok di atas 1 tahun", lama, f"{angka_id(rasio * 100)}% dari nilai stok"),
        (
            "Penyerapan stok lama",
            ra.Realisasi.sum(),
            (
                f"{angka_id(ra.Realisasi.sum() / target * 100, 1)}% dari target"
                if target
                else "Target belum tersedia"
            ),
        ),
        ("Nonpenyelenggara", r["Non area"].Jumlah.sum(), "Saldo akhir periode"),
    ]
    if nav == "Visualisasi 3D":
        tampil_3d(r["Inventory"],cut,r)
        return
    if nav == "Evaluasi Stok":
        panel_evaluasi(r, cut)
        return
    if nav == "Pola Pergerakan":
        panel_pola(r, cut)
        return
    if nav == "Pivot Persediaan":
        pivot(r["Inventory"], cut)
        return
    if nav == "Ringkasan":
        html(
            '<div class="statgrid">'
            + "".join(
                f'<div title="{rupiah(v)}" class="stat"><div class="lab">{l}</div><b>{singkat(v)}</b><small>{txt}</small></div>'
                for l, v, txt in kartu
            )
            + "</div>"
        )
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
                key=f"edit_{key}_{page}_{ss.get('versi', 0)}",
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
    if nav == "Ringkasan":
        import altair as alt

        a, b = st.columns([1.35, 1], gap="medium")
        with a.container(border=True, key="panel_trend"):
            st.subheader("Pergerakan saldo")
            mode = st.segmented_control(
                "Grafik",
                ["Saldo akhir", "Masuk dan keluar"],
                default="Saldo akhir",
                label_visibility="collapsed",
            )
            mon = r["Mutasi bulanan"].copy()
            skala, unit = (
                (1e9, "miliar") if mon.Akhir.abs().max() >= 1e9 else (1e6, "juta")
            )
            st.caption(f"Nilai bulanan dalam {unit} rupiah")
            mon["Bulan"] = mon.Bulan.map(lambda n: BULAN[int(n) - 1][:3])
            mon["Saldo"] = mon.Akhir / skala
            mon["Nilai"] = mon.Akhir.map(rupiah)
            base = alt.Chart(mon).encode(
                x=alt.X(
                    "Bulan:N",
                    sort=None,
                    title=None,
                    axis=alt.Axis(labelAngle=0, labelOverlap=True),
                ),
                y=alt.Y("Saldo:Q", title=None, scale=alt.Scale(zero=False)),
                tooltip=["Bulan", "Nilai"],
            )
            shade = alt.Gradient(
                gradient="linear",
                stops=[
                    alt.GradientStop(color="#6ad4bd", offset=0),
                    alt.GradientStop(color="#ffffff", offset=1),
                ],
                x1=0,
                x2=0,
                y1=0,
                y2=1,
            )
            lo = mon.Saldo.min() - max(0.12 * (mon.Saldo.max() - mon.Saldo.min()), 0.01)
            mon["Dasar"] = lo
            fill = base.mark_area(color=shade, opacity=0.45).encode(
                y2=alt.Y2("Dasar:Q")
            )
            line = base.mark_line(strokeWidth=3, color="#087d75")
            points = base.mark_point(
                filled=True, size=65, stroke="white", strokeWidth=1.3, color="#076961"
            )
            if mode == "Masuk dan keluar":
                flow = mon.melt(
                    id_vars="Bulan",
                    value_vars=["Masuk", "Keluar"],
                    var_name="Arus",
                    value_name="NilaiRp",
                )
                flow["Nilai"] = flow.NilaiRp.map(rupiah)
                flow["Skala"] = flow.NilaiRp / skala
                plot(
                    alt.Chart(flow)
                    .mark_bar(cornerRadiusTopLeft=3, cornerRadiusTopRight=3)
                    .encode(
                        x=alt.X(
                            "Bulan:N",
                            sort=None,
                            title=None,
                            axis=alt.Axis(labelAngle=0, labelOverlap=True),
                        ),
                        xOffset="Arus:N",
                        y=alt.Y("Skala:Q", title=None),
                        color=alt.Color(
                            "Arus:N",
                            scale=alt.Scale(
                                domain=["Masuk", "Keluar"], range=["#107e77", "#6573c8"]
                            ),
                            legend=alt.Legend(orient="top", title=None),
                        ),
                        tooltip=["Bulan", "Arus", "Nilai"],
                    ),
                    200,
                )
            else:
                plot(fill + line + points, 225)
            st.caption(
                f"{BULAN[cut.month - 1]} · Masuk {singkat(last.Masuk)}   ·   Keluar {singkat(last.Keluar)}"
            )
        with b.container(border=True, key="panel_age"):
            st.subheader("Umur persediaan")
            st.caption("Proporsi nilai stok per kelompok umur")
            st.markdown(
                f"**{angka_id(100 * rasio, 1)}%** dari nilai stok berumur lebih dari satu tahun."
            )
            umur = r["Umur"].set_index("Umur")
            labels = UMUR + (
                ["Belum diketahui"] if "Belum diketahui" in umur.index else []
            )
            with st.container(gap=None):
                for label, warna in zip(
                    labels,
                    ["#147c75", "#349997", "#518bb7", "#657596", "#c27731", "#a7b0b8"],
                ):
                    val = umur.loc[label, "Jumlah"] if label in umur.index else 0
                    bar(
                        label,
                        val,
                        val / umur.Jumlah.sum() if umur.Jumlah.sum() else 0,
                        warna,
                    )
        if abs(last.Masuk - last.Keluar) > 0.005:
            arah = "naik" if last.Masuk > last.Keluar else "turun"
            insight(
                f"Saldo {BULAN[cut.month - 1]} {arah} {singkat(abs(last.Masuk - last.Keluar))} dibanding awal bulan. Stok berumur lebih dari satu tahun menyumbang {angka_id(rasio * 100)}% dari nilai persediaan."
            )
        with st.expander("Bandingkan saldo akhir antartahun"):
            z = r["Dashboard"].pivot_table(
                index="Bulan", columns="Tahun", values="Nilai", aggfunc="sum"
            )
            if not z.empty:
                z.columns = [str(int(c)) for c in z.columns]
                st.line_chart(z)
            else:
                st.caption("Riwayat belum tersedia.")
    elif nav == "Stok dan mutasi":
        pilih = st.selectbox(
            "Wilayah untuk kedua grafik",
            ["Semua area"] + sorted(x for x in r["Inventory"].Area.unique() if x),
            key="wilayahstok",
        )
        inv = r["Inventory"]
        if pilih != "Semua area":
            inv = inv[inv.Area == pilih]
        a, b = dua()
        with a:
            st.subheader("Site dengan nilai stok terbesar")
            st.caption(
                "Lima site teratas dan kontribusinya terhadap nilai stok wilayah terpilih."
            )
            ranking(inv.groupby("Site").Nilai.sum())
        with b:
            st.subheader("Komposisi material")
            st.caption("Nilai stok per kategori dan persentasenya di wilayah terpilih.")
            ranking(inv.groupby("Kategori").Nilai.sum(), 8, "#4773ab")
        with st.expander("Bandingkan nilai masuk dan keluar per bulan"):
            flow = r["Mutasi bulanan"].copy()
            flow.Bulan = flow.Bulan.map(lambda x: BULAN[int(x) - 1][:3])
            st.caption("Seluruh area · Januari sampai periode laporan")
            grouped(flow, "Bulan", {"Masuk": "#07837b", "Keluar": "#5577b0"})
    elif nav == "Umur":
        age = r["Umur site"]
        a, b = dua()
        with a:
            st.subheader("Umur stok per area")
            st.caption(
                "Bagian berwarna lebih gelap menunjukkan proporsi yang lebih besar dalam area yang sama."
            )
            labels = UMUR + (
                ["Belum diketahui"] if "Belum diketahui" in age.Umur.values else []
            )
            z = age.pivot_table(
                index="Area",
                columns="Umur",
                values="Jumlah",
                aggfunc="sum",
                fill_value=0,
            ).reindex(columns=labels, fill_value=0)
            parts = [
                '<div style="overflow:auto"><div style="min-width:440px"><div class="cellscale"><span>Area</span>'
            ]
            parts.extend(
                f'<span style="font-size:12px">{escape(k.replace(" bulan", " bln").replace(" tahun", " th"))}</span>'
                for k in labels
            )
            parts.append("</div>")
            for area, row in z.iterrows():
                parts.append(
                    f'<div class="cellscale"><span style="font-size:13px;font-weight:650">{escape(str(area))}</span>'
                )
                for val in row:
                    p = val / row.sum() if row.sum() else 0
                    bg, fg = (
                        ("#07655f", "white")
                        if p >= 0.4
                        else (
                            ("#137c75", "white")
                            if p >= 0.3
                            else (
                                ("#91d4c8", "#103c42")
                                if p >= 0.2
                                else (
                                    ("#c5e9df", "#164457")
                                    if p >= 0.1
                                    else ("#eef5f6", "#25475c")
                                )
                            )
                        )
                    )
                    text = angka_id(100 * p, 1) + "%" if row.sum() else "–"
                    parts.append(
                        f'<span title="{rupiah(val)}" style="font-size:13px;background:{bg};color:{fg};font-weight:600">{text}</span>'
                    )
                parts.append("</div>")
            html("".join(parts) + "</div></div>")
        with b:
            st.subheader("Stok di atas satu tahun")
            st.caption(
                "Lima site dengan nilai stok lama terbesar dan porsi masing-masing dari total stok lama."
            )
            ranking(
                age[age.Umur == ">1 tahun"].groupby("Site").Jumlah.sum(), 5, "#c47a32"
            )
    elif nav == "Penyerapan":
        a, b = dua()
        with a:
            st.subheader("Target dan realisasi kumulatif")
            grouped(ra, "Area", {"Target": "#92a9c7", "Realisasi": "#087d75"})
        with b:
            st.subheader("Pencapaian per area")
            st.caption(
                "Garis vertikal menandai 100% target. Semua batang memakai skala yang sama."
            )
            mx = max([1.15] + [float(x) * 1.04 for x in ra.Capaian.dropna()])
            for row in ra.itertuples():
                if row.Target <= 0:
                    st.caption(f"{row.Area} · target belum tersedia")
                    continue
                c = "#0e8478" if row.Capaian >= 1 else "#d68b35"
                tag = badge(
                    angka_id(100 * row.Capaian, 1) + "%",
                    "" if row.Capaian >= 1 else "warn",
                )
                html(
                    f'<div class="hbar" style="padding-bottom:0"><div class="row"><b>{escape(str(row.Area))}</b>{tag}</div><div style="position:relative;background:#e7eef3;height:9px;border-radius:6px;margin:9px 0"><div style="height:9px;border-radius:6px;background:{c};width:{max(0, 100 * row.Capaian / mx)}%"></div><i style="position:absolute;left:{100 / mx}%;top:-4px;height:17px;border-left:2px solid #172e45"></i></div></div>'
                )
        perlu = ra[(ra.Target > 0) & (ra.Realisasi < ra.Target)]
        if len(perlu):
            x = (
                perlu.assign(selisih=perlu.Target - perlu.Realisasi)
                .nlargest(1, "selisih")
                .iloc[0]
            )
            insight(
                f"{len(perlu)} area belum mencapai target. Kekurangan terbesar ada di {x.Area}, sebesar {singkat(x.selisih)}.",
                True,
            )
        elif (ra.Target > 0).any():
            insight("Semua area dengan target positif telah mencapai target kumulatif.")
    elif nav == "Nonpenyelenggara":
        z = r["Non area"]
        a, b = dua()
        with a:
            st.subheader("Saldo nonpenyelenggara")
            grouped(
                z.rename(columns={"Awal": "Saldo awal", "Jumlah": "Saldo akhir"}),
                "Area",
                {"Saldo awal": "#9aacc9", "Saldo akhir": "#127e76"},
            )
        with b:
            st.subheader("Umur stok nonpenyelenggara")
            ranking(r["Non umur"].groupby("Umur").Jumlah.sum(), 6, "#5078ac")
        sel = z.Selisih.sum()
        if abs(sel) > 0.01:
            insight(
                f"Selisih pembelian seluruh site terhadap cakupan Excel sebesar {rupiah(sel)}. Lihat kolom Selisih pada tabel Non site.",
                True,
            )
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
            "Saldo mutasi dikurangi MB5B",
            rupiah(last.Akhir - r["Inventory"].Nilai.sum()),
        )
        st.write(
            "Nilai umur dikurangi MB5B",
            rupiah(r["Umur"].Jumlah.sum() - r["Inventory"].Nilai.sum()),
        )
        st.caption(
            "Kontrol umur membandingkan seluruh lokasi dengan cakupan baris 5–66 pada susunan asli November."
        )
    if nav != "Unduh":
        with st.container(border=True, key="panel_detail"):
            detail(r, ops, nav)

    else:
        st.subheader("Unduh laporan Excel")
        pilihan = st.multiselect(
            "Isi laporan Excel",
            list(r),
            default=[
                k for k in r if k not in ["Detail umur", "Transaksi", "Inventory"]
            ],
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
                "Unduh laporan Excel",
                ss.unduh[1],
                f"Persediaan_{cut}.xlsx",
                type="primary",
            )


def detail(r, ops, nav):
    st.subheader("Rincian laporan")
    f1, f2 = st.columns([1, 2])
    n = f1.selectbox("Tabel", [k for k in ops[nav] if k in r])
    search = f2.text_input(
        "Cari dalam tabel",
        placeholder="Kode material, site, PO, atau nama",
        key="cari_" + n,
    )
    v = r[n]
    if n == "Minimum":
        st.info(
            "Sumber dari sheet Minimum Stock atau Input_Minimum. M4 berarti April dan M12 berarti Desember. Cek sel kosong di sumber sebelum menafsirkan angka nol."
        )
        v = v.rename(columns={f"M{i}": BULAN[i - 1] for i in range(4, 13)})
    if "Area" in v:
        area = st.multiselect(
            "Area",
            sorted(v.Area.dropna().unique()),
            placeholder="Semua area",
            format_func=lambda x: x or "Belum dipetakan",
        )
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
    st.caption(
        f"{angka_id(len(v), 0)} baris  ·  Nilai dalam rupiah. Filter berlaku untuk tabel ini. Total mencakup semua halaman hasil filter."
    )
    tampil(v, n)
    if len(v) and st.button("Siapkan CSV tabel terfilter"):
        csv = v.copy()
        for c in csv.select_dtypes(include=["object", "string"]):
            csv[c] = csv[c].astype(str).str.replace(r"^([=+@-])", r"'\1", regex=True)
        st.download_button(
            "Unduh CSV", csv.to_csv(index=False).encode("utf-8-sig"), n + ".csv"
        )


if __name__ == "__main__":
    main()
