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


def hitung(data, cut, archive=None, mulai=None):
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
    site["ITOSemua"]=site.ITO
    site["AkhirITO"]=site.Saldo+site.reindex(columns=["Pembelian","Penjualan","Retur","Transfer Stock"],fill_value=0).sum(axis=1)
    site["ITO"]=(-site.get("Penjualan",pd.Series(0,index=site.index))/((site.Saldo+site.AkhirITO)/2).replace(0,np.nan)).fillna(0)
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
    full=rec.reset_index()
    full["Keterangan"]=np.where(full.BedaQty.abs().gt(1e-6)|full.BedaRp.abs().gt(.01),"Selisih",np.where(full.BedaQty.ne(0)|full.BedaRp.ne(0),"Dalam toleransi","Nol"))
    out["Semua selisih"]=full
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
    return komplit(dict(data,_mulai=mulai or dt.date(yr,m,26)),out,cut.date(),archive)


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



def grafik_3d(inv,cut,r=None,pelabuhan=True):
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
    if pelabuhan:
        template=r"""<!doctype html><html lang="id"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>BIMA | Visualisasi persediaan 3D</title>
<style>
*{box-sizing:border-box}body{margin:0;font:14px/1.45 system-ui,sans-serif;color:#f1f8ff;font-variant-numeric:tabular-nums;background:#eef4f7}
main{max-width:1360px;margin:auto;border-radius:20px;overflow:hidden;background:radial-gradient(ellipse at 17% 35%,#103650 0,transparent 58%),#091e31;box-shadow:0 15px 40px #12334d1a}
header,footer,.flex,.tools,nav,.pair{display:flex;align-items:center;gap:10px}header,footer,.pair{justify-content:space-between}header{padding:21px 24px 15px;flex-wrap:wrap}.logo{display:flex;align-items:center;gap:12px}h1{font-size:22px;letter-spacing:-.6px;font-weight:650;margin:0}small,#note,.sub{color:#b1c8db;font-size:12px}.label{font-size:10px;font-weight:700;letter-spacing:1.65px;color:#76e6d1}.tools{flex-wrap:wrap}button,select{font:inherit;font-size:12px;color:#d6e6f0;background:#13344e;border:1px solid #31516a;border-radius:9px;padding:8px 12px;cursor:pointer}select{max-width:100%;color:white}button:hover,select:hover{border-color:#68dbc7}button:focus-visible,select:focus-visible{outline:2px solid #ffcf88}button:disabled{opacity:.45;cursor:default}nav{flex-wrap:wrap;padding:0 24px 15px;gap:5px;border-bottom:1px solid #ffffff1c}nav button{background:transparent;border-color:transparent;color:#b6cddd;font-weight:600}button[aria-pressed=true]{background:#93f1da;color:#0b3540;border-color:#93f1da}#layout{display:grid;grid-template-columns:minmax(0,1fr) minmax(275px,30%)}#scene{position:relative;min-width:0;padding:18px 12px 0}.stat{padding:0 12px;display:flex;justify-content:space-between;align-items:center;gap:10px}#total{font-size:clamp(21px,2.6vw,31px);font-weight:650;letter-spacing:-.9px}#unit{color:#b8d1df;font-size:12px}canvas{display:block;width:100%;height:325px;touch-action:pan-y;cursor:grab}canvas:active{cursor:grabbing}
aside{min-width:0;border-left:1px solid #ffffff19;background:#03152740;padding:21px 17px}.focus{font-size:16px;font-weight:650;margin-top:7px;overflow-wrap:anywhere}.amount{font-size:clamp(16px,1.6vw,21px);font-weight:650;color:#96f0df;margin:4px 0}.share{font-size:12px;color:#bbcde0;margin-bottom:15px}
#list{max-height:254px;overflow-y:auto;scrollbar-color:#45758b transparent;scrollbar-width:thin}#list button{display:block;width:100%;background:transparent;text-align:left;border:1px solid transparent;padding:8px;color:#c1d5e3}#list button:hover,#list button.active{background:#ffffff0c;border-color:#ffffff30;color:white}.pair span{white-space:nowrap;overflow:hidden;text-overflow:ellipsis;min-width:0}.pair b{font-weight:550;white-space:nowrap}.rail{height:4px;border-radius:3px;margin-top:7px;background:#294058;overflow:hidden}.rail i{display:block;height:100%}footer{border-top:1px solid #ffffff18;padding:14px 23px;flex-wrap:wrap}#note{flex:1;min-width:210px}.flex{gap:6px}.flex button{padding:7px 10px}#pos{font-size:11px;color:#c5d8ed}#pages[hidden]{display:none}#pages{justify-content:center;margin:0 auto 9px}
@media(min-width:1380px){body{padding:24px}}@media(max-width:760px){#layout{grid-template-columns:1fr}header,aside,footer{padding:14px}nav{padding:0 10px 12px;gap:2px}nav button{padding:6px 9px}.tools{gap:6px}#scene{padding:13px 3px 0}aside{border-left:0;border-top:1px solid #ffffff22}canvas{height:270px}#list{max-height:182px}.share{margin-bottom:5px}#unit{font-size:10px}h1{font-size:18px}#note{flex-basis:100%}#total{font-size:21px}}
body{background:#eff5f8;color:#12354e}main{background:white;border:1px solid #d1e1e9;border-radius:16px;max-width:1220px}
header{padding:14px 19px 9px}.label,.amount{color:#007a78}h1{font-size:20px}
button,select,nav button{color:#244761;background:white;border-color:#d4e2e9}button:hover,select:hover{background:#e8f6fa}
nav{padding:6px 16px 12px;border-color:#dce7ec}nav button{border-color:transparent}button[aria-pressed=true]{background:#075978;color:white;border-color:#075978}
#scene{padding:0;background:#e5f4fa;display:flex;flex-direction:column;justify-content:center}
.stat{padding:10px 20px;background:#f2fafc}#total{font-size:23px}
small,#note,.share,#unit,#pos{color:#466375}#unit{max-width:48%;text-align:right}
canvas{height:auto;aspect-ratio:1.73;display:block}aside{background:#fff;border-left:1px solid #dae5ee}
#list{max-height:320px}#list button{color:#193951}#list button.active,#list button:hover{background:#eaf7f9;color:#163c56;border-color:#cce5ef}.rail{background:#e5eef2}
footer{border-color:#dce7ec;padding:11px 18px}#pages{margin:6px auto}
@media(max-width:760px){.stat{padding:10px}#total{font-size:17px}#unit{font-size:10px}aside{padding:12px}#list{max-height:200px}nav{padding:3px 8px 9px}#layout{display:block}header{padding:12px}}
</style></head><body><main>
<header><div class="logo"><svg width="36" height="40" viewBox="0 0 36 40" aria-hidden="true"><path fill="#86efdc" d="M18 1L35 10 18 19 1 10Z"/><path fill="#19b8ac" d="M1 13L16 21V39L1 30Z"/><path fill="#4b9acb" d="M20 21L35 13V30L20 39Z"/></svg><div><div class="label" id="date"></div><h1>Persediaan per area</h1></div></div>
<div class="tools"><select id="filter" aria-label="Filter area"></select><button id="motion">Jeda animasi</button><button id="reset">Atur ulang</button></div></header>
<nav aria-label="Dimensi persediaan"></nav>
<div id="layout"><div id="scene"><div class="stat"><div><small id="totalLabel">Total saldo</small><div id="total"></div></div><div id="unit"></div></div>
<canvas aria-label="Miniatur pelabuhan 3D. Geser untuk memutar. Gunakan daftar untuk memilih nilai." role="img"></canvas>
<div id="pages" class="flex" hidden><button id="prev" aria-label="Sebelumnya">‹</button><span id="pos"></span><button id="next" aria-label="Berikutnya">›</button></div></div>
<aside><div class="label">RINCIAN PILIHAN</div><div class="focus" id="focus"></div><div class="amount" id="amount"></div><div class="share" id="share"></div><div id="list"></div></aside></div>
<footer><div id="note"></div><div class="flex"><button id="flat" aria-pressed="false">Sudut atas</button><button id="replay">Putar ulang</button></div></footer>
</main><script>
const cfg=__DATA__, $=x=>document.getElementById(x), cv=document.querySelector('canvas'),ctx=cv.getContext('2d');
const fmt=(n,k=2)=>n.toLocaleString('id-ID',{maximumFractionDigits:k}),rp=n=>'Rp'+fmt(n), abbr=n=>Math.abs(n)>=1e9?fmt(n/1e9)+' M':Math.abs(n)>=1e6?fmt(n/1e6)+' jt':Math.abs(n)>=1e3?fmt(n/1e3)+' rb':fmt(n);
const colors=['#009f91','#2278ca','#6556c5','#ef8222','#d24061','#1589a6'];
let mode=0,all=[],rows=[],offset=0,selected=0,total=0,w,h,depth=.12,drag=null,flat=false,disabled=matchMedia('(prefers-reduced-motion: reduce)').matches,run=!disabled,start=performance.now(),clock=0,previous=start,frame=0,zone=[],pageSize=6;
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
 $('note').textContent='Pilih zona untuk melihat saldo. Gerak kapal, crane, dan truk hanya ilustrasi. '+v.note;
 $('unit').textContent='Jumlah peti menggambarkan besar nilai relatif, bukan unit fisik. M = miliar · jt = juta';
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
 const t=clock/1000, yaw=flat?0:depth,cs=Math.cos(yaw),sn=Math.sin(yaw),pitch=flat?.67:.5,up=Math.sqrt(1-pitch*pitch);
 const scale=Math.min(w/1070,h/(flat?740:650));
 ctx.save();ctx.clearRect(0,0,w,h);ctx.translate(w/2,h/2);ctx.scale(scale,scale);
 const P=(x,z,y=0)=>[x*cs-z*sn,(x*sn+z*cs)*pitch-y*up+55];
 const face=(pts,c)=>poly(pts.map(p=>P(...p)),c);
 function bar(a,b,c,d=1){ctx.lineWidth=d;line(P(...a),P(...b),c)}
 function base(x,z,y,l,d,c){face([[x-l/2,z-d/2,y],[x+l/2,z-d/2,y],[x+l/2,z+d/2,y],[x-l/2,z+d/2,y]],c)}
 const white='#f8fcff',ink='#173b53',gold='#ff892e',blue='#147793',grey='#809cad';
 function box(x,z,y,l,d,a,c){
  const u=x-l/2,v=x+l/2,r=z-d/2,b=z+d/2,k=y+a,j=sn>0?v:u;
  const side=[[j,r,y],[j,b,y],[j,b,k],[j,r,k]],front=[[u,b,y],[v,b,y],[v,b,k],[u,b,k]];
  face(side,c);face(side,'#0b234751');face(front,c);base(x,z,k,l,d,c);base(x,z,k,l,d,'#ffffff45');
 }
 function dot(x,z,y,r,c){let [a,b]=P(x,z,y);ctx.fillStyle=c;ctx.beginPath();ctx.arc(a,b,r,0,7);ctx.fill()}
 function letter(x,z,y,s,r,c){ctx.save();ctx.translate(...P(x,z,y));ctx.transform(cs,sn*pitch,0,up,0,0);ctx.font='800 '+r+'px Arial';ctx.fillStyle=c;ctx.textAlign='center';ctx.fillText(s,0,0);ctx.restore()}
 function cargo(x,z,y,L,c){
  const D=L*.44,H=L*.45;box(x,z,y,L,D,H,c);
  for(let i=-4;i<=4;i++){let a=x+L*i*.101;bar([a,z+D/2,y+1],[a,z+D/2,y+H-1],'#08243d36',1.5)}
  bar([x-L/2,z+D/2,y+H],[x+L/2,z+D/2,y+H],'#ffffff88',1);
  if(L>37)letter(x,z+D/2,y+H*.37,'BIMA',L*.15,white)
 }
 const sea=ctx.createLinearGradient(0,-300,0,90);sea.addColorStop(0,'#d5f3ff');sea.addColorStop(.65,'#79d4e6');sea.addColorStop(1,'#43b5cd');ctx.fillStyle=sea;ctx.fillRect(-w/scale,-h/scale,2*w/scale,2*h/scale)
 for(let i=0;i<235;i++){let x=(i*193.17+t*9)%1540-770,z=-(i*87.6%890);bar([x,z,0],[x+5+i%34,z,0],'#ffffff6b',i%3+1)}
 function ship(x,z,l,n){
  let bob=Math.sin(t*1.5+n)*2;
  base(x,z+10,-9,l,125,'#1277944d');
  for(let [y,a,c] of [[0,10,'#cb4943'],[10,34,ink]]){
   const hull=(v)=>[[-.49,-.31],[-.43,-.5],[.36,-.5],[.51,0],[.36,.5],[-.43,.5],[-.49,.31]].map(([i,j])=>[x+i*(l+v*.45),z+j*(92+v*.4),v+bob]);
   let A=hull(y),B=hull(y+a);for(let i=0;i<7;i++){let f=[A[i],A[(i+1)%7],B[(i+1)%7],B[i]];face(f,c);if(i!==4)face(f,'#00162f32')}face(B,grey)
  }
  const Y=44+bob;
  letter(x,z+55,Y-23,'B I M A    0'+n,14,white)
  let a=x-l*.38;box(a,z,Y,48,74,55,white);box(a,z,Y+53,59,88,14,ink);box(a,z,Y+67,62,90,5,white);
  for(let i=-2;i<=2;i++)box(a+i*10,z+38,Y+35,6,2,7,blue)
  box(a,z,Y+72,4,4,26,ink);bar([a-10,z,Y+86],[a+10,z,Y+86],ink,2);dot(a,z,Y+98,3,gold);
  for(let j=-1;j<=1;j++)for(let i=0;i<6;i++)for(let k=0;k<2+((i+n)%3===0);k++)
   cargo(x-l*.24+i*l*.103,z+j*26,Y+k*l*.046,l*.1,[blue,'#d9524f','#10a999','#e9a62a','#385f90'][((i+2)*3+j+k+n)%5])
 }
 ship(-237,-267,454,1);ship(252,-267,415,2);
 box(0,220,-32,1420,682,32,'#dbe5eb');base(0,-115,1,1420,9,'#f3b840')
 for(let i=-14;i<=14;i++)base(i*46,-115,2,22,9,ink)
 for(let z of [-93,9]){base(0,z,1,1400,5,grey);base(0,z,2,1400,2,white)}
 for(let z of [-39,340]){
  base(0,z,1,1420,74,'#70889a');for(let k=-13;k<=13;k++)base(k*54,z,2,29,2,'#f9fdff');
  for(let j of [-34,34])base(0,z+j,2,1420,2,'#ffd167')
 }
 function truck(x,z,c){
  base(x,z+4,2,111,28,'#23334948');box(x,z,8,105,25,6,ink);cargo(x-16,z,14,66,c);
  box(x+35,z,14,29,26,28,white);box(x+40,z,26,19,27,11,blue);box(x+35,z,37,29,27,5,white);box(x+49,z,16,5,27,5,gold);
  for(let u of [-43,-28,18,41]){dot(x+u,z+13,8,7,ink);dot(x+u,z+13,8,3,'#bdcbd3')}
 }
 truck((t*82+260)%1440-720,-53,'#f3554e');truck((t*82+990)%1440-720,-53,blue);
 function crane(x,n){
  const phase=(t/10+n*.29)%1,smooth=u=>.5-.5*Math.cos(Math.min(1,Math.max(0,u))*Math.PI);
  const pos=-222+171*(smooth((phase-.12)/.26)-smooth((phase-.62)/.26));
  const high=119+52*smooth(phase/.12)-125*smooth((phase-.38)/.12)+125*smooth((phase-.5)/.12)-52*smooth((phase-.88)/.12);
  for(let j of [-1,1]){
   let X=x+j*48;
   for(let z of [-93,9]){
    base(X+9,z,2,39,19,'#36516633');box(X,z,2,25,17,10,ink);box(X,z,12,20,18,15,gold);
    bar([X,z,26],[X-j*11,-51,189],'#c9501a',13);bar([X,z,26],[X-j*11,-51,189],'#ff9137',9)
   }
   bar([X,-71,93],[X,-15,93],gold,9)
  }
  box(x,-51,182,98,33,16,gold);
  for(let j of [-1,1]){
   box(x+j*18,-114,194,9,290,11,gold);
   bar([x+j*18,-43,204],[x+j*18,-43,273],gold,10);
   for(let z of [-250,-212,25])bar([x+j*18,-43,272],[x+j*18,z,205],ink,1.8)
  }
  box(x,-43,272,49,12,6,white);dot(x,-43,280,3.5,'#ef4a35');box(x,8,198,46,38,30,white);box(x,8,210,47,39,10,blue);
  box(x,pos,186,45,26,10,ink);
  for(let j of [-16,16])bar([x+j,pos,186],[x+j,pos,high+21],ink,1.5);
  box(x,pos,high+20,46,21,5,'#ffc141');cargo(x,pos,high,44,n%2?'#c95249':blue);
  box(x,-32,160,49,5,20,ink);letter(x,-29,166,'QC 0'+n,11,white);
 }
 [-310,0,313].forEach((x,i)=>crane(x,i+1));
 truck((t*76+620)%1400-700,340,'#079b9b');truck((t*76+1310)%1400-700,340,'#dc6944');
 for(let x=-640;x<660;x+=81){
  base(x+6,400,1,33,20,'#aac0c4');box(x,400,1,6,6,24,'#8d7458');dot(x,400,32,18,'#328e82');dot(x-4,396,36,14,'#64c89f');dot(x-8,393,40,8,'#93d9aa')
 }
 const max=Math.max(1,...all.map(a=>Math.abs(a.value))),step=Math.min(355,920/Math.max(1,rows.length)),L=Math.min(63,(step-22)/3.15);
 zone=[];
 rows.forEach((r,i)=>{
  let x=(i-(rows.length-1)/2)*step,c=colors[i],v=Math.abs(r.value),qty=v?Math.max(1,Math.round(27*v/max)):0;
  base(x,166,2,step-10,219,i===selected?c:'#ffffff');base(x,166,3,step-18,211,i===selected?'#d1f5f5':'#c5d4de');
  for(let k=-1;k<=1;k++)base(x+k*(L+3),165,4,L+2,3*L*.5+2,'#b2c4d1')
  for(let j=0;j<3;j++)for(let a=0;a<3;a++)for(let k=0;k<3;k++){
   if(k*9+j*3+a>=qty)continue;
   let X=x+(a-1)*(L+3),Z=173+(j-1)*L*.51;
   if(!k)base(X+4,Z+6,4,L+4,L*.46,'#24436542');
   cargo(X,Z,5+k*L*.46,L,c)
  }
  let [u,b]=P(x,258,9),fs=Math.min(30,step/7,Math.max(16,10/scale)),bw=Math.min(step*.95,scale<.63?230:182),bh=fs*2.85;
  ctx.fillStyle=i===selected?ink:white;ctx.shadowBlur=9;ctx.shadowColor='#06274033';ctx.beginPath();ctx.roundRect(u-bw/2,b-bh/2,bw,bh,10);ctx.fill();ctx.shadowBlur=0;
  ctx.fillStyle=c;ctx.fillRect(u-bw/2+5,b-11,4,22);
  ctx.fillStyle=i===selected?white:ink;ctx.textAlign='center';ctx.font='bold '+fs+'px Arial';let name=r.name;
  while(ctx.measureText(name).width>bw-31&&name.length>2)name=name.slice(0,-1);
  ctx.fillText(name+(name!==r.name?'…':''),u+2,b-3);ctx.font='bold '+(fs-1)+'px Arial';ctx.fillText('Rp'+abbr(r.value),u+2,b+fs);
  zone.push([w/2+u*scale,i,h/2+(b-160)*scale,h/2+(b+bh/2)*scale,step*.49*scale])
 });
 ctx.restore()
}
function loop(t){clock+=Math.min(45,t-previous);previous=t;draw();if(run)frame=requestAnimationFrame(loop)}
function animate(){cancelAnimationFrame(frame);$('flat').textContent=flat?'Sudut awal':'Sudut atas';start=performance.now()-(flat?1300:0);$('motion').textContent=run?'Jeda animasi':'Aktifkan animasi';$('motion').disabled=false;$('flat').setAttribute('aria-pressed',flat);loop(performance.now())}
$('filter').onchange=refresh;$('prev').onclick=()=>{offset-=pageSize;page()};$('next').onclick=()=>{offset+=pageSize;page()};
$('flat').onclick=()=>{flat=!flat;$('flat').textContent=flat?'Sudut awal':'Sudut atas';animate()};$('motion').onclick=()=>{run=!run;animate();start-=1200};
$('replay').onclick=()=>{flat=false;run=true;clock=0;animate()};
$('reset').onclick=()=>{mode=0;$('filter').value='';depth=.12;flat=false;run=!disabled;refresh()};
cv.onpointerdown=e=>{drag={x:e.clientX,y:e.clientY,d:depth,held:true};cv.setPointerCapture(e.pointerId)};
cv.onpointermove=e=>{if(!drag||flat)return;depth=Math.min(.24,Math.max(-.24,drag.d+(e.clientX-drag.x)*.005));draw()};
cv.onpointerup=e=>{if(drag&&Math.abs(e.clientX-drag.x)<6){let r=cv.getBoundingClientRect(),hit=zone.find(([x,i,y1,y2,m])=>Math.abs(e.clientX-r.left-x)<=m&&e.clientY-r.top>=y1&&e.clientY-r.top<=y2);if(hit)choose(hit[1])}drag=null};
cv.onpointercancel=()=>drag=null;
function resize(){w=cv.clientWidth;h=cv.clientHeight;const ratio=Math.min(2,devicePixelRatio||1);cv.width=w*ratio;cv.height=h*ratio;ctx.setTransform(ratio,0,0,ratio,0,0);let cap=w<430?4:6;if(pageSize!==cap){pageSize=cap;offset=0;page()}else draw()}
new ResizeObserver(resize).observe(cv);refresh();resize()
</script></body></html>
"""
    else:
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


def ruang_data(r,cut,menu=None,fs=None,inv=None,scope="Semua area"):
    import json
    import pandas as pd
    pages={}
    def add(menu_key,kind,title,caption,note,records):
        if menu and menu_key!=menu:return
        pages[menu_key]=dict(kind=kind,title=title,caption=caption,note=note,rows=records)
    def row(name,value,*fields,**kw):
        return dict(n=str(name),v=float(value),info=list(fields),**kw)
    def money(v):
        return "Rp"+angka_id(v,2)
    def count(v):
        return angka_id(v,0)
    if not menu or menu=="Ringkasan":
        add("Ringkasan","flow","Arus persediaan bulanan","Saldo akhir mutasi",
            "Pilih bulan untuk melihat nilai masuk dan keluar. Gerakan truk hanya ilustrasi.",
            [row(BULAN[int(x.Bulan)-1],x.Akhir,["Saldo awal",money(x.Awal)],["Masuk",money(x.Masuk)],["Keluar",money(x.Keluar)],["Perubahan",money(x.Akhir-x.Awal)],a=x.Masuk,b=x.Keluar) for x in r["Mutasi bulanan"].itertuples()])
    if not menu or menu=="Stok dan mutasi":
        d=r["Inventory"] if inv is None else inv
        z=d.groupby("Site",dropna=False).Nilai.sum().sort_values(ascending=False)
        add("Stok dan mutasi","site","Stok per lokasi",scope,
            "Tumpukan mewakili nilai saldo relatif terhadap lokasi terbesar. Pilih lokasi untuk melihat kategori.",
            [row(str(k).replace("BIMA Site ",""),v,*[[str(c),money(a)] for c,a in g.groupby("Kategori").Nilai.sum().sort_values(ascending=False).items()],code=", ".join(map(str,g.Plant.unique()))) for k,v in z.items() for g in [d[d.Site==k]]])
    if not menu or menu=="Evaluasi Stok":
        if "Evaluasi plant" in r:
            e=r["Evaluasi plant"].sort_values("PrioritasRp",ascending=False)
            add("Evaluasi Stok","flag","Lokasi prioritas evaluasi","Nilai stok prioritas",
                "Bendera menandai saldo prioritas positif. Tinggi tumpukan mengikuti nilai prioritas. Filter dasbor lanjutan berlaku terpisah.",
                [row(x.Plant,x.PrioritasRp,["Area",x.Area],["Saldo plant",money(x.Saldo)],["Porsi prioritas",angka_id(100*x.PrioritasRp/x.Saldo,2)+"%" if x.Saldo>0 else "Tidak tersedia"],["Pasangan material dan plant",count(x.Pasangan)],code=str(x.Site).replace("BIMA Site ","")) for x in e.itertuples()])
    if not menu or menu=="Pola Pergerakan":
        if "FSN" in r:
            f=r["FSN"] if fs is None else fs
            p=r["Parameter GI"].iloc[0]
            add("Pola Pergerakan","belt","FSN · Pola pergerakan material","Pasangan material dan plant",
                f"GI {p.Awal:%d/%m/%Y} sampai {p.Akhir:%d/%m/%Y}. Kecepatan konveyor menggambarkan kelas F, M, S, N secara ilustratif.",
                [row(k,len(g),["GI aktual",count(g.GIAktual.sum())],["Nilai neto GI",money(g.NilaiNet.sum())],["Jumlah plant",count(g.Plant.nunique())],["Porsi pasangan",angka_id(len(g)*100/max(1,len(f)),2)+"%"]) for k in POLA for g in [f[f.Pola==k]]])
    if not menu or menu=="Umur":
        d=r["Umur site"]
        add("Umur","age","Umur persediaan","Nilai stok per kelompok umur",
            "Tinggi tumpukan menunjukkan nilai relatif. Jam menandai kelompok umur, bukan waktu operasional.",
            [row(x.Umur,x.Jumlah,*[[str(k),money(v)] for k,v in d[d.Umur==x.Umur].groupby("Area").Jumlah.sum().sort_values(ascending=False).items()]) for x in r["Umur"].itertuples()])
    if not menu or menu=="Penyerapan":
        add("Penyerapan","tank","Penyerapan stok lama","Realisasi kumulatif",
            "Tinggi isi menunjukkan persentase realisasi. Garis target menandai 100%. Area tanpa target tidak dihitung persentasenya.",
            [row(x.Area,x.Realisasi,["Target",money(x.Target) if x.Target>0 else "Belum tersedia"],["Selisih dari target",money(x.Realisasi-x.Target) if x.Target>0 else "Tidak tersedia"],["Bulan ini",money(x.BulanIni)],["Stok tersisa",money(x.Jumlah)],a=x.Realisasi/x.Target if x.Target>0 else None) for x in r["Kinerja area"].itertuples()])
    if not menu or menu=="Nonpenyelenggara":
        add("Nonpenyelenggara","pair","Stok nonpenyelenggara","Saldo akhir",
            "Dua palet tiap area membandingkan saldo awal dan akhir. Jumlah peti menggambarkan nilai relatif, bukan kuantitas.",
            [row(x.Area,x.Jumlah,["Saldo awal",money(x.Awal)],["Pembelian Excel",money(x.PembelianExcel)],["Penyerapan Excel",money(x.PenyerapanExcel)],["Pembelian lengkap",money(x.Pembelian)],["Penyerapan lengkap",money(x.Penyerapan)],["Perubahan",money(x.Jumlah-x.Awal)],a=x.Awal) for x in r["Non area"].itertuples()])
    if not menu or menu=="Pemeriksaan":
        d=r["Selisih stok"]
        add("Pemeriksaan","check","Pemeriksaan selisih stok","Selisih kuantitas",
            "Hanya baris pada laporan Selisih stok. Nilai rupiah dan kuantitas diperiksa terpisah. Nol rupiah belum tentu berarti kuantitas sama.",
            [row(x.Material,x.BedaQty,["Plant",x.Plant],["Jenis",x.Jenis],["Kuantitas inventory",angka_id(x.Qty,6)],["Sisa mutasi",angka_id(x.Sisa,6)],["Selisih rupiah",money(x.BedaRp)],a=x.Qty,b=x.Sisa,code=x.Plant) for x in d.itertuples()])
    def extra(key,kind,title,caption,note,rows):
        if key in pages and rows:
            pages[key].setdefault("more",[]).append(dict(kind=kind,title=title,caption=caption,note=note,rows=rows))
    if "Ringkasan" in pages:
        history=r["Dashboard"].groupby(["Tahun","Bulan"]).Nilai.sum()
        for year in sorted(r["Dashboard"].Tahun.dropna().unique(),reverse=True):
            extra("Ringkasan","stock","Saldo bulanan "+str(int(year)),"Saldo riwayat gudang",
                  "Riwayat dari tabel Dashboard. Pilih bulan untuk membandingkan dengan tahun sebelumnya bila tersedia.",
                  [row(BULAN[int(m)-1],v,["Sumber","Dashboard"],["Tahun sebelumnya",money(history[y-1,m]) if (y-1,m) in history else "Tidak tersedia"]) for (y,m),v in history.items() if y==year and 1<=m<=12 and (int(y),int(m))<=(cut.year,cut.month)])
    if "Stok dan mutasi" in pages:
        d=r["Inventory"] if inv is None else inv
        extra("Stok dan mutasi","stock","Komposisi per kategori",scope,"Tiap kelompok peti mewakili nilai satu kategori.",
              [row(k,v,["Kode material",count(d.loc[d.Kategori==k,"Material"].nunique())],["Porsi saldo",angka_id(v*100/d.Nilai.sum(),2)+"%" if d.Nilai.sum() else "Tidak tersedia"],code=str(k).replace("Sparepart ","").replace("Consumable Part ","")) for k,v in d.groupby("Kategori").Nilai.sum().sort_values(ascending=False).items()])
    if "Evaluasi Stok" in pages:
        d=r["Evaluasi stok"]
        for field,label in [("Kategori","kategori"),("Area","area")]:
            extra("Evaluasi Stok","flag","Prioritas per "+label,"Nilai prioritas","Bendera menandai nilai prioritas positif.",
                [row(k,v,["Saldo",money(d.loc[d[field]==k,"Nilai"].sum())],["Pasangan prioritas",count(((d[field]==k)&(d.PrioritasRp>0)).sum())]) for k,v in d.groupby(field).PrioritasRp.sum().sort_values(ascending=False).items()])
    if "Umur" in pages:
        d=r["Umur site"]
        for k,v in d.groupby("Area"):
            vals=v.groupby("Umur").Jumlah.sum()
            extra("Umur","age","Umur stok · "+str(k),"Nilai kelompok umur","Porsi dihitung terhadap nilai stok pada area terpilih.",
                [row(j,vals[j],["Porsi area",angka_id(vals[j]*100/vals.sum(),2)+"%" if vals.sum() else "Tidak tersedia"]) for j in UMUR+["Belum diketahui"] if j in vals])
        z=d[d.Umur==">1 tahun"].groupby(["Site","Plant"]).Jumlah.sum().sort_values(ascending=False)
        extra("Umur","site","Stok di atas satu tahun","Saldo stok lama","Peringkat lokasi berdasarkan nilai yang berumur lebih dari satu tahun.",
            [row(str(k).replace("BIMA Site ",""),v,["Plant",str(p)],code=str(p)) for (k,p),v in z.items()])
    if "Penyerapan" in pages:
        extra("Penyerapan","tank","Penyerapan per lokasi","Nilai realisasi","Garis pada tangki menandai target 100%. Nilai negatif ditampilkan dalam angka.",
              [row(str(x.Site).replace("BIMA Site ",""),x.Realisasi,["Area",x.Area],["Target",money(x.Target)],["Stok tersisa",money(x.Jumlah)],a=x.Realisasi/x.Target if x.Target>0 else None) for x in r["Kinerja site"].sort_values("Realisasi",ascending=False).itertuples()])
    if "Nonpenyelenggara" in pages:
        d=r["Non umur"]
        v=d.groupby("Umur").Jumlah.sum()
        extra("Nonpenyelenggara","age","Umur stok nonpenyelenggara","Nilai kelompok umur","Pilih kelompok umur untuk melihat nilai per area.",
              [row(k,v[k],*[[str(x.Area),money(x.Jumlah)] for x in d[d.Umur==k].itertuples()]) for k in UMUR+["Belum diketahui"] if k in v])
    if "Pemeriksaan" in pages:
        invtotal=r["Inventory"].Nilai.sum()
        extra("Pemeriksaan","balance","Rekonsiliasi nilai rupiah","Selisih terhadap MB5B","Kemiringan menunjukkan arah selisih. Gunakan angka untuk melihat besar selisih, termasuk pecahan rupiah.",
              [row(k,b-invtotal,["Inventory MB5B",money(invtotal)],[k,money(b)],["Selisih",money(b-invtotal)],a=invtotal,b=b) for k,b in [("Saldo akhir mutasi",r["Mutasi bulanan"].Akhir.iloc[-1]),("Laporan umur",r["Umur"].Jumlah.sum())]])
    def vals(df,cols):
        return json.loads(df[cols.split()].to_json(orient="values",double_precision=12,force_ascii=False))
    d=r["Inventory"].copy()
    for c in ["Area","Gudang","Kategori","Material","Nama","Unit","Plant","Subkategori"]:
        d[c]=d[c].fillna("").astype(str).str.strip().replace("", "Belum dipetakan")
    flows=r["Transaksi"].groupby(["Bulan","Area","Site"],as_index=False,dropna=False)[["Masuk","Keluar"]].sum().fillna("")
    periode_gi=""
    if "FSN" in r:
        param=r["Parameter GI"].iloc[0]
        periode_gi=f"{param.Awal:%d/%m/%Y} sampai {param.Akhir:%d/%m/%Y} · {int(param.Bulan)} bulan"
    def series(n,fields):
        cols=fields.split()
        df=r.get(n,pd.DataFrame(columns=cols)).reindex(columns=cols)
        return dict(c=cols,d=json.loads(df.to_json(orient="values",double_precision=15,force_ascii=False)))
    panels={
        "weekly":series("Tren mingguan","Gudang Tahun Bulan Minggu Pekan Saldo PerubahanRp"),
        "minimum":series("Kontrol minimum","Site Bulan Ambang Saldo KekuranganRp Keterangan Gudang Dasar"),
        "turn":series("Perputaran site","Area Site Saldo AkhirITO Rerata Pengeluaran ITO ITOSemua Catatan"),
        "diff":series("Non site","Area Site Pembelian PembelianExcel Penyerapan PenyerapanExcel Selisih Jumlah"),
        "audit":series("Validasi","Sumber Referensi Indikator Acuan Web Beda Hasil"),
        "qc":series("Semua selisih","Material Plant Jenis Qty Sisa BedaQty Nilai BedaRp Keterangan Baris KolomK"),
        "plan":series("Monitor rencana","Site Material Unit Sisa Rencana30 JatuhTempo Pakai SelisihQty Keterangan CapaianPct Mulai Sampai"),
        "buy":series("Pengadaan","Pengadaan Dasar Jumlah"),
        "movement":series("Mutasi site","Area Site Masuk Keluar Pembelian Penjualan Retur Transfer_Stock Lainnya Akhir"),
    }
    panels["movement"]=dict(c=["Area","Site","Masuk","Keluar","Pembelian","Penjualan","Retur","Transfer","Lainnya","Akhir"],d=json.loads(r["Mutasi site"].reindex(columns=["Area","Site","Masuk","Keluar","Pembelian","Penjualan","Retur","Transfer Stock","Lainnya","Akhir"],fill_value=0).to_json(orient="values",force_ascii=False)))
    for key,level,keys in [("ser","area","Area"),("sites","site","Area Site")]:
        panels[key]=series("Tren serap "+level,keys+" Bulan Saldo RealisasiBulan Realisasi Target SaldoAkhir CapaianPct Skor Mutasi")
        panels["non" if key=="ser" else "ns"]=series("Histori non "+level,keys+" Bulan Awal PembelianExcel PenyerapanExcel Jumlah")
    payload=dict(date=cut.strftime("%d.%m.%Y"),pages=pages,plus=panels,periodeGI=periode_gi,
        inv=vals(d,"Area Gudang Kategori Nilai Material Nama Qty Unit Plant Subkategori"),
        mov=vals(flows,"Bulan Area Site Masuk Keluar"),
        absorb=vals(r["Kinerja site"],"Area Site Realisasi Target"),
        non=vals(r["Non site"],"Area Site Jumlah Awal"),
        gi=vals(r["FSN"],"Material Plant Pola GIAktual Nama FrekuensiTahunan IntervalBulan") if "FSN" in r else [])
    template=r"""<!doctype html><html lang="id"><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>BIMA | Ruang persediaan</title>
<style>
*{box-sizing:border-box}body{margin:0;background:#eef4f8;color:#0d334c;font:14px/1.45 system-ui,sans-serif;font-variant-numeric:tabular-nums}
main{max-width:1380px;margin:auto;background:white;border:1px solid #d6e4ea;border-radius:18px;overflow:hidden}
header,nav,.tools,.bar,footer{display:flex;align-items:center;gap:8px;flex-wrap:wrap}header,footer,.bar{justify-content:space-between;padding:15px 20px}
header{background:#0c344d;color:white}h1,h2,p{margin:0}h1{font-size:22px;letter-spacing:-.6px}h2{font-size:19px;line-height:1.25;overflow-wrap:anywhere}label,.tag{font-weight:750;font-size:11px;color:#6ee5cf;letter-spacing:1.4px}
button,select{font:inherit;font-weight:600;font-size:13px;border:1px solid #d3e3ec;border-radius:9px;padding:8px 12px;background:white;color:#164561;cursor:pointer;max-width:100%}header button{background:#21495f;border-color:#487087;color:white}
button:hover,button.on{color:#005f5a;border-color:#0c9986;background:#e6fbf6}nav{padding:12px 15px;border-bottom:1px solid #d7e6ef}nav button{border-color:transparent;padding:7px 10px}nav button.on{background:#086e75;color:white}
.grid{display:grid;grid-template-columns:minmax(0,1fr) 300px}#stage{min-width:0;background:linear-gradient(135deg,#f3fbff,#d4eaf4);position:relative;display:flex;flex-direction:column;justify-content:center}
canvas{width:100%;height:400px;touch-action:pan-y;cursor:grab;display:block}canvas:active{cursor:grabbing}
aside{border-left:1px solid #e2ebf1;padding:19px;overflow:auto;max-height:490px}small,footer,p,#caption{color:#537082;font-size:12px}aside .tag{color:#008179;display:block;margin:3px 0 7px}#value{display:block;font-size:clamp(17px,1.65vw,23px);font-weight:760;color:#04766f;letter-spacing:-.65px;margin:4px 0 12px;overflow-wrap:anywhere}
#details>div{padding:9px 0;border-top:1px solid #dfeaf0;display:grid;gap:2px}#details b{font-size:15px;overflow-wrap:anywhere}
.bar{padding:9px 14px;background:#ffffffab;gap:5px}.bar button{padding:7px 12px}select{min-width:0;flex:1;max-width:72%}footer{border-top:1px solid #d8e8f1;gap:7px}footer p{max-width:760px;flex:1;min-width:240px}#hint{color:#335876;font-size:12px;text-align:center;padding:7px}
[hidden]{display:none!important}button:disabled{opacity:.4;cursor:default}
body{background:#f1f6fa}main{max-width:1450px}header{padding:14px 20px}header label{color:#79e6ce}h1{font-size:21px}
#trail{display:flex;gap:6px;align-items:center;padding:10px 15px;min-height:53px;border-bottom:1px solid #d6e6ec;overflow:auto;white-space:nowrap}
#trail button{padding:6px 10px;border-color:transparent;background:#edf5f8;color:#11586f}
#trail span{color:#527083;font-size:13px}
.grid{grid-template-columns:minmax(0,1fr) minmax(278px,29%)}#stage{background:radial-gradient(ellipse at center,#f7fbfe,#d8edf7);overflow:hidden;min-height:385px}
#art{width:100%;overflow:auto}#art svg{display:block;width:100%;max-height:430px;min-width:520px;font-family:Arial,sans-serif}
#art .click{cursor:pointer}#art .click:hover .plate,#art .click:focus .plate{stroke:#0b3859;stroke-width:3}#art text{pointer-events:none}#art [data-level]:hover{filter:brightness(1.15)}
aside{padding:15px;max-height:454px;scrollbar-width:thin}#head{margin:4px 0 10px}#head p{margin-top:6px}#head strong{font-size:20px;color:#047771;display:block}
#cards{display:grid;gap:5px}#cards button,#links button{display:grid;align-content:center;gap:2px;text-align:left;border:1px solid #dbe7ec;background:#fff;position:relative;padding:8px 23px 8px 11px;overflow-wrap:anywhere}
#cards button:after,#links button:after{content:"›";position:absolute;right:10px;top:calc(50% - 13px);font-size:18px;color:#178d85}
#cards button:hover,#links button:hover{background:#ecfbf8;border-color:#49b5a5;transform:translateY(-1px)}#cards b{font-size:15px}#cards button:first-child{background:#e9f8f5}
#links{display:grid;grid-template-columns:repeat(auto-fit,minmax(152px,1fr));padding:12px;gap:8px;background:#f4f8fb;border-top:1px solid #d9e7ee}#links:empty{display:none}#links button{padding:11px 20px 11px 13px;border-top:3px solid var(--accent)}#links b{font-size:16px;color:#153a54}
#filter{padding:8px 10px;width:100%;border:1px solid #bed5df;border-radius:9px;margin:0 0 10px;font:inherit}#hint{padding:9px 13px}canvas{cursor:pointer;height:396px}footer{padding:9px 15px}#period{max-width:170px}
#sheet{padding:10px 15px;overflow:auto;max-height:330px}table{width:100%;border-collapse:collapse;font-size:13px}td,th{text-align:left;padding:9px;border-bottom:1px solid #dfebf1}th{position:sticky;top:0;background:#edf6fa}td:last-child{text-align:right;white-space:nowrap}tbody tr{cursor:pointer}tbody tr:hover{background:#e5f5f2}#sheet button{padding:5px}
dialog{max-width:min(92vw,495px);width:100%;border:none;border-radius:17px;color:#15394f;padding:24px;box-shadow:0 15px 90px #1235}dialog::backdrop{background:#092f496b;backdrop-filter:blur(4px)}dialog div{padding:9px 0;border-bottom:1px solid #d6e6ed;display:flex;justify-content:space-between;gap:20px;overflow-wrap:anywhere}dialog button{margin-top:16px}dialog b{text-align:right}#art.paused *{animation-play-state:paused!important}
#art .fork{animation:drive 11s ease-in-out infinite alternate}#art .lift{animation:lift 5s ease-in-out infinite alternate}@keyframes drive{to{transform:translateX(610px)}}@keyframes lift{to{transform:translateY(-23px)}}.pulse{animation:glow 2s infinite alternate}@keyframes glow{to{opacity:.08}}
@media(max-width:760px){header{padding:12px}header .tools{gap:4px;width:100%}header button,#period{font-size:11px;padding:7px 8px}#period{max-width:110px}.grid{display:block}canvas{height:clamp(225px,54vw,350px)}#stage{min-height:0}aside{max-height:350px;padding:10px}#links{grid-template-columns:1fr 1fr;padding:8px;gap:5px}#links b{font-size:14px}#cards{grid-template-columns:repeat(2,minmax(0,1fr))}#cards b{font-size:13px}#head strong{font-size:16px}#art svg{min-width:0}#trail{padding:6px}h1{font-size:18px}}
#fsn{background:#f5fafc;border-bottom:1px solid #cfe2ec;padding:13px 16px;display:grid;align-items:center;grid-template-columns:1.35fr repeat(4,1fr);gap:10px}
#fsn button{display:grid;text-align:left;gap:4px;padding:9px 12px;border:1px solid #d8e5ed;position:relative;color:#163b51;transition:background .2s}
#fsn button:hover,#fsn button:focus-visible,#fsn button.active{background:#e5f5f6;border-color:var(--c,#0e827e)}
#fsn button:after{content:"›";position:absolute;right:9px;top:9px;color:#09776e;font-size:17px}
#fsn button small{font-size:12px;font-weight:650;padding-right:10px;color:#36566a}
#fsn b{font-size:19px;line-height:1.2}#fsn b span{font-size:12px;color:#557581;font-weight:550;margin-left:7px}
#fsn i{display:block;background:#e5edf3;border-radius:4px;height:5px;overflow:hidden}#fsn i em{display:block;background:var(--c);height:5px}
#fsn .lead{font-size:15px;font-weight:750;color:#075d68}#fsn p{font-size:11px;line-height:1.5;margin-top:3px}
#fsn .missing{grid-column:1/-1;width:100%;display:block;padding:11px 22px}#fsn .missing b{font-size:15px}
@media(max-width:1010px){#fsn{grid-template-columns:repeat(4,1fr)}#fsn .intro{grid-column:1/-1}#fsn .intro p{display:inline;margin-left:8px}}
@media(max-width:680px){#fsn{grid-template-columns:1fr 1fr;gap:5px;padding:9px}#fsn .intro p{display:block;margin:0}#fsn button{padding:6px 8px}#fsn button small{font-size:11px}#fsn b{font-size:16px}#fsn b span{font-size:11px}}
.siteTop{display:flex;align-items:center;justify-content:space-between;padding:10px 14px;color:#10415b}
.siteTop button{background:white;border:1px solid #c3dbe6;color:#106975;font-size:12px;padding:6px 10px}
.siteBoard{display:grid;grid-template-columns:repeat(auto-fit,minmax(min(143px,100%),1fr));padding:0 12px 10px;gap:7px}
.siteBoard button{white-space:normal;display:grid;grid-template-columns:44px 1fr;align-items:center;position:relative;text-align:left;overflow:hidden;gap:2px 6px;background:#ffffffed;color:#153d52;border:1px solid #cde1eb;padding:8px 6px;font-size:12px;line-height:1.25;overflow-wrap:anywhere}
.siteBoard button[aria-pressed=true],.siteBoard button:hover{background:#e3faf6;border-color:#00897e;box-shadow:inset 0 0 0 1px #00897e}
.siteBoard button span:first-child{grid-row:1/3}
#art .siteBoard svg{min-width:0;width:44px}
.siteBoard b{font-size:13px;color:#066d69}
.siteBoard i{height:3px;position:absolute;bottom:0;left:0}
</style><main>
<header><div><label id="date"></label><h1></h1></div><div class="tools"><select id="period" aria-label="Bulan laporan"></select><button id="motion">Jeda animasi</button><button id="angle">Tampak depan</button><button id="home">Ke awal</button></div></header>
<div id="trail"></div><section id="scene"><div id="fsn" hidden></div><div class="grid"><div id="stage"><canvas aria-label="Pilih gambar atau gunakan angka di panel rincian"></canvas><div id="art" hidden></div><p id="hint"></p></div>
<aside><div id="head"></div><input type="search" id="filter" aria-label="Cari rincian"><div id="cards"></div></aside></div>
<div id="links"></div><div id="sheet" hidden></div><footer><p id="note"></p><small>M = miliar · jt = juta</small></footer></section></main>
<dialog id="modal"></dialog><script>
const data=__STATE__, $=id=>document.getElementById(id),cv=document.querySelector('canvas'),ctx=cv.getContext('2d'),pages=Object.keys(data.pages),fmt=(v,k=2)=>v.toLocaleString('id-ID',{maximumFractionDigits:k}),rp=v=>'Rp'+v.toLocaleString('id-ID',{minimumFractionDigits:2,maximumFractionDigits:2}),abbr=v=>Math.abs(v)>=1e9?fmt(v/1e9)+' M':Math.abs(v)>=1e6?fmt(v/1e6)+' jt':Math.abs(v)>=1e3?fmt(v/1e3)+' rb':fmt(v);
const q=x=>document.querySelector(x),D=data.inv,short=v=>'Rp'+abbr(v),esc=x=>String(x??'').replace(/[&<>"']/g,c=>'&#'+c.charCodeAt(0)+';');
const colors=['#068f8a','#367ccd','#8e63c9','#db7530','#cf4860','#1686a9'];
let view,rows=[],kind,idx=0,w=0,h=0,flat=false,depth=.23,run=!matchMedia('(prefers-reduced-motion: reduce)').matches,clock=0,frame,prev=0,hits=[],drag=null;
function poly(p,c){ctx.beginPath();p.forEach(([x,y],i)=>i?ctx.lineTo(x,y):ctx.moveTo(x,y));ctx.closePath();ctx.fillStyle=c;ctx.fill()}
function line(a,b,c){ctx.beginPath();ctx.moveTo(...a);ctx.lineTo(...b);ctx.strokeStyle=c;ctx.stroke()}
function draw(){
 if(cv.hidden||!w||!h)return;
 const t=clock/1000, yaw=flat?0:depth+.046*Math.sin(clock*.0008),cs=Math.cos(yaw),sn=Math.sin(yaw),pitch=flat?.17:.41,up=Math.sqrt(1-pitch*pitch);
 const scale=Math.min(w/1070,h/525);
 ctx.save();ctx.clearRect(0,0,w,h);ctx.translate(w/2,h/2);ctx.scale(scale,scale);
 const P=(x,z,y=0)=>[x*cs-z*sn,(x*sn+z*cs)*pitch-y*up+65];
 const face=(pts,c)=>poly(pts.map(p=>P(...p)),c);
 function bar(a,b,c,d=1){ctx.lineWidth=d;line(P(...a),P(...b),c)}
 function base(x,z,y,l,d,c){face([[x-l/2,z-d/2,y],[x+l/2,z-d/2,y],[x+l/2,z+d/2,y],[x-l/2,z+d/2,y]],c)}
 const white='#f8fcff',ink='#173b53',gold='#ff892e',blue='#147793',grey='#809cad';
 function box(x,z,y,l,d,a,c){
  const u=x-l/2,v=x+l/2,r=z-d/2,b=z+d/2,k=y+a,j=sn>0?v:u;
  const side=[[j,r,y],[j,b,y],[j,b,k],[j,r,k]],front=[[u,b,y],[v,b,y],[v,b,k],[u,b,k]];
  face(side,c);face(side,'#0b234751');face(front,c);base(x,z,k,l,d,c);base(x,z,k,l,d,'#ffffff45');
 }
 function dot(x,z,y,r,c){let [a,b]=P(x,z,y);ctx.fillStyle=c;ctx.beginPath();ctx.arc(a,b,r,0,7);ctx.fill()}
 function letter(x,z,y,s,r,c){ctx.save();ctx.translate(...P(x,z,y));ctx.transform(cs,sn*pitch,0,up,0,0);ctx.font='800 '+r+'px Arial';ctx.fillStyle=c;ctx.textAlign='center';ctx.fillText(s,0,0);ctx.restore()}
 hits=[];
 function target(x,z,y,id,bw,bh){
  const [a,b]=P(x,z,y);hits.push({x:w/2+a*scale,y:h/2+b*scale,id,dx:bw*scale/2,dy:bh*scale/2})
 }
 function label(x,z,y,a,b,on=false,id=-1,max=210){
  const [u,v]=P(x,z,y),fs=Math.min(29,Math.max(18,12/scale)),bw=Math.min(max,fs*11.3),bh=fs*2.85;
  ctx.save();ctx.translate(u,v);ctx.shadowColor='#143c5925';ctx.shadowBlur=8;ctx.shadowOffsetY=4;ctx.fillStyle=on?ink:white;
  ctx.beginPath();ctx.roundRect(-bw/2,-bh/2,bw,bh,12);ctx.fill();ctx.shadowBlur=ctx.shadowOffsetY=0;
  ctx.textAlign='center';ctx.fillStyle=on?'#97f4de':blue;ctx.font='bold '+fs+'px Arial';ctx.fillText(a,0,-4,bw-14);
  ctx.fillStyle=on?white:ink;ctx.font='bold '+(fs+2)+'px Arial';ctx.fillText(b,0,fs+1,bw-14);ctx.restore();
  if(id>=0)hits.unshift({x:w/2+u*scale,y:h/2+v*scale,id,dx:max*.5*scale,dy:bh*.6*scale})
 }
 function crate(x,z,y,L,c){
  box(x,z,y,L,L*.75,L*.78,c);box(x,z+L*.382,y,L*.19,1,L*.78,'#fff0c580');base(x,z,y+L*.79,L*.19,L*.75,'#ffe3b8');box(x-L*.28,z+L*.39,y+L*.38,L*.23,1,L*.18,white)
 }
 function pallet(x,z,width){box(x,z,1,width,99,12,'#9e6840');for(let j=-1;j<=1;j++)box(x+j*width*.38,z,11,width*.2,94,7,'#d89d55');box(x,z,18,width,100,6,'#e5b36f')}
 function stack(x,z,width,V,max,c){
  pallet(x,z,width);
  let count=V>0?Math.max(1,Math.round(V/max*12)):0,L=Math.min(45,width/3.25);
  for(let j=0;j<count;j++)crate(x+(j%3-1)*(L+1.6),z,24+Math.floor(j/3)*(L*.8),L,c)
 }
 function plate(x,z,y,L,D,c){base(x+12,z+11,y,L+7,D+6,'#1e40591c');box(x,z,y,L,D,10,c)}
 const R=rows[idx],cap=w<540?3:5,offset=Math.floor(idx/cap)*cap,sub=rows.slice(offset,offset+cap),step=Math.min(332,910/Math.max(1,sub.length));
 const peak=rows.reduce((m,r)=>Math.max(m,r.v,kind==='pair'?r.a:0),1);
 const pc=Math.max(1.15,...(kind==='tank'?rows.map(r=>r.a||0):[]));
 
 if(!R){ctx.fillStyle=ink;ctx.font='bold 24px Arial';ctx.textAlign='center';ctx.fillText(kind==='check'?'Tidak ada baris selisih pada laporan':'Tidak ada data untuk pilihan ini',0,0);ctx.restore();return}
 box(0,0,-29,961,475,26,'#b3cdda');base(0,0,-2,963,475,'#f0f6f8');
 for(let x=-450;x<=450;x+=75)base(x,0,-1,1,460,'#d7e6ec');
 for(let z=-200;z<=200;z+=50)base(0,z,-1,950,1,'#d7e6ec');
 for(let x of [-440,440])for(let z of [-201,199]){box(x,z,0,14,14,24,gold);box(x,z,13,15,15,5,white)}
 if(kind==='flow'){
  box(0,-103,0,415,205,155,'#bdd1dd');box(0,-103,152,435,221,16,ink);
  for(let j=-1;j<=1;j++){let x=j*128;box(x,-2,0,112,5,106,ink);
   for(let k=0;k<5;k++)box(x,2,83+k*5,110,5,4,grey);
   for(let k=-1;k<=1;k++)crate(x+30*k,6,2,28,j===0?gold:'#139a9a');
  }
  box(0,3,114,270,5,34,blue);letter(0,7,123,'BIMA   /   '+R.n.toUpperCase(),20,white);
  for(let x of [-300,300]){box(x,-115,1,13,13,150,grey);box(x,-115,151,62,21,9,ink);dot(x,-103,154,5,'#ffba54')}
  base(0,125,0,955,102,'#657f91');for(let i=-430;i<=440;i+=59)base(i,125,1,32,3,white);
  function truck(x,z,c,d){
   target(x,z,36,d==='MASUK'?101:102,174,98);base(x,z,1,162,48,'#18324b40');box(x,z,12,153,45,10,ink);box(x-24,z,22,106,46,53,c);letter(x-24,z+24,43,d,16,white);
   box(x+53,z,22,45,43,49,white);box(x+59,z,42,35,44,20,blue);box(x+74,z,27,7,46,7,gold);
   for(let off of [-61,-34,24,59]){dot(x+off,z+24,14,11,ink);dot(x+off,z+24,14,5,'#b2cddd')}
  }
  if(R.a>0)truck(-385+(t*44)%260,91,'#038f88','MASUK');
  if(R.b>0)truck(92+(t*44)%285,151,'#cf692b','KELUAR');
  label(-317,-113,188,'Masuk','Rp'+abbr(R.a),false,101);label(312,-113,188,'Keluar','Rp'+abbr(R.b),false,102);
  label(0,239,18,'Saldo akhir','Rp'+abbr(R.v),true,103);target(0,-90,80,103,465,205)
 }else if(['check','balance'].includes(kind)){
  const diff=kind==="balance"?Math.round(R.v*100)/100:R.b-R.a,top=Math.max(Math.abs(R.a),Math.abs(R.b),1),ang=diff===0?0:Math.sign(diff)*.12;
  box(0,0,0,132,130,24,ink);box(0,0,20,28,27,148,blue);
  bar([-270,0,165+270*ang],[270,0,165-270*ang],ink,15);dot(0,14,165,17,gold);
  for(let j of [-1,1]){
   let X=j*269,Y=165-j*270*ang,c=j===-1?'#3588c5':'#069d8a',val=j===-1?R.a:R.b;
   for(let k of [-1,1])bar([X,0,Y],[X+k*95,0,Y-106],grey,4);
   box(X,0,Y-119,196,109,14,c);
   if(val!==0){for(let k=0;k<Math.max(1,Math.round(3*Math.abs(val)/top));k++)crate(X+(k-1)*44,13,Y-105,41,'#d49756')}
   label(X,136,3,j===-1?'Inventory':kind==='balance'?R.n:'Sisa mutasi',kind==='balance'?'Rp'+abbr(val):fmt(val,6),false,idx,245)
  }
  label(0,-75,237,kind==='balance'?'Selisih rupiah':'Selisih kuantitas',kind==='balance'?rp(R.v):fmt(R.v,6),true,idx,256);target(0,0,76,idx,855,218)
 }else{
 sub.forEach((r,j)=>{
  const i=j+offset,x=(j-(sub.length-1)/2)*step,W=Math.min(206,step*.79),selected=i===idx,c=kind==='age'?['#159688','#258ab6','#e4a444','#e9733c','#bd4851'][i%5]:colors[i%6];
  plate(x,-10,0,W+6,240,selected?'#7dd3c6':'#c9dce5');
  let title=r.n,value=state.mode==='gi'?fmt(r.v)+' pasang':'Rp'+abbr(r.v);
  if(kind==='tank'){
   const rad=Math.min(69,W*.39),el=(y,col)=>{let [a,b]=P(x,0,y);ctx.fillStyle=col;ctx.beginPath();ctx.ellipse(a,b,rad,rad*pitch,0,0,7);ctx.fill()};
   const body=(lo,hi,col)=>{const [a,b]=P(x,0,hi);ctx.fillStyle=col;ctx.fillRect(a-rad,b,2*rad,(hi-lo)*up);el(lo,col);el(hi,col)};
   const col=r.a>=1?'#0a9e8e':'#e39435';
   body(14,235,'#bcd4e1');body(15,231,'#e4f2fa');
   if(r.a>0){let fill=16+206*r.a/pc;body(16,fill,col);el(fill,r.a>=1?'#5fdfc8':'#ffc46e')}
   let [a,b]=P(x,0,16+206/pc);ctx.strokeStyle=ink;ctx.lineWidth=3;ctx.setLineDash([7,4]);ctx.beginPath();ctx.ellipse(a,b,rad+2,(rad+1)*pitch,0,0,Math.PI);ctx.stroke();ctx.setLineDash([]);
   ctx.fillStyle='#ffffff55';ctx.fillRect(a-rad*.72,P(x,0,220)[1],rad*.21,198*up);
   el(236,'#87a8bc');el(239,white);el(241,'#c3dfe8');
   value=r.a==null?'Tanpa target':fmt(r.a*100)+'%'
  }else if(kind==='belt'){
   const rate=r.v?({F:1.15,M:.58,S:.21,N:0}[r.n[0]]||0):0;
   for(let z of [-137,91])for(let a of [-1,1])box(x+a*W*.31,z,8,14,14,61,ink);
   box(x,-22,63,W*.83,276,21,ink);
   for(let z=-151;z<=111;z+=19)box(x,z,85,W*.81,9,5,grey);
   if(r.v)for(let j=0;j<3;j++)crate(x,-114+j*85+(t*rate*85)%85,91,52,c);
   box(x,118,61,W*.83,8,27,c);letter(x,123,67,r.n[0],21,white);
   title=r.n[0]+' · '+r.n.split('(')[1]?.split(' ')[0];value=fmt(r.v)+' pasang'
  }else if(kind==='pair'){
   const m=W*.46;for(let k of [-1,1]){
    let X=x+k*m*.55,v=k<0?r.a:r.v,C=k<0?'#7d9bbb':c;
    pallet(X,0,m);
    for(let a=0;a<Math.max(0,(v>0?Math.max(1,Math.round(5*v/peak)):0));a++)crate(X,0,26+a*34,42,C)
    box(X,64,15,m,7,26,ink);letter(X,68,21,k<0?'Awal':'Akhir',15,white);
   }
  }else{
   if(kind==='site'||kind==='flag'){
    box(x,-109,10,W,87,93,'#a4bfce');box(x,-109,101,W+10,99,10,blue);box(x,-65,18,W*.7,4,66,ink);
    if(kind==='flag'&&r.v>0){box(x,-88,111,5,5,105,ink);face([[x,-88,216],[x+57,-88,205+4*Math.sin(t*3)],[x,-88,182]],'#ed5c37')}
    if(kind==='site')title=r.code||r.n;
   }else if(kind==="age"){
    let Y=202;dot(x,-87,Y,38,ink);dot(x,-87,Y,32,white);
    for(let k=0;k<12;k++)dot(x+26*Math.sin(k*.524),-87,Y+26*Math.cos(k*.524),2,grey)
    bar([x,-87,Y],[x,-87,Y+21],ink,4);
    bar([x,-87,Y],[x+20*Math.sin((i+1)*1.15),-87,Y+20*Math.cos((i+1)*1.15)],c,5);dot(x,-87,Y,4,c);
   }
   if(kind==="stock"&&r.code)title=r.code; stack(x,23,W*.93,r.v,peak,c);
  }
  if(title.length>15)title=title.slice(0,14)+'…';label(x,193,12,title,value,selected,i,step*.91);target(x,0,90,i,step*.87,238);
 });
 }
 ctx.restore()
}
function resize(){w=cv.clientWidth;h=cv.clientHeight;let dpi=Math.min(devicePixelRatio||1,2);cv.width=w*dpi;cv.height=h*dpi;ctx.setTransform(dpi,0,0,dpi,0,0);draw()}
function play(t){if(!run||cv.hidden)return;if(t-prev>32){clock+=Math.min(100,t-prev);prev=t;draw()}frame=requestAnimationFrame(play)}
function controls(){cancelAnimationFrame(frame);$('motion').textContent=run?'Jeda animasi':'Mulai animasi';$('angle').textContent=flat?'Sudut 3D':'Tampak depan';prev=performance.now();draw();if(run)frame=requestAnimationFrame(play)}
const sum=d=>d.reduce((s,r)=>s+r[3],0),distinct=(d,i)=>new Set(d.map(r=>r[i])).size;
function groups(d,i){let m=new Map;for(let r of d){if(!m.has(r[i]))m.set(r[i],[]);m.get(r[i]).push(r)}return [...m].map(([k,v])=>({k,d:v,s:sum(v)})).sort((a,b)=>b.s-a.s)}
const palette=['#098b86','#2572bf','#715ac5','#dc7026','#b34775','#33728e'],areas=groups(D,0).sort((a,b)=>a.k.localeCompare(b.k)),ac=k=>palette[Math.max(0,Number(k.match(/(\d+)$/)?.[1]||1)-1)%6];

const artFn=(()=>{
const svg=(s,H=510)=>'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1000 '+H+'" class="enter">'+s+'</svg>';
const txt=(x,y,t,size=17,c='#193b51',bold=700)=>'<text x="'+x+'" y="'+y+'" text-anchor="middle" font-weight="'+bold+'" font-size="'+size+'" fill="'+c+'">'+esc(t)+'</text>';
const rect=(x,y,w,h,c,r=0)=>'<rect x="'+x+'" y="'+y+'" width="'+w+'" height="'+h+'" rx="'+r+'" fill="'+c+'"/>';
function mapView(){
 let path='M571.3,412.1 572.3,412.5 570.6,412.8 571.3,412.1ZM601.0,414.2 607.7,408.7 607.1,411.6 608.3,412.1 608.2,413.6 604.9,414.8 604.2,416.3 596.8,418.4 596.3,415.6 601.0,414.2ZM573.9,411.4 579.9,408.8 580.0,410.2 577.6,412.0 573.9,411.4ZM533.5,396.0 521.9,394.4 518.8,390.5 523.4,387.7 532.6,386.8 536.0,387.7 539.2,385.8 541.9,389.2 544.6,389.8 545.4,392.9 549.6,392.8 556.8,401.0 554.2,404.1 550.9,404.7 549.0,406.2 543.1,404.4 539.3,399.7 533.5,396.0ZM607.8,403.5 610.1,403.7 607.9,404.6 608.3,406.7 606.4,406.8 607.8,403.5ZM188.1,308.1 187.8,309.5 185.7,310.0 182.0,306.7 183.4,305.6 188.1,308.1ZM235.7,314.8 236.8,316.4 235.4,315.0 235.7,314.8ZM795.7,310.5 795.5,313.6 794.9,312.1 795.7,310.5ZM786.4,310.3 786.9,310.7 787.6,310.7 786.8,311.5 786.4,310.3ZM614.7,309.5 616.3,311.9 613.8,309.5 614.7,309.5ZM581.3,304.3 580.9,309.0 579.4,309.4 576.1,305.2 577.6,302.9 577.1,302.0 579.5,301.4 581.3,304.3ZM779.2,306.9 780.3,306.6 779.3,307.8 779.2,306.9ZM610.8,304.9 612.5,305.3 612.4,307.5 611.2,307.0 610.8,304.9ZM245.3,330.6 244.1,333.5 243.5,331.7 242.4,332.6 243.8,331.0 245.3,330.6ZM827.1,325.1 828.5,325.6 826.8,326.6 824.1,323.9 823.2,323.9 823.7,322.7 822.8,323.2 822.5,320.7 825.4,321.2 824.7,322.6 827.1,325.1ZM740.3,326.6 740.1,326.1 740.5,326.4 740.3,326.6ZM826.2,314.3 829.1,310.7 830.1,311.0 829.9,308.7 832.6,308.9 833.9,310.7 832.7,311.8 835.2,313.4 834.1,316.7 835.3,317.8 834.0,318.1 834.7,319.4 833.1,318.7 832.0,319.0 835.4,321.8 833.8,323.8 835.2,323.2 834.0,326.4 831.1,327.1 825.8,323.1 825.8,321.1 827.4,320.5 826.0,320.3 825.8,318.4 827.6,315.9 824.0,314.2 826.2,314.3ZM824.3,315.2 824.4,316.3 823.6,316.5 823.4,315.4 824.3,315.2ZM348.4,317.0 349.3,316.8 348.8,317.6 348.4,317.0ZM619.6,317.4 621.2,320.5 619.4,318.7 619.6,317.4ZM394.0,314.5 394.6,316.6 392.1,316.9 391.7,315.9 394.0,314.5ZM796.0,315.7 795.5,318.5 793.8,318.6 792.4,312.1 794.0,311.9 796.0,315.7ZM796.8,319.9 802.4,305.9 803.5,305.9 802.3,311.9 799.5,314.6 799.1,317.2 796.8,319.9ZM457.0,294.8 457.2,295.6 455.5,296.3 457.0,294.8ZM806.5,282.2 812.6,286.0 807.8,284.1 806.5,282.2ZM591.3,310.1 596.3,304.2 595.2,304.1 596.1,300.9 595.1,300.7 596.5,299.0 598.2,289.5 601.7,287.8 601.4,288.8 604.0,291.8 604.4,296.3 603.0,294.4 602.1,295.3 601.0,294.8 599.0,303.8 600.9,302.7 604.3,306.0 602.9,307.7 599.6,307.9 597.5,309.2 597.2,310.2 598.4,310.5 595.8,313.8 594.7,312.5 593.1,313.6 591.3,310.1ZM586.0,307.7 586.7,302.5 588.1,301.2 586.5,296.8 587.3,295.3 594.2,292.3 595.6,298.8 592.1,303.2 593.2,305.9 592.1,308.3 590.9,308.6 590.2,305.7 589.4,307.9 588.3,307.5 588.4,306.2 587.5,307.7 586.0,307.7ZM774.7,293.9 775.1,294.7 774.7,295.3 774.7,293.9ZM735.2,290.5 735.6,290.5 735.4,290.8 735.2,290.5ZM738.5,290.6 738.7,291.3 737.2,291.1 738.5,290.6ZM773.2,290.7 772.7,288.6 773.6,290.5 773.2,290.7ZM684.7,276.4 684.8,278.2 682.7,277.4 683.6,276.2 684.7,276.4ZM767.3,282.4 767.8,283.1 765.7,281.3 767.3,282.4ZM604.1,279.9 604.8,282.4 603.4,284.4 601.7,284.7 599.0,280.9 600.6,279.5 604.1,279.9ZM764.2,279.6 765.0,280.2 764.8,280.9 764.2,279.6ZM768.9,280.7 768.0,280.9 767.4,279.2 768.3,279.2 768.9,280.7ZM793.3,268.2 794.1,270.4 792.4,268.5 793.3,268.2ZM714.9,273.2 716.2,273.5 715.2,274.0 714.9,273.2ZM706.6,270.2 706.7,272.5 705.0,272.3 704.7,274.4 701.9,275.5 704.1,272.8 698.7,275.3 698.2,274.1 699.7,272.4 706.6,270.2ZM603.5,271.5 602.4,272.6 601.2,271.4 602.8,270.8 603.5,271.5ZM710.6,270.7 711.3,271.8 707.9,272.9 708.5,270.5 710.6,270.7ZM714.4,270.5 714.6,272.3 713.4,271.4 712.7,272.5 711.2,269.9 714.4,270.5ZM586.4,270.2 587.1,271.1 585.9,271.6 585.8,270.8 586.4,270.2ZM468.0,267.9 468.7,268.2 467.7,272.8 466.5,270.7 468.0,267.9ZM588.3,267.7 589.3,268.8 588.7,269.7 588.3,267.7ZM691.3,265.1 692.9,267.1 689.6,265.9 691.3,265.1ZM629.0,383.6 632.1,383.1 638.4,379.2 638.7,381.5 641.7,379.7 643.2,381.2 643.0,383.7 639.2,384.2 641.2,389.7 639.4,393.2 629.0,402.9 622.4,403.5 620.7,405.5 616.0,407.5 609.4,407.3 610.3,404.3 615.3,401.5 611.5,400.7 611.7,398.9 613.2,397.4 613.5,392.6 619.8,387.0 622.4,388.5 624.2,387.6 625.2,390.0 626.2,389.8 629.0,383.6ZM915.7,363.2 917.9,368.1 911.0,366.9 913.5,363.8 915.7,363.2ZM908.2,367.9 892.8,368.5 895.1,361.7 900.6,352.2 904.9,349.1 914.3,347.2 916.1,347.5 918.5,350.6 921.5,351.5 919.9,354.4 919.5,356.8 917.8,358.0 918.1,361.5 913.2,363.4 908.2,367.9ZM316.4,353.6 320.9,355.6 315.9,354.0 316.4,353.6ZM555.8,345.6 561.3,346.1 559.9,346.7 555.8,345.6ZM779.6,343.8 779.3,345.1 777.6,343.3 774.6,342.8 778.4,342.1 779.6,343.8ZM402.6,344.6 394.5,343.2 393.9,340.8 396.8,338.2 401.3,337.6 418.5,337.3 422.5,339.6 418.2,341.0 417.5,342.6 412.2,342.6 410.3,345.0 403.3,344.4 402.4,342.8 402.6,344.6ZM723.0,339.8 722.3,339.5 722.9,339.2 723.0,339.8ZM426.4,341.0 427.8,343.6 425.4,341.6 426.4,341.0ZM430.8,342.4 432.4,343.3 429.9,343.1 430.8,342.4ZM457.8,342.1 457.9,343.3 456.8,343.9 454.9,343.0 455.6,342.3 457.6,343.2 457.8,342.1ZM714.0,342.2 712.8,344.4 710.6,342.6 712.4,341.3 714.0,342.2ZM552.4,340.0 555.4,342.6 553.4,343.0 551.1,341.5 552.3,341.4 552.4,340.0ZM405.8,368.7 408.2,369.7 405.6,369.8 405.8,368.7ZM451.0,373.3 452.5,375.4 451.8,376.1 449.4,374.6 451.0,373.3ZM533.9,373.3 535.8,372.5 534.2,373.9 534.0,376.0 532.3,375.6 533.2,373.7 532.7,371.9 533.9,373.3ZM439.1,369.7 432.1,367.7 429.4,364.4 429.0,361.9 437.2,363.9 440.5,363.5 444.3,361.2 450.0,363.5 454.3,367.5 452.1,370.0 446.5,372.5 444.2,374.6 444.7,376.4 443.6,377.0 441.9,376.7 443.6,374.9 443.1,373.2 439.1,369.7ZM468.1,379.1 461.5,377.9 461.4,377.1 460.4,378.2 456.6,375.8 457.0,374.5 461.8,374.7 461.0,368.3 467.5,364.0 474.1,366.3 474.9,367.8 473.6,371.1 470.0,376.1 470.2,377.2 471.8,377.3 471.3,377.9 468.9,378.4 469.4,376.8 468.5,376.7 468.1,379.1ZM736.4,356.4 737.2,358.7 735.5,361.1 733.9,360.8 731.7,358.0 732.6,355.9 736.4,356.4ZM684.3,360.5 684.5,362.2 683.0,361.9 683.2,360.7 684.3,360.5ZM704.3,364.0 703.6,365.7 701.7,365.1 704.3,364.0ZM720.6,364.1 720.1,365.3 716.7,364.0 717.8,363.6 720.6,364.1ZM760.8,361.7 763.6,362.5 755.3,367.0 758.3,364.3 758.5,362.7 760.8,361.7ZM693.7,363.1 695.4,364.3 692.1,364.1 693.7,363.1ZM695.2,362.3 702.5,363.2 700.5,365.2 696.9,364.1 695.2,362.3ZM587.2,368.7 588.2,368.9 588.2,369.7 587.5,370.0 587.2,368.7ZM602.9,368.5 603.3,369.5 600.1,370.2 598.6,372.1 597.7,371.7 600.0,369.0 602.9,368.5ZM508.3,377.1 508.3,371.7 507.9,373.5 503.2,377.4 500.5,377.0 497.8,378.7 494.5,378.2 487.8,381.1 483.8,380.5 481.4,382.0 476.1,380.7 474.6,379.3 474.7,377.5 476.5,376.0 475.0,373.3 476.8,370.2 479.7,369.9 483.9,367.2 488.7,369.6 488.9,368.2 491.2,368.1 491.8,370.3 492.5,368.8 492.8,370.8 494.9,371.4 496.1,374.4 499.4,375.0 501.4,373.1 505.6,372.8 504.7,371.0 504.2,371.5 501.1,369.0 499.4,369.2 494.2,364.8 494.8,363.0 498.4,361.7 503.0,362.7 506.2,367.4 509.3,365.0 512.9,365.8 513.9,367.4 513.3,370.9 515.1,366.5 519.5,366.0 521.0,369.4 521.0,372.9 522.6,372.7 523.3,371.2 524.1,372.2 523.0,374.8 519.4,375.0 518.0,373.8 514.0,375.0 518.5,375.9 518.6,376.9 514.3,376.0 509.3,377.3 508.3,377.1ZM531.2,370.4 531.4,371.8 529.1,371.9 529.4,374.8 527.6,374.8 528.3,368.9 531.2,370.4ZM576.7,377.2 573.8,377.0 572.9,378.1 571.6,376.4 567.9,375.9 566.8,378.4 563.3,377.9 561.0,378.9 558.5,378.5 556.7,376.3 555.0,377.4 551.6,375.8 545.6,376.6 542.9,375.4 538.1,377.4 536.3,375.3 536.1,371.9 537.3,368.3 539.8,368.9 540.5,367.7 541.9,368.0 544.3,365.9 548.4,364.5 549.1,365.5 551.9,365.6 551.9,364.7 554.9,366.6 559.5,366.7 570.0,372.0 572.2,370.8 572.5,369.3 573.6,370.2 577.9,369.9 580.4,368.5 580.8,370.3 585.8,372.7 589.5,371.9 589.7,369.7 592.0,367.9 597.6,365.7 598.8,363.9 594.8,364.6 595.9,362.2 597.5,361.4 599.6,362.9 600.5,366.4 598.1,367.3 597.9,369.2 596.1,368.8 597.0,371.0 596.1,372.2 589.0,374.7 582.3,374.6 576.7,377.2ZM493.3,363.0 493.9,363.7 490.5,367.6 489.7,363.7 493.3,363.0ZM629.5,362.7 631.4,362.6 632.1,364.1 641.7,363.2 642.7,366.8 627.4,369.2 626.7,368.3 628.2,366.1 631.0,364.6 627.8,365.3 629.5,362.7ZM626.2,364.4 626.0,366.4 623.0,370.8 621.2,371.0 620.4,368.6 618.1,369.1 620.5,366.3 622.2,367.7 625.2,363.6 626.2,364.4ZM573.5,366.2 574.9,366.2 574.2,367.1 573.5,366.2ZM607.4,366.3 611.4,365.0 610.3,366.7 611.4,367.5 613.0,364.4 614.0,365.0 616.1,363.6 618.8,364.9 615.8,365.9 613.8,368.7 613.1,368.1 611.4,369.4 611.7,371.3 610.0,370.4 608.4,371.8 604.8,371.0 609.7,367.0 607.4,366.3ZM607.0,365.4 605.8,368.1 600.4,367.8 603.1,364.9 607.0,365.4ZM521.7,362.6 522.7,363.8 521.0,365.2 520.4,363.8 521.7,362.6ZM765.3,345.9 765.5,347.4 764.3,347.1 765.3,345.9ZM762.1,352.6 761.8,353.8 759.4,354.0 760.0,353.1 762.1,352.6ZM741.3,355.3 741.6,355.7 740.5,355.5 741.3,355.3ZM656.3,357.0 659.6,353.2 666.6,353.9 672.5,351.2 674.4,353.4 676.3,353.4 676.8,354.8 672.4,355.6 669.3,359.3 661.1,357.7 655.8,360.3 656.3,357.0ZM689.4,350.6 689.6,351.8 687.2,353.1 687.5,350.1 689.4,350.6ZM740.0,354.1 739.9,355.0 739.7,354.1 740.0,354.1ZM575.6,346.9 576.7,347.8 575.2,348.3 575.1,347.6 575.6,346.9ZM733.9,351.6 733.2,350.7 734.3,351.2 733.9,351.6ZM757.2,349.7 759.7,351.0 756.8,350.6 757.2,349.7ZM763.5,348.1 761.6,350.1 759.8,349.5 760.4,348.3 763.5,348.1ZM361.2,365.1 349.5,362.2 338.1,356.8 328.5,355.5 327.4,354.3 322.0,353.7 320.3,354.7 318.0,353.8 317.5,352.2 313.5,354.4 310.8,353.8 309.1,356.4 306.5,356.3 297.3,354.9 288.2,349.9 270.5,348.2 268.0,347.6 267.5,346.2 270.8,341.1 270.2,339.3 265.8,339.7 260.2,336.4 245.5,337.0 244.3,335.4 247.3,333.3 249.8,336.2 252.4,332.6 252.9,329.6 254.2,330.7 255.6,330.2 257.3,322.2 260.4,317.9 261.7,317.7 263.5,320.3 266.0,318.9 269.4,320.7 273.3,320.2 275.9,322.1 279.8,321.6 280.9,318.3 283.4,319.6 287.1,319.5 289.4,322.9 293.6,324.8 297.7,323.7 301.9,326.5 303.9,325.7 303.7,324.6 307.2,324.9 307.4,326.8 310.8,329.7 312.1,335.2 318.5,336.9 320.4,335.8 327.0,337.5 329.9,336.0 338.8,338.5 343.6,337.1 347.6,339.5 351.4,336.7 353.4,330.0 355.6,328.7 360.2,328.4 362.9,333.8 367.3,334.2 369.9,332.5 374.3,335.4 379.5,335.7 382.1,338.2 388.7,337.4 390.9,338.4 391.7,337.4 391.7,339.8 393.3,341.1 392.3,341.8 393.7,343.5 392.1,343.9 394.0,345.1 395.4,344.0 396.5,345.3 395.2,350.6 402.7,354.6 406.5,355.7 410.6,354.0 415.7,354.5 420.9,352.2 422.8,354.0 425.2,354.0 428.9,355.9 427.5,370.4 428.1,368.9 428.9,372.1 431.8,373.3 432.5,374.8 431.1,375.6 427.3,374.8 427.7,373.3 426.1,372.2 419.6,372.4 419.3,371.2 416.5,371.1 416.1,370.0 414.5,370.6 404.8,365.6 400.5,366.1 398.1,368.1 396.7,367.5 393.5,368.9 379.4,365.6 375.8,365.1 373.9,367.4 368.5,365.4 363.2,365.6 362.1,364.1 361.2,365.1ZM761.8,357.8 763.2,356.2 762.5,353.8 765.0,354.1 763.6,353.0 764.8,349.8 769.1,346.7 770.7,343.1 774.1,342.6 774.9,343.9 772.9,345.1 774.2,348.4 772.9,352.0 767.8,356.9 766.7,360.0 766.0,360.5 765.7,358.7 764.6,360.1 762.3,360.0 761.8,357.8ZM912.4,334.6 915.7,336.6 914.3,337.3 912.4,334.6ZM449.2,336.9 451.1,338.8 447.6,338.2 447.0,338.8 448.0,339.5 446.3,339.0 445.9,340.2 445.5,338.8 444.3,338.6 445.5,336.7 449.2,336.9ZM730.2,335.4 729.7,334.6 730.6,334.5 730.2,335.4ZM834.1,331.8 834.8,332.6 833.4,335.5 832.6,334.2 834.1,331.8ZM771.9,333.6 772.5,334.2 771.0,336.0 770.7,334.8 771.9,333.6ZM822.4,328.4 822.5,323.4 825.9,326.0 826.6,327.8 829.1,328.9 830.4,331.7 829.4,333.2 828.0,333.1 828.7,333.6 827.2,336.4 823.7,338.4 821.1,335.3 822.2,329.2 824.2,330.1 822.4,328.4ZM836.8,325.8 837.8,326.3 836.5,329.5 835.9,328.0 836.8,325.8ZM834.6,330.1 833.5,331.3 832.5,329.7 833.7,329.2 834.6,330.1ZM832.2,328.4 830.8,330.6 829.3,328.5 826.9,327.2 828.9,325.7 832.2,328.4ZM549.6,315.3 551.2,321.3 549.6,329.5 548.6,323.7 549.6,315.3ZM72.3,157.6 73.4,158.0 72.5,158.6 72.3,157.6ZM84.5,174.4 81.3,171.7 85.2,171.5 87.0,169.1 89.7,170.5 93.9,176.3 98.1,179.1 98.8,180.3 96.5,188.7 93.6,188.0 92.3,183.5 89.6,181.1 87.8,181.0 84.5,174.4ZM83.0,158.8 82.0,159.7 81.4,158.3 82.4,157.7 83.0,158.8ZM703.9,152.7 703.1,154.3 702.6,152.8 703.2,151.9 703.9,152.7ZM695.0,155.1 696.3,155.3 695.6,155.8 695.0,155.1ZM682.5,104.9 682.9,105.0 682.7,105.2 682.5,104.9ZM46.8,82.1 47.7,83.9 46.8,84.4 44.3,81.8 45.7,82.9 46.8,82.1ZM42.8,86.7 43.1,88.1 42.2,87.6 42.8,86.7ZM42.3,85.8 41.2,86.9 41.2,85.4 40.3,85.1 41.2,84.9 42.3,85.8ZM300.1,104.6 299.9,106.2 298.7,106.2 300.1,104.6ZM671.8,88.9 672.1,88.7 671.9,89.0 671.8,88.9ZM57.7,143.1 62.1,145.0 62.1,146.9 63.2,146.4 67.5,150.5 68.5,149.8 69.6,152.7 66.7,152.9 61.3,148.4 55.8,146.9 54.0,143.4 55.6,143.1 55.8,141.1 58.2,141.9 57.7,143.1ZM648.9,144.1 648.4,147.3 647.9,147.4 647.2,144.9 648.9,144.1ZM264.5,143.7 264.8,145.3 264.1,143.6 264.5,143.7ZM85.6,155.4 86.4,159.4 84.1,156.5 82.1,155.7 85.6,155.4ZM322.2,149.4 320.5,150.3 319.4,149.1 319.9,148.8 322.2,149.4ZM511.5,154.1 513.1,156.4 511.6,155.3 511.1,153.8 512.7,154.6 511.5,154.1ZM648.6,152.2 649.1,153.3 647.4,153.0 647.4,152.5 648.6,152.2ZM674.9,122.9 676.2,123.5 677.1,124.8 676.2,125.4 674.9,122.9ZM496.9,124.0 495.7,123.6 494.6,122.6 496.1,122.9 496.9,124.0ZM653.1,130.6 652.3,132.1 650.1,130.7 650.4,128.5 648.4,126.6 648.8,125.3 650.7,126.3 653.1,130.6ZM315.5,142.1 318.0,140.3 316.8,143.1 315.5,142.1ZM254.8,140.2 257.1,140.3 256.2,141.9 254.3,143.1 253.8,138.8 254.8,140.2ZM265.7,136.4 265.7,138.3 264.2,137.4 264.2,135.5 265.7,136.4ZM295.5,139.5 296.2,140.3 294.9,140.3 295.5,139.5ZM264.6,134.8 265.9,132.8 265.6,135.4 264.6,134.8ZM488.7,133.3 490.6,134.2 488.3,134.2 488.7,133.3ZM492.5,131.2 493.7,132.0 493.0,135.1 490.6,131.9 492.5,131.2ZM497.0,128.5 497.8,130.9 495.7,128.4 497.0,128.5ZM490.3,130.5 485.4,130.0 484.4,128.8 487.9,128.7 490.3,130.5ZM304.2,115.3 305.1,117.4 307.9,120.2 307.2,122.2 308.1,122.5 306.4,126.3 303.7,127.0 301.9,126.1 303.7,124.2 305.6,125.4 305.2,124.2 301.2,122.9 299.7,119.8 304.2,115.3ZM493.2,117.0 495.1,119.0 493.3,120.3 491.9,118.7 493.2,117.0ZM672.3,119.1 674.3,121.6 673.9,123.8 672.3,119.1ZM498.1,116.9 498.7,118.8 497.5,119.4 494.1,116.7 498.1,116.9ZM677.4,113.4 678.4,114.4 676.2,116.9 676.0,119.6 673.5,119.9 676.1,115.5 674.2,114.7 674.9,109.1 677.5,110.1 677.4,113.4ZM110.1,207.3 110.0,211.3 105.5,210.5 106.7,210.4 108.6,204.9 110.1,207.3ZM108.1,200.1 111.2,205.6 111.0,207.6 105.9,200.1 108.1,200.1ZM111.1,166.4 112.0,167.4 108.6,166.8 109.3,165.8 110.4,166.9 111.1,166.4ZM687.4,184.3 686.1,184.7 686.1,182.9 687.3,183.2 687.4,184.3ZM210.4,183.6 210.5,184.4 208.4,182.5 210.4,183.6ZM230.5,184.2 232.3,184.7 230.2,185.0 230.5,184.2ZM213.4,183.2 214.4,184.0 214.5,184.7 214.0,184.7 213.4,183.2ZM209.2,181.6 209.4,182.6 208.1,181.8 209.2,181.6ZM236.0,179.4 236.9,179.6 236.7,180.9 236.0,179.4ZM214.5,182.5 216.6,183.7 216.6,184.7 214.5,182.5ZM216.4,182.3 218.0,182.9 218.8,184.5 218.2,184.4 216.4,182.3ZM232.8,183.0 233.2,183.6 232.6,183.9 232.8,183.0ZM222.0,181.0 225.1,183.2 223.5,184.0 221.8,182.4 222.0,181.0ZM216.8,179.9 219.3,181.1 218.4,181.3 216.8,179.9ZM765.1,178.6 765.4,178.6 765.1,179.1 765.1,178.6ZM200.7,179.1 203.5,182.4 202.5,183.3 195.8,179.4 192.5,179.6 194.3,176.9 196.0,176.7 200.7,179.1ZM290.6,179.6 292.0,179.8 291.2,180.6 290.6,179.6ZM231.5,175.5 233.3,179.4 232.0,183.3 229.7,182.8 229.0,181.6 229.7,181.3 228.4,180.9 229.7,179.3 229.0,178.8 224.9,179.7 224.6,178.1 228.0,175.9 230.2,176.4 231.5,175.5ZM547.6,178.4 548.1,178.8 547.6,179.5 547.6,178.4ZM553.0,178.6 553.7,179.1 552.2,178.6 553.0,178.6ZM208.9,179.7 206.8,179.6 206.8,177.6 207.8,177.4 208.9,179.7ZM222.9,176.8 221.8,180.2 219.1,179.8 218.1,178.6 220.6,176.2 221.7,177.3 221.8,176.2 222.9,176.8ZM667.9,173.2 667.6,174.3 666.9,173.5 667.9,173.2ZM645.9,169.0 645.3,171.7 643.7,172.2 643.5,171.7 645.0,171.0 645.9,169.0ZM189.5,175.2 188.9,178.5 189.4,180.5 188.0,181.4 184.8,178.4 184.3,171.8 185.8,171.9 189.5,175.2ZM189.3,169.7 189.6,174.6 186.6,171.7 181.9,170.5 180.2,167.7 189.3,169.7ZM711.3,147.3 713.7,150.3 712.8,154.8 710.2,158.8 705.4,160.1 703.9,154.7 707.2,150.0 711.3,147.3ZM642.6,163.4 643.5,164.4 642.9,165.2 642.6,163.4ZM647.1,157.4 648.1,157.9 646.8,158.5 647.1,157.4ZM173.0,157.4 175.5,161.0 174.3,164.4 172.5,165.7 169.8,165.3 167.9,161.8 168.4,159.1 173.0,157.4ZM111.9,224.0 113.7,219.0 117.7,218.3 118.8,219.2 118.8,221.3 123.3,228.3 122.6,229.0 125.4,232.0 125.5,234.8 124.0,232.6 125.1,235.4 122.0,236.0 116.5,232.2 111.9,224.0ZM133.9,241.4 136.9,247.6 132.1,245.3 130.6,242.9 131.3,240.6 133.9,241.4ZM150.2,262.4 150.6,263.7 149.9,263.2 150.2,262.4ZM147.7,262.9 149.2,266.7 143.8,259.3 143.6,256.1 144.5,255.5 149.4,260.3 149.5,262.3 147.7,262.9ZM139.7,249.7 144.3,255.1 142.8,256.4 140.3,256.7 139.7,249.7ZM686.6,227.1 687.6,228.1 685.7,228.5 686.6,227.1ZM586.8,264.8 585.9,266.3 587.5,267.4 587.6,268.8 585.0,267.5 585.8,269.4 584.1,271.9 586.7,274.4 588.8,274.6 591.0,277.6 593.1,277.8 591.0,279.4 593.1,280.1 593.8,282.8 596.8,282.6 595.5,281.0 596.9,281.2 598.1,283.9 598.0,287.8 596.8,288.8 593.4,286.3 595.4,288.3 595.2,289.7 592.0,287.9 584.7,289.4 582.2,290.4 581.0,292.5 580.9,294.2 582.6,296.0 581.8,296.7 574.1,296.7 571.1,294.9 569.6,292.5 570.7,284.8 571.7,284.7 572.6,281.7 565.1,278.1 565.1,276.3 563.2,275.9 557.5,270.0 557.8,267.8 561.3,263.9 561.7,258.2 560.7,256.3 559.7,256.5 561.6,255.2 560.6,253.6 555.5,252.3 551.7,253.6 544.1,259.2 545.3,262.8 548.5,265.1 548.0,270.0 548.9,274.6 547.2,277.9 547.0,282.0 547.3,288.5 549.0,292.9 547.7,296.6 546.2,297.4 545.3,303.0 547.8,307.0 549.2,312.5 546.5,310.2 542.0,311.9 538.3,311.4 536.1,313.8 534.5,314.1 532.2,312.2 531.4,313.1 530.4,311.2 528.5,311.5 527.1,307.1 530.4,298.3 529.8,295.1 531.8,291.3 532.9,279.6 531.9,280.5 529.1,274.3 529.8,269.7 526.0,268.6 518.5,271.3 515.3,261.8 517.0,261.4 517.7,257.4 515.4,257.2 515.1,255.5 516.1,252.6 518.3,253.0 522.7,249.1 522.7,244.1 524.3,240.2 526.9,239.2 526.3,224.9 528.9,222.3 530.5,217.2 534.7,212.7 536.2,216.7 536.9,217.5 537.2,216.7 535.2,209.4 536.0,202.5 533.5,202.0 532.6,200.4 533.5,199.4 535.6,201.5 536.9,201.2 537.8,198.6 535.7,195.2 537.4,194.3 538.2,190.5 540.6,189.7 540.9,185.3 544.5,183.7 545.6,180.1 546.8,180.3 546.9,182.9 551.4,184.4 553.2,180.6 556.0,178.9 556.4,173.8 558.2,172.9 558.2,173.8 561.6,173.4 565.3,175.4 569.0,174.0 569.0,176.7 571.7,178.8 578.5,178.0 579.8,179.6 581.3,178.7 584.7,179.8 589.1,179.6 597.0,183.6 599.4,180.7 603.8,181.4 603.7,180.5 606.1,181.8 618.8,183.4 625.8,179.7 627.8,176.3 631.9,176.1 632.3,174.9 630.7,174.2 631.0,172.8 636.7,170.6 636.5,168.5 639.7,165.4 643.5,166.4 643.4,168.3 645.0,170.3 642.3,172.3 638.0,180.5 633.3,183.9 630.3,189.9 626.4,192.0 612.6,194.7 604.8,193.5 601.5,189.7 580.8,190.4 576.0,191.5 572.0,189.0 570.2,190.3 565.2,190.4 562.0,191.9 557.5,191.5 553.6,189.4 549.7,189.5 547.5,190.4 542.7,196.2 539.9,204.7 541.8,213.1 545.1,218.0 546.5,218.8 548.2,218.1 550.0,219.5 553.5,227.9 556.6,226.8 556.9,227.8 562.1,228.1 564.1,223.8 570.0,217.2 572.4,216.0 574.3,218.7 578.5,219.1 582.1,218.5 584.2,215.3 598.6,215.2 599.2,214.6 594.7,213.0 601.5,211.1 608.1,212.9 608.9,216.7 607.0,220.8 604.8,220.5 601.9,216.7 600.2,217.9 596.8,218.0 594.4,222.2 587.4,229.9 583.7,232.3 577.2,233.4 573.8,238.2 571.1,238.6 568.8,236.3 566.9,235.6 565.9,236.3 566.9,237.1 566.8,239.8 568.0,238.2 571.5,243.3 574.0,243.6 576.5,245.7 580.2,251.9 580.3,253.9 583.9,257.3 585.7,257.8 585.6,260.8 589.5,263.0 588.6,264.9 586.8,264.8ZM259.0,276.7 256.4,286.0 258.1,289.4 257.3,296.5 258.2,298.9 255.7,316.6 254.6,317.9 254.3,316.6 252.0,316.2 251.4,313.6 249.7,313.2 245.6,308.9 244.8,311.4 243.6,311.6 244.3,314.0 243.1,314.5 244.3,315.2 243.3,315.7 232.1,309.6 230.7,311.2 234.3,318.4 231.2,318.6 230.8,316.8 219.9,306.3 219.8,304.9 218.0,304.4 217.8,302.1 214.5,300.3 214.1,299.1 213.1,299.6 209.8,297.2 208.3,297.4 203.5,292.4 198.4,289.9 186.3,279.8 184.4,272.9 172.7,265.0 166.5,254.8 162.1,251.7 158.5,246.7 156.7,243.2 157.7,240.7 157.2,237.8 153.1,232.4 151.4,226.6 148.1,225.3 148.7,224.1 147.3,223.0 148.3,221.0 146.0,216.3 136.5,206.3 135.2,201.0 132.7,198.4 126.8,195.2 122.8,194.7 122.0,188.0 121.0,187.6 120.8,184.5 119.6,183.4 116.8,172.9 114.2,168.7 115.1,169.3 116.4,167.6 115.5,165.0 114.5,164.2 114.2,165.5 110.7,161.3 105.4,159.2 99.1,154.6 94.9,154.4 93.2,151.8 92.1,142.7 88.1,141.1 85.4,135.7 83.4,134.9 77.7,126.4 75.2,125.0 69.6,124.4 64.0,117.6 60.2,115.5 51.3,107.2 44.0,94.1 45.1,91.8 44.5,88.4 48.6,86.9 50.2,87.9 52.2,87.5 57.8,89.8 61.8,94.1 68.1,95.7 79.5,94.5 84.5,97.1 90.5,95.2 98.2,102.2 99.9,109.1 102.8,109.3 105.5,111.5 105.3,115.9 103.7,116.6 103.6,117.8 105.3,116.5 106.1,118.4 108.1,118.4 113.5,121.7 115.9,125.5 123.6,129.1 131.2,135.1 135.0,136.4 137.2,139.8 139.6,141.0 139.1,146.1 140.2,147.9 139.5,145.9 141.1,145.5 142.5,149.4 142.4,146.7 144.1,145.8 148.7,154.5 156.3,159.2 158.9,163.5 156.0,155.8 157.7,154.0 161.0,154.2 161.3,155.6 166.3,159.5 168.5,165.8 175.0,166.8 182.4,172.3 184.2,179.5 188.5,183.9 190.6,185.2 197.5,185.5 201.7,189.7 201.5,191.2 191.6,196.4 190.1,195.3 188.6,195.1 191.6,196.8 198.1,194.6 207.2,189.3 210.8,191.3 212.1,193.8 212.9,193.1 214.6,194.1 216.0,200.1 212.6,201.0 211.5,200.3 211.5,202.1 205.4,205.2 209.8,204.2 208.7,206.8 206.9,207.3 212.0,208.7 208.4,210.4 207.5,209.0 208.3,211.5 206.9,213.9 216.6,221.5 219.1,219.5 224.2,221.5 227.5,220.6 230.7,235.4 229.9,238.7 231.3,237.2 232.7,238.4 231.8,240.4 233.1,239.4 233.7,240.9 236.3,240.2 237.7,242.5 235.1,246.6 232.1,248.0 234.2,247.4 234.3,251.2 231.4,253.1 230.6,255.5 234.6,251.8 237.3,245.8 238.6,247.5 239.6,246.5 252.7,248.3 252.4,251.9 255.6,253.8 256.2,258.0 260.3,259.4 261.6,264.2 258.0,268.1 256.4,273.5 259.0,276.7ZM865.3,238.2 848.4,232.2 863.8,233.1 878.0,236.0 870.7,238.0 866.8,237.2 865.3,238.2ZM811.8,249.2 811.3,250.3 809.8,248.6 810.1,248.5 811.8,249.2ZM831.3,245.9 831.0,249.0 830.4,248.1 831.3,245.9ZM827.7,240.1 828.5,240.8 827.2,243.1 826.7,241.7 827.7,240.1ZM824.7,234.8 824.9,235.9 823.5,238.9 823.4,236.6 824.7,234.8ZM842.2,229.5 846.7,229.7 841.9,230.2 842.2,229.5ZM465.4,264.4 466.2,277.9 461.8,281.3 460.3,273.0 460.9,269.9 462.4,266.5 465.4,264.4ZM660.8,268.3 659.8,265.0 661.8,262.2 664.0,263.6 668.4,261.4 674.4,261.2 681.7,263.9 682.2,265.4 680.8,265.4 681.3,266.7 685.4,267.7 684.5,272.9 673.9,277.3 664.1,272.6 660.8,268.3ZM737.8,266.7 730.2,266.1 731.3,268.8 729.7,269.3 721.7,266.8 719.2,267.1 719.6,265.0 717.5,264.1 713.9,267.0 713.6,268.6 709.7,269.2 705.4,264.2 703.6,263.9 703.3,261.3 701.8,262.6 698.5,271.1 698.6,266.5 696.8,263.5 702.1,261.3 702.4,259.7 701.4,259.4 703.5,257.1 717.3,257.2 721.1,256.1 722.1,259.0 723.5,259.2 728.0,255.8 730.8,255.6 739.3,259.5 746.9,259.6 751.8,262.6 753.3,268.1 756.3,268.7 757.5,271.5 756.8,277.3 740.0,269.5 737.8,266.7ZM695.4,263.3 695.6,264.9 692.9,264.5 694.1,263.1 695.4,263.3ZM699.1,258.3 699.9,258.8 698.9,260.4 696.5,260.6 699.1,258.3ZM278.2,258.6 277.2,260.6 274.5,259.3 276.3,257.8 278.2,258.6ZM281.3,256.5 281.7,258.2 280.3,257.6 281.3,256.5ZM472.0,243.7 470.4,251.1 468.9,250.0 466.1,250.5 465.9,252.2 467.9,251.5 467.3,257.2 465.3,260.1 462.8,256.5 462.1,260.0 465.3,262.7 463.3,263.1 463.8,264.6 463.4,265.3 462.5,265.6 463.4,264.5 462.2,264.9 459.4,272.2 433.3,283.7 432.1,282.6 432.2,273.7 430.4,270.4 431.0,267.0 429.5,270.0 425.4,268.3 427.3,264.2 423.7,267.6 422.2,266.9 422.4,263.8 420.8,267.1 416.3,269.1 412.6,269.1 412.2,263.5 409.7,263.5 407.3,265.1 406.1,263.3 407.0,265.4 400.7,258.5 400.3,260.7 398.8,262.1 400.4,263.3 392.8,268.3 390.9,268.9 387.0,266.5 384.1,266.6 377.7,271.4 376.2,270.7 376.7,261.2 374.7,256.1 375.1,254.8 373.5,257.9 374.1,258.9 371.4,260.3 367.3,258.5 359.7,261.7 355.1,260.5 359.3,258.0 358.7,257.7 353.2,261.6 351.8,257.5 350.2,257.5 345.3,260.1 344.1,257.9 344.9,255.7 344.2,253.1 343.1,252.4 345.6,250.4 344.4,250.7 343.2,248.7 341.9,239.0 338.1,236.5 340.7,232.9 340.9,226.1 338.6,224.5 338.7,222.3 336.7,221.7 334.8,219.4 335.3,217.4 333.5,219.7 330.5,217.2 328.6,216.9 327.8,218.2 325.5,217.1 325.3,213.3 329.4,214.7 330.1,214.3 327.1,213.0 328.0,211.9 322.8,210.6 322.0,207.4 322.7,207.2 322.0,205.2 321.0,205.2 321.7,204.1 324.5,204.7 323.2,199.3 326.0,199.8 323.3,197.8 322.0,195.1 318.4,193.2 318.6,187.7 317.1,183.4 319.6,180.9 318.5,176.7 322.9,175.0 325.3,172.1 322.7,174.8 319.7,175.7 321.5,169.3 327.0,163.8 325.7,164.4 326.8,161.3 331.6,160.0 332.9,158.3 330.6,162.2 331.1,164.0 332.8,164.4 333.2,168.1 336.9,171.9 338.4,172.1 341.0,175.7 343.4,176.5 345.3,180.1 351.1,183.0 355.5,181.9 357.6,179.8 364.0,178.5 369.4,179.6 370.1,180.8 372.5,179.4 376.5,179.8 378.2,177.7 381.9,177.1 383.7,172.4 383.2,171.3 389.4,168.6 399.5,168.6 400.5,169.7 399.2,171.7 401.8,171.4 408.0,174.1 410.5,173.7 412.5,175.4 418.2,171.2 421.9,170.7 423.5,171.6 427.5,169.9 430.4,171.4 433.4,166.1 433.5,163.4 436.6,161.9 436.8,159.2 435.6,159.3 435.1,157.3 435.6,155.1 438.3,154.3 438.4,152.9 444.1,149.8 443.0,148.1 441.1,147.8 442.1,144.8 441.3,143.4 444.8,139.2 446.2,140.3 449.3,139.4 450.4,132.9 452.0,131.4 450.9,127.4 451.8,122.8 450.8,121.6 453.1,116.4 455.4,115.5 456.9,112.2 460.4,114.6 462.5,112.4 466.2,112.3 468.2,114.2 470.4,112.1 471.8,113.4 484.3,112.9 488.7,116.3 491.3,116.8 490.4,117.6 487.5,116.6 487.9,118.0 493.8,121.8 490.5,121.4 494.4,122.8 495.7,124.4 494.0,124.4 496.5,125.9 495.0,127.3 492.6,127.4 490.9,126.7 489.4,124.2 490.2,127.9 481.8,127.1 480.6,128.1 484.0,127.7 484.0,128.9 484.9,130.2 488.9,131.3 487.2,135.1 485.4,135.3 489.1,136.6 489.6,138.0 492.3,138.3 491.3,140.3 493.7,140.7 490.9,141.6 494.7,142.0 492.4,143.5 495.7,144.8 496.5,147.9 501.6,153.3 501.2,155.6 499.1,156.4 498.3,158.1 496.5,157.9 498.0,159.0 494.8,159.1 497.5,160.2 497.1,162.0 498.5,163.6 500.9,164.3 502.5,166.9 508.5,170.3 509.1,172.1 512.3,173.0 517.1,178.8 519.7,178.8 520.2,180.5 516.0,183.9 513.3,183.1 507.7,183.9 501.9,181.8 499.8,178.4 497.9,177.7 500.7,184.0 498.1,183.3 494.9,185.2 489.4,197.8 490.6,200.6 488.7,204.8 489.9,207.0 488.8,210.5 492.6,208.4 491.1,210.1 492.0,210.4 490.6,212.1 491.5,212.6 491.0,213.8 489.7,214.0 492.3,214.7 492.5,215.6 489.8,216.0 488.9,217.5 487.6,216.8 486.8,218.0 485.6,216.2 485.0,218.2 479.2,224.8 476.4,225.2 474.9,220.5 474.7,224.4 475.8,224.9 475.2,227.3 471.4,228.9 470.8,232.5 464.4,235.8 468.8,235.5 469.2,240.8 465.7,243.4 467.4,242.8 468.2,244.1 472.0,243.7ZM286.8,257.7 289.9,256.5 290.1,257.1 288.2,259.0 286.8,257.7ZM292.2,259.1 290.9,258.3 292.1,257.4 293.4,251.2 296.7,250.5 304.0,253.6 305.9,257.0 304.1,260.1 304.2,262.7 301.8,263.2 301.3,264.6 299.6,264.8 297.4,261.0 296.3,263.3 292.1,264.6 292.9,262.6 291.9,261.5 292.2,259.1ZM772.0,252.7 773.1,252.3 771.5,253.0 772.0,252.7ZM268.7,259.4 259.7,256.4 258.5,254.3 258.9,250.0 256.6,247.9 255.6,243.0 251.3,241.3 246.1,242.7 242.6,240.9 243.1,238.7 247.5,236.4 246.9,233.2 249.4,231.2 251.9,230.5 254.1,233.1 253.0,234.4 255.7,235.9 253.9,230.6 257.9,229.8 260.7,231.5 260.7,233.6 263.6,237.8 264.0,243.6 266.4,248.6 276.7,251.3 274.4,252.6 272.2,257.4 272.3,258.9 274.8,260.1 274.4,261.8 270.6,262.1 268.7,259.4ZM659.5,243.6 661.8,248.8 660.3,249.2 658.1,244.6 657.3,241.1 658.7,239.3 660.0,240.3 659.5,243.6ZM614.3,238.2 614.9,238.7 614.2,239.1 614.3,238.2ZM617.5,240.4 617.7,241.5 616.8,241.0 617.5,240.4ZM626.0,239.7 627.4,239.9 627.4,240.8 626.0,239.7ZM613.0,238.0 613.3,239.0 613.3,239.3 613.0,238.0ZM740.6,234.9 747.1,233.6 748.6,236.3 746.9,238.6 748.7,239.3 747.5,240.3 746.8,239.0 745.1,240.9 742.5,241.3 734.3,237.6 740.6,234.9ZM615.7,237.5 617.4,240.0 615.9,239.8 615.7,237.5ZM313.5,234.3 314.5,233.9 315.6,234.1 315.2,234.3 313.5,234.3ZM648.0,235.5 659.9,235.7 666.9,236.4 658.6,238.6 648.6,239.0 648.6,237.6 646.7,237.0 648.0,235.5ZM601.9,235.1 603.1,236.5 601.5,238.0 601.9,235.1ZM627.7,233.4 633.8,232.8 641.0,235.3 642.2,235.2 642.6,233.7 643.7,234.1 643.9,235.8 646.0,234.8 646.4,237.7 641.0,237.8 640.3,238.9 636.6,237.9 631.1,240.1 628.1,240.1 626.6,236.5 627.7,233.4ZM607.3,233.5 607.6,234.3 605.6,235.7 605.6,235.0 607.3,233.5ZM610.5,229.7 612.0,234.1 609.9,234.2 609.5,231.3 610.5,229.7ZM319.3,231.5 317.2,233.3 315.9,231.6 318.0,230.7 319.3,231.5ZM692.5,226.6 702.5,231.3 702.5,233.9 690.7,234.6 687.6,232.6 688.6,228.3 689.8,229.0 692.5,226.6ZM603.0,226.0 597.5,231.7 596.2,228.9 596.4,226.3 598.3,223.5 603.8,222.9 604.9,224.5 604.0,225.4 604.6,227.9 607.3,224.5 611.0,225.7 610.6,228.7 609.1,230.0 607.2,230.2 606.5,228.4 605.6,228.6 604.9,232.6 602.2,231.5 603.7,229.7 603.0,226.0ZM959.5,382.1 957.1,381.0 947.3,369.8 939.8,363.8 939.6,362.4 941.2,361.6 941.2,359.0 942.6,358.7 943.0,357.7 941.2,358.5 940.8,360.9 939.5,361.9 927.9,364.0 925.1,362.9 924.9,360.3 924.4,359.6 925.8,359.5 924.3,359.0 924.5,361.5 918.3,365.8 916.9,362.3 918.5,361.4 918.3,358.1 919.9,357.3 921.9,351.2 918.9,349.9 917.3,346.7 913.3,344.0 923.1,344.9 924.8,343.0 921.2,344.2 916.9,342.9 911.2,338.4 918.6,336.9 921.5,339.0 923.8,339.5 913.7,334.3 913.6,332.9 916.6,334.1 909.3,328.0 905.2,318.3 908.1,316.7 904.2,316.5 903.2,315.5 907.3,313.6 901.4,314.6 901.1,311.8 902.2,310.7 901.2,308.1 900.0,309.6 898.3,307.7 898.5,306.6 896.3,307.2 896.2,305.1 894.6,305.5 891.6,303.6 891.5,302.4 890.4,303.0 887.6,301.6 887.4,300.5 885.4,300.3 885.6,298.7 884.4,300.3 883.0,298.9 881.8,299.2 882.0,297.8 880.8,298.9 878.9,298.4 879.4,297.4 876.6,298.6 859.0,290.1 848.6,288.6 844.6,289.2 833.0,282.4 833.6,279.2 838.3,279.6 839.4,278.7 833.5,278.2 830.5,280.5 826.7,277.4 826.3,280.4 822.8,278.1 823.9,276.7 822.5,274.9 822.2,276.4 820.8,275.9 819.8,277.1 816.8,271.8 815.9,272.6 816.6,274.4 814.1,273.5 812.8,269.7 814.0,268.1 813.8,264.3 816.9,261.7 818.6,262.3 817.3,260.8 817.2,258.5 813.4,262.4 812.6,268.3 811.0,268.6 810.3,267.6 809.8,268.9 811.8,270.9 808.2,274.4 809.1,277.3 805.0,281.3 798.2,281.8 795.9,278.8 794.6,273.6 795.1,272.6 797.6,272.9 798.6,271.1 796.4,268.7 796.2,265.6 793.4,266.6 791.1,262.1 786.5,258.9 779.5,258.6 780.9,256.1 779.2,255.8 783.6,254.5 782.2,254.4 783.2,253.7 786.2,253.5 788.6,253.9 788.4,254.9 791.7,254.3 794.6,256.3 800.7,249.6 804.8,248.3 807.8,250.5 807.6,253.5 808.9,249.9 809.0,252.8 809.5,250.4 810.4,251.8 812.7,250.8 813.6,254.3 814.3,250.2 816.3,253.0 816.4,249.5 814.9,248.8 817.0,248.5 818.2,249.5 817.3,248.2 820.1,247.8 818.0,247.6 819.3,246.5 817.3,246.8 819.0,245.9 819.0,244.1 818.6,245.5 815.8,245.2 819.0,243.4 817.9,243.3 818.8,242.2 812.9,244.7 811.9,244.8 811.9,243.7 811.0,244.9 805.9,244.1 798.9,245.7 796.3,244.9 793.8,246.1 791.2,243.7 786.1,245.3 781.0,241.7 782.5,240.0 780.5,240.4 778.8,237.9 778.6,236.1 780.5,233.5 778.3,234.1 777.7,233.0 779.6,230.8 776.1,232.2 775.8,230.0 774.5,231.4 774.1,230.2 768.6,230.0 767.7,228.0 765.5,227.5 766.7,229.1 764.1,230.5 762.5,229.1 759.0,228.7 760.6,225.5 763.6,224.3 765.1,221.6 765.8,218.3 764.9,216.4 777.5,213.8 783.0,208.7 788.7,206.9 794.2,207.2 799.5,208.9 807.8,214.5 819.9,214.7 823.4,217.3 820.7,219.2 825.6,227.0 824.3,231.2 821.7,233.7 823.3,246.4 826.6,250.4 829.3,257.2 830.7,256.7 829.7,250.8 830.9,249.3 832.8,250.2 834.0,259.2 835.4,259.6 837.0,258.0 836.4,262.7 838.0,265.3 839.3,264.8 839.7,266.6 842.2,267.2 849.8,267.1 852.0,264.1 855.0,262.6 855.1,261.1 858.5,259.3 860.5,254.2 865.3,251.2 867.6,244.7 870.7,243.8 872.1,245.0 875.0,245.0 879.6,242.5 883.6,242.1 884.7,241.2 884.1,239.0 882.0,237.8 882.5,235.9 896.8,229.4 901.5,232.2 913.3,235.8 916.9,239.0 922.1,240.3 935.6,247.1 943.2,246.4 946.6,249.1 947.5,247.9 954.9,250.0 954.5,252.7 959.5,252.0 959.5,326.7 957.0,334.1 959.5,337.9 959.5,382.1ZM847.4,212.7 855.6,215.0 857.4,214.1 863.9,221.3 865.9,221.1 867.6,222.5 862.9,224.5 857.7,223.7 855.3,216.8 853.2,217.7 849.7,215.1 849.2,215.9 847.4,212.7ZM840.0,220.4 838.5,222.7 836.0,220.6 837.6,218.7 839.1,219.8 838.6,221.4 840.0,220.4ZM685.2,212.4 686.4,215.9 685.6,216.1 683.1,215.4 684.3,212.3 685.2,212.4ZM690.5,206.0 693.8,209.6 692.3,212.7 693.6,214.4 697.0,214.3 698.0,215.3 696.6,217.2 695.1,217.8 692.5,215.0 689.2,216.3 689.4,212.8 685.9,209.9 686.3,206.8 687.5,206.6 688.9,208.3 690.5,206.0ZM229.4,206.6 232.0,209.3 230.2,212.3 228.4,211.5 227.1,213.2 226.7,210.9 225.1,209.5 225.7,208.0 226.8,206.9 226.9,208.6 229.4,206.6ZM753.6,208.7 752.8,210.6 751.4,210.6 751.9,209.3 749.2,210.5 750.1,208.8 753.6,208.7ZM736.9,208.9 738.3,208.9 737.6,210.0 736.9,208.9ZM577.1,208.0 577.9,210.2 574.7,209.6 572.8,210.9 575.0,208.0 577.1,208.0ZM684.7,209.8 682.3,210.5 682.0,208.8 682.2,205.8 684.3,205.0 685.9,205.6 684.7,209.8ZM214.3,205.4 215.1,206.9 209.2,207.3 211.2,204.5 214.3,205.4ZM580.6,206.6 580.5,208.1 577.2,207.6 578.5,206.2 580.6,206.6ZM582.8,207.7 581.4,208.0 581.5,205.4 581.9,205.3 582.8,207.7ZM758.8,207.1 758.1,208.3 754.7,208.8 753.8,205.8 751.6,206.7 750.9,208.7 750.5,205.2 747.5,205.5 744.3,204.0 748.5,204.0 748.1,202.5 746.8,202.8 746.9,203.8 745.9,203.3 745.6,202.1 746.8,201.6 747.2,202.5 747.2,201.6 755.3,201.0 756.0,200.1 761.1,200.8 765.3,202.9 766.9,205.8 764.8,207.8 762.0,206.5 759.6,207.2 757.6,205.1 755.9,204.8 754.3,201.9 752.3,201.9 755.0,205.8 757.7,205.9 758.8,207.1ZM228.1,205.7 229.9,206.2 228.1,206.2 228.1,205.7ZM586.9,204.8 587.5,206.9 584.6,203.8 586.9,204.8ZM583.5,203.9 584.7,205.5 582.9,204.7 583.5,203.9ZM730.7,202.7 730.8,204.3 725.9,199.0 730.7,202.7ZM571.5,203.7 571.9,202.5 573.0,202.9 572.5,204.0 571.5,203.7ZM111.0,196.8 116.1,196.8 117.0,197.8 110.8,198.2 111.0,196.8ZM196.8,194.2 197.7,193.7 198.5,193.8 197.5,194.3 196.8,194.2ZM688.0,192.4 688.3,193.7 687.2,194.3 686.7,193.0 688.0,192.4ZM205.9,187.5 205.6,189.2 202.8,189.2 203.6,186.1 205.9,187.5ZM227.2,192.6 228.1,194.2 226.8,192.7 227.2,192.6ZM236.5,203.0 240.1,205.9 238.3,205.8 238.7,206.6 234.3,204.2 230.6,205.4 228.7,204.1 231.3,199.4 235.3,203.8 236.5,203.0ZM689.0,197.2 689.1,200.8 688.0,199.9 688.2,197.1 689.0,197.2ZM229.9,198.6 229.5,199.5 228.2,198.2 228.3,196.5 229.9,198.6ZM231.0,195.5 234.1,199.3 229.8,195.1 231.0,195.5ZM323.4,225.2 322.9,226.2 322.0,226.0 322.3,225.6 323.4,225.2ZM324.4,224.0 325.2,224.0 324.5,224.5 324.4,224.0ZM761.1,220.0 759.2,227.1 755.2,224.8 753.0,219.5 757.8,217.8 760.7,218.3 761.1,220.0ZM706.1,218.9 707.9,220.7 706.6,220.4 706.1,218.9ZM739.1,223.3 737.2,224.7 737.5,223.9 734.9,224.0 737.2,222.8 739.1,223.3ZM693.8,224.3 693.3,225.4 689.2,224.7 690.9,223.4 693.8,224.3ZM334.5,219.7 335.5,222.8 330.0,225.8 328.3,225.1 329.5,219.5 334.5,219.7ZM758.3,215.6 756.4,217.4 748.0,218.6 749.6,216.0 750.4,216.8 756.4,216.4 756.1,215.1 758.3,215.6ZM826.5,185.4 826.9,184.7 826.9,185.0 826.5,185.4ZM201.1,186.8 201.5,188.5 200.7,186.8 201.1,186.8ZM688.6,179.1 688.0,175.8 690.8,170.5 691.6,165.0 699.1,156.1 701.1,156.6 696.9,163.0 700.3,165.6 700.3,173.9 697.8,177.0 692.8,180.0 692.7,181.6 694.8,183.6 697.4,183.5 699.9,178.3 703.6,176.9 703.5,175.3 701.8,174.9 704.1,172.2 708.7,169.2 714.4,168.6 713.7,171.1 715.0,173.1 714.0,178.6 706.0,182.1 706.0,183.5 704.6,183.5 704.3,184.5 707.3,187.1 713.6,188.9 713.8,193.1 716.5,193.8 718.0,195.8 709.2,192.1 705.2,192.2 699.2,190.3 697.6,193.5 698.4,197.1 697.7,199.5 700.9,208.3 704.6,214.2 708.8,218.2 705.0,217.3 705.0,215.9 700.6,214.0 697.7,208.1 693.4,204.6 694.3,193.7 691.5,191.7 690.5,188.8 692.5,183.4 690.2,182.3 689.8,178.9 688.6,179.1ZM687.6,187.5 687.7,184.9 688.4,184.9 688.9,186.7 687.6,187.5ZM210.1,186.0 210.4,186.6 209.4,187.5 209.5,186.9 210.1,186.0ZM224.3,185.8 225.4,186.5 225.5,187.5 224.3,185.8ZM234.5,185.0 235.1,185.3 234.8,185.7 234.5,185.0ZM201.5,184.8 202.3,184.8 201.8,185.6 201.5,184.8ZM225.7,185.8 224.1,185.5 223.9,184.4 225.5,184.1 225.7,185.8ZM209.8,184.5 208.7,187.1 206.9,184.7 207.4,182.3 209.8,184.5ZM194.9,179.7 200.7,183.4 200.6,186.0 197.9,184.2 191.2,184.4 188.1,182.5 190.0,180.9 189.8,177.3 191.1,177.5 192.4,180.0 194.9,179.7Z',s='<defs><pattern id="net" width="44" height="44" patternUnits="userSpaceOnUse"><path d="M44 0H0V44" fill="none" stroke="#669db4" opacity=".14"/></pattern></defs>'+rect(0,0,1000,510,'url(#net)');
 for(let i=9;i>=0;i-=3)s+='<path transform="translate(0 '+i+')" d="'+path+'" fill="'+(i?'#489c9e':'#80ccae')+'" stroke="'+(i?'#489c9e':'#f6ffff')+'" stroke-width="1.2"/>';
 const coords=[[112,150,160,57],[276,325,169,416],[397,346,476,440],[615,291,766,135]];
 areas.forEach(({k,s:v,d},i)=>{let o=coords[+k.match(/^Area (\d)$/)?.[1]-1];if(!o)return;let [x,y,u,b]=o,c=ac(k),active=!area||area===k;
 s+='<g class="click" role="button" tabindex="0" aria-label="'+esc(k)+'" data-pick="'+i+'" opacity="'+(active?1:.55)+'"><path d="M'+x+' '+y+' L'+u+' '+b+'" stroke="'+c+'" stroke-width="3"/><circle pointer-events="none" class="pulse" cx="'+x+'" cy="'+y+'" r="15" fill="'+c+'" opacity=".38"/><circle cx="'+x+'" cy="'+y+'" r="12" stroke="white" stroke-width="4" fill="'+c+'"/>'+rect(u-104,b-38,208,90,'#12527021',14)+'<rect class="plate" x="'+(u-104)+'" y="'+(b-44)+'" width="208" height="90" fill="white" stroke="'+c+'" rx="14"/>'+txt(u,b-17,k+'  ·  '+distinct(d,1)+' gudang',17,c)+txt(u,b+18,short(v),25)+'</g>'
 });
 return svg(s+txt(892,481,'INDONESIA',14,'#52839c'))
}
const poly=(p,c)=>'<polygon points="'+p+'" fill="'+c+'"/>',g=(x,y,v)=>'<g transform="translate('+x+' '+y+')">'+v+'</g>';
function box(x,y,w,h,c,d=9){
 const top='0,0 '+d+','+(-d*.64)+' '+(w+d)+','+(-d*.64)+' '+w+',0',side=w+',0 '+(w+d)+','+(-d*.64)+' '+(w+d)+','+(h-d*.64)+' '+w+','+h;
 return g(x,y,rect(0,0,w,h,c)+poly(top,c)+poly(top,'#ffffff55')+poly(side,c)+poly(side,'#09264352'))
}
const oval=(x,y,r,h,c)=>'<ellipse cx="'+x+'" cy="'+y+'" rx="'+r+'" ry="'+h+'" fill="'+c+'"/>';
function obj(type,x,y,c){
 let s='';
 if(type===6||type===7||type===8){
  let f=type===6?'#315471':type===7?'#293c4b':'#829fb0';
  s+=oval(3,-2,21,21,'#16374a')+oval(0,0,21,21,f)+oval(0,0,15,15,'#bcd2de')+oval(0,0,10,10,'#334c63')+oval(0,0,6,6,'#dbeaf1');
  if(type===6)for(let j=10;j<20;j+=3)s+='<circle r="'+j+'" fill="none" stroke="#678b97" stroke-width="1"/>';
  if(type===8)for(let j=0;j<8;j++)s+=oval(13*Math.cos(j*.785),13*Math.sin(j*.785),2.6,2.6,'#657c91')
 }else if(type===9||type===10){
  s=box(-18,-15,32,36,type===9?'#376981':'#258580');
  for(let j=-13;j<14;j+=7)s+=rect(j,11,4,7,'#efc05e');
  s+=type===9?oval(-2,0,11,11,'#1d414a')+oval(-3,-2,8,8,'#fd7461'):rect(-12,-10,18,16,'#213941')+rect(8,-10,3,6,'#c5ed96')
 }else if(type===0){
  for(let z=0;z<10;z++)s+='<g transform="rotate('+z*36+')">'+rect(-4,-22,8,9,'#47657e',1)+'</g>';
  s+=oval(0,0,18,18,'#395a74')+oval(0,-2,16,16,'#a6c0cf')+oval(0,-2,11,11,'#637f94')+oval(0,-2,6,6,'#1f4053')
 }else if(type===1){
  s+=box(-18,-13,33,31,'#294053')+rect(-18,-12,33,7,'#eaaf34')+rect(-13,-18,6,5,'#f06850')+rect(6,-18,6,5,'#637280')+poly('-1,-3 -8,7 -2,7 -4,15 6,3 0,3 3,-3','#ffe06a')
 }else if(type===2||type===3){
  let r=type===2?15:18,f=type===2?'#f8b43b':c;
  s+=oval(0,15,r,5,f)+rect(-r,-15,r*2,30,f)+rect(6,-15,r-6,31,'#10294422');
  if(type===2)for(let u=-12;u<14;u+=4)s+=rect(u,-12,1.6,26,'#b66a22');
  else s+=rect(-r,-7,r*2,14,'#e9f2f6')+txt(0,4,'OIL',11);
  for(let a of [-15,15])s+='<path d="M-'+r+' '+a+'q'+r+' 10 '+(2*r)+' 0" stroke="#29455a" stroke-width="3" fill="none"/>';
  s+=oval(0,-15,r,5,'#bdcfda')+oval(0,-15,type===2?8:3,3,'#38576b')
 }else if(type===4){
  s+=rect(-9,-16,18,12,'#244561',4)+rect(-6,-13,12,6,'#f5eede')+box(-19,-8,36,26,'#e25841')+rect(-19,0,36,5,'#234155')+rect(-5,0,9,8,'#e0ecf6')
 }else s+=box(-17,-15,32,32,'#c69158')+rect(-5,-15,8,32,'#ecc48b')+rect(-15,-6,12,8,'white');
 return g(x,y,s)
}
function warehouse(){
 let s=rect(0,0,1000,515,'#e3f1f6')+poly('0,346 80,278 1000,278 1000,520 0,520','#c2d6df')+poly('0,0 80,0 80,278 0,346','#aec8d7');
 for(let i=0;i<1200;i+=67)s+='<path d="M'+i+' 276l-270 244" stroke="#a7c1ce" stroke-width="1.4"/>';
 for(let y=305;y<520;y+=45)s+=rect(0,y,1000,1,'#acc6d2');
 for(let x=100;x<980;x+=145)s+=box(x,9,130,30,'#91c6d8',3)+rect(x+3,11,124,5,'#d8f6ff')+rect(x+62,9,5,30,'#f2fbff');
 s+=rect(0,47,1000,6,'#8eaabc')+rect(0,411,1000,5,'#fff4bf')+rect(0,500,1000,5,'#fff4bf');
 for(let x=20;x<1000;x+=84)s+=rect(x,460,41,4,'#ffffff');
 let step=Math.min(231,932/Math.max(1,cats.length)),width=step-39;
 cats.forEach(({k,s:v,d},i)=>{
 let x=481+(i-cats.length/2)*step+10,c=palette[i%6],type=['mechanical','electrical','filter','lubric','tool'].findIndex(t=>k.toLowerCase().includes(t)),name=['Mekanik','Elektrik','Filter','Pelumas & kimia','Perkakas'][type]||k.slice(0,16);
 let a=poly('-5,332 '+(width+15)+',332 '+(width+66)+',302 38,302','#2b547835');
 a+=box(19,108,width,201,'#8aaabb',8)+rect(22,109,width-6,197,'#647f92');
 const levels=groups(d,9).slice(0,3);
 for(let j=0;j<3;j++){
  let y=174+j*72;a+=box(0,y,width,10,'#e47e32',27);
  if(!levels[j])continue;
  let item=levels[j].k,kind=[/wirerope|cable/i,/tyre/i,/bearing/i,/switch|sensor/i,/card|plc/i].findIndex(rx=>rx.test(item));
  let label=item.split(',')[0].slice(0,18);
  a+='<g role="button" tabindex="0" data-level="'+j+'" data-rack="'+i+'"><title>'+esc(item)+' · '+rp(levels[j].s)+'</title>'+rect(6,y-61,width-10,70,cat===k&&sub===item?'#c9f9fa':'transparent');
  const count=Math.max(1,Math.floor((width-7)/50));
  for(let u=0;u<count;u++)a+=obj(kind<0?type:kind+6,9+(width-5)*(u+.5)/count,y-27,c);
  a+=rect(10,y-4,width-14,18,'#ffffff',3)+txt(width/2+3,y+10,label,13,'#14394f')+'</g>'
 }
 for(let z of [0,width-5]){a+=box(z,99,8,231,'#174b69',8);for(let h=112;h<325;h+=15)a+=rect(z+2,h,3,4,'#91aab7')}
 a+=box(-3,68,width+9,36,c,10)+txt(width/2,92,name,Math.min(18,width/9),'white');
 a+='<rect class="plate" x="-5" y="342" width="'+(width+21)+'" height="59" rx="10" fill="'+(cat===k?c:'white')+'" stroke="'+c+'" stroke-width="2"/>'+txt(width/2+5,366,short(v),20,cat===k?'white':c)+txt(width/2+5,388,distinct(d,4)+' material',15,cat===k?'white':'#38566b');
 s+='<g class="click" tabindex="0" role="button" data-pick="'+i+'" aria-label="'+esc(k)+'" opacity="'+(!cat||cat===k?1:.52)+'">'+g(x,0,a)+'</g>'
 });
 let f=oval(84,73,92,10,'#163e5636')+box(6,36,90,31,'#f8a92d',14)+box(18,9,59,32,'#32566a',12)+rect(24,13,47,22,'#a4ddea')+box(13,5,69,7,'#f7ab31')+box(92,4,7,67,'#183b54');
 for(let i of [25,80])f+=oval(i,65,15,15,'#142f44')+oval(i,65,8,8,'#c4d2d9')+oval(i,65,4,4,'#45647b');
 f+='<g class="lift">'+rect(98,62,61,5,'#19384f')+box(105,25,43,37,'#bb8051',12)+rect(121,25,9,37,'#f6d29a')+'</g>';
 return svg(s+'<g class="fork">'+g(51,410,f)+'</g>',515)
}

return {mapView,warehouse,svg,txt,g,box,rect}})();const {mapView,warehouse,txt,g,box,rect}=artFn;
const PAGES=data.pages,flow=PAGES.Ringkasan,stock=PAGES['Stok dan mutasi'],ev=PAGES['Evaluasi Stok'],age=PAGES.Umur,tank=PAGES.Penyerapan,belt=PAGES['Pola Pergerakan'],pair=PAGES.Nonpenyelenggara,check=PAGES.Pemeriksaan;
let month=flow.rows.length-1,historyStack=[],state,area='',cats=[],cat='',sub='',wh='',onPick=()=>{},counter=0,items=[],filterFn,searchPage=0;
let origin='50% 50%';
document.addEventListener('pointerdown',e=>{let b=$('scene').getBoundingClientRect();origin=Math.max(0,Math.min(100,100*(e.clientX-b.left)/b.width))+'% '+Math.max(0,Math.min(100,100*(e.clientY-b.top)/b.height))+'%'},true);
const root=()=>({mode:'start',title:'Persediaan',month}),reduced=matchMedia('(prefers-reduced-motion: reduce)').matches;
function make(tag,text,parent){let b=document.createElement(tag);b.textContent=text;parent.append(b);return b}
function button(parent,name,fn){let x=make('button',name,parent);x.onclick=fn;return x}
function tile(name,val,fn,link=false){
 let b=button($(link?'links':'cards'),'',fn);make('small',name,b);make('b',val,b);b.style.setProperty('--accent',colors[counter++%6]);return b
}
function link(k,v,f){return tile(k,v,f,true)}
function heading(title,value,desc=''){make('h2',title,$('head'));if(value)make('strong',value,$('head'));if(desc)make('p',desc,$('head'))}
function modal(name,pairs){
 const d=$('modal');d.replaceChildren();make('h2',name,d);for(let [k,v] of pairs){let b=make('div','',d);make('small',k,b);make('b',v,b)}button(d,'Kembali ke tampilan',()=>d.close());d.showModal()
}
function go(next){if(state){state.scroll=q('aside').scrollTop;state.term=$('filter').value;state.page=searchPage;state.windowY=window.scrollY;state.offset=$('sheet').scrollTop;if(historyStack.length>45)historyStack.splice(1,1);historyStack.push(state)}state=next;render()}
function back(n){state=historyStack[n];historyStack.length=n;month=state.month??month;render(true)}
function home(){historyStack=[];month=flow.rows.length-1;state=root();render(true)}
function chart(v,title=v.title,idx=0,opt={}){go({mode:'chart',v,title,idx,...opt})}
function map(){go({mode:'map',title:'Peta stok'})}
function region(a){go({mode:'region',title:a,area:a})}
function store(a,g,c='',u=''){go({mode:'store',area:a,wh:g,cat:c,sub:u,title:u||c||g})}
function showCanvas(v,i,fn){view=v;rows=v.rows;kind=v.kind;idx=i;onPick=fn;cv.hidden=false;$('art').hidden=true;$('angle').hidden=false;resize()}
function showSvg(text){cv.hidden=true;$('angle').hidden=true;$('art').hidden=false;$('art').innerHTML=text}
function filter(placeholder,fn){$('filter').hidden=false;$('filter').placeholder=placeholder;filterFn=fn;fn($('filter').value.toLowerCase())}
$('filter').oninput=()=>{searchPage=0;filterFn($('filter').value.toLowerCase())};
function drawList(list,callback){$('cards').replaceChildren();list.forEach(callback);if(!list.length)make('p','Tidak ada data yang cocok.',$('cards'))}
function fsn(){
 const holder=$('fsn');holder.replaceChildren();
 const active=state.v===belt&&!!belt;
 holder.hidden=state.mode!=='start'&&!active;
 if(holder.hidden)return;
 if(!belt){
   const b=button(holder,'',()=>modal('Aktifkan FSN',[['Input_GI','Riwayat pemakaian dan pembatalan'],['Input_MP','Pasangan material dan plant'],['Input_ParamGI','Periode dan batas klasifikasi'],['Cara memuat','Buka Alat data dan unduhan, pilih Ganti data, lalu unggah file gabungan.']]));
   b.className='missing';make('b','FSN · Data pemakaian belum tersedia',b);make('p','Lengkapi Input_GI, Input_MP dan Input_ParamGI. Klik untuk melihat panduan.',b);return
 }
 const total=belt.rows.reduce((s,r)=>s+r.v,0),intro=make('div','',holder);intro.className='intro';
 make('span','FSN · '+fmt(total)+' pasangan',intro).className='lead';
 make('p',data.periodeGI,intro);
 make('p',active?'Klik kartu aktif untuk membuka daftar material.':'Pilih kelas untuk melihat konveyor 3D.',intro);
 belt.rows.forEach((r,i)=>{
   const pc=100*r.v/Math.max(1,total);
   const b=button(holder,'',()=>{if(active)onPick(i);else chart(belt,'FSN',i)});
   b.style.setProperty('--c',colors[i]);b.classList.toggle('active',active&&i===idx);
   make('small',r.n[0]+' · '+r.n.slice(3,-1),b);
   const val=make('b',fmt(r.v),b);make('span',fmt(pc)+'%',val);make('em','',make('i','',b)).style.width=pc+'%';
   b.title=r.n+' · '+fmt(r.v)+' pasangan material dan plant';
 })
}
function openFlow(dir){
 const r=flow.rows[month],entry=dir==='Masuk'?3:4;
 let g=data.mov.filter(x=>x[0]===month+1&&x[entry]>0).map(x=>[x[1]||'Belum dipetakan',x[2]||'Tanpa lokasi',x[entry]]);
 function drill(d,k,title){
 let m=new Map;d.forEach(x=>m.set(x[k],(m.get(x[k])||0)+x[2]));
 let v={title,kind:'stock',caption:'Nilai '+dir.toLowerCase(),note:'Transaksi '+r.n+' · '+dir.toLowerCase()+'. Tumpukan menunjukkan nilai relatif per pilihan.',rows:[...m].sort((a,b)=>b[1]-a[1]).map(([n,v])=>({n,v,info:[[dir,rp(v)],['Periode',r.n]]}))};
 chart(v,title,0,{action:i=>{let item=v.rows[i];if(!k)drill(d.filter(x=>x[0]===item.n),1,item.n);else modal(item.n,[[dir,rp(item.v)],['Area',d[0][0]],['Bulan',r.n],['Sumber','Transaksi']])}})
 }
 drill(g,0,dir+' · '+r.n)
}
const more=data.plus,monthNames=['Jan','Feb','Mar','Apr','Mei','Jun','Jul','Agu','Sep','Okt','Nov','Des'];
const titles={ser:'Tren penyerapan per area',sites:'Penyerapan per site',weekly:'Tren mingguan',minimum:'Minimum stock',turn:'Perputaran persediaan',non:'Riwayat nonpenyelenggara',ns:'Riwayat non per site',diff:'Cakupan pembelian',plan:'Rencana dan pemakaian',qc:'Pemeriksaan seluruh stok',audit:'Validasi lima Excel',buy:'Dasar pengadaan',movement:'Komponen mutasi'};
function extra(key,choice){go({mode:'extra',key,choice,title:titles[key]})}
function launch(k,v){link(titles[k],v,()=>extra(k))}
function shortcuts(){
 launch('ser',flow.rows.length+' bulan');
 launch('weekly',new Set(more.weekly.d.map(x=>x[0])).size+' gudang');
 const mi=more.minimum.d.filter(t=>t[1]===flow.rows.length),n=mi.filter(t=>t[2]!=null).length;
 launch('minimum',n?mi.filter(x=>x[4]>0).length+' di bawah batas':'Ambang belum diisi');
 launch('turn',more.turn.d.length+' lokasi');
 launch('non',more.non.d.length?new Set(more.non.d.map(x=>x[1])).size+' bulan':'Perlu arsip ZIP');
 launch('diff',short(more.diff.d.reduce((a,b)=>a+b[6],0)));
 launch('plan',more.plan.d.filter(x=>x[4]!=null).length+' terisi');
 launch('qc',fmt(more.qc.d.length)+' kunci');
 launch('audit',more.audit.d.filter(x=>x[6]==='Selisih').length+' perbedaan');
 launch('buy',more.buy.d.length+' kelompok');launch('movement',more.movement.d.length+' lokasi')
}
function morePage(){
 const key=state.key,{d,c}=more[key], by=(f)=>[...new Set(d.map(f))].filter(x=>x!=null),nfmt=x=>x==null?'Belum ada':x!==0&&Math.abs(x)<.000001?x.toExponential(3):fmt(x,6);
 const num=(val,name)=>val==null?'Belum ada':typeof val!=='number'?String(val):name==='Bulan'?monthNames[val-1]:name==='Tahun'?String(val):/Pct/.test(name)?fmt(val)+'%':/Pekan|Minggu|Qty|JatuhTempo|Sisa|Rencana30|Pakai|Baris|ITO|Skor|KolomK/.test(name)?nfmt(val):key==='audit'?nfmt(val):rp(val);
 const display=t=>c.map((name,i)=>num(t[i],name));
 function detail(t){modal(titles[key],c.map((h,i)=>[h,num(t[i],h)]))}
 const select=(opts,def)=>{
   if(!opts.length)return '';
   const p=$('period');p.hidden=false;p.replaceChildren();for(let o of opts)p.add(new Option(o,o));
   p.value=opts.includes(state.choice)?state.choice:def||opts[0];state.choice=p.value;
   p.onchange=()=>{state.choice=p.value;state.term='';state.page=0;state.scroll=0;render()};return p.value
 };
 let rows=d,notes='',x=0,y=1,y2=null,names=[],mode='money',desc='',label=t=>String(t[x]),status=-1,invert=false;
 const option=(i,all='Semua')=>{let a=select([all,...by(t=>t[i]).sort()]);if(a!==all)rows=d.filter(t=>t[i]===a)};
 if(key==='weekly'){
  let id=t=>t[0]+' · '+t[1],opts=by(id).sort(),v=select(opts,opts.find(o=>o==='TTL · '+data.date.slice(-4)));
  rows=d.filter(t=>id(t)===v);let ms=['Semua periode',...new Set(rows.map(t=>monthNames[t[2]-1]))];
  const select2=make('select','',$('head'));select2.setAttribute('aria-label','Periode mingguan');ms.forEach(a=>select2.add(new Option(a,a)));select2.value=ms.includes(state.ym)?state.ym:ms[0];select2.onchange=()=>{state.ym=select2.value;state.page=0;render()};
  if(select2.value!==ms[0])rows=rows.filter(t=>monthNames[t[2]-1]===select2.value);
  label=t=>'W'+t[4];y=5;notes='Data new memakai empat minggu per bulan. Tanda kosong berarti angka belum tersedia. Perubahan dihitung hanya bila dua minggu berurutan terisi.';
 }else if(key==='minimum'){
  option(0);label=t=>monthNames[t[1]-1]+' '+t[0];y=3;y2=2;notes='Ambang dalam rupiah dibandingkan dengan saldo minggu IV atau MB5B saat cut off. Kekurangan adalah indikasi untuk ditinjau, bukan kuantitas pesanan. Berlian memakai BJTI dan Teluk Lamong memakai TTL.';
 }else if(key==='ser'||key==='sites'||key==='non'||key==='ns'){
  const site=key==='sites'||key==='ns',ser=key==='ser'||key==='sites';
  const ix=site?1:0,v=select(by(t=>t[ix]).sort());rows=d.filter(t=>t[ix]===v);
  let b=site?2:1;label=t=>monthNames[t[b]-1];y=b+(ser?3:4);y2=b+(ser?4:1);
  notes=ser?'Realisasi kumulatif memakai tanda positif untuk pengurangan saldo. Mutasi mengikuti tanda Excel. Angka bulan berjalan dihitung dari stok tersisa.':'Saldo awal dan akhir mengikuti PENYERAPAN BULANAN. Pembelian dan penyerapan pada tabel memakai cakupan Excel. Buka Cakupan pembelian untuk membandingkan seluruh transaksi.';
  if(!d.length)notes='Unggah paket ZIP untuk menyertakan riwayat asli PENYERAPAN BULANAN.';
 }else if(key==='turn'){
  option(0);rows=rows.slice().sort((a,b)=>b[6]-a[6]);x=1;y=6;mode='ratio';notes='ITO Excel = pengeluaran neto dibagi rata-rata saldo awal dan akhir dari pembelian, penjualan, retur dan transfer. ITOSemua juga memasukkan gerakan lain. Rerata nol tidak dapat dinilai.';
 }else if(key==='diff'){
  let o=select(['Lokasi berbeda','Semua lokasi',...by(t=>t[0]).sort()]);
  rows=d.filter(t=>o==='Semua lokasi'||(o==='Lokasi berbeda'?Math.abs(t[6])>.01:t[0]===o));
  x=1;y=2;y2=3;notes='Pembelian lengkap mencakup semua transaksi yang teridentifikasi. PembelianExcel mengikuti cakupan lembar kerja. Perbedaan pembelian diimbangi penyerapan dengan tanda berlawanan.';
 }else if(key==='movement'||key==='buy'){
  option(0);x=1;y=2;if(key==='movement')y2=3;notes=key==='movement'?'Nilai transaksi menggunakan tanda asli. Nilai negatif digambar di bawah garis nol.':'Klasifikasi sumber pengadaan berdasarkan ME5A dan ZMM078. Periksa tabel Kontrol untuk sumber yang tidak ditemukan.';
 }else{
  status=key==='qc'?8:key==='plan'?8:6;
  option(status);mode='count';
  notes=key==='qc'?'Seluruh kombinasi material, plant, dan jenis. Toleransi kuantitas 0,000001 dan rupiah 0,01. Kolom K menampilkan nilai tersimpan di INV, termasuk residu desimal.':key==='plan'?'H1 sampai H30 mengikuti tanggal awal rencana. Pemakaian neto per site dan material dari gerak 201/202 dan 281/282, termasuk pembatalan. Ini indikator pemakaian, bukan bukti lot tertentu.':'Nilai tersimpan di Excel dibandingkan dengan hasil web. Toleransi Rp0,01 dan 0,000001 untuk ITO. Perbedaan cakupan dipisahkan dari angka versi Excel.';
  if(key==='audit'&&d.length<=2)notes='Hanya pemeriksaan internal. Untuk membandingkan lima Excel, unggah paket November dengan tanggal 30 November 2026.';
 }
 $('hint').textContent='Pilih objek atau baris tabel untuk memeriksa rinciannya.';$('note').textContent=notes;
 heading(titles[key],fmt(rows.length)+' baris',status>=0?'Pilih status untuk menyaring daftar.':'Grafik dan tabel mengikuti pilihan di atas.');
 if(key==='ser')launch('sites','Pilih site');
 if(key==='sites')launch('ser','Pilih area');
 if(key==='non'){launch('ns','Pilih site');launch('diff','Lihat cakupan')}
 if(key==='weekly')launch('minimum','Periksa batas');
 if(key==='turn')launch('movement','Rincian gerakan');
 if(key==='audit')launch('qc','Termasuk nilai nol');
 if(key==='diff')launch('non','Saldo bulanan');
 const concise=v=>v==null?'Kosong':mode==='money'?short(v):mode==='ratio'?fmt(v,3)+'×':fmt(v);
 const live=term=>{
   let a=term?rows.filter(t=>t.join(' ').toLowerCase().includes(term)):rows;
   $('cards').replaceChildren();
   const groups=new Map;
   if(status>=0)for(const t of a)groups.set(t[status],1+(groups.get(t[status])||0));
   const list=status>=0?[...groups]:a;
   const offset=status>=0?0:Math.min(searchPage*15,Math.max(0,list.length-1)),batch=list.slice(offset,offset+15);
   const pairs=batch.map(t=>status>=0?{n:t[0],v:t[1]}:{n:label(t).replace('BIMA Site ',''),v:t[y],v2:y2==null?null:t[y2]});
   const open=j=>{if(status<0)detail(batch[j]);else{state.choice=batch[j][0];state.page=0;state.term='';render()}};
   let vals=pairs.flatMap(p=>[p.v,p.v2]).filter(x=>x!=null);
   const high=Math.max(0,...vals),low=Math.min(0,...vals),sy=260/(high-low||1),zero=92+high*sy,L=865/Math.max(1,pairs.length),bw=Math.min(81,L*(y2===null?.54:.31));
   let scene=txt(500,40,status>=0?'Jumlah baris per status':c[y]+(y2===null?'':'  /  '+c[y2]),24);
   scene+='<path stroke="#8dabb8" stroke-width="2" d="M42 '+zero+' H954"/>';
   if(!pairs.length)scene+=txt(500,228,'Tidak ada data yang sesuai',24);
   function stack(u,v,color){
     if(v==null)return txt(u,zero-12,'·',26,'#6c8797');
     let H=Math.abs(v)*sy,f=v>=0?zero-H:zero;
     return g(u-bw/2,f,box(0,0,bw,Math.max(1,H),color,H===0?0:Math.min(10,bw*.3)));
   }
   pairs.forEach((p,j)=>{
    let X=63+(j+.5)*L;
    let obj=rect(X-L/2,74,L,365,'transparent')+stack(X-(y2===null?0:bw*.6),p.v,'#118d87');
    if(y2!==null)obj+=stack(X+bw*.6,p.v2,'#4774bf');
    let name=p.n.length>Math.min(21,L/9)?p.n.slice(0,Math.max(3,Math.floor(L/9)-1))+'…':p.n;
    obj+=txt(X,389,name,Math.min(20,Math.max(14,L/5)));
    if(batch.length<=8)obj+=txt(X,417,concise(p.v),16,'#075d68');
    scene+='<g class="click" tabindex="0" role="button" data-j="'+j+'"><title>'+esc(p.n+' · '+concise(p.v))+'</title>'+obj+'</g>';
    tile(p.n,concise(p.v)+(y2!==null?' / '+concise(p.v2):''),()=>open(j))
   });
   scene+=txt(500,467,status>=0?'Klik status untuk menyaring tabel':(y2===null?'Hijau = '+c[y]:'Hijau = '+c[y]+'     •     Biru = '+c[y2])+'     ·     titik = data kosong',17,'#426578');
   showSvg(artFn.svg(scene,492));
   $('art').querySelectorAll('[data-j]').forEach(el=>activate(el,()=>open(+el.dataset.j)));
   table(c,a,display,detail);
   const controls=$('sheet').querySelectorAll('button');
   controls.forEach((b,i)=>b.onclick=()=>{searchPage+=i?1:-1;live(term);$('sheet').scrollTop=0});
 };
 filter('Cari di seluruh baris',live)
}

function start(){
 let r=flow.rows[month],latest=month===flow.rows.length-1;
 const closing=()=>latest?map():modal(r.n,[...r.info,['Saldo akhir',rp(r.v)],['Peta stok','Tersedia untuk tanggal laporan']]);
 const diff=()=>modal('Perubahan · '+r.n,[...r.info,['Saldo akhir',rp(r.v)]]);
 const prevMonth=()=>{if(month>0)go({...root(),month:month-1});else diff()};
 $('period').hidden=false;$('period').value=month;
 showCanvas(flow,month,key=>key===101?openFlow('Masuk'):key===102?openFlow('Keluar'):closing());
 heading(r.n,'','Klik nilai untuk menelusuri rinciannya.');
 tile('Saldo akhir mutasi',rp(r.v),closing);
 r.info.forEach(([k,v],i)=>tile(k,v,[prevMonth,()=>openFlow('Masuk'),()=>openFlow('Keluar'),diff][i]));
 $('hint').textContent='Klik truk untuk menelusuri transaksi atau gudang untuk melihat '+(latest?'peta stok.':'saldo bulan ini.');
 $('note').textContent='Gerak truk hanya ilustrasi. Indikator di bawah gambar mengikuti posisi stok '+data.date+'.';
 if(!latest)link('Ke posisi laporan',data.date,home);
 link('Stok di atas 1 tahun',short(age.rows.find(x=>x.n==='>1 tahun')?.v||0),()=>chart(age,age.title,Math.max(0,age.rows.findIndex(x=>x.n==='>1 tahun'))));
 if(ev)link('Prioritas evaluasi',short(ev.rows.reduce((s,r)=>s+r.v,0)),()=>chart(ev));

 link('Penyerapan kumulatif',short(tank.rows.reduce((s,r)=>s+r.v,0)),()=>chart(tank));
 link('Nonpenyelenggara',short(pair.rows.reduce((s,r)=>s+r.v,0)),()=>chart(pair));
 link('Selisih terhadap MB5B',rp(check.more[0].rows[0].v),()=>chart(check.more[0]));shortcuts();
}
function geography(){
 area=state.area||'';let a=areas.find(x=>x.k===area);showSvg(mapView());
 heading(a?area:'Stok menurut MB5B',rp(a?a.s:sum(D)),a?'Pilih gudang atau cari kode plant.':'Pilih area pada peta atau daftar.');
 q('#art').querySelectorAll('[data-pick]').forEach(el=>activate(el,()=>region(areas[+el.dataset.pick].k)));
 if(!a){
  launch('weekly','Riwayat gudang');launch('minimum','Pemeriksaan batas');areas.forEach(x=>tile(x.k+' · '+distinct(x.d,1)+' gudang',rp(x.s),()=>region(x.k)));
  link('Saldo per lokasi',fmt(stock.rows.length)+' lokasi',()=>chart(stock));
  if(stock.more)link('Komposisi material',stock.more[0].rows.length+' kategori',()=>chart(stock.more[0]));
  link('Saldo mutasi dibanding MB5B',rp(check.more[0].rows[0].v),()=>chart(check.more[0]));
  for(const f of flow.more||[])link(f.title,fmt(f.rows.length)+' bulan',()=>chart(f));
 }else{
  const sites=groups(a.d,1);
  filter('Cari gudang atau plant',term=>drawList(sites.filter(x=>(x.k+' '+x.d.map(r=>r[8]).join(' ')).toLowerCase().includes(term)),x=>tile(x.k,rp(x.s),()=>store(area,x.k))));
  const ag=age.more?.find(x=>x.title.endsWith('· '+area)),tk=tank.rows.findIndex(x=>x.n===area),pa=pair.rows.findIndex(x=>x.n===area);
  if(ag)link('Umur stok · '+area,short(ag.rows.reduce((s,r)=>s+r.v,0)),()=>chart(ag));
  if(tk>=0)link('Penyerapan · '+area,short(tank.rows[tk].v),()=>chart(tank,area+' · penyerapan',tk));
  if(pa>=0)link('Nonpenyelenggara · '+area,short(pair.rows[pa].v),()=>chart(pair,area+' · nonpenyelenggara',pa));
 }
 $('hint').textContent='Klik penanda area untuk membuka gudang.';$('note').textContent='Peta skematis. Penanda mewakili area operasional, bukan koordinat gudang.'
}
function activate(el,fn){el.onclick=e=>{e.stopPropagation();fn()};el.onkeydown=e=>{if(['Enter',' '].includes(e.key)){e.stopPropagation();e.preventDefault();fn()}}}
function material(r){
 const f=data.gi.find(x=>x[0]===r[4]&&x[1]===r[8]);
 modal(r[4],[['Nama',r[5]],['Gudang',r[1]],['Plant',r[8]],['Kategori',r[2]],['Subkategori',r[9]],['Kuantitas',fmt(r[6],6)+' '+r[7]],['Nilai',rp(r[3])],...(f?[['Pola',f[2]],['GI aktual',fmt(f[3])],['Frekuensi per tahun',fmt(f[5])],['Interval (bulan)',f[3]?fmt(f[6]):'Tidak ada pemakaian']]:[])])
}
function inventory(){
 ({area,wh,cat,sub}=state);let d=D.filter(x=>x[0]===area&&x[1]===wh);cats=groups(d,2);items=d.filter(r=>(!cat||r[2]===cat)&&(!sub||r[9]===sub));
 showSvg(warehouse());heading(wh,rp(sum(items)),sub||cat||area);
 let useCat=c=>store(area,wh,c);
 for(let el of $('art').querySelectorAll('[data-pick]'))activate(el,()=>useCat(cats[+el.dataset.pick].k));
 for(let el of $('art').querySelectorAll('[data-level]'))activate(el,()=>{let g=cats[+el.dataset.rack];store(area,wh,g.k,groups(g.d,9)[+el.dataset.level].k)});
 if(!cat)cats.forEach(x=>tile(x.k,rp(x.s),()=>useCat(x.k)));
 else if(!sub)groups(items,9).forEach(x=>tile(x.k,rp(x.s),()=>store(area,wh,cat,x.k)));
 else items.slice().sort((a,b)=>b[3]-a[3]).slice(0,8).forEach(x=>tile(x[4],rp(x[3]),()=>material(x)));
 $('hint').textContent='Klik rak, jenis barang, atau baris material untuk membuka rincian.';$('note').textContent='Tiap rak menampilkan hingga tiga subkategori bernilai terbesar. Ikon dan gerak forklift hanya ilustrasi.';
 filter('Cari material di tabel bawah',term=>{
 const list=items.filter(r=>(r[4]+' '+r[5]).toLowerCase().includes(term)).sort((a,b)=>b[3]-a[3]);
 table(['Kode','Material','Plant','Kuantitas','Nilai (Rp)'],list,r=>[r[4],r[5],r[8],fmt(r[6],6)+' '+r[7],fmt(r[3])],material)
 });
 for(let p of new Set(d.map(r=>r[8]))){let i=ev?.rows.findIndex(x=>x.n===p);if(i>=0)link('Prioritas plant '+p,short(ev.rows[i].v),()=>chart(ev,p+' · prioritas',i))}
}
function table(cols,list,values,fn){
 let root=$('sheet');root.hidden=false;root.replaceChildren();const k=searchPage*15;
 let heading=make('div',fmt(list.length)+' baris · Halaman '+(searchPage+1)+'   ',root);
 for(let [label,sign] of [['‹ Sebelumnya',-1],['Berikutnya ›',1]])button(heading,label,()=>{searchPage+=sign;table(cols,list,values,fn);root.scrollTop=0}).disabled=sign<0?!k:k+15>=list.length;
 let tab=make('table','',root),head=make('tr','',make('thead','',tab));cols.forEach(x=>make('th',x,head));
 let body=make('tbody','',tab);list.slice(k,k+15).forEach(r=>{let tr=make('tr','',body);tr.tabIndex=0;activate(tr,()=>fn(r));values(r).forEach(v=>make('td',v,tr))});
}
function siteBoard(v,open){
 const a=$('art'),sel=state.idx,peak=Math.max(1,...v.rows.map(r=>Math.abs(r.v)));
 showSvg('');
 const top=make('div','',a);top.className='siteTop';
 make('b','Semua site ('+v.rows.length+')',top);
 button(top,'Perbesar pilihan',()=>go({...state,zoomSite:true,title:v.rows[sel].n}));
 const grid=make('div','',a);grid.className='siteBoard';
 v.rows.forEach((r,i)=>{
  const b=button(grid,'',()=>onPick(i));b.setAttribute('aria-pressed',sel===i);b.title=r.n+' · '+rp(r.v);
  const pic=make('span','',b),n=r.v?Math.max(1,Math.round(9*Math.abs(r.v)/peak)):0;
  let boxes='';
  for(let j=0;j<n;j++)boxes+='<g transform="translate('+(6+19*(j%3))+' '+(40-13*Math.floor(j/3))+')"><path fill="currentColor" d="M0 0h16v12H0z M0 0l4-4h16v12l-4 4V0z"/><path fill="#fff" opacity=".35" d="M0 0l4-4h16l-4 4zM6 0h3v12H6z"/><path fill="#082c47" opacity=".25" d="M16 0l4-4V8l-4 4z"/></g>';
  pic.innerHTML='<svg aria-hidden="true" viewBox="0 0 72 62"><path fill="#b17842" d="M1 53h62l8-8v6l-8 8H1z"/><path fill="#ebc38c" d="M1 53l8-9h62l-8 9z"/>'+boxes+'</svg>';
  pic.style.color=colors[i%6];make('span',r.n,b);make('b',short(r.v),b);
  const line=make('i','',b);line.style.width=100*Math.abs(r.v)/peak+'%';line.style.background=colors[i%6];
 });
 $('hint').textContent='Klik site untuk melihat nilainya. Klik lagi untuk membuka rincian.';
 $('note').textContent='Panjang garis menunjukkan nilai relatif terhadap site terbesar. Palet kosong berarti nilai nol.';
}

function report(){
 const v=state.v,r=v.rows[state.idx],k=v.kind,explain=i=>{let x=v.rows[i];if(x)modal(x.n,[[v.caption,amount(x)],...x.info])};
 const amount=x=>k==='belt'?fmt(x.v)+' pasangan':k==='check'?fmt(x.v,6):rp(x.v);
 const open=i=>{
  let x=v.rows[i];if(!x)return;
  if(state.action)return state.action(i);
  if(k==='belt'){
    if(!x.v)return explain(i);
    let d=data.gi.filter(f=>f[2]===x.n),m=new Map;
    for(let f of d)m.set(f[1],(m.get(f[1])||0)+1);
    let plants=[...m].sort((a,b)=>b[1]-a[1]);go({mode:'gi',title:x.n,plants,d});return
  }
  if(k==='site'||k==='flag'){
   const plant=k==='site'?x.code:x.n,d=D.find(t=>t[8]===plant);
   if(d)return store(d[0],d[1]);
   if(areas.some(a=>a.k===x.n))return region(x.n)
  }
  if(k==='age'&&v===age){
   const a=x.info.map(([n,s])=>({n,v:Number(s.replace(/[^0-9,-]/g,'').replace(',','.')),info:[]}));
   if(a.length)return chart({title:x.n,kind:'stock',rows:a,note:'Pilih area untuk melihat daftar gudang pada tanggal laporan.',caption:x.n},x.n,0,{action:j=>region(a[j].n)})
  }
  if(k==='tank'&&v===tank||k==='pair'){
   const loc=(k==='tank'?data.absorb:data.non).filter(t=>t[0]===x.n).sort((a,b)=>b[2]-a[2]);
   if(loc.length)return chart({siteList:true,title:x.n+' · '+v.title,kind:'stock',caption:v.caption,note:'Pilih nilai lokasi untuk melihat rinciannya.',rows:loc.map(t=>({n:t[1].replace('BIMA Site ',''),v:t[2],info:[[k==='tank'?'Target':'Saldo awal',rp(t[3])],['Area',x.n]]}))})
  }
  if(k==='balance'&&i===0)return chart(check);
  if(k==='check'){const match=D.find(t=>t[8]===x.code&&t[4]===x.n);if(match)return material(match)}
  if(v===stock.more?.[0]||v===ev?.more?.[0]){
    const a=groups(D.filter(t=>t[2]===x.n),0);
    if(a.length)return chart({kind:'stock',title:'Saldo inventory · '+x.n,caption:'Saldo kategori',note:'Saldo inventory per area. Pilih area untuk membuka daftar gudang.',rows:a.map(t=>({n:t.k,v:t.s,info:[]}))},x.n,0,{action:j=>region(a[j].k)})
  }
  explain(i)
 };
 showCanvas(v,state.idx,i=>{if(i===idx)open(i);else go({...state,idx:i,title:v.rows[i].n,scroll:0,term:''})});
 $('note').textContent=v.note;$('hint').textContent='Klik objek untuk memilih. Klik pilihan aktif untuk melihat detail. Geser untuk memutar.';
 if(v.siteList){
  $('period').setAttribute('aria-label','Pilih site');
  if(!state.zoomSite){
   onPick=i=>{if(i===state.idx)return open(i);state.idx=i;render()};
   siteBoard(v,open);
  }else{
   button($('cards'),'Lihat semua '+v.rows.length+' site',()=>{state.zoomSite=false;render()});
   $('note').textContent='Pilih site lain dari daftar di atas atau kembali ke semua site.';
  }
 }
 if(r){
  heading(r.n,'',r.code||'');
  tile(k==='belt'?'Buka daftar material dan plant':v.caption,amount(r),()=>open(idx));r.info.forEach(([key,val])=>tile(key,val,()=>{if(areas.some(a=>a.k===key))region(key);else explain(idx)}));
  if(v.rows.length>1){
   let s=$('period');s.hidden=false;s.replaceChildren();v.rows.forEach((x,i)=>s.add(new Option(x.n+(x.code?' · '+x.code:''),i,false,i===idx)));
   s.onchange=()=>onPick(+s.value)
  }
 }else heading('Tidak ada data','','Tidak ada baris pada pilihan ini.');
 if(k==='check'||k==='balance')launch('qc','Termasuk baris nol');
 if(k==='pair'){launch('plan','Rencana 30 hari');launch('non','Buka histori');launch('diff','Lihat cakupan')}
 if(k==='tank')launch('ser','Realisasi bulanan');
 if(k==='balance')link('Selisih per material',check.rows.length+' baris',()=>chart(check));
 if(k==='check')link('Selisih nilai total',rp(check.more[0].rows[0].v),()=>chart(check.more[0]));
 if(k==='belt'&&ev)link('Prioritas evaluasi',short(ev.rows.reduce((a,b)=>a+b.v,0)),()=>chart(ev));
 if(k==='age'&&v===age)link('Realisasi penyerapan',short(tank.rows.reduce((a,b)=>a+b.v,0)),()=>chart(tank));
 for(const x of v.more||[])link(x.title,x.rows.length+' '+(x.kind==='age'?'kelompok':x.kind==='tank'||x.kind==='site'?'lokasi':'rincian'),()=>chart(x));
}
function giDetail(){
 const {plants,d}=state;let v={kind:'stock',rows:plants.map(([n,v])=>({n,v,info:[]}))};
 function focus(i){idx=i;draw();$('filter').value=plants[i][0];$('filter').oninput()}
 showCanvas(v,0,focus);heading(state.title,fmt(d.length)+' pasangan','Klik plant untuk menyaring tabel di bawah. '+data.periodeGI+'');
 filter('Cari plant atau material',term=>{let a=d.filter(t=>(t[1]+' '+t[0]+' '+t[4]).toLowerCase().includes(term));let found=new Map;for(let t of a)found.set(t[1],(found.get(t[1])||0)+1);drawList(plants.filter(([p])=>found.has(p)).map(([p])=>[p,found.get(p)]),([p,n])=>tile(p,fmt(n)+' pasangan',()=>focus(plants.findIndex(x=>x[0]===p))));
 table(['Material','Nama','Plant','GI aktual','Frekuensi/tahun','Interval (bulan)'],a,t=>[t[0],t[4],t[1],fmt(t[3]),fmt(t[5]),t[3]?fmt(t[6]):'Tidak ada GI'],t=>{let m=D.find(x=>x[4]===t[0]&&x[8]===t[1]);if(m)material(m);else modal(t[0],[['Plant',t[1]],['Nama',t[4]],['GI aktual',fmt(t[3])]])})});
 $('hint').textContent='Jumlah pasangan material dan plant';$('note').textContent=belt.note
}
function render(reverse=false){
 const s=state;counter=0;searchPage=s.page||0;month=s.month??month;
 for(let k of ['head','cards','links','sheet','trail','art'])$(k).replaceChildren();
 $('filter').hidden=$('sheet').hidden=$('period').hidden=true;$('filter').value=s.term||'';$('hint').textContent='';$('note').textContent='';
 $('date').textContent='BIMA   /   '+data.date;
 if(historyStack.length){button($('trail'),'‹ Kembali',()=>back(historyStack.length-1));historyStack.forEach((x,i)=>{if(i===0||i>=historyStack.length-2){button($('trail'),x.title,()=>back(i));make('span','›',$('trail'))}})}
 make('span',historyStack.length?s.title:'Klik gudang untuk membuka peta atau pilih truk untuk melihat arus barang.',$('trail'));
 $('trail').hidden=!historyStack.length;
 q('h1').textContent=s.mode==='start'?'Persediaan dan arus barang':s.mode==='chart'?s.v.title:s.title;
 if(s.mode==='start'){
  $('period').replaceChildren();flow.rows.forEach((x,i)=>$('period').add(new Option(x.n,i)));$('period').onchange=()=>go({...root(),month:+$('period').value});start()
 }else if(s.mode==='map'||s.mode==='region')geography();else if(s.mode==='store')inventory();else if(s.mode==='gi')giDetail();else if(s.mode==='extra')morePage();else report();
 fsn();window.scrollTo(0,reverse?s.windowY||0:0);q('aside').scrollTop=s.scroll||0;$('sheet').scrollTop=s.offset||0;
 $('art').classList.toggle('paused',!run);$('home').disabled=false;controls();
 if(!reduced){$('scene').style.transformOrigin=origin;$('scene').animate([{opacity:.35,transform:'scale('+(reverse?1.04:.935)+') translateY(5px)'},{opacity:1,transform:'none'}],{duration:390,easing:'cubic-bezier(.16,1,.3,1)'})}
}
$('motion').onclick=()=>{run=!run;$('art').classList.toggle('paused',!run);controls()};
$('angle').onclick=()=>{flat=!flat;controls()};$('home').onclick=()=>{flat=false;depth=.23;home()};
window.addEventListener('keydown',e=>{if(e.key==='Escape'&&!$('modal').open&&historyStack.length)back(historyStack.length-1)});
function hit(e){let r=cv.getBoundingClientRect();return hits.find(o=>Math.abs(e.clientX-r.left-o.x)<=o.dx&&Math.abs(e.clientY-r.top-o.y)<=o.dy)}
cv.onpointerdown=e=>{drag={x:e.clientX,y:e.clientY,d:depth};cv.setPointerCapture(e.pointerId)};
cv.onpointermove=e=>{if(drag&&!flat){depth=Math.max(-.38,Math.min(.38,drag.d+(e.clientX-drag.x)*.004));draw()}cv.style.cursor=hit(e)?'pointer':'grab'};
cv.onpointerup=e=>{let obj=hit(e);if(drag&&obj&&Math.hypot(e.clientX-drag.x,e.clientY-drag.y)<8)onPick(obj.id);drag=null};cv.onpointercancel=()=>drag=null;
home();new ResizeObserver(resize).observe(cv)
</script></html>
"""
    return template.replace("__STATE__",json.dumps(payload,ensure_ascii=False,default=str,allow_nan=False,separators=(",",":")).replace("<",r"\u003c"))

def baca_paket(files,info,compatible=False):
    import json,zipfile
    sources=[];archive={}
    for f in files:
        if not f.name.lower().endswith(".zip"):
            sources.append(f)
            continue
        with zipfile.ZipFile(f) as z:
            if "arsip.json" not in z.namelist() or z.getinfo("arsip.json").file_size>50_000_000:
                raise ValueError("Gunakan ZIP input BIMA atau file Excel biasa.")
            archive=json.loads(z.read("arsip.json"))
            for member in z.infolist():
                if member.filename.lower().endswith(".xlsx") and member.file_size<=200_000_000:
                    obj=io.BytesIO(z.read(member));obj.name=member.filename;sources.append(obj)
    if not sources:raise ValueError("Workbook input tidak ditemukan.")
    return baca(sources,info,compatible),archive

def komplit(data,r,cut,arch=None):
    import pandas as pd,numpy as np
    y,m=cut.year,cut.month
    archive=arch or {}
    linked=bool(archive) and str(cut)[:10]=="2026-11-30"
    def grid(k):return archive[k]["rows"]
    def sumcol(d,key,cols):
        return d.groupby(key,as_index=False,dropna=False)[cols].sum(min_count=1)
    def blanknum(x):
        return pd.to_numeric(x.replace("",None),errors="coerce")
    # Hasil bulanan bertanda seperti REKAP SITE, kemudian dibalik untuk KPI.
    ser=r["Serap tahun"][["Area","Site","Tahun","Saldo","BulanIni"]].copy()
    a=data["AwalSerap"].copy()
    a["Tahun"]=blanknum(a.Tahun)
    cols=["M"+str(j) for j in range(1,m)]
    for c in cols:a[c]=blanknum(a[c])
    if cols:ser=ser.merge(sumcol(a,["Area","Site","Tahun"],cols),how="left",on=["Area","Site","Tahun"])
    target=data["Target"]
    for level in ("site","area"):
        keys=A if level=="site" else ["Area"]
        tg=target.loc[target.Site.ne("") if level=="site" else target.Site.eq("")].copy()
        frames=[]
        for j in range(1,m+1):
            u=ser[keys+["Tahun","Saldo"]].copy()
            u["Bulan"]=j
            u["Mutasi"]=ser["M"+str(j)] if j!=m else ser.BulanIni
            frames.append(u)
        panel=pd.concat(frames,ignore_index=True)
        if level=="site":
            d=panel.sort_values(A+["Tahun","Bulan"]).copy()
            d["Akumulasi"]=d.groupby(A+["Tahun"]).Mutasi.cumsum()
            d["SaldoAkhir"]=d.Saldo+d.Akumulasi
            r["Serap per tahun beli"]=d
        panel=sumcol(panel,keys+["Bulan"],["Saldo","Mutasi"])
        tg=tg.melt(keys,["M"+str(j) for j in range(1,m+1)],"Bulan","Target")
        tg["Bulan"]=tg.Bulan.str[1:].astype(int)
        tg["Target"]=blanknum(tg.Target)
        panel=panel.merge(sumcol(tg,keys+["Bulan"],["Target"]),on=keys+["Bulan"],how="outer").sort_values(keys+["Bulan"])
        panel["RealisasiBulan"]=-panel.Mutasi
        panel["Realisasi"]=panel.groupby(keys).RealisasiBulan.cumsum()
        panel["SaldoAkhir"]=panel.Saldo-panel.Realisasi
        panel["CapaianPct"]=100*panel.Realisasi/panel.Target.where(panel.Target>0)
        panel["Skor"]=nilai(panel.Realisasi,panel.Target.fillna(0))
        r["Tren serap "+level]=panel
    # Hanya empat periode per bulan sesuai format sumber. Pertahankan sel kosong.
    w=data["Tren"].copy().melt(["Gudang","Tahun"],var_name="Pekan",value_name="Saldo")
    w["Tahun"]=blanknum(w.Tahun);w["Saldo"]=blanknum(w.Saldo)
    w["Pekan"]=w.Pekan.str[1:].astype(int)
    w["Bulan"]=(w.Pekan-1)//4+1
    w["Minggu"]=(w.Pekan-1)%4+1
    w=w[(w.Tahun<y)|((w.Tahun==y)&(w.Bulan<=m))]
    w=sumcol(w,["Gudang","Tahun","Pekan","Bulan","Minggu"],["Saldo"]).sort_values(["Gudang","Tahun","Pekan"])
    w["PerubahanRp"]=w.groupby(["Gudang","Tahun"]).Saldo.diff()
    r["Tren mingguan"]=w
    r["Mingguan sumber"]=data["Tren"].copy().replace("",np.nan)
    r["Minimum"]=data["Minimum"].copy().replace("",np.nan)
    mapping={"banjarmasin":"BANJARMASIN","berlian":"BJTI","teluklamong":"TTL"}
    mi=data["Minimum"].melt(["Site"],var_name="Bulan",value_name="Ambang")
    mi["Bulan"]=mi.Bulan.str[1:].astype(int);mi=mi[mi.Bulan<=m].copy()
    mi["Gudang"]=mi.Site.map(lambda a:mapping.get(normal(a),str(a).strip().upper()))
    mi["Ambang"]=blanknum(mi.Ambang)
    mi=mi.merge(w.loc[(w.Tahun==y)&(w.Minggu==4),["Gudang","Bulan","Saldo"]],on=["Gudang","Bulan"],how="left")
    mi["Dasar"]="Minggu IV"
    current=r["Inventory"].groupby("Gudang").Nilai.sum()
    mi.loc[mi.Bulan==m,"Saldo"]=mi.loc[mi.Bulan==m,"Gudang"].map(current)
    mi.loc[mi.Bulan==m,"Dasar"]="MB5B"
    mi["KekuranganRp"]=(mi.Ambang-mi.Saldo).clip(lower=0)
    mi["Keterangan"]=np.select([mi.Ambang.isna(),mi.Saldo.isna(),mi.KekuranganRp.gt(0)],["Ambang belum diisi","Saldo tidak tersedia","Tinjau pengadaan"],default="Memenuhi ambang")
    r["Kontrol minimum"]=mi
    site=r["Mutasi site"].copy()
    site["Rerata"]=(site.Saldo+site.AkhirITO)/2
    site["Pengeluaran"]=-site.get("Penjualan",pd.Series(0,index=site.index))
    site["Catatan"]=np.where(site.Rerata==0,"Rerata nol, ITO tidak dinilai","Rasio periode berjalan")
    r["Perputaran site"]=site[["Area","Site","Saldo","Akhir","AkhirITO","Rerata","Pengeluaran","ITO","ITOSemua","Catatan"]]
    # Angka bulanan nonpenyelenggara yang sudah ditutup disalin dari riwayat asli.
    if linked:
        lst=[]
        for row in grid("5_4")[4:60]:
            if not row[0] or not row[1]:continue
            for j in range(1,m+1):
                b=3*j
                lst.append([row[0],row[1],j,*row[b-1:b+3]])
        non=pd.DataFrame(lst,columns=A+["Bulan","Awal","PembelianExcel","PenyerapanExcel","Jumlah"])
        r["Arsip non bulanan"]=non
        past=non[non.Bulan<m]
        now=r["Non site"][A+["Awal","PembelianExcel","PenyerapanExcel","Jumlah"]].assign(Bulan=m)
        r["Histori non site"]=pd.concat([past,now],ignore_index=True)
        r["Histori non area"]=sumcol(r["Histori non site"],["Area","Bulan"],["Awal","PembelianExcel","PenyerapanExcel","Jumlah"])
        hist=[]
        for i in range(5,16):
            rows=grid("5_"+str(i));hdr=next(t for t in rows if "Material" in t)
            ix=hdr.index("Area");k=hdr.index("Klasifikasi Umur")
            for t in rows:
                if not str(t[ix]).startswith("Area "):continue
                hist.append([archive["5_"+str(i)]["sheet"],*t[ix:ix+4],t[k],t[k+1] if len(t)>k+2 else None,t[k+2] if len(t)>k+2 else t[k+1]])
        r["Arsip non material"]=pd.DataFrame(hist,columns=["Sheet","Area","Site","Material","Nama","Umur","Qty","Nilai"])
    # PLAN H1–H30 untuk paket asli 26 Nov sampai 25 Des. Tanggal diatur saat unggah.
    start=pd.Timestamp(data.get("_mulai",dt.date(y,m,26)))
    end=start+pd.Timedelta(days=29);cut_stamp=pd.Timestamp(cut)
    pl=data["Plan"].copy();days=["H"+str(i) for i in range(1,31)]
    for c in days:pl[c]=blanknum(pl[c])
    pp=sumcol(pl,["Site","Material"],days)
    pp["Rencana30"]=pp[days].sum(axis=1,min_count=1)
    passed=max(0,min(30,(cut_stamp-start).days+1))
    pp["JatuhTempo"]=pp[days[:passed]].sum(axis=1,min_count=1)
    b=r["Transaksi"]
    bb=b[b.Posting.between(start,min(end,cut_stamp))&b.Gerak.isin(["201","202","281","282"])].copy()
    bb["Pakai"]=-bb.Qty
    actual=sumcol(bb,["Site","Material","Unit"],["Pakai"])
    q=r["Rencana"][A+["Material","Nama","Unit","Sisa"]].copy()
    units=pd.concat([r["Inventory"][["Site","Material","Unit"]],b[["Site","Material","Unit"]]]).drop_duplicates()
    units=units.groupby(["Site","Material"],as_index=False).Unit.agg(lambda a: a.iloc[0] if len(a)==1 else "Periksa satuan")
    q=q.merge(pp[["Site","Material","Rencana30","JatuhTempo"]],on=["Site","Material"],how="outer")
    q=q.merge(units.rename(columns={"Unit":"RefUnit"}),how="left",on=["Site","Material"])
    q["Unit"]=q.RefUnit.fillna(q.Unit).fillna("Tidak tersedia")
    q=q.drop(columns="RefUnit").merge(actual,on=["Site","Material","Unit"],how="left")
    q["Pakai"]=q.Pakai.fillna(0).where(~q.Unit.isin(["Periksa satuan","Tidak tersedia"]) & (passed>0) & (start.year==y))
    q["SelisihQty"]=q.Pakai-q.JatuhTempo
    q["CapaianPct"]=100*q.Pakai/q.JatuhTempo.where(q.JatuhTempo>0)
    q["Keterangan"]=np.select([q.Rencana30.isna(),q.JatuhTempo.isna(),q.Pakai.isna(),q.JatuhTempo.eq(0),q.SelisihQty.lt(0)],["Belum diisi","Belum dijadwalkan","Periksa sumber GI","Target nol","Di bawah rencana"],default="Tercapai")
    q["Mulai"]=start.date().isoformat();q["Sampai"]=end.date().isoformat()
    r["Monitor rencana"]=q
    r["Jadwal asli"]=pl
    r["Rencana baru"]=r["Rencana baru"].merge(pp[["Site","Material","Rencana30"]],on=["Site","Material"],how="left")
    r["Rencana baru"].loc[r["Rencana baru"].Rencana30.isna(),days]=np.nan
    r["Rencana baru"]=r["Rencana baru"].drop(columns="Rencana30")
    r["Rencana"].loc[r["Rencana"][days].sum(axis=1).eq(0)&~r["Rencana"].set_index(["Site","Material"]).index.isin(pp[pp.Rencana30.notna()].set_index(["Site","Material"]).index),days]=np.nan
    # Kontrol sumber dan rekonsiliasi per kelompok
    tests=[]
    def test(source,ref,metric,refval,web,tol=.01):
        diff=web-refval if pd.notna(web) and pd.notna(refval) else np.nan
        tests.append([source,ref,metric,refval,web,diff,"Belum tersedia" if pd.isna(diff) else "Cocok" if abs(diff)<=tol else "Selisih"])
    if linked:
        for j in range(4):
            key="Area "+str(j+1)
            k=r["Kinerja area"].set_index("Area").reindex([key]).iloc[0];t=grid("1_1")[72+j]
            for col,label,ind,sign in [("O","Realisasi",14,-1),("AE","Target",30,1),("AV","Skor",47,1)]:
                test("Penyerapan","REKAP NILAI SITE & AREA "+col+str(73+j),key+" "+label,t[ind]*sign if t[ind]!=None else None,k[label])
            t=grid("5_4")[69+j];n=r["Non area"].set_index("Area").reindex([key]).iloc[0]
            for c,k,ind in [("AH","PembelianExcel",33),("AI","PenyerapanExcel",34),("AJ","Jumlah",35),("AH","Pembelian",33),("AI","Penyerapan",34)]:
                test("Nonpenyelenggara","PENYERAPAN BULANAN "+c+str(70+j),key+" "+k,t[ind],n[k])
            a,b0,c=[(13,8,"I13"),(17,11,"L17"),(25,14,"O25"),(18,17,"R18")][j]
            test("Monitoring","Pivot Persediaan "+c,key,grid("3_4")[a-1][b0],r["Inventory"].loc[r["Inventory"].Area==key,"Nilai"].sum())
        for i in range(1,4):
            name,amount=grid("2_5")[i][1:3]
            test("Persediaan","Minimum Stock C"+str(i+1),name,amount,mi.loc[mi.Site.eq(name)&mi.Bulan.eq(4),"Ambang"].mean())
        for i in range(1,12):
            test("Monitoring","3. Mutasi Persediaan Z"+str(i+2),BULAN[i-1],grid("3_3")[i+1][25],r["Mutasi bulanan"].iloc[i-1].Akhir)
        for i,label in enumerate(UMUR):
            test("Umur","Update Dashboard Persediaan "+"QRSTU"[i]+"69",label,grid("4_3")[68][16+i],r["Umur"].loc[r["Umur"].Umur.eq(label),"Jumlah"].sum())
        for j,t in enumerate(grid("3_3")[2:66],3):
            if t[10] and isinstance(t[17],(float,int)):
                test("Monitoring","3. Mutasi Persediaan R"+str(j),str(t[10])+" ITO",t[17],site.loc[site.Site==t[10],"ITO"].mean(),1e-6)
        for j,t in enumerate(grid("1_1")[72:76],1):
            for i in range(1,12):
                z=r["Tren serap area"]
                test("Penyerapan","REKAP NILAI SITE & AREA "+chr(68+i)+str(j+72),"Area "+str(j)+" "+BULAN[i-1],-t[i+3] if t[i+3]!=None else None,z.loc[(z.Area=="Area "+str(j))&(z.Bulan==i),"Realisasi"].mean())
        for j in range(1,12):
            for i in range(4):
                n=r["Histori non area"];a="Area "+str(i+1)
                z=n[(n.Area==a)&(n.Bulan==j)]
                ref=grid("5_4")[69+i]
                for ix,c in enumerate(["PembelianExcel","PenyerapanExcel","Jumlah"]):
                    cno=3*j+ix+1
                    let=chr(64+cno) if cno<27 else "A"+chr(64+cno-26)
                    if j!=11:test("Nonpenyelenggara","PENYERAPAN BULANAN "+let+str(70+i),a+" "+BULAN[j-1]+" "+c,ref[cno-1],z[c].sum(min_count=1))
        invref=pd.DataFrame(grid("4_5")[1:],columns=["Material","Nama","Unit","Plant","Qty","Nilai","Jenis","Kunci","Harga","Sisa","BedaQty","L"])
        invref["Baris"]=invref.index+2
        invref=invref[invref.Material.notna()]
        rec=r["Semua selisih"]
        match=rec.merge(invref[K+["Baris","BedaQty"]].rename(columns={"BedaQty":"KolomK"}),on=K,how="left")
        r["Semua selisih"]=match
        test("Umur","INV kolom K","Kunci tanpa pasangan",0,match.Baris.isna().sum())
        test("Umur","INV kolom K","Beda kuantitas di atas toleransi",0,(match.KolomK-match.BedaQty).abs().gt(.000001).sum())
        for i in range(1,12):
            dat=grid("2_2")
            ref=next((t for t in dat if t[3]=="Total" and t[4]==y),None)
            if ref is not None:
                z=w[(w.Bulan==i)&(w.Minggu==4)&(w.Tahun==y)]
                if z.Saldo.notna().any():test("Persediaan","Data new · W"+str(i*4),BULAN[i-1]+" minggu IV",ref[i*4+4],z.Saldo.sum(min_count=1))
    test("Internal","Saldo akhir mutasi","MB5B vs mutasi",r["Inventory"].Nilai.sum(),r["Mutasi bulanan"].iloc[-1].Akhir)
    test("Internal","Umur","MB5B vs umur",r["Inventory"].Nilai.sum(),r["Umur"].Jumlah.sum())
    r["Validasi"]=pd.DataFrame(tests,columns=["Sumber","Referensi","Indikator","Acuan","Web","Beda","Hasil"])
    return r

def arsip_sumber(archive):
    import pandas as pd
    if not archive:
        st.info("Pakai paket ZIP November untuk melihat salinan nilai sumber.")
        return
    def label(k):return str(k.split("_")[0])+" · "+archive[k]["sheet"]
    key=st.selectbox("Sheet Excel asli", [k for k in archive if archive[k]["rows"]],format_func=label)
    a=archive[key]
    st.caption(a["file"]+" · Salinan nilai terakhir yang disimpan. Filter atau koreksi input tidak mengubah arsip.")
    def letter(n):
        s=""
        while n:
            n,x=divmod(n-1,26);s=chr(65+x)+s
        return s
    d=pd.DataFrame(a["rows"])
    d.columns=[letter(i+1) for i in range(len(d.columns))]
    d.index+=1
    term=st.text_input("Cari isi arsip",key="cari_arsip"+key).strip()
    if term:d=d[d.fillna("").astype(str).apply(lambda c:c.str.contains(term,case=False,regex=False)).any(axis=1)]
    st.dataframe(d.fillna("").astype(str),height=445,width="stretch")
    st.caption("Nomor paling kiri mengikuti baris Excel. Arsip berisi nilai sel, tanpa objek grafik, rumus aktif atau format pivot.")
    if st.button("Siapkan salinan nilai"):
        st.download_button("Unduh nilai sheet",ekspor({"Nilai":d.rename_axis("Baris").reset_index()}),"Arsip_"+key+".xlsx")


def main():
    st.set_page_config(page_title="BIMA | Monitoring persediaan", layout="wide")
    gaya()
    vis_style()
    desain()
    ss = st.session_state

    def reset():
        for k in ("hasil", "data", "archive","mulai","unduh", "pilihan", "nav", "cut", "sim"):
            ss.pop(k, None)
        ss.versi = ss.get("versi", 0) + 1

    ready = "hasil" in ss
    if not ready:
        html(
            '<div class="mast"><strong>BIMA</strong><span>Manajemen persediaan</span><small>'
            + ("Simulasi · " if ss.get("sim") else "")
            + (periode(ss.cut) if ready else "Laporan bulanan · v6.0")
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
                "Paket lengkap ZIP atau file Excel", type=["zip","xlsx"], accept_multiple_files=True
            )
            st.caption(
                "Unggah satu file BIMA gabungan. Visualisasi FSN (F, M, S, N) menggunakan Input_GI, Input_MP dan Input_ParamGI. File BIMA lama tetap bisa dipakai untuk laporan stok."
            )
            st.caption("Untuk perbandingan lima sumber, unggah Input_BIMA_2026-11-30.zip langsung tanpa diekstrak. Gunakan satu paket per periode.")
            mulai=st.date_input("Tanggal H1 rencana 30 hari",dt.date(cut.year,cut.month,26),format="DD/MM/YYYY")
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
                    data,archive = (contoh(),{}) if demo else baca_paket(files, st.write, kompatibel)
                    status.update(label="Menghitung saldo dan mencocokkan transaksi")
                    result = hitung(data, cut,archive,mulai)
                    ss.update(data=data,archive=archive,mulai=mulai, hasil=result, cut=cut, sim=demo)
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
    import streamlit.components.v1 as components
    if ss.get("sim"):
        st.info("Simulasi menggunakan data contoh.")
    if any(r["Kontrol"].Catatan.str.startswith("Sumber kosong")):
        st.warning("Ada sumber kosong. Cek tabel Kontrol pada alat data.")
    if abs(last.Akhir-r["Inventory"].Nilai.sum())>1:
        st.warning("Saldo mutasi dan MB5B berbeda. Periksa periode dan saldo awal.")
    if cut.day != calendar.monthrange(cut.year,cut.month)[1]:
        st.caption("Posisi stok belum mencapai akhir bulan.")
    st.markdown("<style>div[data-testid=stMainBlockContainer]{padding-top:3.1rem!important}div[data-testid=stVerticalBlock]{gap:.6rem}</style>",unsafe_allow_html=True)
    if not ss.get("archive"):
        st.caption("Tanpa arsip sumber. Untuk riwayat nonpenyelenggara dan validasi lima Excel, gunakan paket ZIP.")
    elif str(cut)[:10]!="2026-11-30":
        st.warning("Arsip pembanding hanya untuk 30 November 2026. Validasi lintas periode dinonaktifkan.")
    dashboard=ruang_data(r,cut)
    components.html(dashboard,height=1030,scrolling=True)
    with st.expander("Alat data dan unduhan"):
        st.caption("HTML mencakup data internal, termasuk kode, nama material dan nilai persediaan. Simpan di perangkat yang disetujui.")
        c1,c2=st.columns(2)
        c1.download_button("Simpan tampilan interaktif",dashboard.encode("utf-8"),f"BIMA_{cut}.html",mime="text/html")
        c2.button("Ganti data",on_click=reset)
        mode=st.selectbox("Keperluan",["Pilih tindakan","Arsip lima Excel","Lihat tabel sumber dan hasil","Ekspor Excel","Koreksi input","Tabel pivot","Filter detail GI","Telusuri keputusan per material","Simpan animasi terminal","Simpan grafik batang","Template rencana penyerapan"])
        if mode=="Arsip lima Excel":
            arsip_sumber(ss.get("archive"))
        elif mode=="Lihat tabel sumber dan hasil":
            detail(r,{"data":list(r)},"data")
        elif mode=="Ekspor Excel":
            unduh_excel(r,ss,cut)
        elif mode=="Koreksi input":
            koreksi(ss,cut)
        elif mode=="Tabel pivot":
            pivot(r["Inventory"],cut)
        elif mode=="Filter detail GI":
            panel_pola(r,cut)
        elif mode=="Telusuri keputusan per material":
            panel_evaluasi(r,cut)
        elif mode in ["Simpan animasi terminal","Simpan grafik batang"]:
            st.download_button("Unduh HTML",grafik_3d(r["Inventory"],cut,r,mode=="Simpan animasi terminal").encode("utf-8"),"BIMA_visual.html",mime="text/html")
        elif mode=="Template rencana penyerapan":
            st.download_button("Unduh template",ekspor({"Plan":r["Rencana baru"]},True),"Rencana.xlsx")

def koreksi(ss,cut):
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
                    result = hitung(new, cut,ss.get("archive"),ss.get("mulai"))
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

def unduh_excel(r,ss,cut):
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
    if n in ("Semua selisih","Monitor rencana","Kontrol minimum","Validasi"):
        c="Hasil" if n=="Validasi" else "Keterangan"
        opts=st.multiselect("Status pemeriksaan",list(v[c].dropna().unique()),key="stat"+n)
        if opts:v=v[v[c].isin(opts)]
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
        f"{angka_id(len(v), 0)} baris  ·  Nilai uang dalam rupiah. Filter berlaku untuk tabel ini. Total mencakup semua halaman hasil filter."
    )
    if n in ["Semua selisih","Monitor rencana","Kontrol minimum","Validasi","Perputaran site","Arsip non material","Jadwal asli","Tren mingguan","Histori non area","Histori non site","Tren serap site","Tren serap area","Serap per tahun beli","Arsip non bulanan"]:
        st.dataframe(v,width="stretch",hide_index=True,height=440)
    else:
        tampil(v,n)
    if len(v) and st.button("Siapkan CSV tabel terfilter"):
        csv = v.copy()
        for c in csv.select_dtypes(include=["object", "string"]):
            csv[c] = csv[c].astype(str).str.replace(r"^([=+@-])", r"'\1", regex=True)
        st.download_button(
            "Unduh CSV", csv.to_csv(index=False).encode("utf-8-sig"), n + ".csv"
        )


if __name__ == "__main__":
    main()
