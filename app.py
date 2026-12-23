"""Cek Bentrok Peserta - versi sederhana.

Upload daftar peserta (template Detail Peserta + kolom Tanggal Pendidikan)
-> "Data saved" + daftar PN yang bentrok (sudah terdaftar di program lain
pada tanggal yang sama, dari akademi mana pun).

Database:
- Uji coba: SQLite (file bentrok.db), tanpa setting apa pun.
- Dipakai bersama: isi Secrets DATABASE_URL dengan alamat PostgreSQL (Supabase).
"""
import io
import os
import re
from datetime import date, datetime, timedelta

import pandas as pd
import streamlit as st
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation
from sqlalchemy import create_engine, text

AKADEMI = ["BEA", "LEA", "MBA", "REA", "RMA", "TIA", "WBA"]
KOTA = ["Medan", "Pekanbaru", "Padang", "Palembang", "Bandar Lampung", "Jakarta 1", "Jakarta 2", "Jakarta 3",
        "Bandung", "Semarang", "Yogyakarta", "Surabaya", "Malang", "Denpasar", "Banjarmasin", "Makassar",
        "Manado", "Jayapura"]
REGIONAL = [f"Region {i:02d} {k}" for i, k in enumerate(KOTA, 1)]
KOLOM = ["No", "Kel", "Peran", "Nama", "PN", "Asal", "Regional", "Unit Kerja", "Corporate Title", "JG/PG", "JK",
         "Tanggal Pendidikan"]
SIMPAN = {"Kel": "kel", "Peran": "peran", "Asal": "asal", "Regional": "regional", "Unit Kerja": "uker",
          "Corporate Title": "corporate_title", "JG/PG": "jgpg", "JK": "jk"}


# ---------- database ----------
@st.cache_resource
def mesin():
    url = os.environ.get("DATABASE_URL")
    if not url:
        try:
            url = st.secrets["DATABASE_URL"]
        except Exception:
            url = "sqlite:///bentrok.db"
    for awal in ("postgres://", "postgresql://"):
        if url.startswith(awal):
            url = "postgresql+psycopg://" + url[len(awal):]
    e = create_engine(url, pool_pre_ping=True)
    pg = e.dialect.name == "postgresql"
    pk = "SERIAL PRIMARY KEY" if pg else "INTEGER PRIMARY KEY AUTOINCREMENT"
    with e.begin() as c:
        c.execute(text(f"""CREATE TABLE IF NOT EXISTS program (
            id {pk}, akademi TEXT NOT NULL, nama TEXT NOT NULL, input_oleh TEXT, input_pada TEXT)"""))
        c.execute(text("""CREATE TABLE IF NOT EXISTS peserta (
            program_id INTEGER NOT NULL, pn TEXT NOT NULL, nama TEXT, PRIMARY KEY (program_id, pn))"""))
        c.execute(text("""CREATE TABLE IF NOT EXISTS kehadiran (
            program_id INTEGER NOT NULL, pn TEXT NOT NULL, tanggal DATE NOT NULL,
            PRIMARY KEY (program_id, pn, tanggal))"""))
        c.execute(text("CREATE INDEX IF NOT EXISTS ix_hadir_pn_tgl ON kehadiran (pn, tanggal)"))
    for kol in SIMPAN.values():  # tambah kolom baru ke tabel lama tanpa menghapus data
        try:
            with e.begin() as c:
                c.execute(text(f"ALTER TABLE peserta ADD COLUMN {kol} TEXT"))
        except Exception:
            pass  # kolom sudah ada
    return e


def simpan(akademi, nama, peserta, oleh):
    """peserta: DataFrame dengan kolom PN, Nama, Tanggal (list date), dan kolom SIMPAN."""
    e = mesin()
    with e.begin() as c:
        if e.dialect.name == "postgresql":
            c.execute(text("SELECT pg_advisory_xact_lock(4242)"))  # input bersamaan tetap aman
        pid = c.execute(text("""INSERT INTO program (akademi, nama, input_oleh, input_pada)
            VALUES (:a, :n, :o, :w) RETURNING id"""),
            dict(a=akademi, n=nama, o=oleh, w=datetime.now().isoformat(timespec="seconds"))).scalar()
        kol = list(SIMPAN.values())
        c.execute(text(f"""INSERT INTO peserta (program_id, pn, nama, {', '.join(kol)})
            VALUES (:p, :pn, :nm, {', '.join(':' + k for k in kol)})"""),
            [dict(p=pid, pn=r["PN"], nm=r["Nama"], **{v: r.get(k, "") for k, v in SIMPAN.items()})
             for _, r in peserta.iterrows()])
        c.execute(text("INSERT INTO kehadiran VALUES (:p, :pn, :t)"),
                  [dict(p=pid, pn=r["PN"], t=t) for _, r in peserta.iterrows() for t in r["Tanggal"]])
    return pid, cek(pid)


def cek(pid):
    """PN di program `pid` yang juga ikut program lain pada tanggal yang sama."""
    q = text("""
        SELECT a.pn AS "PN", s.nama AS "Nama", s.uker AS "Unit Kerja", a.tanggal AS "Tanggal bentrok",
               p2.nama AS "Bentrok dengan program", p2.akademi AS "Akademi"
        FROM kehadiran a
        JOIN peserta s ON s.program_id = a.program_id AND s.pn = a.pn
        JOIN kehadiran b ON b.pn = a.pn AND b.tanggal = a.tanggal AND b.program_id <> a.program_id
        JOIN program p2 ON p2.id = b.program_id
        WHERE a.program_id = :p
        ORDER BY a.pn, a.tanggal""")
    with mesin().connect() as c:
        return pd.read_sql(q, c, params=dict(p=pid))


def semua():
    q = text("""SELECT p.id AS "ID", p.akademi AS "Akademi", p.nama AS "Program",
                MIN(k.tanggal) AS "Mulai", MAX(k.tanggal) AS "Selesai",
                COUNT(DISTINCT k.tanggal) AS "Hari", COUNT(DISTINCT k.pn) AS "Peserta",
                p.input_oleh AS "Input oleh", p.input_pada AS "Input pada"
             FROM program p JOIN kehadiran k ON k.program_id = p.id
             GROUP BY p.id, p.akademi, p.nama, p.input_oleh, p.input_pada
             ORDER BY MIN(k.tanggal) DESC""")
    with mesin().connect() as c:
        return pd.read_sql(q, c)


# ---------- baca file ----------
def rapikan_pn(v):
    s = str(v).strip()
    if s.endswith(".0"):
        s = s[:-2]
    s = "".join(ch for ch in s if ch.isdigit())
    return s.zfill(8) if s else ""


def satu_tanggal(s):
    s = s.strip()
    for fmt in ("%d/%m/%Y", "%d-%m-%Y", "%d.%m.%Y", "%Y-%m-%d", "%d/%m/%y"):
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            pass
    raise ValueError(f"tanggal '{s}' tidak dikenali (pakai format 11/01/2027)")


def baca_tanggal(v):
    """Isi sel -> list tanggal. Bisa: tanggal Excel, '11/01/2027',
    '11/01/2027 - 13/01/2027' (rentang), atau '12/01/2027, 14/01/2027' (tidak berurutan)."""
    if isinstance(v, (datetime, pd.Timestamp)):
        return [v.date()]
    if isinstance(v, date):
        return [v]
    hasil = []
    for bagian in re.split(r"[;,\n]+", str(v)):
        bagian = bagian.strip()
        if not bagian:
            continue
        m = re.split(r"\s+(?:-|–|s\.?d\.?|sampai)\s+", bagian, flags=re.I)
        if len(m) == 2:
            a, b = satu_tanggal(m[0]), satu_tanggal(m[1])
            if b < a:
                raise ValueError(f"rentang '{bagian}' terbalik")
            hasil += [a + timedelta(d) for d in range((b - a).days + 1)]
        else:
            hasil.append(satu_tanggal(bagian))
    return sorted(set(hasil))


def baca_file(f):
    """Kembalikan (peserta, info). Kolom wajib: PN, Nama, Tanggal Pendidikan."""
    mentah = pd.read_excel(f, header=None, dtype=object) if f.name.lower().endswith("xlsx") \
        else pd.read_csv(f, header=None, dtype=object)
    baris = next((i for i in range(min(15, len(mentah)))
                  if "pn" in [str(x).strip().lower() for x in mentah.iloc[i]]), None)
    if baris is None:
        raise ValueError("Header 'PN' tidak ditemukan. Pakai template.")
    df = mentah.iloc[baris + 1:].copy()
    df.columns = [str(x).strip() for x in mentah.iloc[baris]]
    kol = {c.lower(): c for c in df.columns}
    for wajib in ("pn", "nama", "tanggal pendidikan"):
        if wajib not in kol:
            raise ValueError(f"Kolom '{wajib.title()}' tidak ditemukan. Pakai template.")
    df = df.rename(columns={kol[k.lower()]: k for k in KOLOM if k.lower() in kol})
    df["PN"] = df["PN"].map(lambda v: "" if pd.isna(v) else rapikan_pn(v))
    df = df[df["PN"] != ""].copy()
    if df.empty:
        raise ValueError("Tidak ada PN di file.")
    df["Tanggal Pendidikan"] = df["Tanggal Pendidikan"].ffill()  # cukup diisi di baris pertama
    salah, tgl = [], []
    for _, r in df.iterrows():
        try:
            t = baca_tanggal(r["Tanggal Pendidikan"]) if pd.notna(r["Tanggal Pendidikan"]) else []
            if not t:
                raise ValueError("tanggal kosong")
        except ValueError as ex:
            salah.append(f"PN {r['PN']}: {ex}")
            t = []
        tgl.append(t)
    if salah:
        raise ValueError("Tanggal Pendidikan bermasalah → " + "; ".join(salah[:5]))
    df["Tanggal"] = tgl
    for k in ["Nama"] + list(SIMPAN):
        df[k] = df[k].map(lambda v: "" if pd.isna(v) else str(v).strip()) if k in df else ""
    dobel = df[df["PN"].duplicated(keep=False)]["PN"].unique().tolist()
    return df.drop_duplicates("PN"), dobel


def template():
    wb = Workbook()
    ws = wb.active
    ws.title = "Peserta"
    tepi = Side(style="thin", color="BFBFBF")
    ws.append(KOLOM)
    for i, c in enumerate(ws[1], 1):
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="0857C3")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = Border(tepi, tepi, tepi, tepi)
    for kol, w in zip("ABCDEFGHIJKL", [5, 6, 20, 26, 11, 14, 24, 26, 18, 13, 5, 30]):
        ws.column_dimensions[kol].width = w
    for r in range(2, 202):
        ws[f"E{r}"].number_format = "@"  # PN sebagai teks supaya nol di depan aman
        ws[f"L{r}"].number_format = "@"
    for rumus, sel in ((f'"{",".join(REGIONAL)}"', "G2:G201"), ('"L,P"', "K2:K201")):
        dv = DataValidation(type="list", formula1=rumus, allow_blank=True)
        ws.add_data_validation(dv)
        dv.add(sel)
    ws.freeze_panes = "A2"
    p = wb.create_sheet("Petunjuk")
    for baris in [["Petunjuk pengisian"], [],
                  ["Kolom wajib", "Nama, PN, Tanggal Pendidikan"],
                  ["PN", "8 digit, contoh 00012345 (nol di depan boleh tidak ditulis)"],
                  ["Tanggal Pendidikan", "Cukup diisi di baris pertama kalau semua peserta tanggalnya sama"],
                  ["  Satu hari", "11/01/2027"],
                  ["  Berurutan", "11/01/2027 - 13/01/2027"],
                  ["  Tidak berurutan", "12/01/2027, 14/01/2027"],
                  ["Sheet", "Isi di sheet 'Peserta'. Satu file = satu program."]]:
        p.append(baris)
    p["A1"].font = Font(bold=True, size=13, color="0857C3")
    p.column_dimensions["A"].width = 22
    p.column_dimensions["B"].width = 70
    b = io.BytesIO()
    wb.save(b)
    return b.getvalue()


# ---------- tampilan ----------
st.set_page_config(page_title="Cek Bentrok Peserta", page_icon="📅", layout="wide")
st.title("Cek Bentrok Peserta")
tab1, tab2 = st.tabs(["Input peserta", "Semua program"])

with tab1:
    k = st.session_state.setdefault("form", 0)  # angka ini naik = semua isian kosong lagi

    def form_baru():
        st.session_state.form += 1
        st.session_state.pop("hasil", None)

    c0, c00 = st.columns(2)
    c0.download_button("Download template", template(), "Template Peserta.xlsx")
    c00.button("🔄 Upload file baru", on_click=form_baru, key="baru_atas")

    hasil = st.session_state.get("hasil")
    if hasil:
        st.success(hasil["pesan"])
        if hasil["dobel"]:
            st.info(f"PN ganda di file ini, hanya disimpan sekali: {', '.join(hasil['dobel'])}")
        if hasil["bentrok"].empty:
            st.success("Tidak ada PN yang bentrok.")
        else:
            st.warning(f"⚠️ {hasil['bentrok']['PN'].nunique()} PN bentrok dengan program lain di hari yang sama:")
            st.dataframe(hasil["bentrok"], hide_index=True, width="stretch")
        st.button("🔄 Upload file baru", on_click=form_baru, type="primary", key="baru_bawah")
        st.stop()

    c1, c2 = st.columns(2)
    akademi = c1.selectbox("Akademi", AKADEMI, key=f"ak{k}")
    nama = c2.text_input("Nama program + batch", key=f"nm{k}")
    oleh = c1.text_input("Nama / PN penginput", key="oleh")  # penginput tetap diingat
    f = st.file_uploader("Upload daftar peserta (pakai template, termasuk kolom Tanggal Pendidikan)",
                         type=["xlsx", "csv"], key=f"fl{k}")

    if f is not None:
        try:
            peserta, dobel = baca_file(f)
            hari = sorted({t for ts in peserta["Tanggal"] for t in ts})
            st.caption(f"{len(peserta)} peserta · tanggal: " + ", ".join(t.strftime("%a %d/%m/%Y") for t in hari))
        except Exception as ex:
            st.error(f"File tidak bisa dibaca: {ex}")
            peserta = None

    if st.button("Simpan", type="primary", key=f"sv{k}"):
        if not nama.strip() or f is None:
            st.error("Nama program dan file peserta wajib diisi.")
        elif peserta is not None:
            pid, bentrok = simpan(akademi, nama.strip(), peserta, oleh.strip())
            st.session_state.hasil = dict(
                pesan=f"✅ Data saved: {len(peserta)} peserta untuk '{nama.strip()}' (ID {pid}).",
                dobel=dobel, bentrok=bentrok)
            st.rerun()

with tab2:
    df = semua()
    st.dataframe(df, hide_index=True, width="stretch")
    if not df.empty:
        pid = st.selectbox("Lihat bentrok untuk program", df["ID"],
                           format_func=lambda i: f"{i} · {df.set_index('ID').loc[i, 'Program']}")
        b = cek(int(pid))
        st.write("Tidak ada bentrok." if b.empty else b)
