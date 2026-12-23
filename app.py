"""Cek Bentrok Peserta - versi sederhana.

Input daftar peserta per program -> "Data saved" + daftar PN yang bentrok
(sudah terdaftar di program lain pada tanggal yang sama, dari akademi mana pun).

Database:
- Lokal / uji coba: SQLite (file bentrok.db), tanpa setting apa pun.
- Dipakai bersama: isi secret / env DATABASE_URL dengan alamat PostgreSQL.
"""
import io
import os
from datetime import date, datetime, timedelta

import pandas as pd
import streamlit as st
from sqlalchemy import create_engine, text

AKADEMI = ["BEA", "LEA", "MBA", "REA", "RMA", "TIA", "WBA"]


# ---------- database ----------
@st.cache_resource
def mesin():
    url = os.environ.get("DATABASE_URL")
    if not url:
        try:
            url = st.secrets["DATABASE_URL"]
        except Exception:
            url = "sqlite:///bentrok.db"
    if url.startswith("postgres://"):
        url = url.replace("postgres://", "postgresql+psycopg://", 1)
    elif url.startswith("postgresql://"):
        url = url.replace("postgresql://", "postgresql+psycopg://", 1)
    e = create_engine(url, pool_pre_ping=True)
    pk = "SERIAL PRIMARY KEY" if e.dialect.name == "postgresql" else "INTEGER PRIMARY KEY AUTOINCREMENT"
    with e.begin() as c:
        c.execute(text(f"""CREATE TABLE IF NOT EXISTS program (
            id {pk}, akademi TEXT NOT NULL, nama TEXT NOT NULL,
            input_oleh TEXT, input_pada TEXT)"""))
        c.execute(text("""CREATE TABLE IF NOT EXISTS jadwal (
            program_id INTEGER NOT NULL, tanggal DATE NOT NULL,
            PRIMARY KEY (program_id, tanggal))"""))
        c.execute(text("""CREATE TABLE IF NOT EXISTS peserta (
            program_id INTEGER NOT NULL, pn TEXT NOT NULL, nama TEXT,
            PRIMARY KEY (program_id, pn))"""))
        c.execute(text("CREATE INDEX IF NOT EXISTS ix_peserta_pn ON peserta (pn)"))
        c.execute(text("CREATE INDEX IF NOT EXISTS ix_jadwal_tgl ON jadwal (tanggal)"))
    return e


def rapikan_pn(v):
    s = str(v).strip()
    if s.endswith(".0"):
        s = s[:-2]
    s = "".join(ch for ch in s if ch.isdigit())
    return s.zfill(8) if s else ""


def simpan(akademi, nama, tanggal, peserta, oleh):
    """Simpan program + peserta, lalu kembalikan (program_id, tabel bentrok)."""
    e = mesin()
    with e.begin() as c:
        if e.dialect.name == "postgresql":
            c.execute(text("SELECT pg_advisory_xact_lock(4242)"))  # input bersamaan tetap aman
        pid = c.execute(text("""INSERT INTO program (akademi, nama, input_oleh, input_pada)
            VALUES (:a, :n, :o, :w) RETURNING id"""),
            dict(a=akademi, n=nama, o=oleh, w=datetime.now().isoformat(timespec="seconds"))).scalar()
        c.execute(text("INSERT INTO jadwal VALUES (:p, :t)"), [dict(p=pid, t=t) for t in tanggal])
        c.execute(text("INSERT INTO peserta VALUES (:p, :pn, :nm)"),
                  [dict(p=pid, pn=r.PN, nm=r.Nama) for r in peserta.itertuples()])
    return pid, cek(pid)


def cek(pid):
    """PN di program `pid` yang juga ada di program lain pada tanggal yang sama."""
    q = text("""
        SELECT a.pn AS "PN", a.nama AS "Nama", j1.tanggal AS "Tanggal bentrok",
               p2.nama AS "Bentrok dengan program", p2.akademi AS "Akademi"
        FROM peserta a
        JOIN jadwal j1 ON j1.program_id = a.program_id
        JOIN peserta b ON b.pn = a.pn AND b.program_id <> a.program_id
        JOIN jadwal j2 ON j2.program_id = b.program_id AND j2.tanggal = j1.tanggal
        JOIN program p2 ON p2.id = b.program_id
        WHERE a.program_id = :p
        ORDER BY a.pn, j1.tanggal""")
    with mesin().connect() as c:
        return pd.read_sql(q, c, params=dict(p=pid))


def semua():
    q = text("""SELECT p.id AS "ID", p.akademi AS "Akademi", p.nama AS "Program",
                MIN(j.tanggal) AS "Mulai", MAX(j.tanggal) AS "Selesai",
                COUNT(DISTINCT j.tanggal) AS "Hari",
                (SELECT COUNT(*) FROM peserta s WHERE s.program_id = p.id) AS "Peserta",
                p.input_oleh AS "Input oleh", p.input_pada AS "Input pada"
             FROM program p JOIN jadwal j ON j.program_id = p.id
             GROUP BY p.id, p.akademi, p.nama, p.input_oleh, p.input_pada
             ORDER BY MIN(j.tanggal) DESC""")
    with mesin().connect() as c:
        return pd.read_sql(q, c)


def baca_file(f):
    df = pd.read_excel(f, dtype=str) if f.name.lower().endswith(("xlsx", "xls")) else pd.read_csv(f, dtype=str)
    kol = {c.strip().lower(): c for c in df.columns}
    if "pn" not in kol:
        raise ValueError("Kolom 'PN' tidak ditemukan. Pakai template.")
    out = pd.DataFrame({"PN": df[kol["pn"]].map(rapikan_pn),
                        "Nama": df[kol["nama"]].fillna("").str.strip() if "nama" in kol else ""})
    out = out[out.PN != ""]
    dobel = out[out.PN.duplicated(keep=False)].PN.unique().tolist()
    return out.drop_duplicates("PN"), dobel


def template():
    b = io.BytesIO()
    pd.DataFrame({"PN": ["00012345"], "Nama": ["Contoh Nama"]}).to_excel(b, index=False)
    return b.getvalue()


# ---------- tampilan ----------
st.set_page_config(page_title="Cek Bentrok Peserta", page_icon="📅", layout="wide")
st.title("Cek Bentrok Peserta")
tab1, tab2 = st.tabs(["Input peserta", "Semua program"])

with tab1:
    st.download_button("Download template", template(), "Template Peserta.xlsx")
    c1, c2 = st.columns(2)
    akademi = c1.selectbox("Akademi", AKADEMI)
    nama = c2.text_input("Nama program + batch")
    oleh = c1.text_input("Nama / PN penginput")
    rentang = c2.date_input("Rentang tanggal", value=(date.today(), date.today()), format="DD/MM/YYYY")
    if isinstance(rentang, (tuple, list)) and len(rentang) == 2:
        semua_hari = [rentang[0] + timedelta(d) for d in range((rentang[1] - rentang[0]).days + 1)]
    else:
        semua_hari = [rentang[0] if isinstance(rentang, (tuple, list)) else rentang]
    tanggal = st.multiselect("Tanggal pelaksanaan (hapus yang tidak dipakai)", semua_hari, default=semua_hari,
                             format_func=lambda d: d.strftime("%a %d/%m/%Y"))
    f = st.file_uploader("Upload daftar peserta (Excel/CSV, kolom PN dan Nama)", type=["xlsx", "csv"])

    if st.button("Simpan", type="primary"):
        if not nama.strip() or not tanggal or f is None:
            st.error("Nama program, tanggal, dan file peserta wajib diisi.")
        else:
            try:
                peserta, dobel = baca_file(f)
            except Exception as ex:
                st.error(f"File tidak bisa dibaca: {ex}")
                st.stop()
            if peserta.empty:
                st.error("Tidak ada PN di file.")
                st.stop()
            pid, bentrok = simpan(akademi, nama.strip(), sorted(tanggal), peserta, oleh.strip())
            st.success(f"✅ Data saved: {len(peserta)} peserta untuk '{nama.strip()}' (ID {pid}).")
            if dobel:
                st.info(f"PN ganda di file ini, hanya disimpan sekali: {', '.join(dobel)}")
            if bentrok.empty:
                st.success("Tidak ada PN yang bentrok.")
            else:
                n = bentrok["PN"].nunique()
                st.warning(f"⚠️ {n} PN bentrok dengan program lain di hari yang sama:")
                st.dataframe(bentrok, hide_index=True, width="stretch")

with tab2:
    df = semua()
    st.dataframe(df, hide_index=True, width="stretch")
    if not df.empty:
        pid = st.selectbox("Lihat bentrok untuk program", df["ID"],
                           format_func=lambda i: f"{i} · {df.set_index('ID').loc[i, 'Program']}")
        b = cek(int(pid))
        st.write("Tidak ada bentrok." if b.empty else b)
