"""Cek Bentrok Peserta - versi sederhana.

Upload daftar peserta (template: PN, Nama, Area, ..., TGL PENDIDIKAN)
-> dicek dulu -> kalau tidak bentrok baru bisa disimpan.
Nama pendidikan + tanggal sama dengan yang sudah ada -> tanya input ulang (data lama diganti).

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
from sqlalchemy import create_engine, text

AKADEMI = ["BEA", "LEA", "MBA", "REA", "RMA", "TIA", "WBA"]
TGL = "TGL PENDIDIKAN"
KOLOM = ["PN", "Nama", "Area", "Sub Area", "Cost Centre", "Orgeh", "Tipe Uker", "Jabatan 1", "Jabatan 2",
         "Corp Title", "JGPG", TGL]
SIMPAN = {"Area": "area", "Sub Area": "sub_area", "Cost Centre": "cost_centre", "Orgeh": "orgeh",
          "Tipe Uker": "tipe_uker", "Jabatan 1": "jabatan1", "Jabatan 2": "jabatan2",
          "Corp Title": "corp_title", "JGPG": "jgpg"}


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


def kunci_nama(n):
    return " ".join(str(n).lower().split())


def cek_calon(peserta, kecuali=(), c=None):
    """Cek file SEBELUM disimpan: PN yang sudah ikut program lain di tanggal yang sama.
    `kecuali` = ID program lama yang akan diganti (tidak dihitung bentrok)."""
    pns = peserta["PN"].tolist()
    hari = sorted({t for ts in peserta["Tanggal"] for t in ts})
    q = text("""SELECT k.pn, k.tanggal, p.id, p.nama, p.akademi
                FROM kehadiran k JOIN program p ON p.id = k.program_id
                WHERE k.tanggal BETWEEN :a AND :b""")
    tutup = c is None
    c = c or mesin().connect()
    try:
        ada = pd.DataFrame(c.execute(q, dict(a=hari[0], b=hari[-1])).fetchall(),
                           columns=["pn", "tanggal", "id", "nama", "akademi"])
    finally:
        if tutup:
            c.close()
    kosong = pd.DataFrame(columns=["PN", "Nama", "Area", "Sub Area", "Tanggal bentrok",
                                   "Bentrok dengan program", "Akademi"])
    if ada.empty:
        return kosong
    ada["tanggal"] = pd.to_datetime(ada["tanggal"]).dt.date
    ada = ada[ada["pn"].isin(pns) & ~ada["id"].isin(list(kecuali))]
    calon = peserta[["PN", "Nama", "Area", "Sub Area", "Tanggal"]].explode("Tanggal")
    hasil = calon.merge(ada, left_on=["PN", "Tanggal"], right_on=["pn", "tanggal"])
    if hasil.empty:
        return kosong
    hasil = hasil.rename(columns={"Tanggal": "Tanggal bentrok", "nama": "Bentrok dengan program",
                                  "akademi": "Akademi"})
    return hasil[kosong.columns].sort_values(["PN", "Tanggal bentrok"]).reset_index(drop=True)


def cari_sama(nama, peserta):
    """ID program lama dengan nama sama (huruf besar/kecil & spasi diabaikan) dan tanggal persis sama."""
    hari = {t for ts in peserta["Tanggal"] for t in ts}
    with mesin().connect() as c:
        rows = c.execute(text("""SELECT p.id, p.nama, k.tanggal FROM program p
                                 JOIN kehadiran k ON k.program_id = p.id""")).fetchall()
    per = {}
    for pid, nm, t in rows:
        if kunci_nama(nm) == kunci_nama(nama):
            per.setdefault(pid, set()).add(pd.to_datetime(t).date())
    return [pid for pid, ts in per.items() if ts == hari]


def simpan(akademi, nama, peserta, oleh, ganti=()):
    """Simpan program + peserta. `ganti` = ID program lama yang dihapus lalu diganti.
    Dicek ulang di dalam kunci: kalau ternyata bentrok (ada yang input duluan), batal."""
    e = mesin()
    with e.begin() as c:
        if e.dialect.name == "postgresql":
            c.execute(text("SELECT pg_advisory_xact_lock(4242)"))  # input bersamaan tetap aman
        bentrok = cek_calon(peserta, ganti, c)
        if not bentrok.empty:
            return None, bentrok
        for pid_lama in ganti:
            for tabel, kol in (("kehadiran", "program_id"), ("peserta", "program_id"), ("program", "id")):
                c.execute(text(f"DELETE FROM {tabel} WHERE {kol} = :p"), dict(p=pid_lama))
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
    return pid, bentrok


def cek(pid):
    """PN di program `pid` yang juga ikut program lain pada tanggal yang sama."""
    q = text("""
        SELECT a.pn AS "PN", s.nama AS "Nama", s.area AS "Area", s.sub_area AS "Sub Area", a.tanggal AS "Tanggal bentrok",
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
    """Kembalikan (peserta, PN ganda). Kolom wajib: PN, Nama, TGL PENDIDIKAN."""
    mentah = pd.read_excel(f, header=None, dtype=object) if f.name.lower().endswith("xlsx") \
        else pd.read_csv(f, header=None, dtype=object)
    baris = next((i for i in range(min(15, len(mentah)))
                  if "pn" in [str(x).strip().lower() for x in mentah.iloc[i]]), None)
    if baris is None:
        raise ValueError("Header 'PN' tidak ditemukan. Pakai template.")
    df = mentah.iloc[baris + 1:].copy()
    df.columns = [str(x).strip() for x in mentah.iloc[baris]]
    kol = {re.sub(r"[^a-z0-9]", "", c.lower()): c for c in df.columns}  # "Cost Center", "JG/PG" tetap dikenali
    alias = {"tanggalpendidikan": "tglpendidikan", "costcenter": "costcentre", "corporatetitle": "corptitle",
             "jabatan": "jabatan1"}
    for a, b in alias.items():
        if a in kol and b not in kol:
            kol[b] = kol[a]
    kunci = lambda k: re.sub(r"[^a-z0-9]", "", k.lower())
    for wajib in ("PN", "Nama", TGL):
        if kunci(wajib) not in kol:
            raise ValueError(f"Kolom '{wajib}' tidak ditemukan. Pakai template.")
    df = df.rename(columns={kol[kunci(k)]: k for k in KOLOM if kunci(k) in kol})
    df["PN"] = df["PN"].map(lambda v: "" if pd.isna(v) else rapikan_pn(v))
    df = df[df["PN"] != ""].copy()
    if df.empty:
        raise ValueError("Tidak ada PN di file.")
    df[TGL] = df[TGL].ffill()  # cukup diisi di baris pertama
    salah, tgl = [], []
    for _, r in df.iterrows():
        try:
            t = baca_tanggal(r[TGL]) if pd.notna(r[TGL]) else []
            if not t:
                raise ValueError("tanggal kosong")
        except ValueError as ex:
            salah.append(f"PN {r['PN']}: {ex}")
            t = []
        tgl.append(t)
    if salah:
        raise ValueError(f"{TGL} bermasalah → " + "; ".join(salah[:5]))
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
    for kol, w in zip("ABCDEFGHIJKL", [11, 26, 22, 24, 16, 30, 11, 22, 22, 18, 12, 30]):
        ws.column_dimensions[kol].width = w
    for r in range(2, 502):
        ws[f"A{r}"].number_format = "@"  # PN sebagai teks supaya nol di depan aman
        ws[f"L{r}"].number_format = "@"
    ws.freeze_panes = "A2"
    p = wb.create_sheet("Petunjuk")
    for baris in [["Petunjuk pengisian"], [],
                  ["Kolom wajib", "PN, Nama, TGL PENDIDIKAN"],
                  ["PN", "8 digit, contoh 00012345 (nol di depan boleh tidak ditulis)"],
                  ["TGL PENDIDIKAN", "Cukup diisi di baris pertama kalau semua peserta tanggalnya sama"],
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


def halaman_input():
    k = st.session_state.setdefault("form", 0)  # angka ini naik = semua isian kosong lagi

    def form_baru():
        st.session_state.form += 1
        st.session_state.pop("hasil", None)

    c0, c00 = st.columns(2)
    c0.download_button("Download template", template(), "Template Peserta.xlsx")
    c00.button("🔄 Upload file baru", on_click=form_baru, key="baru_atas")

    hasil = st.session_state.get("hasil")
    if hasil:  # sudah tersimpan
        st.success(hasil)
        st.button("🔄 Upload file baru", on_click=form_baru, type="primary", key="baru_bawah")
        return

    c1, c2 = st.columns(2)
    akademi = c1.selectbox("Akademi", AKADEMI, key=f"ak{k}")
    nama = c2.text_input("Nama program + batch", key=f"nm{k}")
    oleh = c1.text_input("Nama / PN penginput", key="oleh")  # penginput tetap diingat
    f = st.file_uploader("Upload daftar peserta (pakai template, termasuk kolom TGL PENDIDIKAN)",
                         type=["xlsx", "csv"], key=f"fl{k}")

    if f is None or not nama.strip():
        st.info("Isi nama program dan upload file. Data dicek dulu, belum langsung tersimpan.")
        return
    try:
        peserta, dobel = baca_file(f)
    except Exception as ex:
        st.error(f"File tidak bisa dibaca: {ex}")
        return

    hari = sorted({t for ts in peserta["Tanggal"] for t in ts})
    st.caption(f"{len(peserta)} peserta · tanggal: " + ", ".join(t.strftime("%a %d/%m/%Y") for t in hari))
    if dobel:
        st.info(f"PN ganda di file ini, hanya disimpan sekali: {', '.join(dobel)}")

    sama = cari_sama(nama, peserta)
    bentrok = cek_calon(peserta, sama)

    if not bentrok.empty:  # ada bentrok -> tidak bisa disimpan
        st.error(f"⚠️ {bentrok['PN'].nunique()} PN bentrok dengan program lain di hari yang sama. "
                 "Data BELUM disimpan. Perbaiki file, lalu upload file baru.")
        st.dataframe(bentrok, hide_index=True, width="stretch")
        st.button("🔄 Upload file baru", on_click=form_baru, type="primary", key=f"ul{k}")
        return

    st.success("✅ Tidak ada PN yang bentrok. Data siap disimpan.")
    ganti = ()
    if sama:
        st.warning("**PENDIDIKAN SUDAH TERINPUT. APAKAH ANDA INGIN MENGINPUT ULANG?**  \n"
                   "Kalau ya, data sebelumnya untuk pendidikan ini akan dihapus dan diganti dengan file ini.")
        y, t = st.columns(2)
        if y.button("Ya, input ulang", type="primary", key=f"ya{k}"):
            ganti = tuple(sama)
        else:
            t.button("Tidak, batal", on_click=form_baru, key=f"tdk{k}")
            return
    else:
        s1, s2 = st.columns(2)
        if not s1.button("💾 Simpan data", type="primary", key=f"sv{k}"):
            s2.button("Batal", on_click=form_baru, key=f"bt{k}")
            return

    pid, telat = simpan(akademi, nama.strip(), peserta, oleh.strip(), ganti)
    if pid is None:  # ada yang menyimpan duluan di detik yang sama
        st.error("Barusan ada data lain yang tersimpan dan bikin bentrok. Cek ulang:")
        st.dataframe(telat, hide_index=True, width="stretch")
        return
    st.session_state.hasil = (f"✅ Data saved: {len(peserta)} peserta untuk '{nama.strip()}' (ID {pid})."
                              + (" Data sebelumnya sudah diganti." if ganti else ""))
    st.rerun()


with tab1:
    halaman_input()

with tab2:
    df = semua()
    st.dataframe(df, hide_index=True, width="stretch")
    if not df.empty:
        pid = st.selectbox("Lihat bentrok untuk program", df["ID"],
                           format_func=lambda i: f"{i} · {df.set_index('ID').loc[i, 'Program']}")
        b = cek(int(pid))
        st.write("Tidak ada bentrok." if b.empty else b)
