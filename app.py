"""Cek Bentrok Peserta - versi sederhana.

Upload daftar peserta (template: PN, Nama, Area, ..., TGL PENDIDIKAN)
-> "Data saved" + daftar PN yang bentrok (sudah terdaftar di program lain
pada tanggal yang sama, dari akademi mana pun).

Database:
- Uji coba: SQLite (file bentrok.db), tanpa setting apa pun.
- Dipakai bersama: isi Secrets DATABASE_URL dengan alamat PostgreSQL (Supabase).
"""
import html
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
TUA, MUDA, LANGIT, TINTA = "#0857c3", "#307fe2", "#71c5eb", "#0b2a57"
CSS = f"""<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap');
html, body, [class*="css"], .stApp, button, input, textarea, select {{font-family:'Inter',sans-serif !important}}
#MainMenu, footer, [data-testid="stDecoration"] {{display:none}}
[data-testid="stHeader"] {{background:transparent}}
.block-container {{padding-top:1.6rem; max-width:1200px}}
.bn {{background:linear-gradient(120deg,{TUA} 0%,{MUDA} 70%,{LANGIT} 140%); color:#fff; border-radius:16px;
      padding:26px 30px; margin-bottom:18px; box-shadow:0 8px 24px rgba(8,87,195,.18)}}
.bn .k {{font-size:12px; font-weight:600; letter-spacing:.08em; text-transform:uppercase; opacity:.85}}
.bn h1 {{color:#fff; font-size:30px; font-weight:800; margin:4px 0 6px; padding:0}}
.bn p {{margin:0; font-size:14px; opacity:.92}}
.stTabs [role="tablist"] {{gap:8px; border-bottom:none !important; box-shadow:none !important; margin-bottom:6px}}
.stTabs [role="tablist"] > div:not([role="tab"]) {{display:none !important}}
.stTabs [role="tab"] {{background:#fff; border:1px solid #bcdcf3 !important; border-radius:999px;
      padding:8px 20px !important; height:auto; margin:0; cursor:pointer}}
.stTabs [role="tab"]::after, .stTabs [role="tab"]::before {{display:none !important}}
.stTabs [role="tab"][aria-selected="true"] {{background:{TUA}; border-color:{TUA} !important}}
.stTabs [role="tab"][aria-selected="true"] p {{color:#fff !important}}
.stTabs [role="tab"] p {{font-weight:600}}
.stTabs [data-baseweb="tab-highlight"], .stTabs [data-baseweb="tab-border"] {{display:none !important}}
.lk {{display:flex; gap:8px; margin:4px 0 16px; flex-wrap:wrap}}
.lk div {{flex:1; min-width:150px; background:#fff; border:1px solid #bcdcf3; border-radius:12px; padding:10px 14px;
          font-size:13px; color:#6b85a8; font-weight:600}}
.lk div b {{display:inline-grid; place-items:center; width:24px; height:24px; border-radius:50%; background:#e6f1fc;
            color:{TUA}; margin-right:8px; font-size:12px}}
.lk .on {{border-color:{TUA}; color:{TINTA}; box-shadow:0 0 0 2px rgba(8,87,195,.12)}}
.lk .on b {{background:{TUA}; color:#fff}}
.lk .ok b {{background:{LANGIT}; color:{TINTA}}}
.kt {{border-radius:12px; padding:14px 18px; margin:10px 0; font-size:14px; line-height:1.5; border:1px solid}}
.kt .j {{font-weight:700; font-size:15px; display:block; margin-bottom:2px}}
.kt.aman {{background:#e6f5fc; border-color:{LANGIT}; color:{TINTA}}}
.kt.bentrok {{background:{TUA}; border-color:{TUA}; color:#fff}}
.kt.ulang {{background:#fff; border:2px solid {MUDA}; color:{TINTA}}}
.kt.ulang .j {{color:{TUA}}}
.kt.info {{background:#fff; border-color:#bcdcf3; color:{TINTA}}}
.kt.saved {{background:linear-gradient(120deg,{TUA},{MUDA}); border:none; color:#fff; padding:20px 22px}}
.kt.saved .j {{font-size:18px}}
.ch {{display:inline-block; background:#e6f1fc; color:{TUA}; border-radius:999px; padding:3px 12px;
       font-size:12.5px; font-weight:600; margin:2px 4px 2px 0}}
.kp {{display:grid; grid-template-columns:repeat(4,minmax(0,1fr)); gap:12px; margin:6px 0 16px}}
.kp div {{background:#fff; border:1px solid #bcdcf3; border-radius:14px; padding:14px 18px}}
.kp span {{font-size:12.5px; color:#6b85a8; font-weight:600}}
.kp b {{display:block; font-size:28px; color:{TUA}; font-weight:800; line-height:1.25}}
.kp div:first-child {{background:{TUA}; border-color:{TUA}}} .kp div:first-child span, .kp div:first-child b {{color:#fff}}
.stButton button, .stDownloadButton button {{border-radius:10px; font-weight:600}}
[data-testid="stFileUploaderDropzone"] {{background:#fff; border:2px dashed {LANGIT}; border-radius:12px}}
[data-testid="stVerticalBlockBorderWrapper"] {{background:#fff; border-radius:14px}}
@media(max-width:700px) {{.kp {{grid-template-columns:repeat(2,minmax(0,1fr))}} .bn h1 {{font-size:23px}}}}
</style>"""


def kotak(jenis, judul, isi=""):
    st.markdown(f'<div class="kt {jenis}"><span class="j">{judul}</span>{isi}</div>', unsafe_allow_html=True)


def langkah(aktif, selesai=0, tempat=st):
    nama = ["Isi data & upload", "Cek bentrok", "Simpan"]
    tempat.markdown('<div class="lk">' + "".join(
        f'<div class="{"on" if i == aktif else "ok" if i <= selesai else ""}"><b>{"✓" if i <= selesai else i}</b>{n}</div>'
        for i, n in enumerate(nama, 1)) + "</div>", unsafe_allow_html=True)


st.set_page_config(page_title="Cek Bentrok Peserta", page_icon="📅", layout="wide")
st.markdown(CSS, unsafe_allow_html=True)
st.markdown('<div class="bn"><div class="k">Learning Command Center · BRI Corporate University</div>'
            '<h1>Cek Bentrok Peserta</h1>'
            '<p>Upload daftar peserta, sistem cek otomatis apakah ada PN yang sudah ikut pendidikan lain '
            'di hari yang sama, dari akademi mana pun.</p></div>', unsafe_allow_html=True)
tab1, tab2 = st.tabs(["📝  Input peserta", "📋  Semua program"])


def halaman_input():
    k = st.session_state.setdefault("form", 0)  # angka ini naik = semua isian kosong lagi

    def form_baru():
        st.session_state.form += 1
        st.session_state.pop("hasil", None)

    atas = st.empty()  # penanda langkah selalu di paling atas
    hasil = st.session_state.get("hasil")
    if hasil:  # sudah tersimpan
        langkah(0, 3, atas)
        kotak("saved", "✅ Data saved", hasil)
        st.button("🔄 Upload file baru", on_click=form_baru, type="primary", key="baru_bawah")
        return

    with st.container(border=True):
        a1, a2 = st.columns([3, 1])
        a1.markdown("**Data pendidikan**")
        a2.download_button("⬇️ Download template", template(), "Template Peserta.xlsx", width="stretch")
        c1, c2 = st.columns(2)
        akademi = c1.selectbox("Akademi", AKADEMI, key=f"ak{k}")
        nama = c2.text_input("Nama program + batch", key=f"nm{k}", placeholder="contoh: Pelatihan Kredit Mikro Batch 1")
        oleh = c1.text_input("Nama / PN penginput", key="oleh")  # penginput tetap diingat
        f = st.file_uploader("Upload daftar peserta (pakai template, termasuk kolom TGL PENDIDIKAN)",
                             type=["xlsx", "csv"], key=f"fl{k}")

    if f is None or not nama.strip():
        langkah(1, 0, atas)
        kotak("info", "Belum ada yang disimpan",
              "Isi nama program dan upload file. Data akan dicek dulu sebelum bisa disimpan.")
        return
    try:
        peserta, dobel = baca_file(f)
    except Exception as ex:
        langkah(1, 0, atas)
        kotak("bentrok", "File tidak bisa dibaca", html.escape(str(ex)))
        st.button("🔄 Upload file baru", on_click=form_baru, type="primary", key=f"er{k}")
        return

    hari = sorted({t for ts in peserta["Tanggal"] for t in ts})
    sama = cari_sama(nama, peserta)
    bentrok = cek_calon(peserta, sama)
    langkah(2 if not bentrok.empty else 3, 1 if not bentrok.empty else 2, atas)

    st.markdown(f'<span class="ch">👥 {len(peserta)} peserta</span>'
                + "".join(f'<span class="ch">📅 {t.strftime("%a %d/%m/%Y")}</span>' for t in hari),
                unsafe_allow_html=True)
    if dobel:
        kotak("info", "PN ganda di file ini", f"Hanya disimpan sekali: {html.escape(', '.join(dobel))}")

    if not bentrok.empty:  # ada bentrok -> tidak bisa disimpan
        kotak("bentrok", f"⚠️ {bentrok['PN'].nunique()} PN bentrok dengan program lain di hari yang sama",
              "Data BELUM disimpan. Perbaiki file, lalu upload file baru.")
        st.dataframe(bentrok, hide_index=True, width="stretch")
        st.button("🔄 Upload file baru", on_click=form_baru, type="primary", key=f"ul{k}")
        return

    kotak("aman", "✅ Tidak ada PN yang bentrok", "Data siap disimpan.")
    ganti = ()
    if sama:
        kotak("ulang", "PENDIDIKAN SUDAH TERINPUT. APAKAH ANDA INGIN MENGINPUT ULANG?",
              "Kalau ya, data sebelumnya untuk pendidikan ini akan dihapus dan diganti dengan file ini.")
        y, t, _ = st.columns([1, 1, 3])
        if y.button("Ya, input ulang", type="primary", key=f"ya{k}", width="stretch"):
            ganti = tuple(sama)
        else:
            t.button("Tidak, batal", on_click=form_baru, key=f"tdk{k}", width="stretch")
            return
    else:
        s1, s2, _ = st.columns([1, 1, 3])
        if not s1.button("💾 Simpan data", type="primary", key=f"sv{k}", width="stretch"):
            s2.button("Batal", on_click=form_baru, key=f"bt{k}", width="stretch")
            return

    pid, telat = simpan(akademi, nama.strip(), peserta, oleh.strip(), ganti)
    if pid is None:  # ada yang menyimpan duluan di detik yang sama
        kotak("bentrok", "Barusan ada data lain yang tersimpan dan bikin bentrok", "Cek ulang tabel di bawah.")
        st.dataframe(telat, hide_index=True, width="stretch")
        return
    st.session_state.hasil = (f"{len(peserta)} peserta untuk <b>{html.escape(nama.strip())}</b> (ID {pid})."
                              + (" Data sebelumnya sudah diganti." if ganti else ""))
    st.rerun()


def halaman_semua():
    df = semua()
    if df.empty:
        kotak("info", "Belum ada program", "Program yang sudah disimpan akan muncul di sini.")
        return
    pilih = st.multiselect("Filter akademi", AKADEMI, placeholder="Semua akademi")
    if pilih:
        df = df[df["Akademi"].isin(pilih)]
    st.markdown(f"""<div class="kp">
        <div><span>Program</span><b>{len(df)}</b></div>
        <div><span>Total peserta</span><b>{int(df["Peserta"].sum()):,}</b></div>
        <div><span>Akademi</span><b>{df["Akademi"].nunique()}</b></div>
        <div><span>Hari pendidikan</span><b>{int(df["Hari"].sum())}</b></div></div>""".replace(",", "."),
                unsafe_allow_html=True)
    st.dataframe(df, hide_index=True, width="stretch")
    if not df.empty:
        with st.container(border=True):
            pid = st.selectbox("Lihat bentrok untuk program", df["ID"],
                               format_func=lambda i: f"{i} · {df.set_index('ID').loc[i, 'Program']}")
            b = cek(int(pid))
            if b.empty:
                kotak("aman", "✅ Tidak ada bentrok")
            else:
                st.dataframe(b, hide_index=True, width="stretch")


with tab1:
    halaman_input()

with tab2:
    halaman_semua()
