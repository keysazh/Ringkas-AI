"""Ringkas AI - aplikasi web peringkas teks (Flask + Postgres/Supabase)."""
import io
import os
import re
import uuid
from collections import Counter
from datetime import datetime, timedelta
from functools import wraps

import psycopg2
import psycopg2.extras
import requests
from docx import Document
from xml.sax.saxutils import escape as xml_escape
from dotenv import load_dotenv
from flask import (Flask, Response, flash, g, jsonify, redirect, render_template,
                   request, session, url_for)
from pypdf import PdfReader
from requests.auth import HTTPBasicAuth
from werkzeug.security import check_password_hash, generate_password_hash

load_dotenv(override=True)

app = Flask(__name__, static_folder="aset", static_url_path="/aset")
app.secret_key = os.environ.get("SECRET_KEY", "ganti-ini-di-produksi")
app.config["MAX_CONTENT_LENGTH"] = 5 * 1024 * 1024  # 5 MB


@app.errorhandler(413)
def file_terlalu_besar(_e):
    return jsonify(error="Ukuran file maksimal 5 MB."), 413


# ----------------------------------------------------------------------------
# Paket langganan
# ----------------------------------------------------------------------------
PLANS = {
    "gratis": {
        "nama": "Gratis", "harga": 0, "kuota_harian": 5, "maks_karakter": 3000,
        "fitur": ["5 ringkasan per hari", "Maks. 3.000 karakter", "Riwayat 7 ringkasan terakhir",
                  "Unggah PDF, Word, TXT"],
    },
    "pro": {
        "nama": "Pro", "harga": 49000, "kuota_harian": 100, "maks_karakter": 20000,
        "fitur": ["100 ringkasan per hari", "Maks. 20.000 karakter", "Riwayat tanpa batas",
                  "Kata kunci otomatis", "Unggah PDF, Word, TXT", "Flashcard & Mindmap"],
    },
    "bisnis": {
        "nama": "Bisnis", "harga": 149000, "kuota_harian": 1000, "maks_karakter": 100000,
        "fitur": ["1.000 ringkasan per hari", "Maks. 100.000 karakter", "Riwayat tanpa batas",
                  "Kata kunci otomatis", "Unggah PDF, Word, TXT", "Flashcard & Mindmap",
                  "Prioritas dukungan"],
    },
}
RIWAYAT_GRATIS = 7
PLAN_PREMIUM = ("pro", "bisnis")  # paket yang boleh memakai Flashcard & Mindmap

# ----------------------------------------------------------------------------
# CONTACT PERSON - ISI DENGAN DATA KAMU (tampil di footer landing page)
# wa : nomor WhatsApp format internasional tanpa "+" atau spasi, contoh "6281234567890"
# Kolom yang dikosongkan akan tampil sebagai placeholder (bukan tautan).
# ----------------------------------------------------------------------------
KONTAK = {
    "nama": "Keysa Shafa Farah",
    "wa": "6282328582205",
    "email": "keysashafafarah@gmail.com",
    "alamat": "Universitas Dian Nuswantoro, Jl. Imam Bonjol No. 207, Semarang Tengah, Kota Semarang, Jawa Tengah",
}

# ----------------------------------------------------------------------------
# Database
# ----------------------------------------------------------------------------
SCHEMA = """
CREATE TABLE IF NOT EXISTS users (
    id SERIAL PRIMARY KEY,
    nama TEXT NOT NULL,
    email TEXT NOT NULL UNIQUE,
    password_hash TEXT NOT NULL,
    plan TEXT NOT NULL DEFAULT 'gratis',
    plan_berakhir TEXT,
    dibuat TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS summaries (
    id SERIAL PRIMARY KEY,
    user_id INTEGER NOT NULL,
    judul TEXT NOT NULL,
    asli TEXT NOT NULL,
    ringkasan TEXT NOT NULL,
    kata_kunci TEXT,
    panjang TEXT NOT NULL,
    kata_asli INTEGER NOT NULL,
    kata_ringkas INTEGER NOT NULL,
    dibuat TEXT NOT NULL,
    FOREIGN KEY (user_id) REFERENCES users(id)
);
CREATE TABLE IF NOT EXISTS visitors (
    vid TEXT PRIMARY KEY,
    pertama TEXT NOT NULL,
    terakhir TEXT NOT NULL,
    kunjungan INTEGER NOT NULL DEFAULT 1
);
CREATE TABLE IF NOT EXISTS payments (
    id SERIAL PRIMARY KEY,
    user_id INTEGER NOT NULL,
    plan TEXT NOT NULL,
    jumlah INTEGER NOT NULL,
    dibuat TEXT NOT NULL,
    FOREIGN KEY (user_id) REFERENCES users(id)
);
CREATE TABLE IF NOT EXISTS reviews (
    id SERIAL PRIMARY KEY,
    nama TEXT NOT NULL,
    peran TEXT,
    komentar TEXT NOT NULL,
    dibuat TEXT NOT NULL
);
ALTER TABLE payments ADD COLUMN IF NOT EXISTS order_id TEXT;
ALTER TABLE payments ADD COLUMN IF NOT EXISTS status TEXT NOT NULL DEFAULT 'settlement';
UPDATE payments SET order_id = 'RAI-' || LPAD(id::text, 6, '0') WHERE order_id IS NULL;
"""


class DB:
    """Pembungkus tipis agar sintaks db.execute(sql, params) tetap sama."""

    def __init__(self, conn):
        self.conn = conn

    def execute(self, sql, params=()):
        cur = self.conn.cursor(cursor_factory=psycopg2.extras.RealDictCursor)
        cur.execute(sql.replace("?", "%s"), params)
        return cur

    def commit(self):
        self.conn.commit()

    def rollback(self):
        self.conn.rollback()

    def close(self):
        self.conn.close()


def _koneksi():
    db_url = os.environ.get("DATABASE_URL", "").strip()
    if not db_url:
        raise RuntimeError("Environment variable DATABASE_URL belum diisi.")
    return psycopg2.connect(
        db_url,
        sslmode=os.environ.get("DB_SSLMODE", "require"),
        connect_timeout=10,
    )


_skema_siap = False


def init_db():
    global _skema_siap
    if _skema_siap:
        return
    conn = _koneksi()
    try:
        with conn.cursor() as cur:
            cur.execute(SCHEMA)
        conn.commit()
        _skema_siap = True
    finally:
        conn.close()


def get_db():
    if "db" not in g:
        init_db()
        g.db = DB(_koneksi())
    return g.db


@app.teardown_appcontext
def close_db(_exc):
    db = g.pop("db", None)
    if db is not None:
        try:
            db.close()
        except Exception:
            pass


def now():
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


# ----------------------------------------------------------------------------
# Peringkas teks (ekstraktif, tanpa API eksternal)
# ----------------------------------------------------------------------------
STOPWORDS = set("""
yang dan di ke dari untuk pada dengan dalam adalah ini itu atau juga akan
sebagai oleh karena saat telah dapat ada tidak lebih sudah mereka kami kita
saya anda dia ia nya para bahwa sebuah suatu serta agar namun tetapi sehingga
tersebut sedang masih hanya bisa harus banyak setelah sebelum antara hingga
the a an of to in and is are was were for on with as by at from that this it
""".split())

PANJANG = {"pendek": 0.2, "sedang": 0.35, "panjang": 0.5}


def pecah_kalimat(teks):
    teks = re.sub(r"[ \t]+", " ", teks.strip())
    bagian = re.split(r"(?<=[.!?])\s+|\n+", teks)
    return [b.strip() for b in bagian if len(b.strip().split()) >= 3]


def tokenisasi(teks):
    return [w for w in re.findall(r"[a-zA-ZÀ-ÿ0-9]+", teks.lower())
            if w not in STOPWORDS and len(w) > 2]


def ringkas_teks(teks, panjang="sedang"):
    """Mengembalikan (ringkasan, kata_kunci)."""
    kalimat = pecah_kalimat(teks)
    if not kalimat:
        return teks.strip(), []

    freq = Counter(w for k in kalimat for w in tokenisasi(k))
    if not freq:
        return " ".join(kalimat[:2]), []
    maks = max(freq.values())

    skor = []
    for i, k in enumerate(kalimat):
        kata = tokenisasi(k)
        if not kata:
            skor.append(0)
            continue
        s = sum(freq[w] / maks for w in kata) / (len(kata) ** 0.6)
        if i == 0:
            s *= 1.25  # kalimat pembuka biasanya penting
        skor.append(s)

    rasio = PANJANG.get(panjang, 0.35)
    n = max(1, round(len(kalimat) * rasio))
    n = min(n, len(kalimat))
    terpilih = sorted(sorted(range(len(kalimat)), key=lambda i: skor[i], reverse=True)[:n])
    ringkasan = " ".join(kalimat[i] for i in terpilih)
    kata_kunci = [w for w, _ in freq.most_common(6)]
    return ringkasan, kata_kunci


def hitung_kata(teks):
    return len(teks.split())


# ----------------------------------------------------------------------------
# Auth & helper
# ----------------------------------------------------------------------------
def login_required(fn):
    @wraps(fn)
    def wrapper(*a, **kw):
        if "user_id" not in session:
            if request.path.startswith("/api/"):
                return jsonify(error="Silakan login terlebih dahulu."), 401
            return redirect(url_for("login"))
        return fn(*a, **kw)
    return wrapper


def user_sekarang():
    if "user_id" not in session:
        return None
    db = get_db()
    u = db.execute("SELECT * FROM users WHERE id=?", (session["user_id"],)).fetchone()
    if u and u["plan"] != "gratis" and u["plan_berakhir"] and u["plan_berakhir"] < now():
        db.execute("UPDATE users SET plan='gratis', plan_berakhir=NULL WHERE id=?", (u["id"],))
        db.commit()
        u = db.execute("SELECT * FROM users WHERE id=?", (u["id"],)).fetchone()
    return u


def punya_akses_premium(u):
    """True kalau user memakai paket berbayar (Pro/Bisnis) yang masih aktif.
    user_sekarang() sudah menurunkan paket yang kedaluwarsa ke 'gratis'."""
    return bool(u) and u["plan"] in PLAN_PREMIUM


def premium_required(fn):
    """Pasang SETELAH @login_required. Menolak pengguna paket Gratis."""
    @wraps(fn)
    def wrapper(*a, **kw):
        if not punya_akses_premium(user_sekarang()):
            if request.path.startswith("/api/"):
                return jsonify(error="Fitur ini khusus pelanggan Pro & Bisnis."), 403
            flash("Flashcard & Mindmap khusus pelanggan Pro & Bisnis. "
                  "Silakan berlangganan dulu.", "error")
            return redirect(url_for("langganan"))
        return fn(*a, **kw)
    return wrapper


def pemakaian_hari_ini(user_id):
    hari = datetime.now().strftime("%Y-%m-%d")
    return get_db().execute(
        "SELECT COUNT(*) c FROM summaries WHERE user_id=? AND dibuat LIKE ?",
        (user_id, hari + "%")).fetchone()["c"]


@app.context_processor
def inject_globals():
    u = user_sekarang()
    ctx = {"user": u, "PLANS": PLANS, "is_premium": punya_akses_premium(u)}
    if u:
        paket = PLANS[u["plan"]]
        ctx.update(paket=paket, terpakai=pemakaian_hari_ini(u["id"]))
    return ctx


@app.template_filter("rupiah")
def rupiah(v):
    return "Rp " + f"{v:,}".replace(",", ".")


@app.template_filter("wa_tampil")
def wa_tampil(v):
    v = re.sub(r"\D", "", v or "")
    if len(v) >= 10:
        return f"+{v[:2]} {v[2:5]}-{v[5:9]}-{v[9:]}"
    return "+" + v if v else ""


@app.template_filter("tanggal")
def tanggal(v):
    try:
        return datetime.strptime(v, "%Y-%m-%d %H:%M:%S").strftime("%d %b %Y, %H:%M")
    except (TypeError, ValueError):
        return v or "-"


# ----------------------------------------------------------------------------
# Penghitung pengunjung
# Pengunjung unik dikenali lewat cookie acak "vid" (berlaku 1 tahun).
# Satu pengunjung dihitung "kunjungan baru" jika sudah >30 menit sejak aktivitas terakhir.
# ----------------------------------------------------------------------------
BOT_UA = ("bot", "crawler", "spider", "curl", "wget", "python-requests", "headless")
JEDA_KUNJUNGAN = timedelta(minutes=30)


@app.before_request
def catat_pengunjung():
    if request.method != "GET" or request.endpoint in (None, "static") \
            or request.path.startswith("/api/"):
        return
    ua = (request.headers.get("User-Agent") or "").lower()
    if any(b in ua for b in BOT_UA):
        return

    db = get_db()
    waktu = now()
    vid = request.cookies.get("vid", "")
    baris = None
    if re.fullmatch(r"[0-9a-f]{32}", vid):
        baris = db.execute("SELECT terakhir FROM visitors WHERE vid=?", (vid,)).fetchone()
    else:
        vid = uuid.uuid4().hex

    if baris is None:
        db.execute("INSERT INTO visitors (vid,pertama,terakhir,kunjungan) VALUES (?,?,?,1) ON CONFLICT (vid) DO NOTHING",
                   (vid, waktu, waktu))
        g.set_vid = vid
    else:
        try:
            lama = datetime.now() - datetime.strptime(baris["terakhir"], "%Y-%m-%d %H:%M:%S")
        except ValueError:
            lama = JEDA_KUNJUNGAN
        tambah = 1 if lama >= JEDA_KUNJUNGAN else 0
        db.execute("UPDATE visitors SET terakhir=?, kunjungan=kunjungan+? WHERE vid=?",
                   (waktu, tambah, vid))
    db.commit()


@app.after_request
def pasang_cookie_pengunjung(resp):
    vid = g.get("set_vid")
    if vid:
        resp.set_cookie("vid", vid, max_age=365 * 24 * 3600, httponly=True, samesite="Lax")
    return resp


def statistik_pengunjung():
    db = get_db()
    v = db.execute("SELECT COUNT(*) u, COALESCE(SUM(kunjungan),0) k FROM visitors").fetchone()
    return {
        "pengunjung": v["u"],
        "kunjungan": v["k"],
        "pengguna": db.execute("SELECT COUNT(*) c FROM users").fetchone()["c"],
        "ringkasan": db.execute("SELECT COUNT(*) c FROM summaries").fetchone()["c"],
    }


# ----------------------------------------------------------------------------
# Halaman publik
# ----------------------------------------------------------------------------
@app.route("/")
def beranda():
    if "user_id" in session:
        return redirect(url_for("dasbor"))
    ulasan = get_db().execute(
        "SELECT * FROM reviews ORDER BY id DESC LIMIT 12"
    ).fetchall()
    return render_template("beranda.html", stat=statistik_pengunjung(), kontak=KONTAK, ulasan=ulasan)


@app.route("/ulasan", methods=["POST"])
def tambah_ulasan():
    nama = request.form.get("nama", "").strip()
    peran = request.form.get("peran", "").strip() or "Pengguna Ringkas AI"
    komentar = request.form.get("komentar", "").strip()

    if not nama or not komentar:
        flash("Nama dan komentar wajib diisi.", "error")
    elif len(komentar) > 400:
        flash("Komentar maksimal 400 karakter.", "error")
    else:
        db = get_db()
        db.execute(
            "INSERT INTO reviews (nama, peran, komentar, dibuat) VALUES (?, ?, ?, ?)",
            (nama[:60], peran[:60], komentar, now())
        )
        db.commit()
        flash("Terima kasih! Ulasan Anda berhasil ditambahkan.", "ok")

    return redirect(url_for("beranda") + "#ulasan")


@app.route("/daftar", methods=["GET", "POST"])
def daftar():
    if request.method == "POST":
        nama = request.form.get("nama", "").strip()
        email = request.form.get("email", "").strip().lower()
        sandi = request.form.get("sandi", "")
        if not nama or not email or len(sandi) < 6:
            flash("Isi semua kolom. Kata sandi minimal 6 karakter.", "error")
        elif not re.match(r"^[^@\s]+@[^@\s]+\.[^@\s]+$", email):
            flash("Format email tidak valid.", "error")
        else:
            db = get_db()
            try:
                cur = db.execute(
                    "INSERT INTO users (nama,email,password_hash,dibuat) VALUES (?,?,?,?) RETURNING id",
                    (nama, email, generate_password_hash(sandi), now()))
                session["user_id"] = cur.fetchone()["id"]
                db.commit()
                flash("Akun berhasil dibuat. Selamat datang!", "ok")
                return redirect(url_for("dasbor"))
            except psycopg2.IntegrityError:
                db.rollback()
                flash("Email sudah terdaftar.", "error")
    return render_template("daftar.html")


@app.route("/masuk", methods=["GET", "POST"], endpoint="login")
def masuk():
    if request.method == "POST":
        email = request.form.get("email", "").strip().lower()
        sandi = request.form.get("sandi", "")
        u = get_db().execute("SELECT * FROM users WHERE email=?", (email,)).fetchone()
        if u and check_password_hash(u["password_hash"], sandi):
            session.clear()
            session["user_id"] = u["id"]
            return redirect(url_for("dasbor"))
        flash("Email atau kata sandi salah.", "error")
    return render_template("masuk.html")


@app.route("/keluar")
def keluar():
    session.clear()
    return redirect(url_for("beranda"))


# ----------------------------------------------------------------------------
# Dasbor
# ----------------------------------------------------------------------------
@app.route("/dasbor")
@login_required
def dasbor():
    u = user_sekarang()
    db = get_db()
    total = db.execute(
        "SELECT COUNT(*) c, COALESCE(SUM(kata_asli),0) a, COALESCE(SUM(kata_ringkas),0) r "
        "FROM summaries WHERE user_id=?", (u["id"],)).fetchone()
    hemat = max(total["a"] - total["r"], 0)
    menit_hemat = round(hemat / 200)  # asumsi kecepatan baca 200 kata/menit

    # grafik 7 hari
    grafik = []
    for i in range(6, -1, -1):
        d = datetime.now() - timedelta(days=i)
        c = db.execute("SELECT COUNT(*) c FROM summaries WHERE user_id=? AND dibuat LIKE ?",
                       (u["id"], d.strftime("%Y-%m-%d") + "%")).fetchone()["c"]
        grafik.append({"hari": d.strftime("%a %d"), "jumlah": c})
    maks = max([g_["jumlah"] for g_ in grafik] + [1])

    terbaru = db.execute(
        "SELECT * FROM summaries WHERE user_id=? ORDER BY id DESC LIMIT 5", (u["id"],)).fetchall()
    return render_template("dasbor.html", total=total["c"], hemat=hemat,
                           menit_hemat=menit_hemat, grafik=grafik, maks=maks, terbaru=terbaru)


# ----------------------------------------------------------------------------
# Ringkas AI
# ----------------------------------------------------------------------------
@app.route("/ringkas")
@login_required
def halaman_ringkas():
    return render_template("ringkas.html")


@app.route("/api/ringkas", methods=["POST"])
@login_required
def api_ringkas():
    u = user_sekarang()
    paket = PLANS[u["plan"]]
    data = request.get_json(silent=True) or {}
    teks = (data.get("teks") or "").strip()
    panjang = data.get("panjang", "sedang")
    judul = (data.get("judul") or "").strip()

    if panjang not in PANJANG:
        panjang = "sedang"
    if hitung_kata(teks) < 20:
        return jsonify(error="Teks terlalu pendek. Minimal 20 kata."), 400
    if len(teks) > paket["maks_karakter"]:
        return jsonify(error=f"Teks melebihi batas paket {paket['nama']} "
                             f"({paket['maks_karakter']:,} karakter). Upgrade untuk batas lebih besar."), 400
    terpakai = pemakaian_hari_ini(u["id"])
    if terpakai >= paket["kuota_harian"]:
        return jsonify(error="Kuota harian habis. Upgrade paket untuk menambah kuota."), 429

    ringkasan, kata_kunci = ringkas_teks(teks, panjang)
    if not judul:
        judul = " ".join(teks.split()[:7]) + "…"

    db = get_db()
    cur = db.execute(
        "INSERT INTO summaries (user_id,judul,asli,ringkasan,kata_kunci,panjang,kata_asli,kata_ringkas,dibuat) "
        "VALUES (?,?,?,?,?,?,?,?,?) RETURNING id",
        (u["id"], judul[:120], teks, ringkasan, ",".join(kata_kunci), panjang,
         hitung_kata(teks), hitung_kata(ringkasan), now()))
    new_id = cur.fetchone()["id"]
    db.commit()

    return jsonify(
        id=new_id, judul=judul, ringkasan=ringkasan,
        kata_kunci=kata_kunci if u["plan"] != "gratis" else [],
        kata_asli=hitung_kata(teks), kata_ringkas=hitung_kata(ringkasan),
        sisa_kuota=paket["kuota_harian"] - terpakai - 1)


# ----------------------------------------------------------------------------
# Ekstrak teks dari file (PDF, DOCX, TXT)
# ----------------------------------------------------------------------------
def ekstrak_teks(file):
    nama = file.filename.lower()
    data = file.read()

    if nama.endswith(".pdf"):
        reader = PdfReader(io.BytesIO(data))
        if reader.is_encrypted:
            raise ValueError("PDF diproteksi password, tidak bisa dibaca.")
        return "\n".join((p.extract_text() or "") for p in reader.pages)

    if nama.endswith(".docx"):
        doc = Document(io.BytesIO(data))
        bagian = [p.text for p in doc.paragraphs]
        for tabel in doc.tables:  # isi tabel ikut diambil
            for baris in tabel.rows:
                bagian.append(" ".join(c.text for c in baris.cells))
        return "\n".join(bagian)

    if nama.endswith(".txt"):
        try:
            return data.decode("utf-8")
        except UnicodeDecodeError:
            return data.decode("latin-1", errors="ignore")

    raise ValueError("Format file tidak didukung. Gunakan PDF, DOCX, atau TXT.")


@app.route("/api/ekstrak", methods=["POST"])
@login_required
def api_ekstrak():
    u = user_sekarang()
    paket = PLANS[u["plan"]]

    # Opsional: jadikan fitur berbayar -> hilangkan tanda # di 2 baris ini
    # if u["plan"] == "gratis":
    #     return jsonify(error="Unggah file tersedia di paket Pro."), 403

    file = request.files.get("file")
    if not file or not file.filename:
        return jsonify(error="Tidak ada file yang diunggah."), 400

    try:
        teks = ekstrak_teks(file)
    except ValueError as e:
        return jsonify(error=str(e)), 400
    except Exception:
        return jsonify(error="File tidak bisa dibaca. Pastikan file tidak rusak."), 400

    teks = re.sub(r"\n{3,}", "\n\n", teks).strip()
    if hitung_kata(teks) < 20:
        return jsonify(error="Teks tidak ditemukan. Jika PDF berupa hasil scan (gambar), "
                             "belum bisa dibaca."), 400

    dipotong = len(teks) > paket["maks_karakter"]
    return jsonify(teks=teks[:paket["maks_karakter"]], dipotong=dipotong)


# ----------------------------------------------------------------------------
# Riwayat
# ----------------------------------------------------------------------------
@app.route("/riwayat")
@login_required
def riwayat():
    u = user_sekarang()
    q = request.args.get("q", "").strip()
    sql = "SELECT * FROM summaries WHERE user_id=?"
    args = [u["id"]]
    if q:
        sql += " AND (judul ILIKE ? OR ringkasan ILIKE ?)"
        args += [f"%{q}%", f"%{q}%"]
    sql += " ORDER BY id DESC"
    if u["plan"] == "gratis":
        sql += f" LIMIT {RIWAYAT_GRATIS}"
    items = get_db().execute(sql, args).fetchall()
    return render_template("riwayat.html", items=items, q=q, batas=RIWAYAT_GRATIS)


@app.route("/riwayat/<int:sid>")
@login_required
def detail_riwayat(sid):
    s = get_db().execute("SELECT * FROM summaries WHERE id=? AND user_id=?",
                         (sid, session["user_id"])).fetchone()
    if not s:
        flash("Ringkasan tidak ditemukan.", "error")
        return redirect(url_for("riwayat"))
    return render_template("detail.html", s=s)


@app.route("/riwayat/<int:sid>/hapus", methods=["POST"])
@login_required
def hapus_riwayat(sid):
    db = get_db()
    db.execute("DELETE FROM summaries WHERE id=? AND user_id=?", (sid, session["user_id"]))
    db.commit()
    flash("Ringkasan dihapus.", "ok")
    return redirect(url_for("riwayat"))


# ----------------------------------------------------------------------------
# Unduh ringkasan (PDF / Word), termasuk ringkasan per bab
# ----------------------------------------------------------------------------
def _data_unduhan(s):
    return {
        "judul": s["judul"],
        "tanggal": tanggal(s["dibuat"]),
        "ringkasan": s["ringkasan"],
        "kunci": [k for k in (s["kata_kunci"] or "").split(",") if k],
        "kata_asli": s["kata_asli"], "kata_ringkas": s["kata_ringkas"],
        "bab": ringkasan_per_bab(s["asli"]),
    }


def _nama_berkas(judul, ekstensi):
    dasar = re.sub(r"[^A-Za-z0-9]+", "_", judul).strip("_")[:40] or "ringkasan"
    return f"Ringkasan_{dasar}.{ekstensi}"


def buat_docx(d):
    doc = Document()
    doc.add_heading(d["judul"], level=0)
    doc.add_paragraph(f"RingkasAI \u00b7 {d['tanggal']} \u00b7 {d['kata_asli']} kata menjadi {d['kata_ringkas']} kata")
    doc.add_heading("Ringkasan", level=1)
    doc.add_paragraph(d["ringkasan"])
    if d["kunci"]:
        p = doc.add_paragraph()
        p.add_run("Kata kunci: ").bold = True
        p.add_run(", ".join(d["kunci"]))
    if d["bab"]:
        doc.add_heading("Ringkasan per bab", level=1)
        for b in d["bab"]:
            doc.add_heading(b["nama"], level=2)
            for poin in b["poin"]:
                doc.add_paragraph(poin, style="List Bullet")
            if b["kunci"]:
                p = doc.add_paragraph()
                p.add_run("Kata kunci: ").bold = True
                p.add_run(", ".join(b["kunci"]))
    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


def buat_pdf(d):
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
    from reportlab.lib.units import cm
    from reportlab.platypus import ListFlowable, ListItem, Paragraph, SimpleDocTemplate, Spacer

    def aman(t):  # font bawaan PDF hanya mengenal Latin-1/cp1252
        return xml_escape(str(t).encode("cp1252", "replace").decode("cp1252"))

    st = getSampleStyleSheet()
    h1 = ParagraphStyle("h1", parent=st["Heading1"], textColor="#5b5ef0", fontSize=20, spaceAfter=4)
    h2 = ParagraphStyle("h2", parent=st["Heading2"], fontSize=14, spaceBefore=14, spaceAfter=4)
    h3 = ParagraphStyle("h3", parent=st["Heading3"], fontSize=12, spaceBefore=10, spaceAfter=3, textColor="#1e2140")
    isi = ParagraphStyle("isi", parent=st["BodyText"], fontSize=11, leading=16)
    kecil = ParagraphStyle("kecil", parent=isi, fontSize=9, textColor="#6b7090")

    el = [Paragraph(aman(d["judul"]), h1),
          Paragraph(aman(f"RingkasAI \u00b7 {d['tanggal']} \u00b7 {d['kata_asli']} kata menjadi {d['kata_ringkas']} kata"), kecil),
          Paragraph("Ringkasan", h2), Paragraph(aman(d["ringkasan"]), isi)]
    if d["kunci"]:
        el.append(Spacer(1, 6))
        el.append(Paragraph("<b>Kata kunci:</b> " + aman(", ".join(d["kunci"])), isi))
    if d["bab"]:
        el.append(Paragraph("Ringkasan per bab", h2))
        for b in d["bab"]:
            el.append(Paragraph(aman(b["nama"]), h3))
            el.append(ListFlowable([ListItem(Paragraph(aman(p), isi)) for p in b["poin"]],
                                   bulletType="bullet", start="\u2022", leftIndent=14))
            if b["kunci"]:
                el.append(Paragraph("<b>Kata kunci:</b> " + aman(", ".join(b["kunci"])), kecil))
    buf = io.BytesIO()
    SimpleDocTemplate(buf, pagesize=A4, leftMargin=2.2 * cm, rightMargin=2.2 * cm,
                      topMargin=2 * cm, bottomMargin=2 * cm, title=d["judul"][:100]).build(el)
    return buf.getvalue()


def buat_txt(d):
    baris = [d["judul"], "=" * min(len(d["judul"]), 60),
             f"RingkasAI \u00b7 {d['tanggal']} \u00b7 {d['kata_asli']} kata menjadi {d['kata_ringkas']} kata",
             "", "RINGKASAN", d["ringkasan"]]
    if d["kunci"]:
        baris += ["", "Kata kunci: " + ", ".join(d["kunci"])]
    if d["bab"]:
        baris += ["", "RINGKASAN PER BAB"]
        for b in d["bab"]:
            baris += ["", b["nama"]] + [f"- {p}" for p in b["poin"]]
            if b["kunci"]:
                baris.append("  Kata kunci: " + ", ".join(b["kunci"]))
    return ("\n".join(baris) + "\n").encode("utf-8")


def _kirim_unduhan(s, fmt):
    d = _data_unduhan(s)
    isi = {"pdf": buat_pdf, "docx": buat_docx, "txt": buat_txt}[fmt](d)
    mime = {"pdf": "application/pdf", "txt": "text/plain; charset=utf-8",
            "docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document"}[fmt]
    return Response(isi, mimetype=mime, headers={
        "Content-Disposition": f'attachment; filename="{_nama_berkas(s["judul"], fmt)}"',
        "Cache-Control": "no-store"})


@app.route("/riwayat/<int:sid>/unduh/<fmt>")
@login_required
def unduh_ringkasan(sid, fmt):
    if fmt not in ("pdf", "docx", "txt"):
        return jsonify(error="Format tidak dikenal."), 404
    s = ringkasan_milik(sid)
    if not s:
        flash("Ringkasan tidak ditemukan.", "error")
        return redirect(url_for("riwayat"))
    return _kirim_unduhan(s, fmt)


@app.route("/riwayat/terbaru/unduh/<fmt>")
@login_required
def unduh_terbaru(fmt):
    """Unduh ringkasan paling baru milik pengguna (dipakai tombol di halaman Ringkas AI)."""
    if fmt not in ("pdf", "docx", "txt"):
        return jsonify(error="Format tidak dikenal."), 404
    s = get_db().execute("SELECT * FROM summaries WHERE user_id=? ORDER BY id DESC LIMIT 1",
                         (session["user_id"],)).fetchone()
    if not s:
        flash("Belum ada ringkasan untuk diunduh.", "error")
        return redirect(url_for("halaman_ringkas"))
    return _kirim_unduhan(s, fmt)


# ----------------------------------------------------------------------------
# Flashcard & Mindmap (khusus pelanggan Pro / Bisnis)
# ----------------------------------------------------------------------------
def ringkasan_milik(sid):
    return get_db().execute("SELECT * FROM summaries WHERE id=? AND user_id=?",
                            (sid, session["user_id"])).fetchone()


def buat_flashcard(ringkasan, asli, maks=20, minimal=6):
    """Kartu isian: satu kata penting pada tiap kalimat dikosongkan (cloze).
    Depan = kalimat berlubang, belakang = kata yang hilang."""
    kalimat = pecah_kalimat(ringkasan)
    if len(kalimat) < minimal:  # ringkasan pendek -> tambah dari teks asli
        for k in pecah_kalimat(asli):
            if k not in kalimat:
                kalimat.append(k)
            if len(kalimat) >= minimal:
                break

    freq = Counter(w for k in pecah_kalimat(asli) for w in tokenisasi(k))
    dipakai, kartu = set(), []
    for k in kalimat:
        kandidat = sorted({w for w in tokenisasi(k) if len(w) > 3},
                          key=lambda w: (freq[w], len(w)), reverse=True)
        kandidat = [w for w in kandidat if re.search(r"\b" + re.escape(w) + r"\b", k, re.I)]
        if not kandidat:
            continue
        target = next((w for w in kandidat if w not in dipakai), kandidat[0])
        dipakai.add(target)
        pola = re.compile(r"\b" + re.escape(target) + r"\b", re.IGNORECASE)
        kartu.append({"depan": pola.sub("_____", k, count=1), "belakang": target})
        if len(kartu) >= maks:
            break
    return kartu


def _bersih_md(teks, maks=110):
    teks = re.sub(r"[#*_`\[\]<>|]", "", teks).strip()
    if len(teks) > maks:
        teks = teks[:maks].rsplit(" ", 1)[0] + "…"
    return teks


BAB_RE = re.compile(
    r"^\s*(?:BAB|Bab|BAGIAN|Bagian|CHAPTER|Chapter)\s+([IVXLC]+|\d+)\b[\s.:\-\u2013\u2014]*(.*)$")


def pisah_per_bab(asli):
    """Pecah teks menjadi [(judul_bab, isi)] berdasarkan penanda 'BAB I', 'Bab 2', 'Bagian 3', dst.
    Mengembalikan [] bila teks tidak punya penanda bab."""
    baris = asli.splitlines()
    penanda = []  # (indeks_baris, label, judul_di_baris_yang_sama)
    for i, b in enumerate(baris):
        if "...." in b:          # baris daftar isi (titik-titik penunjuk halaman)
            continue
        m = BAB_RE.match(b)
        if m and len(b) <= 120:
            penanda.append((i, m.group(1), m.group(2).strip()))
    if len(penanda) < 2:
        return []
    hasil = []
    for k, (i, label, judul) in enumerate(penanda):
        akhir = penanda[k + 1][0] if k + 1 < len(penanda) else len(baris)
        isi = baris[i + 1:akhir]
        if not judul:  # judul bab sering ada di baris berikutnya
            while isi and not isi[0].strip():
                isi.pop(0)
            if isi and len(isi[0].split()) <= 10 and not isi[0].strip().endswith("."):
                judul = isi.pop(0).strip()
        teks = "\n".join(isi).strip()
        if hitung_kata(teks) >= 12:  # abaikan entri daftar isi / bab kosong
            nama = f"Bab {label.upper()}" + (f" \u2013 {judul.title() if judul.isupper() else judul}" if judul else "")
            hasil.append((nama, teks))
    return hasil if len(hasil) >= 2 else []


def pisah_per_bagian(asli, maks_bagian=5):
    """Cadangan untuk teks tanpa penanda bab: bagi paragraf menjadi beberapa bagian berurutan."""
    paragraf = [p.strip() for p in re.split(r"\n\s*\n", asli) if hitung_kata(p) >= 12]
    if len(paragraf) < 3:
        return []
    n = min(maks_bagian, len(paragraf))
    ukuran = -(-len(paragraf) // n)
    return [(f"Bagian {k + 1}", "\n\n".join(paragraf[i:i + ukuran]))
            for k, i in enumerate(range(0, len(paragraf), ukuran))]


def ringkasan_per_bab(asli):
    """[{nama, poin:[kalimat], kunci:[kata]}] untuk tiap bab (atau bagian) pada teks. [] bila tak bisa dibagi."""
    hasil = []
    for nama, isi in (pisah_per_bab(asli) or pisah_per_bagian(asli)):
        ring, kunci = ringkas_teks(isi, "sedang")
        if len(pecah_kalimat(ring)) < 2 and len(pecah_kalimat(isi)) >= 3:
            ring, kunci = ringkas_teks(isi, "panjang")  # minimal 2 poin bila bab cukup panjang
        hasil.append({"nama": nama, "poin": pecah_kalimat(ring)[:4] or [ring], "kunci": kunci[:4]})
    return hasil


def buat_mindmap_md(judul, ringkasan, asli):
    """Peta konsep outline markdown. Bila teks punya bab: judul -> tiap bab -> ringkasan bab tsb.
    Tanpa bab: dibagi per bagian. Terlalu pendek: dikelompokkan per topik kata kunci."""
    bab = ringkasan_per_bab(asli)
    md = [f"# {_bersih_md(judul, 60)}"]
    if bab:
        for b in bab:
            md.append(f"## {_bersih_md(b['nama'], 60)}")
            md += [f"- {_bersih_md(k)}" for k in b["poin"]]
            if b["kunci"]:
                md.append(f"- Kata kunci: {', '.join(b['kunci'])}")
        return "\n".join(md)

    kalimat = pecah_kalimat(ringkasan) or pecah_kalimat(asli)
    freq = Counter(w for k in pecah_kalimat(asli) for w in tokenisasi(k))
    topik = [w for w, _ in freq.most_common(5)]
    cabang = {t: [] for t in topik}
    lain = []
    for k in kalimat:
        kata = set(tokenisasi(k))
        cocok = [t for t in topik if t in kata]
        if cocok:  # pilih topik yang paling sedikit isinya agar cabang seimbang
            cabang[min(cocok, key=lambda t: (len(cabang[t]), -freq[t]))].append(k)
        else:
            lain.append(k)
    for t in topik:
        if cabang[t]:
            md.append(f"## {t.capitalize()}")
            md += [f"- {_bersih_md(k)}" for k in cabang[t]]
    if lain:
        md.append("## Lainnya")
        md += [f"- {_bersih_md(k)}" for k in lain]
    return "\n".join(md)


@app.route("/flashcard")
@login_required
@premium_required
def flashcard():
    items = get_db().execute(
        "SELECT id, judul, dibuat FROM summaries WHERE user_id=? ORDER BY id DESC",
        (session["user_id"],)).fetchall()
    return render_template("flashcard.html", items=items, pilih=request.args.get("id", type=int))


@app.route("/api/flashcard/<int:sid>")
@login_required
@premium_required
def api_flashcard(sid):
    s = ringkasan_milik(sid)
    if not s:
        return jsonify(error="Ringkasan tidak ditemukan."), 404
    kartu = buat_flashcard(s["ringkasan"], s["asli"])
    if not kartu:
        return jsonify(error="Teks terlalu pendek untuk dibuat flashcard."), 400
    return jsonify(judul=s["judul"], kartu=kartu)


@app.route("/mindmap")
@login_required
@premium_required
def mindmap():
    items = get_db().execute(
        "SELECT id, judul, dibuat FROM summaries WHERE user_id=? ORDER BY id DESC",
        (session["user_id"],)).fetchall()
    return render_template("mindmap.html", items=items, pilih=request.args.get("id", type=int))


@app.route("/api/mindmap/<int:sid>")
@login_required
@premium_required
def api_mindmap(sid):
    s = ringkasan_milik(sid)
    if not s:
        return jsonify(error="Ringkasan tidak ditemukan."), 404
    return jsonify(judul=s["judul"], markdown=buat_mindmap_md(s["judul"], s["ringkasan"], s["asli"]))


# ----------------------------------------------------------------------------
# Langganan & Pembayaran Midtrans
# ----------------------------------------------------------------------------
@app.route("/langganan")
@login_required
def langganan():
    u = user_sekarang()
    pembayaran = get_db().execute(
        "SELECT * FROM payments WHERE user_id=? ORDER BY id DESC LIMIT 10", (u["id"],)).fetchall()
    return render_template(
        "langganan.html",
        pembayaran=pembayaran,
        client_key=os.getenv("MIDTRANS_CLIENT_KEY", "")
    )


@app.route("/bukti/<order_id>")
@login_required
def bukti(order_id):
    t = get_db().execute(
        "SELECT * FROM payments WHERE order_id=? AND user_id=?",
        (order_id, session["user_id"])).fetchone()
    if not t:
        flash("Bukti pembayaran tidak ditemukan.", "error")
        return redirect(url_for("langganan"))
    return render_template("bukti.html", t=t)


@app.route("/api/bayar", methods=["POST"])
@login_required
def api_bayar():
    data = request.get_json(silent=True) or {}
    kode = data.get("plan") or data.get("kode") or data.get("paket")

    if kode not in PLANS or kode == "gratis":
        return jsonify({"error": "Paket tidak valid"}), 400

    uid = session["user_id"]
    db = get_db()
    user = db.execute("SELECT nama, email FROM users WHERE id=?", (uid,)).fetchone()

    order_id = "RAI-" + uuid.uuid4().hex[:10].upper()
    harga = int(PLANS[kode]["harga"])

    db.execute(
        "INSERT INTO payments (user_id, plan, jumlah, dibuat, order_id, status) VALUES (?, ?, ?, ?, ?, ?)",
        (uid, kode, harga, now(), order_id, "pending")
    )
    db.commit()

    server_key = os.getenv("MIDTRANS_SERVER_KEY", "")
    url = "https://app.sandbox.midtrans.com/snap/v1/transactions"
    payload = {
        "transaction_details": {
            "order_id": order_id,
            "gross_amount": harga
        },
        "item_details": [{
            "id": kode,
            "price": harga,
            "quantity": 1,
            "name": f"Paket {PLANS[kode]['nama']} - Ringkas AI"
        }],
        "customer_details": {
            "first_name": user["nama"] if user else "Pengguna",
            "email": user["email"] if user else "user@example.com"
        }
    }

    res = requests.post(
        url,
        json=payload,
        auth=HTTPBasicAuth(server_key, ""),
        headers={"Accept": "application/json", "Content-Type": "application/json"}
    )

    if res.status_code not in (200, 201):
        return jsonify({"error": "Gagal membuat transaksi Midtrans", "detail": res.text}), 500

    snap_data = res.json()
    return jsonify({
        "token": snap_data.get("token"),
        "snap_token": snap_data.get("token"),
        "redirect_url": snap_data.get("redirect_url"),
        "order_id": order_id
    })


@app.route("/api/midtrans/notification", methods=["POST"])
def midtrans_webhook():
    data = request.get_json(silent=True) or {}
    order_id = data.get("order_id")
    status = data.get("transaction_status")

    if order_id and status in ("settlement", "capture"):
        db = get_db()
        pay = db.execute("SELECT user_id, plan FROM payments WHERE order_id=?", (order_id,)).fetchone()
        if pay:
            berakhir = (datetime.now() + timedelta(days=30)).strftime("%Y-%m-%d %H:%M:%S")
            db.execute("UPDATE payments SET status='settlement' WHERE order_id=?", (order_id,))
            db.execute("UPDATE users SET plan=?, plan_berakhir=? WHERE id=?", (pay["plan"], berakhir, pay["user_id"]))
            db.commit()

    return jsonify({"status": "ok"})


@app.route("/langganan/pilih", methods=["POST"])
@login_required
def pilih_paket():
    kode = request.form.get("paket")
    if kode not in PLANS:
        flash("Paket tidak valid.", "error")
        return redirect(url_for("langganan"))
    db = get_db()
    uid = session["user_id"]
    if kode == "gratis":
        db.execute("UPDATE users SET plan='gratis', plan_berakhir=NULL WHERE id=?", (uid,))
        flash("Paket diubah ke Gratis.", "ok")
    else:
        berakhir = (datetime.now() + timedelta(days=30)).strftime("%Y-%m-%d %H:%M:%S")
        db.execute("UPDATE users SET plan=?, plan_berakhir=? WHERE id=?", (kode, berakhir, uid))
        order_id = "RAI-" + uuid.uuid4().hex[:10].upper()
        db.execute("INSERT INTO payments (user_id,plan,jumlah,dibuat,order_id,status) VALUES (?,?,?,?,?,?)",
                   (uid, kode, PLANS[kode]["harga"], now(), order_id, "settlement"))
        flash(f"Paket {PLANS[kode]['nama']} aktif selama 30 hari. "
              "(Simulasi: belum terhubung ke payment gateway.)", "ok")
    db.commit()
    return redirect(url_for("langganan"))


# ----------------------------------------------------------------------------
# Pengaturan
# ----------------------------------------------------------------------------
@app.route("/pengaturan", methods=["GET", "POST"])
@login_required
def pengaturan():
    u = user_sekarang()
    if request.method == "POST":
        aksi = request.form.get("aksi")
        db = get_db()
        if aksi == "profil":
            nama = request.form.get("nama", "").strip()
            if nama:
                db.execute("UPDATE users SET nama=? WHERE id=?", (nama, u["id"]))
                db.commit()
                flash("Profil diperbarui.", "ok")
            else:
                flash("Nama tidak boleh kosong.", "error")
        elif aksi == "sandi":
            lama, baru = request.form.get("lama", ""), request.form.get("baru", "")
            if not check_password_hash(u["password_hash"], lama):
                flash("Kata sandi lama salah.", "error")
            elif len(baru) < 6:
                flash("Kata sandi baru minimal 6 karakter.", "error")
            else:
                db.execute("UPDATE users SET password_hash=? WHERE id=?",
                           (generate_password_hash(baru), u["id"]))
                db.commit()
                flash("Kata sandi diperbarui.", "ok")
        return redirect(url_for("pengaturan"))
    return render_template("pengaturan.html")


if __name__ == "__main__":
    app.run(debug=True, port=5000)