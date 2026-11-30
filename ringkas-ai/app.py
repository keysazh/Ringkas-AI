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
from docx import Document
from flask import (Flask, flash, g, jsonify, redirect, render_template,
                   request, session, url_for)
from pypdf import PdfReader
from werkzeug.security import check_password_hash, generate_password_hash

DATABASE_URL = os.environ.get("DATABASE_URL", "")

app = Flask(__name__, static_folder="public", static_url_path="")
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
    if not DATABASE_URL:
        raise RuntimeError("Environment variable DATABASE_URL belum diisi.")
    return psycopg2.connect(DATABASE_URL, sslmode=os.environ.get("DB_SSLMODE", "require"), connect_timeout=10)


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
    return render_template("beranda.html", stat=statistik_pengunjung(), kontak=KONTAK)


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


def buat_mindmap_md(judul, ringkasan, asli):
    """Peta konsep berbentuk outline markdown: judul -> topik utama -> poin."""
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

    md = [f"# {_bersih_md(judul, 60)}"]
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
# Langganan (simulasi pembayaran)
# ----------------------------------------------------------------------------
@app.route("/langganan")
@login_required
def langganan():
    u = user_sekarang()
    pembayaran = get_db().execute(
        "SELECT * FROM payments WHERE user_id=? ORDER BY id DESC LIMIT 10", (u["id"],)).fetchall()
    return render_template("langganan.html", pembayaran=pembayaran)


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
        db.execute("INSERT INTO payments (user_id,plan,jumlah,dibuat) VALUES (?,?,?,?)",
                   (uid, kode, PLANS[kode]["harga"], now()))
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