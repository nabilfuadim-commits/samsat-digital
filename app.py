import os
import io
import uuid
import calendar
import pymysql
import time
import re
import feedparser
import urllib.request
import math
from urllib.parse import unquote
from xml.sax.saxutils import escape as xml_escape
from urllib.error import URLError, HTTPError
from functools import wraps
from datetime import date, datetime, timedelta
from werkzeug.security import generate_password_hash, check_password_hash
from flask import Flask, render_template, request, redirect, url_for, flash, session, send_file
from dotenv import load_dotenv

from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_CENTER, TA_RIGHT
from reportlab.platypus import (
    SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, HRFlowable
)
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import cloudinary
import cloudinary.uploader

load_dotenv()

cloudinary.config(
    cloud_name=os.getenv('CLOUDINARY_CLOUD_NAME'),
    api_key=os.getenv('CLOUDINARY_API_KEY'),
    api_secret=os.getenv('CLOUDINARY_API_SECRET'),
    secure=True
)

app = Flask(__name__)
app.secret_key = os.getenv('SECRET_KEY', 'samsat_dev_fallback_key_ubah_di_env')
app.config['MAX_CONTENT_LENGTH'] = 5 * 1024 * 1024  # Batas maksimal upload bukti bayar: 5 MB

# UPLOAD_FOLDER = os.path.join('static', 'uploads', 'bukti')
# os.makedirs(UPLOAD_FOLDER, exist_ok=True)
ALLOWED_EXTENSIONS = {'png', 'jpg', 'jpeg', 'webp'}

def allowed_file(filename):
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS

def get_db_connection():
    return pymysql.connect(
        host=os.getenv('DB_HOST'),
        port=int(os.getenv('DB_PORT', 4000)),
        user=os.getenv('DB_USER'),
        password=os.getenv('DB_PASSWORD'),
        database=os.getenv('DB_NAME', 'db_samsat'),
        ssl={'ssl': {}},
        connect_timeout=10,
        cursorclass=pymysql.cursors.DictCursor
    )

@app.errorhandler(413)
def file_too_large(e):
    flash('Ukuran file bukti bayar terlalu besar. Maksimal ukuran file adalah 5 MB.', 'error')
    return redirect(url_for('portal_loket'))

# ==============================================================================
# INISIALISASI AKUN DEFAULT KE DATABASE db_samsat (JIKA TABEL MASIH KOSONG)
# ==============================================================================
def init_default_users():
    conn = get_db_connection()
    try:
        with conn.cursor() as cursor:
            cursor.execute("""
                CREATE TABLE IF NOT EXISTS pengguna_sistem (
                    ID_USER INT AUTO_INCREMENT PRIMARY KEY,
                    USERNAME VARCHAR(50) NOT NULL UNIQUE,
                    PASSWORD_HASH VARCHAR(255) NOT NULL,
                    NAMA_LENGKAP VARCHAR(100) NOT NULL,
                    ROLE ENUM('loket', 'admin') NOT NULL,
                    ID_PETUGAS INT NULL,
                    CREATED_AT TIMESTAMP DEFAULT CURRENT_TIMESTAMP
                )
            """)
            cursor.execute("SELECT COUNT(*) AS total FROM pengguna_sistem")
            if cursor.fetchone()['total'] == 0:
                akun_awal = [
                    ('loket01', generate_password_hash('loket123'), 'Petugas Loket 01', 'loket'),
                    ('admin', generate_password_hash('admin123'), 'Administrator SAMSAT', 'admin')
                ]
                cursor.executemany("""
                    INSERT INTO pengguna_sistem (USERNAME, PASSWORD_HASH, NAMA_LENGKAP, ROLE)
                    VALUES (%s, %s, %s, %s)
                """, akun_awal)
        conn.commit()
    except Exception as e:
        conn.rollback()
        print(f"Info init_default_users: {e}")
    finally:
        conn.close()

init_default_users()


def init_tanggal_validasi():
    """Pastikan kolom tanggal validasi tersedia untuk laporan periodik."""
    conn = get_db_connection()
    try:
        with conn.cursor() as cursor:
            cursor.execute("SHOW COLUMNS FROM kendaraan LIKE 'TGL_VALIDASI'")
            if not cursor.fetchone():
                cursor.execute(
                    "ALTER TABLE kendaraan ADD COLUMN TGL_VALIDASI DATE NULL "
                    "AFTER STATUS_CEK_FISIK"
                )
            # Data lama yang sudah tervalidasi diberi tanggal hari ini agar
            # langsung masuk ke laporan harian/mingguan/bulanan.
            cursor.execute("""
                UPDATE kendaraan
                SET TGL_VALIDASI = %s
                WHERE STATUS_CEK_FISIK = 'Tervalidasi' AND TGL_VALIDASI IS NULL
            """, (date.today(),))
        conn.commit()
    except Exception as e:
        conn.rollback()
        print(f"Info init_tanggal_validasi: {e}")
    finally:
        conn.close()


init_tanggal_validasi()


def pastikan_kolom_petugas_loket(cursor):
    """Pastikan kolom nomor loket & shift tersedia untuk manajemen petugas."""
    cursor.execute("SHOW COLUMNS FROM petugas_loket LIKE 'NO_LOKET'")
    if not cursor.fetchone():
        cursor.execute(
            "ALTER TABLE petugas_loket ADD COLUMN NO_LOKET VARCHAR(20) NULL"
        )
    cursor.execute("SHOW COLUMNS FROM petugas_loket LIKE 'SHIFT'")
    if not cursor.fetchone():
        cursor.execute(
            "ALTER TABLE petugas_loket ADD COLUMN SHIFT VARCHAR(20) NULL"
        )


def init_kolom_petugas_loket():
    """Pastikan kolom nomor loket & shift tersedia untuk manajemen petugas."""
    conn = get_db_connection()
    try:
        with conn.cursor() as cursor:
            pastikan_kolom_petugas_loket(cursor)
        conn.commit()
    except Exception as e:
        conn.rollback()
        print(f"Info init_kolom_petugas_loket: {e}")
    finally:
        conn.close()


init_kolom_petugas_loket()

# ==============================================================================
# PENGAMBIL BERITA & ARTIKEL EKSTERNAL (RSS KOMPAS.COM)
# ==============================================================================
_CACHE_BERITA = {'waktu': 0, 'data': []}

def ambil_gambar_artikel(url_artikel):
    """Ambil URL gambar utama (og:image) dari halaman artikel sumber berita."""
    try:
        permintaan = urllib.request.Request(
            url_artikel,
            headers={'User-Agent': 'Mozilla/5.0 (compatible; SAMSATCORE-NewsBot/1.0)'}
        )
        with urllib.request.urlopen(permintaan, timeout=4) as respons:
            html = respons.read(300000).decode('utf-8', errors='ignore')

        pola_og_image = (
            r'<meta[^>]+(?:property|name)=["\']og:image(?::secure_url)?["\'][^>]+content=["\']([^"\']+)["\']'
            r'|<meta[^>]+content=["\']([^"\']+)["\'][^>]+(?:property|name)=["\']og:image["\']'
        )
        cocok = re.search(pola_og_image, html, re.IGNORECASE)
        if cocok:
            return cocok.group(1) or cocok.group(2)
    except (URLError, HTTPError, TimeoutError, UnicodeDecodeError, ValueError):
        return None
    except Exception:
        return None
    return None

def ambil_berita_eksternal():
    sekarang = time.time()
    if _CACHE_BERITA['data'] and (sekarang - _CACHE_BERITA['waktu'] < 1800):
        return _CACHE_BERITA['data']

    sumber_rss = [
        {
            'kategori': 'Perpajakan',
            'url': 'https://news.google.com/rss/search?q=pajak+kendaraan+bermotor+site:kompas.com&hl=id&gl=ID&ceid=ID:id'
        },
        {
            'kategori': 'STNK',
            'url': 'https://news.google.com/rss/search?q=perpanjang+STNK+cek+fisik+site:kompas.com&hl=id&gl=ID&ceid=ID:id'
        },
        {
            'kategori': 'Keamanan Berkendara',
            'url': 'https://news.google.com/rss/search?q=keselamatan+berkendara+safety+riding+site:kompas.com&hl=id&gl=ID&ceid=ID:id'
        }
    ]

    hasil_berita = []
    for sumber in sumber_rss:
        try:
            feed = feedparser.parse(sumber['url'])
            for entry in feed.entries[:2]:
                ringkasan_bersih = re.sub('<[^<]+?>', '', entry.get('summary', '')).strip()
                if len(ringkasan_bersih) > 150:
                    ringkasan_bersih = ringkasan_bersih[:147] + '...'

                sumber_nama = entry.get('source', {}).get('title', 'Kompas.com')
                tgl_publikasi = entry.get('published', '')[:16]
                link_artikel = entry.get('link', '#')

                hasil_berita.append({
                    'KATEGORI': sumber['kategori'],
                    'JUDUL': entry.get('title', 'Berita Otomotif & SAMSAT'),
                    'RINGKASAN': ringkasan_bersih or 'Klik tombol di bawah untuk membaca berita selengkapnya di portal sumber.',
                    'LINK': link_artikel,
                    'SUMBER': sumber_nama,
                    'TANGGAL': tgl_publikasi,
                    'GAMBAR': ambil_gambar_artikel(link_artikel) if link_artikel != '#' else None
                })
        except Exception as e:
            print(f"Gagal memuat RSS {sumber['kategori']}: {e}")

    if not hasil_berita:
        hasil_berita = [
            {
                'KATEGORI': 'Perpajakan',
                'JUDUL': 'Cara Menghitung Denda Pajak Kendaraan Bermotor yang Terlambat',
                'RINGKASAN': 'Simulasi perhitungan denda PKB 2 persen per bulan dan SWDKLLJ yang berlaku di kantor SAMSAT.',
                'LINK': 'https://otomotif.kompas.com',
                'SUMBER': 'Kompas.com (Offline Mode)',
                'TANGGAL': 'Terbaru',
                'GAMBAR': None
            },
            {
                'KATEGORI': 'STNK',
                'JUDUL': 'Syarat dan Biaya Pengesahan STNK Tahunan Serta Ganti Plat 5 Tahunan',
                'RINGKASAN': 'Dokumen e-KTP asli, STNK, dan prosedur cek fisik rangka mesin kendaraan di gerai SAMSAT.',
                'LINK': 'https://otomotif.kompas.com',
                'SUMBER': 'Kompas.com (Offline Mode)',
                'TANGGAL': 'Terbaru',
                'GAMBAR': None
            },
            {
                'KATEGORI': 'Keamanan Berkendara',
                'JUDUL': 'Pentingnya Pengecekan Ban dan Sistem Pengereman Sebelum Perjalanan',
                'RINGKASAN': 'Panduan keselamatan berkendara dari pakar safety riding untuk mencegah kecelakaan di jalan raya.',
                'LINK': 'https://otomotif.kompas.com',
                'SUMBER': 'Kompas.com (Offline Mode)',
                'TANGGAL': 'Terbaru',
                'GAMBAR': None
            }
        ]

    _CACHE_BERITA['waktu'] = sekarang
    _CACHE_BERITA['data'] = hasil_berita
    return hasil_berita

# ==============================================================================
# OTENTIKASI & ROLE-BASED ACCESS CONTROL (DATABASE)
# ==============================================================================
def role_required(allowed_roles):
    def decorator(f):
        @wraps(f)
        def decorated_function(*args, **kwargs):
            user_role = session.get('user_role')
            if not user_role:
                flash('Silakan login terlebih dahulu untuk mengakses halaman ini.', 'error')
                default_role = allowed_roles[0] if allowed_roles else 'loket'
                return redirect(url_for('login', role=default_role, next=request.path))
            if user_role not in allowed_roles:
                flash('Anda tidak memiliki izin akses untuk halaman tersebut.', 'error')
                return redirect(url_for('portal_loket' if user_role == 'loket' else 'portal_admin'))
            return f(*args, **kwargs)
        return decorated_function
    return decorator

@app.route('/login', methods=['GET', 'POST'])
def login():
    if request.method == 'POST':
        role = request.form.get('role', '').strip()
        username = request.form.get('username', '').strip()
        password = request.form.get('password', '').strip()
        next_url = request.form.get('next', '').strip()

        if not role or not username or not password:
            flash('Semua kolom login wajib diisi.', 'error')
            return redirect(url_for('login', role=role or 'loket'))

        conn = get_db_connection()
        try:
            with conn.cursor() as cursor:
                cursor.execute("""
                    SELECT * FROM pengguna_sistem 
                    WHERE USERNAME = %s AND ROLE = %s
                """, (username, role))
                user = cursor.fetchone()
        finally:
            conn.close()

        if user and check_password_hash(user['PASSWORD_HASH'], password):
            session['user_id'] = user['ID_USER']
            session['user_role'] = user['ROLE']
            session['user_name'] = user['NAMA_LENGKAP']
            session['id_petugas'] = user.get('ID_PETUGAS')
            flash(f"Selamat datang, {user['NAMA_LENGKAP']}!", 'success')

            if next_url and next_url.startswith('/'):
                return redirect(next_url)
            return redirect(url_for('portal_loket' if role == 'loket' else 'portal_admin'))

        flash('Username, kata sandi, atau peran tidak sesuai.', 'error')
        return redirect(url_for('login', role=role))

    return render_template(
        'login.html',
        default_role=request.args.get('role', 'loket'),
        next_url=request.args.get('next', '')
    )

@app.route('/logout')
def logout():
    session.clear()
    flash('Anda telah keluar dari sesi internal.', 'success')
    return redirect(url_for('portal_user'))

@app.route('/')
def home():
    return redirect(url_for('portal_user'))

# ==============================================================================
# 1. PORTAL WAJIB PAJAK / USER (DFD 1.2.1, 1.2.3, 1.3 Output, 1.4 Output)
# ==============================================================================
@app.route('/user')
def portal_user():
    nik_cari = request.args.get('nik', '').strip()
    profil = None
    daftar_kendaraan = []
    daftar_tagihan = []

    conn = get_db_connection()
    try:
        with conn.cursor() as cursor:
            cursor.execute("SELECT * FROM jenis_kendaraan")
            jenis_kendaraan = cursor.fetchall()

            if nik_cari:
                cursor.execute("SELECT * FROM wajib_pajak WHERE NIK = %s", (nik_cari,))
                profil = cursor.fetchone()

                if profil:
                    cursor.execute("""
                        SELECT k.*, j.*
                        FROM kendaraan k
                        LEFT JOIN jenis_kendaraan j ON k.KODE_JENIS = j.KODE_JENIS
                        WHERE k.NIK = %s
                    """, (nik_cari,))
                    daftar_kendaraan = cursor.fetchall()

                    cursor.execute("""
                        SELECT p.*, k.NO_POLISI, k.MERK_TIPE, t.TARIF_SWDKLLJ,
                               b.NO_TRANSAKSI, b.KODE_BAYAR, b.TGL_TRANSAKSI,
                               b.`JUMLAH__BULAN__TELAT` AS BULAN_TELAT,
                               b.NOMINAL_DENDA_PKB, b.STATUS_BAYAR
                        FROM penetapan_pajak_tahunan p
                        JOIN kendaraan k ON p.NO_POLISI = k.NO_POLISI
                        LEFT JOIN tarif_pkb_swdkllj t ON p.ID_TARIF = t.ID_TARIF
                        LEFT JOIN pembayaran_dan_denda b ON p.ID_PENETAPAN = b.ID_PENETAPAN
                        WHERE k.NIK = %s
                        ORDER BY p.TGL_JATUH_TEMPO DESC
                    """, (nik_cari,))
                    daftar_tagihan = cursor.fetchall()
    finally:
        conn.close()

    daftar_berita = ambil_berita_eksternal()

    return render_template(
        'user.html',
        nik_cari=nik_cari,
        profil=profil,
        daftar_kendaraan=daftar_kendaraan,
        daftar_tagihan=daftar_tagihan,
        jenis_kendaraan=jenis_kendaraan,
        daftar_berita=daftar_berita
    )

# Proses 1.2.1 & 1.2.3: Wajib Pajak mendaftarkan data KTP & STNK/Cek Fisik
@app.route('/user/daftar-kendaraan', methods=['POST'])
def user_daftar_kendaraan():
    nik = request.form.get('NIK', '').strip()
    nama = request.form.get('NAMA_LENGKAP', '').strip()
    alamat = request.form.get('ALAMAT', '').strip()
    no_hp = request.form.get('NO_HP', '').strip()
    email = request.form.get('EMAIL', '').strip()

    no_polisi = request.form.get('NO_POLISI', '').strip().upper()
    kode_jenis = request.form.get('KODE_JENIS', '').strip()
    no_rangka = request.form.get('NO_RANGKA', '').strip().upper()
    no_mesin = request.form.get('NO_MESIN', '').strip().upper()
    merk_tipe = request.form.get('MERK_TIPE', '').strip()
    tahun_buat = request.form.get('TAHUN_PEMBUATAN', '').strip()

    if not all([nik, nama, alamat, no_hp, email, no_polisi, kode_jenis, no_rangka, no_mesin, merk_tipe, tahun_buat]):
        flash('Semua kolom pendaftaran wajib diisi lengkap.', 'error')
        return redirect(url_for('portal_user', nik=nik))

    conn = get_db_connection()
    try:
        with conn.cursor() as cursor:
            cursor.execute("""
                INSERT INTO wajib_pajak (NIK, NAMA_LENGKAP, ALAMAT, NO_HP, EMAIL)
                VALUES (%s, %s, %s, %s, %s)
                ON DUPLICATE KEY UPDATE NAMA_LENGKAP=%s, ALAMAT=%s, NO_HP=%s, EMAIL=%s
            """, (nik, nama, alamat, no_hp, email, nama, alamat, no_hp, email))

            cursor.execute("""
                INSERT INTO kendaraan (NO_POLISI, KODE_JENIS, NIK, NO_RANGKA, NO_MESIN, MERK_TIPE, TAHUN_PEMBUATAN, STATUS_CEK_FISIK)
                VALUES (%s, %s, %s, %s, %s, %s, %s, 'Menunggu Validasi')
            """, (no_polisi, kode_jenis, nik, no_rangka, no_mesin, merk_tipe, tahun_buat))
        conn.commit()
        flash('Data pemilik dan berkas kendaraan berhasil dikirim. Silakan tunggu validasi Petugas Loket.', 'success')
    except Exception as e:
        conn.rollback()
        flash(f'Gagal menyimpan data: {str(e)}', 'error')
    finally:
        conn.close()

    return redirect(url_for('portal_user', nik=nik))

# Proses Output 1.4: Cetak e-TBPKP / Struk PDF. Dapat dicetak wajib pajak
# kapan saja selama penetapannya ada — sudah lunas maupun belum lunas —
# karena status pembayaran selalu tercantum jelas di dalam dokumen.
@app.route('/user/cetak-bukti/<no_transaksi>')
def cetak_bukti_bayar(no_transaksi):
    conn = get_db_connection()
    try:
        with conn.cursor() as cursor:
            cursor.execute("""
                SELECT b.NO_TRANSAKSI, b.KODE_BAYAR, b.TGL_TRANSAKSI,
                       b.`JUMLAH__BULAN__TELAT` AS BULAN_TELAT,
                       b.NOMINAL_DENDA_PKB, b.STATUS_BAYAR,
                       p.ID_PENETAPAN, p.TAHUN_PAJAK, p.TGL_PENETAPAN, p.TGL_JATUH_TEMPO, p.POKOK_PKB,
                       t.TARIF_SWDKLLJ,
                       k.NO_POLISI, k.KODE_JENIS, k.NO_RANGKA, k.NO_MESIN, k.MERK_TIPE, k.TAHUN_PEMBUATAN,
                       w.NIK, w.NAMA_LENGKAP, w.ALAMAT, w.NO_HP,
                       COALESCE(pt.NAMA_PETUGAS, 'Petugas Loket SAMSAT') AS NAMA_PETUGAS
                FROM pembayaran_dan_denda b
                JOIN penetapan_pajak_tahunan p ON b.ID_PENETAPAN = p.ID_PENETAPAN
                JOIN kendaraan k ON p.NO_POLISI = k.NO_POLISI
                JOIN wajib_pajak w ON k.NIK = w.NIK
                LEFT JOIN tarif_pkb_swdkllj t ON p.ID_TARIF = t.ID_TARIF
                LEFT JOIN petugas_loket pt ON b.ID_PETUGAS = pt.ID_PETUGAS
                WHERE b.NO_TRANSAKSI = %s
            """, (no_transaksi,))
            bukti = cursor.fetchone()
    finally:
        conn.close()

    if not bukti:
        flash('Bukti bayar tidak ditemukan di database.', 'error')
        return redirect(url_for('portal_user'))

    return render_template('cetak_bukti.html', b=bukti)


# Proses pembayaran dari portal wajib pajak: unggah bukti transfer (opsional),
# status menjadi Lunas sehingga e-TBPKP dapat langsung dicetak oleh wajib
# pajak dan bukti fotonya dapat diakses petugas loket.
@app.route('/user/bayar/<path:no_transaksi>', methods=['POST'])
def user_bayar_lunas(no_transaksi):
    no_transaksi = unquote(unquote(no_transaksi)).strip()
    nik_form = request.form.get('NIK', '').strip()

    def redirect_user(nik):
        return redirect(url_for('portal_user', nik=nik) + '#cek-tagihan') if nik else redirect(url_for('portal_user'))

    conn = get_db_connection()
    try:
        with conn.cursor() as cursor:
            cursor.execute("""
                SELECT b.STATUS_BAYAR, w.NIK, k.NO_POLISI
                FROM pembayaran_dan_denda b
                JOIN penetapan_pajak_tahunan p ON b.ID_PENETAPAN = p.ID_PENETAPAN
                JOIN kendaraan k ON p.NO_POLISI = k.NO_POLISI
                JOIN wajib_pajak w ON k.NIK = w.NIK
                WHERE b.NO_TRANSAKSI = %s
            """, (no_transaksi,))
            transaksi = cursor.fetchone()
    finally:
        conn.close()

    if not transaksi:
        flash(f"Transaksi #{no_transaksi} tidak ditemukan.", 'error')
        return redirect_user(nik_form)

    nik_tujuan = transaksi['NIK'] or nik_form
    if transaksi['STATUS_BAYAR'] == 'Lunas':
        flash(f"Tagihan kendaraan {transaksi['NO_POLISI']} sudah berstatus Lunas. Bukti bayar dapat dicetak dari daftar tagihan Anda.", 'success')
        return redirect_user(nik_tujuan)

    url_foto = None
    file = request.files.get('bukti_foto')
    if file and file.filename:
        if not allowed_file(file.filename):
            flash("Format bukti transfer tidak didukung. Gunakan file JPG, PNG, atau WEBP (maks. 5 MB).", 'error')
            return redirect_user(nik_tujuan)
        stamp = datetime.now().strftime('%Y%m%d%H%M%S')
        unik = uuid.uuid4().hex[:6].upper()
        try:
            hasil_upload = cloudinary.uploader.upload(
                file,
                folder="samsat_bukti_bayar",
                public_id=f"BUKTI_{no_transaksi}_{stamp}_{unik}",
                resource_type="image"
            )
            url_foto = hasil_upload.get('secure_url')
        except Exception as e:
            flash(f"Gagal mengunggah bukti transfer: {str(e)}", 'error')
            return redirect_user(nik_tujuan)

    conn = get_db_connection()
    try:
        with conn.cursor() as cursor:
            if url_foto:
                cursor.execute("""
                    UPDATE pembayaran_dan_denda
                    SET STATUS_BAYAR = 'Lunas', TGL_TRANSAKSI = NOW(), BUKTI_FOTO = %s
                    WHERE NO_TRANSAKSI = %s AND STATUS_BAYAR <> 'Lunas'
                """, (url_foto, no_transaksi))
            else:
                cursor.execute("""
                    UPDATE pembayaran_dan_denda
                    SET STATUS_BAYAR = 'Lunas', TGL_TRANSAKSI = NOW()
                    WHERE NO_TRANSAKSI = %s AND STATUS_BAYAR <> 'Lunas'
                """, (no_transaksi,))
            if cursor.rowcount == 0:
                conn.rollback()
                flash(f"Tagihan kendaraan {transaksi['NO_POLISI']} sudah berstatus Lunas.", 'success')
                return redirect_user(nik_tujuan)
        conn.commit()
        flash(
            f"Pembayaran kendaraan {transaksi['NO_POLISI']} berhasil dilunasi. "
            f"Bukti bayar (e-TBPKP) dapat dicetak dari daftar tagihan Anda.",
            'success'
        )
    except Exception as e:
        conn.rollback()
        flash(f"Gagal melunasi pembayaran: {str(e)}", 'error')
    finally:
        conn.close()

    return redirect_user(nik_tujuan)
@app.route('/loket')
@role_required(['loket', 'admin'])
def portal_loket():
    # ==========================================================
    # 1. PARAMETER FILTER & PAGINATION KENDARAAN (TAHAP 1)
    # ==========================================================
    page = request.args.get('page', 1, type=int)
    if page < 1:
        page = 1
    search = request.args.get('q', '', type=str).strip()
    sort = request.args.get('sort', '', type=str).strip()

    per_page = 5
    offset = (page - 1) * per_page

    sort_mapping = {
        'nopol-asc': 'k.NO_POLISI ASC',
        'nopol-desc': 'k.NO_POLISI DESC',
        'nama-asc': 'w.NAMA_LENGKAP ASC',
        'nama-desc': 'w.NAMA_LENGKAP DESC',
        'status-asc': 'k.STATUS_CEK_FISIK ASC',
        'status-desc': 'k.STATUS_CEK_FISIK DESC',
        'tahun-desc': 'k.TAHUN_PEMBUATAN DESC',
        'tahun-asc': 'k.TAHUN_PEMBUATAN ASC',
    }
    order_by = sort_mapping.get(sort, 'k.NO_POLISI ASC')

    # ==========================================================
    # 2. PARAMETER FILTER & PAGINATION TAGIHAN / PELUNASAN (TAHAP 3)
    # ==========================================================
    page_t = request.args.get('page_t', 1, type=int)
    if page_t < 1:
        page_t = 1
    search_t = request.args.get('q_t', '', type=str).strip()
    sort_t = request.args.get('sort_t', '', type=str).strip()

    per_page_t = 5
    offset_t = (page_t - 1) * per_page_t

    sort_t_mapping = {
        'tgl-desc': 'p.TGL_PENETAPAN DESC',
        'tgl-asc': 'p.TGL_PENETAPAN ASC',
        'nopol-asc': 'k.NO_POLISI ASC',
        'nopol-desc': 'k.NO_POLISI DESC',
        'nama-asc': 'w.NAMA_LENGKAP ASC',
        'nama-desc': 'w.NAMA_LENGKAP DESC',
        'status-asc': 'b.STATUS_BAYAR ASC',
        'status-desc': 'b.STATUS_BAYAR DESC',
        'jt-asc': 'p.TGL_JATUH_TEMPO ASC',
        'jt-desc': 'p.TGL_JATUH_TEMPO DESC',
    }
    order_by_t = sort_t_mapping.get(sort_t, 'p.TGL_PENETAPAN DESC')

    conn = get_db_connection()
    try:
        with conn.cursor() as cursor:
            # --- QUERY 1: DATA KENDARAAN ---
            params = []
            where_clause = ""
            if search:
                where_clause = "WHERE k.NO_POLISI LIKE %s OR w.NAMA_LENGKAP LIKE %s OR k.NIK LIKE %s"
                like_val = f"%{search}%"
                params.extend([like_val, like_val, like_val])

            cursor.execute(f"""
                SELECT COUNT(*) AS total,
                       SUM(CASE WHEN k.STATUS_CEK_FISIK = 'Tervalidasi' THEN 1 ELSE 0 END) AS total_tervalidasi
                FROM kendaraan k
                JOIN wajib_pajak w ON k.NIK = w.NIK
                {where_clause}
            """, params)
            count_kendaraan = cursor.fetchone()
            total_kendaraan = count_kendaraan['total']
            total_tervalidasi = int(count_kendaraan['total_tervalidasi'] or 0)
            total_pages = math.ceil(total_kendaraan / per_page) if total_kendaraan > 0 else 1

            cursor.execute(f"""
                SELECT k.*, w.NAMA_LENGKAP
                FROM kendaraan k
                JOIN wajib_pajak w ON k.NIK = w.NIK
                {where_clause}
                ORDER BY {order_by}
                LIMIT %s OFFSET %s
            """, params + [per_page, offset])
            kendaraan_list = cursor.fetchall()

            # --- QUERY 2 & 3: DATA MASTER TARIF & PETUGAS (UTUH) ---
            cursor.execute("SELECT * FROM tarif_pkb_swdkllj")
            tarif_list = cursor.fetchall()

            cursor.execute("SELECT * FROM petugas_loket")
            petugas_list = cursor.fetchall()

            # --- QUERY 4: DATA PENETAPAN & PELUNASAN (SEARCH, SORT, LIMIT & OFFSET) ---
            params_t = []
            where_clause_t = ""
            if search_t:
                where_clause_t = "WHERE b.KODE_BAYAR LIKE %s OR b.NO_TRANSAKSI LIKE %s OR k.NO_POLISI LIKE %s OR w.NAMA_LENGKAP LIKE %s"
                like_val_t = f"%{search_t}%"
                params_t.extend([like_val_t, like_val_t, like_val_t, like_val_t])

            cursor.execute(f"""
                SELECT COUNT(*) AS total
                FROM penetapan_pajak_tahunan p
                JOIN kendaraan k ON p.NO_POLISI = k.NO_POLISI
                JOIN wajib_pajak w ON k.NIK = w.NIK
                LEFT JOIN tarif_pkb_swdkllj t ON p.ID_TARIF = t.ID_TARIF
                LEFT JOIN pembayaran_dan_denda b ON p.ID_PENETAPAN = b.ID_PENETAPAN
                {where_clause_t}
            """, params_t)
            total_penetapan = cursor.fetchone()['total']
            total_pages_t = math.ceil(total_penetapan / per_page_t) if total_penetapan > 0 else 1

            cursor.execute(f"""
                SELECT p.*, k.NO_POLISI, w.NAMA_LENGKAP, w.NIK, t.TARIF_SWDKLLJ,
                       b.NO_TRANSAKSI, b.KODE_BAYAR, b.NOMINAL_DENDA_PKB,
                       b.`JUMLAH__BULAN__TELAT` AS BULAN_TELAT, b.STATUS_BAYAR,
                       b.TGL_TRANSAKSI, b.BUKTI_FOTO
                FROM penetapan_pajak_tahunan p
                JOIN kendaraan k ON p.NO_POLISI = k.NO_POLISI
                JOIN wajib_pajak w ON k.NIK = w.NIK
                LEFT JOIN tarif_pkb_swdkllj t ON p.ID_TARIF = t.ID_TARIF
                LEFT JOIN pembayaran_dan_denda b ON p.ID_PENETAPAN = b.ID_PENETAPAN
                {where_clause_t}
                ORDER BY {order_by_t}
                LIMIT %s OFFSET %s
            """, params_t + [per_page_t, offset_t])
            penetapan_list = cursor.fetchall()
    finally:
        conn.close()

    return render_template(
        'loket.html',
        kendaraan_list=kendaraan_list,
        tarif_list=tarif_list,
        petugas_list=petugas_list,
        penetapan_list=penetapan_list,
        # State Pagination Kendaraan
        total_kendaraan=total_kendaraan,
        total_tervalidasi=total_tervalidasi,
        page=page,
        per_page=per_page,
        total_pages=total_pages,
        search=search,
        sort=sort,
        # State Pagination Tagihan / Pelunasan
        total_penetapan=total_penetapan,
        page_t=page_t,
        per_page_t=per_page_t,
        total_pages_t=total_pages_t,
        search_t=search_t,
        sort_t=sort_t,
        today_iso=date.today().strftime('%Y-%m-%d')
    )
# Proses 1.2.2: Validasi Cek Fisik Kendaraan
@app.route('/loket/validasi-fisik/<path:no_polisi>', methods=['POST'])
@role_required(['loket', 'admin'])
def loket_validasi_fisik(no_polisi):
    # Ubah '%20' (termasuk jika ter-encode 2x) kembali menjadi spasi biasa
    no_polisi_decoded = unquote(unquote(no_polisi)).strip()
    no_polisi_pencocokan = no_polisi_decoded.replace(' ', '').replace('+', '').upper()
    
    conn = get_db_connection()
    try:
        with conn.cursor() as cursor:
            cursor.execute("""
                UPDATE kendaraan
                SET STATUS_CEK_FISIK = 'Tervalidasi', TGL_VALIDASI = %s
                WHERE UPPER(REPLACE(NO_POLISI, ' ', '')) = %s
            """, (date.today(), no_polisi_pencocokan))
            
            if cursor.rowcount == 0:
                flash(f'Gagal: Nomor polisi "{no_polisi_decoded}" tidak ditemukan di database.', 'error')
                return redirect(url_for('portal_loket'))
                
        conn.commit()
        flash(f'Berkas cek fisik kendaraan {no_polisi_decoded} berhasil divalidasi.', 'success')
    except Exception as e:
        conn.rollback()
        flash(f'Gagal memvalidasi cek fisik: {str(e)}', 'error')
    finally:
        conn.close()
    return redirect(url_for('portal_loket'))
# ==============================================================================
# LAPORAN VALIDASI BERKAS (HARIAN / MINGGUAN / BULANAN)
# ==============================================================================
NAMA_BULAN_ID = (
    'Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni',
    'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'
)

WARNA_GELAP = colors.HexColor('#09251C')
WARNA_TERANG = colors.HexColor('#F5F7F8')
WARNA_AKSEN = colors.HexColor('#FFB22C')


def format_tanggal_id(nilai):
    if not nilai:
        return '-'
    if isinstance(nilai, datetime):
        nilai = nilai.date()
    if isinstance(nilai, str):
        try:
            nilai = datetime.strptime(nilai, '%Y-%m-%d').date()
        except ValueError:
            return nilai
    return f"{nilai.day} {NAMA_BULAN_ID[nilai.month - 1]} {nilai.year}"


def format_waktu_id(nilai):
    return f"{format_tanggal_id(nilai)} pukul {nilai.strftime('%H:%M')} WIB"


@app.template_filter('tanggal_id')
def filter_tanggal_id(nilai):
    return format_tanggal_id(nilai)


def hitung_periode_laporan(periode, acuan):
    periode = (periode or 'harian').lower()
    if periode not in ('harian', 'mingguan', 'bulanan'):
        periode = 'harian'

    if periode == 'harian':
        mulai = akhir = acuan
        label = f"Harian — {format_tanggal_id(acuan)}"
    elif periode == 'mingguan':
        mulai = acuan - timedelta(days=6)
        akhir = acuan
        label = (
            f"Mingguan — {format_tanggal_id(mulai)} "
            f"s.d. {format_tanggal_id(akhir)}"
        )
    else:
        mulai = acuan.replace(day=1)
        akhir = acuan.replace(
            day=calendar.monthrange(acuan.year, acuan.month)[1]
        )
        label = f"Bulanan — {NAMA_BULAN_ID[acuan.month - 1]} {acuan.year}"

    return periode, mulai, akhir, label


def buat_pdf_laporan_validasi(data, periode_label, mulai, akhir, dicetak, nama_petugas):
    buffer = io.BytesIO()
    lebar_halaman, tinggi_halaman = landscape(A4)
    margin_kiri = margin_kanan = 32
    lebar_isi = lebar_halaman - margin_kiri - margin_kanan

    doc = SimpleDocTemplate(
        buffer,
        pagesize=landscape(A4),
        leftMargin=margin_kiri,
        rightMargin=margin_kanan,
        topMargin=26,
        bottomMargin=34,
        title='Laporan Validasi Berkas Cek Fisik Kendaraan',
        author=f'SAMSAT DIGITAL - {nama_petugas}',
        subject='Laporan validasi berkas kendaraan'
    )

    styles = getSampleStyleSheet()
    band_judul = ParagraphStyle(
        'bandJudul', parent=styles['Normal'], fontName='Helvetica-Bold',
        fontSize=15, leading=17, textColor=WARNA_TERANG
    )
    band_sub = ParagraphStyle(
        'bandSub', parent=styles['Normal'], fontName='Helvetica',
        fontSize=6.3, leading=8, textColor=colors.HexColor('#CFDDD7')
    )
    band_kanan = ParagraphStyle(
        'bandKanan', parent=styles['Normal'], fontName='Helvetica-Bold',
        fontSize=8, leading=10, textColor=WARNA_AKSEN, alignment=TA_RIGHT
    )
    judul_laporan = ParagraphStyle(
        'judulLaporan', parent=styles['Normal'], fontName='Helvetica-Bold',
        fontSize=12.5, leading=15, textColor=WARNA_GELAP, alignment=TA_CENTER
    )
    label_meta = ParagraphStyle(
        'labelMeta', parent=styles['Normal'], fontName='Helvetica-Bold',
        fontSize=6.6, leading=8.2, textColor=colors.HexColor('#4E5B56')
    )
    nilai_meta = ParagraphStyle(
        'nilaiMeta', parent=styles['Normal'], fontName='Helvetica',
        fontSize=7.2, leading=8.8, textColor=WARNA_GELAP
    )
    th_style = ParagraphStyle(
        'thLaporan', parent=styles['Normal'], fontName='Helvetica-Bold',
        fontSize=6.9, leading=8.2, textColor=colors.white, alignment=TA_CENTER
    )
    td_style = ParagraphStyle(
        'tdLaporan', parent=styles['Normal'], fontName='Helvetica',
        fontSize=6.9, leading=8.6, textColor=colors.HexColor('#1B2621')
    )
    td_tengah = ParagraphStyle(
        'tdTengah', parent=td_style, alignment=TA_CENTER
    )
    td_status_ok = ParagraphStyle(
        'tdStatusOk', parent=td_style, fontName='Helvetica-Bold',
        fontSize=6.8, leading=8.4, textColor=WARNA_TERANG, alignment=TA_CENTER
    )
    td_status_tunggu = ParagraphStyle(
        'tdStatusTunggu', parent=td_style, fontName='Helvetica-Bold',
        fontSize=6.6, leading=8.2, textColor=WARNA_GELAP, alignment=TA_CENTER
    )
    td_kosong = ParagraphStyle(
        'tdKosong', parent=td_style, alignment=TA_CENTER,
        textColor=colors.HexColor('#5D6964')
    )
    catatan_style = ParagraphStyle(
        'catatanLaporan', parent=styles['Normal'], fontName='Helvetica',
        fontSize=6.6, leading=8.8, textColor=colors.HexColor('#4E5B56')
    )
    tanda_tangan = ParagraphStyle(
        'tandaTangan', parent=styles['Normal'], fontName='Helvetica',
        fontSize=8, leading=12, textColor=WARNA_GELAP, alignment=TA_RIGHT
    )

    total = len(data)
    total_valid = sum(
        1 for item in data
        if (item.get('STATUS_CEK_FISIK') or '') == 'Tervalidasi'
    )
    total_tunggu = total - total_valid

    elemen = []

    band = Table(
        [[
            Paragraph(
                '<b>SAMSAT DIGITAL</b><br/>'
                '<font size="6.3" color="#CFDDD7">SISTEM ADMINISTRASI MANUNGGAL SATU ATAP</font>',
                band_judul
            ),
            Paragraph(
                'LAPORAN VALIDASI BERKAS<br/>'
                '<font size="6.3" color="#CFDDD7">CEK FISIK KENDARAAN BERMOTOR</font>',
                band_kanan
            )
        ]],
        colWidths=[lebar_isi * 0.68, lebar_isi * 0.32]
    )
    band.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, -1), WARNA_GELAP),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('LEFTPADDING', (0, 0), (0, 0), 14),
        ('RIGHTPADDING', (-1, 0), (-1, 0), 14),
        ('TOPPADDING', (0, 0), (-1, -1), 9),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 9),
    ]))
    elemen.append(band)
    elemen.append(Spacer(1, 11))
    elemen.append(Paragraph('LAPORAN VALIDASI BERKAS CEK FISIK KENDARAAN', judul_laporan))
    elemen.append(HRFlowable(
        width='100%', thickness=1.6, color=WARNA_AKSEN,
        spaceBefore=5, spaceAfter=9
    ))

    meta = Table([
        [
            Paragraph('PERIODE', label_meta), Paragraph(periode_label, nilai_meta),
            Paragraph('TOTAL BERKAS', label_meta), Paragraph(f'{total} kendaraan', nilai_meta)
        ],
        [
            Paragraph('RENTANG DATA', label_meta),
            Paragraph(f'{format_tanggal_id(mulai)} s.d. {format_tanggal_id(akhir)}', nilai_meta),
            Paragraph('TERVALIDASI', label_meta), Paragraph(f'{total_valid} kendaraan', nilai_meta)
        ],
        [
            Paragraph('PETUGAS', label_meta), Paragraph(nama_petugas, nilai_meta),
            Paragraph('BELUM TERVALIDASI', label_meta), Paragraph(f'{total_tunggu} kendaraan', nilai_meta)
        ],
        [
            Paragraph('DICETAK', label_meta), Paragraph(format_waktu_id(dicetak), nilai_meta),
            Paragraph('SUMBER DATA', label_meta), Paragraph('Basis data SAMSAT DIGITAL', nilai_meta)
        ],
    ], colWidths=[68, lebar_isi * 0.5 - 68, 86, lebar_isi * 0.5 - 86])
    meta.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (0, -1), WARNA_TERANG),
        ('BACKGROUND', (2, 0), (2, -1), WARNA_TERANG),
        ('GRID', (0, 0), (-1, -1), 0.4, colors.HexColor('#C9D3CE')),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('LEFTPADDING', (0, 0), (-1, -1), 6),
        ('RIGHTPADDING', (0, 0), (-1, -1), 6),
        ('TOPPADDING', (0, 0), (-1, -1), 4),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 4),
    ]))
    elemen.append(meta)
    elemen.append(Spacer(1, 10))

    headers = [
        'No', 'No. Polisi', 'Pemilik', 'Merk / Tipe',
        'No. Rangka / Mesin', 'Status Cek Fisik', 'Tgl. Validasi'
    ]
    baris = [[Paragraph(h, th_style) for h in headers]]
    gaya_tabel = [
        ('BACKGROUND', (0, 0), (-1, 0), WARNA_GELAP),
        ('LINEBELOW', (0, 0), (-1, 0), 1.1, WARNA_AKSEN),
        ('GRID', (0, 0), (-1, -1), 0.4, colors.HexColor('#C3CDC8')),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('ROWBACKGROUNDS', (0, 1), (-1, -1), [colors.white, WARNA_TERANG]),
        ('LEFTPADDING', (0, 0), (-1, -1), 5),
        ('RIGHTPADDING', (0, 0), (-1, -1), 5),
        ('TOPPADDING', (0, 0), (-1, -1), 4),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 4),
    ]

    for indeks, item in enumerate(data, start=1):
        status = item.get('STATUS_CEK_FISIK') or 'Menunggu Validasi'
        tahun = item.get('TAHUN_PEMBUATAN')
        tahun_text = f' ({tahun.year})' if hasattr(tahun, 'year') else (f' ({tahun})' if tahun else '')
        pemilik = (
            f"<b>{xml_escape(str(item.get('NAMA_LENGKAP') or '-'))}</b><br/>"
            f"<font size='5.8' color='#5A6660'>NIK: {xml_escape(str(item.get('NIK') or '-'))}</font>"
        )
        rangka_mesin = (
            f"R: {xml_escape(str(item.get('NO_RANGKA') or '-'))}<br/>"
            f"M: {xml_escape(str(item.get('NO_MESIN') or '-'))}"
        )
        status_style = td_status_ok if status == 'Tervalidasi' else td_status_tunggu
        baris.append([
            Paragraph(str(indeks), td_tengah),
            Paragraph(f"<b>{xml_escape(str(item.get('NO_POLISI') or '-'))}</b>", td_tengah),
            Paragraph(pemilik, td_style),
            Paragraph(xml_escape(f"{item.get('MERK_TIPE') or '-'}{tahun_text}"), td_style),
            Paragraph(rangka_mesin, td_style),
            Paragraph(xml_escape(status), status_style),
            Paragraph(format_tanggal_id(item.get('TGL_VALIDASI')), td_tengah),
        ])
        if status == 'Tervalidasi':
            gaya_tabel.append(('BACKGROUND', (5, indeks), (5, indeks), WARNA_GELAP))
        else:
            gaya_tabel.append(('BACKGROUND', (5, indeks), (5, indeks), WARNA_AKSEN))

    if not data:
        baris.append([
            Paragraph('Tidak ada data validasi pada periode ini.', td_kosong),
            '', '', '', '', '', ''
        ])
        gaya_tabel.extend([
            ('SPAN', (0, 1), (-1, 1)),
            ('ALIGN', (0, 1), (-1, 1), 'CENTER'),
        ])

    tabel = Table(
        baris,
        colWidths=[22, 78, 164, 152, 178, 94, lebar_isi - 688],
        repeatRows=1
    )
    tabel.setStyle(TableStyle(gaya_tabel))
    elemen.append(tabel)
    elemen.append(Spacer(1, 7))
    elemen.append(Paragraph(
        'Catatan: laporan ini memuat data kendaraan yang telah divalidasi pada '
        'periode terpilih. Status cek fisik mengikuti data terbaru pada basis data.',
        catatan_style
    ))
    elemen.append(Spacer(1, 14))

    tanda_tangan_table = Table(
        [[
            '',
            Paragraph(
                f"Surabaya, {format_tanggal_id(dicetak)}<br/><br/><br/>"
                f"<b>{xml_escape(nama_petugas)}</b><br/>"
                "<font size='6.6' color='#5A6660'>Petugas Loket</font>",
                tanda_tangan
            )
        ]],
        colWidths=[lebar_isi - 200, 200]
    )
    tanda_tangan_table.setStyle(TableStyle([
        ('VALIGN', (0, 0), (-1, -1), 'TOP'),
        ('LEFTPADDING', (0, 0), (-1, -1), 0),
        ('RIGHTPADDING', (0, 0), (-1, -1), 0),
        ('TOPPADDING', (0, 0), (-1, -1), 0),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 0),
    ]))
    elemen.append(tanda_tangan_table)

    def footer(canvas, _doc):
        canvas.saveState()
        canvas.setStrokeColor(colors.HexColor('#B9C4BF'))
        canvas.setLineWidth(0.5)
        canvas.line(margin_kiri, 25, lebar_halaman - margin_kanan, 25)
        canvas.setFont('Helvetica', 6.6)
        canvas.setFillColor(colors.HexColor('#4E5B56'))
        canvas.drawString(
            margin_kiri, 16,
            'SAMSAT DIGITAL - Laporan validasi berkas cek fisik kendaraan'
        )
        canvas.drawRightString(
            lebar_halaman - margin_kanan, 16,
            f'Halaman {canvas.getPageNumber()}'
        )
        canvas.restoreState()

    doc.build(elemen, onFirstPage=footer, onLaterPages=footer)
    buffer.seek(0)
    return buffer


def buat_excel_laporan_validasi(data, periode_label, mulai, akhir, dicetak, nama_petugas):
    from openpyxl.worksheet.properties import PageSetupProperties

    wb = Workbook()
    ws = wb.active
    ws.title = 'Validasi Berkas'

    total = len(data)
    total_valid = sum(
        1 for item in data
        if (item.get('STATUS_CEK_FISIK') or '') == 'Tervalidasi'
    )
    total_tunggu = total - total_valid
    last_col = 9
    last_letter = get_column_letter(last_col)
    last_row = 6 + max(total, 1)

    header_fill = PatternFill('solid', fgColor='09251C')
    light_fill = PatternFill('solid', fgColor='F5F7F8')
    amber_fill = PatternFill('solid', fgColor='FFB22C')
    white_font = Font(name='Calibri', size=10, bold=True, color='FFFFFF')
    dark_font = Font(name='Calibri', size=10, color='09251C')
    title_font = Font(name='Calibri', size=16, bold=True, color='FFFFFF')
    subtitle_font = Font(name='Calibri', size=11, bold=True, color='FFFFFF')
    meta_font = Font(name='Calibri', size=9.5, color='09251C')
    label_font = Font(name='Calibri', size=9, bold=True, color='3D4A44')
    thin = Side(style='thin', color='C3CDC8')
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    def isi_merge(rentang, fill):
        for row in ws[rentang]:
            for cell in row:
                cell.fill = fill

    ws.merge_cells(f'A1:{last_letter}1')
    ws['A1'] = 'SAMSAT DIGITAL'
    ws['A1'].font = title_font
    ws['A1'].alignment = Alignment(horizontal='left', vertical='center')
    isi_merge(f'A1:{last_letter}1', header_fill)
    ws.row_dimensions[1].height = 28

    ws.merge_cells(f'A2:{last_letter}2')
    ws['A2'] = 'LAPORAN VALIDASI BERKAS CEK FISIK KENDARAAN'
    ws['A2'].font = subtitle_font
    ws['A2'].alignment = Alignment(horizontal='left', vertical='center')
    isi_merge(f'A2:{last_letter}2', header_fill)
    ws.row_dimensions[2].height = 22

    ws.merge_cells(f'A3:{last_letter}3')
    ws['A3'] = (
        f"Periode: {periode_label}    |    "
        f"Rentang: {format_tanggal_id(mulai)} s.d. {format_tanggal_id(akhir)}"
    )
    ws['A3'].font = meta_font
    ws['A3'].alignment = Alignment(horizontal='left', vertical='center')
    isi_merge(f'A3:{last_letter}3', light_fill)
    ws.row_dimensions[3].height = 18

    ws.merge_cells(f'A4:{last_letter}4')
    ws['A4'] = (
        f"Dicetak: {format_waktu_id(dicetak)}    |    Petugas: {nama_petugas}    |    "
        f"Total: {total} kendaraan    |    Tervalidasi: {total_valid}    |    "
        f"Belum: {total_tunggu}"
    )
    ws['A4'].font = meta_font
    ws['A4'].alignment = Alignment(horizontal='left', vertical='center')
    isi_merge(f'A4:{last_letter}4', light_fill)
    ws.row_dimensions[4].height = 18

    headers = [
        'No', 'No. Polisi', 'Pemilik', 'NIK', 'Merk / Tipe',
        'No. Rangka', 'No. Mesin', 'Status Cek Fisik', 'Tgl. Validasi'
    ]
    for kolom, teks in enumerate(headers, start=1):
        cell = ws.cell(row=6, column=kolom, value=teks)
        cell.fill = header_fill
        cell.font = white_font
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        cell.border = border
    ws.row_dimensions[6].height = 24

    for indeks, item in enumerate(data, start=1):
        baris = 6 + indeks
        status = item.get('STATUS_CEK_FISIK') or 'Menunggu Validasi'
        tahun = item.get('TAHUN_PEMBUATAN')
        tahun_text = f" ({tahun.year})" if hasattr(tahun, 'year') else (f" ({tahun})" if tahun else '')
        tanggal = item.get('TGL_VALIDASI')

        nilai = [
            indeks,
            item.get('NO_POLISI') or '-',
            item.get('NAMA_LENGKAP') or '-',
            item.get('NIK') or '-',
            f"{item.get('MERK_TIPE') or '-'}{tahun_text}",
            item.get('NO_RANGKA') or '-',
            item.get('NO_MESIN') or '-',
            status,
            tanggal if tanggal else '-',
        ]
        for kolom, value in enumerate(nilai, start=1):
            cell = ws.cell(row=baris, column=kolom, value=value)
            cell.font = dark_font
            cell.border = border
            cell.fill = light_fill if indeks % 2 == 0 else PatternFill('solid', fgColor='FFFFFF')
            if kolom in (1, 2, 4, 8, 9):
                cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
            else:
                cell.alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
            if kolom == 9 and tanggal:
                cell.number_format = 'DD-MM-YYYY'

        status_cell = ws.cell(row=baris, column=8)
        if status == 'Tervalidasi':
            status_cell.fill = header_fill
            status_cell.font = Font(name='Calibri', size=9.5, bold=True, color='FFFFFF')
        else:
            status_cell.fill = amber_fill
            status_cell.font = Font(name='Calibri', size=9.5, bold=True, color='09251C')

    if not data:
        ws.merge_cells(start_row=7, start_column=1, end_row=7, end_column=last_col)
        cell = ws.cell(row=7, column=1, value='Tidak ada data validasi pada periode ini.')
        cell.font = dark_font
        cell.alignment = Alignment(horizontal='center', vertical='center')
        for kolom in range(1, last_col + 1):
            ws.cell(row=7, column=kolom).border = border
            ws.cell(row=7, column=kolom).fill = light_fill

    ws.auto_filter.ref = f'A6:{last_letter}{last_row}'
    ws.freeze_panes = 'A7'

    sig_row = last_row + 3
    for offset, teks, tebal in (
        (0, f"Surabaya, {format_tanggal_id(dicetak)}", False),
        (2, 'Petugas Loket', False),
        (4, nama_petugas, True),
    ):
        ws.merge_cells(
            start_row=sig_row + offset, start_column=7,
            end_row=sig_row + offset, end_column=9
        )
        cell = ws.cell(row=sig_row + offset, column=7, value=teks)
        cell.alignment = Alignment(horizontal='right', vertical='center')
        cell.font = Font(
            name='Calibri', size=9.5,
            bold=tebal, color='09251C'
        )

    widths = [5, 14, 24, 18, 30, 20, 20, 18, 14]
    for index, width in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(index)].width = width

    ws.page_setup.orientation = 'landscape'
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.print_title_rows = '6:6'
    ws.print_options.horizontalCentered = True
    ws.page_margins.left = 0.3
    ws.page_margins.right = 0.3
    ws.page_margins.top = 0.45
    ws.page_margins.bottom = 0.55
    ws.oddFooter.center.text = 'SAMSAT DIGITAL - Laporan Validasi Berkas'
    ws.oddFooter.right.text = 'Halaman &P dari &N'

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return output


@app.route('/loket/laporan-validasi')
@role_required(['loket', 'admin'])
def loket_laporan_validasi():
    periode = (request.args.get('periode') or 'harian').lower()
    tanggal_mentah = (request.args.get('tanggal') or '').strip()
    try:
        tanggal_acuan = datetime.strptime(tanggal_mentah, '%Y-%m-%d').date()
    except ValueError:
        tanggal_acuan = date.today()

    periode, mulai, akhir, periode_label = hitung_periode_laporan(
        periode, tanggal_acuan
    )

    conn = get_db_connection()
    try:
        with conn.cursor() as cursor:
            cursor.execute("""
                SELECT k.NO_POLISI, k.MERK_TIPE, k.TAHUN_PEMBUATAN,
                       k.NO_RANGKA, k.NO_MESIN, k.STATUS_CEK_FISIK,
                       k.TGL_VALIDASI, w.NAMA_LENGKAP, w.NIK
                FROM kendaraan k
                JOIN wajib_pajak w ON k.NIK = w.NIK
                WHERE k.TGL_VALIDASI BETWEEN %s AND %s
                ORDER BY k.TGL_VALIDASI ASC, k.NO_POLISI ASC
            """, (mulai, akhir))
            data = cursor.fetchall()
    finally:
        conn.close()

    dicetak = datetime.now()
    nama_petugas = session.get('user_name', 'Petugas Loket')
    format_output = (request.args.get('format') or 'html').lower()
    nama_file = f"Laporan_Validasi_{periode}_{tanggal_acuan.strftime('%Y%m%d')}"

    if format_output == 'pdf':
        buffer = buat_pdf_laporan_validasi(
            data, periode_label, mulai, akhir, dicetak, nama_petugas
        )
        return send_file(
            buffer,
            mimetype='application/pdf',
            as_attachment=True,
            download_name=f'{nama_file}.pdf'
        )

    if format_output in ('xlsx', 'excel'):
        buffer = buat_excel_laporan_validasi(
            data, periode_label, mulai, akhir, dicetak, nama_petugas
        )
        return send_file(
            buffer,
            mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            as_attachment=True,
            download_name=f'{nama_file}.xlsx'
        )

    total = len(data)
    total_valid = sum(
        1 for item in data
        if (item.get('STATUS_CEK_FISIK') or '') == 'Tervalidasi'
    )

    return render_template(
        'laporan_validasi.html',
        data=data,
        periode=periode,
        periode_label=periode_label,
        mulai=mulai,
        akhir=akhir,
        tanggal_acuan=tanggal_acuan,
        tanggal_iso=tanggal_acuan.strftime('%Y-%m-%d'),
        dicetak=dicetak,
        nama_petugas=nama_petugas,
        total=total,
        total_valid=total_valid,
        total_tunggu=total - total_valid,
        cetak=(request.args.get('cetak') == '1')
    )


# Proses 1.3.1 - 1.3.3: Perhitungan Pokok Pajak, Denda & Simpan Penetapan Tagihan
@app.route('/loket/tetapkan-pajak', methods=['POST'])
@role_required(['loket', 'admin'])
def tetapkan_pajak():
    no_polisi = request.form.get('NO_POLISI', '').strip().upper()
    id_tarif = request.form.get('ID_TARIF', '').strip()
    tahun_pajak = request.form.get('TAHUN_PAJAK', '').strip()
    tgl_jatuh_tempo_str = request.form.get('TGL_JATUH_TEMPO', '').strip()

    if not all([no_polisi, id_tarif, tahun_pajak, tgl_jatuh_tempo_str]):
        flash("Semua field penetapan pajak wajib diisi.", "error")
        return redirect(url_for('portal_loket'))

    conn = get_db_connection()
    try:
        with conn.cursor() as cursor:
            # 1. Validasi prasyarat cek fisik kendaraan
            cursor.execute("SELECT STATUS_CEK_FISIK FROM kendaraan WHERE NO_POLISI = %s", (no_polisi,))
            kendaraan = cursor.fetchone()
            if not kendaraan:
                flash(f"Kendaraan {no_polisi} tidak ditemukan di database.", "error")
                return redirect(url_for('portal_loket'))
            if kendaraan.get('STATUS_CEK_FISIK') != 'Tervalidasi':
                flash(f"Gagal menetapkan pajak: Kendaraan {no_polisi} belum lulus validasi cek fisik.", "error")
                return redirect(url_for('portal_loket'))

            # 2. Cegah penetapan ganda pada NO_POLISI + TAHUN_PAJAK yang sama
            cursor.execute("""
                SELECT ID_PENETAPAN FROM penetapan_pajak_tahunan
                WHERE NO_POLISI = %s AND TAHUN_PAJAK = %s
            """, (no_polisi, tahun_pajak))
            if cursor.fetchone():
                flash(f"Tagihan pajak untuk {no_polisi} pada Tahun Pajak {tahun_pajak} sudah pernah ditetapkan.", "error")
                return redirect(url_for('portal_loket'))

            # 3. Ambil pokok PKB dari master tarif
            cursor.execute("SELECT TARIF_PKB FROM tarif_pkb_swdkllj WHERE ID_TARIF = %s", (id_tarif,))
            tarif = cursor.fetchone()
            pokok_pkb = float(tarif['TARIF_PKB']) if tarif else float(request.form.get('POKOK_PKB', 0))

            # 4. Hitung keterlambatan & denda 2% per bulan (maks. 24 bulan)
            tgl_jt = datetime.strptime(tgl_jatuh_tempo_str, "%Y-%m-%d").date()
            hari_ini = date.today()
            bulan_telat = 0

            if hari_ini > tgl_jt:
                bulan_telat = (hari_ini.year - tgl_jt.year) * 12 + (hari_ini.month - tgl_jt.month)
                if hari_ini.day > tgl_jt.day:
                    bulan_telat += 1
                bulan_telat = min(max(bulan_telat, 1), 24)

            nominal_denda = round(pokok_pkb * 0.02 * bulan_telat)
            # 5. Simpan penetapan & pembayaran dalam satu transaksi atomik
            cursor.execute("""
                SELECT COALESCE(MAX(CAST(ID_PENETAPAN AS UNSIGNED)), 0) + 1 AS next_id 
                FROM penetapan_pajak_tahunan
            """)
            id_penetapan = int(cursor.fetchone()['next_id'])

            cursor.execute("""
                INSERT INTO penetapan_pajak_tahunan
                (ID_PENETAPAN, NO_POLISI, ID_TARIF, TAHUN_PAJAK, TGL_PENETAPAN, TGL_JATUH_TEMPO, POKOK_PKB)
                VALUES (%s, %s, %s, %s, NOW(), %s, %s)
            """, (str(id_penetapan), no_polisi, id_tarif, tahun_pajak, tgl_jatuh_tempo_str, pokok_pkb))

            kode_bayar = f"PAY-{id_penetapan:04d}-{uuid.uuid4().hex[:4].upper()}"
            no_transaksi = f"TRX-{id_penetapan:04d}-{uuid.uuid4().hex[:4].upper()}"

            cursor.execute("""
                INSERT INTO pembayaran_dan_denda
                (NO_TRANSAKSI, ID_PENETAPAN, KODE_BAYAR, `JUMLAH__BULAN__TELAT`, NOMINAL_DENDA_PKB, STATUS_BAYAR)
                VALUES (%s, %s, %s, %s, %s, 'Belum Lunas')
            """, (no_transaksi, str(id_penetapan), kode_bayar, bulan_telat, nominal_denda))


        conn.commit()
        flash(f"Penetapan pajak {no_polisi} berhasil disimpan (Telat {bulan_telat} bln, Denda Rp {nominal_denda:,.0f}).", "success")
    except Exception as e:
        conn.rollback()
        flash(f"Gagal menetapkan pajak: {str(e)}", "error")
    finally:
        conn.close()

    return redirect(url_for('portal_loket'))

# Proses 1.4.1 - 1.4.3: Input Pembayaran & Validasi Lunas dengan Foto Bukti
@app.route('/loket/konfirmasi-bayar/<path:no_transaksi>', methods=['POST'])
@role_required(['loket', 'admin'])
def konfirmasi_bayar(no_transaksi):
    no_transaksi = unquote(unquote(no_transaksi)).strip()
    if 'bukti_foto' not in request.files:
        flash("Gagal validasi: Foto bukti transaksi wajib dilampirkan!", "error")
        return redirect(url_for('portal_loket'))

    file = request.files['bukti_foto']
    if file.filename == '' or not allowed_file(file.filename):
        flash("Gagal validasi: Pilih file gambar bukti bayar (JPG, PNG, atau WEBP).", "error")
        return redirect(url_for('portal_loket'))

    stamp = datetime.now().strftime('%Y%m%d%H%M%S')
    unik = uuid.uuid4().hex[:6].upper()
    public_id = f"BUKTI_{no_transaksi}_{stamp}_{unik}"

    try:
        # Upload langsung dari stream memori ke Cloudinary
        hasil_upload = cloudinary.uploader.upload(
            file,
            folder="samsat_bukti_bayar",
            public_id=public_id,
            resource_type="image"
        )
        url_foto = hasil_upload.get('secure_url')
    except Exception as e:
        flash(f"Gagal mengunggah foto ke server penyimpanan: {str(e)}", "error")
        return redirect(url_for('portal_loket'))

    conn = get_db_connection()
    try:
        with conn.cursor() as cursor:
            id_petugas_login = session.get('id_petugas')
            cursor.execute("SHOW COLUMNS FROM pembayaran_dan_denda")
            kolom_bayar = [row['Field'] for row in cursor.fetchall()]

            if 'ID_PETUGAS' in kolom_bayar and id_petugas_login:
                cursor.execute("""
                    UPDATE pembayaran_dan_denda
                    SET STATUS_BAYAR = 'Lunas', TGL_TRANSAKSI = NOW(), BUKTI_FOTO = %s, ID_PETUGAS = %s
                    WHERE NO_TRANSAKSI = %s
                """, (url_foto, id_petugas_login, no_transaksi))
            else:
                cursor.execute("""
                    UPDATE pembayaran_dan_denda
                    SET STATUS_BAYAR = 'Lunas', TGL_TRANSAKSI = NOW(), BUKTI_FOTO = %s
                    WHERE NO_TRANSAKSI = %s
                """, (url_foto, no_transaksi))
        conn.commit()
        flash(f"Transaksi #{no_transaksi} berhasil divalidasi LUNAS dengan foto bukti transaksi.", "success")
    except Exception as e:
        conn.rollback()
        flash(f"Gagal memvalidasi pembayaran di database: {str(e)}", "error")
    finally:
        conn.close()

    return redirect(url_for('portal_loket'))

# ==============================================================================
# 3. PORTAL ADMIN (DFD 1.1 Master Data & DFD 1.5 Pelaporan Rekapitulasi)
# ==============================================================================
@app.route('/admin')
@role_required(['admin'])
def portal_admin():
    # 1. Ambil parameter pagination, search, dan sort dari URL
    page = request.args.get('page', 1, type=int)
    if page < 1:
        page = 1
    search = request.args.get('q', '', type=str).strip()
    sort = request.args.get('sort', '', type=str).strip()

    # Parameter pagination & pencarian monitoring bukti transfer (terpisah dari Wajib Pajak)
    page_bukti = request.args.get('page_b', 1, type=int)
    if page_bukti < 1:
        page_bukti = 1
    search_bukti = request.args.get('q_b', '', type=str).strip()

    per_page = 5  # Jumlah data per halaman (bisa diubah sesuai kebutuhan)
    offset = (page - 1) * per_page
    per_page_bukti = 5
    offset_bukti = (page_bukti - 1) * per_page_bukti

    # Whitelist kolom sort untuk keamanan dari SQL Injection
    sort_mapping = {
        '0-asc': 'NIK ASC',
        '0-desc': 'NIK DESC',
        '1-asc': 'NAMA_LENGKAP ASC',
        '1-desc': 'NAMA_LENGKAP DESC',
        '2-asc': 'ALAMAT ASC',
        '2-desc': 'ALAMAT DESC',
        '3-asc': 'NO_HP ASC',
        '3-desc': 'NO_HP DESC',
    }
    order_by = sort_mapping.get(sort, 'NIK ASC')

    conn = get_db_connection()
    try:
        with conn.cursor() as cursor:
            # 2. Siapkan filter pencarian (WHERE)
            params = []
            where_clause = ""
            if search:
                where_clause = "WHERE NIK LIKE %s OR NAMA_LENGKAP LIKE %s OR ALAMAT LIKE %s"
                like_val = f"%{search}%"
                params.extend([like_val, like_val, like_val])

            # Hitung total data Wajib Pajak untuk menghitung jumlah halaman
            cursor.execute(f"SELECT COUNT(*) AS total FROM wajib_pajak {where_clause}", params)
            count_row = cursor.fetchone()
            total_data = count_row['total'] if isinstance(count_row, dict) else count_row[0]
            total_pages = math.ceil(total_data / per_page) if total_data > 0 else 1

            # Ambil data Wajib Pajak sesuai halaman aktif (LIMIT & OFFSET)
            cursor.execute(f"""
                SELECT * FROM wajib_pajak
                {where_clause}
                ORDER BY {order_by}
                LIMIT %s OFFSET %s
            """, params + [per_page, offset])
            wajib_pajak = cursor.fetchall()

            # Query pemilik dengan lebih dari satu kendaraan:
            # GROUP BY per pemilik (NIK), HAVING COUNT(*) > 1.
            # Disesuaikan kondisi data saat ini (maks. 2 kendaraan/pemilik),
            # sehingga > 1 dipakai agar pemilik berkendaraan jamak tetap terbaca.
            cursor.execute("""
                SELECT w.NIK, w.NAMA_LENGKAP, w.ALAMAT, w.NO_HP, w.EMAIL,
                       COUNT(*) AS jumlah_kendaraan,
                       GROUP_CONCAT(k.NO_POLISI ORDER BY k.NO_POLISI SEPARATOR ', ') AS daftar_nopol
                FROM wajib_pajak w
                JOIN kendaraan k ON k.NIK = w.NIK
                GROUP BY w.NIK, w.NAMA_LENGKAP
                HAVING COUNT(*) > 1
                ORDER BY jumlah_kendaraan DESC, w.NAMA_LENGKAP ASC
            """)
            pemilik_jamak_list = cursor.fetchall()

            # Rincian kendaraan milik pemilik jamak (untuk CRUD kendaraan per pemilik)
            cursor.execute("""
                SELECT k.*, w.NAMA_LENGKAP
                FROM kendaraan k
                JOIN wajib_pajak w ON k.NIK = w.NIK
                WHERE k.NIK IN (
                    SELECT NIK FROM kendaraan GROUP BY NIK HAVING COUNT(*) > 1
                )
                ORDER BY w.NAMA_LENGKAP ASC, k.NO_POLISI ASC
            """)
            kendaraan_jamak_list = cursor.fetchall()

            # Master jenis kendaraan & seluruh wajib pajak (dropdown form kendaraan)
            cursor.execute("SELECT * FROM jenis_kendaraan ORDER BY KODE_JENIS ASC")
            jenis_kendaraan_list = cursor.fetchall()

            cursor.execute("""
                SELECT NIK, NAMA_LENGKAP FROM wajib_pajak ORDER BY NAMA_LENGKAP ASC
            """)
            wp_semua_list = cursor.fetchall()

            # Query rekap pendapatan (tetap seperti aslinya)
            cursor.execute("""
                SELECT COUNT(*) AS total_transaksi,
                       COALESCE(SUM(CASE WHEN b.STATUS_BAYAR = 'Lunas'
                            THEN (COALESCE(p.POKOK_PKB, 0) + COALESCE(t.TARIF_SWDKLLJ, 0) + COALESCE(b.NOMINAL_DENDA_PKB, 0))
                            ELSE 0 END), 0) AS total_pendapatan,
                       COALESCE(SUM(CASE WHEN b.STATUS_BAYAR = 'Lunas'
                            THEN COALESCE(b.NOMINAL_DENDA_PKB, 0)
                            ELSE 0 END), 0) AS total_denda
                FROM pembayaran_dan_denda b
                LEFT JOIN penetapan_pajak_tahunan p ON b.ID_PENETAPAN = p.ID_PENETAPAN
                LEFT JOIN tarif_pkb_swdkllj t ON p.ID_TARIF = t.ID_TARIF
            """)
            rekap = cursor.fetchone()

            # Query akun internal untuk manajemen petugas loket (role, no. loket, shift)
            cursor.execute("""
                SELECT u.ID_USER, u.USERNAME, u.NAMA_LENGKAP, u.ROLE, u.ID_PETUGAS,
                       p.NO_LOKET, p.SHIFT
                FROM pengguna_sistem u
                LEFT JOIN petugas_loket p ON u.ID_PETUGAS = p.ID_PETUGAS
                ORDER BY u.ID_USER ASC
            """)
            petugas_list = cursor.fetchall()

            # Query monitoring bukti transfer yang dikirim petugas loket
            params_bukti = []
            where_bukti = "WHERE b.BUKTI_FOTO IS NOT NULL AND b.BUKTI_FOTO <> ''"
            if search_bukti:
                like_bukti = f"%{search_bukti}%"
                where_bukti += (" AND (b.NO_TRANSAKSI LIKE %s OR b.KODE_BAYAR LIKE %s "
                                 "OR k.NO_POLISI LIKE %s OR w.NAMA_LENGKAP LIKE %s)")
                params_bukti.extend([like_bukti, like_bukti, like_bukti, like_bukti])

            cursor.execute(f"""
                SELECT COUNT(*) AS total
                FROM pembayaran_dan_denda b
                JOIN penetapan_pajak_tahunan p ON b.ID_PENETAPAN = p.ID_PENETAPAN
                JOIN kendaraan k ON p.NO_POLISI = k.NO_POLISI
                JOIN wajib_pajak w ON k.NIK = w.NIK
                {where_bukti}
            """, params_bukti)
            total_bukti = cursor.fetchone()['total']
            total_pages_bukti = math.ceil(total_bukti / per_page_bukti) if total_bukti > 0 else 1

            cursor.execute(f"""
                SELECT b.NO_TRANSAKSI, b.KODE_BAYAR, b.STATUS_BAYAR, b.TGL_TRANSAKSI, b.BUKTI_FOTO,
                       k.NO_POLISI, w.NAMA_LENGKAP,
                       COALESCE(pt.NAMA_PETUGAS, u.NAMA_LENGKAP, 'Petugas Loket') AS NAMA_PETUGAS
                FROM pembayaran_dan_denda b
                JOIN penetapan_pajak_tahunan p ON b.ID_PENETAPAN = p.ID_PENETAPAN
                JOIN kendaraan k ON p.NO_POLISI = k.NO_POLISI
                JOIN wajib_pajak w ON k.NIK = w.NIK
                LEFT JOIN petugas_loket pt ON b.ID_PETUGAS = pt.ID_PETUGAS
                LEFT JOIN pengguna_sistem u ON u.ID_PETUGAS = pt.ID_PETUGAS
                {where_bukti}
                ORDER BY b.TGL_TRANSAKSI DESC, b.NO_TRANSAKSI DESC
                LIMIT %s OFFSET %s
            """, params_bukti + [per_page_bukti, offset_bukti])
            bukti_list = cursor.fetchall()
    finally:
        conn.close()

    # Petugas terpilih dari dropdown nama (per kelompok role), bila ada
    petugas_loket_id = request.args.get('petugas_loket_id', type=int)
    petugas_admin_id = request.args.get('petugas_admin_id', type=int)
    petugas_loket_obj = next(
        (p for p in petugas_list if p['ID_USER'] == petugas_loket_id and p['ROLE'] == 'loket'),
        None
    )
    petugas_admin_obj = next(
        (p for p in petugas_list if p['ID_USER'] == petugas_admin_id and p['ROLE'] == 'admin'),
        None
    )

    # 3. Kirim semua data & variabel pagination ke admin.html
    return render_template(
        'admin.html',
        data=wajib_pajak,
        pemilik_jamak_list=pemilik_jamak_list,
        kendaraan_jamak_list=kendaraan_jamak_list,
        jenis_kendaraan_list=jenis_kendaraan_list,
        wp_semua_list=wp_semua_list,
        petugas_list=petugas_list,
        petugas_loket_obj=petugas_loket_obj,
        petugas_admin_obj=petugas_admin_obj,
        rekap=rekap,
        bukti_list=bukti_list,
        total_bukti=total_bukti,
        page_bukti=page_bukti,
        per_page_bukti=per_page_bukti,
        total_pages_bukti=total_pages_bukti,
        search_bukti=search_bukti,
        total_data=total_data,
        page=page,
        per_page=per_page,
        total_pages=total_pages,
        search=search,
        sort=sort
    )
# ==============================================================================
# CRUD ADMIN: WAJIB PAJAK & KENDARAAN PEMILIK JAMAK
# ==============================================================================
STATUS_KENDARAAN_VALID = ('Menunggu Validasi', 'Tervalidasi')


def _redirect_admin(anchor):
    if anchor not in ('master-wajib-pajak', 'pemilik-jamak'):
        anchor = 'master-wajib-pajak'
    return redirect(url_for('portal_admin') + f'#{anchor}')


def _parse_tanggal_kendaraan(nilai):
    """Terima tanggal YYYY-MM-DD (input date) atau tahun YYYY; selain itu None."""
    nilai = (nilai or '').strip()
    if not nilai:
        return None
    if re.fullmatch(r'\d{4}', nilai):
        return date(int(nilai), 1, 1)
    return datetime.strptime(nilai, '%Y-%m-%d').date()


def _validasi_wajib_pajak(nik, nama, alamat, no_hp, email, buat_baru=False):
    if buat_baru and (not nik.isdigit() or len(nik) != 16):
        return "NIK wajib berisi tepat 16 digit angka."
    if not nama:
        return "Nama lengkap wajib diisi."
    if not alamat:
        return "Alamat wajib diisi."
    if not re.fullmatch(r'[0-9+\-\s]{9,20}', no_hp or ''):
        return "Nomor HP wajib berisi 9-20 karakter angka (boleh diawali +)."
    if not re.fullmatch(r'[^@\s]+@[^@\s]+\.[^@\s]+', email or ''):
        return "Alamat email tidak valid."
    return ''


def _ambil_form_wajib_pajak():
    return (
        request.form.get('NIK', '').strip(),
        request.form.get('NAMA_LENGKAP', '').strip(),
        request.form.get('ALAMAT', '').strip(),
        request.form.get('NO_HP', '').strip(),
        request.form.get('EMAIL', '').strip(),
    )


def _ambil_form_kendaraan():
    return {
        'no_polisi': request.form.get('NO_POLISI', '').strip().upper(),
        'kode_jenis': request.form.get('KODE_JENIS', '').strip(),
        'nik': request.form.get('NIK', '').strip(),
        'no_rangka': request.form.get('NO_RANGKA', '').strip().upper(),
        'no_mesin': request.form.get('NO_MESIN', '').strip().upper(),
        'merk_tipe': request.form.get('MERK_TIPE', '').strip(),
        'tahun_pembuatan': request.form.get('TAHUN_PEMBUATAN', '').strip(),
        'masa_berlaku_stnk': request.form.get('MASA_BERLAKU_STNK', '').strip(),
        'status': request.form.get('STATUS_CEK_FISIK', '').strip() or 'Menunggu Validasi',
    }


def _validasi_kendaraan(data):
    if not data['no_polisi']:
        return "Nomor polisi wajib diisi."
    if not data['kode_jenis']:
        return "Jenis kendaraan wajib dipilih."
    if not data['nik']:
        return "Pemilik (NIK) wajib dipilih."
    if not data['no_rangka']:
        return "Nomor rangka wajib diisi."
    if not data['no_mesin']:
        return "Nomor mesin wajib diisi."
    if not data['merk_tipe']:
        return "Merk / tipe kendaraan wajib diisi."
    if not data['tahun_pembuatan']:
        return "Tanggal / tahun pembuatan wajib diisi."
    if data['status'] not in STATUS_KENDARAAN_VALID:
        return "Status cek fisik tidak valid."
    try:
        _parse_tanggal_kendaraan(data['tahun_pembuatan'])
        if data['masa_berlaku_stnk']:
            _parse_tanggal_kendaraan(data['masa_berlaku_stnk'])
    except ValueError:
        return "Format tanggal tidak valid (gunakan isian tanggal yang tersedia)."
    return ''


def _cari_kendaraan(cursor, no_polisi):
    pencocokan = unquote(unquote(no_polisi)).strip().replace(' ', '').replace('+', '').upper()
    cursor.execute("""
        SELECT * FROM kendaraan
        WHERE UPPER(REPLACE(NO_POLISI, ' ', '')) = %s
    """, (pencocokan,))
    return cursor.fetchone()


@app.route('/admin/wajib-pajak/tambah', methods=['POST'])
@role_required(['admin'])
def admin_tambah_wajib_pajak():
    nik, nama, alamat, no_hp, email = _ambil_form_wajib_pajak()
    anchor = request.form.get('ANCHOR', '').strip()
    error = _validasi_wajib_pajak(nik, nama, alamat, no_hp, email, buat_baru=True)
    if error:
        flash(error, 'error')
        return _redirect_admin(anchor)

    conn = get_db_connection()
    try:
        with conn.cursor() as cursor:
            cursor.execute("SELECT NIK FROM wajib_pajak WHERE NIK = %s", (nik,))
            if cursor.fetchone():
                flash(f"NIK {nik} sudah terdaftar. Gunakan Ubah untuk memperbarui data tersebut.", 'error')
                return _redirect_admin(anchor)
            cursor.execute("""
                INSERT INTO wajib_pajak (NIK, NAMA_LENGKAP, ALAMAT, NO_HP, EMAIL)
                VALUES (%s, %s, %s, %s, %s)
            """, (nik, nama, alamat, no_hp, email))
        conn.commit()
        flash(f"Wajib pajak {nama} (NIK {nik}) berhasil ditambahkan.", 'success')
    except Exception as e:
        conn.rollback()
        flash(f"Gagal menambahkan wajib pajak: {str(e)}", 'error')
    finally:
        conn.close()
    return _redirect_admin(anchor)


@app.route('/admin/wajib-pajak/<nik>/ubah', methods=['POST'])
@role_required(['admin'])
def admin_ubah_wajib_pajak(nik):
    # NIK adalah kunci utama yang tertaut ke kendaraan, jadi tidak diubah;
    # yang diperbarui adalah nama, alamat, dan kontak pemilik.
    _, nama, alamat, no_hp, email = _ambil_form_wajib_pajak()
    anchor = request.form.get('ANCHOR', '').strip()
    error = _validasi_wajib_pajak(nik, nama, alamat, no_hp, email)
    if error:
        flash(error, 'error')
        return _redirect_admin(anchor)

    conn = get_db_connection()
    try:
        with conn.cursor() as cursor:
            cursor.execute("SELECT NIK FROM wajib_pajak WHERE NIK = %s", (nik,))
            if not cursor.fetchone():
                flash(f"Wajib pajak dengan NIK {nik} tidak ditemukan.", 'error')
                return _redirect_admin(anchor)
            cursor.execute("""
                UPDATE wajib_pajak
                SET NAMA_LENGKAP = %s, ALAMAT = %s, NO_HP = %s, EMAIL = %s
                WHERE NIK = %s
            """, (nama, alamat, no_hp, email, nik))
        conn.commit()
        flash(f"Data wajib pajak {nama} (NIK {nik}) berhasil diperbarui.", 'success')
    except Exception as e:
        conn.rollback()
        flash(f"Gagal memperbarui wajib pajak: {str(e)}", 'error')
    finally:
        conn.close()
    return _redirect_admin(anchor)


@app.route('/admin/wajib-pajak/<nik>/hapus', methods=['POST'])
@role_required(['admin'])
def admin_hapus_wajib_pajak(nik):
    anchor = request.form.get('ANCHOR', '').strip() or 'master-wajib-pajak'

    conn = get_db_connection()
    try:
        with conn.cursor() as cursor:
            cursor.execute("SELECT NIK, NAMA_LENGKAP FROM wajib_pajak WHERE NIK = %s", (nik,))
            wp = cursor.fetchone()
            if not wp:
                flash(f"Wajib pajak dengan NIK {nik} tidak ditemukan.", 'error')
                return _redirect_admin(anchor)

            cursor.execute("SELECT COUNT(*) AS total FROM kendaraan WHERE NIK = %s", (nik,))
            jumlah_kendaraan = int(cursor.fetchone()['total'] or 0)
            if jumlah_kendaraan > 0:
                flash(
                    f"Wajib pajak {wp['NAMA_LENGKAP']} tidak dapat dihapus karena masih "
                    f"memiliki {jumlah_kendaraan} kendaraan. Hapus atau pindahkan "
                    f"kendaraan tersebut terlebih dahulu.",
                    'error'
                )
                return _redirect_admin(anchor)

            cursor.execute("DELETE FROM wajib_pajak WHERE NIK = %s", (nik,))
        conn.commit()
        flash(f"Wajib pajak {wp['NAMA_LENGKAP']} (NIK {nik}) berhasil dihapus.", 'success')
    except Exception as e:
        conn.rollback()
        flash(f"Gagal menghapus wajib pajak: {str(e)}", 'error')
    finally:
        conn.close()
    return _redirect_admin(anchor)


@app.route('/admin/kendaraan/tambah', methods=['POST'])
@role_required(['admin'])
def admin_tambah_kendaraan():
    data = _ambil_form_kendaraan()
    error = _validasi_kendaraan(data)
    if error:
        flash(error, 'error')
        return _redirect_admin('pemilik-jamak')

    conn = get_db_connection()
    try:
        with conn.cursor() as cursor:
            cursor.execute("SELECT NIK FROM wajib_pajak WHERE NIK = %s", (data['nik'],))
            pemilik = cursor.fetchone()
            if not pemilik:
                flash("Pemilik (NIK) yang dipilih tidak ditemukan di database.", 'error')
                return _redirect_admin('pemilik-jamak')

            cursor.execute("SELECT KODE_JENIS FROM jenis_kendaraan WHERE KODE_JENIS = %s", (data['kode_jenis'],))
            if not cursor.fetchone():
                flash("Jenis kendaraan yang dipilih tidak ditemukan di database.", 'error')
                return _redirect_admin('pemilik-jamak')

            if _cari_kendaraan(cursor, data['no_polisi']):
                flash(f"Kendaraan dengan nomor polisi {data['no_polisi']} sudah terdaftar.", 'error')
                return _redirect_admin('pemilik-jamak')

            cursor.execute("""
                INSERT INTO kendaraan (
                    NO_POLISI, KODE_JENIS, NIK, NO_RANGKA, NO_MESIN, MERK_TIPE,
                    TAHUN_PEMBUATAN, MASA_BERLAKU_STNK, STATUS_CEK_FISIK, TGL_VALIDASI
                ) VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
            """, (
                data['no_polisi'], data['kode_jenis'], data['nik'],
                data['no_rangka'], data['no_mesin'], data['merk_tipe'],
                _parse_tanggal_kendaraan(data['tahun_pembuatan']),
                _parse_tanggal_kendaraan(data['masa_berlaku_stnk']),
                data['status'],
                date.today() if data['status'] == 'Tervalidasi' else None,
            ))
        conn.commit()
        flash(f"Kendaraan {data['no_polisi']} berhasil ditambahkan untuk pemilik NIK {data['nik']}.", 'success')
    except Exception as e:
        conn.rollback()
        flash(f"Gagal menambahkan kendaraan: {str(e)}", 'error')
    finally:
        conn.close()
    return _redirect_admin('pemilik-jamak')


@app.route('/admin/kendaraan/<path:no_polisi>/ubah', methods=['POST'])
@role_required(['admin'])
def admin_ubah_kendaraan(no_polisi):
    data = _ambil_form_kendaraan()
    # NO_POLISI adalah kunci utama yang tertaut ke penetapan pajak, jadi
    # nilainya dikunci dari baris yang sedang diubah, bukan dari form.
    data['no_polisi'] = unquote(unquote(no_polisi)).strip().upper()
    error = _validasi_kendaraan(data)
    if error:
        flash(error, 'error')
        return _redirect_admin('pemilik-jamak')

    conn = get_db_connection()
    try:
        with conn.cursor() as cursor:
            kendaraan = _cari_kendaraan(cursor, data['no_polisi'])
            if not kendaraan:
                flash(f"Kendaraan {data['no_polisi']} tidak ditemukan di database.", 'error')
                return _redirect_admin('pemilik-jamak')

            cursor.execute("SELECT NIK FROM wajib_pajak WHERE NIK = %s", (data['nik'],))
            if not cursor.fetchone():
                flash("Pemilik (NIK) yang dipilih tidak ditemukan di database.", 'error')
                return _redirect_admin('pemilik-jamak')

            cursor.execute("SELECT KODE_JENIS FROM jenis_kendaraan WHERE KODE_JENIS = %s", (data['kode_jenis'],))
            if not cursor.fetchone():
                flash("Jenis kendaraan yang dipilih tidak ditemukan di database.", 'error')
                return _redirect_admin('pemilik-jamak')

            tgl_validasi = kendaraan.get('TGL_VALIDASI')
            if data['status'] == 'Tervalidasi' and kendaraan.get('STATUS_CEK_FISIK') != 'Tervalidasi':
                tgl_validasi = date.today()
            elif data['status'] != 'Tervalidasi':
                tgl_validasi = None

            cursor.execute("""
                UPDATE kendaraan
                SET KODE_JENIS = %s, NIK = %s, NO_RANGKA = %s, NO_MESIN = %s,
                    MERK_TIPE = %s, TAHUN_PEMBUATAN = %s, MASA_BERLAKU_STNK = %s,
                    STATUS_CEK_FISIK = %s, TGL_VALIDASI = %s
                WHERE NO_POLISI = %s
            """, (
                data['kode_jenis'], data['nik'], data['no_rangka'], data['no_mesin'],
                data['merk_tipe'], _parse_tanggal_kendaraan(data['tahun_pembuatan']),
                _parse_tanggal_kendaraan(data['masa_berlaku_stnk']),
                data['status'], tgl_validasi, kendaraan['NO_POLISI'],
            ))
        conn.commit()
        flash(f"Kendaraan {kendaraan['NO_POLISI']} berhasil diperbarui.", 'success')
    except Exception as e:
        conn.rollback()
        flash(f"Gagal memperbarui kendaraan: {str(e)}", 'error')
    finally:
        conn.close()
    return _redirect_admin('pemilik-jamak')


@app.route('/admin/kendaraan/<path:no_polisi>/hapus', methods=['POST'])
@role_required(['admin'])
def admin_hapus_kendaraan(no_polisi):
    conn = get_db_connection()
    try:
        with conn.cursor() as cursor:
            kendaraan = _cari_kendaraan(cursor, no_polisi)
            if not kendaraan:
                flash(f"Kendaraan {no_polisi} tidak ditemukan di database.", 'error')
                return _redirect_admin('pemilik-jamak')

            cursor.execute("""
                SELECT COUNT(*) AS total FROM penetapan_pajak_tahunan
                WHERE NO_POLISI = %s
            """, (kendaraan['NO_POLISI'],))
            jumlah_penetapan = int(cursor.fetchone()['total'] or 0)
            if jumlah_penetapan > 0:
                flash(
                    f"Kendaraan {kendaraan['NO_POLISI']} tidak dapat dihapus karena "
                    f"sudah memiliki {jumlah_penetapan} riwayat penetapan pajak.",
                    'error'
                )
                return _redirect_admin('pemilik-jamak')

            cursor.execute("DELETE FROM kendaraan WHERE NO_POLISI = %s", (kendaraan['NO_POLISI'],))
        conn.commit()
        flash(f"Kendaraan {kendaraan['NO_POLISI']} berhasil dihapus.", 'success')
    except Exception as e:
        conn.rollback()
        flash(f"Gagal menghapus kendaraan: {str(e)}", 'error')
    finally:
        conn.close()
    return _redirect_admin('pemilik-jamak')


@app.route('/admin/tambah-akun', methods=['POST'])
@role_required(['admin'])
def admin_tambah_akun():
    username = request.form.get('USERNAME', '').strip()
    password = request.form.get('PASSWORD', '').strip()
    nama_lengkap = request.form.get('NAMA_LENGKAP', '').strip()
    role = request.form.get('ROLE', '').strip()

    if not all([username, password, nama_lengkap, role]):
        flash("Semua field pembuatan akun wajib diisi.", "error")
        return redirect(url_for('portal_admin'))

    conn = get_db_connection()
    try:
        with conn.cursor() as cursor:
            # 1. Simpan ke tabel pengguna_sistem
            cursor.execute("""
                INSERT INTO pengguna_sistem (USERNAME, PASSWORD_HASH, NAMA_LENGKAP, ROLE)
                VALUES (%s, %s, %s, %s)
            """, (username, generate_password_hash(password), nama_lengkap, role))
            id_pengguna_baru = cursor.lastrowid

            # 2. Jika role adalah 'loket', otomatis masukkan ke tabel petugas_loket & tautkan ID_PETUGAS
            if role == 'loket':
                cursor.execute("SELECT COALESCE(MAX(ID_PETUGAS), 0) + 1 AS next_id FROM petugas_loket")
                id_petugas = int(cursor.fetchone()['next_id'])

                cursor.execute("SHOW COLUMNS FROM petugas_loket")
                kolom_db = [row['Field'] for row in cursor.fetchall()]

                data_petugas = {}
                if 'ID_PETUGAS' in kolom_db:
                    data_petugas['ID_PETUGAS'] = id_petugas
                if 'ID_PENGGUNA' in kolom_db:
                    data_petugas['ID_PENGGUNA'] = id_pengguna_baru
                if 'USERNAME' in kolom_db:
                    data_petugas['USERNAME'] = username
                if 'NAMA_PETUGAS' in kolom_db:
                    data_petugas['NAMA_PETUGAS'] = nama_lengkap
                if 'NAMA_LENGKAP' in kolom_db:
                    data_petugas['NAMA_LENGKAP'] = nama_lengkap
                if 'LOKET_TUGAS' in kolom_db:
                    data_petugas['LOKET_TUGAS'] = request.form.get('LOKET_TUGAS', '').strip() or 'Loket 1'
                if 'NO_LOKET' in kolom_db:
                    data_petugas['NO_LOKET'] = request.form.get('NO_LOKET', '').strip() or '1'
                if 'SHIFT' in kolom_db:
                    data_petugas['SHIFT'] = request.form.get('SHIFT', '').strip() or 'Pagi'

                kolom_str = ", ".join(data_petugas.keys())
                placeholder_str = ", ".join(["%s"] * len(data_petugas))
                cursor.execute(
                    f"INSERT INTO petugas_loket ({kolom_str}) VALUES ({placeholder_str})",
                    tuple(data_petugas.values())
                )

                # Tautkan ID_PETUGAS kembali ke tabel pengguna_sistem
                cursor.execute("""
                    UPDATE pengguna_sistem SET ID_PETUGAS = %s WHERE ID_USER = %s
                """, (id_petugas, id_pengguna_baru))

        conn.commit()
        flash(f"Akun '{username}' ({role.upper()}) berhasil ditambahkan dan disinkronkan ke database.", 'success')
    except Exception as e:
        conn.rollback()
        flash(f"Gagal menambahkan akun: {str(e)}", 'error')
    finally:
        conn.close()

    return redirect(url_for('portal_admin'))


@app.route('/admin/petugas/<int:id_user>/ubah', methods=['POST'])
@role_required(['admin'])
def admin_ubah_petugas(id_user):
    grup = request.form.get('GRUP', '').strip().lower()

    def redirect_petugas(grup_target, target_id=None):
        if grup_target == 'admin' and target_id:
            return redirect(url_for('portal_admin', petugas_admin_id=target_id) + '#manajemen-petugas-admin')
        if grup_target == 'loket' and target_id:
            return redirect(url_for('portal_admin', petugas_loket_id=target_id) + '#manajemen-petugas-loket')
        return redirect_petugas(grup, id_user)

    role_baru = request.form.get('ROLE', '').strip().lower()
    no_loket = request.form.get('NO_LOKET', '').strip()
    shift = request.form.get('SHIFT', '').strip()

    if role_baru not in ('loket', 'admin'):
        flash("Role tidak valid. Pilih Petugas Loket atau Administrator.", "error")
        return redirect_petugas(grup, id_user)
    if shift and shift not in ('Pagi', 'Siang'):
        flash("Jadwal shift tidak valid. Pilih Pagi atau Siang.", "error")
        return redirect_petugas(grup, id_user)
    if len(no_loket) > 20:
        flash("Nomor loket terlalu panjang (maksimal 20 karakter).", "error")
        return redirect_petugas(grup, id_user)

    conn = get_db_connection()
    try:
        with conn.cursor() as cursor:
            pastikan_kolom_petugas_loket(cursor)

            cursor.execute("""
                SELECT ID_USER, USERNAME, NAMA_LENGKAP, ROLE, ID_PETUGAS
                FROM pengguna_sistem WHERE ID_USER = %s
            """, (id_user,))
            petugas = cursor.fetchone()
            if not petugas:
                flash("Akun petugas tidak ditemukan.", "error")
                return redirect_petugas(grup, id_user)

            if id_user == session.get('user_id') and role_baru != 'admin':
                flash("Anda tidak dapat mengubah role akun Anda sendiri dari Administrator.", "error")
                return redirect_petugas(grup, id_user)

            if petugas['ROLE'] == 'admin' and role_baru != 'admin':
                cursor.execute("SELECT COUNT(*) AS total FROM pengguna_sistem WHERE ROLE = 'admin'")
                if int(cursor.fetchone()['total'] or 0) <= 1:
                    flash("Tidak dapat mengubah role: harus ada minimal satu Administrator aktif.", "error")
                    return redirect_petugas(grup, id_user)

            # Ubah role akun pada tabel pengguna_sistem
            cursor.execute("""
                UPDATE pengguna_sistem SET ROLE = %s WHERE ID_USER = %s
            """, (role_baru, id_user))

            # Nomor loket & shift hanya berlaku untuk profil petugas loket
            if role_baru == 'loket':
                if petugas['ID_PETUGAS']:
                    cursor.execute("""
                        UPDATE petugas_loket
                        SET NO_LOKET = %s, SHIFT = %s
                        WHERE ID_PETUGAS = %s
                    """, (no_loket or None, shift or None, petugas['ID_PETUGAS']))
                else:
                    # Belum punya profil petugas: buat dan tautkan seperti pada tambah akun
                    cursor.execute("SELECT COALESCE(MAX(ID_PETUGAS), 0) + 1 AS next_id FROM petugas_loket")
                    id_petugas_baru = int(cursor.fetchone()['next_id'])

                    cursor.execute("SHOW COLUMNS FROM petugas_loket")
                    kolom_db = [row['Field'] for row in cursor.fetchall()]

                    data_petugas = {}
                    if 'ID_PETUGAS' in kolom_db:
                        data_petugas['ID_PETUGAS'] = id_petugas_baru
                    if 'ID_PENGGUNA' in kolom_db:
                        data_petugas['ID_PENGGUNA'] = id_user
                    if 'USERNAME' in kolom_db:
                        data_petugas['USERNAME'] = petugas['USERNAME']
                    if 'NAMA_PETUGAS' in kolom_db:
                        data_petugas['NAMA_PETUGAS'] = petugas['NAMA_LENGKAP']
                    if 'NAMA_LENGKAP' in kolom_db:
                        data_petugas['NAMA_LENGKAP'] = petugas['NAMA_LENGKAP']
                    if 'NO_LOKET' in kolom_db:
                        data_petugas['NO_LOKET'] = no_loket or None
                    if 'SHIFT' in kolom_db:
                        data_petugas['SHIFT'] = shift or None

                    kolom_str = ", ".join(data_petugas.keys())
                    placeholder_str = ", ".join(["%s"] * len(data_petugas))
                    cursor.execute(
                        f"INSERT INTO petugas_loket ({kolom_str}) VALUES ({placeholder_str})",
                        tuple(data_petugas.values())
                    )
                    cursor.execute("""
                        UPDATE pengguna_sistem SET ID_PETUGAS = %s WHERE ID_USER = %s
                    """, (id_petugas_baru, id_user))

        conn.commit()
        flash(
            f"Akun '{petugas['USERNAME']}' berhasil diperbarui: role {role_baru.upper()}"
            + (f", nomor loket {no_loket or '-'}, shift {shift or '-'}" if role_baru == 'loket' else "")
            + ".",
            'success'
        )
    except Exception as e:
        conn.rollback()
        flash(f"Gagal memperbarui petugas: {str(e)}", 'error')
    finally:
        conn.close()

    return redirect_petugas(role_baru, id_user)


@app.route('/admin/petugas/<int:id_user>/hapus', methods=['POST'])
@role_required(['admin'])
def admin_hapus_petugas(id_user):
    grup = request.form.get('GRUP', '').strip().lower()

    def redirect_grup():
        if grup == 'admin':
            return redirect(url_for('portal_admin') + '#manajemen-petugas-admin')
        if grup == 'loket':
            return redirect(url_for('portal_admin') + '#manajemen-petugas-loket')
        return redirect(url_for('portal_admin') + '#manajemen-petugas')

    if id_user == session.get('user_id'):
        flash("Anda tidak dapat menghapus akun Anda sendiri.", "error")
        return redirect_grup()

    conn = get_db_connection()
    try:
        with conn.cursor() as cursor:
            cursor.execute("""
                SELECT ID_USER, USERNAME, ROLE FROM pengguna_sistem WHERE ID_USER = %s
            """, (id_user,))
            petugas = cursor.fetchone()
            if not petugas:
                flash("Akun petugas tidak ditemukan.", "error")
                return redirect_grup()

            if petugas['ROLE'] == 'admin':
                cursor.execute("SELECT COUNT(*) AS total FROM pengguna_sistem WHERE ROLE = 'admin'")
                if int(cursor.fetchone()['total'] or 0) <= 1:
                    flash("Tidak dapat menghapus: harus ada minimal satu Administrator aktif.", "error")
                    return redirect_grup()

            # Hanya akun login yang dihapus; profil petugas_loket dipertahankan
            # agar riwayat transaksi petugas tersebut tetap utuh.
            cursor.execute("DELETE FROM pengguna_sistem WHERE ID_USER = %s", (id_user,))

        conn.commit()
        flash(f"Akun '{petugas['USERNAME']}' ({petugas['ROLE'].upper()}) berhasil dihapus.", 'success')
    except Exception as e:
        conn.rollback()
        flash(f"Gagal menghapus petugas: {str(e)}", 'error')
    finally:
        conn.close()

    return redirect_grup()


if __name__ == '__main__':
    app.run(debug=True)