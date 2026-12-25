from flask import Flask, render_template, request, redirect, flash, send_file, jsonify
from models.database import get_db_connection
from io import BytesIO
from models.laporan_pdf import buat_pdf_laporan_penjualan
from produk_excel import produk_excel_bp
from barang_masuk_excel import barang_masuk_excel_bp
from barcode_label import barcode_label_bp
from stok_excel import stok_excel_bp
from api_public import public_api_bp
import os
import re
import uuid
from datetime import datetime
from werkzeug.utils import secure_filename

app = Flask(__name__)

# Fitur Import / Export Excel produk
app.register_blueprint(produk_excel_bp)
app.register_blueprint(barang_masuk_excel_bp)
app.register_blueprint(barcode_label_bp)
app.register_blueprint(stok_excel_bp)
app.register_blueprint(public_api_bp)


# =========================================================
# HOME
# =========================================================

@app.route("/")
def home():
    return "Backend YN Hijab berhasil dijalankan!"


# =========================================================
# TEST DATABASE
# =========================================================

@app.route("/test-db")
def test_db():
    try:
        conn = get_db_connection()
        conn.close()
        return "Koneksi database berhasil!"
    except Exception as e:
        return f"Koneksi database gagal: {e}"


# =========================================================
# DASHBOARD
# =========================================================

@app.route("/dashboard")
def dashboard():
    conn = get_db_connection()
    cursor = conn.cursor(dictionary=True)

    try:
        # Total produk aktif
        cursor.execute("""
            SELECT COUNT(*) AS total_produk
            FROM produk
            WHERE status = 'Aktif'
        """)
        total_produk = cursor.fetchone()["total_produk"]

        # Total stok
        cursor.execute("""
            SELECT COALESCE(SUM(stok), 0) AS total_stok
            FROM stok_barang
        """)
        total_stok = cursor.fetchone()["total_stok"]

        # Pesanan hari ini
        cursor.execute("""
            SELECT COUNT(*) AS pesanan_hari_ini
            FROM pesanan
            WHERE DATE(tanggal) = CURDATE()
              AND STATUS != 'dibatalkan'
        """)
        pesanan_hari_ini = cursor.fetchone()["pesanan_hari_ini"]

        # Stok menipis
        cursor.execute("""
            SELECT COUNT(*) AS stok_menipis
            FROM stok_barang
            WHERE stok <= stok_minimum
        """)
        stok_menipis = cursor.fetchone()["stok_menipis"]

        # Penjualan 7 hari
        cursor.execute("""
            SELECT DATE_FORMAT(tanggal, '%Y-%m-%d') AS tanggal,
                   CAST(COALESCE(SUM(total_harga), 0) AS DOUBLE) AS penjualan
            FROM pesanan
            WHERE STATUS != 'dibatalkan'
              AND tanggal >= CURDATE() - INTERVAL 6 DAY
              AND tanggal < CURDATE() + INTERVAL 1 DAY
            GROUP BY DATE(tanggal)
            ORDER BY tanggal ASC
        """)
        data_7_hari = cursor.fetchall()

        # Penjualan 30 hari
        cursor.execute("""
            SELECT DATE_FORMAT(tanggal, '%Y-%m-%d') AS tanggal,
                   CAST(COALESCE(SUM(total_harga), 0) AS DOUBLE) AS penjualan
            FROM pesanan
            WHERE STATUS != 'dibatalkan'
              AND tanggal >= CURDATE() - INTERVAL 29 DAY
              AND tanggal < CURDATE() + INTERVAL 1 DAY
            GROUP BY DATE(tanggal)
            ORDER BY tanggal ASC
        """)
        data_30_hari = cursor.fetchall()

        # Penjualan 3 bulan
        cursor.execute("""
            SELECT DATE_FORMAT(tanggal, '%Y-%m') AS bulan,
                   CAST(COALESCE(SUM(total_harga), 0) AS DOUBLE) AS penjualan
            FROM pesanan
            WHERE STATUS != 'dibatalkan'
              AND tanggal >= DATE_FORMAT(
                    CURDATE() - INTERVAL 2 MONTH,
                    '%Y-%m-01'
                  )
              AND tanggal < DATE_FORMAT(
                    CURDATE() + INTERVAL 1 MONTH,
                    '%Y-%m-01'
                  )
            GROUP BY DATE_FORMAT(tanggal, '%Y-%m')
            ORDER BY bulan ASC
        """)
        data_3_bulan = cursor.fetchall()

        # Penjualan 1 tahun
        cursor.execute("""
            SELECT DATE_FORMAT(tanggal, '%Y-%m') AS bulan,
                   CAST(COALESCE(SUM(total_harga), 0) AS DOUBLE) AS penjualan
            FROM pesanan
            WHERE STATUS != 'dibatalkan'
              AND tanggal >= DATE_FORMAT(
                    CURDATE() - INTERVAL 11 MONTH,
                    '%Y-%m-01'
                  )
              AND tanggal < DATE_FORMAT(
                    CURDATE() + INTERVAL 1 MONTH,
                    '%Y-%m-01'
                  )
            GROUP BY DATE_FORMAT(tanggal, '%Y-%m')
            ORDER BY bulan ASC
        """)
        data_1_tahun = cursor.fetchall()

        # Stok menipis
        cursor.execute("""
            SELECT p.nama_produk,
                   w.nama_warna,
                   sb.stok,
                   sb.stok_minimum
            FROM stok_barang sb
            JOIN varian_produk vp
                ON sb.id_varian = vp.id_varian
            JOIN produk p
                ON vp.id_produk = p.id_produk
            JOIN warna w
                ON vp.id_warna = w.id_warna
            WHERE p.status = 'Aktif'
              AND sb.stok <= sb.stok_minimum
            ORDER BY sb.stok ASC
            LIMIT 5
        """)
        data_stok_menipis = cursor.fetchall()

        # Pesanan terbaru
        cursor.execute("""
            SELECT id_pesanan,
                   no_pesanan,
                   DATE_FORMAT(tanggal, '%Y-%m-%d %H:%i') AS tanggal,
                   nama_customor,
                   CAST(
                       COALESCE(total_harga, 0)
                       AS DOUBLE
                   ) AS total_harga,
                   STATUS
            FROM pesanan
            WHERE STATUS != 'dibatalkan'
            ORDER BY tanggal DESC
            LIMIT 3
        """)
        pesanan_terbaru = cursor.fetchall()

        return render_template(
            "dashboard.html",
            total_produk=total_produk,
            total_stok=total_stok,
            pesanan_hari_ini=pesanan_hari_ini,
            stok_menipis=stok_menipis,
            data_7_hari=data_7_hari,
            data_30_hari=data_30_hari,
            data_3_bulan=data_3_bulan,
            data_1_tahun=data_1_tahun,
            data_stok_menipis=data_stok_menipis,
            pesanan_terbaru=pesanan_terbaru
        )

    finally:
        cursor.close()
        conn.close()


# =========================================================
# PRODUK
# =========================================================

# =========================================================
# PRODUK
# Ganti SELURUH fungsi produk() yang lama di app.py dengan blok ini.
# (dua fungsi kecil _status_varian dan _status_produk ikut ditempel
#  tepat di atas @app.route("/produk"))
# =========================================================

# Tambahan import di bagian paling atas app.py:
#   from flask import jsonify
#   import re
# (os, uuid, secure_filename sudah ada)

# Dipakai kalau kolom stok_minimum kosong
STOK_MINIMUM_DEFAULT = 5


def _status_varian(stok, stok_minimum):
    """Status satu warna: habis / menipis / aman."""
    if stok <= 0:
        return "habis"
    if stok <= stok_minimum:
        return "menipis"
    return "aman"


def _status_produk(daftar_varian):
    """Status satu produk dari semua warnanya."""
    if not daftar_varian:
        return "kosong"                      # belum punya varian warna

    status = [v["status"] for v in daftar_varian]

    if all(s == "habis" for s in status):
        return "habis"                       # semua warna habis
    if any(s in ("habis", "menipis") for s in status):
        return "menipis"                     # minimal satu warna perlu restok
    return "aman"


@app.route("/produk")
def produk():
    conn = get_db_connection()
    cursor = conn.cursor(dictionary=True)

    try:
        # ---------------- Kartu ringkasan ----------------
        cursor.execute("""
            SELECT COUNT(*) AS total_produk
            FROM produk
            WHERE status = 'Aktif'
        """)
        total_produk = cursor.fetchone()["total_produk"]

        cursor.execute("""
            SELECT COALESCE(SUM(stok), 0) AS total_stok
            FROM stok_barang
        """)
        total_stok = cursor.fetchone()["total_stok"]

        cursor.execute("""
            SELECT COUNT(*) AS stok_menipis
            FROM stok_barang
            WHERE stok <= stok_minimum
        """)
        stok_menipis = cursor.fetchone()["stok_menipis"]

        cursor.execute("""
            SELECT COUNT(*) AS pesanan_hari_ini
            FROM pesanan
            WHERE DATE(tanggal) = CURDATE()
              AND STATUS != 'dibatalkan'
        """)
        pesanan_hari_ini = cursor.fetchone()["pesanan_hari_ini"]

        # ---------------- Produk + varian (satu baris per varian) ----------------
        cursor.execute("""
            SELECT p.id_produk,
                   p.kode_produk,
                   p.nama_produk,
                   p.harga_jual,
                   p.status,
                   p.gambar,
                   p.id_kategori,
                   k.nama_kategori,
                   vp.id_varian,
                   vp.id_warna,
                   sb.id_rak,
                   w.nama_warna,
                   COALESCE(sb.stok, 0) AS stok,
                   COALESCE(sb.stok_minimum, 5) AS stok_minimum,
                   r.kode_rak AS rak
            FROM produk p
            LEFT JOIN kategori k
                ON p.id_kategori = k.id_kategori
            LEFT JOIN varian_produk vp
                ON p.id_produk = vp.id_produk
            LEFT JOIN warna w
                ON vp.id_warna = w.id_warna
            LEFT JOIN stok_barang sb
                ON vp.id_varian = sb.id_varian
            LEFT JOIN rak r
                ON sb.id_rak = r.id_rak
            WHERE p.status = 'Aktif'
            ORDER BY p.id_produk DESC, w.nama_warna ASC
        """)
        baris_produk = cursor.fetchall()

        # ---------------- Kelompokkan per produk ----------------
        # dict menjaga urutan masuk, jadi produk terbaru tetap di atas
        kelompok = {}

        for b in baris_produk:
            id_produk = b["id_produk"]

            if id_produk not in kelompok:
                kelompok[id_produk] = {
                    "id_produk": id_produk,
                    "kode_produk": b["kode_produk"],
                    "nama_produk": b["nama_produk"],
                    "harga_jual": float(b["harga_jual"] or 0),
                    "gambar": b["gambar"],
                    "id_kategori": b["id_kategori"],
                    "nama_kategori": b["nama_kategori"] or "Tanpa kategori",
                    "varian": []
                }

            # produk tanpa warna: baris ini hanya membawa data produk
            if b["nama_warna"]:
                stok = int(b["stok"] or 0)
                minimum = int(b["stok_minimum"] or STOK_MINIMUM_DEFAULT)

                kelompok[id_produk]["varian"].append({
                    "id_varian": b["id_varian"],
                    "id_warna": b["id_warna"],
                    "id_rak": b["id_rak"],
                    "stok_minimum": minimum,
                    "warna": b["nama_warna"],
                    "stok": stok,
                    "rak": b["rak"] or "-",
                    "status": _status_varian(stok, minimum)
                })

        data_produk = []

        for item in kelompok.values():
            varian = item["varian"]

            item["jumlah_varian"] = len(varian)
            item["total_stok"] = sum(v["stok"] for v in varian)
            item["status"] = _status_produk(varian)

            # teks untuk kolom pencarian (nama, kode, kategori, nama warna)
            item["cari"] = " ".join(
                [item["nama_produk"], item["kode_produk"], item["nama_kategori"]]
                + [v["warna"] for v in varian]
            ).lower()

            data_produk.append(item)

        # ---------------- Dropdown form ----------------
        cursor.execute("""
            SELECT id_kategori,
                   nama_kategori
            FROM kategori
            ORDER BY nama_kategori
        """)
        data_kategori = cursor.fetchall()

        cursor.execute("""
            SELECT id_warna,
                   nama_warna
            FROM warna
            ORDER BY nama_warna
        """)
        data_warna = cursor.fetchall()

        cursor.execute("""
            SELECT id_rak, kode_rak, nama_rak
            FROM rak
            ORDER BY kode_rak
        """)
        data_rak = cursor.fetchall()

        return render_template(
            "produk.html",
            produk=data_produk,
            rak=data_rak,
            kategori=data_kategori,
            warna=data_warna,
            total_produk=total_produk,
            total_stok=total_stok,
            pesanan_hari_ini=pesanan_hari_ini,
            stok_menipis=stok_menipis
        )

    finally:
        cursor.close()
        conn.close()


# =========================================================
# EDIT PRODUK  (dipanggil lewat fetch dari panel Edit)
# Kode produk tidak bisa diubah (barcode memakai kode ini).
# Stok tidak diubah di sini, lewat Barang Masuk / Keluar.
# =========================================================

EKSTENSI_GAMBAR_EDIT = {"jpg", "jpeg", "png", "webp"}


class _EditError(Exception):
    pass


@app.route("/produk/edit/<int:id_produk>", methods=["POST"])
def edit_produk(id_produk):
    f = request.form

    nama = (f.get("nama_produk") or "").strip()
    harga_txt = re.sub(r"[.,\s]", "", f.get("harga_jual") or "")

    conn = get_db_connection()
    cursor = conn.cursor(dictionary=True)
    file_baru = None

    try:
        if not nama or len(nama) > 100:
            raise _EditError("Nama produk wajib diisi (maksimal 100 karakter).")
        if not harga_txt.isdigit():
            raise _EditError("Harga jual harus berupa angka.")
        harga = int(harga_txt)

        cursor.execute(
            "SELECT id_produk, gambar FROM produk WHERE id_produk = %s AND status = 'Aktif'",
            (id_produk,))
        produk_lama = cursor.fetchone()
        if not produk_lama:
            raise _EditError("Produk tidak ditemukan.")

        try:
            id_kategori = int(f.get("id_kategori") or 0)
        except ValueError:
            id_kategori = 0
        cursor.execute("SELECT 1 AS ada FROM kategori WHERE id_kategori = %s", (id_kategori,))
        if not cursor.fetchone():
            raise _EditError("Kategori tidak valid.")

        # ---- foto baru (opsional) ----
        foto = request.files.get("gambar")
        if foto and foto.filename:
            ext = foto.filename.rsplit(".", 1)[-1].lower() if "." in foto.filename else ""
            if ext not in EKSTENSI_GAMBAR_EDIT:
                raise _EditError("Foto harus berformat JPG, PNG, atau WEBP.")
            file_baru = uuid.uuid4().hex + "." + ext

        # ---- varian lama ----
        cursor.execute(
            "SELECT id_varian, id_warna FROM varian_produk WHERE id_produk = %s",
            (id_produk,))
        varian_db = {r["id_varian"]: r["id_warna"] for r in cursor.fetchall()}

        v_id = f.getlist("v_id[]")
        v_rak = f.getlist("v_rak[]")
        v_min = f.getlist("v_min[]")
        v_hapus = set(f.getlist("v_hapus[]"))

        def angka(teks, nama_field, minimal=0):
            try:
                n = int(str(teks).strip() or 0)
            except ValueError:
                raise _EditError(nama_field + " harus berupa angka.")
            if n < minimal:
                raise _EditError(nama_field + " tidak boleh kurang dari " + str(minimal) + ".")
            return n

        def id_rak_valid(teks):
            try:
                id_rak = int(teks)
            except (TypeError, ValueError):
                raise _EditError("Rak belum dipilih.")
            cursor.execute("SELECT 1 AS ada FROM rak WHERE id_rak = %s", (id_rak,))
            if not cursor.fetchone():
                raise _EditError("Rak tidak valid.")
            return id_rak

        warna_akhir = set()
        update_varian = []
        hapus_varian = []

        for i, vid_txt in enumerate(v_id):
            try:
                vid = int(vid_txt)
            except ValueError:
                raise _EditError("Data varian tidak valid.")
            if vid not in varian_db:
                raise _EditError("Data varian tidak valid.")

            if vid_txt in v_hapus:
                hapus_varian.append(vid)
                continue

            warna_akhir.add(varian_db[vid])
            update_varian.append((
                vid,
                id_rak_valid(v_rak[i] if i < len(v_rak) else None),
                angka(v_min[i] if i < len(v_min) else 0, "Stok minimum"),
            ))

        # ---- varian baru ----
        n_warna = f.getlist("n_warna[]")
        n_baru = f.getlist("n_warna_baru[]")
        n_rak = f.getlist("n_rak[]")
        n_stok = f.getlist("n_stok[]")
        n_min = f.getlist("n_min[]")
        tambah_varian = []

        for i in range(len(n_warna)):
            pilih = (n_warna[i] or "").strip()
            baru = (n_baru[i] if i < len(n_baru) else "").strip()

            if not pilih and not baru:
                continue                      # baris kosong dilewati

            if baru:
                if len(baru) > 70:
                    raise _EditError("Nama warna maksimal 70 karakter.")
                cursor.execute(
                    "SELECT id_warna FROM warna WHERE LOWER(nama_warna) = LOWER(%s)",
                    (baru,))
                r = cursor.fetchone()
                if r:
                    id_warna = r["id_warna"]
                else:
                    cursor.execute("INSERT INTO warna (nama_warna) VALUES (%s)", (baru,))
                    id_warna = cursor.lastrowid
            else:
                try:
                    id_warna = int(pilih)
                except ValueError:
                    raise _EditError("Warna tidak valid.")
                cursor.execute("SELECT 1 AS ada FROM warna WHERE id_warna = %s", (id_warna,))
                if not cursor.fetchone():
                    raise _EditError("Warna tidak valid.")

            if id_warna in warna_akhir:
                raise _EditError("Warna yang sama tidak boleh dipakai dua kali di satu produk.")
            warna_akhir.add(id_warna)

            tambah_varian.append((
                id_warna,
                id_rak_valid(n_rak[i] if i < len(n_rak) else None),
                angka(n_stok[i] if i < len(n_stok) else 0, "Stok awal"),
                angka(n_min[i] if i < len(n_min) else 5, "Stok minimum"),
            ))

        # ---- hapus varian: hanya kalau stok 0 dan belum pernah dipakai transaksi ----
        for vid in hapus_varian:
            cursor.execute(
                "SELECT COALESCE(SUM(stok), 0) AS s FROM stok_barang WHERE id_varian = %s",
                (vid,))
            if int(cursor.fetchone()["s"]) > 0:
                raise _EditError("Warna yang masih punya stok tidak bisa dihapus. Kosongkan stoknya dulu lewat Barang Keluar.")

            for tabel in ("detail_pesanan", "barang_keluar", "detail_barang_masuk"):
                cursor.execute("SELECT 1 AS ada FROM " + tabel + " WHERE id_varian = %s LIMIT 1", (vid,))
                if cursor.fetchone():
                    raise _EditError("Warna ini sudah pernah dipakai di transaksi, jadi tidak bisa dihapus.")

            cursor.execute("DELETE FROM stok_barang WHERE id_varian = %s", (vid,))
            cursor.execute("DELETE FROM varian_produk WHERE id_varian = %s", (vid,))

        # ---- simpan ----
        cursor.execute("""
            UPDATE produk
            SET nama_produk = %s, id_kategori = %s, harga_jual = %s
            WHERE id_produk = %s
        """, (nama, id_kategori, harga, id_produk))

        if file_baru:
            folder = os.path.join(app.root_path, "static", "img", "produk")
            os.makedirs(folder, exist_ok=True)
            foto.save(os.path.join(folder, file_baru))
            cursor.execute("UPDATE produk SET gambar = %s WHERE id_produk = %s",
                           (file_baru, id_produk))

        for vid, id_rak, minimum in update_varian:
            cursor.execute("SELECT id_stok FROM stok_barang WHERE id_varian = %s LIMIT 1", (vid,))
            if cursor.fetchone():
                cursor.execute(
                    "UPDATE stok_barang SET id_rak = %s, stok_minimum = %s WHERE id_varian = %s",
                    (id_rak, minimum, vid))
            else:
                cursor.execute(
                    "INSERT INTO stok_barang (id_varian, id_rak, stok, stok_minimum) VALUES (%s, %s, 0, %s)",
                    (vid, id_rak, minimum))

        for id_warna, id_rak, stok, minimum in tambah_varian:
            cursor.execute(
                "INSERT INTO varian_produk (id_produk, id_warna) VALUES (%s, %s)",
                (id_produk, id_warna))
            vid = cursor.lastrowid
            cursor.execute(
                "INSERT INTO stok_barang (id_varian, id_rak, stok, stok_minimum) VALUES (%s, %s, %s, %s)",
                (vid, id_rak, stok, minimum))

        conn.commit()
        return jsonify(ok=True, pesan="Produk berhasil disimpan.")

    except _EditError as e:
        conn.rollback()
        return jsonify(ok=False, pesan=str(e)), 400

    except Exception as e:
        conn.rollback()
        print("ERROR EDIT PRODUK:", e)
        return jsonify(ok=False, pesan="Gagal menyimpan, coba lagi. Detail ada di terminal."), 500

    finally:
        cursor.close()
        conn.close()


# Tambah warna baru dari form Tambah Produk
@app.route("/produk/warna/tambah", methods=["POST"])
def tambah_warna_json():
    nama = (request.form.get("nama") or "").strip()

    if not nama or len(nama) > 70:
        return jsonify(ok=False, pesan="Nama warna wajib diisi (maksimal 70 karakter)."), 400

    conn = get_db_connection()
    cursor = conn.cursor(dictionary=True)

    try:
        cursor.execute(
            "SELECT id_warna, nama_warna FROM warna WHERE LOWER(nama_warna) = LOWER(%s)",
            (nama,))
        r = cursor.fetchone()

        if not r:
            cursor.execute("INSERT INTO warna (nama_warna) VALUES (%s)", (nama,))
            conn.commit()
            r = {"id_warna": cursor.lastrowid, "nama_warna": nama}

        return jsonify(ok=True, id_warna=r["id_warna"], nama_warna=r["nama_warna"])

    except Exception as e:
        conn.rollback()
        print("ERROR TAMBAH WARNA:", e)
        return jsonify(ok=False, pesan="Gagal menyimpan warna."), 500

    finally:
        cursor.close()
        conn.close()


@app.route("/produk/tambah", methods=["POST"])
def tambah_produk():
    nama_produk = request.form["nama_produk"]
    id_kategori = request.form["id_kategori"]
    harga_jual = request.form["harga_jual"].replace(".", "")
    id_rak = request.form["id_rak"]
    stok_awal = request.form.get("stok_awal", 0)
    warna_dipilih = request.form.getlist("warna[]")

    gambar = request.files.get("gambar")
    nama_file_gambar = None

    if gambar and gambar.filename:
        nama_file_gambar = secure_filename(gambar.filename)

        folder_gambar = os.path.join(
            app.root_path,
            "static",
            "img",
            "produk"
        )

        os.makedirs(folder_gambar, exist_ok=True)

        gambar.save(
            os.path.join(
                folder_gambar,
                nama_file_gambar
            )
        )

    conn = get_db_connection()
    cursor = conn.cursor()

    try:
        cursor.execute("""
            SELECT kode_produk
            FROM produk
            WHERE kode_produk LIKE 'PR%'
            ORDER BY id_produk DESC
            LIMIT 1
        """)

        data_terakhir = cursor.fetchone()

        if data_terakhir:
            nomor_lama = int(
                data_terakhir[0].replace("PR", "")
            )
            nomor_baru = nomor_lama + 1
        else:
            nomor_baru = 1

        kode_produk = f"PR{nomor_baru:03d}"

        cursor.execute("""
            INSERT INTO produk
            (
                id_kategori,
                kode_produk,
                nama_produk,
                harga_jual,
                gambar,
                status
            )
            VALUES (%s, %s, %s, %s, %s, %s)
        """, (
            id_kategori,
            kode_produk,
            nama_produk,
            harga_jual,
            nama_file_gambar,
            "Aktif"
        ))

        id_produk = cursor.lastrowid

        for id_warna in warna_dipilih:

            cursor.execute("""
                INSERT INTO varian_produk
                (id_produk, id_warna)
                VALUES (%s, %s)
            """, (
                id_produk,
                id_warna
            ))

            id_varian = cursor.lastrowid

            cursor.execute("""
                INSERT INTO stok_barang
                (
                    id_varian,
                    id_rak,
                    stok,
                    stok_minimum
                )
                VALUES (%s, %s, %s, %s)
            """, (
                id_varian,
                id_rak,
                stok_awal,
                5
            ))

        conn.commit()

    except Exception as e:
        conn.rollback()
        print("ERROR TAMBAH PRODUK:", e)
        raise

    finally:
        cursor.close()
        conn.close()

    return redirect("/produk")


@app.route("/produk/hapus/<int:id_produk>", methods=["POST"])
def hapus_produk(id_produk):
    conn = get_db_connection()
    cursor = conn.cursor()

    try:
        cursor.execute("""
            UPDATE produk
            SET status = 'Non Aktif'
            WHERE id_produk = %s
        """, (id_produk,))

        conn.commit()

    except Exception:
        conn.rollback()
        raise

    finally:
        cursor.close()
        conn.close()

    return redirect("/produk")


# =========================================================
# NOMOR PESANAN
# =========================================================

def generate_no_pesanan(cursor, tanggal):
    # Format:
    # #0001-DDMMYY
    #
    # Nomor urut reset setiap 6 bulan:
    # Januari - Juni
    # Juli - Desember

    dt = datetime.fromisoformat(tanggal)

    if dt.month <= 6:

        mulai = dt.replace(
            month=1,
            day=1,
            hour=0,
            minute=0,
            second=0,
            microsecond=0
        )

        selesai = dt.replace(
            month=7,
            day=1,
            hour=0,
            minute=0,
            second=0,
            microsecond=0
        )

    else:

        mulai = dt.replace(
            month=7,
            day=1,
            hour=0,
            minute=0,
            second=0,
            microsecond=0
        )

        selesai = datetime(
            dt.year + 1,
            1,
            1
        )

    cursor.execute("""
        SELECT COALESCE(
            MAX(
                CAST(
                    SUBSTRING(no_pesanan, 2, 4)
                    AS UNSIGNED
                )
            ),
            0
        ) AS nomor_terakhir
        FROM pesanan
        WHERE no_pesanan IS NOT NULL
          AND tanggal >= %s
          AND tanggal < %s
    """, (
        mulai,
        selesai
    ))

    data_nomor = cursor.fetchone()

    nomor_baru = int(
        data_nomor["nomor_terakhir"] or 0
    ) + 1

    if nomor_baru > 9999:
        raise Exception(
            "Nomor pesanan periode ini sudah mencapai 9999."
        )

    return (
        f"#{nomor_baru:04d}-"
        f"{dt.strftime('%d%m%y')}"
    )


# =========================================================
# STOK PESANAN
# Stok sebuah pesanan dianggap "sedang dipotong" selama ada baris
# barang_keluar miliknya. Karena pengembalian selalu mengikuti baris
# itu lalu menghapusnya, stok tidak bisa kembali dua kali.
# =========================================================

def _batal(status):
    return (status or "").strip().lower() == "dibatalkan"


def _milik_pesanan(cursor, keterangan):
    """True kalau keterangan barang keluar menunjuk ke pesanan yang ada."""
    keterangan = (keterangan or "").strip()
    if not keterangan.lower().startswith("pesanan #"):
        return False
    cursor.execute(
        "SELECT id_pesanan FROM pesanan WHERE no_pesanan = %s",
        (keterangan[len("Pesanan "):],))
    return len(cursor.fetchall()) > 0


PESAN_TERKUNCI = (
    "Catatan ini dibuat otomatis oleh pesanan. "
    "Ubah atau batalkan lewat halaman Pesanan."
)


# =========================================================
# PESANAN
# =========================================================

@app.route("/pesanan")
def pesanan():
    conn = get_db_connection()
    cursor = conn.cursor(dictionary=True)

    try:
        cursor.execute("""
            SELECT *
            FROM pesanan
            ORDER BY id_pesanan DESC
        """)

        pesanan_data = cursor.fetchall()

        cursor.execute("""
            SELECT COUNT(*) AS total_pesanan,

                   SUM(
                       CASE
                           WHEN STATUS = 'Menunggu'
                           THEN 1
                           ELSE 0
                       END
                   ) AS menunggu,

                   COUNT(
                       CASE
                           WHEN STATUS = 'Selesai'
                           THEN 1
                       END
                   ) AS selesai,

                   COALESCE(
                       SUM(total_harga),
                       0
                   ) AS total_penjualan

            FROM pesanan
        """)

        ringkasan = cursor.fetchone()

        cursor.execute("""
            SELECT vp.id_varian,
                   p.nama_produk,
                   w.nama_warna,
                   p.harga_jual,
                   COALESCE(sb.stok, 0) AS stok

            FROM varian_produk vp

            JOIN produk p
                ON vp.id_produk = p.id_produk

            JOIN warna w
                ON vp.id_warna = w.id_warna

            LEFT JOIN stok_barang sb
                ON vp.id_varian = sb.id_varian

            WHERE p.status = 'Aktif'

            ORDER BY p.nama_produk,
                     w.nama_warna
        """)

        varian = cursor.fetchall()

        return render_template(
            "pesanan.html",
            pesanan=pesanan_data,
            varian=varian,
            ringkasan=ringkasan
        )

    finally:
        cursor.close()
        conn.close()


@app.route("/pesanan/detail/<int:id_pesanan>")
def detail_pesanan(id_pesanan):
    conn = get_db_connection()
    cursor = conn.cursor(dictionary=True)

    try:
        cursor.execute("""
            SELECT id_pesanan,
                   no_pesanan,
                   no_hp,
                   nama_customor,
                   alamat,
                   tanggal,

                   DATE_FORMAT(
                       tanggal,
                       '%Y-%m-%dT%H:%i'
                   ) AS tanggal_edit,

                   STATUS,
                   total_harga,
                   keterangan,
                   metode_pengambilan

            FROM pesanan

            WHERE id_pesanan = %s
        """, (id_pesanan,))

        pesanan_data = cursor.fetchone()

        if not pesanan_data:
            return {
                "error": "Pesanan tidak ditemukan"
            }, 404

        cursor.execute("""
            SELECT dp.id_detail,
                   dp.id_varian,
                   p.nama_produk,
                   w.nama_warna,
                   dp.harga_jual,
                   dp.jumlah_pesanan,
                   dp.subtotal

            FROM detail_pesanan dp

            JOIN varian_produk vp
                ON dp.id_varian = vp.id_varian

            JOIN produk p
                ON vp.id_produk = p.id_produk

            JOIN warna w
                ON vp.id_warna = w.id_warna

            WHERE dp.id_pesanan = %s

            ORDER BY dp.id_detail ASC
        """, (id_pesanan,))

        detail = cursor.fetchall()

        return {
            "pesanan": pesanan_data,
            "detail": detail
        }

    except Exception as e:
        print("ERROR DETAIL PESANAN:", e)

        return {
            "error": str(e)
        }, 500

    finally:
        cursor.close()
        conn.close()


@app.route("/pesanan/varian-edit")
def varian_edit():

    conn = get_db_connection()
    cursor = conn.cursor(dictionary=True)

    try:

        cursor.execute("""
            SELECT
                vp.id_varian,
                p.nama_produk,
                w.nama_warna,
                p.harga_jual,
                COALESCE(sb.stok, 0) AS stok
            FROM varian_produk vp
            JOIN produk p
                ON vp.id_produk = p.id_produk
            JOIN warna w
                ON vp.id_warna = w.id_warna
            LEFT JOIN stok_barang sb
                ON vp.id_varian = sb.id_varian
            WHERE p.status = 'Aktif'
            ORDER BY p.nama_produk, w.nama_warna
        """)

        data = cursor.fetchall()

        return data

    finally:

        cursor.close()
        conn.close()

# =========================================================
# TAMBAH PESANAN
# =========================================================

@app.route("/pesanan/tambah", methods=["POST"])
def tambah_pesanan():

    no_hp = request.form["no_hp"]
    nama_customer = request.form["nama_customer"]
    alamat = request.form.get("alamat", "")
    tanggal = request.form["tanggal"]
    status = request.form["status"]
    keterangan = request.form.get("keterangan", "")
    metode_pengambilan = request.form["metode_pengambilan"]

    id_varian_list = request.form.getlist(
        "id_varian[]"
    )

    jumlah_list = request.form.getlist(
        "jumlah[]"
    )

    if not id_varian_list:
        return (
            "Minimal satu barang harus dipilih.",
            400
        )

    if len(id_varian_list) != len(jumlah_list):
        return (
            "Data barang pesanan tidak valid.",
            400
        )

    conn = get_db_connection()
    cursor = conn.cursor(dictionary=True)

    try:

        no_pesanan = generate_no_pesanan(
            cursor,
            tanggal
        )

        cursor.execute("""
            INSERT INTO pesanan
            (
                no_pesanan,
                no_hp,
                nama_customor,
                alamat,
                tanggal,
                status,
                total_harga,
                keterangan,
                metode_pengambilan
            )

            VALUES
            (
                %s,
                %s,
                %s,
                %s,
                %s,
                %s,
                %s,
                %s,
                %s
            )
        """, (
            no_pesanan,
            no_hp,
            nama_customer,
            alamat,
            tanggal,
            status,
            0,
            keterangan,
            metode_pengambilan
        ))

        id_pesanan = cursor.lastrowid
        total_harga = 0

        varian_dipakai = set()

        for id_varian_text, jumlah_text in zip(
            id_varian_list,
            jumlah_list
        ):

            id_varian = int(id_varian_text)
            jumlah = int(jumlah_text)

            if id_varian in varian_dipakai:
                raise Exception(
                    "Varian produk yang sama tidak boleh "
                    "dipilih dua kali."
                )

            varian_dipakai.add(id_varian)

            if jumlah <= 0:
                raise Exception(
                    "Jumlah pesanan harus lebih dari 0."
                )

            cursor.execute("""
                SELECT p.harga_jual,
                       sb.stok

                FROM varian_produk vp

                JOIN produk p
                    ON vp.id_produk = p.id_produk

                JOIN stok_barang sb
                    ON vp.id_varian = sb.id_varian

                WHERE vp.id_varian = %s

                FOR UPDATE
            """, (id_varian,))

            data = cursor.fetchone()

            if not data:
                raise Exception(
                    "Stok varian tidak ditemukan."
                )

            harga = float(
                data["harga_jual"] or 0
            )

            stok = int(
                data["stok"] or 0
            )

            if not _batal(status) and jumlah > stok:
                raise Exception(
                    f"Stok tidak cukup. "
                    f"Stok tersedia: {stok}, "
                    f"jumlah yang diminta: {jumlah}."
                )

            subtotal = harga * jumlah

            total_harga += subtotal

            cursor.execute("""
                INSERT INTO detail_pesanan
                (
                    id_pesanan,
                    id_varian,
                    jumlah_pesanan,
                    harga_jual,
                    subtotal
                )

                VALUES
                (
                    %s,
                    %s,
                    %s,
                    %s,
                    %s
                )
            """, (
                id_pesanan,
                id_varian,
                jumlah,
                harga,
                subtotal
            ))

            if _batal(status):
                continue  # pesanan batal tidak memotong stok

            cursor.execute("""
                INSERT INTO barang_keluar
                (
                    id_varian,
                    jumlah,
                    alasan,
                    tanggal,
                    keterangan
                )

                VALUES
                (
                    %s,
                    %s,
                    %s,
                    %s,
                    %s
                )
            """, (
                id_varian,
                jumlah,
                "Penjualan",
                tanggal.split("T")[0],
                f"Pesanan {no_pesanan}"
            ))

            cursor.execute("""
                UPDATE stok_barang
                SET stok = stok - %s

                WHERE id_varian = %s
                  AND stok >= %s
            """, (
                jumlah,
                id_varian,
                jumlah
            ))

            if cursor.rowcount != 1:
                raise Exception(
                    "Stok tidak mencukupi."
                )

        cursor.execute("""
            UPDATE pesanan
            SET total_harga = %s
            WHERE id_pesanan = %s
        """, (
            total_harga,
            id_pesanan
        ))

        conn.commit()

    except Exception as e:

        conn.rollback()

        print("ERROR PESANAN:", e)

        return (
            f"Pesanan gagal disimpan: {e}",
            400
        )

    finally:
        cursor.close()
        conn.close()

    return redirect("/pesanan")


# =========================================================
# EDIT PESANAN
# =========================================================

@app.route("/pesanan/edit/<int:id_pesanan>", methods=["POST"])
def update_pesanan(id_pesanan):

    no_hp = request.form["no_hp"]
    nama_customer = request.form["nama_customer"]
    alamat = request.form.get("alamat", "")
    tanggal = request.form["tanggal"]
    status = request.form["status"]
    metode_pengambilan = request.form["metode_pengambilan"]
    keterangan = request.form.get("keterangan", "")

    id_varian_list = request.form.getlist(
        "id_varian[]"
    )

    jumlah_list = request.form.getlist(
        "jumlah[]"
    )

    if not id_varian_list:
        return (
            "Minimal satu barang harus dipilih.",
            400
        )

    if len(id_varian_list) != len(jumlah_list):
        return (
            "Data barang pesanan tidak valid.",
            400
        )

    conn = get_db_connection()
    cursor = conn.cursor(dictionary=True)

    try:

        # -----------------------------------------------------
        # 1. KUNCI PESANAN
        # -----------------------------------------------------

        cursor.execute("""
            SELECT id_pesanan,
                   no_pesanan,
                   STATUS AS status_lama

            FROM pesanan

            WHERE id_pesanan = %s

            FOR UPDATE
        """, (id_pesanan,))

        data_pesanan = cursor.fetchone()

        if not data_pesanan:
            raise Exception(
                "Pesanan tidak ditemukan."
            )

        no_pesanan = data_pesanan["no_pesanan"]
        status_baru_batal = _batal(status)

        # Pesanan yang sudah batal dan tetap batal: stok tidak disentuh.
        # (Termasuk pesanan batal lama yang stoknya belum dikembalikan,
        # supaya data lama tidak berubah diam-diam.)
        tetap_batal = (
            status_baru_batal and _batal(data_pesanan["status_lama"])
        )

        # -----------------------------------------------------
        # 2-3. KEMBALIKAN STOK YANG MASIH DIPOTONG
        # -----------------------------------------------------

        if not tetap_batal:

            cursor.execute("""
                SELECT id_varian,
                       jumlah

                FROM barang_keluar

                WHERE alasan = 'Penjualan'
                  AND keterangan = %s

                FOR UPDATE
            """, (f"Pesanan {no_pesanan}",))

            for item in cursor.fetchall():

                cursor.execute("""
                    UPDATE stok_barang

                    SET stok = stok + %s

                    WHERE id_varian = %s
                """, (
                    item["jumlah"],
                    item["id_varian"]
                ))

                if cursor.rowcount != 1:
                    raise Exception(
                        f"Data stok varian "
                        f"{item['id_varian']} tidak ditemukan."
                    )

        
        # -----------------------------------------------------
        # 4. CEK DATA BARU DAN GABUNGKAN VARIAN SAMA
        # -----------------------------------------------------

        varian_dipakai = {}
        data_barang_baru = []
        total_harga_baru = 0

        for id_varian_text, jumlah_text in zip(id_varian_list, jumlah_list):

            if not id_varian_text or not jumlah_text:
                raise Exception("Varian dan jumlah wajib diisi.")

            id_varian = int(id_varian_text)
            jumlah = int(jumlah_text)

            if jumlah <= 0:
                raise Exception("Jumlah harus lebih dari 0.")

            varian_dipakai[id_varian] = (
                varian_dipakai.get(id_varian, 0) + jumlah
            )

        for id_varian, jumlah in varian_dipakai.items():

            cursor.execute("""
                SELECT p.harga_jual, sb.stok
                FROM varian_produk vp
                JOIN produk p ON vp.id_produk = p.id_produk
                JOIN stok_barang sb ON vp.id_varian = sb.id_varian
                WHERE vp.id_varian = %s
                FOR UPDATE
            """, (id_varian,))

            data_varian = cursor.fetchone()

            if not data_varian:
                raise Exception("Varian atau stok tidak ditemukan.")

            harga_jual = float(data_varian["harga_jual"] or 0)
            stok_tersedia = int(data_varian["stok"] or 0)

            if not status_baru_batal and jumlah > stok_tersedia:
                raise Exception(
                    f"Stok tidak cukup. Tersedia: {stok_tersedia}, "
                    f"diminta: {jumlah}."
                )

            subtotal = harga_jual * jumlah
            total_harga_baru += subtotal

            data_barang_baru.append({
                "id_varian": id_varian,
                "jumlah": jumlah,
                "harga_jual": harga_jual,
                "subtotal": subtotal
            })

        # -----------------------------------------------------
        # 5. HAPUS BARANG KELUAR LAMA
        # -----------------------------------------------------

        if not tetap_batal:

            cursor.execute("""
                DELETE FROM barang_keluar

                WHERE alasan = 'Penjualan'
                  AND keterangan = %s
            """, (
                f"Pesanan {no_pesanan}",
            ))

        # -----------------------------------------------------
        # 6. HAPUS DETAIL LAMA
        # -----------------------------------------------------

        cursor.execute("""
            DELETE FROM detail_pesanan

            WHERE id_pesanan = %s
        """, (
            id_pesanan,
        ))

        # -----------------------------------------------------
        # 7. SIMPAN DETAIL BARU + BARANG KELUAR
        # -----------------------------------------------------

        for item in data_barang_baru:

            id_varian = item["id_varian"]
            jumlah = item["jumlah"]
            harga_jual = item["harga_jual"]
            subtotal = item["subtotal"]

            cursor.execute("""
                INSERT INTO detail_pesanan
                (
                    id_pesanan,
                    id_varian,
                    jumlah_pesanan,
                    harga_jual,
                    subtotal
                )

                VALUES
                (
                    %s,
                    %s,
                    %s,
                    %s,
                    %s
                )
            """, (
                id_pesanan,
                id_varian,
                jumlah,
                harga_jual,
                subtotal
            ))

            if status_baru_batal:
                continue  # pesanan batal tidak memotong stok

            cursor.execute("""
                INSERT INTO barang_keluar
                (
                    id_varian,
                    jumlah,
                    alasan,
                    tanggal,
                    keterangan
                )

                VALUES
                (
                    %s,
                    %s,
                    %s,
                    %s,
                    %s
                )
            """, (
                id_varian,
                jumlah,
                "Penjualan",
                tanggal.split("T")[0],
                f"Pesanan {no_pesanan}"
            ))

            cursor.execute("""
                UPDATE stok_barang

                SET stok = stok - %s

                WHERE id_varian = %s
                  AND stok >= %s
            """, (
                jumlah,
                id_varian,
                jumlah
            ))

            if cursor.rowcount != 1:
                raise Exception(
                    "Stok tidak mencukupi saat "
                    "menyimpan perubahan."
                )

        # -----------------------------------------------------
        # 8. UPDATE PESANAN
        # -----------------------------------------------------

        cursor.execute("""
            UPDATE pesanan

            SET no_hp = %s,
                nama_customor = %s,
                alamat = %s,
                tanggal = %s,
                STATUS = %s,
                total_harga = %s,
                metode_pengambilan = %s,
                keterangan = %s

            WHERE id_pesanan = %s
        """, (
            no_hp,
            nama_customer,
            alamat,
            tanggal,
            status,
            total_harga_baru,
            metode_pengambilan,
            keterangan,
            id_pesanan
        ))

        # -----------------------------------------------------
        # 9. COMMIT
        # -----------------------------------------------------

        conn.commit()

    except Exception as e:

        conn.rollback()

        print(
            "ERROR EDIT PESANAN:",
            e
        )

        return (
            f"Edit pesanan gagal: {e}",
            400
        )

    finally:
        cursor.close()
        conn.close()

    return redirect("/pesanan")


# =========================================================
# BARANG MASUK
# =========================================================

@app.route("/barang-masuk")
def barang_masuk():
    conn = get_db_connection()
    cursor = conn.cursor(dictionary=True)

    try:

        cursor.execute("""
            SELECT COALESCE(
                SUM(dbm.jumlah),
                0
            ) AS total_barang_masuk

            FROM detail_barang_masuk dbm
        """)

        total_barang_masuk = cursor.fetchone()[
            "total_barang_masuk"
        ]

        cursor.execute("""
            SELECT COALESCE(
                SUM(dbm.jumlah),
                0
            ) AS barang_masuk_hari_ini

            FROM detail_barang_masuk dbm

            JOIN barang_masuk bm
                ON dbm.id_barang_masuk =
                   bm.id_barang_masuk

            WHERE DATE(bm.tanggal) = CURDATE()
        """)

        barang_masuk_hari_ini = cursor.fetchone()[
            "barang_masuk_hari_ini"
        ]

        cursor.execute("""
            SELECT COUNT(*) AS total_transaksi

            FROM barang_masuk
        """)

        total_transaksi = cursor.fetchone()[
            "total_transaksi"
        ]

        cursor.execute("""
            SELECT COALESCE(
                SUM(
                    jumlah * harga_beli
                ),
                0
            ) AS total_nilai_barang

            FROM detail_barang_masuk
        """)

        total_nilai_barang = cursor.fetchone()[
            "total_nilai_barang"
        ]

        cursor.execute("""
            SELECT bm.id_barang_masuk,
                   bm.no_faktur,
                   bm.tanggal,
                   bm.nama_penjahit,
                   p.nama_produk,
                   w.nama_warna,
                   dbm.id_varian,
                   SUM(dbm.jumlah) AS jumlah,
                   SUM(
                       dbm.jumlah *
                       dbm.harga_beli
                   ) AS total

            FROM barang_masuk bm

            JOIN detail_barang_masuk dbm
                ON bm.id_barang_masuk =
                   dbm.id_barang_masuk

            JOIN varian_produk vp
                ON dbm.id_varian =
                   vp.id_varian

            JOIN produk p
                ON vp.id_produk =
                   p.id_produk

            JOIN warna w
                ON vp.id_warna =
                   w.id_warna

            GROUP BY
                bm.id_barang_masuk,
                bm.no_faktur,
                bm.tanggal,
                bm.nama_penjahit,
                p.nama_produk,
                w.nama_warna,
                dbm.id_varian

            ORDER BY bm.tanggal DESC
        """)

        data_barang_masuk = cursor.fetchall()

        cursor.execute("""
            SELECT vp.id_varian,
                   p.nama_produk,
                   w.nama_warna

            FROM varian_produk vp

            JOIN produk p
                ON vp.id_produk =
                   p.id_produk

            JOIN warna w
                ON vp.id_warna =
                   w.id_warna

            ORDER BY p.nama_produk,
                     w.nama_warna
        """)

        data_varian = cursor.fetchall()

        return render_template(
            "barang_masuk.html",
            total_barang_masuk=total_barang_masuk,
            barang_masuk_hari_ini=barang_masuk_hari_ini,
            total_transaksi=total_transaksi,
            total_nilai_barang=total_nilai_barang,
            barang_masuk=data_barang_masuk,
            varian=data_varian
        )

    finally:
        cursor.close()
        conn.close()


# =========================================================
# TAMBAH BARANG MASUK
# =========================================================

@app.route("/barang-masuk/tambah", methods=["POST"])
def tambah_barang_masuk():

    nama_penjahit = request.form["nama_penjahit"]
    tanggal = request.form["tanggal"]
    id_varian = int(request.form["id_varian"])
    jumlah = int(request.form["jumlah"])
    harga_beli = request.form["harga_beli"]
    keterangan = request.form.get(
        "keterangan",
        ""
    )

    conn = get_db_connection()
    cursor = conn.cursor()

    try:

        # -----------------------------------------------------
        # VALIDASI JUMLAH
        # -----------------------------------------------------

        if jumlah <= 0:
            raise Exception(
                "Jumlah barang masuk harus lebih dari 0."
            )

        # -----------------------------------------------------
        # KUNCI STOK
        # -----------------------------------------------------

        cursor.execute("""
            SELECT stok

            FROM stok_barang

            WHERE id_varian = %s

            FOR UPDATE
        """, (
            id_varian,
        ))

        data_stok = cursor.fetchone()

        if not data_stok:
            raise Exception(
                "Data stok varian tidak ditemukan."
            )

        # -----------------------------------------------------
        # GENERATE NO FAKTUR
        # -----------------------------------------------------

        cursor.execute("""
            SELECT no_faktur

            FROM barang_masuk

            WHERE no_faktur LIKE 'BM-%'

            ORDER BY id_barang_masuk DESC

            LIMIT 1
        """)

        data_terakhir = cursor.fetchone()

        if data_terakhir:

            nomor_baru = (
                int(
                    data_terakhir[0]
                    .replace("BM-", "")
                )
                + 1
            )

        else:
            nomor_baru = 1

        no_faktur = f"BM-{nomor_baru:04d}"

        # -----------------------------------------------------
        # INSERT HEADER
        # -----------------------------------------------------

        cursor.execute("""
            INSERT INTO barang_masuk
            (
                no_faktur,
                nama_penjahit,
                tanggal,
                keterangan
            )

            VALUES
            (
                %s,
                %s,
                %s,
                %s
            )
        """, (
            no_faktur,
            nama_penjahit,
            tanggal,
            keterangan
        ))

        id_barang_masuk = cursor.lastrowid

        # -----------------------------------------------------
        # INSERT DETAIL
        # -----------------------------------------------------

        cursor.execute("""
            INSERT INTO detail_barang_masuk
            (
                id_barang_masuk,
                id_varian,
                jumlah,
                harga_beli
            )

            VALUES
            (
                %s,
                %s,
                %s,
                %s
            )
        """, (
            id_barang_masuk,
            id_varian,
            jumlah,
            harga_beli
        ))

        # -----------------------------------------------------
        # TAMBAH STOK
        # -----------------------------------------------------

        cursor.execute("""
            UPDATE stok_barang

            SET stok = stok + %s

            WHERE id_varian = %s
        """, (
            jumlah,
            id_varian
        ))

        if cursor.rowcount != 1:
            raise Exception(
                "Stok varian tidak ditemukan."
            )

        conn.commit()

    except Exception as e:

        conn.rollback()

        print(
            "ERROR TAMBAH BARANG MASUK:",
            e
        )

        return (
            f"Tambah barang masuk gagal: {e}",
            400
        )

    finally:
        cursor.close()
        conn.close()

    return redirect("/barang-masuk")


# =========================================================
# HAPUS BARANG MASUK
# =========================================================

@app.route(
    "/barang-masuk/hapus/<int:id_barang_masuk>",
    methods=["POST"]
)
def hapus_barang_masuk(id_barang_masuk):

    conn = get_db_connection()
    cursor = conn.cursor()

    try:

        # -----------------------------------------------------
        # AMBIL DETAIL
        # -----------------------------------------------------

        cursor.execute("""
            SELECT id_varian,
                   jumlah

            FROM detail_barang_masuk

            WHERE id_barang_masuk = %s

            FOR UPDATE
        """, (
            id_barang_masuk,
        ))

        data = cursor.fetchone()

        if not data:
            raise Exception(
                "Data barang masuk tidak ditemukan."
            )

        id_varian = data[0]
        jumlah = int(data[1])

        # -----------------------------------------------------
        # KUNCI STOK
        # -----------------------------------------------------

        cursor.execute("""
            SELECT stok

            FROM stok_barang

            WHERE id_varian = %s

            FOR UPDATE
        """, (
            id_varian,
        ))

        data_stok = cursor.fetchone()

        if not data_stok:
            raise Exception(
                "Data stok tidak ditemukan."
            )

        stok_sekarang = int(
            data_stok[0]
        )

        # -----------------------------------------------------
        # CEK STOK
        # -----------------------------------------------------

        if jumlah > stok_sekarang:
            raise Exception(
                f"Transaksi tidak bisa dihapus "
                f"karena stok saat ini tidak mencukupi. "
                f"Stok tersedia: {stok_sekarang}, "
                f"jumlah yang akan dikurangi: {jumlah}."
            )

        # -----------------------------------------------------
        # KURANGI STOK
        # -----------------------------------------------------

        cursor.execute("""
            UPDATE stok_barang

            SET stok = stok - %s

            WHERE id_varian = %s
              AND stok >= %s
        """, (
            jumlah,
            id_varian,
            jumlah
        ))

        if cursor.rowcount != 1:
            raise Exception(
                "Stok tidak mencukupi."
            )

        # -----------------------------------------------------
        # HAPUS DETAIL
        # -----------------------------------------------------

        cursor.execute("""
            DELETE FROM detail_barang_masuk

            WHERE id_barang_masuk = %s
        """, (
            id_barang_masuk,
        ))

        # -----------------------------------------------------
        # HAPUS HEADER
        # -----------------------------------------------------

        cursor.execute("""
            DELETE FROM barang_masuk

            WHERE id_barang_masuk = %s
        """, (
            id_barang_masuk,
        ))

        conn.commit()

    except Exception as e:

        conn.rollback()

        print(
            "ERROR HAPUS BARANG MASUK:",
            e
        )

        return (
            f"Hapus barang masuk gagal: {e}",
            400
        )

    finally:
        cursor.close()
        conn.close()

    return redirect("/barang-masuk")


# =========================================================
# EDIT BARANG MASUK
# =========================================================

@app.route(
    "/barang-masuk/edit/<int:id_barang_masuk>",
    methods=["POST"]
)
def edit_barang_masuk(id_barang_masuk):

    nama_penjahit = request.form[
        "nama_penjahit"
    ]

    tanggal = request.form[
        "tanggal"
    ]

    id_varian_baru = int(
        request.form["id_varian"]
    )

    jumlah_baru = int(
        request.form["jumlah"]
    )

    harga_beli = request.form[
        "harga_beli"
    ]

    keterangan = request.form.get(
        "keterangan",
        ""
    )

    conn = get_db_connection()
    cursor = conn.cursor()

    try:

        # -----------------------------------------------------
        # VALIDASI
        # -----------------------------------------------------

        if jumlah_baru <= 0:
            raise Exception(
                "Jumlah harus lebih dari 0."
            )

        # -----------------------------------------------------
        # AMBIL DATA LAMA
        # -----------------------------------------------------

        cursor.execute("""
            SELECT id_varian,
                   jumlah

            FROM detail_barang_masuk

            WHERE id_barang_masuk = %s

            FOR UPDATE
        """, (
            id_barang_masuk,
        ))

        data_lama = cursor.fetchone()

        if not data_lama:
            raise Exception(
                "Data barang masuk tidak ditemukan."
            )

        id_varian_lama = int(
            data_lama[0]
        )

        jumlah_lama = int(
            data_lama[1]
        )

        # =====================================================
        # VARIAN TIDAK BERUBAH
        # =====================================================

        if id_varian_lama == id_varian_baru:

            selisih = (
                jumlah_baru -
                jumlah_lama
            )

            # -------------------------------------------------
            # JUMLAH BERTAMBAH
            # -------------------------------------------------

            if selisih > 0:

                cursor.execute("""
                    SELECT stok

                    FROM stok_barang

                    WHERE id_varian = %s

                    FOR UPDATE
                """, (
                    id_varian_baru,
                ))

                data_stok = cursor.fetchone()

                if not data_stok:
                    raise Exception(
                        "Data stok tidak ditemukan."
                    )

                cursor.execute("""
                    UPDATE stok_barang

                    SET stok = stok + %s

                    WHERE id_varian = %s
                """, (
                    selisih,
                    id_varian_baru
                ))

            # -------------------------------------------------
            # JUMLAH BERKURANG
            # -------------------------------------------------

            elif selisih < 0:

                jumlah_dikurangi = abs(
                    selisih
                )

                cursor.execute("""
                    SELECT stok

                    FROM stok_barang

                    WHERE id_varian = %s

                    FOR UPDATE
                """, (
                    id_varian_lama,
                ))

                data_stok = cursor.fetchone()

                if not data_stok:
                    raise Exception(
                        "Data stok tidak ditemukan."
                    )

                stok_sekarang = int(
                    data_stok[0]
                )

                if jumlah_dikurangi > stok_sekarang:
                    raise Exception(
                        f"Stok tidak cukup untuk "
                        f"mengurangi "
                        f"{jumlah_dikurangi} barang. "
                        f"Stok tersedia: "
                        f"{stok_sekarang}"
                    )

                cursor.execute("""
                    UPDATE stok_barang

                    SET stok = stok - %s

                    WHERE id_varian = %s
                      AND stok >= %s
                """, (
                    jumlah_dikurangi,
                    id_varian_lama,
                    jumlah_dikurangi
                ))

                if cursor.rowcount != 1:
                    raise Exception(
                        "Stok tidak mencukupi."
                    )

        # =====================================================
        # VARIAN BERUBAH
        # =====================================================

        else:

            # -------------------------------------------------
            # KEMBALIKAN STOK VARIAN LAMA
            # -------------------------------------------------

            cursor.execute("""
                UPDATE stok_barang

                SET stok = stok + %s

                WHERE id_varian = %s
            """, (
                jumlah_lama,
                id_varian_lama
            ))

            if cursor.rowcount != 1:
                raise Exception(
                    "Stok varian lama "
                    "tidak ditemukan."
                )

            # -------------------------------------------------
            # KUNCI STOK VARIAN BARU
            # -------------------------------------------------

            cursor.execute("""
                SELECT stok

                FROM stok_barang

                WHERE id_varian = %s

                FOR UPDATE
            """, (
                id_varian_baru,
            ))

            data_stok_baru = cursor.fetchone()

            if not data_stok_baru:
                raise Exception(
                    "Stok varian baru "
                    "tidak ditemukan."
                )

            stok_baru = int(
                data_stok_baru[0]
            )

            # -------------------------------------------------
            # CEK STOK VARIAN BARU
            # -------------------------------------------------

            if jumlah_baru > stok_baru:
                raise Exception(
                    f"Stok varian baru tidak cukup. "
                    f"Stok tersedia: {stok_baru}"
                )

            # -------------------------------------------------
            # KURANGI STOK VARIAN BARU
            # -------------------------------------------------

            cursor.execute("""
                UPDATE stok_barang

                SET stok = stok - %s

                WHERE id_varian = %s
                  AND stok >= %s
            """, (
                jumlah_baru,
                id_varian_baru,
                jumlah_baru
            ))

            if cursor.rowcount != 1:
                raise Exception(
                    "Stok varian baru "
                    "tidak mencukupi."
                )

        # -----------------------------------------------------
        # UPDATE DETAIL
        # -----------------------------------------------------

        cursor.execute("""
            UPDATE detail_barang_masuk

            SET id_varian = %s,
                jumlah = %s,
                harga_beli = %s

            WHERE id_barang_masuk = %s
        """, (
            id_varian_baru,
            jumlah_baru,
            harga_beli,
            id_barang_masuk
        ))

        # -----------------------------------------------------
        # UPDATE HEADER
        # -----------------------------------------------------

        cursor.execute("""
            UPDATE barang_masuk

            SET nama_penjahit = %s,
                tanggal = %s,
                keterangan = %s

            WHERE id_barang_masuk = %s
        """, (
            nama_penjahit,
            tanggal,
            keterangan,
            id_barang_masuk
        ))

        conn.commit()

    except Exception as e:

        conn.rollback()

        print(
            "ERROR EDIT BARANG MASUK:",
            e
        )

        return (
            f"Edit barang masuk gagal: {e}",
            400
        )

    finally:
        cursor.close()
        conn.close()

    return redirect("/barang-masuk")


# =========================================================
# BARANG KELUAR
# =========================================================

@app.route("/barang-keluar")
def barang_keluar():
    conn = get_db_connection()
    cursor = conn.cursor(dictionary=True)

    try:

        cursor.execute("""
            SELECT COALESCE(
                SUM(jumlah),
                0
            ) AS total_barang_keluar

            FROM barang_keluar
        """)

        total_barang_keluar = cursor.fetchone()[
            "total_barang_keluar"
        ]

        cursor.execute("""
            SELECT COALESCE(
                SUM(jumlah),
                0
            ) AS barang_keluar_hari_ini

            FROM barang_keluar

            WHERE DATE(tanggal) = CURDATE()
        """)

        barang_keluar_hari_ini = cursor.fetchone()[
            "barang_keluar_hari_ini"
        ]

        cursor.execute("""
            SELECT COUNT(*) AS total_transaksi_keluar

            FROM barang_keluar
        """)

        total_transaksi_keluar = cursor.fetchone()[
            "total_transaksi_keluar"
        ]

        cursor.execute("""
            SELECT COALESCE(
                SUM(jumlah),
                0
            ) AS barang_rusak

            FROM barang_keluar

            WHERE alasan = 'Rusak'
        """)

        barang_rusak = cursor.fetchone()[
            "barang_rusak"
        ]

        cursor.execute("""
            SELECT bk.id_barang_keluar,
                   bk.id_varian,
                   bk.jumlah,
                   bk.alasan,
                   bk.tanggal,
                   bk.keterangan,
                   p.nama_produk,
                   w.nama_warna

            FROM barang_keluar bk

            JOIN varian_produk vp
                ON bk.id_varian =
                   vp.id_varian

            JOIN produk p
                ON vp.id_produk =
                   p.id_produk

            JOIN warna w
                ON vp.id_warna =
                   w.id_warna

            ORDER BY
                bk.tanggal DESC,
                bk.id_barang_keluar DESC
        """)

        data_barang_keluar = cursor.fetchall()

        cursor.execute("""
            SELECT vp.id_varian,
                   p.nama_produk,
                   w.nama_warna

            FROM varian_produk vp

            JOIN produk p
                ON vp.id_produk =
                   p.id_produk

            JOIN warna w
                ON vp.id_warna =
                   w.id_warna

            ORDER BY p.nama_produk,
                     w.nama_warna
        """)

        data_varian = cursor.fetchall()

        return render_template(
            "barang_keluar.html",
            total_barang_keluar=total_barang_keluar,
            barang_keluar_hari_ini=barang_keluar_hari_ini,
            total_transaksi_keluar=total_transaksi_keluar,
            barang_rusak=barang_rusak,
            barang_keluar=data_barang_keluar,
            varian=data_varian
        )

    finally:
        cursor.close()
        conn.close()


# =========================================================
# TAMBAH BARANG KELUAR
# =========================================================

@app.route(
    "/barang-keluar/tambah",
    methods=["POST"]
)
def tambah_barang_keluar():

    tanggal = request.form["tanggal"]

    id_varian = int(
        request.form["id_varian"]
    )

    jumlah = int(
        request.form["jumlah"]
    )

    alasan = request.form["alasan"]

    keterangan = request.form.get(
        "keterangan",
        ""
    )

    conn = get_db_connection()
    cursor = conn.cursor()

    try:

        if jumlah <= 0:
            raise Exception(
                "Jumlah harus lebih dari 0."
            )

        if _milik_pesanan(cursor, keterangan):
            raise Exception(PESAN_TERKUNCI)

        # -----------------------------------------------------
        # KUNCI STOK
        # -----------------------------------------------------

        cursor.execute("""
            SELECT stok

            FROM stok_barang

            WHERE id_varian = %s

            FOR UPDATE
        """, (
            id_varian,
        ))

        data_stok = cursor.fetchone()

        if not data_stok:
            raise Exception(
                "Data stok tidak ditemukan."
            )

        stok_tersedia = int(
            data_stok[0]
        )

        if jumlah > stok_tersedia:
            raise Exception(
                f"Stok tidak cukup. "
                f"Stok tersedia: {stok_tersedia}"
            )

        # -----------------------------------------------------
        # INSERT BARANG KELUAR
        # -----------------------------------------------------

        cursor.execute("""
            INSERT INTO barang_keluar
            (
                id_varian,
                jumlah,
                alasan,
                tanggal,
                keterangan
            )

            VALUES
            (
                %s,
                %s,
                %s,
                %s,
                %s
            )
        """, (
            id_varian,
            jumlah,
            alasan,
            tanggal.split("T")[0],
            keterangan
        ))

        # -----------------------------------------------------
        # KURANGI STOK
        # -----------------------------------------------------

        cursor.execute("""
            UPDATE stok_barang

            SET stok = stok - %s

            WHERE id_varian = %s
              AND stok >= %s
        """, (
            jumlah,
            id_varian,
            jumlah
        ))

        if cursor.rowcount != 1:
            raise Exception(
                "Stok tidak mencukupi."
            )

        conn.commit()

    except Exception as e:

        conn.rollback()

        print(
            "ERROR TAMBAH BARANG KELUAR:",
            e
        )

        return (
            f"Tambah barang keluar gagal: {e}",
            400
        )

    finally:
        cursor.close()
        conn.close()

    return redirect("/barang-keluar")


# =========================================================
# HAPUS BARANG KELUAR
# =========================================================

@app.route(
    "/barang-keluar/hapus/<int:id_barang_keluar>",
    methods=["POST"]
)
def hapus_barang_keluar(id_barang_keluar):

    conn = get_db_connection()
    cursor = conn.cursor()

    try:

        cursor.execute("""
            SELECT id_varian,
                   jumlah,
                   keterangan

            FROM barang_keluar

            WHERE id_barang_keluar = %s

            FOR UPDATE
        """, (
            id_barang_keluar,
        ))

        data = cursor.fetchone()

        if not data:
            raise Exception(
                "Data barang keluar tidak ditemukan."
            )

        if _milik_pesanan(cursor, data[2]):
            raise Exception(PESAN_TERKUNCI)

        id_varian = data[0]
        jumlah = int(data[1])

        # -----------------------------------------------------
        # KEMBALIKAN STOK
        # -----------------------------------------------------

        cursor.execute("""
            UPDATE stok_barang

            SET stok = stok + %s

            WHERE id_varian = %s
        """, (
            jumlah,
            id_varian
        ))

        if cursor.rowcount != 1:
            raise Exception(
                "Data stok tidak ditemukan."
            )

        # -----------------------------------------------------
        # HAPUS DATA
        # -----------------------------------------------------

        cursor.execute("""
            DELETE FROM barang_keluar

            WHERE id_barang_keluar = %s
        """, (
            id_barang_keluar,
        ))

        conn.commit()

    except Exception as e:

        conn.rollback()

        print(
            "ERROR HAPUS BARANG KELUAR:",
            e
        )

        return (
            f"Hapus barang keluar gagal: {e}",
            400
        )

    finally:
        cursor.close()
        conn.close()

    return redirect("/barang-keluar")


# =========================================================
# EDIT BARANG KELUAR
# =========================================================

@app.route(
    "/barang-keluar/edit/<int:id_barang_keluar>",
    methods=["POST"]
)
def edit_barang_keluar(id_barang_keluar):

    tanggal = request.form["tanggal"]

    id_varian_baru = int(
        request.form["id_varian"]
    )

    jumlah_baru = int(
        request.form["jumlah"]
    )

    alasan = request.form["alasan"]

    keterangan = request.form.get(
        "keterangan",
        ""
    )

    conn = get_db_connection()
    cursor = conn.cursor()

    try:

        if jumlah_baru <= 0:
            raise Exception(
                "Jumlah harus lebih dari 0."
            )

        # -----------------------------------------------------
        # AMBIL DATA LAMA
        # -----------------------------------------------------

        cursor.execute("""
            SELECT id_varian,
                   jumlah,
                   keterangan AS keterangan_lama

            FROM barang_keluar

            WHERE id_barang_keluar = %s

            FOR UPDATE
        """, (
            id_barang_keluar,
        ))

        data_lama = cursor.fetchone()

        if not data_lama:
            raise Exception(
                "Data barang keluar tidak ditemukan."
            )

        if (_milik_pesanan(cursor, data_lama[2])
                or _milik_pesanan(cursor, keterangan)):
            raise Exception(PESAN_TERKUNCI)

        id_varian_lama = int(
            data_lama[0]
        )

        jumlah_lama = int(
            data_lama[1]
        )

        # -----------------------------------------------------
        # KEMBALIKAN STOK LAMA
        # -----------------------------------------------------

        cursor.execute("""
            UPDATE stok_barang

            SET stok = stok + %s

            WHERE id_varian = %s
        """, (
            jumlah_lama,
            id_varian_lama
        ))

        if cursor.rowcount != 1:
            raise Exception(
                "Stok varian lama tidak ditemukan."
            )

        # -----------------------------------------------------
        # KUNCI STOK BARU
        # -----------------------------------------------------

        cursor.execute("""
            SELECT stok

            FROM stok_barang

            WHERE id_varian = %s

            FOR UPDATE
        """, (
            id_varian_baru,
        ))

        data_stok = cursor.fetchone()

        if not data_stok:
            raise Exception(
                "Data stok tidak ditemukan."
            )

        stok_tersedia = int(
            data_stok[0]
        )

        if jumlah_baru > stok_tersedia:
            raise Exception(
                f"Stok tidak cukup. "
                f"Stok tersedia: {stok_tersedia}"
            )

        # -----------------------------------------------------
        # UPDATE DATA
        # -----------------------------------------------------

        cursor.execute("""
            UPDATE barang_keluar

            SET id_varian = %s,
                jumlah = %s,
                alasan = %s,
                tanggal = %s,
                keterangan = %s

            WHERE id_barang_keluar = %s
        """, (
            id_varian_baru,
            jumlah_baru,
            alasan,
            tanggal.split("T")[0],
            keterangan,
            id_barang_keluar
        ))

        # -----------------------------------------------------
        # KURANGI STOK BARU
        # -----------------------------------------------------

        cursor.execute("""
            UPDATE stok_barang

            SET stok = stok - %s

            WHERE id_varian = %s
              AND stok >= %s
        """, (
            jumlah_baru,
            id_varian_baru,
            jumlah_baru
        ))

        if cursor.rowcount != 1:
            raise Exception(
                "Stok tidak mencukupi."
            )

        conn.commit()

    except Exception as e:

        conn.rollback()

        print(
            "ERROR EDIT BARANG KELUAR:",
            e
        )

        return (
            f"Edit barang keluar gagal: {e}",
            400
        )

    finally:
        cursor.close()
        conn.close()

    return redirect("/barang-keluar")


# =========================================================
# LAPORAN
# =========================================================

@app.route("/laporan")
def laporan():
    conn = get_db_connection()
    cursor = conn.cursor(dictionary=True)

    try:

        cursor.execute("""
            SELECT COUNT(*) AS total_pesanan,

                   COALESCE(
                       SUM(
                           CASE
                               WHEN STATUS != 'dibatalkan'
                               THEN total_harga
                               ELSE 0
                           END
                       ),
                       0
                   ) AS total_penjualan

            FROM pesanan
        """)

        ringkasan_pesanan = cursor.fetchone()

        cursor.execute("""
            SELECT COALESCE(
                SUM(jumlah),
                0
            ) AS total_barang_masuk

            FROM detail_barang_masuk
        """)

        ringkasan_masuk = cursor.fetchone()

        cursor.execute("""
            SELECT COALESCE(
                SUM(jumlah),
                0
            ) AS total_barang_keluar

            FROM barang_keluar
        """)

        ringkasan_keluar = cursor.fetchone()

        cursor.execute("""
            SELECT id_pesanan,
                   no_pesanan,
                   tanggal,
                   nama_customor,
                   no_hp,
                   total_harga,
                   STATUS,
                   metode_pengambilan

            FROM pesanan

            ORDER BY tanggal DESC
        """)

        data_laporan = cursor.fetchall()

        cursor.execute("""
            SELECT DATE_FORMAT(
                       tanggal,
                       '%Y-%m-%d'
                   ) AS tanggal,

                   COALESCE(
                       SUM(total_harga),
                       0
                   ) AS penjualan

            FROM pesanan

            WHERE STATUS != 'dibatalkan'

            GROUP BY DATE(tanggal)

            ORDER BY tanggal ASC
        """)

        grafik_penjualan = cursor.fetchall()

        cursor.execute("""
            SELECT DATE_FORMAT(
                       bm.tanggal,
                       '%Y-%m-%d'
                   ) AS tanggal,

                   COALESCE(
                       SUM(dbm.jumlah),
                       0
                   ) AS jumlah

            FROM barang_masuk bm

            JOIN detail_barang_masuk dbm
                ON bm.id_barang_masuk =
                   dbm.id_barang_masuk

            GROUP BY DATE(bm.tanggal)

            ORDER BY tanggal ASC
        """)

        grafik_masuk = cursor.fetchall()

        cursor.execute("""
            SELECT DATE_FORMAT(
                       tanggal,
                       '%Y-%m-%d'
                   ) AS tanggal,

                   COALESCE(
                       SUM(jumlah),
                       0
                   ) AS jumlah

            FROM barang_keluar

            GROUP BY tanggal

            ORDER BY tanggal ASC
        """)

        grafik_keluar = cursor.fetchall()

        return render_template(
            "laporan.html",
            ringkasan_pesanan=ringkasan_pesanan,
            ringkasan_masuk=ringkasan_masuk,
            ringkasan_keluar=ringkasan_keluar,
            data_laporan=data_laporan,
            grafik_penjualan=grafik_penjualan,
            grafik_masuk=grafik_masuk,
            grafik_keluar=grafik_keluar
        )

    finally:
        cursor.close()
        conn.close()


# =========================================================
# EXPORT LAPORAN PDF
# =========================================================

def _parse_tanggal(teks):
    """'2026-10-19' -> date. Nilai kosong/tidak valid -> None."""
    if not teks:
        return None
    try:
        return datetime.strptime(teks.strip(), "%Y-%m-%d").date()
    except ValueError:
        return None


@app.route("/laporan/export-pdf")
def export_laporan_pdf():
    # Filter yang sama dengan halaman Laporan
    status = request.args.get("status", "").strip()
    pencarian = request.args.get("q", "").strip()
    dari = _parse_tanggal(request.args.get("dari"))
    sampai = _parse_tanggal(request.args.get("sampai"))

    if dari and sampai and dari > sampai:
        dari, sampai = sampai, dari

    # Query berparameter (hanya SELECT, tidak mengubah data)
    kondisi = []
    params = []

    if status:
        kondisi.append("LOWER(STATUS) = LOWER(%s)")
        params.append(status)

    if pencarian:
        kondisi.append(
            "LOWER(CONCAT_WS(' ', id_pesanan, nama_customor, no_hp)) "
            "LIKE LOWER(%s)"
        )
        params.append("%" + pencarian + "%")

    if dari:
        kondisi.append("DATE(tanggal) >= %s")
        params.append(dari)

    if sampai:
        kondisi.append("DATE(tanggal) <= %s")
        params.append(sampai)

    where_sql = ("WHERE " + " AND ".join(kondisi)) if kondisi else ""

    conn = get_db_connection()
    cursor = conn.cursor(dictionary=True)

    try:
        cursor.execute(f"""
            SELECT id_pesanan,
                   no_pesanan,
                   tanggal,
                   nama_customor,
                   no_hp,
                   total_harga,
                   STATUS,
                   metode_pengambilan

            FROM pesanan

            {where_sql}

            ORDER BY tanggal DESC
        """, params)

        data_laporan = cursor.fetchall()

    finally:
        cursor.close()
        conn.close()

    sekarang = datetime.now()

    pdf = buat_pdf_laporan_penjualan(
        data_laporan,
        dari=dari,
        sampai=sampai,
        status=status,
        pencarian=pencarian,
        waktu_cetak=sekarang
    )

    return send_file(
        pdf,
        as_attachment=True,
        download_name=(
            "laporan_penjualan_yn_hijab_"
            + sekarang.strftime("%Y%m%d_%H%M")
            + ".pdf"
        ),
        mimetype="application/pdf"
    )


# =========================================================
# STOK
# =========================================================

@app.route("/stok")
def stok():
    conn = get_db_connection()
    cursor = conn.cursor(dictionary=True)

    try:

        cursor.execute("""
            SELECT sb.id_stok,
                   p.nama_produk,
                   p.kode_produk,
                   w.nama_warna,
                   r.kode_rak,
                   r.nama_rak,
                   sb.stok,
                   sb.stok_minimum

            FROM stok_barang sb

            JOIN varian_produk vp
                ON sb.id_varian =
                   vp.id_varian

            JOIN produk p
                ON vp.id_produk =
                   p.id_produk

            JOIN warna w
                ON vp.id_warna =
                   w.id_warna

            JOIN rak r
                ON sb.id_rak =
                   r.id_rak

                        ORDER BY
                CASE
                    WHEN sb.stok <= 0 THEN 0
                    WHEN sb.stok <= sb.stok_minimum THEN 1
                    ELSE 2
                END,
                sb.stok ASC,
                p.nama_produk ASC
        """)

        data_stok = cursor.fetchall()

        cursor.execute("""
            SELECT COUNT(*) AS total_varian

            FROM stok_barang
        """)

        total_varian = cursor.fetchone()[
            "total_varian"
        ]

        cursor.execute("""
            SELECT COALESCE(
                SUM(stok),
                0
            ) AS total_stok

            FROM stok_barang
        """)

        total_stok = cursor.fetchone()[
            "total_stok"
        ]

        cursor.execute("""
            SELECT COUNT(*) AS stok_menipis

            FROM stok_barang

            WHERE stok <= stok_minimum
        """)

        stok_menipis = cursor.fetchone()[
            "stok_menipis"
        ]
        cursor.execute("""
            SELECT id_rak,
                   kode_rak,
                   nama_rak
            FROM rak
            ORDER BY kode_rak
        """)

        data_rak = cursor.fetchall()


        return render_template(
            "stok.html",
            stok=data_stok,
            rak=data_rak,
            total_varian=total_varian,
            total_stok=total_stok,
            stok_menipis=stok_menipis
        )

    finally:
        cursor.close()
        conn.close()


# =========================================================
# JALANKAN FLASK
# =========================================================

if __name__ == "__main__":
    app.run(debug=True)
