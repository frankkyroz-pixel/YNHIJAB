"""
barcode_label.py
================
Fitur Barcode & Cetak Label Produk (YN Hijab).

Endpoint:
    GET  /barcode              -> halaman daftar varian + pilih label untuk dicetak
    POST /barcode/cetak        -> PDF label (Code 128) untuk varian yang dipilih
    GET  /barcode/svg/<id>     -> gambar SVG barcode satu varian (pratinjau)

Identitas barcode (lihat database/02_migration_barcode_opname.sql):
    varian_produk.barcode = kode_produk + '-' + id_varian   contoh: PR001-7
    - id_varian (primary key) menjamin barcode unik per varian (warna).
    - Kolom barcode ber-UNIQUE INDEX, jadi database menolak barcode ganda.

Modul ini TIDAK mengubah stok, produk, barang masuk, maupun barang keluar.
Satu-satunya penulisan data: mengisi varian_produk.barcode yang masih NULL
(varian baru dari Tambah Produk / Import Excel) lewat UPDATE yang aman
dijalankan berulang.
"""

from io import BytesIO

from flask import Blueprint, Response, render_template, request, send_file
from reportlab.graphics import renderSVG
from reportlab.graphics.barcode import code128, createBarcodeDrawing
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import mm
from reportlab.pdfbase.pdfmetrics import stringWidth
from reportlab.pdfgen import canvas

from models.database import get_db_connection


barcode_label_bp = Blueprint(
    "barcode_label",
    __name__,
    url_prefix="/barcode"
)


# =========================================================
# KONSTANTA
# =========================================================

# Ukuran label yang tersedia. Semua angka dalam milimeter.
# "grid" = None -> satu label per halaman PDF (printer thermal / roll).
# "grid" berisi dict -> banyak label per halaman A4 (kertas stiker).
UKURAN_LABEL = {
    "50x30": {
        "nama": "Roll thermal 50 x 30 mm",
        "w": 50.0,
        "h": 30.0,
        "grid": None,
    },
    "a4-21": {
        "nama": "Kertas stiker A4 - 21 label (63,5 x 38,1 mm)",
        "w": 63.5,
        "h": 38.1,
        "grid": {
            "kolom": 3,
            "baris": 7,
            "margin_kiri": 7.2,
            "margin_atas": 15.1,
            "jarak_x": 2.5,
            "jarak_y": 0.0,
        },
    },
}
UKURAN_DEFAULT = "50x30"

MAKS_SALINAN = 100         # salinan per varian
MAKS_TOTAL_LABEL = 2000    # total label per sekali cetak

# Zona tenang (ruang kosong) di kiri & kanan barcode, dalam jumlah modul.
# Standar Code 128 meminta minimal 10 modul agar scanner membaca andal.
ZONA_TENANG_MODUL = 10
MODUL_MAKS_MM = 0.6        # batas lebar satu modul (batang tertipis)
MODUL_MIN_MM = 0.25        # di bawah ini kamera HP sulit membaca
PAD_MM = 2.0               # ruang kosong antara tepi label dan isi


# =========================================================
# HELPER DATABASE
# =========================================================

def _pastikan_barcode(cursor):
    """
    Isi barcode untuk varian yang masih NULL.
    Aman dijalankan berulang: baris yang sudah punya barcode tidak disentuh,
    dan UNIQUE INDEX menjaga agar tidak ada barcode ganda.
    Varian dengan kode_produk kosong tetap NULL (tidak bisa dibuat).
    """
    cursor.execute("""
        UPDATE varian_produk vp
        JOIN produk p
            ON p.id_produk = vp.id_produk
        SET vp.barcode = CONCAT(p.kode_produk, '-', vp.id_varian)
        WHERE vp.barcode IS NULL
          AND p.kode_produk IS NOT NULL
          AND p.kode_produk <> ''
    """)
    return cursor.rowcount


def _ambil_varian_aktif(cursor):
    cursor.execute("""
        SELECT vp.id_varian,
               vp.barcode,
               p.kode_produk,
               p.nama_produk,
               w.nama_warna
        FROM varian_produk vp
        JOIN produk p
            ON p.id_produk = vp.id_produk
        JOIN warna w
            ON w.id_warna = vp.id_warna
        WHERE p.status = 'Aktif'
        ORDER BY p.nama_produk ASC,
                 w.nama_warna ASC
    """)
    return cursor.fetchall()


def _ambil_varian_terpilih(cursor, daftar_id):
    # Placeholder dibuat sebanyak jumlah id; nilainya tetap dikirim sebagai
    # parameter (bukan digabung ke teks SQL), jadi aman dari SQL injection.
    placeholder = ", ".join(["%s"] * len(daftar_id))

    cursor.execute(f"""
        SELECT vp.id_varian,
               vp.barcode,
               p.kode_produk,
               p.nama_produk,
               w.nama_warna
        FROM varian_produk vp
        JOIN produk p
            ON p.id_produk = vp.id_produk
        JOIN warna w
            ON w.id_warna = vp.id_warna
        WHERE vp.id_varian IN ({placeholder})
        ORDER BY p.nama_produk ASC,
                 w.nama_warna ASC
    """, tuple(daftar_id))
    return cursor.fetchall()


# =========================================================
# HELPER BARCODE & LABEL
# =========================================================

def _barcode_valid(nilai):
    """Code 128 (subset B) hanya menerima ASCII yang dapat dicetak."""
    return (
        bool(nilai)
        and all(32 <= ord(ch) < 127 for ch in nilai)
    )


def _buat_barcode(nilai, lebar_tersedia, tinggi):
    """
    Buat objek Code 128 yang pas di lebar tersedia (satuan point).

    Lebar satu modul dihitung dari lebar tersedia, setelah menyisakan zona
    tenang di kiri-kanan. Dibatasi maksimum agar barcode tidak berlebihan,
    dan dikembalikan juga supaya pemanggil bisa memberi peringatan bila
    terlalu rapat untuk dibaca kamera HP.
    """
    acuan = code128.Code128(
        nilai,
        barWidth=1,
        quiet=False,
        humanReadable=False
    )
    jumlah_modul = acuan.width  # barWidth=1 -> lebar sama dengan jumlah modul

    modul = lebar_tersedia / (jumlah_modul + 2 * ZONA_TENANG_MODUL)
    modul = min(modul, MODUL_MAKS_MM * mm)

    barcode = code128.Code128(
        nilai,
        barWidth=modul,
        barHeight=tinggi,
        quiet=False,
        humanReadable=False
    )
    return barcode, modul


def _terlalu_rapat(nilai, kode_ukuran):
    """
    True bila barcode ini terlalu padat di ukuran label yang dipilih
    (batang tertipis < MODUL_MIN_MM) sehingga sulit dibaca kamera HP.
    """
    ukuran = UKURAN_LABEL[kode_ukuran]
    lebar_isi = (ukuran["w"] - 2 * PAD_MM) * mm

    _barcode, modul = _buat_barcode(nilai, lebar_isi, 10 * mm)

    return modul < MODUL_MIN_MM * mm


def _muat_teks(teks, font, ukuran, lebar_maks, ukuran_min=5.5):
    """
    Pas-kan teks ke lebar tertentu: kecilkan font dulu, bila masih terlalu
    panjang potong dengan '...'. Mengembalikan (teks, ukuran_font).
    """
    teks = (teks or "").strip()

    while ukuran > ukuran_min and stringWidth(teks, font, ukuran) > lebar_maks:
        ukuran -= 0.25

    if stringWidth(teks, font, ukuran) > lebar_maks:
        while teks and stringWidth(teks + "...", font, ukuran) > lebar_maks:
            teks = teks[:-1]
        teks = teks.rstrip() + "..."

    return teks, ukuran


def _gambar_label(c, x, y, w, h, item):
    """
    Gambar satu label di kotak (x, y, w, h) -- titik kiri-bawah, satuan point.

    Isi label: nama produk, kode produk + warna varian, barcode,
    dan teks barcode di bawahnya.
    """
    pad = PAD_MM * mm
    lebar_isi = w - 2 * pad
    tengah = x + w / 2

    atas = y + h - pad

    # --- Nama produk ---
    ukuran_nama = 10 if h > 32 * mm else 9
    nama, ukuran_nama = _muat_teks(
        item["nama_produk"], "Helvetica-Bold", ukuran_nama, lebar_isi
    )
    garis_nama = atas - ukuran_nama
    c.setFont("Helvetica-Bold", ukuran_nama)
    c.drawCentredString(tengah, garis_nama, nama)

    # --- Kode produk | warna ---
    baris2 = f"{item['kode_produk']}  |  {item['nama_warna']}"
    baris2, ukuran2 = _muat_teks(baris2, "Helvetica", 7.5, lebar_isi)
    garis2 = garis_nama - (ukuran2 + 2.5)
    c.setFont("Helvetica", ukuran2)
    c.drawCentredString(tengah, garis2, baris2)

    # --- Teks barcode (paling bawah) ---
    ukuran_kode = 6.5
    garis_kode = y + pad + 1
    c.setFont("Helvetica", ukuran_kode)
    c.drawCentredString(tengah, garis_kode, item["barcode"])

    # --- Barcode (mengisi ruang di antara baris 2 dan teks barcode) ---
    atas_barcode = garis2 - 3
    bawah_barcode = garis_kode + ukuran_kode + 2
    tinggi = min(atas_barcode - bawah_barcode, 18 * mm)

    barcode, _modul = _buat_barcode(item["barcode"], lebar_isi, tinggi)
    barcode.drawOn(
        c,
        tengah - barcode.width / 2,
        bawah_barcode + (atas_barcode - bawah_barcode - tinggi) / 2
    )


def _buat_pdf(daftar_item, kode_ukuran):
    """
    Susun PDF label. daftar_item sudah berisi satu entri per label yang
    akan dicetak (sudah dikalikan jumlah salinan).
    """
    ukuran = UKURAN_LABEL[kode_ukuran]
    w = ukuran["w"] * mm
    h = ukuran["h"] * mm
    grid = ukuran["grid"]

    buffer = BytesIO()

    if grid is None:
        c = canvas.Canvas(buffer, pagesize=(w, h))
        c.setTitle("Label Barcode YN Hijab")

        for item in daftar_item:
            _gambar_label(c, 0, 0, w, h, item)
            c.showPage()

    else:
        halaman_w, halaman_h = A4
        c = canvas.Canvas(buffer, pagesize=A4)
        c.setTitle("Label Barcode YN Hijab")

        per_halaman = grid["kolom"] * grid["baris"]

        for i, item in enumerate(daftar_item):
            posisi = i % per_halaman
            kolom = posisi % grid["kolom"]
            baris = posisi // grid["kolom"]

            x = (
                grid["margin_kiri"] * mm
                + kolom * (w + grid["jarak_x"] * mm)
            )
            y = (
                halaman_h
                - grid["margin_atas"] * mm
                - (baris + 1) * h
                - baris * grid["jarak_y"] * mm
            )

            _gambar_label(c, x, y, w, h, item)

            if posisi == per_halaman - 1 and i != len(daftar_item) - 1:
                c.showPage()

    c.save()
    buffer.seek(0)
    return buffer


def _pesan_error(pesan, status=400):
    return Response(pesan, status=status, mimetype="text/plain")


# =========================================================
# HALAMAN BARCODE
# =========================================================

@barcode_label_bp.route("/", strict_slashes=False)
def halaman_barcode():
    conn = get_db_connection()
    cursor = conn.cursor(dictionary=True)

    try:
        # Varian baru (Tambah Produk / Import Excel) lahir tanpa barcode;
        # lengkapi di sini. Idempotent, dan dikomit sebelum membaca ulang.
        _pastikan_barcode(cursor)
        conn.commit()

        data_varian = _ambil_varian_aktif(cursor)

        for v in data_varian:
            v["bisa_cetak"] = _barcode_valid(v["barcode"])

        total_varian = len(data_varian)
        siap = sum(1 for v in data_varian if v["bisa_cetak"])

        return render_template(
            "barcode_label.html",
            varian=data_varian,
            total_varian=total_varian,
            barcode_siap=siap,
            barcode_belum=total_varian - siap,
            ukuran_label=UKURAN_LABEL,
            ukuran_default=UKURAN_DEFAULT,
            maks_salinan=MAKS_SALINAN,
            error=None
        )

    except Exception as e:
        conn.rollback()
        print("ERROR HALAMAN BARCODE:", e)

        # Penyebab paling mungkin: migration belum dijalankan
        # (kolom varian_produk.barcode belum ada).
        return render_template(
            "barcode_label.html",
            varian=[],
            total_varian=0,
            barcode_siap=0,
            barcode_belum=0,
            ukuran_label=UKURAN_LABEL,
            ukuran_default=UKURAN_DEFAULT,
            maks_salinan=MAKS_SALINAN,
            error=(
                "Data barcode tidak dapat dimuat. Pastikan "
                "database/02_migration_barcode_opname.sql sudah dijalankan. "
                f"Detail: {e}"
            )
        ), 500

    finally:
        cursor.close()
        conn.close()


# =========================================================
# CETAK LABEL (PDF)
# =========================================================

@barcode_label_bp.route("/cetak", methods=["POST"])
def cetak_label():
    kode_ukuran = request.form.get("ukuran", UKURAN_DEFAULT)

    if kode_ukuran not in UKURAN_LABEL:
        return _pesan_error("Ukuran label tidak dikenal.")

    # Validasi id varian: harus angka bulat positif, tanpa duplikat.
    daftar_id = []
    sudah_ada = set()

    for teks in request.form.getlist("id_varian"):
        try:
            id_varian = int(teks)
        except (TypeError, ValueError):
            return _pesan_error("Data varian tidak valid.")

        if id_varian <= 0:
            return _pesan_error("Data varian tidak valid.")

        if id_varian not in sudah_ada:
            sudah_ada.add(id_varian)
            daftar_id.append(id_varian)

    if not daftar_id:
        return _pesan_error("Pilih minimal satu varian untuk dicetak.")

    try:
        salinan = int(request.form.get("salinan", 1))
    except (TypeError, ValueError):
        return _pesan_error("Jumlah salinan harus berupa angka.")

    if salinan < 1 or salinan > MAKS_SALINAN:
        return _pesan_error(
            f"Jumlah salinan harus antara 1 dan {MAKS_SALINAN}."
        )

    if len(daftar_id) * salinan > MAKS_TOTAL_LABEL:
        return _pesan_error(
            f"Terlalu banyak label sekaligus "
            f"(maksimal {MAKS_TOTAL_LABEL} label per cetak)."
        )

    conn = get_db_connection()
    cursor = conn.cursor(dictionary=True)

    try:
        _pastikan_barcode(cursor)
        conn.commit()

        data_varian = _ambil_varian_terpilih(cursor, daftar_id)

    except Exception as e:
        conn.rollback()
        print("ERROR CETAK LABEL:", e)
        return _pesan_error(f"Gagal mengambil data label: {e}", 500)

    finally:
        cursor.close()
        conn.close()

    if not data_varian:
        return _pesan_error("Varian yang dipilih tidak ditemukan.", 404)

    bermasalah = [
        f"{v['nama_produk']} ({v['nama_warna']})"
        for v in data_varian
        if not _barcode_valid(v["barcode"])
    ]

    if bermasalah:
        return _pesan_error(
            "Label tidak dicetak karena barcode berikut belum valid "
            "(periksa kode produknya): " + ", ".join(bermasalah)
        )

    terlalu_rapat = [
        f"{v['nama_produk']} ({v['nama_warna']}): {v['barcode']}"
        for v in data_varian
        if _terlalu_rapat(v["barcode"], kode_ukuran)
    ]

    if terlalu_rapat:
        return _pesan_error(
            "Label tidak dicetak: barcode berikut terlalu panjang untuk "
            "ukuran label ini sehingga sulit dibaca kamera HP. Pilih ukuran "
            "label yang lebih lebar atau pendekkan kode produk. "
            + "; ".join(terlalu_rapat)
        )

    daftar_cetak = [v for v in data_varian for _ in range(salinan)]

    pdf = _buat_pdf(daftar_cetak, kode_ukuran)

    return send_file(
        pdf,
        mimetype="application/pdf",
        as_attachment=False,
        download_name="label-barcode-yn-hijab.pdf"
    )


# =========================================================
# PRATINJAU BARCODE (SVG)
# =========================================================

@barcode_label_bp.route("/svg/<int:id_varian>")
def barcode_svg(id_varian):
    conn = get_db_connection()
    cursor = conn.cursor(dictionary=True)

    try:
        cursor.execute("""
            SELECT barcode
            FROM varian_produk
            WHERE id_varian = %s
        """, (id_varian,))

        data = cursor.fetchone()

    finally:
        cursor.close()
        conn.close()

    if not data or not _barcode_valid(data["barcode"]):
        return _pesan_error("Barcode tidak ditemukan.", 404)

    gambar = createBarcodeDrawing(
        "Code128",
        value=data["barcode"],
        barWidth=1.3,
        barHeight=48,
        humanReadable=False,
        quiet=True
    )

    svg = renderSVG.drawToString(gambar)

    return Response(svg, mimetype="image/svg+xml")