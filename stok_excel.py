"""
Import / Export Excel untuk halaman STOK.

Letakkan file ini sejajar dengan app.py (sama seperti produk_excel.py),
lalu daftarkan di app.py:

    from stok_excel import stok_excel_bp
    app.register_blueprint(stok_excel_bp)

Route:
    POST /stok/import-excel    -> import (JSON)
    GET  /stok/export-excel    -> download stok saat ini
    GET  /stok/template-excel  -> download template kosong

Import membaca file export BoxHero apa adanya (SKU, Nama, Barcode,
Harga Beli, Harga Jual, Kategori, Merek, Kuantitas) maupun template
sendiri (Kategori, Warna, Harga Jual, Stok Awal, Barcode, Rak).
Kategori dan warna yang belum ada dibuat otomatis.
"""

import re
from collections import defaultdict
from datetime import datetime
from io import BytesIO

from flask import Blueprint, jsonify, request, send_file
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from models.database import get_db_connection


stok_excel_bp = Blueprint("stok_excel", __name__)


MAKS_UKURAN_BYTE = 5 * 1024 * 1024
MAKS_BARIS = 5000
MAKS_GAGAL_DITAMPILKAN = 60
STOK_MINIMUM_DEFAULT = 5
STOK_CURIGA = 100          # stok sebesar ini diberi peringatan, tetap diimpor

# Nama kolom yang dikenali (huruf kecil, teks dalam kurung dibuang).
# Urutan di dalam list = prioritas kalau dua kolom cocok sekaligus.
ALIAS_KOLOM = {
    "kategori": ["kategori"],
    "produk":   ["nama produk", "produk"],
    "warna":    ["warna", "nama warna", "nama"],
    "harga":    ["harga jual", "harga"],
    "stok":     ["stok awal", "kuantitas", "stok", "qty", "jumlah"],
    "barcode":  ["barcode"],
    "rak":      ["rak", "kode rak"],
}

WAJIB = ["kategori", "warna", "harga", "stok"]


# =========================================================
# BANTUAN PARSING (tanpa database)
# =========================================================

def _rapikan(teks):
    return re.sub(r"\s+", " ", str(teks)).strip()


def _nama_header(nilai):
    if nilai is None:
        return ""
    teks = re.sub(r"\(.*?\)", "", str(nilai))
    return _rapikan(teks).lower()


def _angka_bulat(nilai):
    """Angka bulat dari sel Excel. Mengembalikan None kalau tidak valid."""
    if nilai is None or isinstance(nilai, bool):
        return None

    if isinstance(nilai, (int, float)):
        if nilai != int(nilai):
            return None
        return int(nilai)

    teks = str(nilai).strip()
    if not teks:
        return None

    negatif = teks.startswith("-")
    digit = re.sub(r"[^\d]", "", teks)
    if not digit:
        return None

    return -int(digit) if negatif else int(digit)


def _barcode_bersih(nilai):
    if nilai is None or isinstance(nilai, bool):
        return None

    if isinstance(nilai, float):
        if nilai != int(nilai):
            return None
        nilai = int(nilai)

    teks = re.sub(r"\s+", "", str(nilai))
    if not teks or len(teks) > 100:
        return None
    return teks


def _bersihkan_warna(nama, kategori):
    """
    'SOFTLITE BLACK' di kategori 'Mukena Softlite Polos' -> 'Black'.
    Kata di depan nama yang sama dengan kata di nama kategori dibuang,
    asalkan masih ada sisa kata.
    """
    kata = nama.split()
    kata_kategori = {k.lower() for k in kategori.split()}

    while len(kata) > 1 and kata[0].lower() in kata_kategori:
        kata.pop(0)

    return " ".join(kata).title()


def _cari_kolom(header):
    """header: list nama kolom (sudah dinormalkan). -> {kunci: indeks}"""
    posisi = {}
    for kunci, daftar in ALIAS_KOLOM.items():
        for nama in daftar:
            if nama in header:
                posisi[kunci] = header.index(nama)
                break
    return posisi


def baca_excel(data_byte):
    """
    Baca file .xlsx -> (baris_valid, gagal, peringatan).
    baris_valid: list dict {baris, kategori, produk, warna, harga, stok, barcode, rak}
    gagal / peringatan: list {baris, alasan}
    Melempar ValueError kalau file/kolomnya tidak bisa dipakai.
    """
    try:
        wb = load_workbook(BytesIO(data_byte), data_only=True)
    except Exception:
        raise ValueError("File tidak bisa dibaca. Pastikan formatnya .xlsx.")

    ws = wb.worksheets[0]
    semua = list(ws.iter_rows(values_only=True))

    if not semua:
        raise ValueError("File Excel kosong.")

    if len(semua) - 1 > MAKS_BARIS:
        raise ValueError(f"Terlalu banyak baris (maksimal {MAKS_BARIS}).")

    header = [_nama_header(c) for c in semua[0]]
    posisi = _cari_kolom(header)

    kurang = [k for k in WAJIB if k not in posisi]
    if kurang:
        label = {"kategori": "Kategori", "warna": "Warna / Nama",
                 "harga": "Harga Jual", "stok": "Stok Awal / Kuantitas"}
        raise ValueError(
            "Kolom wajib tidak ditemukan: "
            + ", ".join(label[k] for k in kurang) + "."
        )

    # Hanya kolom "Nama" (format BoxHero) yang membawa awalan nama lini,
    # misal "SOFTLITE BLACK". Kolom "Warna" sudah berisi warna saja.
    bersihkan_awalan = header[posisi["warna"]] == "nama"

    def ambil(baris, kunci):
        i = posisi.get(kunci)
        if i is None or i >= len(baris):
            return None
        return baris[i]

    valid, gagal, peringatan = [], [], []

    for nomor, baris in enumerate(semua[1:], start=2):

        if not any(c not in (None, "") for c in baris):
            continue                                   # baris kosong

        kategori = _rapikan(ambil(baris, "kategori") or "").title()
        nama_mentah = _rapikan(ambil(baris, "warna") or "")

        if not kategori:
            gagal.append({"baris": nomor, "alasan": "Kategori kosong."})
            continue
        if len(kategori) > 50:
            gagal.append({"baris": nomor,
                          "alasan": "Nama kategori lebih dari 50 huruf."})
            continue
        if not nama_mentah:
            gagal.append({"baris": nomor, "alasan": "Nama / warna kosong."})
            continue

        if re.fullmatch(r"column\d*", nama_mentah, flags=re.I):
            gagal.append({"baris": nomor,
                          "alasan": f"Nama warna \"{nama_mentah}\" sepertinya "
                                    f"sisa header Excel. Isi nama warna yang benar."})
            continue

        if bersihkan_awalan:
            warna = _bersihkan_warna(nama_mentah, kategori)
        else:
            warna = nama_mentah.title()
        if len(warna) > 70:
            gagal.append({"baris": nomor,
                          "alasan": "Nama warna lebih dari 70 huruf."})
            continue

        harga = _angka_bulat(ambil(baris, "harga"))
        if harga is None or harga <= 0:
            gagal.append({"baris": nomor,
                          "alasan": "Harga jual kosong atau tidak valid."})
            continue

        stok = _angka_bulat(ambil(baris, "stok"))
        if stok is None or stok < 0:
            gagal.append({"baris": nomor,
                          "alasan": "Stok kosong, minus, atau bukan bilangan bulat."})
            continue

        produk = _rapikan(ambil(baris, "produk") or "")
        if len(produk) > 100:
            gagal.append({"baris": nomor,
                          "alasan": "Nama produk lebih dari 100 huruf."})
            continue

        if "mukena" in nama_mentah.lower():
            peringatan.append({
                "baris": nomor,
                "alasan": f"Nama \"{nama_mentah}\" mengandung kata mukena, "
                          f"terbaca sebagai warna \"{warna}\". Cek kategori "
                          f"dan nama di Excel."
            })

        if stok >= STOK_CURIGA:
            peringatan.append({
                "baris": nomor,
                "alasan": f"Stok {stok} jauh lebih besar dari biasanya. "
                          f"Cek apakah angka ini benar."
            })

        valid.append({
            "baris": nomor,
            "kategori": kategori,
            "produk": produk,
            "warna": warna,
            "harga": harga,
            "stok": stok,
            "barcode": _barcode_bersih(ambil(baris, "barcode")),
            "rak": _rapikan(ambil(baris, "rak") or ""),
        })

    return valid, gagal, peringatan


# =========================================================
# IMPORT
# =========================================================

def _potong(daftar):
    return daftar[:MAKS_GAGAL_DITAMPILKAN], len(daftar) > MAKS_GAGAL_DITAMPILKAN


@stok_excel_bp.route("/stok/import-excel", methods=["POST"])
def import_stok_excel():

    berkas = request.files.get("file_excel")

    if not berkas or not berkas.filename:
        return jsonify(ok=False, pesan="Pilih file Excel dulu."), 400

    if not berkas.filename.lower().endswith(".xlsx"):
        return jsonify(ok=False, pesan="File harus berformat .xlsx."), 400

    data_byte = berkas.read(MAKS_UKURAN_BYTE + 1)

    if len(data_byte) > MAKS_UKURAN_BYTE:
        return jsonify(ok=False, pesan="Ukuran file maksimal 5 MB."), 400

    id_rak_default = request.form.get("id_rak", type=int)

    try:
        valid, gagal, peringatan = baca_excel(data_byte)
    except ValueError as e:
        return jsonify(ok=False, pesan=str(e)), 400

    if not valid:
        daftar, terpotong = _potong(gagal)
        return jsonify(
            ok=True, jumlah_produk=0, jumlah_varian=0,
            pesan="Tidak ada baris yang bisa diimpor.",
            gagal=daftar, gagal_terpotong=terpotong,
            peringatan=[], kategori_baru=[], warna_baru=[]
        )

    conn = get_db_connection()
    cur = conn.cursor()

    try:
        # ---------- data acuan ----------
        cur.execute("SELECT id_rak, kode_rak FROM rak ORDER BY kode_rak, id_rak")
        rak_data = cur.fetchall()

        if not rak_data:
            conn.rollback()
            return jsonify(ok=False, pesan="Belum ada data rak di sistem."), 400

        rak_id_valid = {r[0] for r in rak_data}
        rak_by_kode = {str(r[1]).upper(): r[0] for r in rak_data}

        # Tanpa data rak di Excel, stok ditaruh di rak pertama (A01).
        if id_rak_default is None:
            id_rak_default = rak_data[0][0]
        elif id_rak_default not in rak_id_valid:
            conn.rollback()
            return jsonify(ok=False, pesan="Rak yang dipilih tidak ada."), 400

        kode_rak_default = next(
            str(r[1]) for r in rak_data if r[0] == id_rak_default
        )
        pakai_rak_default = 0

        cur.execute("SELECT id_kategori, nama_kategori FROM kategori")
        kategori_id = {str(r[1]).lower(): r[0] for r in cur.fetchall()}

        cur.execute("SELECT id_warna, nama_warna FROM warna")
        warna_id = {str(r[1]).lower(): r[0] for r in cur.fetchall()}

        cur.execute("SELECT barcode FROM varian_produk WHERE barcode IS NOT NULL")
        barcode_terpakai = {str(r[0]) for r in cur.fetchall()}

        cur.execute("""
            SELECT COALESCE(MAX(CAST(SUBSTRING(kode_produk, 3) AS UNSIGNED)), 0)
            FROM produk
            WHERE kode_produk REGEXP '^PR[0-9]+$'
        """)
        nomor_produk = int(cur.fetchone()[0] or 0)

        # "Royal Signature" digabung ke "Mukena Royal Signature" kalau yang
        # terakhir sudah ada (di sistem atau di file ini).
        dikenal = set(kategori_id) | {r["kategori"].lower() for r in valid}
        for r in valid:
            kecil = r["kategori"].lower()
            if not kecil.startswith("mukena ") and ("mukena " + kecil) in dikenal:
                baru = "Mukena " + r["kategori"]
                peringatan.append({
                    "baris": r["baris"],
                    "alasan": f"Kategori \"{r['kategori']}\" digabung ke "
                              f"\"{baru}\"."
                })
                r["kategori"] = baru

        # Satu kategori dengan beberapa harga -> dipecah jadi beberapa
        # produk supaya harga tiap produk tetap tepat.
        # Harga yang paling banyak dipakai tetap memakai nama polos.
        hitung_harga = defaultdict(lambda: defaultdict(int))
        for r in valid:
            if not r["produk"]:
                hitung_harga[r["kategori"].lower()][r["harga"]] += 1

        harga_utama = {
            kat: max(hitung.items(), key=lambda x: x[1])[0]
            for kat, hitung in hitung_harga.items()
        }

        produk_id = {}            # (nama_produk lower, id_kategori, harga) -> id
        sudah_di_file = set()     # (id_produk, id_warna) yang dibuat run ini

        kategori_baru, warna_baru = [], []
        produk_baru = 0
        varian_baru = 0
        total_stok = 0
        dilewati = []
        sudah_ada = 0

        for r in valid:

            # ---- kategori ----
            kunci_kat = r["kategori"].lower()
            if kunci_kat not in kategori_id:
                cur.execute(
                    "INSERT INTO kategori (nama_kategori) VALUES (%s)",
                    (r["kategori"],)
                )
                kategori_id[kunci_kat] = cur.lastrowid
                kategori_baru.append(r["kategori"])
            id_kategori = kategori_id[kunci_kat]

            # ---- produk ----
            nama_produk = r["produk"] or r["kategori"]
            if (not r["produk"]
                    and len(hitung_harga[kunci_kat]) > 1
                    and r["harga"] != harga_utama[kunci_kat]):
                harga_teks = f"{r['harga']:,}".replace(",", ".")
                nama_produk = f"{r['kategori']} (Rp {harga_teks})"

            kunci_produk = (nama_produk.lower(), id_kategori, r["harga"])

            if kunci_produk not in produk_id:
                cur.execute("""
                    SELECT id_produk FROM produk
                    WHERE id_kategori = %s
                      AND nama_produk = %s
                      AND harga_jual = %s
                      AND status = 'Aktif'
                    LIMIT 1
                """, (id_kategori, nama_produk, r["harga"]))
                ada = cur.fetchone()

                if ada:
                    produk_id[kunci_produk] = ada[0]
                else:
                    nomor_produk += 1
                    cur.execute("""
                        INSERT INTO produk
                        (id_kategori, kode_produk, nama_produk,
                         harga_jual, gambar, status)
                        VALUES (%s, %s, %s, %s, NULL, 'Aktif')
                    """, (id_kategori, f"PR{nomor_produk:03d}",
                          nama_produk, r["harga"]))
                    produk_id[kunci_produk] = cur.lastrowid
                    produk_baru += 1

            id_produk = produk_id[kunci_produk]

            # ---- warna ----
            kunci_warna = r["warna"].lower()
            if kunci_warna not in warna_id:
                cur.execute(
                    "INSERT INTO warna (nama_warna) VALUES (%s)",
                    (r["warna"],)
                )
                warna_id[kunci_warna] = cur.lastrowid
                warna_baru.append(r["warna"])
            id_warna = warna_id[kunci_warna]

            # ---- varian: sudah ada -> lewati ----
            cur.execute("""
                SELECT id_varian FROM varian_produk
                WHERE id_produk = %s AND id_warna = %s
                LIMIT 1
            """, (id_produk, id_warna))

            if cur.fetchone():
                if (id_produk, id_warna) in sudah_di_file:
                    dilewati.append({
                        "baris": r["baris"],
                        "alasan": f"Warna {r['warna']} di {nama_produk} dobel "
                                  f"di file ini. Baris ini dilewati."
                    })
                else:
                    sudah_ada += 1
                continue

            # ---- barcode ----
            barcode = r["barcode"]
            if barcode and barcode in barcode_terpakai:
                peringatan.append({
                    "baris": r["baris"],
                    "alasan": f"Barcode {barcode} sudah dipakai varian lain, "
                              f"barcode baris ini dikosongkan."
                })
                barcode = None
            if barcode:
                barcode_terpakai.add(barcode)

            # ---- rak ----
            id_rak = id_rak_default
            if not r["rak"]:
                pakai_rak_default += 1
            if r["rak"]:
                id_rak_baris = rak_by_kode.get(r["rak"].upper())
                if id_rak_baris:
                    id_rak = id_rak_baris
                else:
                    peringatan.append({
                        "baris": r["baris"],
                        "alasan": f"Rak {r['rak']} tidak ada, dipakai rak "
                                  f"yang dipilih."
                    })

            # ---- simpan varian + stok ----
            cur.execute("""
                INSERT INTO varian_produk (id_produk, id_warna, barcode)
                VALUES (%s, %s, %s)
            """, (id_produk, id_warna, barcode))
            id_varian = cur.lastrowid

            cur.execute("""
                INSERT INTO stok_barang
                (id_varian, id_rak, stok, stok_minimum)
                VALUES (%s, %s, %s, %s)
            """, (id_varian, id_rak, r["stok"], STOK_MINIMUM_DEFAULT))

            sudah_di_file.add((id_produk, id_warna))
            varian_baru += 1
            total_stok += r["stok"]

        conn.commit()

    except Exception as e:
        conn.rollback()
        print("ERROR IMPORT STOK EXCEL:", e)
        return jsonify(
            ok=False,
            pesan=f"Import dibatalkan, tidak ada data yang tersimpan. ({e})"
        ), 500

    finally:
        cur.close()
        conn.close()

    semua_gagal = sorted(gagal + dilewati, key=lambda x: x["baris"])
    daftar_gagal, gagal_terpotong = _potong(semua_gagal)
    daftar_peringatan = sorted(peringatan, key=lambda x: x["baris"])[:MAKS_GAGAL_DITAMPILKAN]

    pesan = (
        f"{varian_baru} varian masuk ke {produk_baru} produk baru "
        f"(total stok {total_stok})."
    )
    if varian_baru == 0:
        pesan = "Tidak ada data baru yang diimpor."
    if pakai_rak_default:
        pesan += (f" {pakai_rak_default} varian ditaruh di rak "
                  f"{kode_rak_default} karena Excel tidak punya data rak.")
    if sudah_ada:
        pesan += f" {sudah_ada} varian sudah ada di sistem, stoknya tidak diubah."

    return jsonify(
        ok=True,
        pesan=pesan,
        jumlah_produk=produk_baru,
        jumlah_varian=varian_baru,
        kategori_baru=kategori_baru,
        warna_baru=warna_baru,
        gagal=daftar_gagal,
        gagal_terpotong=gagal_terpotong,
        peringatan=daftar_peringatan
    )


# =========================================================
# EXPORT & TEMPLATE
# =========================================================

def _aman(nilai):
    """Cegah sel dibaca Excel sebagai rumus."""
    if isinstance(nilai, str) and nilai[:1] in ("=", "+", "-", "@"):
        return "'" + nilai
    return nilai


def _kirim_workbook(wb, nama_file):
    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)
    return send_file(
        buf,
        as_attachment=True,
        download_name=nama_file,
        mimetype="application/vnd.openxmlformats-officedocument."
                 "spreadsheetml.sheet"
    )


def _gaya_header(ws, lebar):
    isi = PatternFill("solid", fgColor="D58A94")
    for sel in ws[1]:
        sel.font = Font(bold=True, color="FFFFFF")
        sel.fill = isi
        sel.alignment = Alignment(vertical="center")
    for i, w in enumerate(lebar, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"


@stok_excel_bp.route("/stok/export-excel")
def export_stok_excel():

    conn = get_db_connection()
    cur = conn.cursor()

    try:
        cur.execute("""
            SELECT p.kode_produk, p.nama_produk, k.nama_kategori,
                   w.nama_warna, vp.barcode, p.harga_jual,
                   r.kode_rak, sb.stok, sb.stok_minimum
            FROM stok_barang sb
            JOIN varian_produk vp ON sb.id_varian = vp.id_varian
            JOIN produk p ON vp.id_produk = p.id_produk
            JOIN warna w ON vp.id_warna = w.id_warna
            LEFT JOIN kategori k ON p.id_kategori = k.id_kategori
            LEFT JOIN rak r ON sb.id_rak = r.id_rak
            WHERE p.status = 'Aktif'
            ORDER BY k.nama_kategori, p.nama_produk, w.nama_warna
        """)
        baris = cur.fetchall()
    finally:
        cur.close()
        conn.close()

    wb = Workbook()
    ws = wb.active
    ws.title = "Stok"

    ws.append(["Kode Produk", "Nama Produk", "Kategori", "Warna", "Barcode",
               "Harga Jual", "Rak", "Stok", "Stok Minimum"])

    for b in baris:
        ws.append([
            _aman(b[0]), _aman(b[1]), _aman(b[2]), _aman(b[3]),
            _aman(b[4]), int(b[5] or 0), _aman(b[6]),
            int(b[7] or 0), int(b[8] or 0)
        ])

    _gaya_header(ws, [14, 30, 28, 22, 18, 12, 8, 8, 14])

    for sel in ws["F"][1:]:
        sel.number_format = "#,##0"

    return _kirim_workbook(
        wb, "stok_yn_hijab_" + datetime.now().strftime("%Y%m%d_%H%M") + ".xlsx"
    )


@stok_excel_bp.route("/stok/template-excel")
def template_stok_excel():

    wb = Workbook()
    ws = wb.active
    ws.title = "Import Stok"

    ws.append(["Kategori", "Warna", "Harga Jual", "Stok Awal", "Barcode", "Rak"])
    _gaya_header(ws, [28, 22, 14, 12, 18, 8])

    info = wb.create_sheet("Petunjuk")
    for teks in [
        "Isi mulai baris 2 di sheet 'Import Stok'. Jangan ubah nama kolom di baris 1.",
        "Kategori: dibuat otomatis kalau belum ada.",
        "Warna: dibuat otomatis kalau belum ada.",
        "Harga Jual dan Stok Awal: angka bulat. Stok tidak boleh minus.",
        "Barcode dan Rak (kode rak, misal A01) boleh dikosongkan. Rak kosong = rak pertama (A01).",
        "File export BoxHero (SKU, Nama, Barcode, Harga Jual, Kategori, Kuantitas) juga bisa langsung diimpor tanpa template ini.",
        "Varian yang sudah ada (produk + warna sama) dilewati, stoknya tidak diubah.",
    ]:
        info.append([teks])
    info.column_dimensions["A"].width = 110

    return _kirim_workbook(wb, "template_import_stok.xlsx")