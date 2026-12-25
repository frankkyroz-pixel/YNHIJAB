"""Public, read-only catalog API for YN Hijab transaction frontend.

Uses the existing db_penjualan tables. This module deliberately does not
create orders or change stock; those operations require a separate shared
Order/Stock service so stock cannot be deducted twice.
"""
from flask import Blueprint, jsonify, request
from models.database import get_db_connection
from urllib.parse import quote
import os

public_api_bp = Blueprint("public_api", __name__, url_prefix="/api/v1")


def _frontend_category(category_name, product_name):
    """Map stock-app category + product type to the transaction UI categories."""
    category = (category_name or "").strip()
    name = (product_name or "").lower()
    if category.lower() in ("hijab", "aksesoris", "aksesori"):
        return "Aksesori" if category.lower() in ("aksesoris", "aksesori") else "Hijab"
    for label in ("Two Piece", "Abaya", "Ponco", "Travel"):
        if label.lower() in name:
            return label
    return category or "Lainnya"


def _image_url(filename):
    if not filename:
        return None
    value = str(filename).strip().replace("\\", "/")
    if value.startswith(("http://", "https://")):
        return value
    value = value.rsplit("/", 1)[-1]
    return request.host_url.rstrip("/") + "/static/img/produk/" + quote(value)


@public_api_bp.after_request
def add_cors_headers(response):
    allowed = {
        x.strip() for x in os.getenv(
            "YN_CORS_ORIGINS",
            "http://localhost:5500,http://127.0.0.1:5500,http://192.168.1.10:5500"
        ).split(",") if x.strip()
    }
    origin = request.headers.get("Origin")
    if origin and (origin in allowed or "*" in allowed):
        response.headers["Access-Control-Allow-Origin"] = origin
        response.headers["Vary"] = "Origin"
        response.headers["Access-Control-Allow-Methods"] = "GET, OPTIONS"
        response.headers["Access-Control-Allow-Headers"] = "Content-Type"
    return response


@public_api_bp.route("/health", methods=["GET", "OPTIONS"])
def api_health():
    if request.method == "OPTIONS":
        return ("", 204)
    return jsonify({"success": True, "service": "yn-hijab-api", "version": "v1"})


@public_api_bp.route("/catalog/products", methods=["GET", "OPTIONS"])
def catalog_products():
    if request.method == "OPTIONS":
        return ("", 204)

    conn = None
    cursor = None
    try:
        conn = get_db_connection()
        cursor = conn.cursor(dictionary=True)
        cursor.execute("""
            SELECT
                p.id_produk,
                p.kode_produk,
                p.nama_produk,
                p.harga_jual,
                p.gambar,
                p.status,
                k.nama_kategori,
                vp.id_varian,
                vp.barcode,
                w.nama_warna,
                COALESCE(sb.stok, 0) AS stok,
                COALESCE(sb.stok_minimum, 5) AS stok_minimum
            FROM produk p
            LEFT JOIN kategori k ON k.id_kategori = p.id_kategori
            LEFT JOIN varian_produk vp ON vp.id_produk = p.id_produk
            LEFT JOIN warna w ON w.id_warna = vp.id_warna
            LEFT JOIN stok_barang sb ON sb.id_varian = vp.id_varian
            WHERE p.status IS NULL
               OR TRIM(p.status) = ''
               OR LOWER(TRIM(p.status)) NOT IN ('non aktif', 'nonaktif')
            ORDER BY p.id_produk ASC, vp.id_varian ASC
        """)
        rows = cursor.fetchall()

        products = {}
        for row in rows:
            pid = int(row["id_produk"])
            if pid not in products:
                products[pid] = {
                    "id": pid,
                    "code": row.get("kode_produk"),
                    "name": row.get("nama_produk") or "",
                    "category": _frontend_category(row.get("nama_kategori"), row.get("nama_produk")),
                    "categoryName": row.get("nama_kategori") or "",
                    "price": float(row.get("harga_jual") or 0),
                    "image": _image_url(row.get("gambar")),
                    "active": str(row.get("status") or "Aktif").strip().lower() not in ("non aktif", "nonaktif"),
                    "stock": 0,
                    "colors": [],
                    "variants": []
                }
            product = products[pid]
            if row.get("id_varian") is not None:
                stock = int(row.get("stok") or 0)
                color = row.get("nama_warna") or "Tanpa warna"
                product["stock"] += stock
                if color not in product["colors"]:
                    product["colors"].append(color)
                product["variants"].append({
                    "id": int(row["id_varian"]),
                    "color": color,
                    "stock": stock,
                    "minStock": int(row.get("stok_minimum") or 5),
                    "barcode": row.get("barcode")
                })

        return jsonify({"success": True, "data": list(products.values()), "count": len(products)})
    except Exception:
        # Do not leak SQL, credentials, or customer data through a public endpoint.
        return jsonify({"success": False, "message": "Katalog belum dapat dimuat."}), 500
    finally:
        if cursor:
            cursor.close()
        if conn:
            conn.close()


@public_api_bp.route("/catalog/categories", methods=["GET", "OPTIONS"])
def catalog_categories():
    if request.method == "OPTIONS":
        return ("", 204)
    conn = None
    cursor = None
    try:
        conn = get_db_connection()
        cursor = conn.cursor(dictionary=True)
        cursor.execute("SELECT id_kategori, nama_kategori FROM kategori ORDER BY nama_kategori")
        rows = cursor.fetchall()
        return jsonify({"success": True, "data": rows})
    except Exception:
        return jsonify({"success": False, "message": "Kategori belum dapat dimuat."}), 500
    finally:
        if cursor:
            cursor.close()
        if conn:
            conn.close()
