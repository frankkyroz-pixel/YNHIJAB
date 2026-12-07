
USE db_penjualan;

-- Tambahkan kolom barcode jika belum tersedia
SET @kolom_ada = (
    SELECT COUNT(*)
    FROM INFORMATION_SCHEMA.COLUMNS
    WHERE TABLE_SCHEMA = DATABASE()
      AND TABLE_NAME = 'varian_produk'
      AND COLUMN_NAME = 'barcode'
);

SET @sql = IF(
    @kolom_ada = 0,
    'ALTER TABLE varian_produk ADD COLUMN barcode VARCHAR(100) NULL',
    'SELECT "Kolom barcode sudah tersedia" AS pesan'
);

PREPARE stmt FROM @sql;
EXECUTE stmt;
DEALLOCATE PREPARE stmt;
