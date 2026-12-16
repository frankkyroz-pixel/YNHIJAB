TOMBOL_TOOLBAR = '''

            <div class="excel-actions">
                <button class="reset btn-template" type="button"
                    onclick="window.location.href='{{ url_for('stok_excel.template_stok_excel') }}'">
                    ⬇ Template Excel
                </button>
                <button class="reset btn-export" type="button"
                    onclick="window.location.href='{{ url_for('stok_excel.export_stok_excel') }}'">
                    ⬇ Export Excel
                </button>
                <button class="reset btn-import" type="button" id="btnBukaImport">
                    ⬆ Import Excel
                </button>
            </div>'''

MODAL_HTML = '''

    <!-- MODAL IMPORT EXCEL -->
    <div class="excel-modal" id="importModal">
        <div class="excel-modal-box">

            <div id="importForm">
                <h3>Import Stok dari Excel</h3>
                <p class="excel-info">
                    Bisa langsung pakai file export BoxHero atau template.
                    Kategori dan warna yang belum ada dibuat otomatis.
                    Varian yang sudah ada dilewati (stoknya tidak diubah).
                </p>

                <label for="importRak">Rak / lokasi stok</label>
                <select id="importRak">
                    <option value="">Pilih rak</option>
                    {% for r in rak %}
                    <option value="{{ r.id_rak }}">{{ r.kode_rak }} - {{ r.nama_rak }}</option>
                    {% endfor %}
                </select>

                <label for="importFile">File Excel (.xlsx)</label>
                <input type="file" id="importFile" accept=".xlsx">

                <p class="excel-error" id="importError" hidden></p>

                <div class="excel-modal-actions">
                    <button type="button" class="excel-batal" id="btnBatalImport">Batal</button>
                    <button type="button" class="excel-jalan" id="btnJalankanImport">Import</button>
                </div>
            </div>

            <div id="importHasil" hidden>
                <h3 id="hasilJudul">Hasil Import</h3>
                <p id="hasilPesan"></p>

                <div class="excel-blok" id="hasilKategori" hidden>
                    <strong>Kategori baru dibuat:</strong>
                    <ul id="hasilKategoriList"></ul>
                </div>

                <div class="excel-blok" id="hasilGagal" hidden>
                    <strong>Baris dilewati:</strong>
                    <ul id="hasilGagalList"></ul>
                    <small id="hasilGagalCatatan"></small>
                </div>

                <div class="excel-blok" id="hasilPeringatan" hidden>
                    <strong>Perlu dicek:</strong>
                    <ul id="hasilPeringatanList"></ul>
                </div>

                <div class="excel-modal-actions">
                    <button type="button" class="excel-jalan" id="btnTutupHasil">Tutup</button>
                </div>
            </div>

        </div>
    </div>
'''

JS_IMPORT = '''
    <script>
    /* ===== IMPORT EXCEL ===== */
    (function () {

        const modal = document.getElementById("importModal");
        const formView = document.getElementById("importForm");
        const hasilView = document.getElementById("importHasil");
        const fileInput = document.getElementById("importFile");
        const rakSelect = document.getElementById("importRak");
        const errorEl = document.getElementById("importError");
        const btnJalan = document.getElementById("btnJalankanImport");

        let muatUlang = false;

        function tampilkanDaftar(idBlok, idList, items, formatter) {

            const blok = document.getElementById(idBlok);
            const list = document.getElementById(idList);

            list.innerHTML = "";

            (items || []).forEach(function (item) {
                const li = document.createElement("li");
                li.textContent = formatter(item);      // textContent: aman dari XSS
                list.appendChild(li);
            });

            blok.hidden = !(items && items.length);

        }

        function tampilkanHasil(judul, data) {

            document.getElementById("hasilJudul").textContent = judul;
            document.getElementById("hasilPesan").textContent = data.pesan || "";

            tampilkanDaftar("hasilKategori", "hasilKategoriList",
                data.kategori_baru, function (k) { return k; });

            tampilkanDaftar("hasilGagal", "hasilGagalList",
                data.gagal, function (g) {
                    return "Baris " + g.baris + ": " + g.alasan;
                });

            document.getElementById("hasilGagalCatatan").textContent =
                data.gagal_terpotong ? "Hanya sebagian baris yang ditampilkan." : "";

            tampilkanDaftar("hasilPeringatan", "hasilPeringatanList",
                data.peringatan, function (g) {
                    return "Baris " + g.baris + ": " + g.alasan;
                });

            formView.hidden = true;
            hasilView.hidden = false;

        }

        function buka() {
            errorEl.hidden = true;
            fileInput.value = "";
            formView.hidden = false;
            hasilView.hidden = true;
            modal.classList.add("show");
        }

        function tutup() {
            modal.classList.remove("show");
            if (muatUlang) location.reload();   // tabel dirender server
        }

        function error(teks) {
            errorEl.textContent = teks;
            errorEl.hidden = false;
        }

        document.getElementById("btnBukaImport").addEventListener("click", buka);
        document.getElementById("btnBatalImport").addEventListener("click", tutup);
        document.getElementById("btnTutupHasil").addEventListener("click", tutup);

        btnJalan.addEventListener("click", async function () {

            errorEl.hidden = true;

            if (!rakSelect.value) { error("Pilih rak/lokasi dulu."); return; }
            if (!fileInput.files[0]) { error("Pilih file Excel dulu."); return; }

            const labelAwal = btnJalan.textContent;
            btnJalan.disabled = true;
            btnJalan.textContent = "Mengimpor...";

            try {

                const fd = new FormData();
                fd.append("file_excel", fileInput.files[0]);
                fd.append("id_rak", rakSelect.value);

                const res = await fetch(
                    "{{ url_for('stok_excel.import_stok_excel') }}",
                    { method: "POST", body: fd }
                );

                let data = null;
                try { data = await res.json(); } catch (e) {}

                if (!data) {
                    error("Respons server tidak valid (kode " + res.status + ").");
                } else if (!data.ok) {
                    error(data.pesan);
                } else {
                    muatUlang = data.jumlah_varian > 0;
                    tampilkanHasil(
                        muatUlang ? "Import selesai" : "Tidak ada yang diimpor",
                        data
                    );
                }

            } catch (e) {
                error("Tidak dapat menghubungi server.");
            } finally {
                btnJalan.disabled = false;
                btnJalan.textContent = labelAwal;
            }

        });

    })();
    </script>
'''

CSS_EXCEL = '''

/* =========================================================
   IMPORT / EXPORT EXCEL
   ========================================================= */

.toolbar .excel-actions { display: flex; gap: 8px; }

.toolbar .excel-actions .reset { white-space: nowrap; color: #FFFFFF; }

.excel-actions .btn-export   { --btn-color: #668B78; --btn-color-hover: #557766; }
.excel-actions .btn-import   { --btn-color: #7296C5; --btn-color-hover: #5E83B3; }
.excel-actions .btn-template { --btn-color: #C49A65; --btn-color-hover: #AD8450; }

.excel-actions .btn-export,
.excel-actions .btn-import,
.excel-actions .btn-template {
    background: var(--btn-color);
    border-color: var(--btn-color);
    transition: background 0.2s ease, border-color 0.2s ease;
}

.excel-actions .btn-export:hover,
.excel-actions .btn-import:hover,
.excel-actions .btn-template:hover {
    background: var(--btn-color-hover);
    border-color: var(--btn-color-hover);
}

.excel-modal {
    position: fixed;
    inset: 0;
    z-index: 9999;
    display: none;
    align-items: center;
    justify-content: center;
    background: rgba(74, 51, 56, 0.45);
}

.excel-modal.show { display: flex; }

.excel-modal-box {
    width: 520px;
    max-width: calc(100% - 40px);
    max-height: 85vh;
    overflow-y: auto;
    padding: 28px;
    background: #ffffff;
    border-radius: 16px;
    box-shadow: 0 15px 40px rgba(74, 51, 56, 0.2);
}

.excel-modal-box h3 { margin-bottom: 8px; font-size: 20px; color: var(--text-primary); }

.excel-modal-box p { color: var(--text-secondary); font-size: 14px; line-height: 1.5; }

.excel-modal-box label {
    display: block;
    margin: 14px 0 6px;
    font-size: 13px;
    color: var(--text-secondary);
}

.excel-modal-box select,
.excel-modal-box input[type="file"] {
    width: 100%;
    padding: 8px 10px;
    border: 1px solid var(--border);
    border-radius: 6px;
    background: #ffffff;
    color: var(--text-primary);
    font-family: inherit;
    font-size: 14px;
}

.excel-modal-box select:focus,
.excel-modal-box input[type="file"]:focus {
    outline: none;
    border-color: var(--primary);
}

.excel-error {
    margin-top: 12px;
    padding: 8px 12px;
    border-radius: 6px;
    background: var(--danger-bg);
    color: var(--danger) !important;
    font-size: 13px !important;
}

.excel-blok {
    margin-top: 14px;
    padding: 10px 12px;
    border: 1px solid var(--border);
    border-radius: 8px;
    background: var(--surface);
    font-size: 13px;
    color: var(--text-primary);
}

.excel-blok ul {
    margin: 6px 0 0 18px;
    max-height: 160px;
    overflow-y: auto;
    color: var(--text-secondary);
    line-height: 1.5;
}

.excel-blok small { display: block; margin-top: 6px; color: var(--text-muted); }

.excel-modal-actions {
    display: flex;
    justify-content: flex-end;
    gap: 10px;
    margin-top: 22px;
}

.excel-modal-actions button {
    padding: 9px 22px;
    border: none;
    border-radius: 8px;
    cursor: pointer;
    font-family: inherit;
    font-size: 14px;
}

.excel-batal { background: var(--pink-light); color: var(--text-primary); }
.excel-batal:hover { background: var(--pink-soft); }

.excel-jalan { background: var(--primary); color: #ffffff; }
.excel-jalan:hover { background: var(--primary-dark); }
.excel-jalan:disabled { opacity: 0.6; cursor: wait; }

@media (max-width: 750px) {
    .toolbar .excel-actions { flex-direction: column; }
}
'''
