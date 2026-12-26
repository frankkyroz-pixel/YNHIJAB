// Isi nomor WhatsApp usaha dengan awalan 62, contoh: "628123456789"
const NOMOR_WA = "6289512472544";

const linkWa = (nama) => {
  const pesan = nama
    ? `Halo YN Hijab Fashion, saya mau tanya tentang ${nama}.`
    : "Halo YN Hijab Fashion, saya mau tanya koleksi mukena.";
  return `https://wa.me/${NOMOR_WA}?text=${encodeURIComponent(pesan)}`;
};

document.querySelector(".ynh-katalog .ynh-wa").href = linkWa("");

const tombolFilter = document.querySelectorAll("[data-filter]");
tombolFilter.forEach((tombol) => {
  tombol.addEventListener("click", () => {
    tombolFilter.forEach((t) => t.classList.toggle("ynh-btn-primary", t === tombol));
    const pilihan = tombol.dataset.filter;
    document.querySelectorAll(".ynh-card").forEach((kartu) => {
      kartu.hidden = pilihan !== "Semua" && kartu.dataset.kategori !== pilihan;
    });
  });
});

const dialog = document.querySelector(".ynh-dialog");
document.querySelectorAll(".ynh-detail").forEach((tombol) => {
  tombol.addEventListener("click", () => {
    const kartu = tombol.closest(".ynh-card");
    const nama = kartu.querySelector("h2").textContent;
    dialog.querySelector("h2").textContent = nama;
    dialog.querySelector(".ynh-card-foto").innerHTML = kartu.querySelector(".ynh-card-foto").innerHTML;
    dialog.querySelectorAll("[data-isi]").forEach((el) => {
      el.textContent = kartu.dataset[el.dataset.isi];
    });
    dialog.querySelector(".ynh-wa").href = linkWa(nama);
    dialog.showModal();
  });
});
dialog.querySelector(".ynh-tutup").addEventListener("click", () => dialog.close());
