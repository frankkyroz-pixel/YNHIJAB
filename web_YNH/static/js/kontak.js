const form = document.querySelector(".ynh-form");

form.addEventListener("submit", (event) => {
  event.preventDefault();
  const nama = document.getElementById("nama").value.trim();
  const pesan = document.getElementById("pesan").value.trim();
  const teks = `Halo YN Hijab Fashion, saya ${nama}. ${pesan}`;
  window.open(`https://wa.me/${form.dataset.wa}?text=${encodeURIComponent(teks)}`, "_blank", "noopener");
});
