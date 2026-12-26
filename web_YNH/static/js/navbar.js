const ynhLinks = document.querySelectorAll(".ynh-link");

ynhLinks.forEach((link) => {
  link.addEventListener("click", () => {
    ynhLinks.forEach((item) => item.classList.remove("is-active"));
    link.classList.add("is-active");
  });
});
