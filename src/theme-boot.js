// Aplica o tema antes de a página aparecer (evita um "flash" de cor errada)
(function () {
  var s = {};
  try { s = JSON.parse(localStorage.getItem("nook.settings") || "{}"); } catch (e) {}
  var r = document.documentElement, mode = s.theme || "auto";
  var dark = mode === "dark" || (mode === "auto" && window.matchMedia("(prefers-color-scheme: dark)").matches);
  r.dataset.theme = dark ? "dark" : "light";
  if (s.accent) r.style.setProperty("--accent", s.accent);
  if (s.fontSize) r.style.setProperty("--fs", s.fontSize + "px");
  if (s.density) r.dataset.density = s.density;
})();
