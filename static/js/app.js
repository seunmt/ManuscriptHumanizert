(function () {
  function showTab(id) {
    document.querySelectorAll(".tab-panel").forEach(function (el) {
      el.classList.toggle("active", el.id === "tab-" + id);
    });
    document.querySelectorAll(".nav a[data-tab]").forEach(function (a) {
      a.classList.toggle("active", a.getAttribute("data-tab") === id);
    });
    try { localStorage.setItem("mh_tab", id); } catch (e) {}
    // update hash without jump
    if (history.replaceState) history.replaceState(null, "", "#" + id);
  }

  document.querySelectorAll(".nav a[data-tab]").forEach(function (a) {
    a.addEventListener("click", function (e) {
      e.preventDefault();
      showTab(a.getAttribute("data-tab"));
    });
  });

  var initial = (location.hash || "").replace("#", "") || localStorage.getItem("mh_tab") || "home";
  if (document.getElementById("tab-" + initial)) showTab(initial);
  else showTab("home");
})();
