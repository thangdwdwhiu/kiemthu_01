// CineExcel front-end interactions. Vanilla JS only: no CDN, works offline.
(function () {
  "use strict";

  // Mobile navigation toggle.
  var navToggle = document.querySelector("[data-nav-toggle]");
  var navMenu = document.querySelector("[data-nav-menu]");
  if (navToggle && navMenu) {
    navToggle.addEventListener("click", function () {
      var isOpen = navMenu.classList.toggle("is-open");
      navToggle.setAttribute("aria-expanded", String(isOpen));
    });
  }

  // Reveal-on-scroll animation for cards and panels.
  var revealItems = document.querySelectorAll(".reveal:not(.is-visible)");
  if ("IntersectionObserver" in window && revealItems.length) {
    var observer = new IntersectionObserver(
      function (entries) {
        entries.forEach(function (entry) {
          if (entry.isIntersecting) {
            entry.target.classList.add("is-visible");
            observer.unobserve(entry.target);
          }
        });
      },
      { threshold: 0.12, rootMargin: "0px 0px -30px 0px" }
    );
    revealItems.forEach(function (item) { observer.observe(item); });
  } else {
    revealItems.forEach(function (item) { item.classList.add("is-visible"); });
  }

  // Poster fallback: a missing/broken image never breaks the layout.
  document.querySelectorAll("img[data-poster]").forEach(function (img) {
    img.addEventListener("error", function handleError() {
      var fallback = img.getAttribute("data-fallback");
      if (fallback && img.src.indexOf(fallback) === -1) {
        img.src = fallback;
      } else {
        img.removeEventListener("error", handleError);
      }
    });
  });

  // Show/hide password buttons on login/register forms.
  document.querySelectorAll("[data-password-toggle]").forEach(function (button) {
    button.addEventListener("click", function () {
      var wrap = button.closest(".password-wrap");
      var input = wrap ? wrap.querySelector("[data-password-input]") : null;
      if (!input) return;
      var showing = input.type === "text";
      input.type = showing ? "password" : "text";
      button.textContent = showing ? "Hiện" : "Ẩn";
      input.focus();
    });
  });

  // Auto-submit genre/sort selects on the movie list page.
  document.querySelectorAll("[data-auto-submit]").forEach(function (select) {
    select.addEventListener("change", function () {
      if (select.form) select.form.submit();
    });
  });

  // Confirm before destructive actions (admin delete).
  document.querySelectorAll("form[data-confirm]").forEach(function (form) {
    form.addEventListener("submit", function (event) {
      if (!window.confirm(form.getAttribute("data-confirm"))) {
        event.preventDefault();
      }
    });
  });

  // Live character counter for the review comment box.
  var commentBox = document.querySelector("[data-char-count]");
  var counter = document.querySelector("[data-char-count-output]");
  if (commentBox && counter) {
    var updateCounter = function () { counter.textContent = String(commentBox.value.length); };
    commentBox.addEventListener("input", updateCounter);
    updateCounter();
  }
})();
