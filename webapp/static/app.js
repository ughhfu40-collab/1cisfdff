// Небольшие улучшения интерфейса. Без скриптов всё тоже работает.
document.addEventListener("DOMContentLoaded", function () {
  // Показать / скрыть пароль
  document.querySelectorAll(".toggle-password").forEach(function (btn) {
    btn.addEventListener("click", function () {
      var input = document.getElementById(btn.dataset.target);
      var show = input.type === "password";
      input.type = show ? "text" : "password";
      btn.textContent = show ? "Скрыть" : "Показать";
      btn.setAttribute("aria-pressed", show ? "true" : "false");
      btn.setAttribute("aria-label", show ? "Скрыть пароль" : "Показать пароль");
    });
  });

  // Требования к паролю видны до отправки формы
  var rules = {
    len: function (p) { return p.length >= 10; },
    letter: function (p) { return /\p{L}/u.test(p); },
    digit: function (p) { return /\d/.test(p); }
  };
  document.querySelectorAll("input[data-rules]").forEach(function (input) {
    var list = document.getElementById(input.dataset.rules);
    var update = function () {
      list.querySelectorAll("[data-rule]").forEach(function (li) {
        var ok = rules[li.dataset.rule](input.value);
        li.classList.toggle("ok", ok);
      });
      updateMatch();
    };
    ["input", "change"].forEach(function (ev) { input.addEventListener(ev, update); });
    update();
  });

  function updateMatch() {
    var second = document.querySelector("input[data-match]");
    var hint = document.getElementById("match-hint");
    if (!second || !hint) return;
    var first = document.getElementById(second.dataset.match);
    if (!second.value) { hint.textContent = ""; return; }
    hint.textContent = first.value === second.value ? "Пароли совпадают." : "Пароли пока не совпадают.";
    hint.classList.toggle("ok", first.value === second.value);
  }
  document.querySelectorAll("input[data-match]").forEach(function (input) {
    ["input", "change"].forEach(function (ev) { input.addEventListener(ev, updateMatch); });
  });

  // Имя выбранного файла
  document.querySelectorAll("input[type=file]").forEach(function (input) {
    input.addEventListener("change", function () {
      var p = document.querySelector('[data-file-for="' + input.id + '"]');
      if (p && input.files.length) {
        p.textContent = "Выбран файл: " + input.files[0].name;
      }
    });
  });

  // Защита от повторной отправки
  document.querySelectorAll("form[data-busy]").forEach(function (form) {
    form.addEventListener("submit", function (ev) {
      if (form.dataset.sent) { ev.preventDefault(); return; }
      form.dataset.sent = "1";
      var btn = form.querySelector("button[type=submit]");
      if (btn) {
        btn.textContent = form.dataset.busy;
        btn.setAttribute("aria-disabled", "true");
        btn.classList.add("busy");
      }
    });
  });
  // Если пользователь вернулся кнопкой «Назад», форма снова доступна
  window.addEventListener("pageshow", function () {
    document.querySelectorAll("form[data-busy]").forEach(function (form) {
      delete form.dataset.sent;
      var btn = form.querySelector("button[type=submit]");
      if (btn && btn.classList.contains("busy")) {
        btn.textContent = "Сверить"; btn.classList.remove("busy"); btn.removeAttribute("aria-disabled");
      }
    });
  });

  // Копирование кода восстановления
  document.querySelectorAll("[data-copy]").forEach(function (btn) {
    btn.addEventListener("click", function () {
      var text = document.getElementById(btn.dataset.copy).textContent;
      navigator.clipboard.writeText(text).then(function () { btn.textContent = "Скопировано"; });
    });
  });
});
