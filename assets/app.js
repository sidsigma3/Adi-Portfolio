// K Aditya portfolio — shared client behavior.
(function () {
  var STORE = 'aditya:theme';
  function getStored() {
    try { return localStorage.getItem(STORE); } catch (_) { return null; }
  }
  function setStored(v) {
    try { localStorage.setItem(STORE, v); } catch (_) {}
  }
  function apply(theme) {
    document.documentElement.setAttribute('data-theme', theme);
  }
  // Init early to avoid flash.
  var initial = getStored() || 'light';
  apply(initial);

  document.addEventListener('DOMContentLoaded', function () {
    // Theme toggle.
    var btn = document.querySelector('[data-theme-toggle]');
    if (btn) {
      btn.addEventListener('click', function () {
        var cur = document.documentElement.getAttribute('data-theme') || 'light';
        var next = cur === 'dark' ? 'light' : 'dark';
        apply(next);
        setStored(next);
      });
    }

    // Mobile menu.
    var menuBtn = document.querySelector('[data-menu-toggle]');
    var nav = document.querySelector('.nav-links');
    if (menuBtn && nav) {
      menuBtn.addEventListener('click', function () {
        nav.classList.toggle('open');
      });
      nav.addEventListener('click', function (e) {
        if (e.target.tagName === 'A') nav.classList.remove('open');
      });
    }

    // Year stamp.
    document.querySelectorAll('[data-year]').forEach(function (el) {
      el.textContent = new Date().getFullYear();
    });

    // Filter chips (work page).
    var chips = document.querySelectorAll('.choice[data-filter]');
    var items = document.querySelectorAll('[data-tag]');
    if (chips.length && items.length) {
      chips.forEach(function (chip) {
        chip.addEventListener('click', function () {
          var v = chip.getAttribute('data-filter');
          chips.forEach(function (c) { c.setAttribute('aria-pressed', c === chip ? 'true' : 'false'); });
          items.forEach(function (it) {
            var tags = (it.getAttribute('data-tag') || '').split(' ');
            var match = v === 'all' || tags.indexOf(v) !== -1;
            it.style.display = match ? '' : 'none';
          });
        });
      });
    }

    // Contact form interactive segments.
    var segs = document.querySelectorAll('[data-seg]');
    segs.forEach(function (grp) {
      var btns = grp.querySelectorAll('.choice');
      btns.forEach(function (b) {
        b.addEventListener('click', function () {
          btns.forEach(function (x) { x.setAttribute('aria-pressed', 'false'); });
          b.setAttribute('aria-pressed', 'true');
          var hidden = grp.parentElement.querySelector('input[type="hidden"]');
          if (hidden) hidden.value = b.dataset.value || b.textContent.trim();
        });
      });
    });

    // Contact form submission (no backend; show inline confirmation).
    var form = document.querySelector('[data-booking-form]');
    if (form) {
      form.addEventListener('submit', function (e) {
        e.preventDefault();
        var data = Object.fromEntries(new FormData(form).entries());
        var ok = data.name && data.email && data.shoot && data.message;
        var status = form.querySelector('[data-form-status]');
        if (!ok) {
          if (status) {
            status.textContent = 'Please fill name, email, shoot type, and a short message.';
            status.dataset.state = 'err';
          }
          return;
        }
        if (status) {
          status.innerHTML = 'Thank you, <strong>' + escapeHtml(data.name) + '</strong> — your enquiry is logged. I will reply within 48 hours from <span class="num">kaditya@studio.in</span>.';
          status.dataset.state = 'ok';
        }
        form.querySelector('button[type="submit"]').disabled = true;
      });
    }

    // Counter animation for stat numerals on visible.
    var stats = document.querySelectorAll('[data-count]');
    if (stats.length && 'IntersectionObserver' in window) {
      var io = new IntersectionObserver(function (entries) {
        entries.forEach(function (entry) {
          if (!entry.isIntersecting) return;
          io.unobserve(entry.target);
          var el = entry.target;
          var to = parseFloat(el.getAttribute('data-count'));
          var dur = 1200;
          var start = performance.now();
          var prefix = el.getAttribute('data-prefix') || '';
          var suffix = el.getAttribute('data-suffix') || '';
          function tick(t) {
            var p = Math.min(1, (t - start) / dur);
            var eased = 1 - Math.pow(1 - p, 3);
            var v = to * eased;
            var rounded = to >= 100 ? Math.round(v) : v.toFixed(1);
            el.textContent = prefix + rounded + suffix;
            if (p < 1) requestAnimationFrame(tick);
          }
          requestAnimationFrame(tick);
        });
      }, { threshold: 0.4 });
      stats.forEach(function (s) { io.observe(s); });
    }
  });

  function escapeHtml(s) {
    return String(s).replace(/[&<>"']/g, function (c) {
      return ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[c];
    });
  }
})();
