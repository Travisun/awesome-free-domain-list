/* Awesome Free Domain List — front-end behaviour.
 * Data comes from /data/free-domains.json (built from data/free-domains.csv).
 * The initial table is rendered server-side at build time; this script only
 * re-renders on search/filter and adds the GitHub star widget + theme toggle. */
(function () {
  'use strict';

  var T = window.I18N || {};
  var state = { q: '', filter: 'all', domains: [], meta: null, loaded: false };

  var $ = function (sel) { return document.querySelector(sel); };

  // ---------- Theme ----------
  $('#theme-toggle').addEventListener('click', function () {
    var dark = document.documentElement.classList.toggle('dark');
    localStorage.setItem('afdl-theme', dark ? 'dark' : 'light');
  });

  // ---------- GitHub stars ----------
  try {
    (function () {
    var el = $('#gh-stars');
    if (!el || !window.REPO) return;
    var cached = localStorage.getItem('afdl-stars');
    var cachedAt = Number(localStorage.getItem('afdl-stars-at') || 0);
    var show = function (n) {
      var v = n >= 1000 ? (Math.round(n / 100) / 10).toFixed(1).replace(/\.0$/, '') + 'k' : String(n);
      el.textContent = v;
    };
    if (cached && Date.now() - cachedAt < 3600 * 1000) { show(Number(cached)); return; }
    fetch('https://api.github.com/repos/' + window.REPO)
      .then(function (r) { if (!r.ok) throw new Error('HTTP ' + r.status); return r.json(); })
      .then(function (d) {
        var n = d.stargazers_count || 0;
        localStorage.setItem('afdl-stars', String(n));
        localStorage.setItem('afdl-stars-at', String(Date.now()));
        show(n);
      })
      .catch(function () { if (cached) show(Number(cached)); else el.textContent = '★'; });
    })();
  } catch (e) { /* star widget must never break the page */ }

  // ---------- Utilities ----------
  function esc(s) {
    return String(s == null ? '' : s)
      .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;').replace(/'/g, '&#39;');
  }

  function linkBtn(label, url, cls) {
    if (!url) return '<span class="link-none">' + esc(label) + '</span>';
    return '<a class="link-btn ' + (cls || '') + '" href="' + esc(url) + '" target="_blank" rel="noopener nofollow">' + esc(label) + ' ↗</a>';
  }

  function isActive(d) { return (d.status || 'Active') === 'Active'; }

  // ---------- Filtering ----------
  function match(d) {
    var q = state.q.trim().toLowerCase();
    if (q) {
      var hay = (d.etld + ' ' + d.provider + ' ' + d.category + ' ' + d.conditions).toLowerCase();
      if (hay.indexOf(q) === -1) return false;
    }
    switch (state.filter) {
      case 'ns': return d.ns;
      case 'nonprofit': return /nonprofit|community/i.test(d.category || '');
      case 'dyndns': return /dynamic dns/i.test(d.category || '');
      case 'warn': return !isActive(d);
      default: return true;
    }
  }

  function renderStats() {
    // Stats are baked server-side; only update after data loads differ (rare).
    var m = state.meta || {};
    if (!m.count) return;
    var nums = document.querySelectorAll('#stats .stat-num');
    if (nums.length === 4 && m.lastVerified) {
      nums[3].textContent = m.lastVerified;
    }
  }

  function rowHtml(d) {
    var cat = d.category ? '<span class="provider-cat">' + esc(d.category) + '</span>' : '';
    var statusBadge = isActive(d)
      ? '<span class="badge badge-ok">' + esc(T.statusActive || 'Active') + '</span>'
      : '<span class="badge badge-warn">' + esc(d.status) + '</span>';
    var nsBadge = d.ns
      ? '<span class="badge badge-ok">NS ✓</span>'
      : '<span class="badge badge-no">' + esc(T.badgeNo || 'No') + '</span>';
    var pslBadge = d.psl
      ? '<span class="badge badge-ok">' + esc(T.badgePsl || 'PSL ✓') + '</span>'
      : '<span class="badge badge-no">' + esc(T.badgeNo || 'No') + '</span>';
    var copyIcon = '<svg viewBox="0 0 24 24" width="12" height="12" fill="none" stroke="currentColor" stroke-width="2" aria-hidden="true"><rect x="9" y="9" width="12" height="12" rx="2"></rect><path d="M5 15V5a2 2 0 0 1 2-2h10"></path></svg>';
    return (
      '<tr class="domain-main">' +
      '<td><span class="etld" title="' + esc((T.copyTip || '') + ' ' + d.etld) + '" data-copy="' + esc(d.etld) + '">' + esc(d.etld) + copyIcon + '</span></td>' +
      '<td class="provider-cell">' + esc(d.provider) + cat + '</td>' +
      '<td>' + pslBadge + '</td>' +
      '<td>' + nsBadge + '</td>' +
      '<td>' + statusBadge + '</td>' +
      '<td class="links-cell">' +
      linkBtn(T.linkApply || 'Apply', d.applyUrl, 'is-apply') +
      linkBtn(T.linkWhois || 'Whois', d.whoisUrl) +
      linkBtn(T.linkRdap || 'RDAP', d.rdapUrl) +
      linkBtn(T.linkTerms || 'Terms', d.agreementUrl) +
      linkBtn(T.linkPrivacy || 'Privacy', d.privacyUrl) +
      '</td>' +
      '<td class="muted" style="white-space:nowrap">' + esc(d.listed) + '</td>' +
      '</tr>' +
      '<tr class="domain-detail"><td colspan="7"><span class="cond-label">' + esc(T.thConditions || 'Conditions & Renewal') + '</span>' + esc(d.conditions) + '</td></tr>'
    );
  }

  function renderRows() {
    var body = $('#table-body');
    if (!body || !state.loaded) return; // keep the server-rendered snapshot until data is live
    var list = state.domains.filter(match);
    $('#result-count').textContent = list.length + ' ' + (T.resultsSuffix || 'results');

    if (!list.length) {
      body.innerHTML = '<tr><td colspan="7" class="loading">' + esc(T.noMatch || 'No matching suffixes.') + '</td></tr>';
      return;
    }
    body.innerHTML = list.map(rowHtml).join('');
  }

  // ---------- Events ----------
  var search = $('#search');
  if (search) {
    search.addEventListener('input', function (e) {
      state.q = e.target.value;
      renderRows();
    });
  }

  var filters = $('#filters');
  if (filters) {
    filters.addEventListener('click', function (e) {
      var btn = e.target.closest('.chip');
      if (!btn) return;
      state.filter = btn.getAttribute('data-filter');
      document.querySelectorAll('#filters .chip').forEach(function (c) {
        c.classList.toggle('is-active', c === btn);
      });
      renderRows();
    });
  }

  var tbody = $('#table-body');
  if (tbody) {
    tbody.addEventListener('click', function (e) {
      var el = e.target.closest('[data-copy]');
      if (!el || !navigator.clipboard) return;
      navigator.clipboard.writeText(el.getAttribute('data-copy')).then(function () {
        el.setAttribute('title', T.copied || 'Copied ✓');
        setTimeout(function () { el.setAttribute('title', (T.copyTip || '') + ' ' + el.getAttribute('data-copy')); }, 1200);
      }, function () {});
    });
  }

  // ---------- Language dropdown ----------
  var dd = document.querySelector('[data-lang-dd]');
  if (dd) {
    document.addEventListener('click', function (e) {
      if (!dd.contains(e.target)) dd.removeAttribute('open');
    });
    document.addEventListener('keydown', function (e) {
      if (e.key === 'Escape') dd.removeAttribute('open');
    });
  }

  // ---------- FAQ accordion (smooth expand/collapse) ----------
  document.querySelectorAll('.faq-item').forEach(function (d) {
    var sum = d.querySelector('summary');
    if (!sum) return;
    sum.setAttribute('aria-expanded', d.hasAttribute('open') ? 'true' : 'false');
    sum.addEventListener('click', function (e) {
      e.preventDefault(); // native toggle would skip the animation
      if (d.hasAttribute('open')) {
        d.classList.remove('open');
        sum.setAttribute('aria-expanded', 'false');
        window.setTimeout(function () { d.removeAttribute('open'); }, 300);
      } else {
        d.setAttribute('open', '');
        sum.setAttribute('aria-expanded', 'true');
        requestAnimationFrame(function () {
          requestAnimationFrame(function () { d.classList.add('open'); });
        });
      }
    });
  });

  // ---------- Init ----------
  // The table is already server-rendered; JS data loading only powers
  // search/filter. On failure we KEEP the built-in snapshot and show a notice.
  var tried = 0;
  var sources = ['/data/free-domains.json', 'data/free-domains.json'];
  function load() {
    fetch(sources[tried])
      .then(function (r) {
        if (!r.ok) throw new Error('HTTP ' + r.status);
        return r.json();
      })
      .then(function (data) {
        state.domains = data.domains || [];
        state.meta = data.meta || {};
        state.loaded = true;
        renderStats();
        renderRows();
      })
      .catch(function (err) {
        tried += 1;
        if (tried < sources.length) return load();
        // keep the server-rendered snapshot; surface a small notice
        if (tbody) {
          var rows = tbody.querySelectorAll('tr[data-baked]');
          if (rows.length === 0 && !tbody.querySelector('td')) return;
        }
        var note = document.createElement('div');
        note.className = 'fetch-warn muted';
        note.textContent = (T.loadError || 'Data failed to load:') + ' ' + err.message +
          ' — showing the built-in snapshot; search and filters need the JSON file.';
        var section = $('#data');
        if (section) section.insertBefore(note, section.querySelector('.toolbar'));
      });
  }
  load();
})();
