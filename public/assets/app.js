/* Awesome Free Domain List — 前端渲染
 * 数据来自构建产物 /data/free-domains.json（源：data/free-domains.xlsx）。 */
(function () {
  'use strict';

  var state = { q: '', filter: 'all', domains: [], meta: null };

  var $ = function (sel) { return document.querySelector(sel); };

  // ---------- 主题 ----------
  $('#theme-toggle').addEventListener('click', function () {
    var dark = document.documentElement.classList.toggle('dark');
    localStorage.setItem('afdl-theme', dark ? 'dark' : 'light');
  });

  // ---------- 工具 ----------
  function esc(s) {
    return String(s == null ? '' : s)
      .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;').replace(/'/g, '&#39;');
  }

  function linkBtn(label, url, cls) {
    if (!url) return '<span class="link-none">' + esc(label) + ' 无</span>';
    return '<a class="link-btn ' + (cls || '') + '" href="' + esc(url) + '" target="_blank" rel="noopener nofollow">' + esc(label) + ' ↗</a>';
  }

  // ---------- 筛选 ----------
  function match(d) {
    var q = state.q.trim().toLowerCase();
    if (q) {
      var hay = (d.etld + ' ' + d.provider + ' ' + d.category + ' ' + d.conditions).toLowerCase();
      if (hay.indexOf(q) === -1) return false;
    }
    switch (state.filter) {
      case 'ns': return d.ns;
      case 'nonprofit': return /公益|社区|非营利|开源/i.test(d.category + ' ' + d.provider);
      case 'dyndns': return /动态/i.test(d.category || '');
      case 'warn': return d.status && !/正常|活跃/.test(d.status);
      default: return true;
    }
  }

  function renderStats() {
    var m = state.meta || {};
    $('#stat-count').textContent = m.count != null ? m.count : '–';
    $('#stat-providers').textContent = m.providers != null ? m.providers : '–';
    $('#stat-ns').textContent = m.nsSupported != null ? m.nsSupported : '–';
    $('#stat-date').textContent = m.lastVerified || '–';
  }

  function renderRows() {
    var body = $('#table-body');
    var list = state.domains.filter(match);
    $('#result-count').textContent = '共 ' + list.length + ' 个结果';

    if (!list.length) {
      body.innerHTML = '<tr><td colspan="8" class="loading">没有匹配的后缀，换个关键词试试。</td></tr>';
      return;
    }

    body.innerHTML = list.map(function (d) {
      var cat = d.category ? '<span class="provider-cat">' + esc(d.category) + '</span>' : '';
      var statusBadge = /正常|活跃/.test(d.status || '')
        ? '<span class="badge badge-ok">正常</span>'
        : '<span class="badge badge-warn">' + esc(d.status || '异常') + '</span>';
      var nsBadge = d.ns
        ? '<span class="badge badge-ok">支持</span>'
        : '<span class="badge badge-no">不支持</span>';
      var pslBadge = d.psl
        ? '<span class="badge badge-ok">PSL ✓</span>'
        : '<span class="badge badge-no">否</span>';
      var copyIcon = '<svg viewBox="0 0 24 24" width="12" height="12" fill="none" stroke="currentColor" stroke-width="2" aria-hidden="true"><rect x="9" y="9" width="12" height="12" rx="2"></rect><path d="M5 15V5a2 2 0 0 1 2-2h10"></path></svg>';
      return (
        '<tr>' +
        '<td><span class="etld" title="点击复制 ' + esc(d.etld) + '" data-copy="' + esc(d.etld) + '">' + esc(d.etld) + copyIcon + '</span></td>' +
        '<td class="provider-cell">' + esc(d.provider) + cat + '</td>' +
        '<td>' + pslBadge + '</td>' +
        '<td>' + nsBadge + '</td>' +
        '<td class="conditions-cell">' + esc(d.conditions) + '</td>' +
        '<td>' + statusBadge + '</td>' +
        '<td class="links-cell">' +
        linkBtn('申请', d.applyUrl, 'is-apply') +
        linkBtn('Whois', d.whoisUrl) +
        linkBtn('RDAP', d.rdapUrl) +
        linkBtn('协议', d.agreementUrl) +
        linkBtn('隐私', d.privacyUrl) +
        '</td>' +
        '<td class="muted" style="white-space:nowrap">' + esc(d.listed) + '</td>' +
        '</tr>'
      );
    }).join('');
  }

  // ---------- 事件 ----------
  $('#search').addEventListener('input', function (e) {
    state.q = e.target.value;
    renderRows();
  });

  $('#filters').addEventListener('click', function (e) {
    var btn = e.target.closest('.chip');
    if (!btn) return;
    state.filter = btn.getAttribute('data-filter');
    document.querySelectorAll('#filters .chip').forEach(function (c) {
      c.classList.toggle('is-active', c === btn);
    });
    renderRows();
  });

  $('#table-body').addEventListener('click', function (e) {
    var el = e.target.closest('[data-copy]');
    if (!el || !navigator.clipboard) return;
    navigator.clipboard.writeText(el.getAttribute('data-copy')).then(function () {
      var old = el.getAttribute('title');
      el.setAttribute('title', '已复制 ✓');
      setTimeout(function () { el.setAttribute('title', old || ''); }, 1200);
    }, function () {});
  });

  // ---------- 初始化 ----------
  fetch('/data/free-domains.json')
    .then(function (r) {
      if (!r.ok) throw new Error('HTTP ' + r.status);
      return r.json();
    })
    .then(function (data) {
      state.domains = data.domains || [];
      state.meta = data.meta || {};
      renderStats();
      renderRows();
    })
    .catch(function (err) {
      $('#table-body').innerHTML =
        '<tr><td colspan="8" class="error">数据加载失败：' + esc(err.message) +
        '。<br>请确认构建产物 <code>/data/free-domains.json</code> 存在。</td></tr>';
    });
})();
