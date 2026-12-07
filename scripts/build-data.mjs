#!/usr/bin/env node
/**
 * Awesome Free Domain List — build & validation pipeline.
 *
 * Single source of truth: data/free-domains.csv (plain text, opens in Excel, PR-friendly).
 * The site dataset itself is English by default; UI is available in
 * en (default) / zh / ru / ja / ko / it — pages are rendered statically at
 * build time (no client-side i18n) so search engines and LLM crawlers see
 * fully translated HTML.
 *
 * Usage:
 *   node scripts/build-data.mjs              # build dist/
 *   node scripts/build-data.mjs --check-psl  # also download the official PSL file
 *                                            # and verify every suffix (used by CI)
 *
 * Flow: CSV → validate → data JSON → render 12 HTML pages (6 languages × 2 pages)
 *       → robots.txt / sitemap.xml / llms.txt → copy public assets.
 */
import { readFileSync, writeFileSync, mkdirSync, cpSync, rmSync, readdirSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import path from 'node:path';
import * as XLSX from 'xlsx';

const args = process.argv.slice(2);
const CHECK_PSL = args.includes('--check-psl');
const PSL_URL = 'https://publicsuffix.org/list/public_suffix_list.dat';
const SITE = 'https://awesomefreedomainlist.bg5.net';
const REPO = 'Travisun/awesome-free-domain-list';
const LANGS = [
  { code: 'en', base: '', label: 'EN' },
  { code: 'zh', base: '/zh', label: '中文' },
  { code: 'ru', base: '/ru', label: 'RU' },
  { code: 'ja', base: '/ja', label: '日本語' },
  { code: 'ko', base: '/ko', label: '한국어' },
  { code: 'it', base: '/it', label: 'IT' },
];
const LANG_NAMES = { en: 'English', zh: '简体中文', ru: 'Русский', ja: '日本語', ko: '한국어', it: 'Italiano' };
const LANG_FLAGS = { en: '🇬🇧', zh: '🇨🇳', ru: '🇷🇺', ja: '🇯🇵', ko: '🇰🇷', it: '🇮🇹' };
const LANG_EN = { en: '', zh: 'Chinese', ru: 'Russian', ja: 'Japanese', ko: 'Korean', it: 'Italian' };
const OG_LOCALE = { en: 'en_US', zh: 'zh_CN', ru: 'ru_RU', ja: 'ja_JP', ko: 'ko_KR', it: 'it_IT' };

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const csvPath = path.join(root, 'data', 'free-domains.csv');
const distDir = path.join(root, 'dist');
const publicDir = path.join(root, 'public');

const REQUIRED = ['Domain', 'Provider', 'In PSL', 'NS Delegation', 'Conditions & Renewal', 'Apply URL', 'Listed'];
const VALID_STATUS = ['Active', 'Registration paused', 'Discontinued'];
const ETLD_RE = /^[a-z0-9.-]+\.[a-z]{2,}$/i;

const truthy = (v) => /^(y|yes|true|是|✓|1)/i.test(String(v).trim());
const clean = (v) => String(v ?? '').trim();
const nullableUrl = (v) => {
  const s = clean(v);
  return !s || s === 'None' || s === '无' || s === '-' ? null : s;
};
const escHtml = (s) =>
  String(s ?? '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;').replace(/'/g, '&#39;');

/** Download the official PSL and return the set of listed suffixes. */
async function fetchPslSet() {
  let text;
  const localPath = process.env.PSL_PATH;
  try {
    const res = await fetch(PSL_URL);
    if (!res.ok) throw new Error(`HTTP ${res.status}`);
    text = await res.text();
  } catch (err) {
    if (localPath) {
      console.warn(`⚠ PSL download failed (${err.message}); using local file ${localPath}`);
      text = readFileSync(localPath, 'utf8');
    } else {
      throw new Error(`Failed to download PSL: ${err.message} (set PSL_PATH to a local public_suffix_list.dat)`);
    }
  }
  const set = new Set();
  for (const line of text.split('\n')) {
    const l = line.trim().toLowerCase();
    if (!l || l.startsWith('//') || l.startsWith('*') || l.startsWith('!')) continue;
    set.add(l);
  }
  return set;
}

// ---------------------------------------------------------------------------
// 1. Read + validate CSV
// ---------------------------------------------------------------------------
async function readData() {
  let pslSet = null;
  if (CHECK_PSL) {
    pslSet = await fetchPslSet();
    console.log(`✓ PSL loaded (${pslSet.size} entries)`);
  }

  let wb;
  try {
    const buf = readFileSync(csvPath);
    const text = buf.toString('utf8').replace(/^\uFEFF/, '');
    wb = XLSX.read(text, { type: 'string', raw: true });
  } catch (err) {
    console.error(`✗ Cannot read CSV: ${csvPath}\n  ${err.message}`);
    process.exit(1);
  }
  const ws = wb.Sheets[wb.SheetNames[0]];
  const aoa = XLSX.utils.sheet_to_json(ws, { defval: '', header: 1 });
  const headerIdx = aoa.findIndex((r) => r.map((c) => String(c).trim()).includes('Domain'));
  if (headerIdx === -1) {
    console.error('✗ CSV header row (containing "Domain") not found.');
    process.exit(1);
  }
  const headers = aoa[headerIdx].map((c) => String(c).trim());
  const rows = aoa
    .slice(headerIdx + 1)
    .filter((r) => r.some((c) => String(c).trim() !== ''))
    .map((r) => Object.fromEntries(headers.map((h, i) => [h, r[i] ?? ''])));

  if (rows.length === 0) {
    console.error('✗ No data rows after the CSV header.');
    process.exit(1);
  }
  for (const col of REQUIRED) {
    if (!headers.includes(col)) {
      console.error(`✗ CSV is missing required column: "${col}".\n  Columns: ${headers.join(' | ')}`);
      process.exit(1);
    }
  }

  const domains = [];
  const errors = [];
  rows.forEach((r, i) => {
    const etld = clean(r['Domain']);
    const provider = clean(r['Provider']);
    const line = `row ${headerIdx + i + 2} (${etld || 'empty'})`;
    if (!ETLD_RE.test(etld) && !provider) return; // footnote / blank
    for (const col of REQUIRED) {
      if (!clean(r[col])) errors.push(`${line} missing "${col}"`);
    }
    if (domains.some((d) => d.etld === etld)) errors.push(`${line} duplicate suffix "${etld}"`);
    if (!ETLD_RE.test(etld)) errors.push(`${line} malformed suffix: ${etld}`);

    const apply = nullableUrl(r['Apply URL']);
    if (apply && !/^https?:\/\//i.test(apply)) errors.push(`${line} Apply URL is not http(s)`);
    const listed = clean(r['Listed']);
    if (listed && !/^\d{4}-\d{2}-\d{2}$/.test(listed)) errors.push(`${line} Listed must be YYYY-MM-DD: ${listed}`);
    const status = clean(r['Status']) || 'Active';
    if (!VALID_STATUS.includes(status)) {
      errors.push(`${line} Status must be one of: ${VALID_STATUS.join(' / ')} (got "${status}")`);
    }
    const nsRaw = clean(r['NS Delegation']);
    const pslRaw = clean(r['In PSL']);
    if (nsRaw && !/^(是|否|y|n|yes|no)$/i.test(nsRaw)) errors.push(`${line} NS Delegation must be Yes/No`);
    if (pslRaw && !/^(是|否|y|n|yes|no)$/i.test(pslRaw)) errors.push(`${line} In PSL must be Yes/No`);

    if (CHECK_PSL && pslSet && !pslSet.has(etld.toLowerCase())) {
      errors.push(`${line} suffix "${etld}" NOT found in the official PSL file (check spelling, or wait until it is listed)`);
    }

    domains.push({
      etld,
      provider,
      psl: truthy(pslRaw),
      ns: truthy(nsRaw),
      conditions: clean(r['Conditions & Renewal']),
      applyUrl: apply,
      whoisUrl: nullableUrl(r['Whois']),
      rdapUrl: nullableUrl(r['RDAP']),
      agreementUrl: nullableUrl(r['Terms']),
      privacyUrl: nullableUrl(r['Privacy']),
      status,
      category: clean(r['Category']),
      notes: clean(r['Notes']),
      listed,
    });
  });

  if (errors.length) {
    console.error(`✗ Validation failed, ${errors.length} issue(s):`);
    for (const e of errors) console.error(`  - ${e}`);
    process.exit(1);
  }
  if (CHECK_PSL) console.log('✓ PSL membership check: all suffixes verified');

  const dates = domains.map((d) => d.listed).sort();
  const data = {
    meta: {
      title: 'Awesome Free Domain List',
      site: SITE,
      repository: `https://github.com/${REPO}`,
      source: 'data/free-domains.csv',
      count: domains.length,
      providers: new Set(domains.map((d) => d.provider)).size,
      nsSupported: domains.filter((d) => d.ns).length,
      lastVerified: dates[dates.length - 1] || '',
      generatedAt: new Date().toISOString(),
    },
    domains,
  };
  return data;
}

// ---------------------------------------------------------------------------
// 2. i18n page rendering
// ---------------------------------------------------------------------------
function get(obj, dotted) {
  return dotted.split('.').reduce((o, k) => (o == null ? undefined : o[k]), obj);
}
const t = (obj, key) => {
  const v = get(obj, key);
  if (v == null) throw new Error(`Missing i18n key: ${key}`);
  return String(v);
};

const GUIDE_PATH = 'submit.html';
const pageUrl = (base, file) => `${SITE}${base}/${file}`;
const TEMPLATES = {
  'index.html': readFileSync(path.join(publicDir, 'index.template.html'), 'utf8'),
  'submit.html': readFileSync(path.join(publicDir, 'submit.template.html'), 'utf8'),
};

function renderRow(d, ui) {
  const active = (d.status || 'Active') === 'Active';
  const statusBadge = active
    ? `<span class="badge badge-ok">${escHtml(ui.statusActive)}</span>`
    : `<span class="badge badge-warn">${escHtml(d.status)}</span>`;
  const nsBadge = d.ns
    ? '<span class="badge badge-ok">NS ✓</span>'
    : `<span class="badge badge-no">${escHtml(ui.badgeNo)}</span>`;
  const pslBadge = d.psl
    ? `<span class="badge badge-ok">${escHtml(ui.badgePsl)}</span>`
    : `<span class="badge badge-no">${escHtml(ui.badgeNo)}</span>`;
  const link = (label, url, cls) =>
    url
      ? `<a class="link-btn ${cls || ''}" href="${escHtml(url)}" target="_blank" rel="noopener nofollow">${escHtml(label)} ↗</a>`
      : `<span class="link-none">${escHtml(label)}</span>`;
  const copyIcon = '<svg viewBox="0 0 24 24" width="12" height="12" fill="none" stroke="currentColor" stroke-width="2" aria-hidden="true"><rect x="9" y="9" width="12" height="12" rx="2"></rect><path d="M5 15V5a2 2 0 0 1 2-2h10"></path></svg>';
  // Each suffix renders as a two-row group: a compact summary row plus a
  // full-width row dedicated to the (long) Conditions & Renewal text.
  return (
    '<tr class="domain-main">' +
    `<td><span class="etld" title="${escHtml(`${ui.copyTip} ${d.etld}`)}" data-copy="${escHtml(d.etld)}">${escHtml(d.etld)}${copyIcon}</span></td>` +
    `<td class="provider-cell">${escHtml(d.provider)}${d.category ? `<span class="provider-cat">${escHtml(d.category)}</span>` : ''}</td>` +
    `<td>${pslBadge}</td>` +
    `<td>${nsBadge}</td>` +
    `<td>${statusBadge}</td>` +
    '<td class="links-cell">' +
    link(ui.linkApply, d.applyUrl, 'is-apply') +
    link(ui.linkWhois, d.whoisUrl) +
    link(ui.linkRdap, d.rdapUrl) +
    link(ui.linkTerms, d.agreementUrl) +
    link(ui.linkPrivacy, d.privacyUrl) +
    '</td>' +
    `<td class="muted" style="white-space:nowrap">${escHtml(d.listed)}</td>` +
    '</tr>' +
    '<tr class="domain-detail">' +
    `<td colspan="7"><span class="cond-label">${escHtml(ui.thConditions)}</span>${escHtml(d.conditions)}</td>` +
    '</tr>'
  );
}

const JS_I18N_KEYS = ['badgeNo', 'badgePsl', 'statusActive', 'linkApply', 'linkWhois', 'linkRdap', 'linkTerms',
  'linkPrivacy', 'linkNone', 'resultsSuffix', 'noMatch', 'loading', 'loadError', 'loadErrorHint', 'copied', 'copyTip', 'thConditions'];

const GLOBE_SVG = '<svg viewBox="0 0 24 24" width="14" height="14" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" aria-hidden="true"><circle cx="12" cy="12" r="9"></circle><path d="M3 12h18M12 3a14.4 14.4 0 0 1 0 18M12 3a14.4 14.4 0 0 0 0 18"></path></svg>';
const CHEV_SVG = '<svg class="chev" viewBox="0 0 24 24" width="12" height="12" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" aria-hidden="true"><path d="m6 9 6 6 6-6"></path></svg>';

function langNav(currentCode, page) {
  const items = LANGS.map((l) => {
    const href = page === 'index.html' ? (l.code === 'en' ? '/' : `${l.base}/`) : `${l.base}/submit`;
    const cls = l.code === currentCode ? ' class="is-active" aria-current="page"' : '';
    return `    <a href="${href}"${cls} hreflang="${l.code}" lang="${l.code}"><span class="flag" aria-hidden="true">${LANG_FLAGS[l.code]}</span>${LANG_NAMES[l.code]}<span class="en-name">${LANG_EN[l.code]}</span></a>`;
  }).join('\n');
  return `<details class="lang-dd" data-lang-dd>
  <summary aria-label="Language">${GLOBE_SVG}<span>${LANG_NAMES[currentCode]}</span>${CHEV_SVG}</summary>
  <div class="lang-menu" role="menu">
${items}\n  </div>
</details>`;
}

const publicUrl = (base, page) =>
  page === 'index.html' ? (base === '' ? `${SITE}/` : `${SITE}${base}/`) : `${SITE}${base}/submit`;

function hreflangTags(page) {
  const alternates = LANGS.map(
    (l) => `  <link rel="alternate" hreflang="${l.code}" href="${publicUrl(l.base, page)}" />`,
  );
  alternates.push(`  <link rel="alternate" hreflang="x-default" href="${publicUrl('', page)}" />`);
  return alternates.join('\n');
}

function breadcrumbLd(pageUrlStr, langObj, trail) {
  return {
    '@context': 'https://schema.org',
    '@type': 'BreadcrumbList',
    itemListElement: trail.map((name, i) => ({
      '@type': 'ListItem',
      position: i + 1,
      name,
      item: i === trail.length - 1 ? pageUrlStr : SITE + '/',
    })),
  };
}

function organizationLd() {
  return {
    '@context': 'https://schema.org',
    '@type': 'Organization',
    name: 'Awesome Free Domain List',
    url: SITE,
    logo: `${SITE}/favicon.svg`,
    description: 'A hand-verified directory of free, registrable domains in the Public Suffix List.',
  };
}

function jsonLdIndex(langObj, pageUrlStr, data) {
  const condSentence = (d) => {
    const first = String(d.conditions || '').split(/(?<=[.;])\s/)[0] || '';
    return `${d.provider} — ${first}`.slice(0, 300);
  };
  const payload = [
    breadcrumbLd(pageUrlStr, langObj, [langObj.ui.navData]),
    organizationLd(),
    {
      '@context': 'https://schema.org',
      '@type': 'ItemList',
      name: 'Free registrable domain suffixes in the Public Suffix List',
      numberOfItems: data.domains.length,
      itemListElement: data.domains.map((d, i) => ({
        '@type': 'ListItem',
        position: i + 1,
        item: {
          '@type': 'Thing',
          name: d.etld,
          description: condSentence(d),
          additionalProperty: [
            { '@type': 'PropertyValue', name: 'provider', value: d.provider },
            { '@type': 'PropertyValue', name: 'nsDelegation', value: d.ns ? 'Yes' : 'No' },
            { '@type': 'PropertyValue', name: 'status', value: d.status },
          ],
        },
      })),
    },
    {
      '@context': 'https://schema.org',
      '@type': 'WebSite',
      name: 'Awesome Free Domain List',
      url: SITE,
      inLanguage: langObj.lang,
      description: langObj.meta.description,
    },
    {
      '@context': 'https://schema.org',
      '@type': 'Dataset',
      name: 'Awesome Free Domain List — free registrable domains in the Public Suffix List',
      description: langObj.meta.description,
      url: pageUrlStr,
      inLanguage: langObj.lang,
      license: 'https://creativecommons.org/publicdomain/zero/1.0/',
      isAccessibleForFree: true,
      keywords: ['free domains', 'public suffix list', 'PSL', 'subdomain', 'NS delegation', 'Whois', 'RDAP'],
      creator: { '@type': 'Organization', name: 'Awesome Free Domain List', url: SITE },
      distribution: [
        { '@type': 'DataDownload', encodingFormat: 'text/csv', contentUrl: `https://github.com/${REPO}/raw/main/data/free-domains.csv` },
        { '@type': 'DataDownload', encodingFormat: 'application/json', contentUrl: `${SITE}/data/free-domains.json` },
      ],
    },
    {
      '@context': 'https://schema.org',
      '@type': 'FAQPage',
      inLanguage: langObj.lang,
      mainEntity: langObj.faq.map((f) => ({
        '@type': 'Question',
        name: f.q,
        acceptedAnswer: { '@type': 'Answer', text: f.a },
      })),
    },
  ];
  return `<script type="application/ld+json">${JSON.stringify(payload)}</script>`;
}

/** Guide content is authored as s1h/s1p… key pairs; normalize to a sections array. */
function guideSections(guide) {
  const sections = [];
  for (let i = 1; i <= 9; i++) {
    const h = guide[`s${i}h`];
    if (!h) break;
    sections.push({ h, p: guide[`s${i}p`] || '' });
  }
  return sections;
}

function jsonLdGuide(langObj, pageUrlStr) {
  const payload = [
    breadcrumbLd(pageUrlStr, langObj, [langObj.ui.navGuide]),
    organizationLd(),
    {
      '@context': 'https://schema.org',
      '@type': 'HowTo',
      name: langObj.guide.title,
      description: langObj.meta.submitDescription,
      url: pageUrlStr,
      inLanguage: langObj.lang,
    step: guideSections(langObj.guide).map((s) => ({
      '@type': 'HowToStep',
      name: s.h.replace(/^(\d+\.\s*)/, ''),
      text: s.p.replace(/<[^>]+>/g, ''),
    })),
    },
  ];
  return `<script type="application/ld+json">${JSON.stringify(payload)}</script>`;
}

function fill(template, langObj, replacements) {
  let out = template;
  for (const [key, value] of Object.entries(replacements)) {
    out = out.split(`{{${key}}}`).join(value);
  }
  // {{ui.*}}, {{meta.*}}, {{guide.*}} scalar lookups
  out = out.replace(/\{\{(ui|meta|guide)\.([A-Za-z0-9_]+)\}\}/g, (_, ns, key) => {
    const v = langObj[ns]?.[key];
    if (v == null) throw new Error(`Missing i18n key: ${ns}.${key}`);
    return typeof v === 'string' ? v : JSON.stringify(v);
  });
  return out;
}

function renderPages(data) {
  const stats = {
    STAT_COUNT: String(data.meta.count),
    STAT_PROVIDERS: String(data.meta.providers),
    STAT_NS: String(data.meta.nsSupported),
    STAT_DATE: escHtml(data.meta.lastVerified),
  };
  const CHEV = '<svg class="chev" viewBox="0 0 24 24" width="16" height="16" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" aria-hidden="true"><path d="m6 9 6 6 6-6"></path></svg>';
  const faqHtml = (langObj) =>
    langObj.faq
      .map((f, i) => `      <details class="faq-item"${i === 0 ? ' open' : ''}>\n        <summary aria-expanded="${i === 0 ? 'true' : 'false'}">${escHtml(f.q)}${CHEV}</summary>\n        <div class="faq-body"><div class="faq-body-inner"><p>${escHtml(f.a)}</p></div></div>\n      </details>`)
      .join('\n');

  for (const lang of LANGS) {
    const langObj = JSON.parse(readFileSync(path.join(publicDir, 'i18n', `${lang.code}.json`), 'utf8'));
    const jsI18n = {};
    for (const k of JS_I18N_KEYS) jsI18n[k] = langObj.ui[k];

    const pages = {
      'index.html': {
        file: lang.code === 'en' ? 'index.html' : path.join(lang.code, 'index.html'),
        url: publicUrl(lang.base, 'index.html'),
        canonical: publicUrl(lang.base, 'index.html'),
        base: lang.code === 'en' ? '' : lang.base,
        guideUrl: lang.code === 'en' ? '/submit' : `${lang.base}/submit`,
        jsonld: jsonLdIndex(langObj, publicUrl(lang.base, 'index.html'), data),
        extra: {
          TABLE_ROWS: data.domains.map((d) => renderRow(d, langObj.ui)).join('\n'),
          FAQ_HTML: faqHtml(langObj),
          JSONLD: jsonLdIndex(langObj, publicUrl(lang.base, 'index.html'), data),
        },
      },
      [GUIDE_PATH]: {
        file: lang.code === 'en' ? GUIDE_PATH : path.join(lang.code, GUIDE_PATH),
        url: publicUrl(lang.base, GUIDE_PATH),
        canonical: publicUrl(lang.base, GUIDE_PATH),
        base: lang.code === 'en' ? '' : lang.base,
        guideUrl: lang.code === 'en' ? '/submit' : `${lang.base}/submit`,
        jsonld: jsonLdGuide(langObj, publicUrl(lang.base, GUIDE_PATH)),
        extra: {
          GUIDE_SECTIONS_HTML: guideSections(langObj.guide)
            .map((s) => `      <div class="guide-section">\n        <h2>${escHtml(s.h)}</h2>\n        <p>${s.p}</p>\n      </div>`)
            .join('\n'),
          GUIDE_CHECKLIST_HTML: langObj.guide.checklist
            .map((c) => `          <li>${escHtml(c)}</li>`)
            .join('\n'),
          JSONLD: jsonLdGuide(langObj, pageUrl(lang.base, GUIDE_PATH)),
        },
      },
    };

    for (const [tplName, p] of Object.entries(pages)) {
      const html = fill(TEMPLATES[tplName], langObj, {
        PAGE_LANG: lang.code,
        BASE: p.base,
        GUIDE_URL: p.guideUrl,
        CANONICAL: p.canonical,
        HREFLANG: hreflangTags(tplName === 'index.html' ? 'index.html' : GUIDE_PATH),
        LANG_NAV: langNav(lang.code, tplName),
        I18N_JSON: JSON.stringify(jsI18n),
        OG_TYPE: tplName === 'index.html' ? 'website' : 'article',
        OG_LOCALE: OG_LOCALE[lang.code],
        OG_LOCALE_ALTERNATES: LANGS
          .filter((l) => l.code !== lang.code)
          .map((l) => `  <meta property="og:locale:alternate" content="${OG_LOCALE[l.code]}" />`)
          .join('\n'),
        ...stats,
        ...p.extra,
      });
      const outPath = path.join(distDir, p.file);
      mkdirSync(path.dirname(outPath), { recursive: true });
      writeFileSync(outPath, html);
    }
  }
}

// ---------------------------------------------------------------------------
// 3. SEO / GEO files
// ---------------------------------------------------------------------------
function writeSeoFiles(data) {
  const lastmod = data.meta.lastVerified || new Date().toISOString().slice(0, 10);

  const robots = `# Awesome Free Domain List — https://awesomefreedomainlist.bg5.net
User-agent: *
Allow: /

# Search engines
User-agent: Googlebot
Allow: /
User-agent: Bingbot
Allow: /

# AI / GEO crawlers explicitly welcome
User-agent: GPTBot
Allow: /
User-agent: OAI-SearchBot
Allow: /
User-agent: ChatGPT-User
Allow: /
User-agent: ClaudeBot
Allow: /
User-agent: PerplexityBot
Allow: /
User-agent: Google-Extended
Allow: /
User-agent: Applebot-Extended
Allow: /

Sitemap: ${SITE}/sitemap.xml
`;
  writeFileSync(path.join(distDir, 'robots.txt'), robots);

  const urls = [];
  for (const page of ['', GUIDE_PATH]) {
    for (const lang of LANGS) {
      urls.push({ loc: pageUrl(lang.base, page), lang: lang.code, page });
    }
  }
  const alt = (page) =>
    LANGS.map(
      (l) =>
        `    <xhtml:link rel="alternate" hreflang="${l.code}" href="${publicUrl(l.base, page)}" />`,
    ).join('\n') +
    `\n    <xhtml:link rel="alternate" hreflang="x-default" href="${publicUrl('', page)}" />`;
  const sitemap = `<?xml version="1.0" encoding="UTF-8"?>
<urlset xmlns="http://www.sitemaps.org/schemas/sitemap/0.9" xmlns:xhtml="http://www.w3.org/1999/xhtml">
${urls
  .map(
    (u) => `  <url>
    <loc>${u.loc}</loc>
    <lastmod>${lastmod}</lastmod>
${alt(u.page)}
  </url>`,
  )
  .join('\n')}
</urlset>
`;
  writeFileSync(path.join(distDir, 'sitemap.xml'), sitemap);

  const llms = `# Awesome Free Domain List

> A hand-verified directory of free, registrable domain suffixes listed in the Public Suffix List (PSL). Every entry is checked against primary sources: the official PSL file and the provider's official site. ${data.meta.count} suffixes from ${data.meta.providers} providers, last verified ${data.meta.lastVerified}. Available in English (default), Chinese, Russian, Japanese, Korean and Italian.

- Site: ${SITE}
- Provider submission guide: ${SITE}/submit.html
- Machine-readable data (JSON, updated on every build): ${SITE}/data/free-domains.json
- Source of truth (CSV on GitHub, CC0): https://github.com/${REPO}/raw/main/data/free-domains.csv
- Repository: https://github.com/${REPO}

## Key facts

- Only suffixes present in the official PSL file (PRIVATE section) are listed.
- Each row records: suffix, provider, PSL membership, NS delegation support, conditions & renewal policy, apply URL, Whois, RDAP, terms, privacy, status (Active / Registration paused / Discontinued), category, notes, verification date.
- Whois/RDAP endpoints are probed in practice; entries with no public channel are marked "None" instead of guessed.
- Corrections from anyone are accepted via GitHub pull requests; CI re-validates every suffix against the live PSL file.
`;
  writeFileSync(path.join(distDir, 'llms.txt'), llms);
}

// ---------------------------------------------------------------------------
// 4. Assemble dist/
// ---------------------------------------------------------------------------
async function main() {
  const data = await readData();

  rmSync(distDir, { recursive: true, force: true });
  mkdirSync(path.join(distDir, 'data'), { recursive: true });
  cpSync(publicDir, distDir, { recursive: true });
  // templates & i18n sources are build-time inputs, not site assets
  rmSync(path.join(distDir, 'index.template.html'), { force: true });
  rmSync(path.join(distDir, 'submit.template.html'), { force: true });
  rmSync(path.join(distDir, 'i18n'), { recursive: true, force: true });

  writeFileSync(
    path.join(distDir, 'data', 'free-domains.json'),
    JSON.stringify(data, null, 2) + '\n',
  );

  renderPages(data);
  writeSeoFiles(data);

  const files = readdirSync(distDir).join(' ');
  console.log(`✓ Build complete: ${data.meta.count} suffixes / ${data.meta.providers} providers / ${LANGS.length * 2} pages`);
  console.log(`  dist/: ${files}`);
}

main().catch((err) => {
  console.error(`✗ ${err.message}`);
  if (process.env.DEBUG) console.error(err.stack);
  process.exit(1);
});
