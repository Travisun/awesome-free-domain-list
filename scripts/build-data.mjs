#!/usr/bin/env node
/**
 * Awesome Free Domain List — 数据构建与校验脚本
 *
 * 唯一数据源是 data/free-domains.csv（纯文本、无样式，可直接用 Excel 打开，PR 友好）。
 * 本脚本读取该 CSV，校验字段并转换为 dist/data/free-domains.json，
 * 同时把 public/ 静态资源复制到 dist/。
 *
 * 用法：
 *   node scripts/build-data.mjs              # 构建 dist/
 *   node scripts/build-data.mjs --check-psl  # 额外下载官方 PSL 文件，逐一验证后缀收录（CI 用）
 *
 * 更新数据 = 编辑 CSV → 提交 PR → CI 自动校验 → 合并后部署。
 */
import { readFileSync, writeFileSync, mkdirSync, cpSync, rmSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import path from 'node:path';
import * as XLSX from 'xlsx';

const args = process.argv.slice(2);
const CHECK_PSL = args.includes('--check-psl');
const PSL_URL = 'https://publicsuffix.org/list/public_suffix_list.dat';

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const csvPath = path.join(root, 'data', 'free-domains.csv');
const distDir = path.join(root, 'dist');
const publicDir = path.join(root, 'public');

const REQUIRED = [
  '域名后缀',
  '提供商名称',
  '是否在PSL',
  '是否可以NS授权',
  '申请条件说明及续期',
  '申请网址',
  '登记日期',
];
const VALID_STATUS = ['正常', '暂停新注册', '已停止服务'];
const ETLD_RE = /^[a-z0-9.-]+\.[a-z]{2,}$/i;

const truthy = (v) => /^(y|yes|true|是|✓|1)/i.test(String(v).trim());
const clean = (v) => String(v ?? '').trim();
const nullableUrl = (v) => {
  const s = clean(v);
  return !s || s === '无' || s === '-' ? null : s;
};

/** 下载官方 PSL 并返回条目集合（不含注释与通配/例外行）。
 *  本地无外网/代理受限时，可用 PSL_PATH 指向已下载的 public_suffix_list.dat。 */
async function fetchPslSet() {
  let text;
  const localPath = process.env.PSL_PATH;
  try {
    const res = await fetch(PSL_URL);
    if (!res.ok) throw new Error(`HTTP ${res.status}`);
    text = await res.text();
  } catch (err) {
    if (localPath) {
      console.warn(`⚠ 在线下载 PSL 失败（${err.message}），改用本地文件 ${localPath}`);
      text = readFileSync(localPath, 'utf8');
    } else {
      throw new Error(`下载 PSL 失败：${err.message}（可设 PSL_PATH 指向本地 public_suffix_list.dat）`);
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

async function main() {
  let pslSet = null;
  if (CHECK_PSL) {
    pslSet = await fetchPslSet();
    console.log(`✓ PSL 已加载（${pslSet.size} 条）`);
  }

  // CSV 读取（SheetJS 同时承担 xlsx/csv 解析；utf-8-sig 兼容 Excel 打开保存）
  let wb;
  try {
    const buf = readFileSync(csvPath);
    const text = buf.toString('utf8').replace(/^\uFEFF/, '');
    wb = XLSX.read(text, { type: 'string', raw: true });
  } catch (err) {
    console.error(`✗ 无法读取 CSV：${csvPath}\n  ${err.message}`);
    process.exit(1);
  }
  const ws = wb.Sheets[wb.SheetNames[0]];
  const aoa = XLSX.utils.sheet_to_json(ws, { defval: '', header: 1 });
  const headerIdx = aoa.findIndex((r) => r.map((c) => String(c).trim()).includes('域名后缀'));
  if (headerIdx === -1) {
    console.error('✗ CSV 第一行应为表头（需包含「域名后缀」列）。');
    process.exit(1);
  }
  const headers = aoa[headerIdx].map((c) => String(c).trim());
  const rows = aoa
    .slice(headerIdx + 1)
    .filter((r) => r.some((c) => String(c).trim() !== ''))
    .map((r) => Object.fromEntries(headers.map((h, i) => [h, r[i] ?? ''])));

  if (rows.length === 0) {
    console.error('✗ CSV 表头之后没有任何数据行。');
    process.exit(1);
  }

  for (const col of REQUIRED) {
    if (!headers.includes(col)) {
      console.error(`✗ CSV 缺少必需列：「${col}」。\n  当前列：${headers.join(' | ')}`);
      process.exit(1);
    }
  }

  const domains = [];
  const errors = [];
  const warnings = [];
  rows.forEach((r, i) => {
    const etld = clean(r['域名后缀']);
    const provider = clean(r['提供商名称']);
    const excelRow = headerIdx + i + 2;
    // 尾注行 / 空行：既非合法后缀格式又无提供商，视为脚注跳过
    if (!ETLD_RE.test(etld) && !provider) return;
    const line = `第 ${excelRow} 行（${etld || '空'}）`;
    for (const col of REQUIRED) {
      if (!clean(r[col])) errors.push(`${line} 缺少「${col}」`);
    }
    if (domains.some((d) => d.etld === etld)) errors.push(`${line} 域名后缀「${etld}」重复`);
    if (!ETLD_RE.test(etld)) errors.push(`${line} 后缀格式异常：${etld}`);

    const apply = nullableUrl(r['申请网址']);
    if (apply && !/^https?:\/\//i.test(apply)) errors.push(`${line} 申请网址不是 http(s) 链接`);
    const listed = clean(r['登记日期']);
    if (listed && !/^\d{4}-\d{2}-\d{2}$/.test(listed)) errors.push(`${line} 登记日期应为 YYYY-MM-DD：${listed}`);
    const status = clean(r['当前状态']) || '正常';
    if (!VALID_STATUS.includes(status)) {
      errors.push(`${line} 当前状态必须是：${VALID_STATUS.join(' / ')}（现为「${status}」）`);
    }
    const nsRaw = clean(r['是否可以NS授权']);
    const pslRaw = clean(r['是否在PSL']);
    if (nsRaw && !/^(是|否|y|n|yes|no)$/i.test(nsRaw)) errors.push(`${line} 是否可以NS授权 只能填 是/否`);
    if (pslRaw && !/^(是|否|y|n|yes|no)$/i.test(pslRaw)) errors.push(`${line} 是否在PSL 只能填 是/否`);

    if (CHECK_PSL && pslSet) {
      if (!pslSet.has(etld.toLowerCase())) {
        errors.push(`${line} 后缀「${etld}」未在官方 PSL 文件中找到（确认拼写，或等 PSL 收录后再提交）`);
      }
    }

    domains.push({
      etld,
      provider,
      psl: truthy(pslRaw),
      ns: truthy(nsRaw),
      conditions: clean(r['申请条件说明及续期']),
      applyUrl: apply,
      whoisUrl: nullableUrl(r['Whois地址']),
      rdapUrl: nullableUrl(r['RDAP地址']),
      agreementUrl: nullableUrl(r['注册协议']),
      privacyUrl: nullableUrl(r['隐私协议']),
      status,
      category: clean(r['类别']),
      notes: clean(r['备注']),
      listed,
    });
  });

  if (errors.length) {
    console.error(`✗ 数据校验失败，共 ${errors.length} 处：`);
    for (const e of errors) console.error(`  - ${e}`);
    process.exit(1);
  }
  if (CHECK_PSL) console.log('✓ PSL 收录校验：全部通过');

  const dates = domains.map((d) => d.listed).sort();
  const data = {
    meta: {
      title: 'Awesome Free Domain List',
      site: 'https://awesomefreedomainlist.bg5.net',
      repository: 'https://github.com/Travisun/awesome-free-domain-list',
      source: 'data/free-domains.csv',
      count: domains.length,
      providers: new Set(domains.map((d) => d.provider)).size,
      nsSupported: domains.filter((d) => d.ns).length,
      lastVerified: dates[dates.length - 1] || '',
      generatedAt: new Date().toISOString(),
    },
    domains,
  };

  rmSync(distDir, { recursive: true, force: true });
  mkdirSync(path.join(distDir, 'data'), { recursive: true });
  cpSync(publicDir, distDir, { recursive: true });
  writeFileSync(
    path.join(distDir, 'data', 'free-domains.json'),
    JSON.stringify(data, null, 2) + '\n',
  );

  console.log(`✓ 构建完成：${domains.length} 个后缀 / ${data.meta.providers} 家提供商`);
  console.log(`  输出：dist/ （dist/data/free-domains.json）`);
}

main().catch((err) => {
  console.error(`✗ ${err.message}`);
  process.exit(1);
});
