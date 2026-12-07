#!/usr/bin/env node
/**
 * Awesome Free Domain List — 数据构建脚本
 *
 * 唯一数据源是 data/free-domains.xlsx（Excel）。
 * 本脚本在站点生成时直接读取该 Excel，校验字段并转换为
 * dist/data/free-domains.json，同时把 public/ 静态资源复制到 dist/。
 *
 * 更新数据 = 编辑 Excel → push → Cloudflare Pages 自动构建。
 */
import { readFileSync, writeFileSync, mkdirSync, cpSync, rmSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import path from 'node:path';
import * as XLSX from 'xlsx';

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const xlsxPath = path.join(root, 'data', 'free-domains.xlsx');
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

const truthy = (v) => /^(y|yes|true|是|✓|1)/i.test(String(v).trim());
const clean = (v) => String(v ?? '').trim();
const nullableUrl = (v) => {
  const s = clean(v);
  return !s || s === '无' || s === '-' ? null : s;
};

function main() {
  let wb;
  try {
    wb = XLSX.read(readFileSync(xlsxPath), { type: 'buffer' });
  } catch (err) {
    console.error(`✗ 无法读取 Excel：${xlsxPath}\n  ${err.message}`);
    process.exit(1);
  }
  const ws = wb.Sheets[wb.SheetNames[0]];
  // 表头不固定在第 1 行（设计规范从 B2 起排版），自动探测包含「域名后缀」的行
  const aoa = XLSX.utils.sheet_to_json(ws, { defval: '', header: 1 });
  const headerIdx = aoa.findIndex((r) => r.map((c) => String(c).trim()).includes('域名后缀'));
  if (headerIdx === -1) {
    console.error('✗ Excel 第一个工作表未找到表头（需包含「域名后缀」列）。');
    process.exit(1);
  }
  const headers = aoa[headerIdx].map((c) => String(c).trim());
  const rows = aoa
    .slice(headerIdx + 1)
    .filter((r) => r.some((c) => String(c).trim() !== ''))
    .map((r) => Object.fromEntries(headers.map((h, i) => [h, r[i] ?? ''])));

  if (rows.length === 0) {
    console.error('✗ Excel 表头之后没有任何数据行。');
    process.exit(1);
  }

  const headerKeys = headers;
  for (const col of REQUIRED) {
    if (!headerKeys.includes(col)) {
      console.error(`✗ Excel 缺少必需列：「${col}」。\n  当前列：${headerKeys.join(' | ')}`);
      process.exit(1);
    }
  }

  const domains = [];
  const errors = [];
  rows.forEach((r, i) => {
    const etld = clean(r['域名后缀']);
    const provider = clean(r['提供商名称']);
    const excelRow = headerIdx + i + 2; // aoa 从表头下一行开始，Excel 行号从 1 计
    // 尾注行 / 空行：既非合法后缀格式又无提供商，视为脚注跳过
    if (!/^[a-z0-9.-]+\.[a-z]{2,}$/i.test(etld) && !provider) return;
    const line = `第 ${excelRow} 行（${etld || '空'}）`;
    for (const col of REQUIRED) {
      if (!clean(r[col])) errors.push(`${line} 缺少「${col}」`);
    }
    if (domains.some((d) => d.etld === etld)) errors.push(`${line} 域名后缀「${etld}」重复`);
    if (!/^[a-z0-9.-]+\.[a-z]{2,}$/i.test(etld)) errors.push(`${line} 后缀格式异常：${etld}`);
    const apply = nullableUrl(r['申请网址']);
    if (apply && !/^https?:\/\//i.test(apply)) errors.push(`${line} 申请网址不是 http(s) 链接`);
    domains.push({
      etld,
      provider: clean(r['提供商名称']),
      psl: truthy(r['是否在PSL']),
      ns: truthy(r['是否可以NS授权']),
      conditions: clean(r['申请条件说明及续期']),
      applyUrl: apply,
      whoisUrl: nullableUrl(r['Whois地址']),
      rdapUrl: nullableUrl(r['RDAP地址']),
      agreementUrl: nullableUrl(r['注册协议']),
      privacyUrl: nullableUrl(r['隐私协议']),
      status: clean(r['当前状态']) || '正常',
      category: clean(r['类别']),
      notes: clean(r['备注']),
      listed: clean(r['登记日期']),
    });
  });

  if (errors.length) {
    console.error(`✗ 数据校验失败，共 ${errors.length} 处：`);
    for (const e of errors) console.error(`  - ${e}`);
    process.exit(1);
  }

  const dates = domains.map((d) => d.listed).sort();
  const data = {
    meta: {
      title: 'Awesome Free Domain List',
      site: 'https://awesomefreedomainlist.bg5.net',
      repository: 'https://github.com/Travisun/awesome-free-domain-list',
      source: 'data/free-domains.xlsx',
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

main();
