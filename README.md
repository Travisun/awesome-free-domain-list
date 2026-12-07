# Awesome Free Domain List

**[🌐 awesomefreedomainlist.bg5.net](https://awesomefreedomainlist.bg5.net)** · A hand-verified directory of free, registrable domains in the **Public Suffix List (PSL)**

[简体中文说明](#简体中文) · English (default) · [Русский](https://awesomefreedomainlist.bg5.net/ru/) · [日本語](https://awesomefreedomainlist.bg5.net/ja/) · [한국어](https://awesomefreedomainlist.bg5.net/ko/) · [Italiano](https://awesomefreedomainlist.bg5.net/it/)

[![Deploy](https://img.shields.io/badge/Deploy-Cloudflare%20Pages-f99c00)](https://awesomefreedomainlist.bg5.net)
[![Data Source](https://img.shields.io/badge/dataset-CSV%20(plain%20text)-16a34a)](data/free-domains.csv)
[![Validate](https://img.shields.io/badge/CI-PR%20auto--validation-16a34a)](.github/workflows/validate.yml)
[![License](https://img.shields.io/badge/License-MIT%20%2B%20CC0-e3e0dd)](LICENSE)

---

## Online

- **Site** (English default, also zh / ru / ja / ko / it): <https://awesomefreedomainlist.bg5.net>
- **Direct URL**: <https://awesome-free-domain-list.pages.dev>
- **JSON data** (rebuild artifact): <https://awesome-free-domain-list.pages.dev/data/free-domains.json>
- **CSV dataset** (single source of truth): [`data/free-domains.csv`](data/free-domains.csv)

## Columns

| Column | Meaning |
| --- | --- |
| Domain | Suffix listed in the PSL PRIVATE section |
| Provider | Operating organization (per site footer / terms / PSL submitter comment) |
| In PSL | Confirmed against the official `public_suffix_list.dat`, line by line |
| NS Delegation | Whether the subdomain can be delegated to your own nameservers |
| Conditions & Renewal | Account requirements, review flow, quotas, renewal / recycling policy |
| Apply URL | Official registration entry point |
| Whois | Working Whois channel (probed; `None` if there is none) |
| RDAP | Working RDAP endpoint (probed; `None` if there is none) |
| Terms | Official terms of service / charter |
| Privacy | Official privacy policy |
| Status | `Active` / `Registration paused` / `Discontinued` |
| Category | `Nonprofit organization` / `Community project` / `Dynamic DNS` |
| Notes | Registry, mechanics, scope remarks |
| Listed | Date this entry was last verified (YYYY-MM-DD) |

## Verification method

1. **PSL membership** — every suffix is grep-verified against the [official PSL file](https://publicsuffix.org/list/public_suffix_list.dat) (PRIVATE section); CI re-downloads the live PSL and re-checks every PR.
2. **Provider facts** — taken from official sites / docs / GitHub organizations only.
3. **Endpoint probing** — Whois servers (port 43) and RDAP endpoints are actually requested; anything unreachable is honestly marked `None`, never guessed.
4. **Freshness** — the Listed date is when the row was last verified; paused / discontinued services are marked in Status instead of silently removed.

## Using the dataset

### CSV (single source of truth, PR-friendly)

The dataset is **plain-text English CSV** — no styling, opens directly in Excel, diffs and merges cleanly in git. **Update flow = edit the CSV → open a PR → CI validates → merge.**

### Local build

```bash
npm install
npm run build     # read CSV → validate → dist/ (12 i18n pages + JSON + SEO files)
npm run validate  # strict mode: also downloads the official PSL and re-checks every suffix
npm run dev       # local preview at http://localhost:8080
```

`scripts/build-data.mjs` reads `data/free-domains.csv` (utf-8-sig, survives Excel round-trips), validates schema/URLs/dates/status enums/duplicates, optionally verifies PSL membership (`--check-psl`), then renders 12 static pages (6 languages × index + provider guide) with hreflang, canonical, JSON-LD (`Dataset`, `FAQPage`, `HowTo`), plus `robots.txt`, `sitemap.xml` and `llms.txt`.

### Deploy (Cloudflare Pages)

- **Production**: <https://awesome-free-domain-list.pages.dev>
- **Custom domain**: `awesomefreedomainlist.bg5.net`
- **Project**: `awesome-free-domain-list` (Direct Upload)

```bash
npm run deploy   # = npm run build (CSV → validate → dist) + wrangler pages deploy
```

Custom domain DNS (bg5.net is hosted on your own NS `a/b.ns.fs5.net`):

```
awesomefreedomainlist.bg5.net.  IN  CNAME  awesome-free-domain-list.pages.dev.
```

## Contributing

**Option 1 (recommended): PR** — fork and append a row to [`data/free-domains.csv`](data/free-domains.csv) (row template in the [PR template](.github/PULL_REQUEST_TEMPLATE.md)). CI automatically runs on every PR:

1. schema & format validation (suffix format, URLs, YYYY-MM-DD dates, status enum, duplicates);
2. live PSL re-check of the `In PSL` column.

**Option 2: Issue form** — fill in the [domain suggestion form](https://github.com/Travisun/awesome-free-domain-list/issues/new?template=submit-domain.yml); a maintainer will verify and enter it.

Are you a **free domain operator**? See the [provider guide](https://awesomefreedomainlist.bg5.net/submit.html) for requirements and the submission checklist.

Rules of thumb:

1. The suffix must be in the [PSL](https://publicsuffix.org/list/public_suffix_list.dat) (cite the line);
2. Every field needs an official source;
3. Actually probe Whois/RDAP before filling them in — write `None` when nothing answers.

## 简体中文

逐项人工核验的 **PSL 免费域名目录**：收录 Public Suffix List（私有分区）中当前可注册的免费域名后缀，核对申请条件、续期政策、NS 授权、Whois / RDAP 端点与协议链接。站点提供中/英/俄/日/韩/意六种语言（默认英文）；数据集为英文 CSV（`data/free-domains.csv`，纯文本、可直接用 Excel 编辑），欢迎通过 PR 补充或勘误，CI 会自动校验 PSL 收录与字段格式。中文界面：<https://awesomefreedomainlist.bg5.net/zh/>。

## Disclaimer

This list is for research and reference only. Free domain services change their terms at any time — always read the provider's terms before relying on one, and comply with the provider's and your local regulations.

## License

Code is released under the [MIT](LICENSE); the dataset (`data/` CSV and derived JSON) is released under [CC0 1.0](https://creativecommons.org/publicdomain/zero/1.0/).
