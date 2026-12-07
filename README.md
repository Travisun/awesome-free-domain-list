# Awesome Free Domain List

**[🌐 awesomefreedomainlist.bg5.net](https://awesomefreedomainlist.bg5.net)** · 逐项人工核验的 **PSL 免费域名目录**

收录 [Public Suffix List（PSL）](https://publicsuffix.org/)中**当前可以注册**的免费域名后缀，并逐条核对申请条件、续期政策、NS 授权支持、Whois / RDAP 端点、注册协议与隐私协议。

[![Deploy](https://img.shields.io/badge/Deploy-Cloudflare%20Pages-f99c00)](https://awesomefreedomainlist.bg5.net)
[![Data Source](https://img.shields.io/badge/数据源-CSV%20（纯文本）-16a34a)](data/free-domains.csv)
[![Validate](https://img.shields.io/badge/CI-PR%20自动校验-16a34a)](.github/workflows/validate.yml)
[![License](https://img.shields.io/badge/License-MIT-e3e0dd)](LICENSE)
[![PSL](https://img.shields.io/badge/PSL-逐条核验-f99c00)](https://publicsuffix.org/list/public_suffix_list.dat)

---

## 在线站点

- **站点**：<https://awesomefreedomainlist.bg5.net>（自定义域名，DNS 生效后可达）
- **直连地址**：<https://awesome-free-domain-list.pages.dev>
- **JSON 数据**（构建产物，可直接调用）：<https://awesome-free-domain-list.pages.dev/data/free-domains.json>
- **CSV 数据**（仓库内，唯一数据源）：[`data/free-domains.csv`](data/free-domains.csv)

## 收录维度

| 字段 | 说明 |
| --- | --- |
| 域名后缀 (eTLD) | PSL 中收录的免费后缀 |
| 提供商名称 | 运营方 / 组织 |
| 是否在 PSL | 对照官方 `public_suffix_list.dat` 逐条确认 |
| 是否可以 NS 授权 | 能否把子域名委托给自己的 nameserver |
| 申请条件说明及续期 | 账户要求、审批流程、永久性 / 续期 / 回收政策 |
| 申请网址 | 注册入口 |
| Whois 地址 | 可用的 Whois 查询入口（实测，无则标注"无"） |
| RDAP 地址 | 可用的 RDAP 端点（实测，无则标注"无"） |
| 注册协议 | 服务条款 / 章程官方链接 |
| 隐私协议 | 隐私政策官方链接 |
| 当前状态 | 正常 / 异常（如注册局事件导致停发） |
| 类别 | 公益组织 / 社区项目 / 动态 DNS 等 |
| 登记日期 | 本列表核验并收录的日期 |

## 数据核验方法

1. **PSL 收录确认**：对照 [官方 PSL 文件](https://publicsuffix.org/list/public_suffix_list.dat)（PRIVATE 分区）逐条 grep 确认；CI 会在每次 PR 时自动重新下载官方 PSL 逐一复核。
2. **提供商信息**：全部取自提供商官网 / 官方文档 / 官方 GitHub 组织，注明来源。
3. **端点实测**：Whois 服务器（port 43）与 RDAP 端点均实际请求验证，测试不通的一律标注「无」，不猜测。
4. **时效**：登记日期即最近一次逐项核验日期；发现失效条目会在「当前状态」列标注（`正常` / `暂停新注册` / `已停止服务`）。

## 使用数据

### CSV（唯一数据源，PR 友好）

仓库以 `data/free-domains.csv` 为唯一数据源：**纯文本、无样式**，用 Excel 双击即可打开编辑，同时是 git 可 diff、可合并的普通文件，方便 PR 协作。**更新数据 = 编辑 CSV → 提 PR → CI 自动校验 → 合并。**

### 本地构建

```bash
npm install
npm run build     # 读取 CSV → 校验 → 生成 dist/（站点 + JSON）
npm run validate  # 严格校验：额外下载官方 PSL 复核每个后缀的收录状态（CI 同款）
npm run dev       # 本地预览 http://localhost:8080
```

构建脚本 `scripts/build-data.mjs` 会：

1. 读取 `data/free-domains.csv`（utf-8-sig，Excel 直接编辑保存后仍可构建）；
2. 校验必需字段、后缀格式、URL 合法性、日期格式、状态枚举、重复项（不通过即构建失败）；
3. `--check-psl` 模式下载官方 PSL 文件逐一验证后缀收录（PR CI 必跑）；
4. 生成 `dist/data/free-domains.json` 并复制 `public/` 静态资源到 `dist/`。

### 部署（Cloudflare Pages）

- **生产地址**：<https://awesome-free-domain-list.pages.dev>
- **自定义域名**：`awesomefreedomainlist.bg5.net`
- **项目**：`awesome-free-domain-list`（Direct Upload 模式）

```bash
npm run deploy   # = npm run build（CSV → 校验 → dist）+ wrangler pages deploy
```

**自定义域名解析**（bg5.net 托管在自建 NS `a/b.ns.fs5.net`，需在其 DNS 面板添加）：

```
awesomefreedomainlist.bg5.net.  IN  CNAME  awesome-free-domain-list.pages.dev.
```

记录生效后 Cloudflare 会自动完成域名验证并签发证书（Pages 侧域名已添加，状态可在 Dashboard → Pages → awesome-free-domain-list → Custom domains 查看）。

## 贡献

**方式一（推荐）：直接提 PR** —— fork 后编辑 [`data/free-domains.csv`](data/free-domains.csv)（在末尾追加一行即可，模板见 [PR 模板](.github/PULL_REQUEST_TEMPLATE.md)）。CI 会对每个 PR 自动执行：

1. 字段完整性与格式校验（后缀格式、URL、日期 `YYYY-MM-DD`、状态枚举、去重）；
2. 下载官方 PSL 文件，逐行复核「是否在PSL」列的真实性。

**方式二：填 Issue 表单** —— 打开 [提交免费域名建议](https://github.com/Travisun/awesome-free-domain-list/issues/new?template=submit-domain.yml)，按维度填写具体信息，维护者核实后录入。

提交要求：

1. 后缀确实在 [PSL](https://publicsuffix.org/list/public_suffix_list.dat) 中（给出所在行）；
2. 每个字段给出官方来源链接；
3. Whois / RDAP 请实际测试后再填，查不到的渠道如实写「无」。

## 免责声明

本列表仅供研究参考。免费域名服务的条款随时可能变化，申请前请务必阅读各提供商官方条款；使用者需自行遵守相关服务商与当地法规。

## License

代码以 [MIT](LICENSE) 发布；数据部分采用 [CC0 1.0](https://creativecommons.org/publicdomain/zero/1.0/)。
