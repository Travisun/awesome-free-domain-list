#!/usr/bin/env python3
"""Awesome Free Domain List — Excel 数据生成脚本。

唯一数据源：本文件中的 DOMAINS 列表（全部字段经人工逐项核实，核实日期 2026-12-07）。
生成 data/free-domains.xlsx；站点构建脚本 scripts/build-data.mjs 在部署时读取该 Excel
转换为 JSON。更新数据 = 编辑本文件 → 重新生成 Excel → 提交推送。

样式遵循 xlsx 技能设计系统（templates/base.py，warm 橙色系与站点风格一致）。
"""
import os
import sys

XLSX_SKILL_DIR = os.environ.get(
    "XLSX_SKILL_DIR",
    "/Users/mac/.zcode/cli/plugins/cache/zcode-plugins-official/spreadsheets/0.2.10/skills/xlsx",
)
for sub in [XLSX_SKILL_DIR, os.path.join(XLSX_SKILL_DIR, "templates")]:
    if sub not in sys.path:
        sys.path.insert(0, sub)

from base import *  # noqa: F401,F403  设计令牌与样式工厂（单一样式来源）
import base
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter

base.use_palette_explicit("warm")

VERIFY_DATE = "2026-12-07"

# ---------------------------------------------------------------- 提供商共享文案
DP_TOS = "https://domain.digitalplat.org/terms-of-service"
DP_PRIV = "https://domain.digitalplat.org/privacy-policy"
DP_APPLY = "https://dash.domain.digitalplat.org/auth/register"
DP_COND = (
    "免费（每账号默认限 1 个免费域名，可付费 Buy Slot 扩容）。邮箱注册 Dashboard 账户，"
    "需提交真实姓名、邮箱、电话、地址；注册时必须预填外部权威 NS（如 Cloudflare 分配的 NS），"
    "仅支持 NS 委托模式、无平台 DNS 记录面板；平台无 SLA、无永久承诺；"
    "到期前有续期窗口需续期，违规或长期闲置域名可能被移除。"
)

ISADEV_COND = (
    "GitHub PR 申请：fork is-a-dev/register 仓库，在 domains/ 目录新建 名字.json（含 owner 与 records），"
    "须附已完成的个人网站链接与截图；仅限个人（13+）非商业开发者网站/开源项目，商业用途会被拒；"
    "NS 记录仅限特定情形（所支持记录类型不足、或服务方强制要求 NS 委托），"
    "且注册满 30 天的用户方可申请，由团队逐案审批；无续期要求，服务方可随时以任何理由终止子域名。"
)

JSORG_COND = (
    "GitHub PR 申请：网站须为与 JavaScript 相关、内容充实的真实项目（明确不收个人主页/作品集），"
    "托管于 GitHub Pages 或支持自定义域名的第三方；在仓库 cnames_active.js 中追加一行提交 PR，"
    "合并后 24 小时内生效；免费、无所有权、无续期；违规内容立即删除，"
    "js.org 侧终止单个子域名须提前 7 天经 GitHub issue 通知。"
)

YUNO_COND = (
    "无审批、即时注册：安装 YunoHost 自托管服务器后，在 post-install 向导中选择该后缀即自动注册并完成 DNS 配置；"
    "每台服务器限 1 个免费域名；DNS 由 YunoHost 官方 NS 托管（DynDNS 自动更新 IP）；"
    "域名对应服务器连续 1 年未更新 IP 且无关联服务器，可被删除；滥用（同机/IP 批量建域）可不经警告删除。"
)

OPENDOMAINS_COND = (
    "open-domains.com 平台表单申请（GitHub PR 通道已于 2026 年弃用）：注册账号（GitHub/Google/Discord OAuth）→ "
    "Request Domain，人工审核约 1-2 个工作日；须为真实非商业项目，禁止指向私有/本地 IP；"
    "服务免费（广告+捐赠资助）；NS 记录需一次性 £2+ 捐赠解锁；长期弃用的子域名可被撤销。"
)

DYNU_COND = (
    "注册免费账户即可添加免费 DNS 主机名（每账户 4 个免费，付费会员最多 500 个），禁止多账户绕过；"
    "官方明示账户永不过期（never expire）、无需续期；记录托管模式（A/AAAA/CNAME/MX/TXT/SRV 等），"
    "不支持子域名 NS 委托；条款保留将免费服务转为付费服务的权利。"
)

NOIP_COND = (
    "免费套餐限 1 个主机名；可选后缀以官方 FAQ 列表为准（30+ 个）；"
    "免费主机名必须每 30 天人工确认一次（提醒邮件链接或账户面板），逾期未确认将被自动删除；"
    "升级 Enhanced（付费）可免除 30 天确认；记录托管模式（A/AAAA/TXT 等 + 80 端口跳转），不支持 NS 委托。"
)

DYNV6_COND = (
    "完全免费（Free for everyone），邮箱注册（禁止一次性邮箱）；可选 6 个后缀；"
    "记录托管模式（Web 面板/REST API/DynDNS 协议/TSIG 等），不支持 NS 委托；"
    "不活跃账户可能被删除（尤其 IP 长期不变的账户），且每年需确认一次邮箱地址，邮箱失效即删号。"
)

CLOUDNS_COND = (
    "免费 DNS 计划（Forever Free）：1 个免费 DNS 区域、50 条记录、50 万查询/月、1 个动态 DNS 主机名；"
    "注册后在面板创建 Free zone 时从下拉列表选择共享后缀；"
    "⚠ 免费区域 30 天内无 DNS 查询可被不预先通知删除；"
    "条款明文禁止免费区域将 NS 指向第三方 DNS（仅限记录托管模式）。"
)

NO_W = "无"
NO_R = "无"

# ---------------------------------------------------------------- 数据（全部经核实）
# 字段：etld, provider, ns, cond, apply, whois, rdap, tos, priv, status, cat, note
DOMAINS = [
    # ===== eu.org =====
    dict(etld="eu.org", provider="EU.org（法国非营利，1996 年起运营）", ns="是",
         cond="免费（面向个人与非营利组织；小型商业站点仅作最后手段接受；非欧洲网站明确欢迎）；"
              "直接子域名长度 ≥4 字符（3/2 字符仅个案审批）；人工审核，官方口径 a few days，"
              "社区经验可达数周；注册前必须先配置好权威 NS（仅提供 NS 委托模式）；"
              "官方页面无续期/回收条款，1996 年至今持续免费运营。",
         apply="https://nic.eu.org/arf/", whois="无（whois.eu.org 端口 43 实测不可达，无网页 whois）",
         rdap="无（rdap.eu.org 实测连接失败，未确认）",
         tos="https://nic.eu.org/policy.html（另见 top-policy.html 直接子域名附加规则）",
         priv="无（官网无隐私政策页面）",
         status="正常", cat="公益组织",
         note="UDRP 争议解决；与欧盟无隶属关系"),

    # ===== pp.ua =====
    dict(etld="pp.ua", provider="Hostmaster Ltd.（drs.ua）/ 注册商 NIC.UA LLC", ns="是",
         cond="完全免费（注册与续期均免费，全球开放，乌克兰公民与外国居民政策一致）；"
              "需 NIC.UA 账户 + 可接收短信的手机号，注册后 5 天内在 apu.drs.ua 输入短信验证码激活，"
              "逾期未激活将被删除；委托期 1 年，免费续期（到期前 60 天窗口）；"
              "到期后 28 天优先续期期，之后恢复费 996 UAH 且不保证成功；"
              "SMS 无法送达且不回复邮件通知的域名到期后可能被删除。",
         apply="https://www.nic.ua/en/domains/.pp.ua",
         whois="https://dig.ua/whois/（whois.pp.ua 端口 43 实测可用）",
         rdap="无（注册局 RDAP rdap.hostmaster.ua 对 pp.ua 返回 501 Not Implemented）",
         tos="https://pp.ua/eng/policy.html（另见 https://nic.ua/en/documents 服务合同）",
         priv="https://nic.ua/en/documents（隐私政策为服务合同第 11 节）",
         status="正常", cat="公益组织",
         note=".UA 注册局体系下属私有二级域；PSL 提交人 support@drs.ua"),

    # ===== DigitalPlat FreeDomain（运营方 EdgeAlphix LLC）=====
    dict(etld="dpdns.org", provider="DigitalPlat FreeDomain（EdgeAlphix LLC）", ns="是",
         cond=DP_COND, apply=DP_APPLY, whois=NO_W, rdap=NO_R, tos=DP_TOS, priv=DP_PRIV,
         status="正常", cat="社区项目",
         note="上级 .org（注册局 PIR，注册商 Gandi，2025-03 创建）；当前主推后缀，正常开放注册"),
    dict(etld="qzz.io", provider="DigitalPlat FreeDomain（EdgeAlphix LLC）", ns="是",
         cond=DP_COND, apply=DP_APPLY, whois=NO_W, rdap=NO_R, tos=DP_TOS, priv=DP_PRIV,
         status="正常", cat="社区项目",
         note="上级 .io（Identity Digital 运营）；whois 实测注册人组织为 DigitalPlat（Gandi 注册）；正常开放注册"),
    dict(etld="us.kg", provider="DigitalPlat FreeDomain（EdgeAlphix LLC）", ns="是",
         cond="免费；申请需经 GitHub KYC 审批（非新 GitHub 账号、有仓库与 star、首个 Panel 账号、承诺不滥用）。"
              + DP_COND, apply=DP_APPLY, whois=NO_W, rdap=NO_R, tos=DP_TOS, priv=DP_PRIV,
         status="暂停新注册", cat="社区项目",
         note="上级 .kg（吉尔吉斯斯坦 cctld.kg）；因注册局反滥用，2026-09 官方通知全球暂停新注册，现有域名解析正常"),
    dict(etld="xx.kg", provider="DigitalPlat FreeDomain（EdgeAlphix LLC）", ns="是",
         cond="免费；申请需经 GitHub KYC 审批。" + DP_COND, apply=DP_APPLY, whois=NO_W, rdap=NO_R,
         tos=DP_TOS, priv=DP_PRIV,
         status="暂停新注册", cat="社区项目",
         note="上级 .kg；与 us.kg 同批于 2026-09 官方暂停新注册，现有域名解析正常"),

    # ===== 社区项目 =====
    dict(etld="is-a.dev", provider="is-a.dev（志愿者团队）", ns="是",
         cond=ISADEV_COND, apply="https://github.com/is-a-dev/register", whois=NO_W, rdap=NO_R,
         tos="https://is-a.dev/terms", priv="https://is-a.dev/terms（隐私条款含于服务条款 §9）",
         status="正常", cat="社区项目",
         note="支持 A/AAAA/CNAME/MX/NS/DS/SRV/TLSA/TXT/CAA/URL 等记录；仓库 2026-12 仍活跃"),
    dict(etld="js.org", provider="JS.ORG（js-org，Stefan Keim）", ns="否",
         cond=JSORG_COND, apply="https://github.com/js-org/js.org", whois=NO_W, rdap=NO_R,
         tos="https://js.org/terms.html", priv="https://js.org/privacy.html",
         status="正常", cat="社区项目",
         note="NS 委托机制（ns_active.js）存在但官方已停发新 NS 分配，常规仅 CNAME/A"),
    dict(etld="is-cool.dev", provider="Open Domains", ns="是",
         cond=OPENDOMAINS_COND, apply="https://open-domains.com/register", whois=NO_W,
         rdap="无（网页版 RDAP 格式查询工具：https://open-domains.com/rdap，非标准端点）",
         tos="https://open-domains.com/terms-of-service", priv="https://open-domains.com/privacy-policy",
         status="正常", cat="社区项目",
         note="2026 年已从 GitHub PR 迁移至自有平台 open-domains.com；条款 v2.2（2026-09-08 生效）"),

    # ===== YunoHost（公益自托管）=====
    dict(etld="noho.st", provider="YunoHost Project", ns="否",
         cond=YUNO_COND, apply="https://doc.yunohost.org/en/admin/tutorials/domains/dns_nohost_me",
         whois=NO_W, rdap=NO_R,
         tos="https://doc.yunohost.org/en/community/terms_of_services",
         priv="https://doc.yunohost.org/en/community/terms_of_services（隐私条款为 CGU 专节，无独立页面）",
         status="正常", cat="公益组织", note="YunoHost 名下另有 nohost.me、ynh.fr 同政策"),
    dict(etld="nohost.me", provider="YunoHost Project", ns="否",
         cond=YUNO_COND, apply="https://doc.yunohost.org/en/admin/tutorials/domains/dns_nohost_me",
         whois=NO_W, rdap=NO_R,
         tos="https://doc.yunohost.org/en/community/terms_of_services",
         priv="https://doc.yunohost.org/en/community/terms_of_services（隐私条款为 CGU 专节，无独立页面）",
         status="正常", cat="公益组织", note="安装向导中与 noho.st 同列"),
    dict(etld="ynh.fr", provider="YunoHost Project", ns="否",
         cond=YUNO_COND, apply="https://doc.yunohost.org/en/admin/tutorials/domains/dns_nohost_me",
         whois=NO_W, rdap=NO_R,
         tos="https://doc.yunohost.org/en/community/terms_of_services",
         priv="https://doc.yunohost.org/en/community/terms_of_services（隐私条款为 CGU 专节，无独立页面）",
         status="正常", cat="公益组织", note="法国后缀，安装向导中与 noho.st 同列"),

    # ===== Dynu（记录托管）=====
    dict(etld="dynu.net", provider="Dynu Systems, Inc.", ns="否",
         cond=DYNU_COND, apply="https://www.dynu.com/en-US/ControlPanel/AddDDNS", whois=NO_W, rdap=NO_R,
         tos="https://www.dynu.com/en-US/Legal/TermsOfUse", priv="https://www.dynu.com/en-US/Legal/PrivacyPolicy",
         status="正常", cat="动态 DNS",
         note="PSL 中 Dynu 名下共 28 个后缀（面板内可选），此处收录使用最广的 dynu.net 与 mywire.org"),
    dict(etld="mywire.org", provider="Dynu Systems, Inc.", ns="否",
         cond=DYNU_COND, apply="https://www.dynu.com/en-US/ControlPanel/AddDDNS", whois=NO_W, rdap=NO_R,
         tos="https://www.dynu.com/en-US/Legal/TermsOfUse", priv="https://www.dynu.com/en-US/Legal/PrivacyPolicy",
         status="正常", cat="动态 DNS", note="同 dynu.net"),

    # ===== No-IP（官方 FAQ 当前开放且 PSL 确认的 15 个后缀）=====
    *[
        dict(etld=s, provider="No-IP（Vitalwerks Internet Solutions, LLC）", ns="否",
             cond=NOIP_COND, apply="https://www.noip.com/sign-up", whois=NO_W, rdap=NO_R,
             tos="https://www.noip.com/legal/tos", priv="https://www.noip.com/legal/privacy",
             status="正常", cat="动态 DNS",
             note="免费主机名后缀之一；完整可选清单见官方 FAQ")
        for s in ["ddns.net", "hopto.org", "zapto.org", "bounceme.net", "sytes.net", "servegame.com",
                  "myftp.org", "myvnc.com", "onthewifi.com", "webhop.me", "ddnsking.com", "3utilities.com",
                  "serveblog.net", "serveminecraft.net", "redirectme.net"]
    ],

    # ===== dynv6（Digineo GmbH）=====
    *[
        dict(etld=s, provider="dynv6（Digineo GmbH）", ns="否",
             cond=DYNV6_COND, apply="https://dynv6.com/", whois=NO_W, rdap=NO_R,
             tos="https://dynv6.com/terms", priv="https://dynv6.com/data-privacy",
             status="正常", cat="动态 DNS", note="dynv6 免费可选后缀之一（PSL 同块共 6 个）")
        for s in ["dynv6.net", "dns.army", "dns.navy", "v6.army", "v6.navy", "v6.rocks"]
    ],

    # ===== deSEC =====
    dict(etld="dedyn.io", provider="deSEC e.V.（德国非营利协会）", ns="否",
         cond="免费（慈善非营利组织运营）；每账户限 1 个 dedyn.io 域名；要求安全委托：NS 指向 deSEC 并启用 DNSSEC，"
              "违反警告 4 周后删除；动态域名 6 个月未更新，将在警告 4 周后删除；"
              "⚠ 2026-09-21 起新注册暂停（滥用激增，官方公告明示不得发邮件求例外），已有域名不受影响，"
              "官方称拟年底前后带防滥用措施恢复。",
         apply="https://desec.io/signup", whois=NO_W, rdap=NO_R,
         tos="https://desec.io/terms", priv="https://desec.io/privacy-policy",
         status="暂停新注册", cat="公益组织",
         note="AG Berlin (Charlottenburg) VR 37525；自有域名托管服务不受暂停影响"),

    # ===== ClouDNS（17 个 cloudns.* 免费后缀）=====
    *[
        dict(etld=s, provider="ClouDNS（Cloud DNS Ltd）", ns="否",
             cond=CLOUDNS_COND, apply="https://www.cloudns.net/", whois=NO_W, rdap=NO_R,
             tos="https://www.cloudns.net/tos/", priv="https://www.cloudns.net/privacy-policy/",
             status="正常", cat="动态 DNS",
             note="免费 zone 可选共享后缀之一；PSL 同块另有 9 个配套后缀，面板可选性未逐一核实、暂不收录")
        for s in ["cloudns.asia", "cloudns.be", "cloudns.biz", "cloudns.cc", "cloudns.ch", "cloudns.cl",
                  "cloudns.club", "cloudns.cx", "cloudns.eu", "cloudns.in", "cloudns.info", "cloudns.nz",
                  "cloudns.org", "cloudns.ph", "cloudns.pro", "cloudns.pw", "cloudns.us"]
    ],

    # ===== DuckDNS =====
    dict(etld="duckdns.org", provider="DuckDNS（Duckbill Holdings (Canada) Ltd）", ns="否",
         cond="完全免费（捐赠 + Patreon 资助），OAuth 登录即开通（Google/GitHub/Twitter/Reddit）；"
              "仅支持 A/AAAA/TXT 三种记录（TXT 用于 Let's Encrypt DNS 验证）；"
              "无明确不活跃回收条款，隐私声明称用户与 DNS 条目均不活跃约一年后随年度数据清理删除。",
         apply="https://www.duckdns.org/", whois=NO_W, rdap=NO_R,
         tos="https://www.duckdns.org/tac.jsp", priv="https://www.duckdns.org/pp.jsp",
         status="正常", cat="动态 DNS", note="经典动态 DNS 服务；数量上限官方未公布"),
]

HEADERS = ["域名后缀", "提供商名称", "是否在PSL", "是否可以NS授权", "申请条件说明及续期",
           "申请网址", "Whois地址", "RDAP地址", "注册协议", "隐私协议",
           "当前状态", "类别", "备注", "登记日期"]


def main():
    # 去重校验
    seen = set()
    for d in DOMAINS:
        if d["etld"] in seen:
            raise SystemExit(f"重复后缀：{d['etld']}")
        seen.add(d["etld"])

    wb = Workbook()
    ws = wb.active
    ws.title = "免费域名"

    last_col = len(HEADERS) + 1  # 从 B 列（2）开始
    setup_sheet(ws, title="Awesome Free Domain List — PSL 免费域名目录", last_col=last_col)

    # 副标题（第 3 行）
    sub = ws.cell(row=3, column=2,
                  value=f"全部后缀经人工逐项核验（PSL 官方文件 + 提供商官方页面 + Whois/RDAP 端点实测）· 核验日期 {VERIFY_DATE} · "
                        "awesomefreedomainlist.bg5.net")
    sub.font = font_caption()
    ws.row_dimensions[3].height = 14

    # 表头（第 4 行）
    for col_idx, header in enumerate(HEADERS, start=2):
        ws.cell(row=4, column=col_idx, value=header)
    style_header_row(ws, row_num=4, col_start=2, col_end=last_col)

    # 数据行（第 5 行起）
    for i, d in enumerate(DOMAINS):
        row_num = 5 + i
        values = [d["etld"], d["provider"], "是", d["ns"], d["cond"], d["apply"],
                  d["whois"], d["rdap"], d["tos"], d["priv"],
                  d["status"], d["cat"], d.get("note", ""), VERIFY_DATE]
        for col_idx, value in enumerate(values, start=2):
            ws.cell(row=row_num, column=col_idx, value=value)
        style_data_row(ws, row_num=row_num, col_start=2, col_end=last_col, row_index=i)
        # 后缀列用等宽感的强调色、日期列居中
        ws.cell(row=row_num, column=2).font = Font(name=FONT_NAME, size=11, color=PRIMARY, bold=HEADER_BOLD)
        ws.cell(row=row_num, column=2).alignment = Alignment(horizontal="left", vertical="center")
        ws.cell(row=row_num, column=15).alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.cell(row=row_num, column=4).alignment = Alignment(horizontal="center", vertical="center")
        ws.cell(row=row_num, column=5).alignment = Alignment(horizontal="center", vertical="center")
        ws.cell(row=row_num, column=12).alignment = Alignment(horizontal="center", vertical="center")
        ws.cell(row=row_num, column=13).alignment = Alignment(horizontal="center", vertical="center")
        # 状态列语义色（仅用强调色，遵守三色纪律）
        status_cell = ws.cell(row=row_num, column=12)
        if "正常" not in str(status_cell.value):
            status_cell.font = Font(name=FONT_NAME, size=11, color=ACCENT_WARNING)

    # 尾注（数据行后空 2 行）
    note_row = 5 + len(DOMAINS) + 1
    notes = [
        "数据来源：① PSL 官方文件 https://publicsuffix.org/list/public_suffix_list.dat（PRIVATE 分区逐条 grep 确认）；"
        "② 各提供商官网/官方文档/官方 GitHub 组织；③ Whois 服务器与 RDAP 端点于核验日期实测。",
        "「无」表示经实测不存在公开可用的 Whois/RDAP 查询渠道（三级共享子域名通常不提供）。",
        "co.pl 曾长期免费，2026 年已转为付费注册（Aftermarket.pl 运营，约 11.01 PLN/年含税），"
        "不符合「免费」标准，故未收录。",
        "站点：https://awesomefreedomainlist.bg5.net · 仓库：https://github.com/Travisun/awesome-free-domain-list · "
        "更新请编辑 scripts/gen-xlsx.py 后重新生成本 Excel。",
    ]
    for j, text in enumerate(notes):
        c = ws.cell(row=note_row + j, column=2, value=text)
        c.font = font_caption()
        c.alignment = Alignment(horizontal="left", vertical="center")

    # 自适应列宽 + 行高（防止文本裁剪，必须此顺序）
    auto_fit_columns(ws, min_width=8, max_width=42, header_row=4, data_start_row=5)
    auto_fit_row_heights(ws, header_row=4, data_start_row=5)
    ws.freeze_panes = "C5"

    # 第二个表：数据说明
    ws2 = wb.create_sheet("数据说明")
    dict_rows = [
        ["字段", "说明"],
        ["域名后缀 (eTLD)", "PSL 私有分区（PRIVATE）中收录、且当前可（或曾可）免费注册的后缀"],
        ["提供商名称", "运营方 / 组织（以官网页脚、条款主体或 PSL 提交注释为准）"],
        ["是否在PSL", "对照官方 public_suffix_list.dat 逐条 grep 确认，全部为「是」"],
        ["是否可以NS授权", "「是」= 可把子域名委托给自己的权威 NS；「否」= 仅能在提供商面板添加记录"],
        ["申请条件说明及续期", "账户要求、审批流程、数量限制、续期/回收政策（含时效性警告）"],
        ["申请网址", "注册入口（官方）"],
        ["Whois地址", "可用的 Whois 查询渠道；经实测不存在则标「无」"],
        ["RDAP地址", "可用的 RDAP 端点；经实测不存在则标「无」（附替代查询工具时注明）"],
        ["注册协议", "服务条款 / 章程官方链接"],
        ["隐私协议", "隐私政策官方链接；无独立页面时注明所在位置"],
        ["当前状态", "正常 / 暂停新注册（含原因）， amber 色标注"],
        ["类别", "公益组织 / 社区项目 / 动态 DNS"],
        ["备注", "注册局归属、机制细节、收录范围说明"],
        ["登记日期", "本列表最近一次逐项核验并收录的日期（2026-12-07）"],
    ]
    last_col2 = 3
    setup_sheet(ws2, title="字段说明与核验方法", last_col=last_col2)
    for col_idx, header in enumerate(dict_rows[0], start=2):
        ws2.cell(row=4, column=col_idx, value=header)
    style_header_row(ws2, row_num=4, col_start=2, col_end=last_col2)
    for i, row in enumerate(dict_rows[1:]):
        row_num = 5 + i
        for col_idx, value in enumerate(row, start=2):
            ws2.cell(row=row_num, column=col_idx, value=value)
        style_data_row(ws2, row_num=row_num, col_start=2, col_end=last_col2, row_index=i)
    auto_fit_columns(ws2, min_width=10, max_width=60, header_row=4, data_start_row=5)
    auto_fit_row_heights(ws2, header_row=4, data_start_row=5)

    wb.properties.creator = "Z.ai"
    out = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "data", "free-domains.xlsx")
    os.makedirs(os.path.dirname(out), exist_ok=True)
    wb.save(out)
    print(f"✓ 已生成 {os.path.abspath(out)}（{len(DOMAINS)} 个后缀）")


if __name__ == "__main__":
    main()
