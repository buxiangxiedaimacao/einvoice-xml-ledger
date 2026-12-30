# EInvoice Ledger CLI — 数电发票 XML 批量查重与 Excel 安全台账导出

> **免安装浏览器零上传沙盒**：[https://xiaofuqi.me/invoice/](https://xiaofuqi.me/invoice/)  
> **Zero-upload browser workbench**: [https://xiaofuqi.me/invoice/](https://xiaofuqi.me/invoice/)

年底报销季整理数电发票，常见的麻烦就那几件：

- 税务局平台和各家 SaaS 只给了 `.xml` / `.pdf`，用 Excel 直接双击 `.xml` 满屏都是标签树，手工贴数字又慢又容易看串行；
- 20 位全电发票号码写进普通 `.csv` 后，Excel 一双击就变成 `2.6312E+19`，后几位精度直接丢失，财务拿去核验对不上号；
- 同一张滴滴或酒店电子票，邮件里下一次、App 里又下一次，文件名改成 `打车1.xml` 和 `补票.xml` 后肉眼根本分不出，交上去因为重复报销被打回重贴；
- 几十张小额票用浮点加总容易多出或少掉一分钱，抬头漏写税号或开成“个人”也是退单重灾区。

Year-end reimbursement with Chinese digital e-invoices (`数电发票`) usually runs into the same practical snags: raw `<EInvoice>` XML tags don't open cleanly in Excel, 20-digit invoice numbers get truncated into `2.6312E+19`, renamed duplicate downloads slip past manual checks, and buyer name/tax ID typos lead to rejected expense sheets.

---

## 不想装 Node？直接用浏览器本地沙盒

如果不想配命令行环境，直接打开浏览器工作台（响应头强制启用 `CSP connect-src 'none'`，文件只在本地浏览器内存中解析，不向服务器上传字节）：

**[https://xiaofuqi.me/invoice/](https://xiaofuqi.me/invoice/)**

For a zero-install GUI running strictly in local browser memory with `CSP connect-src 'none'`, visit [https://xiaofuqi.me/invoice/](https://xiaofuqi.me/invoice/).

---

## CLI 快速开始（Node.js 22+ 零外部依赖）

本仓库内的 `einvoice-ledger-cli.mjs` 仅使用 Node.js 内置模块（`fs`、`os`、`path`、`assert`），无第三方 npm 依赖。

```bash
# 1) 语法校验与内置自检（在系统临时目录生成 <EInvoice> 与 <FP> 测试样本并自动清理）
node --check einvoice-ledger-cli.mjs
node einvoice-ledger-cli.mjs --self-test

# 2) 递归扫描文件夹，校验公司抬头与税号，导出主台账 + 明细表
node einvoice-ledger-cli.mjs ./2026-报销发票目录 \
  --buyer-name "示例科技有限公司" \
  --buyer-tax-id "91110108MA0012345X" \
  --history ./上月已报销台账.csv \
  --out ./ledger.csv \
  --items ./items.csv

# 3) 输出结构化 JSON 供脚本二次处理
node einvoice-ledger-cli.mjs ./2026-报销发票目录 --json
```

### 实际做到的功能边界

- **格式兼容**：递归读取目录下所有 `.xml`，兼容国税标准 `<EInvoice>`（含 `<IssuItemInformation>` 明细、`<TaxSupervisionInfo>` 20 位票号及可选命名空间前缀）以及常见传统 `<FP>` / `<Invoice>` XML；识别 UTF-8（含 BOM）、UTF-16 及 GBK/GB18030 自动回退，标签栈校验截断 XML，不展开外部 DTD 实体。
- **整数“分”精确汇总**：金额统一以 `BigInt` 整数“分”累加（支持红字负数发票），避免 IEEE 754 浮点误差；分别输出全量汇总（Gross）、去重汇总（Deduped）与核验可报销汇总（Reimbursable）。
- **双层防重报**：同一批内按 20 位全电票号（传统票按 `发票代码-发票号码`）去重，改文件名也会被拦下（标记 `DUPLICATE_BATCH`）；传入 `--history` 后可比对历史已报台账 CSV（自动拆解 Excel 的 `="2631..."` 文本防失真包装），拦截跨月重报（标记 `DUPLICATE_HISTORY`）。
- **Excel 友好与防注入导出**：导出的 CSV 自动带 UTF-8 BOM 与 CRLF 换行；对纯字母数字且含 8 位以上数字的发票号、代码与税号写入 `="2631..."` 防止科学计数法截断；对其余以 `=`, `+`, `-`, `@`, `\t`, `\r` 开头的文本单元格前置 `'` 防止公式注入，金额列保留纯数字以便 Excel 直接 `SUM()`。

---

## 客观局限说明

- 本 CLI 仅解析 XML 格式电子发票，不内置 PDF 文本抽取或 OCR；只有 PDF 的场景请回税务平台下载原版 XML 或使用人工核对。
- 本脚本只做本地台账整理与规则核验，不连接税务总局查验接口，也不替代发票真伪查验或会计入账审核。

---

## 配套本地优先工具 / Related Offline Tools

| 工具 | 适用场景 | 入口 |
| :--- | :--- | :--- |
| **SafeMask Pro · 零信盾** | 把合同、报表或台账摘要喂给 AI 审账前，先在本地把税号、银行卡、手机号与公司名替换成占位符，回复后再容错还原 | [xiaofuqi.me/safemask/](https://xiaofuqi.me/safemask/) |
| **PixelQuota Pro · 限流盾** | 报销系统/差旅凭证截图上传卡大小？按目标 KB 压缩并批量打斜纹防盗用水印 | [xiaofuqi.me/pixel/](https://xiaofuqi.me/pixel/) |
| **DocXRay · 文件隐私透视** | 发送标书与简历前清理 `.docx/.xlsx` 隐藏作者、未接受修订底稿与图片 EXIF | [xiaofuqi.me/xray/](https://xiaofuqi.me/xray/) |
| **离线买断合集** | 单文件离线 HTML + 浏览器插件一次买断，无月费订阅 | [xiaofuqi.me/buy/](https://xiaofuqi.me/buy/) |

## License

MIT License — see [LICENSE](./LICENSE).
