# excel-reconcile · 本地 Excel 对账工具

[![CI](https://github.com/ggd180792-a11y/excel-reconcile/actions/workflows/ci.yml/badge.svg)](https://github.com/ggd180792-a11y/excel-reconcile/actions/workflows/ci.yml)
[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](LICENSE)
[![Python](https://img.shields.io/badge/python-%3E%3D3.10-blue.svg)](pyproject.toml)

银行流水和账本对不上？这个工具在本机把两张表逐笔勾对：哪些对上了、哪些没对上、哪些疑似重复、哪笔流水拆成了几张发票，一份报告说清。

## 🔒 先说隐私（财务数据不是小事）

- **纯本地运行**：没有服务器、没有账号、没有云端。断网照样用。
- **零网络代码**：源码里不存在任何联网模块，而且有一项自动化测试每次扫描全部源码，出现网络导入就直接失败——不是口头承诺，你可以自己跑 `pytest` 验证。
- **零遥测**：不收集、不上报、不检查更新。
- **控制台只报数量**，不打印对方名称/摘要/账号；报错也不回显你的数据行。
- **报告可脱敏**：`--mask` 打码对方名称与账号类数字；`--no-report-names` 连对方名称和文件名都不进报告，只留文件 SHA-256 指纹。
- **审计指纹**：报告记录工具版本、参数和两个输入文件的 SHA-256，复核时能确认对的是哪份文件。

细节见 [PRIVACY.md](PRIVACY.md) 和 [SECURITY.md](SECURITY.md)。

## English summary

`excel-reconcile` is a local-only reconciliation tool for bank statements
vs ledgers (`.xlsx` / `.csv`). It auto-detects Chinese and English headers
（日期/金额/摘要/对方/余额/发票号， debit/credit columns, title rows above
the real header), normalises dates and amounts, and matches in passes:
exact date+amount → amount within a date window → amount within a
tolerance → one-to-many split/combined groups (bounded). Summary-text
similarity breaks ties between equal amounts and every match carries a
plain-language explanation. It also flags duplicates, duplicated
voucher/invoice numbers, and running-balance breaks. Reports can be
masked and carry SHA-256 fingerprints of the inputs for audit.
**No network code at all** — enforced by an automated source-scan test.
Your financial data never leaves your machine.

## 用法

### Windows（不用装 Python）

下载发布页的 `excel-reconcile.exe`（核对附带的 SHA-256 后运行）：

- **双击** → 打开图形界面，选两个文件，点「开始对账」（默认脱敏）。
- **把银行流水和账本两个文件一起拖到 exe 图标上** → 直接在当前目录生成 `对账报告.xlsx`。

自己打包：`.\build_windows.ps1`（PyInstaller 单文件，脚本公开可查）。

### 命令行（Python ≥ 3.10，唯一依赖 openpyxl）

```bash
pip install .   # 或发布后 pip install excel-reconcile
excel-reconcile 银行流水.xlsx 账本.csv
excel-reconcile bank.xlsx ledger.xlsx -o 12月对账报告.xlsx \
    --window 5 --tolerance 0.05 --mask
excel-reconcile --gui        # 图形界面
```

| 选项 | 作用 |
|---|---|
| `--window N` | 金额相同、日期相差 ≤ N 天也算匹配（默认 3，处理跨日记账） |
| `--tolerance X` | 金额差 ≤ X 元也算匹配（默认 0，如手续费差几分填 `0.05`） |
| `--mask` | 报告脱敏：对方名称、账号类数字、凭证/发票号打码 |
| `--no-report-names` | 报告不含对方名称和输入文件名，只留 SHA-256 |
| `--no-groups` / `--max-group N` | 关闭/限制一对多合并拆分匹配（默认开，一组最多 4 笔） |
| `--config 文件.json` | 自定义列名映射与默认参数（见 `examples/config.example.json`） |
| `--sheet 名称` / `--bank-sheet` / `--ledger-sheet` | xlsx 多工作表时选表（`#2` = 第 2 个表） |
| `--header-row N` / `--bank-header-row` / `--ledger-header-row` | 手动指定表头行（标题行很多时用） |

先拿合成样例试一下（仓库自带，无真实数据）：

```bash
excel-reconcile examples/bank_sample.xlsx examples/ledger_sample.xlsx \
    --tolerance 0.05 --mask -o /tmp/报告.xlsx
# 样例也可重新生成：python examples/make_sample_data.py /tmp/sample
# 预期：精确8 窗口2 容差1 合并拆分1组 银行未匹配3 账本未匹配2
#       疑似重复2 重复凭证2 余额不连续0
```

## 报告内容（9 个工作表）

汇总 / 已匹配（带金额差、摘要相似度和匹配说明）/ 合并拆分匹配 /
银行未匹配 / 账本未匹配 / 疑似重复 / 重复凭证发票 / 余额检查 / 审计信息。

## 表头识别

自动识别（中英文均可，表头上方有标题行/账号行也能找到真正的表头）：

| 字段 | 可识别的表头 |
|---|---|
| 日期 | 日期、交易日期、记账日期、发生日期、凭证日期、date |
| 金额 | 金额、交易金额、发生额、amount（或 借方/贷方、支出/收入、debit/credit 两列） |
| 摘要 | 摘要、用途、备注、说明、description |
| 对方 | 对方、对方户名、户名、counterparty、payee |
| 凭证号 | 凭证号、流水号、单号、reference |
| 发票号 | 发票号、发票号码、invoice |
| 余额 | 余额、账户余额、balance（用于余额连续性检查） |

识别不了的导出格式，用 `--config` 把你的列名映射过来，不用改源文件。
金额支持千分位、负号、会计括号负数 `(1,000.00)`、`¥` 和 `元` 后缀；
日期支持 `2026-12-01`、`2026/12/1`、`20261201`、`2026年12月1日` 等格式；
CSV 支持 UTF-8 和 GB18030 编码。

## 匹配规则

1. **精确匹配**：日期和金额都一致。
2. **窗口匹配**：金额一致、日期相差在窗口内。
3. **容差匹配**：金额差在容差内（手续费、四舍五入差）。
4. **合并/拆分匹配**：一笔流水 = 多笔账本（拆发票），或多笔流水 = 一笔账本；有界搜索（同号、同方向、日期在窗口内、一组 ≤ `--max-group` 笔），不会乱凑。
5. 同金额多笔竞争时，**摘要/对方相似度高者优先**；凭证号或发票号相同直接判为最可信。
6. 一对一勾对，同一笔不会被重复匹配；每笔匹配都带说明列，方便人工复核。
7. 额外检查：同日同额同摘要疑似重复、凭证/发票号重复、余额不连续（导出漏行/重行常见信号）。

![演示报告（合成数据，已脱敏）](docs/demo-report.png)

*上图由合成样例实际跑出的报告渲染（`docs/make_demo_image.py` 可复现），不是界面示意图。*

## 路线图

- [ ] 常见银行导出格式预设（工行/建行/农行/招行…）
- [ ] 未匹配项的「最像的候选」建议列
- [ ] 多币种与汇率列
- [ ] macOS/Linux 单文件包

欢迎提 Issue 和 PR，见 [CONTRIBUTING.md](CONTRIBUTING.md)
（只贴**表头行**并脱敏，不要贴数据行，更不要上传真实财务数据）。
版本记录见 [CHANGELOG.md](CHANGELOG.md)。

## License

MIT
