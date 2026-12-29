# Changelog

格式参考 [Keep a Changelog](https://keepachangelog.com/zh-CN/1.1.0/)，
版本号遵循语义化版本。

## [Unreleased]

## [0.3.0] - 2026-12-29

### Added
- `--sheet` / `--bank-sheet` / `--ledger-sheet`：xlsx 多工作表时选表
  （表名，或 `#2` 表示第 2 个表）；配置文件支持同名字段。
- `--header-row` / `--bank-header-row` / `--ledger-header-row`：
  手动指定表头行（1 起），标题行超过 10 行或有仿真行时用。
- `examples/bank_sample.xlsx`、`examples/ledger_sample.xlsx`：
  合成样例直接随仓库提供，克隆下来就能试（无真实数据）。
- `docs/demo-report.png`：合成数据生成的演示报告图。
- GitHub Actions CI（Python 3.10–3.12，含无网络源码扫描测试与
  合成样例冒烟）、Issue/PR 模板（带隐私警告）、CONTRIBUTING。

### Changed
- 审计信息记录所选工作表与表头行，便于复核。

## [0.2.0] - 2026-12-29

### Added
- 隐私：`--mask` 报告脱敏、`--no-report-names`、审计页 SHA-256 指纹、
  无网络源码扫描测试、PRIVACY.md / SECURITY.md。
- `--tolerance` 金额容差匹配；摘要/对方相似度打破同金额竞争，
  每笔匹配带中文说明。
- 一对多合并/拆分匹配（有界）；余额连续性检查；
  重复凭证号/发票号检测。
- `--config` JSON 自定义列名映射与默认参数。
- Tkinter 图形界面（默认脱敏）；Windows 单文件 exe 打包脚本
  （拖拽两个文件直接出报告）。

## [0.1.0] - 2026-12-29

### Added
- 首版：xlsx/csv 读取，中英文表头自动识别（标题行在表头上方也可），
  日期/金额归一化，精确 + 日期窗口两轮一对一匹配，
  疑似重复检测，xlsx 报告。纯本地、零网络。
