# 参与贡献 / Contributing

欢迎 Issue 和 PR，尤其是识别不了的银行/财务软件导出格式。

## ⚠️ 第一条规矩：不要放真实财务数据

- Issue、PR、测试、截图里**只许用合成数据**（编造的名称、金额、账号）。
- 报告格式识别问题时，只贴**表头行**（列名），不要贴数据行。
- 本项目的立身之本是「数据不出本机」，贡献也不能破例。

## 开发环境

```bash
git clone https://github.com/ggd180792-a11y/excel-reconcile.git
cd excel-reconcile
python -m venv .venv && source .venv/bin/activate   # Windows: .venv\Scripts\activate
pip install -e ".[dev]"
pytest -q
```

Python ≥ 3.10，唯一运行时依赖 openpyxl。不要新增运行时依赖，
除非先在 Issue 里讨论——依赖越少，会计越敢在财务电脑上装。

## 硬性要求

1. **零网络**：源码不得出现 socket/urllib/requests/http 等联网导入，
   `tests/test_privacy.py` 会扫描全部源码，出现即失败。不要绕过它。
2. **控制台只报数量**，不打印对方名称/摘要/账号；报错不回显数据行。
3. 新功能带测试，测试数据必须是合成的（参考 `examples/make_sample_data.py`）。
4. 匹配规则改动要在 PR 里写清：什么情况会多匹配/少匹配，
   最好给一个合成的 before/after 例子。误匹配比漏匹配更危险——
   宁可留给人工复核，也不要乱凑。

## 提交流程

1. 先开 Issue 说清问题/想法（小修可以直接 PR）。
2. 分支名随意，提交信息写清做了什么。
3. CI 会在 Python 3.10/3.11/3.12 上跑全部测试 + 合成样例冒烟。
4. 改了用户可见行为，同步更新 README 和 CHANGELOG 的 Unreleased 段。

## 特别欢迎的贡献

- 各银行/财务软件导出格式的表头别名（只给列名即可）
- 未匹配项「最像的候选」建议
- 多币种与汇率列
- macOS/Linux 打包验证
