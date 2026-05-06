# 脱敏样例数据

本目录提供一套可用于理解和调试主流程的最小脱敏输入数据。

主流程脚本是：

- `filter.py`
- `dept_filter.py`

`analyze.py`、`classify_entry.py`、`standardize_members.py` 是临时处理脚本，不作为当前主流程的核心入口。

## 文件说明

`samples/input/` 下包含 `filter.py` 启动所需的最小 Excel 输入：

- `issues.xlsx`
- `pr.xlsx`
- `black-standard.xlsx`
- `entry-classified-standard.xlsx`
- `Gitcode.xlsx`
- `stuff-company.xlsx`

样例覆盖以下分支：

- 已备案华为员工：`alice`
- entry 外通过邮箱识别为华为员工：`bob`
- 外包账号：`carolwx`
- 纯外部账号：`outsider`
- 无邮箱匹配账号：`noemail`
- 黑名单账号：`oldblack`

## 使用方式

不要直接把真实 `input/` 覆盖掉。建议在临时目录里复制样例后运行：

```bash
mkdir -p input
cp samples/input/*.xlsx input/
python filter.py
```

样例没有提供真实的 `stuff-search.xls` 宏模板。缺少该模板时，`filter.py` 会跳过 `stuff-search-*.xls` 写入；因此这套样例主要用于验证 `filter.py` 的分类、统计和 `output/process_data/filter/` 输出。

如需继续验证 `dept_filter.py`，需要补入真实 `input/stuff-search.xls` 模板，并在 `filter.py` 生成 `output/process_data/filter/summary/stuff-search-issue.xls` 和 `output/process_data/filter/summary/stuff-search-pr.xls` 后手动执行宏查询并保存。`dept_filter.py` 会输出最终评奖明细和 `cann_data` 输入到 `output/key_data/`，并同步到 `cann_data/`。过程数据会保存在 `output/process_data/dept_filter/`。
