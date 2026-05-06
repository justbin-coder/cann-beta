# 开源社区活动数据处理流程

> 当前主流程处理脚本是 `filter.py` 和 `dept_filter.py`。
> `analyze.py`、`classify_entry.py`、`standardize_members.py` 属于临时处理或辅助脚本，不作为主流程入口。

## 整体流程

```
issues.xlsx / pr.xlsx
        ↓
   filter.py          ← 分类识别，生成可参评人员名单（过程输出到 output/process_data/filter）
        ↓
  执行 stuff-search 宏（手动，2个文件）
        ↓
  dept_filter.py      ← 四级部门筛选，输出最终评奖明细与 cann_data 输入（关键输出到 output/key_data）
```

---

## 输出目录约定

### 关键数据（优先看这里）

`output/key_data/` 是最终交付目录，业务复核、人工评奖、看板展示优先使用这里的数据。

| 文件 | 内容 |
|------|------|
| `output/key_data/eligible-huawei-owned-issue.xlsx` | 最终可参评 Issue 原始维度明细，追加姓名、工号、邮箱、四级部门、五级部门等属性 |
| `output/key_data/eligible-huawei-owned-pr.xlsx` | 最终可参评合入 PR 原始维度明细，追加姓名、工号、邮箱、四级部门、五级部门等属性 |
| `output/key_data/final-summary.txt` | 最终汇报摘要，直接可复制到周报 / 汇报材料 |
| `output/key_data/final-summary.csv` | 最终汇报摘要的结构化版本，便于二次处理 |
| `output/key_data/final-summary.xlsx` | 最终汇报摘要的 Excel 版，便于人工查看 |
| `output/key_data/cann_data/data.csv` | 看板指标数据（第一列为语义化属性名） |
| `output/key_data/cann_data/charts-issue-dept.csv` | 可参评 Issue 按四级部门统计的贡献来源分布 |
| `output/key_data/cann_data/charts-pr-dept.csv` | 可参评 PR 按四级部门统计的贡献来源分布 |

`dept_filter.py` 还会把 `output/key_data/cann_data/` 下的 CSV 同步到 `cann_data/`，供静态 HTML 看板直接使用。
汇报摘要文件（`final-summary.txt/csv/xlsx`）仅输出到 `output/key_data/`，不再同步到 `cann_data/`。
这些 CSV 默认以 `utf-8-sig` 写出，Excel 直接打开不会乱码。

### 过程数据（排查时再看）

`output/process_data/` 保存脚本运行过程中的中间文件、宏输入、筛选命中记录和快照。

| 目录 | 内容 |
|------|------|
| `output/process_data/filter/` | `filter.py` 的分类结果、宏查询输入、阶段统计 |
| `output/process_data/dept_filter/` | `dept_filter.py` 的部门过滤过程文件、命中明细、黑名单和 entry 快照 |

---

## filter.py

**输入**：`input/` 下的原始数据文件

**处理步骤**：

1. **entry 分流** — 历史备案人员（entry-huawei）直接走 entry 通道，其余走邮箱匹配
2. **邮箱匹配分类** — entry 外人员通过 stuff-company / Gitcode 查邮箱，按后缀分为：
   - GitCode 邮箱优先取 `已绑定的华为邮箱`，为空时使用 `申请人邮箱` 兜底
   - 华为自有（@huawei / @hisilicon）
   - 非华为外包（@h-partners）
   - 纯外部（其他有邮箱 + 无匹配，合并）
3. **黑名单预筛** — 对识别出的华为人员去除上期黑名单，raw 文件保存去除后结果
4. **外包增量写回** — 新识别的外包人员 ID 追加到 entry-wx

**关键输出**：

这些都是过程数据，主要供 `dept_filter.py` 继续处理或人工排查使用。

| 文件 | 内容 |
|------|------|
| `output/process_data/filter/raw/huawei-issue/pr-raw.xlsx` | 华为自有员工明细（已去黑名单，尚未做本期部门过滤） |
| `output/process_data/filter/raw/external-wx-issue/pr-raw.xlsx` | 识别为外包员工的 Issue / PR 明细 |
| `output/process_data/filter/raw/external-pure-issue/pr-raw.xlsx` | 纯外部人员 Issue / PR 明细 |
| `output/process_data/filter/summary/stuff-search-issue.xls` | 待宏查询：所有华为 issue 参与人 |
| `output/process_data/filter/summary/stuff-search-pr.xls` | 待宏查询：**PR 已合入**的华为人员 |
| `output/process_data/filter/summary/huawei-issue/pr-summary.xlsx` | 与 stuff-search 文件按行对齐的华为人员汇总 |
| `output/process_data/filter/metrics/filter-metrics.csv` | filter 阶段机器可读统计指标，供 `dept_filter.py` 收口 |
| `output/process_data/filter/review/filter-statistics.xlsx` | filter 阶段人工复核统计表 |
| `output/process_data/filter/review/anomaly-gitcode-no-usable-email.xlsx` | GitCode 账号存在，但 `已绑定的华为邮箱` 和 `申请人邮箱` 都为空，无法作为邮箱映射来源 |

**控制台关键数据**：
- 内部 / 外部贡献率
- 黑名单预筛前后华为数量对比
- **可参与内测评选**：华为自有（去黑名单·去外包），Issue 全量 + PR 已合入

---

## 手动步骤（两者之间必须完成）

1. 打开 `output/process_data/filter/summary/stuff-search-issue.xls` → 点击【查询】→ 保存
2. 打开 `output/process_data/filter/summary/stuff-search-pr.xls` → 点击【查询】→ 保存

---

## dept_filter.py

**输入**：filter.py 输出 + 宏执行结果（stuff-search 返回姓名/工号/部门）

**处理步骤**：

1. **执行前展示** — 显示当前可参评基线（华为自有·去黑名单·去外包）
2. **关键字输入** — 输入四级部门关键字（空格分隔），识别需屏蔽的部门人员
3. **新增黑名单** — stuff-search 返回 OK 且四级部门命中关键字 → 写入 black-form
4. **存量 entry 合规扫描** — 扫描 entry-huawei 历史数据，命中关键字的条目移除并加入黑名单
5. **属性补充** — 将姓名 / 工号 / 四级部门 / 五级部门 回填到 raw 文件
6. **增量记录保存** — 本期关键字命中的 issue / PR 明细另存（带时间戳）
7. **entry 写回** — 本期有效华为人员写入 entry-huawei 备案
8. **执行后展示** — 更新后的可参评数据（去除本期新增黑名单后）

**关键输出**：

`dept_filter.py` 的最终业务输出在 `output/key_data/`，过程输出在 `output/process_data/dept_filter/`。

| 文件 | 内容 |
|------|------|
| `output/key_data/eligible-huawei-owned-issue.xlsx` | 最终可参评 Issue 原始维度明细，追加人员属性 |
| `output/key_data/eligible-huawei-owned-pr.xlsx` | 最终可参评合入 PR 原始维度明细，追加人员属性 |
| `output/key_data/final-summary.txt` | 最终汇报摘要 |
| `output/key_data/final-summary.csv` | 最终汇报摘要结构化文件 |
| `output/key_data/final-summary.xlsx` | 最终汇报摘要 Excel |
| `output/key_data/final-metrics.xlsx` | 最终统计指标留档 |
| `output/key_data/cann_data/data.csv` | 看板指标数据 |
| `output/key_data/cann_data/charts-issue-dept.csv` | 可参评 Issue 贡献来源四级部门分布 |
| `output/key_data/cann_data/charts-pr-dept.csv` | 可参评 PR 贡献来源四级部门分布 |
| `output/process_data/dept_filter/raw/dept-keyword-issue/pr-{日期}.xlsx` | 本期部门关键字命中的增量记录 |
| `output/process_data/dept_filter/raw/huawei-issue/pr-raw-filtered.xlsx` | 部门过滤后的华为自有员工 raw 明细 |
| `output/process_data/dept_filter/snapshots/black-form-{关键字}.xlsx` | 本期合并后黑名单快照（原始 black-form.xlsx 不修改） |
| `output/process_data/dept_filter/snapshots/entry-huawei-{关键字}.xlsx` | 本期合并后 entry-huawei 快照（原始 entry-classified.xlsx 不修改） |

**控制台关键数据**：
- 本次关键字命中黑名单人数，涉及 issue / PR 条数
- 更新后华为可参评：Issue 条数（涉及人数）/ PR 已合入条数（涉及人数）
