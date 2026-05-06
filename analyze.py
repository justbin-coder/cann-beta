"""
analyze.py  开源社区数据分析报告（单期执行，多期积累趋势）

前置条件（filter.py + dept_filter.py 已执行）：
  output/raw/huawei-issue-raw-filtered.xlsx  （或 -raw.xlsx fallback）
  output/raw/huawei-pr-raw-filtered.xlsx
  output/raw/external-wx-issue-raw.xlsx
  output/raw/external-wx-pr-raw.xlsx
  input/pr.xlsx                              （原始全量，计算外包 PR 合入率）

输出：
  output/analysis/analysis-{period}.xlsx    ← 本期分析报告
  output/analysis/trend-history.xlsx        ← 多期趋势快照（不存在则自动创建）
"""

import pandas as pd
from pathlib import Path
from datetime import datetime

# ── 路径配置 ──────────────────────────────────────────────────────────────────
BASE_DIR     = Path(__file__).parent
RAW_DIR      = BASE_DIR / "output" / "raw"
INPUT_DIR    = BASE_DIR / "input"
ANALYSIS_DIR = BASE_DIR / "output" / "analysis"
ANALYSIS_DIR.mkdir(parents=True, exist_ok=True)

TREND_FILE = ANALYSIS_DIR / "trend-history.xlsx"

# Issue 状态中视为"未解决/进行中"的值（其余均视为已解决）
OPEN_STATUSES = {"open", "打开", "待处理", "新建", "进行中"}


# ── 工具函数 ──────────────────────────────────────────────────────────────────
def norm(val) -> str:
    return str(val).strip() if not pd.isna(val) else ""


def unique_ids(df: pd.DataFrame, col: str) -> set:
    if df.empty or col not in df.columns:
        return set()
    return {v for v in df[col].apply(norm) if v}


def safe_int_col(df: pd.DataFrame, col: str) -> pd.Series:
    if col not in df.columns:
        return pd.Series(0, index=df.index)
    return pd.to_numeric(df[col], errors="coerce").fillna(0).astype(int)


def resolve_rate(df: pd.DataFrame) -> tuple:
    """返回 (resolved_cnt, total_cnt, rate_str)"""
    if df.empty or "Issue状态" not in df.columns:
        return 0, 0, "N/A"
    total = len(df)
    resolved = df["Issue状态"].apply(
        lambda v: str(v).strip().lower() not in OPEN_STATUSES and not pd.isna(v)
    ).sum()
    return int(resolved), total, f"{resolved/total:.1%}" if total else "N/A"


def dist_table(df: pd.DataFrame, col: str, col_label: str, top: int = None) -> pd.DataFrame:
    """列值频次分布表，含占比列。"""
    if df.empty or col not in df.columns:
        return pd.DataFrame()
    vc = df[col].apply(norm).replace("", "未知").value_counts()
    if top:
        vc = vc.head(top)
    total = vc.sum()
    out = vc.reset_index()
    out.columns = [col_label, "数量"]
    out["占比"] = (out["数量"] / total).map(lambda x: f"{x:.1%}")
    return out


def load_raw(filtered: Path, fallback: Path, label: str) -> pd.DataFrame:
    """优先读取 filtered 版本，否则 fallback。"""
    if filtered.exists():
        df = pd.read_excel(filtered)
        print(f"  [{label}] {filtered.name}  ({len(df)} 行)")
    elif fallback.exists():
        df = pd.read_excel(fallback)
        print(f"  [{label}] {fallback.name}（filtered 不存在，已 fallback）  ({len(df)} 行)")
    else:
        print(f"  ⚠️  [{label}] 文件不存在，返回空表")
        df = pd.DataFrame()
    return df


def write_tables(writer, sheet_name: str, sections: list) -> None:
    """
    将多张表依次写入同一 sheet。
    sections: list of (title_str, dataframe)
    布局：标题行 → 表数据 → 2 空行 → 下一张表
    """
    cur_row = 0
    for title, df in sections:
        if df is None or df.empty:
            continue
        # 写标题行
        pd.DataFrame([[title]]).to_excel(
            writer, sheet_name=sheet_name,
            startrow=cur_row, header=False, index=False
        )
        cur_row += 1
        # 写表
        df.to_excel(writer, sheet_name=sheet_name,
                    startrow=cur_row, index=False)
        cur_row += len(df) + 3


# ═══════════════════════════════════════════════════════════════════════════════
# 启动
# ═══════════════════════════════════════════════════════════════════════════════
print("\n" + "=" * 62)
print("  analyze.py  开源社区数据分析")
print("=" * 62)

period = input("\n  请输入分析期次（如 2025-04，直接回车使用当月）: ").strip()
if not period:
    period = datetime.now().strftime("%Y-%m")
print(f"  分析期次: {period}\n")

# ── 加载数据 ──────────────────────────────────────────────────────────────────
print("  读取数据文件...")
hw_issue = load_raw(RAW_DIR / "huawei-issue-raw-filtered.xlsx",
                    RAW_DIR / "huawei-issue-raw.xlsx",      "华为-issue")
hw_pr    = load_raw(RAW_DIR / "huawei-pr-raw-filtered.xlsx",
                    RAW_DIR / "huawei-pr-raw.xlsx",         "华为-PR")

wx_issue = pd.read_excel(RAW_DIR / "external-wx-issue-raw.xlsx") \
           if (RAW_DIR / "external-wx-issue-raw.xlsx").exists() else pd.DataFrame()
wx_pr    = pd.read_excel(RAW_DIR / "external-wx-pr-raw.xlsx") \
           if (RAW_DIR / "external-wx-pr-raw.xlsx").exists() else pd.DataFrame()
pr_full  = pd.read_excel(INPUT_DIR / "pr.xlsx") \
           if (INPUT_DIR / "pr.xlsx").exists() else pd.DataFrame()

print(f"  [外包-issue] {len(wx_issue)} 行")
print(f"  [外包-PR]    {len(wx_pr)} 行")

# ── 基础统计量 ────────────────────────────────────────────────────────────────
hw_issue_ids = unique_ids(hw_issue, "提出人")
hw_pr_ids    = unique_ids(hw_pr,    "责任人")
wx_issue_ids = unique_ids(wx_issue, "提出人")
wx_pr_ids    = unique_ids(wx_pr,    "责任人")

hw_pr_add = safe_int_col(hw_pr, "增加行").sum()
hw_pr_del = safe_int_col(hw_pr, "删除行").sum()

hw_resolved, hw_issue_total, hw_resolve_rate   = resolve_rate(hw_issue)
wx_resolved, wx_issue_total, wx_resolve_rate   = resolve_rate(wx_issue)

# 外包 PR 合入率（需原始全量 pr.xlsx）
wx_all_ids        = wx_issue_ids | wx_pr_ids
wx_pr_merged_cnt  = len(wx_pr)
wx_pr_total_cnt   = 0
wx_pr_merge_rate  = "N/A（无原始数据）"

if not pr_full.empty and "责任人" in pr_full.columns and "PR状态" in pr_full.columns:
    wx_pr_all       = pr_full[pr_full["责任人"].apply(lambda v: norm(v) in wx_all_ids)]
    wx_pr_total_cnt = len(wx_pr_all)
    if wx_pr_total_cnt > 0:
        merged           = (wx_pr_all["PR状态"] == "合入").sum()
        wx_pr_merged_cnt = int(merged)
        wx_pr_merge_rate = f"{merged / wx_pr_total_cnt:.1%}"


# ═══════════════════════════════════════════════════════════════════════════════
# 构建各分析表
# ═══════════════════════════════════════════════════════════════════════════════

# ── 总览 ──────────────────────────────────────────────────────────────────────
df_overview = pd.DataFrame([
    ("分析期次",                           period),
    ("─── 华为参与人员 ───",               ""),
    ("Issue 参与人数",                     len(hw_issue_ids)),
    ("PR 参与人数（合入）",                len(hw_pr_ids)),
    ("Issue+PR 均有参与",                  len(hw_issue_ids & hw_pr_ids)),
    ("仅参与 Issue",                       len(hw_issue_ids - hw_pr_ids)),
    ("仅参与 PR",                          len(hw_pr_ids - hw_issue_ids)),
    ("Issue 总数",                         len(hw_issue)),
    ("合入 PR 总数",                       len(hw_pr)),
    ("PR 代码增加行合计",                  int(hw_pr_add)),
    ("PR 代码删除行合计",                  int(hw_pr_del)),
    ("Issue 解决率（非 open 状态）",       hw_resolve_rate),
    ("─── 外包参与人员（h-partners）───",  ""),
    ("Issue 参与人数",                     len(wx_issue_ids)),
    ("PR 参与人数（合入）",                len(wx_pr_ids)),
    ("Issue 总数",                         len(wx_issue)),
    ("合入 PR 总数",                       wx_pr_merged_cnt),
    ("PR 全量提交数（含未合入）",          wx_pr_total_cnt if wx_pr_total_cnt else "无原始数据"),
    ("Issue 解决率",                       wx_resolve_rate),
    ("PR 合入率",                          wx_pr_merge_rate),
], columns=["指标", "数值"])


# ── 华为 Top 10 ───────────────────────────────────────────────────────────────
def top_issue(df: pd.DataFrame, n: int = 10) -> pd.DataFrame:
    if df.empty or "提出人" not in df.columns:
        return pd.DataFrame()
    vc = df["提出人"].apply(norm).value_counts().head(n).reset_index()
    vc.columns = ["用户ID", "Issue数"]
    vc.insert(0, "排名", range(1, len(vc) + 1))
    return vc


def top_pr(df: pd.DataFrame, n: int = 10) -> pd.DataFrame:
    if df.empty or "责任人" not in df.columns:
        return pd.DataFrame()
    tmp = df.copy()
    tmp["_uid"] = tmp["责任人"].apply(norm)
    tmp["增加行"] = safe_int_col(tmp, "增加行")
    tmp["删除行"] = safe_int_col(tmp, "删除行")
    agg = (tmp.groupby("_uid")
              .agg(合入PR数=("_uid", "count"),
                   代码增加行=("增加行", "sum"),
                   代码删除行=("删除行", "sum"))
              .sort_values("合入PR数", ascending=False)
              .head(n).reset_index()
              .rename(columns={"_uid": "用户ID"}))
    agg.insert(0, "排名", range(1, len(agg) + 1))
    return agg


def top_combined(issue_df: pd.DataFrame, pr_df: pd.DataFrame, n: int = 10) -> pd.DataFrame:
    i_cnt = pd.Series(dtype=int)
    p_cnt = pd.Series(dtype=int)
    if not issue_df.empty and "提出人" in issue_df.columns:
        i_cnt = issue_df["提出人"].apply(norm).value_counts()
    if not pr_df.empty and "责任人" in pr_df.columns:
        p_cnt = pr_df["责任人"].apply(norm).value_counts()
    if i_cnt.empty and p_cnt.empty:
        return pd.DataFrame()
    combined = (pd.DataFrame({"Issue数": i_cnt, "PR数": p_cnt})
                  .fillna(0).astype(int))
    combined["合计"] = combined["Issue数"] + combined["PR数"]
    combined = (combined.sort_values("合计", ascending=False)
                        .head(n).reset_index()
                        .rename(columns={"index": "用户ID"}))
    combined.insert(0, "排名", range(1, len(combined) + 1))
    return combined[["排名", "用户ID", "Issue数", "PR数", "合计"]]


df_top_issue    = top_issue(hw_issue)
df_top_pr       = top_pr(hw_pr)
df_top_combined = top_combined(hw_issue, hw_pr)


# ── 华为贡献分层 ──────────────────────────────────────────────────────────────
def contribution_layers(issue_df: pd.DataFrame, pr_df: pd.DataFrame) -> pd.DataFrame:
    i_cnt = pd.Series(dtype=int)
    p_cnt = pd.Series(dtype=int)
    if not issue_df.empty and "提出人" in issue_df.columns:
        i_cnt = issue_df["提出人"].apply(norm).value_counts()
    if not pr_df.empty and "责任人" in pr_df.columns:
        p_cnt = pr_df["责任人"].apply(norm).value_counts()
    combined = (pd.DataFrame({"Issue数": i_cnt, "PR数": p_cnt})
                  .fillna(0).astype(int))
    combined["合计"] = combined["Issue数"] + combined["PR数"]

    total_people  = len(combined)
    total_actions = int(combined["合计"].sum())

    rows = []
    for label, lo, hi in [("高频（≥10次）", 10, None),
                           ("中频（3~9次）", 3,  9),
                           ("低频（1~2次）", 1,  2)]:
        mask = (combined["合计"] >= lo) if hi is None \
               else (combined["合计"] >= lo) & (combined["合计"] <= hi)
        sub     = combined[mask]
        people  = len(sub)
        actions = int(sub["合计"].sum())
        rows.append({
            "层级":       label,
            "人数":       people,
            "人数占比":   f"{people/total_people:.1%}" if total_people else "0%",
            "活动量":     actions,
            "活动量占比": f"{actions/total_actions:.1%}" if total_actions else "0%",
            "人均活动量": round(actions / people, 1) if people else 0,
        })
    return pd.DataFrame(rows)


df_layers = contribution_layers(hw_issue, hw_pr)


# ── 华为 Issue 分析 ───────────────────────────────────────────────────────────
df_issue_status   = dist_table(hw_issue, "Issue状态", "Issue状态")
df_issue_priority = dist_table(hw_issue, "优先级",    "优先级")
df_issue_category = dist_table(hw_issue, "分类",      "分类")
df_issue_repo     = dist_table(hw_issue, "代码仓",    "代码仓", top=10)

# 时间分布（按周）
df_issue_weekly = pd.DataFrame()
if not hw_issue.empty and "创建时间" in hw_issue.columns:
    tmp = hw_issue[["创建时间"]].copy()
    tmp["创建时间"] = pd.to_datetime(tmp["创建时间"], errors="coerce")
    tmp = tmp.dropna(subset=["创建时间"])
    if not tmp.empty:
        tmp["周"] = tmp["创建时间"].dt.to_period("W").astype(str)
        df_issue_weekly = (tmp["周"].value_counts()
                                   .sort_index()
                                   .reset_index()
                                   .rename(columns={"index": "周", "周": "Issue数"}))
        df_issue_weekly.columns = ["周", "Issue数"]

# Issue 生命周期
df_issue_lifecycle = pd.DataFrame()
if not hw_issue.empty and {"创建时间", "更新时间", "Issue状态"}.issubset(hw_issue.columns):
    tmp = hw_issue[["Issue状态", "创建时间", "更新时间"]].copy()
    tmp["创建时间"] = pd.to_datetime(tmp["创建时间"], errors="coerce")
    tmp["更新时间"] = pd.to_datetime(tmp["更新时间"], errors="coerce")
    tmp["存续天数"] = (tmp["更新时间"] - tmp["创建时间"]).dt.days
    tmp = tmp.dropna(subset=["存续天数"])
    if not tmp.empty:
        all_avg    = round(tmp["存续天数"].mean(), 1)
        open_mask  = tmp["Issue状态"].apply(
            lambda v: str(v).strip().lower() in OPEN_STATUSES or pd.isna(v))
        closed_avg = round(tmp[~open_mask]["存续天数"].mean(), 1) \
                     if (~open_mask).any() else "N/A"
        df_issue_lifecycle = pd.DataFrame([
            ("全部 Issue 平均存续天数（创建→最新更新）", all_avg),
            ("已解决 Issue 平均存续天数",               closed_avg),
        ], columns=["指标", "天数"])


# ── 华为 PR 分析 ──────────────────────────────────────────────────────────────
def pr_repo_summary(df: pd.DataFrame, top: int = 10) -> pd.DataFrame:
    if df.empty or "代码仓" not in df.columns:
        return pd.DataFrame()
    tmp = df.copy()
    tmp["_repo"]  = tmp["代码仓"].apply(norm).replace("", "未知")
    tmp["增加行"] = safe_int_col(tmp, "增加行")
    tmp["删除行"] = safe_int_col(tmp, "删除行")
    return (tmp.groupby("_repo")
               .agg(PR数=("_repo", "count"),
                    代码增加行=("增加行", "sum"),
                    代码删除行=("删除行", "sum"))
               .sort_values("PR数", ascending=False)
               .head(top).reset_index()
               .rename(columns={"_repo": "代码仓"}))


def pr_code_top(df: pd.DataFrame, n: int = 10) -> pd.DataFrame:
    if df.empty or "责任人" not in df.columns:
        return pd.DataFrame()
    tmp = df.copy()
    tmp["_uid"]   = tmp["责任人"].apply(norm)
    tmp["增加行"] = safe_int_col(tmp, "增加行")
    tmp["删除行"] = safe_int_col(tmp, "删除行")
    tmp["总行数"] = tmp["增加行"] + tmp["删除行"]
    agg = (tmp.groupby("_uid")
              .agg(合入PR数=("_uid", "count"),
                   代码增加行=("增加行", "sum"),
                   代码删除行=("删除行", "sum"),
                   代码总行数=("总行数", "sum"))
              .sort_values("代码总行数", ascending=False)
              .head(n).reset_index()
              .rename(columns={"_uid": "用户ID"}))
    agg.insert(0, "排名", range(1, len(agg) + 1))
    return agg


df_pr_repo     = pr_repo_summary(hw_pr)
df_pr_branch   = dist_table(hw_pr, "分支", "分支", top=10)
df_pr_code_top = pr_code_top(hw_pr)


# ── 外包分析 ──────────────────────────────────────────────────────────────────
df_wx_overview = pd.DataFrame([
    ("Issue 参与人数",               len(wx_issue_ids)),
    ("PR 参与人数（合入）",           len(wx_pr_ids)),
    ("Issue 总数",                    len(wx_issue)),
    ("合入 PR 总数",                  wx_pr_merged_cnt),
    ("PR 全量提交数（含未合入）",     wx_pr_total_cnt if wx_pr_total_cnt else "无原始数据"),
    ("Issue 解决率",                  wx_resolve_rate),
    ("PR 合入率",                     wx_pr_merge_rate),
], columns=["指标", "数值"])

df_wx_top_issue    = top_issue(wx_issue)
df_wx_top_pr       = top_pr(wx_pr)
df_wx_issue_status = dist_table(wx_issue, "Issue状态", "Issue状态")
df_wx_issue_repo   = dist_table(wx_issue, "代码仓",    "代码仓", top=10)


# ═══════════════════════════════════════════════════════════════════════════════
# 写入 Excel
# ═══════════════════════════════════════════════════════════════════════════════
out_path = ANALYSIS_DIR / f"analysis-{period}.xlsx"
print(f"\n  生成分析报告...")

with pd.ExcelWriter(out_path, engine="openpyxl") as writer:

    # 总览
    df_overview.to_excel(writer, sheet_name="总览", index=False)
    print(f"  ✓ 总览")

    # 华为 Top10
    write_tables(writer, "华为-Top10", [
        ("Issue 贡献 Top 10",              df_top_issue),
        ("PR 合入 Top 10（按合入数）",     df_top_pr),
        ("综合贡献 Top 10（Issue + PR）",  df_top_combined),
    ])
    print(f"  ✓ 华为-Top10")

    # 华为贡献分层
    df_layers.to_excel(writer, sheet_name="华为-贡献分层", index=False)
    print(f"  ✓ 华为-贡献分层")

    # 华为 Issue 分析
    write_tables(writer, "华为-Issue分析", [
        ("Issue 状态分布",          df_issue_status),
        ("Issue 优先级分布",        df_issue_priority),
        ("Issue 分类分布",          df_issue_category),
        ("Issue 仓库分布 Top 10",   df_issue_repo),
        ("Issue 时间分布（按周）",  df_issue_weekly),
        ("Issue 生命周期",          df_issue_lifecycle),
    ])
    print(f"  ✓ 华为-Issue分析")

    # 华为 PR 分析
    write_tables(writer, "华为-PR分析", [
        ("PR 仓库分布 Top 10",             df_pr_repo),
        ("PR 分支分布 Top 10",             df_pr_branch),
        ("代码贡献 Top 10（按总行数）",    df_pr_code_top),
    ])
    print(f"  ✓ 华为-PR分析")

    # 外包分析
    write_tables(writer, "外包-分析", [
        ("外包参与概览",             df_wx_overview),
        ("外包 Issue Top 10",        df_wx_top_issue),
        ("外包 PR Top 10（合入）",   df_wx_top_pr),
        ("外包 Issue 状态分布",      df_wx_issue_status),
        ("外包 Issue 仓库分布 Top 10", df_wx_issue_repo),
    ])
    print(f"  ✓ 外包-分析")

print(f"  [保存] {out_path.relative_to(BASE_DIR)}")


# ═══════════════════════════════════════════════════════════════════════════════
# 趋势快照追加
# ═══════════════════════════════════════════════════════════════════════════════
trend_row = {
    "期次":              period,
    "华为Issue参与人数": len(hw_issue_ids),
    "华为PR参与人数":    len(hw_pr_ids),
    "华为Issue总数":     len(hw_issue),
    "华为合入PR总数":    len(hw_pr),
    "华为代码增加行":    int(hw_pr_add),
    "华为代码删除行":    int(hw_pr_del),
    "华为Issue解决率":   hw_resolve_rate,
    "外包Issue参与人数": len(wx_issue_ids),
    "外包PR参与人数":    len(wx_pr_ids),
    "外包Issue总数":     len(wx_issue),
    "外包合入PR总数":    wx_pr_merged_cnt,
    "外包Issue解决率":   wx_resolve_rate,
    "外包PR合入率":      wx_pr_merge_rate,
}

if TREND_FILE.exists():
    trend_df = pd.read_excel(TREND_FILE)
    if period in trend_df["期次"].astype(str).values:
        idx = trend_df[trend_df["期次"].astype(str) == period].index
        for k, v in trend_row.items():
            trend_df.loc[idx, k] = v
        print(f"\n  [趋势] 已更新期次 {period} 的快照（覆盖）")
    else:
        trend_df = pd.concat([trend_df, pd.DataFrame([trend_row])],
                             ignore_index=True)
        print(f"\n  [趋势] 已追加期次 {period} 的快照")
else:
    trend_df = pd.DataFrame([trend_row])
    print(f"\n  [趋势] 首次运行，已创建趋势历史文件")

trend_df.to_excel(TREND_FILE, index=False)
print(f"  [保存] {TREND_FILE.relative_to(BASE_DIR)}")


# ── 控制台汇总 ────────────────────────────────────────────────────────────────
print(f"\n{'=' * 62}")
print(f"  ✅ 分析完成  |  期次: {period}")
print(f"  {'─' * 56}")
print(f"  华为 Issue 参与: {len(hw_issue_ids)} 人 / {len(hw_issue)} 条"
      f"  解决率: {hw_resolve_rate}")
print(f"  华为 PR   参与: {len(hw_pr_ids)} 人 / {len(hw_pr)} 条"
      f"  代码 +{hw_pr_add:,} / -{hw_pr_del:,} 行")
print(f"  外包 Issue 参与: {len(wx_issue_ids)} 人 / {len(wx_issue)} 条"
      f"  解决率: {wx_resolve_rate}")
print(f"  外包 PR   参与: {len(wx_pr_ids)} 人 / 合入率: {wx_pr_merge_rate}")
print(f"  {'─' * 56}")
print(f"  报告: output/analysis/analysis-{period}.xlsx")
print(f"  趋势: output/analysis/trend-history.xlsx  "
      f"（已累计 {len(trend_df)} 期）")
print(f"{'=' * 62}\n")
