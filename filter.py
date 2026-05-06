"""
开源社区活动数据筛选脚本 v5
用途: issues / PR 按账号识别度 + 公司归类输出

分类维度:
  ① 贡献率维度: 内部（账号可识别，含黑名单）vs 纯外部 → 外部贡献率
  ② 报奖/内测维度: 华为自有员工（去黑名单）/ 非华为外包 / 纯外部

分类规则:
  - 华为自有员工: entry内 + entry外 @huawei/@hisilicon
  - 非华为外包:   entry外 @h-partners
  - 纯外部:       其他非华为（有邮箱）+ 无邮箱匹配（合并）

黑名单预筛在识别分类完成后对华为数据执行，raw 文件保存去黑名单后结果。
"""

import re
import csv
import pandas as pd
from pathlib import Path
import xlwings as xw

from email_utils import pick_gitcode_email

# ── 目录配置 ──────────────────────────────────────────────────────────────────
BASE_DIR   = Path(__file__).parent
INPUT_DIR  = BASE_DIR / "input"
OUTPUT_DIR = BASE_DIR / "output" / "process_data" / "filter"

DIRS = {
    "intermediate": OUTPUT_DIR / "intermediate",
    "raw":          OUTPUT_DIR / "raw",
    "summary":      OUTPUT_DIR / "summary",
    "metrics":      OUTPUT_DIR / "metrics",
    "review":       OUTPUT_DIR / "review",
}

for d in DIRS.values():
    d.mkdir(parents=True, exist_ok=True)

HUAWEI_SUFFIX  = {"@huawei.com", "@hisilicon.com"}
PARTNER_SUFFIX = {"@h-partners.com"}

SS_COL_MAP = {
    "姓名":    "姓名",
    "工号":    "工号",
    "Email":   "邮箱",
    "部门":    "部门",
    "一级部门": "一级部门",
    "二级部门": "二级部门",
    "三级部门": "三级部门",
    "四级部门": "四级部门",
    "五级部门": "五级部门",
}
STD_MEMBER_COLS = ["ID", "姓名", "工号", "邮箱", "部门",
                   "一级部门", "二级部门", "三级部门", "四级部门", "五级部门", "备注"]

W = 62


# ── 工具函数 ──────────────────────────────────────────────────────────────────
def save(df: pd.DataFrame, folder_key: str, filename: str) -> None:
    df.to_excel(DIRS[folder_key] / filename, index=False)


def save_metrics(metrics: dict, filename: str) -> None:
    path = DIRS["metrics"] / filename
    with path.open("w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(["metric", "value"])
        writer.writerows(metrics.items())


def norm(series: pd.Series) -> pd.Series:
    return series.astype(str).str.strip()


def uniq(df: pd.DataFrame, id_col: str) -> int:
    return norm(df[id_col]).nunique() if len(df) > 0 else 0


def build_email_map(df: pd.DataFrame, id_col: str, email_col: str) -> dict:
    valid = df.dropna(subset=[id_col, email_col]).copy()
    valid["_k"] = norm(valid[id_col])
    valid["_v"] = valid[email_col].astype(str).str.strip()
    valid = valid[valid["_v"].str.lower().replace("", pd.NA).notna()]
    valid = valid[valid["_v"].str.lower() != "nan"]
    return valid.drop_duplicates(subset=["_k"]).set_index("_k")["_v"].to_dict()


def lookup(uid: str, primary: dict, fallback: dict) -> tuple[str, str]:
    if uid in primary:
        return primary[uid], "stuffcompany"
    if uid in fallback:
        return fallback[uid], "gitcode"
    return "", ""


def enrich(df: pd.DataFrame, id_col: str,
           primary: dict, fallback: dict,
           fixed_source: str = "") -> pd.DataFrame:
    out = df.copy()
    out["_uid"] = norm(out[id_col])
    results = out["_uid"].map(lambda u: lookup(u, primary, fallback))
    out["邮箱"] = results.map(lambda r: r[0])
    out["来源"] = fixed_source if fixed_source else results.map(lambda r: r[1])
    return out.drop(columns=["_uid"])


def split_by_suffix(df: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    tmp = df.copy()
    tmp["_sfx"] = tmp["邮箱"].str.extract(r'(@[^@]+)$')[0].str.lower()
    huawei   = tmp[tmp["_sfx"].isin(HUAWEI_SUFFIX)].drop(columns=["_sfx"]).copy()
    wx       = tmp[tmp["_sfx"].isin(PARTNER_SUFFIX)].drop(columns=["_sfx"]).copy()
    external = tmp[~tmp["_sfx"].isin(HUAWEI_SUFFIX | PARTNER_SUFFIX)].drop(columns=["_sfx"]).copy()
    return huawei, wx, external


def count_merged(df: pd.DataFrame, id_col: str) -> tuple[int, int]:
    """返回 (合入条数, 涉及人数)"""
    if "PR状态" not in df.columns or len(df) == 0:
        return 0, 0
    merged = df[df["PR状态"] == "合入"]
    return len(merged), norm(merged[id_col]).nunique() if len(merged) > 0 else 0


def build_summary(df: pd.DataFrame, id_col: str, count_col: str) -> pd.DataFrame:
    tmp = df.copy()
    if "邮箱" not in tmp.columns:
        tmp["邮箱"] = ""
    tmp["_uid"] = norm(tmp[id_col])
    counts = tmp.groupby("_uid").size().reset_index(name=count_col)
    emails = tmp.groupby("_uid")["邮箱"].first().reset_index()
    result = counts.merge(emails, on="_uid").rename(columns={"_uid": "用户ID"})
    return result[["用户ID", count_col, "邮箱"]].sort_values("用户ID").reset_index(drop=True)


def build_huawei_summary(df: pd.DataFrame, id_col: str, count_col: str,
                         workid_map: dict) -> pd.DataFrame:
    tmp = df.copy()
    if "邮箱" not in tmp.columns:
        tmp["邮箱"] = ""
    tmp["_uid"] = norm(tmp[id_col])
    counts = tmp.groupby("_uid").size().reset_index(name=count_col)
    emails = tmp.groupby("_uid")["邮箱"].first().reset_index()
    result = counts.merge(emails, on="_uid").rename(columns={"_uid": "用户ID"})
    result["华为工号"] = result["用户ID"].map(lambda u: workid_map.get(u, ""))
    mask = result["邮箱"].isna() | (result["邮箱"].astype(str).str.strip() == "")
    result.loc[mask, "邮箱"] = result.loc[mask, "华为工号"]
    return (result[["用户ID", count_col, "邮箱", "华为工号"]]
            .sort_values("用户ID").reset_index(drop=True))


def build_huawei_combined_summary(issue_summary: pd.DataFrame,
                                   pr_summary: pd.DataFrame) -> pd.DataFrame:
    left  = issue_summary.rename(columns={"Issue数": "Issue数量"})
    right = pr_summary.rename(columns={"PR数": "PR数量"})
    combined = pd.merge(
        left[["用户ID", "Issue数量", "邮箱", "华为工号"]],
        right[["用户ID", "PR数量", "邮箱", "华为工号"]],
        on="用户ID", how="outer", suffixes=("_i", "_p")
    )
    combined["Issue数量"] = combined["Issue数量"].fillna(0).astype(int)
    combined["PR数量"]    = combined["PR数量"].fillna(0).astype(int)

    def merge_field(row, s1, s2):
        v1 = str(row[s1]).strip() if pd.notna(row[s1]) else ""
        v2 = str(row[s2]).strip() if pd.notna(row[s2]) else ""
        return v1 if v1 and v1 != "nan" else v2

    combined["邮箱"]   = combined.apply(lambda r: merge_field(r, "邮箱_i",   "邮箱_p"),   axis=1)
    combined["华为工号"] = combined.apply(lambda r: merge_field(r, "华为工号_i", "华为工号_p"), axis=1)
    return (combined[["用户ID", "Issue数量", "PR数量", "邮箱", "华为工号"]]
            .sort_values("用户ID").reset_index(drop=True))


def extract_workid_from_name(text) -> str:
    if pd.isna(text):
        return ""
    matches = re.findall(r'(?<!\d)\d{8,9}(?!\d)', str(text))
    return matches[-1] if matches else ""


def write_stuff_search(template_path: Path, values: list, out_path: Path) -> None:
    TARGET_COL = "工号/域账号/邮件"
    app = xw.App(visible=False, add_book=False)
    try:
        wb = app.books.open(str(template_path.resolve()))
        ws = wb.sheets[0]
        headers = ws.range("1:1").value
        if not isinstance(headers, list):
            headers = [headers]
        flat_headers = headers[0] if isinstance(headers[0], list) else headers
        if TARGET_COL not in flat_headers:
            raise ValueError(f"在 stuff-search.xls 中未找到列 '{TARGET_COL}'，实际表头: {flat_headers}")
        col_idx = flat_headers.index(TARGET_COL) + 1
        for row_offset, val in enumerate(values):
            ws.range(2 + row_offset, col_idx).value = val if val else None
        wb.save(str(out_path.resolve()))
        wb.close()
        print(f"  [保存] {out_path.relative_to(BASE_DIR)}  ({len(values)} 行)")
    finally:
        app.quit()


# ── Step 0: 读取原始文件 ──────────────────────────────────────────────────────
print(f"\n{'=' * W}")
print("  Step 0  读取原始文件")
print(f"{'─' * W}")

issues_raw    = pd.read_excel(INPUT_DIR / "issues.xlsx")
pr_raw        = pd.read_excel(INPUT_DIR / "pr.xlsx")
black_raw     = pd.read_excel(INPUT_DIR / "black-standard.xlsx")
entry_raw     = pd.read_excel(INPUT_DIR / "entry-classified-standard.xlsx", sheet_name="entry-huawei")
entry_wx_hist = pd.read_excel(INPUT_DIR / "entry-classified-standard.xlsx", sheet_name="entry-wx")
gitcode_raw   = pd.read_excel(INPUT_DIR / "Gitcode.xlsx", sheet_name="各代码仓库的开发者信息")
company_raw   = pd.read_excel(INPUT_DIR / "stuff-company.xlsx")

# 全量有效数据（不过滤 PR 状态）
issues_valid = issues_raw.dropna(subset=["提出人"]).copy()
pr_valid     = pr_raw.dropna(subset=["责任人"]).copy()
issues_null_cnt = len(issues_raw) - len(issues_valid)
pr_null_cnt     = len(pr_raw)     - len(pr_valid)

pr_status_str     = "  /  ".join(f"{k} {v}" for k, v in pr_raw["PR状态"].value_counts(dropna=False).items())
pr_merged_cnt     = int((pr_valid["PR状态"] == "合入").sum())
pr_merged_uid_cnt = norm(pr_valid[pr_valid["PR状态"] == "合入"]["责任人"]).nunique()

# 黑名单
black_valid = black_raw.dropna(subset=["ID"]).copy()
black_ids   = set(norm(black_valid["ID"]))

# entry-huawei
entry_valid = entry_raw.dropna(subset=["ID"]).copy()
entry_ids   = set(norm(entry_valid["ID"]))

# entry-wx 历史
entry_wx_hist_ids: set[str] = set()
if "ID" in entry_wx_hist.columns:
    entry_wx_hist_ids = set(norm(entry_wx_hist.dropna(subset=["ID"])["ID"]))

# 邮箱映射
company_map = build_email_map(company_raw.dropna(subset=["Column6"]), "Column6", "Column1")

gitcode_id_valid = gitcode_raw.dropna(subset=["GitCode账号名称"]).copy()
gitcode_id_valid["_usable_email"] = gitcode_id_valid.apply(pick_gitcode_email, axis=1)
_is_empty = gitcode_id_valid["_usable_email"] == ""
gitcode_anomaly   = gitcode_id_valid[_is_empty].drop(columns=["_usable_email"]).copy()
gitcode_has_email = gitcode_id_valid[~_is_empty].copy()
gitcode_map = build_email_map(gitcode_has_email, "GitCode账号名称", "_usable_email")

entry_workid_map = (
    entry_raw.dropna(subset=["ID", "工号"])
    .assign(_k=lambda d: norm(d["ID"]), _v=lambda d: d["工号"].astype(str).str.strip())
    .query("_v != '' and _v.str.lower() != 'nan'", engine="python")
    .drop_duplicates(subset=["_k"]).set_index("_k")["_v"].to_dict()
)
entry_email_map = (
    entry_raw.dropna(subset=["ID"])
    .assign(_k=lambda d: norm(d["ID"]), _v=lambda d: d["邮箱"].astype(str).str.strip())
    .query("_v != '' and _v.str.lower() not in ('nan', 'none')", engine="python")
    .drop_duplicates(subset=["_k"]).set_index("_k")["_v"].to_dict()
)
gitcode_workid_map = (
    gitcode_id_valid.assign(
        _k=lambda d: norm(d["GitCode账号名称"]),
        _v=lambda d: d["姓名/工号"].apply(extract_workid_from_name)
    ).query("_v != ''")\
     .drop_duplicates(subset=["_k"]).set_index("_k")["_v"].to_dict()
)
huawei_workid_map = {**gitcode_workid_map, **entry_workid_map}

u_issue_total = norm(issues_valid["提出人"]).nunique()
u_pr_total    = norm(pr_valid["责任人"]).nunique()

print(f"  issues.xlsx        : {len(issues_valid):>5} 条  ({u_issue_total} 人)")
print(f"  pr.xlsx            : {len(pr_valid):>5} 条  ({u_pr_total} 人)"
      f"  已合入 {pr_merged_cnt} 条  [{pr_status_str}]")
print(f"  黑名单             : {len(black_ids):>5} 人")
print(f"  entry-huawei       : {len(entry_ids):>5} 人")
print(f"  entry-wx (历史)    : {len(entry_wx_hist_ids):>5} 人")
if len(gitcode_anomaly) > 0:
    print(f"  ⚠️  Gitcode 可用邮箱为空: {len(gitcode_anomaly)} 条")


# ── Step 1: entry 分流 ───────────────────────────────────────────────────────
print(f"\n{'=' * W}")
print("  Step 1  entry 分流")
print(f"{'─' * W}")

issues_valid["_id"] = norm(issues_valid["提出人"])
pr_valid["_id"]     = norm(pr_valid["责任人"])

entry_issues_df    = issues_valid[issues_valid["_id"].isin(entry_ids)].drop(columns=["_id"]).copy()
entry_pr_df        = pr_valid[pr_valid["_id"].isin(entry_ids)].drop(columns=["_id"]).copy()
nonentry_issues_df = issues_valid[~issues_valid["_id"].isin(entry_ids)].drop(columns=["_id"]).copy()
nonentry_pr_df     = pr_valid[~pr_valid["_id"].isin(entry_ids)].drop(columns=["_id"]).copy()

u_entry_issue    = uniq(entry_issues_df,    "提出人")
u_entry_pr       = uniq(entry_pr_df,        "责任人")
u_nonentry_issue = uniq(nonentry_issues_df, "提出人")
u_nonentry_pr    = uniq(nonentry_pr_df,     "责任人")

print(f"  Issue  entry内: {u_entry_issue:>4} 人 / {len(entry_issues_df):>5} 条"
      f"    entry外: {u_nonentry_issue:>4} 人 / {len(nonentry_issues_df):>5} 条")
print(f"  PR     entry内: {u_entry_pr:>4} 人 / {len(entry_pr_df):>5} 条"
      f"    entry外: {u_nonentry_pr:>4} 人 / {len(nonentry_pr_df):>5} 条")


# ── Step 2: 邮箱匹配 + 后缀分类 (entry外) ────────────────────────────────────
print(f"\n{'=' * W}")
print("  Step 2  邮箱匹配 + 分类 (entry外)")
print(f"{'─' * W}")

issue_enriched = enrich(nonentry_issues_df, "提出人", company_map, gitcode_map)
pr_enriched    = enrich(nonentry_pr_df,     "责任人", company_map, gitcode_map)

# 无邮箱匹配 → 保留邮箱列（空值），用于后续合并纯外部
issue_unmatched = issue_enriched[issue_enriched["邮箱"] == ""].drop(columns=["来源"]).copy()
pr_unmatched    = pr_enriched[pr_enriched["邮箱"] == ""].drop(columns=["来源"]).copy()
issue_matched   = issue_enriched[issue_enriched["邮箱"] != ""].copy()
pr_matched      = pr_enriched[pr_enriched["邮箱"] != ""].copy()

issue_hw_email, issue_wx, issue_ext = split_by_suffix(issue_matched)
pr_hw_email,    pr_wx,    pr_ext    = split_by_suffix(pr_matched)

# 纯外部 = 其他非华为（有邮箱）+ 无邮箱匹配
issue_pure_ext = pd.concat(
    [issue_ext.drop(columns=["来源"], errors="ignore"), issue_unmatched],
    ignore_index=True
)
pr_pure_ext = pd.concat(
    [pr_ext.drop(columns=["来源"], errors="ignore"), pr_unmatched],
    ignore_index=True
)

u_hw_em_issue    = uniq(issue_hw_email,  "提出人")
u_hw_em_pr       = uniq(pr_hw_email,     "责任人")
u_wx_issue       = uniq(issue_wx,        "提出人")
u_wx_pr          = uniq(pr_wx,           "责任人")
u_pure_ext_issue = uniq(issue_pure_ext,  "提出人")
u_pure_ext_pr    = uniq(pr_pure_ext,     "责任人")

print(f"  Issue  华为邮箱: {u_hw_em_issue:>4} 人"
      f" | 外包: {u_wx_issue:>3} 人"
      f" | 纯外部: {u_pure_ext_issue:>4} 人")
print(f"  PR     华为邮箱: {u_hw_em_pr:>4} 人"
      f" | 外包: {u_wx_pr:>3} 人"
      f" | 纯外部: {u_pure_ext_pr:>4} 人")


# ── Step 3: 华为汇总（entry + 邮箱华为，黑名单预筛前）────────────────────────
print(f"\n{'=' * W}")
print("  Step 3  华为汇总")
print(f"{'─' * W}")

entry_issues_enriched = enrich(entry_issues_df, "提出人", entry_email_map, company_map, fixed_source="entry")
entry_pr_enriched     = enrich(entry_pr_df,     "责任人", entry_email_map, company_map, fixed_source="entry")

# 黑名单预筛前全量（用于贡献率计算）
huawei_issue_all = pd.concat([entry_issues_enriched, issue_hw_email], ignore_index=True)
huawei_pr_all    = pd.concat([entry_pr_enriched,     pr_hw_email],    ignore_index=True)

u_hw_all_issue = uniq(huawei_issue_all, "提出人")
u_hw_all_pr    = uniq(huawei_pr_all,    "责任人")
hw_all_pr_merged, _ = count_merged(huawei_pr_all, "责任人")

print(f"  Issue  entry内: {u_entry_issue:>4} 人 + entry外新增: {u_hw_em_issue:>4} 人"
      f" = 合计: {u_hw_all_issue:>4} 人 / {len(huawei_issue_all):>5} 条")
print(f"  PR     entry内: {u_entry_pr:>4} 人 + entry外新增: {u_hw_em_pr:>4} 人"
      f" = 合计: {u_hw_all_pr:>4} 人 / {len(huawei_pr_all):>5} 条  (已合入 {hw_all_pr_merged} 条)")


# ── 黑名单预筛 ────────────────────────────────────────────────────────────────
print(f"\n{'=' * W}")
print("  黑名单预筛")
print(f"{'─' * W}")

issue_blk_mask = huawei_issue_all["提出人"].apply(lambda v: str(v).strip() in black_ids)
pr_blk_mask    = huawei_pr_all["责任人"].apply(lambda v: str(v).strip() in black_ids)

u_blk_issue = norm(huawei_issue_all[issue_blk_mask]["提出人"]).nunique()
u_blk_pr    = norm(huawei_pr_all[pr_blk_mask]["责任人"]).nunique()

# 去黑名单后即为 raw 文件内容（方案B）
huawei_issue_raw = huawei_issue_all[~issue_blk_mask].copy().reset_index(drop=True)
huawei_pr_raw    = huawei_pr_all[~pr_blk_mask].copy().reset_index(drop=True)

u_hw_tot_issue = uniq(huawei_issue_raw, "提出人")
u_hw_tot_pr    = uniq(huawei_pr_raw,    "责任人")
hw_pr_merged, hw_pr_merged_uid = count_merged(huawei_pr_raw, "责任人")

print(f"  命中黑名单: Issue 涉及 {u_blk_issue} 人 / PR 涉及 {u_blk_pr} 人")
print(f"  去除上期黑名单后，华为内部提交 Issue {len(huawei_issue_raw)} 条"
      f" / PR {len(huawei_pr_raw)} 条（{hw_pr_merged} 已合入）")

save(huawei_issue_raw, "raw", "huawei-issue-raw.xlsx")
save(huawei_pr_raw,    "raw", "huawei-pr-raw.xlsx")
save(issue_wx,         "raw", "external-wx-issue-raw.xlsx")
save(pr_wx,            "raw", "external-wx-pr-raw.xlsx")
save(issue_pure_ext,   "raw", "external-pure-issue-raw.xlsx")
save(pr_pure_ext,      "raw", "external-pure-pr-raw.xlsx")


# ── entry-wx 增量写回 ─────────────────────────────────────────────────────────
print(f"\n{'=' * W}")
print("  entry-wx 增量写回")
print(f"{'─' * W}")

wx_issue_ids = set(norm(issue_wx["提出人"])) if len(issue_wx) > 0 else set()
wx_pr_ids    = set(norm(pr_wx["责任人"]))    if len(pr_wx)   > 0 else set()
wx_all_ids   = wx_issue_ids | wx_pr_ids
new_wx_ids   = wx_all_ids - entry_wx_hist_ids
new_wx_cnt   = len(new_wx_ids)

print(f"  本期识别外包: Issue {len(wx_issue_ids)} 人 / PR {len(wx_pr_ids)} 人"
      f" → 合并去重 {len(wx_all_ids)} 人")
print(f"  历史 entry-wx: {len(entry_wx_hist_ids)} 人，本期新增: +{new_wx_cnt} 人")

if new_wx_cnt > 0:
    template_cols = list(entry_wx_hist.columns) if len(entry_wx_hist.columns) > 0 else ["ID"]
    new_rows = [{**{col: "" for col in template_cols}, **{"ID": uid if "ID" in template_cols else ""}}
                for uid in sorted(new_wx_ids)]
    updated_wx = pd.concat([entry_wx_hist, pd.DataFrame(new_rows, columns=template_cols)],
                           ignore_index=True)
    ec_path   = INPUT_DIR / "entry-classified-standard.xlsx"
    all_sheets = {s: pd.read_excel(ec_path, sheet_name=s) for s in pd.ExcelFile(ec_path).sheet_names}
    all_sheets["entry-wx"] = updated_wx
    with pd.ExcelWriter(ec_path, engine="openpyxl") as writer:
        for sname, df in all_sheets.items():
            df.to_excel(writer, sheet_name=sname, index=False)
    print(f"  ✅ 已追加 {new_wx_cnt} 人写回 input/entry-classified-standard.xlsx (entry-wx sheet)")
else:
    print(f"  无新增外包人员")


# ── Step 4: Summary 简表（从去黑名单后的 raw 构建）────────────────────────────
hw_issue_smry = build_huawei_summary(huawei_issue_raw, "提出人", "Issue数", huawei_workid_map)

# stuff-search-pr 只查询有合入 PR 的人员（内测评选要求 PR 必须合入）
# huawei-pr-raw.xlsx 保留全状态原始明细，summary/stuff-search 只取合入子集
_hw_pr_merged_only = (huawei_pr_raw[huawei_pr_raw["PR状态"] == "合入"].copy()
                      if "PR状态" in huawei_pr_raw.columns
                      else huawei_pr_raw.copy())
hw_pr_smry = build_huawei_summary(_hw_pr_merged_only, "责任人", "PR数", huawei_workid_map)
save(hw_issue_smry, "summary", "huawei-issue-summary.xlsx")
save(hw_pr_smry,    "summary", "huawei-pr-summary.xlsx")

hw_combined_smry = build_huawei_combined_summary(hw_issue_smry, hw_pr_smry)
save(hw_combined_smry, "summary", "huawei-combined-summary.xlsx")

save(build_summary(issue_wx,       "提出人", "Issue数"), "summary", "external-wx-issue-summary.xlsx")
save(build_summary(pr_wx,          "责任人", "PR数"),    "summary", "external-wx-pr-summary.xlsx")
save(build_summary(issue_pure_ext, "提出人", "Issue数"), "summary", "external-pure-issue-summary.xlsx")
save(build_summary(pr_pure_ext,    "责任人", "PR数"),    "summary", "external-pure-pr-summary.xlsx")


# ── Step 5: 写入 stuff-search.xls ────────────────────────────────────────────
print(f"\n{'=' * W}")
print("  Step 5  写入 stuff-search.xls")
print(f"{'─' * W}")

STUFF_TEMPLATE = INPUT_DIR / "stuff-search.xls"

def email_list(df: pd.DataFrame) -> list:
    return [str(v).strip() if pd.notna(v) and str(v).strip() not in ("", "nan") else ""
            for v in df["邮箱"]]

if not STUFF_TEMPLATE.exists():
    print(f"  ⚠️  未找到模板文件 {STUFF_TEMPLATE}，跳过 stuff-search 写入")
else:
    write_stuff_search(STUFF_TEMPLATE, email_list(hw_issue_smry),
                       DIRS["summary"] / "stuff-search-issue.xls")
    write_stuff_search(STUFF_TEMPLATE, email_list(hw_pr_smry),
                       DIRS["summary"] / "stuff-search-pr.xls")
    write_stuff_search(STUFF_TEMPLATE, email_list(hw_combined_smry),
                       DIRS["summary"] / "stuff-search-combined.xls")


# ── Step 6: 统计汇总 ──────────────────────────────────────────────────────────

# 贡献率（基于黑名单预筛前，识别度为分析口径）
inner_issue_cnt = len(huawei_issue_all) + len(issue_wx)
inner_pr_cnt    = len(huawei_pr_all)    + len(pr_wx)
outer_issue_cnt = len(issue_pure_ext)
outer_pr_cnt    = len(pr_pure_ext)
total_all       = inner_issue_cnt + inner_pr_cnt + outer_issue_cnt + outer_pr_cnt
outer_all       = outer_issue_cnt + outer_pr_cnt
ext_rate        = outer_all / total_all * 100 if total_all > 0 else 0.0

wx_pr_merged,  _ = count_merged(pr_wx,       "责任人")
inner_pr_merged  = hw_all_pr_merged + wx_pr_merged

# 可参与内测评选：华为自有（去黑名单、去外包），issue全量 + PR已合入
# huawei_issue_raw / huawei_pr_raw 仅含华为自有员工（entry内 + @huawei/@hisilicon），
# 外包(@h-partners)走 issue_wx/pr_wx，此处天然不含外包，无需额外过滤。
eligible_issue_cnt = len(huawei_issue_raw)
eligible_issue_uid = u_hw_tot_issue
if "PR状态" in huawei_pr_raw.columns:
    eligible_pr_df  = huawei_pr_raw[huawei_pr_raw["PR状态"] == "合入"]
else:
    eligible_pr_df  = pd.DataFrame(columns=huawei_pr_raw.columns)
eligible_pr_cnt = len(eligible_pr_df)
eligible_pr_uid = norm(eligible_pr_df["责任人"]).nunique() if len(eligible_pr_df) > 0 else 0

# 交叉验证（黑名单预筛前，分类完整性）
cv_issue = u_hw_all_issue + u_wx_issue + u_pure_ext_issue
cv_pr    = u_hw_all_pr    + u_wx_pr    + u_pure_ext_pr
cv_issue_ok = "✅ 通过" if cv_issue == u_issue_total else f"❌ 差值: {cv_issue - u_issue_total}"
cv_pr_ok    = "✅ 通过" if cv_pr    == u_pr_total    else f"❌ 差值: {cv_pr - u_pr_total}"

SEP = ("─" * 28, "", "")
stats_rows = [
    ("类别",                                      "Issue 侧",                       "PR 侧"),
    SEP,
    ("原始总参与人数",                              u_issue_total,                    u_pr_total),
    ("原始总条数",                                  len(issues_valid),                len(pr_valid)),
    SEP,
    ("── 贡献率维度（黑名单预筛前）──",             "",                               ""),
    ("  内部贡献（账号可识别）条数",                 inner_issue_cnt,                  inner_pr_cnt),
    ("  外部贡献（纯外部）条数",                    outer_issue_cnt,                   outer_pr_cnt),
    ("  外部贡献率",                               f"{ext_rate:.1f}%",               "(issue+PR合计)"),
    SEP,
    ("── 华为自有员工 ──",                          "",                               ""),
    ("  含黑名单 人数",                             u_hw_all_issue,                   u_hw_all_pr),
    ("  含黑名单 条数",                             len(huawei_issue_all),            len(huawei_pr_all)),
    ("  命中黑名单人数",                            u_blk_issue,                      u_blk_pr),
    ("  去黑名单后 人数",                           u_hw_tot_issue,                   u_hw_tot_pr),
    ("  去黑名单后 条数",                           len(huawei_issue_raw),            len(huawei_pr_raw)),
    ("  去黑名单后 PR已合入条数",                   "-",                              hw_pr_merged),
    ("  entry内参与人数",                           u_entry_issue,                    u_entry_pr),
    ("  entry外新增人数",                           u_hw_em_issue,                    u_hw_em_pr),
    SEP,
    ("── 非华为外包 @h-partners ──",               "",                               ""),
    ("  外包历史积累人数（写回前）",                 len(entry_wx_hist_ids),           "-"),
    ("  外包本期新增人数",                          new_wx_cnt,                       "-"),
    ("  外包参与人数",                              u_wx_issue,                       u_wx_pr),
    ("  外包条数",                                  len(issue_wx),                    len(pr_wx)),
    SEP,
    ("── 纯外部（其他有邮箱+无邮箱）──",            "",                               ""),
    ("  纯外部参与人数",                            u_pure_ext_issue,                 u_pure_ext_pr),
    ("  纯外部条数",                               len(issue_pure_ext),              len(pr_pure_ext)),
    SEP,
    ("── 可参与内测评选（华为自有·去黑名单·去外包）──", "",                            ""),
    ("  Issue 条数 / 涉及人数",                    f"{eligible_issue_cnt}条/{eligible_issue_uid}人", "-"),
    ("  PR 已合入条数 / 涉及人数",                 "-",                              f"{eligible_pr_cnt}条/{eligible_pr_uid}人"),
    SEP,
    ("── 交叉验证（黑名单预筛前）──",              "",                               ""),
    ("  华为(含黑名单)+外包+纯外部",               cv_issue,                         cv_pr),
    ("  原始总人数（基准）",                        u_issue_total,                    u_pr_total),
    ("  验证结果",                                 cv_issue_ok,                      cv_pr_ok),
    SEP,
    ("── 数据质量 ──",                            "",                               ""),
    ("  空值剔除（issues 提出人）",                 issues_null_cnt,                  "-"),
    ("  空值剔除（PR 责任人）",                     "-",                              pr_null_cnt),
    ("  Gitcode 可用邮箱为空（异常条数）",         len(gitcode_anomaly),             "-"),
]

stats_df = pd.DataFrame(stats_rows[1:], columns=list(stats_rows[0]))
save(stats_df, "review", "filter-statistics.xlsx")

if len(gitcode_anomaly) > 0:
    save(gitcode_anomaly, "review", "anomaly-gitcode-no-usable-email.xlsx")

pure_ext_pr_merged, _ = count_merged(pr_pure_ext, "责任人")
save_metrics({
    "total_issue_count": len(issues_valid),
    "total_issue_user_count": u_issue_total,
    "total_pr_count": len(pr_valid),
    "total_pr_user_count": u_pr_total,
    "total_pr_merged_count": pr_merged_cnt,
    "pure_external_issue_count": outer_issue_cnt,
    "pure_external_pr_count": outer_pr_cnt,
    "pure_external_pr_merged_count": pure_ext_pr_merged,
    "external_rate": f"{ext_rate:.1f}%",
    "internal_issue_count": inner_issue_cnt,
    "internal_pr_count": inner_pr_cnt,
    "internal_pr_merged_count": inner_pr_merged,
    "huawei_owned_issue_after_black_count": len(huawei_issue_raw),
    "huawei_owned_issue_after_black_user_count": u_hw_tot_issue,
    "huawei_owned_pr_after_black_count": len(huawei_pr_raw),
    "huawei_owned_pr_after_black_user_count": u_hw_tot_pr,
    "huawei_owned_pr_after_black_merged_count": hw_pr_merged,
    "huawei_owned_pr_after_black_merged_user_count": hw_pr_merged_uid,
    "outsourced_issue_count": len(issue_wx),
    "outsourced_issue_user_count": u_wx_issue,
    "outsourced_pr_count": len(pr_wx),
    "outsourced_pr_user_count": u_wx_pr,
    "pure_external_issue_user_count": u_pure_ext_issue,
    "pure_external_pr_user_count": u_pure_ext_pr,
}, "filter-metrics.csv")


# ── 控制台最终汇总 ────────────────────────────────────────────────────────────
print(f"\n{'=' * W}")
print("  本期概况")
print(f"{'─' * W}")
print(f"  Issue  参与 {u_issue_total:>4} 人 / 新增 {len(issues_valid):>5} 条")
print(f"  PR     参与 {u_pr_total:>4} 人 / 新增 {len(pr_valid):>5} 条"
      f" / 已合入 {pr_merged_cnt} 条（涉及 {pr_merged_uid_cnt} 人）")

print(f"\n  内部贡献（账号可识别）  Issue {inner_issue_cnt:>5} 条  PR {inner_pr_cnt:>5} 条（已合入 {inner_pr_merged} 条）")
print(f"  外部贡献（纯外部）      Issue {outer_issue_cnt:>5} 条  PR {outer_pr_cnt:>5} 条")
print(f"  外部贡献率  {ext_rate:.1f}%  （外部 {outer_all} 条 / 全量 {total_all} 条）")

print(f"\n  [华为自有员工 · 含黑名单]")
print(f"    Issue  {u_hw_all_issue:>4} 人 / {len(huawei_issue_all):>5} 条")
print(f"    PR     {u_hw_all_pr:>4} 人 / {len(huawei_pr_all):>5} 条  （已合入 {hw_all_pr_merged} 条）")
print(f"      ├─ entry内    {u_entry_issue} 人（Issue） / {u_entry_pr} 人（PR）")
print(f"      └─ entry外新增 {u_hw_em_issue} 人（Issue） / {u_hw_em_pr} 人（PR）")

print(f"\n  [黑名单预筛]  ← 去除上期已知黑名单 {len(black_ids)} 人")
print(f"    命中: Issue 涉及 {u_blk_issue} 人 / PR 涉及 {u_blk_pr} 人")
print(f"    去除上期黑名单后，华为内部提交 Issue {len(huawei_issue_raw)} 条"
      f" / PR {len(huawei_pr_raw)} 条（{hw_pr_merged} 已合入）")

print(f"\n  [非华为外包 @h-partners]")
print(f"    Issue  {u_wx_issue:>4} 人 / {len(issue_wx):>5} 条")
print(f"    PR     {u_wx_pr:>4} 人 / {len(pr_wx):>5} 条  （已合入 {wx_pr_merged} 条）")

print(f"\n  [纯外部（其他有邮箱 + 无邮箱匹配）]")
print(f"    Issue  {u_pure_ext_issue:>4} 人 / {len(issue_pure_ext):>5} 条")
print(f"    PR     {u_pure_ext_pr:>4} 人 / {len(pr_pure_ext):>5} 条")

print(f"\n  [可参与内测评选（华为自有 · 去黑名单 · 去外包）]")
print(f"    外包已排除: Issue {len(issue_wx)} 条/{u_wx_issue} 人  PR {len(pr_wx)} 条/{u_wx_pr} 人")
print(f"    Issue  {eligible_issue_cnt:>5} 条 / 涉及 {eligible_issue_uid} 人")
print(f"    PR     {eligible_pr_cnt:>5} 条（已合入）/ 涉及 {eligible_pr_uid} 人")

if len(gitcode_anomaly) > 0:
    print(f"\n  ⚠️  {len(gitcode_anomaly)} 个 Gitcode 账号可用邮箱为空，建议补充绑定邮箱或申请人邮箱后重新运行。")

print(f"\n{'─' * W}")
print(f"  交叉验证: Issue {cv_issue_ok}  PR {cv_pr_ok}")
print(f"{'=' * W}")
print("\n  ✅ filter.py 执行完毕。\n")
print(f"{'=' * W}")
print("  后续操作：")
print("    1. 打开 output/process_data/filter/summary/stuff-search-issue.xls → 点击【查询】→ 保存")
print("    2. 打开 output/process_data/filter/summary/stuff-search-pr.xls   → 点击【查询】→ 保存")
print("    3. 运行 dept_filter.py 进行四级部门筛选与人员写回")
print(f"{'=' * W}\n")
