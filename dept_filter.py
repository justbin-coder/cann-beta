"""
dept_filter.py  四级部门筛选 + 人员写回（单轮执行）

输入数据说明：
  stuff-search-issue/pr.xls 及 huawei-issue/pr-summary.xlsx、huawei-issue/pr-raw.xlsx
  均来自 filter.py 的「可参与内测评选」人员集合：
    华为自有员工（entry内 + entry外@huawei/@hisilicon）
    · 已去除上期黑名单
    · 已去除非华为外包（@h-partners）

前置条件（filter.py 已生成以下文件，且宏已执行完毕）：
  output/process_data/filter/summary/stuff-search-issue.xls    ← 可参与内测评选人员（issue侧）宏查询结果
  output/process_data/filter/summary/stuff-search-pr.xls       ← 可参与内测评选人员（PR侧）宏查询结果
  output/process_data/filter/summary/huawei-issue-summary.xlsx ← 与 stuff-search-issue 行顺序一一对应
  output/process_data/filter/summary/huawei-pr-summary.xlsx    ← 与 stuff-search-pr   行顺序一一对应
  output/process_data/filter/raw/huawei-issue-raw.xlsx         ← 可参与内测评选 issue 明细（已去黑名单·去外包）
  output/process_data/filter/raw/huawei-pr-raw.xlsx            ← 可参与内测评选 PR   明细（已去黑名单·去外包）
  output/process_data/filter/metrics/filter-metrics.csv        ← filter.py 阶段统计指标

本次执行动作（单轮）：
  1.  输入四级部门关键字（空格分隔多个，回车确认）
  2.  消息=OK 且四级部门命中关键字 → 写入黑名单快照（input/black-standard.xlsx 不修改）
  1b. 扫描存量 entry-huawei 不合规条目 → 移除并写入黑名单
  2.  从 raw 文件中提取本期关键字命中的明细记录 → 保存增量文件
  3.  补充成员属性（姓名/工号/四级部门）→ 回写 raw 文件
  4.  消息=OK 且四级部门未命中 → 新增写入 entry-classified-standard 快照 (entry-huawei)
  5.  生成最终可参评明细与 cann_data 输入数据
"""

import csv
import os
import pandas as pd
import xlwings as xw
from datetime import datetime
from pathlib import Path
from cann_export import build_final_summary_rows, export_cann_data, export_final_summary

# ── 路径配置 ──────────────────────────────────────────────────────────────────
BASE_DIR    = Path(__file__).parent
INPUT_DIR   = BASE_DIR / "input"
PROCESS_OUTPUT_DIR = BASE_DIR / "output" / "process_data"
KEY_OUTPUT_DIR = BASE_DIR / "output" / "key_data"

FILTER_OUTPUT_DIR = PROCESS_OUTPUT_DIR / "filter"
FILTER_SUMMARY_DIR = FILTER_OUTPUT_DIR / "summary"
FILTER_RAW_DIR     = FILTER_OUTPUT_DIR / "raw"
FILTER_METRICS_FILE = FILTER_OUTPUT_DIR / "metrics" / "filter-metrics.csv"

DEPT_PROCESS_DIR = PROCESS_OUTPUT_DIR / "dept_filter"
RAW_DIR      = DEPT_PROCESS_DIR / "raw"
SNAPSHOT_DIR = DEPT_PROCESS_DIR / "snapshots"
FINAL_DIR    = KEY_OUTPUT_DIR
CANN_OUT_DIR = KEY_OUTPUT_DIR / "cann_data"
FRONTEND_CANN_DIR = BASE_DIR / "cann_data"
for _d in [RAW_DIR, FINAL_DIR, SNAPSHOT_DIR, CANN_OUT_DIR]:
    _d.mkdir(parents=True, exist_ok=True)

SS_ISSUE_PATH = FILTER_SUMMARY_DIR / "stuff-search-issue.xls"
SS_PR_PATH    = FILTER_SUMMARY_DIR / "stuff-search-pr.xls"
HW_ISSUE_SMRY = FILTER_SUMMARY_DIR / "huawei-issue-summary.xlsx"
HW_PR_SMRY    = FILTER_SUMMARY_DIR / "huawei-pr-summary.xlsx"
HW_ISSUE_RAW  = FILTER_RAW_DIR / "huawei-issue-raw.xlsx"
HW_PR_RAW     = FILTER_RAW_DIR / "huawei-pr-raw.xlsx"

BF_PATH    = INPUT_DIR / "black-standard.xlsx"
ENTRY_PATH = INPUT_DIR / "entry-classified-standard.xlsx"

SS_MSG_COL  = "消息"
SS_DEPT_COL = "四级部门"
SS_COL_MAP  = {
    "姓名":     "姓名",
    "工号":     "工号",
    "Email":    "邮箱",
    "部门":     "部门",
    "一级部门": "一级部门",
    "二级部门": "二级部门",
    "三级部门": "三级部门",
    "四级部门": "四级部门",
    "五级部门": "五级部门",
}
STD_COLS = ["ID", "姓名", "工号", "邮箱", "部门",
            "一级部门", "二级部门", "三级部门", "四级部门", "五级部门", "备注"]

W = 62


# ── 工具函数 ──────────────────────────────────────────────────────────────────
def norm(val) -> str:
    return str(val).strip() if not pd.isna(val) else ""


def read_metrics(path: Path) -> dict:
    metrics = {}
    with path.open(newline="", encoding="utf-8") as f:
        reader = csv.DictReader(f)
        for row in reader:
            key = norm(row.get("metric"))
            if key:
                metrics[key] = norm(row.get("value"))
    return metrics


def make_std_row(uid: str, rrow, note: str = "", fallback_email: str = "") -> dict:
    row = {col: "" for col in STD_COLS}
    row["ID"] = uid
    if rrow is not None:
        for sc, oc in SS_COL_MAP.items():
            if sc in rrow.index:
                v = rrow[sc]
                row[oc] = "" if pd.isna(v) else str(v).strip()
    if not row["邮箱"] and fallback_email:
        row["邮箱"] = fallback_email
    row["备注"] = note
    return row


def read_ss_with_xw(path: Path, label: str) -> pd.DataFrame:
    app = xw.App(visible=False, add_book=False)
    try:
        wb   = app.books.open(str(path.resolve()))
        ws   = wb.sheets[0]
        used = ws.used_range.value
        wb.close()
    finally:
        app.quit()
    if not used or len(used) < 2:
        return pd.DataFrame()
    df = pd.DataFrame(used[1:], columns=used[0]).reset_index(drop=True)
    ok_cnt  = (df[SS_MSG_COL].astype(str).str.strip().str.upper() == "OK").sum() \
              if SS_MSG_COL in df.columns else 0
    nok_cnt = (df[SS_MSG_COL].astype(str).str.strip().str.upper() == "NOK").sum() \
              if SS_MSG_COL in df.columns else 0
    print(f"  [{label}] 共 {len(df)} 行  OK: {ok_cnt}  NOK: {nok_cnt}")
    return df


def validate_ss(path: Path, label: str, df: pd.DataFrame) -> bool:
    if df.empty:
        print(f"  ❌ [{label}] 文件为空: {path.name}")
        return False
    if SS_MSG_COL not in df.columns:
        print(f"  ❌ [{label}] 未找到 '{SS_MSG_COL}' 列，宏可能尚未执行。")
        print(f"       请打开 {path} 点击【查询】按钮保存后再运行。")
        return False
    if not df[SS_MSG_COL].astype(str).str.strip().str.upper().isin(["OK", "NOK"]).any():
        print(f"  ❌ [{label}] '{SS_MSG_COL}' 列全部为空，宏可能尚未执行。")
        print(f"       请打开 {path} 点击【查询】按钮保存后再运行。")
        return False
    return True


def build_pairs(smry: pd.DataFrame, ss_df: pd.DataFrame) -> list:
    has_msg = (not ss_df.empty) and (SS_MSG_COL in ss_df.columns)
    pairs   = []
    for i, smry_row in smry.reset_index(drop=True).iterrows():
        uid = norm(smry_row["用户ID"])
        if i < len(ss_df):
            rrow = ss_df.iloc[i]
            msg  = str(rrow.get(SS_MSG_COL, "")).strip().upper() if has_msg else "OK"
        else:
            rrow, msg = None, "MISSING"
        pairs.append({"uid": uid, "rrow": rrow, "msg": msg})
    return pairs


# ── 启动说明 ──────────────────────────────────────────────────────────────────
print("\n" + "=" * W)
print("  dept_filter.py  四级部门筛选（单轮执行）")
print("=" * W)

# ── 前置文件检查 ──────────────────────────────────────────────────────────────
required = [
    (SS_ISSUE_PATH, "stuff-search-issue"),
    (SS_PR_PATH,    "stuff-search-pr"),
    (HW_ISSUE_SMRY, "huawei-issue-summary"),
    (HW_PR_SMRY,    "huawei-pr-summary"),
    (HW_ISSUE_RAW,  "huawei-issue-raw"),
    (HW_PR_RAW,     "huawei-pr-raw"),
    (FILTER_METRICS_FILE, "filter-metrics"),
    (BF_PATH,       "black-standard"),
    (ENTRY_PATH,    "entry-classified"),
]
missing = [label for p, label in required if not p.exists()]
if missing:
    for m in missing:
        print(f"  ❌ 缺少文件: {m}")
    print("     请先运行 filter.py 并执行宏后再运行本脚本。")
    raise SystemExit(1)

# ── 读取 stuff-search 宏结果 ──────────────────────────────────────────────────
print("\n  读取 stuff-search 宏结果（可参与内测评选人员）...")
ss_issue = read_ss_with_xw(SS_ISSUE_PATH, "stuff-search-issue")
ss_pr    = read_ss_with_xw(SS_PR_PATH,    "stuff-search-pr")

if not validate_ss(SS_ISSUE_PATH, "stuff-search-issue", ss_issue) or \
   not validate_ss(SS_PR_PATH,    "stuff-search-pr",    ss_pr):
    raise SystemExit(1)

# ── 读取 summary，按位置构建配对 ──────────────────────────────────────────────
print("\n  读取可参与内测评选人员 summary（位置匹配）...")
hw_issue_smry = pd.read_excel(HW_ISSUE_SMRY)
hw_pr_smry    = pd.read_excel(HW_PR_SMRY)
print(f"  可参与内测评选 Issue 侧: {len(hw_issue_smry)} 人（华为自有·去黑名单·去外包）")
print(f"  可参与内测评选 PR   侧: {len(hw_pr_smry)} 人（华为自有·去黑名单·去外包）")

pairs_issue = build_pairs(hw_issue_smry, ss_issue)
pairs_pr    = build_pairs(hw_pr_smry,    ss_pr)

# uid → rrow 映射（issue 优先，OK 行）
uid_to_rrow: dict = {}
for p in [*pairs_pr, *pairs_issue]:
    if p["msg"] == "OK" and p["uid"] not in uid_to_rrow and p["rrow"] is not None:
        uid_to_rrow[p["uid"]] = p["rrow"]

# uid → 查询时使用的邮箱（NOK 兜底）
uid_to_email: dict = {}
for smry in [hw_issue_smry, hw_pr_smry]:
    if "用户ID" in smry.columns and "邮箱" in smry.columns:
        for _, r in smry.iterrows():
            uid   = norm(r["用户ID"])
            email = str(r["邮箱"]).strip() if pd.notna(r["邮箱"]) else ""
            if uid and email and email.lower() not in ("", "nan"):
                uid_to_email.setdefault(uid, email)

print(f"\n  ✅ 预加载完成，共 {len(uid_to_rrow)} 人有有效宏结果（OK 行合并去重）。")
print(f"     备用邮箱表（NOK 兜底）: {len(uid_to_email)} 人")

# ── 执行前：当前可参评基线数据 ────────────────────────────────────────────────
_pre_issue_df  = pd.read_excel(HW_ISSUE_RAW)
_pre_pr_df     = pd.read_excel(HW_PR_RAW)
_pre_issue_cnt = len(_pre_issue_df)
_pre_issue_uid = _pre_issue_df["提出人"].apply(norm).nunique() if len(_pre_issue_df) > 0 else 0
_pre_pr_m      = (_pre_pr_df[_pre_pr_df["PR状态"] == "合入"]
                  if "PR状态" in _pre_pr_df.columns else pd.DataFrame())
_pre_pr_m_cnt  = len(_pre_pr_m)
_pre_pr_m_uid  = _pre_pr_m["责任人"].apply(norm).nunique() if len(_pre_pr_m) > 0 else 0

print(f"\n{'─' * W}")
print(f"  去除前期黑名单&外包后，当前华为可参评：")
print(f"    Issue  {_pre_issue_cnt} 条（涉及 {_pre_issue_uid} 人）")
print(f"    PR     {_pre_pr_m_cnt} 条（已合入，涉及 {_pre_pr_m_uid} 人）")

# ── 关键字输入 ────────────────────────────────────────────────────────────────
print("\n" + "─" * W)
kw_input = input("  请输入四级部门关键字（空格分隔多个，回车确认）: ").strip()
if not kw_input:
    print("  未输入关键字，退出。\n")
    raise SystemExit(0)

keywords = [k.lower() for k in kw_input.split() if k.strip()]
ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
kw_suffix = "_".join(keywords)
print(f"\n  关键字: {keywords}  |  {ts}")
print("─" * W)


def _dept_hit(val) -> bool:
    if pd.isna(val):
        return False
    return any(kw in str(val).strip().lower() for kw in keywords)


# ── 分类：OK 行中按四级部门判断 ───────────────────────────────────────────────
black_uids: set = set()
entry_uids: set = set()

for p in pairs_issue + pairs_pr:
    if p["msg"] != "OK":
        continue
    dept = ""
    if p["rrow"] is not None and SS_DEPT_COL in p["rrow"].index:
        raw = p["rrow"][SS_DEPT_COL]
        dept = "" if pd.isna(raw) else str(raw).strip().lower()
    if dept and any(kw in dept for kw in keywords):
        black_uids.add(p["uid"])
    else:
        entry_uids.add(p["uid"])

entry_uids -= black_uids

# ── 提前读取 entry-classified ────────────────────────────────────────────────
with pd.ExcelFile(ENTRY_PATH, engine="openpyxl") as xf:
    entry_hw  = pd.read_excel(xf, sheet_name="entry-huawei")
    entry_wx  = pd.read_excel(xf, sheet_name="entry-wx")
    entry_inv = pd.read_excel(xf, sheet_name="entry-invalid")

existing_entry = set(norm(v) for v in entry_hw["ID"].dropna())


# ── Step 1: 写入 black-form.xlsx（部门关键字命中）────────────────────────────
print(f"\n  [1/4] 构建本期黑名单快照 ...")
bf_df = pd.read_excel(BF_PATH)
existing_black = set(norm(v) for v in bf_df["ID"].dropna())
to_add_black   = black_uids - existing_black
black_skipped  = len(black_uids) - len(to_add_black)

if to_add_black:
    new_rows = [
        make_std_row(uid, uid_to_rrow.get(uid), fallback_email=uid_to_email.get(uid, ""))
        for uid in sorted(to_add_black)
    ]
    bf_df = pd.concat([bf_df, pd.DataFrame(new_rows, columns=STD_COLS)], ignore_index=True)

print(f"       本期新增（关键字命中）: {len(to_add_black)} 人"
      f"（已存在跳过: {black_skipped}）")


# ── Step 1b: 扫描存量 entry-huawei 不合规条目 ────────────────────────────────
print(f"\n  [1b]  扫描存量 entry-huawei（关键字: {' '.join(keywords)}）...")

noncompliant_mask = (entry_hw["四级部门"].apply(_dept_hit)
                     if "四级部门" in entry_hw.columns
                     else pd.Series([False] * len(entry_hw)))
noncompliant_df  = entry_hw[noncompliant_mask].copy()
noncompliant_ids = set(norm(v) for v in noncompliant_df["ID"].dropna())

entry_hw = entry_hw[~noncompliant_mask].reset_index(drop=True)

to_add_black_from_entry = noncompliant_ids - existing_black - to_add_black
entry_black_skipped     = len(noncompliant_ids) - len(to_add_black_from_entry)

if to_add_black_from_entry:
    entry_rows_map = {norm(r["ID"]): r for _, r in noncompliant_df.iterrows()
                      if pd.notna(r.get("ID"))}
    for uid in sorted(to_add_black_from_entry):
        existing_row = entry_rows_map.get(uid)
        if existing_row is not None and uid not in uid_to_rrow:
            std = {col: "" for col in STD_COLS}
            for col in STD_COLS:
                if col != "备注" and col in existing_row.index:
                    v = existing_row[col]
                    std[col] = "" if pd.isna(v) else str(v).strip()
            std["备注"] = f"存量entry不合规-部门筛出({' '.join(keywords)})"
            bf_df = pd.concat([bf_df, pd.DataFrame([std], columns=STD_COLS)], ignore_index=True)
        else:
            row = make_std_row(uid, uid_to_rrow.get(uid),
                               note=f"存量entry不合规-部门筛出({' '.join(keywords)})",
                               fallback_email=uid_to_email.get(uid, ""))
            bf_df = pd.concat([bf_df, pd.DataFrame([row], columns=STD_COLS)], ignore_index=True)

# 保存本期合并后的黑名单快照（原始 black-form.xlsx 不修改）
bf_snapshot = SNAPSHOT_DIR / f"black-form-{kw_suffix}.xlsx"
bf_df.to_excel(bf_snapshot, index=False)

print(f"       存量 entry-huawei 扫描: {len(existing_entry)} 人")
print(f"       命中不合规条目         : {len(noncompliant_ids)} 人"
      + ("  → 已从 entry 移除" if noncompliant_ids else "  （无）"))
print(f"       新增写入黑名单         : {len(to_add_black_from_entry)} 人"
      f"（已在黑名单跳过: {entry_black_skipped}）")

new_black_total = len(to_add_black) + len(to_add_black_from_entry)
all_new_black   = to_add_black | to_add_black_from_entry

print(f"       black-form 本轮合计新增: {new_black_total} 人  →  {bf_snapshot.relative_to(BASE_DIR)}")


# ── 补充成员属性列（姓名/工号/四级部门）到 raw 文件 ──────────────────────────
ENRICH_COLS = ["姓名", "工号", "三级部门", "四级部门", "五级部门"]

def enrich_raw_with_member_info(path: Path, id_col: str, label: str) -> pd.DataFrame:
    df = pd.read_excel(path)

    def get_val(uid_raw, attr: str) -> str:
        uid  = norm(uid_raw) if not pd.isna(uid_raw) else ""
        rrow = uid_to_rrow.get(uid)
        if rrow is None:
            return ""
        v = rrow.get(attr, "")
        return "" if pd.isna(v) else str(v).strip()

    for col in ENRICH_COLS:
        df[col] = df[id_col].apply(lambda v, c=col: get_val(v, c))

    if "邮箱" in df.columns:
        def fill_email(row):
            cur = str(row["邮箱"]).strip() if pd.notna(row["邮箱"]) else ""
            if cur and cur.lower() != "nan":
                return cur
            uid = norm(row[id_col]) if not pd.isna(row[id_col]) else ""
            return uid_to_email.get(uid, "")
        df["邮箱"] = df.apply(fill_email, axis=1)

    cols = [c for c in df.columns if c not in ENRICH_COLS]
    insert_pos = cols.index(id_col) + 1
    for i, col in enumerate(ENRICH_COLS):
        cols.insert(insert_pos + i, col)
    df = df[cols]
    df.to_excel(path, index=False)

    matched   = (df["姓名"] != "").sum()
    nok_email = ((df["姓名"] == "") & (df.get("邮箱", pd.Series(dtype=str)) != "")).sum()
    print(f"       [{label}] {len(df)} 行，OK匹配 {matched} 行，NOK补邮箱 {nok_email} 行")
    return df

print(f"\n  补充成员属性列（姓名/工号/四级部门）到可参与内测评选 raw 文件...")
hw_issue_raw_df = enrich_raw_with_member_info(HW_ISSUE_RAW, "提出人", "可参与内测评选-issue")
hw_pr_raw_df    = enrich_raw_with_member_info(HW_PR_RAW,    "责任人", "可参与内测评选-PR")


# ── Step 2: 保存本期部门关键字命中的增量记录 ──────────────────────────────────
print(f"\n  [2/4] 保存本期部门关键字筛选增量记录...")

dept_issue_df = hw_issue_raw_df[
    hw_issue_raw_df["提出人"].apply(lambda v: norm(v) in all_new_black)
].copy()
dept_pr_df = hw_pr_raw_df[
    hw_pr_raw_df["责任人"].apply(lambda v: norm(v) in all_new_black)
].copy()

dept_issue_path = RAW_DIR / f"dept-keyword-issue-{ts[:10]}.xlsx"
dept_pr_path    = RAW_DIR / f"dept-keyword-pr-{ts[:10]}.xlsx"
dept_issue_df.to_excel(dept_issue_path, index=False)
dept_pr_df.to_excel(dept_pr_path,    index=False)

dept_issue_uid = dept_issue_df["提出人"].apply(norm).nunique() if len(dept_issue_df) > 0 else 0
dept_pr_uid    = dept_pr_df["责任人"].apply(norm).nunique()    if len(dept_pr_df)    > 0 else 0

print(f"       本期关键字命中记录：Issue {len(dept_issue_df)} 条/{dept_issue_uid} 人"
      f"  PR {len(dept_pr_df)} 条/{dept_pr_uid} 人")
print(f"       → {dept_issue_path.relative_to(BASE_DIR)}")
print(f"       → {dept_pr_path.relative_to(BASE_DIR)}")


# ── Step 3: 写入 entry-huawei 快照 ───────────────────────────────────────────
print(f"\n  [3/4] 生成 entry-huawei 快照 ...")

raw_issue_ids = set(hw_issue_raw_df["提出人"].apply(norm).dropna())
raw_pr_ids    = set(hw_pr_raw_df["责任人"].apply(norm).dropna())
all_raw_ids   = raw_issue_ids | raw_pr_ids

# 排除：已在 entry + 本期新增黑名单人员
to_add_entry  = all_raw_ids - existing_entry - all_new_black
entry_skipped = len(all_raw_ids) - len(to_add_entry) - len(all_raw_ids & all_new_black)

new_rows = []
for uid in sorted(to_add_entry):
    rrow = uid_to_rrow.get(uid)
    note = "" if rrow is not None else "stuff-search未返回结果"
    new_rows.append(make_std_row(uid, rrow, note, fallback_email=uid_to_email.get(uid, "")))

if new_rows:
    entry_hw = pd.concat(
        [entry_hw, pd.DataFrame(new_rows, columns=STD_COLS)], ignore_index=True
    )

# 保存本期合并后的 entry-huawei 快照（原始 entry-classified.xlsx 不修改）
entry_snapshot = SNAPSHOT_DIR / f"entry-huawei-{kw_suffix}.xlsx"
entry_hw.to_excel(entry_snapshot, index=False)

print(f"       可参与内测评选人员: Issue {len(raw_issue_ids)} 人 / PR {len(raw_pr_ids)} 人"
      f" / 合并去重 {len(all_raw_ids)} 人")
print(f"       已在 entry 跳过: {entry_skipped} 人")
print(f"       新增写入 entry : {len(to_add_entry)} 人"
      f"  →  {entry_snapshot.relative_to(BASE_DIR)}")


# ── 本次关键字筛选后，更新可参评数据 ─────────────────────────────────────────
final_issue_df = hw_issue_raw_df[
    ~hw_issue_raw_df["提出人"].apply(lambda v: norm(v) in all_new_black)
].copy()
final_pr_df = hw_pr_raw_df[
    ~hw_pr_raw_df["责任人"].apply(lambda v: norm(v) in all_new_black)
].copy()

final_issue_df.to_excel(RAW_DIR / "huawei-issue-raw-filtered.xlsx", index=False)
final_pr_df.to_excel(RAW_DIR / "huawei-pr-raw-filtered.xlsx",    index=False)

final_issue_cnt = len(final_issue_df)
final_issue_uid = final_issue_df["提出人"].apply(norm).nunique() if len(final_issue_df) > 0 else 0
final_pr_m = (final_pr_df[final_pr_df["PR状态"] == "合入"]
              if "PR状态" in final_pr_df.columns else pd.DataFrame())
final_pr_m = final_pr_m.copy()
final_pr_m_cnt = len(final_pr_m)
final_pr_m_uid = final_pr_m["责任人"].apply(norm).nunique() if len(final_pr_m) > 0 else 0

# ── Step 4: 生成最终评奖明细与 cann_data 输入 ───────────────────────────────
print(f"\n  [4/4] 生成最终评奖明细与 cann_data 输入...")

ok_issue_cnt = sum(1 for p in pairs_issue if p["msg"] == "OK")
ok_pr_cnt    = sum(1 for p in pairs_pr    if p["msg"] == "OK")

u_raw_issue_final = len(raw_issue_ids)
u_raw_pr_final    = len(raw_pr_ids)
u_raw_combined    = len(all_raw_ids)

# entry外新增华为追溯
raw_new_hw_ids           = all_raw_ids - existing_entry
new_hw_filtered_to_black = all_new_black & raw_new_hw_ids
final_valid_new_hw       = raw_new_hw_ids - all_new_black

eligible_issue_path = FINAL_DIR / "eligible-huawei-owned-issue.xlsx"
eligible_pr_path = FINAL_DIR / "eligible-huawei-owned-pr.xlsx"
final_issue_df.to_excel(eligible_issue_path, index=False)
final_pr_m.to_excel(eligible_pr_path, index=False)

filter_metrics = read_metrics(FILTER_METRICS_FILE)
final_metrics = dict(filter_metrics)
report_label = (
    os.getenv("REPORT_LABEL")
    or str(final_metrics.get("report_period", "")).strip()
    or "3月份"
)
final_metrics.update({
    "report_period": report_label,
    "eligible_issue_count": final_issue_cnt,
    "eligible_issue_user_count": final_issue_uid,
    "eligible_pr_merged_count": final_pr_m_cnt,
    "eligible_pr_user_count": final_pr_m_uid,
    "dept_filter_keywords": " ".join(keywords),
    "dept_filter_time": ts,
    "dept_filter_black_added_count": new_black_total,
    "dept_filter_issue_removed_count": len(dept_issue_df),
    "dept_filter_issue_removed_user_count": dept_issue_uid,
    "dept_filter_pr_removed_count": len(dept_pr_df),
    "dept_filter_pr_removed_user_count": dept_pr_uid,
    "dept_filter_final_new_huawei_user_count": len(final_valid_new_hw),
    "stuff_search_issue_ok_user_count": ok_issue_cnt,
    "stuff_search_pr_ok_user_count": ok_pr_cnt,
})

summary_rows = build_final_summary_rows(final_metrics, report_label=report_label)
export_final_summary(FINAL_DIR, final_metrics, report_label=report_label)
pd.DataFrame(summary_rows[1:], columns=summary_rows[0]).to_excel(FINAL_DIR / "final-summary.xlsx", index=False)

export_cann_data(
    CANN_OUT_DIR,
    final_metrics,
    final_issue_df.to_dict("records"),
    final_pr_m.to_dict("records"),
)
export_cann_data(
    FRONTEND_CANN_DIR,
    final_metrics,
    final_issue_df.to_dict("records"),
    final_pr_m.to_dict("records"),
)

print(f"       评奖 Issue 明细 → {eligible_issue_path.relative_to(BASE_DIR)}")
print(f"       评奖 PR 明细    → {eligible_pr_path.relative_to(BASE_DIR)}")
print(f"       最终摘要        → {FINAL_DIR.relative_to(BASE_DIR) / 'final-summary.txt'}")
print(f"       cann_data 输入  → {CANN_OUT_DIR.relative_to(BASE_DIR)}")
print(f"       前端数据同步    → {FRONTEND_CANN_DIR.relative_to(BASE_DIR)}")


# ── 汇总输出 ──────────────────────────────────────────────────────────────────
print(f"\n{'=' * W}")
print(f"  ✅ dept_filter.py 完成  |  关键字: {' '.join(keywords)}")
print(f"  {'─' * (W - 2)}")
print(f"  [存量 entry-huawei 合规扫描]")
print(f"    扫描总人数      : {len(existing_entry):>4} 人")
if noncompliant_ids:
    print(f"    不合规条目      : {len(noncompliant_ids):>4} 人  ⚠️  已从 entry 移除")
    print(f"    新增写入黑名单  : {len(to_add_black_from_entry):>4} 人"
          f"（已在黑名单跳过: {entry_black_skipped}）")
else:
    print(f"    不合规条目      :    0 人  ✅ 存量 entry 无不合规数据")
print(f"  {'─' * (W - 2)}")
print(f"  [黑名单本轮新增]")
print(f"    关键字命中      : {len(to_add_black):>4} 人")
print(f"    存量entry不合规 : {len(to_add_black_from_entry):>4} 人")
print(f"    合计            : {new_black_total:>4} 人  → {bf_snapshot.relative_to(BASE_DIR)}")
print(f"  {'─' * (W - 2)}")
print(f"  [本期部门关键字筛选增量]")
print(f"    Issue : {len(dept_issue_df):>4} 条 / {dept_issue_uid} 人"
      f"  → {dept_issue_path.relative_to(BASE_DIR)}")
print(f"    PR    : {len(dept_pr_df):>4} 条 / {dept_pr_uid} 人"
      f"  → {dept_pr_path.relative_to(BASE_DIR)}")
print(f"  {'─' * (W - 2)}")
print(f"  [entry 本期新增]")
print(f"    raw文件 entry外华为: {len(raw_new_hw_ids):>4} 人")
if new_hw_filtered_to_black:
    print(f"    其中被部门过滤 :  {len(new_hw_filtered_to_black):>3} 人  ⚠️")
print(f"    最终确认新增   : {len(to_add_entry):>4} 人"
      f"  → {entry_snapshot.relative_to(BASE_DIR)}")
print(f"  {'─' * (W - 2)}")
print(f"  [本次四级部门关键字筛选汇总]")
print(f"    关键字: {' '.join(keywords)}")
print(f"    完成 {new_black_total} 个黑名单人员 search，"
      f"涉及 Issue {len(dept_issue_df)} 条，PR {len(dept_pr_df)} 条")
print(f"  {'─' * (W - 2)}")
print(f"  [更新华为可参评]")
print(f"    Issue  {final_issue_cnt} 条（涉及 {final_issue_uid} 人）")
print(f"    PR     {final_pr_m_cnt} 条（已合入，涉及 {final_pr_m_uid} 人）")
print(f"  {'─' * (W - 2)}")
print(f"  新增黑名单人员/备案人员已回填 ✅")
print(f"    黑名单快照  → {bf_snapshot.relative_to(BASE_DIR)}")
print(f"    entry快照   → {entry_snapshot.relative_to(BASE_DIR)}")
print(f"{'=' * W}\n")
