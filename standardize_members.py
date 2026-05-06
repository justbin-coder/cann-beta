"""
standardize_members.py
人员数据标准化脚本（两阶段运行）

Phase 1: 生成 stuff-search 查询文件（写入工号/邮箱），供手动触发宏
Phase 2: 读取宏执行结果，写入标准化文件并校验行数一致性

输入文件:
  input/black-raw.xlsx                    黑名单原始文件（ID 列）
  input/entry-classified-raw.xlsx         entry 原始文件（entry-huawei sheet）

输出目录: output/standard/
  black-standard.xlsx                  ← 黑名单标准化
  entry-classified-standard.xlsx       ← entry-huawei（含CLA）+ entry-wx + entry-invalid

反写目标: input/black-standard.xlsx  +  input/entry-classified-standard.xlsx（filter.py 入参）
"""

import re
import pandas as pd
import xlwings as xw

from email_utils import pick_gitcode_email
from pathlib import Path
from shutil import copy2

# ── 路径配置 ──────────────────────────────────────────────────────────────────
BASE_DIR   = Path(__file__).parent
INPUT_DIR  = BASE_DIR / "input"
OUTPUT_DIR = BASE_DIR / "output" / "standard"
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

STUFF_TEMPLATE    = INPUT_DIR / "stuff-search.xls"
SS_BLACK_PATH     = OUTPUT_DIR / "stuff-search-black.xls"
SS_ENTRY_PATH     = OUTPUT_DIR / "stuff-search-entry.xls"

STD_BLACK_PATH    = OUTPUT_DIR / "black-standard.xlsx"
STD_ENTRY_PATH    = OUTPUT_DIR / "entry-classified-standard.xlsx"
IN_BLACK_PATH     = INPUT_DIR  / "black-standard.xlsx"
IN_ENTRY_STD_PATH = INPUT_DIR  / "entry-classified-standard.xlsx"

# stuff-search 列名
QUERY_COL = "工号/域账号/邮件"   # 写入查询值的列
MSG_COL   = "消息"               # 结果状态列：OK = 成功，NOK = 失败

# stuff-search 文件中的实际结果列名（Email 是邮箱的真实列名）
STUFF_RESULT_COLS = ["姓名", "工号", "Email", "部门",
                     "一级部门", "二级部门", "三级部门", "四级部门", "五级部门"]

# 标准化输出列名（Email 重命名为 邮箱）
OUT_RESULT_COLS = ["姓名", "工号", "邮箱", "部门",
                   "一级部门", "二级部门", "三级部门", "四级部门", "五级部门"]

# stuff-search 列名 → 输出列名 映射
STUFF_COL_MAP = dict(zip(STUFF_RESULT_COLS, OUT_RESULT_COLS))

STD_COLS = ["ID"] + OUT_RESULT_COLS + ["备注"]


# ── 工具函数 ──────────────────────────────────────────────────────────────────
def norm(val) -> str:
    return str(val).strip() if not pd.isna(val) else ""


def norm_qv(val) -> str:
    """
    规范化查询值（工号 / 邮箱），消除 pandas 与 xlwings 回读时的数值格式差异。
    pandas 读 int64 → str()  → "12345678"
    xlwings 读同格 → float   → str() → "12345678.0"
    统一处理为 "12345678"，邮箱等非纯数字字符串不受影响。
    """
    if pd.isna(val):
        return ""
    s = str(val).strip()
    if s.endswith(".0"):
        body = s[:-2]
        if body.lstrip("-").isdigit():
            return body
    return s


def is_empty(val) -> bool:
    return pd.isna(val) or str(val).strip().lower() in ("", "nan", "none")


def save(df: pd.DataFrame, path: Path) -> None:
    df.to_excel(path, index=False)
    print(f"  [保存] {path.relative_to(BASE_DIR)}  ({len(df)} 行)")


# ── 读取公共数据（两个阶段都需要）────────────────────────────────────────────
def load_inputs():
    print("\n" + "=" * 60)
    print("  读取输入文件")
    print("=" * 60)

    bf_raw    = pd.read_excel(INPUT_DIR / "black-raw.xlsx")
    entry_xf  = pd.ExcelFile(INPUT_DIR / "entry-classified-raw.xlsx", engine="openpyxl")
    entry_hw  = pd.read_excel(entry_xf, sheet_name="entry-huawei")
    entry_wx  = pd.read_excel(entry_xf, sheet_name="entry-wx")
    entry_inv = pd.read_excel(entry_xf, sheet_name="entry-invalid")

    company_raw = pd.read_excel(INPUT_DIR / "stuff-company.xlsx")
    gitcode_raw = pd.read_excel(INPUT_DIR / "Gitcode.xlsx",
                                sheet_name="各代码仓库的开发者信息")

    print(f"  black-raw           : {len(bf_raw)} 行")
    print(f"  entry-huawei (raw)  : {len(entry_hw)} 行")
    print(f"  entry-huawei 列名   : {list(entry_hw.columns)}")
    print(f"  black-raw 列名      : {list(bf_raw.columns)}")

    # 构建反查表
    _sc = company_raw.dropna(subset=["Column6", "Column1"]).copy()
    company_map = (
        _sc.assign(_k=_sc["Column6"].astype(str).str.strip(),
                   _v=_sc["Column1"].astype(str).str.strip())
           .drop_duplicates("_k").set_index("_k")["_v"].to_dict()
    )

    _gc = gitcode_raw.dropna(subset=["GitCode账号名称"]).copy()
    _gc["_k"] = _gc["GitCode账号名称"].astype(str).str.strip()
    _gc["_v"] = _gc.apply(pick_gitcode_email, axis=1)
    _gc = _gc[~_gc["_v"].str.lower().isin(["", "nan", "none"])]
    gitcode_map = (_gc.drop_duplicates("_k").set_index("_k")["_v"].to_dict())

    # CLA 映射：Column6（用户ID）→ Column10（CLA 状态）
    cla_map: dict = {}
    if "Column6" in company_raw.columns and "Column10" in company_raw.columns:
        _cla = company_raw.dropna(subset=["Column6"]).copy()
        cla_map = (
            _cla.assign(_k=_cla["Column6"].astype(str).str.strip(),
                        _v=_cla["Column10"].apply(
                            lambda v: "" if pd.isna(v) else str(v).strip()))
               .drop_duplicates("_k").set_index("_k")["_v"].to_dict()
        )
    else:
        print("  ⚠️  stuff-company 中未找到 Column10，CLA 列将留空")

    print(f"  stuff-company 映射  : {len(company_map)} 条")
    print(f"  Gitcode 映射        : {len(gitcode_map)} 条")
    print(f"  CLA 映射 (Column10) : {len(cla_map)} 条")

    return bf_raw, entry_hw, entry_wx, entry_inv, company_map, gitcode_map, cla_map


def find_query_val(uid: str, workid: str,
                   company_map: dict, gitcode_map: dict) -> str:
    """entry: 优先工号；black/工号空: 反查邮箱"""
    if workid:
        return workid
    if uid in company_map:
        return company_map[uid]
    if uid in gitcode_map:
        return gitcode_map[uid]
    return ""


def build_records(df: pd.DataFrame, id_col: str,
                  company_map: dict, gitcode_map: dict,
                  workid_col: str = "",
                  label: str = "",
                  notfound_reason: str = "未找到邮箱/工号，无法查询") -> list:
    """
    所有非空行都会进入 records，区别在于：
      found=True  → 有查询入参（qv 非空），会写入 stuff-search；宏返回结果则填完整数据。
      found=False → 无查询入参，直接输出空行 + notfound_reason 备注。
    """
    records = []
    # 诊断计数
    d_empty_id  = 0   # ID 与工号都为空，跳过（真正的空行）
    d_has_wid   = 0   # 有华为工号，直接查询
    d_via_comp  = 0   # 工号空，从 stuff-company 取到邮箱
    d_via_gc    = 0   # 工号空，从 Gitcode 取到邮箱
    d_notfound  = 0   # 三条路都没有 → 输出空行 + 备注

    if workid_col and workid_col not in df.columns:
        print(f"  ⚠️  [{label}] workid_col='{workid_col}' 不在列名中！"
              f"实际列名: {list(df.columns)}")

    for _, row in df.iterrows():
        uid = norm_qv(row.get(id_col, ""))
        wid = norm_qv(row.get(workid_col, "")) if workid_col and workid_col in df.columns else ""

        # 记录标识：优先用 ID；ID 空时用工号兜底（entry：工号全有、ID 可能为空）
        record_id = uid if uid else wid
        if not record_id:
            d_empty_id += 1
            continue   # ID 与工号均为空 → 真正的空行，不写入输出

        qv = find_query_val(uid, wid, company_map, gitcode_map)

        if wid:
            d_has_wid += 1
        elif uid in company_map:
            d_via_comp += 1
        elif uid in gitcode_map:
            d_via_gc += 1
        else:
            d_notfound += 1   # 无入参 → found=False，输出时加备注

        reason = "" if qv else notfound_reason
        records.append({"id": record_id, "query_val": qv,
                        "found": bool(qv), "reason": reason})

    if label:
        total = len(df)
        print(f"\n  [{label}] 查询入参来源诊断（共 {total} 行）:")
        print(f"    ID/工号均为空（跳过）         : {d_empty_id:>4}")
        print(f"    有华为工号 → 直接查询         : {d_has_wid:>4}")
        print(f"    无工号, 命中 stuff-company    : {d_via_comp:>4}")
        print(f"    无工号, 命中 Gitcode          : {d_via_gc:>4}")
        print(f"    无入参 → 空行+备注            : {d_notfound:>4}")
        found_total = d_has_wid + d_via_comp + d_via_gc
        print(f"    ──────────────────────────────────────────")
        print(f"    有效可查询合计                : {found_total:>4}")
        print(f"    输出总行数（含空行备注）       : {found_total + d_notfound:>4}")

    return records


# ════════════════════════════════════════════════════════════════
# PHASE 1: 生成 stuff-search 查询文件
# ════════════════════════════════════════════════════════════════
def phase1():
    bf_raw, entry_hw, _wx, _inv, company_map, gitcode_map, _cla = load_inputs()

    bf_records    = build_records(bf_raw,   "ID",
                                  company_map, gitcode_map,
                                  label="黑名单")
    entry_records = build_records(entry_hw, "ID",
                                  company_map, gitcode_map,
                                  workid_col="华为工号",
                                  label="entry-huawei",
                                  notfound_reason="华为工号为空，无法通过ID获取查询入参")

    bf_found    = [r for r in bf_records    if r["found"]]
    bf_notfound = [r for r in bf_records    if not r["found"]]
    en_found    = [r for r in entry_records if r["found"]]
    en_notfound = [r for r in entry_records if not r["found"]]

    if not STUFF_TEMPLATE.exists():
        raise FileNotFoundError(f"模板文件不存在: {STUFF_TEMPLATE}")

    def write_to_template(records: list, out_path: Path, label: str):
        if not records:
            print(f"  [{label}] 无有效记录，跳过")
            return
        copy2(str(STUFF_TEMPLATE), str(out_path))
        app = xw.App(visible=False, add_book=False)
        try:
            wb = app.books.open(str(out_path.resolve()))
            ws = wb.sheets[0]

            headers = ws.range("A1").expand("right").value
            if not isinstance(headers, list):
                headers = [headers]
            if QUERY_COL not in headers:
                raise ValueError(f"未找到列 '{QUERY_COL}'，实际表头: {headers}")
            col_idx = headers.index(QUERY_COL) + 1

            # 清空旧数据行
            last_row = ws.cells.last_cell.row
            if last_row >= 2:
                ws.range((2, col_idx), (last_row, col_idx)).clear_contents()

            # 写入查询值
            for i, rec in enumerate(records):
                ws.range(2 + i, col_idx).value = rec["query_val"]

            wb.save()
            wb.close()
        finally:
            app.quit()

        print(f"  [{label}] 已写入 {len(records)} 条查询值 → {out_path.name}")

    print("\n" + "=" * 60)
    print("  写入 stuff-search 查询文件")
    print("=" * 60)
    write_to_template(bf_found,  SS_BLACK_PATH, "黑名单")
    write_to_template(en_found,  SS_ENTRY_PATH, "entry")

    # 保存 not-found 列表供 Phase 2 使用
    pd.DataFrame(bf_notfound).to_excel(
        OUTPUT_DIR / "_bf_notfound.xlsx", index=False)
    pd.DataFrame(en_notfound).to_excel(
        OUTPUT_DIR / "_en_notfound.xlsx", index=False)

    print(f"\n{'=' * 60}")
    print("  ✅ Phase 1 完成。")
    print("  请在 Excel 中打开以下文件，手动点击【查询】按钮：")
    print(f"    {SS_BLACK_PATH}")
    print(f"    {SS_ENTRY_PATH}")
    print("  查询完成并保存后，重新运行本脚本选择 Phase 2。")
    print(f"{'=' * 60}\n")


# ════════════════════════════════════════════════════════════════
# PHASE 2: 读取宏结果，写入标准化文件 + 行数校验
# ════════════════════════════════════════════════════════════════
def phase2():
    bf_raw, entry_hw, entry_wx, entry_inv, company_map, gitcode_map, cla_map = load_inputs()

    # 重建 records（用于 query_val → id 反查）
    bf_records    = build_records(bf_raw,   "ID",
                                  company_map, gitcode_map,
                                  label="黑名单")
    entry_records = build_records(entry_hw, "ID",
                                  company_map, gitcode_map,
                                  workid_col="华为工号",
                                  label="entry-huawei",
                                  notfound_reason="华为工号为空，无法通过ID获取查询入参")

    bf_found    = [r for r in bf_records    if r["found"]]
    bf_notfound = [r for r in bf_records    if not r["found"]]
    en_found    = [r for r in entry_records if r["found"]]
    en_notfound = [r for r in entry_records if not r["found"]]

    # 读取 not-found 缓存（Phase 1 生成）
    nf_bf_path = OUTPUT_DIR / "_bf_notfound.xlsx"
    nf_en_path = OUTPUT_DIR / "_en_notfound.xlsx"
    if nf_bf_path.exists():
        bf_notfound = pd.read_excel(nf_bf_path).to_dict("records")
    if nf_en_path.exists():
        en_notfound = pd.read_excel(nf_en_path).to_dict("records")

    _EMPTY_SS_COLS = [QUERY_COL, MSG_COL] + STUFF_RESULT_COLS

    def read_ss_result(path: Path, label: str) -> pd.DataFrame:
        """
        读取宏执行后的 stuff-search 文件，保留完整行顺序（不过滤空行）。
        行位置与 Phase 1 写入的 found_records 顺序一一对应，后续按位置匹配，无需 key 比对。
        """
        if not path.exists():
            print(f"  ⚠️  [{label}] 文件不存在: {path.name}，跳过读取")
            return pd.DataFrame(columns=_EMPTY_SS_COLS)
        app = xw.App(visible=False, add_book=False)
        try:
            wb = app.books.open(str(path.resolve()))
            ws = wb.sheets[0]
            used = ws.used_range.value
            wb.close()
        finally:
            app.quit()

        if not used or len(used) < 2:
            print(f"  ⚠️  [{label}] 文件无有效数据")
            return pd.DataFrame(columns=_EMPTY_SS_COLS)

        # 不过滤任何行，保留位置顺序与 Phase 1 写入一致
        df = pd.DataFrame(used[1:], columns=used[0]).reset_index(drop=True)

        # 统计 OK / NOK
        if MSG_COL in df.columns:
            ok_cnt  = (df[MSG_COL].astype(str).str.strip().str.upper() == "OK").sum()
            nok_cnt = (df[MSG_COL].astype(str).str.strip().str.upper() == "NOK").sum()
            print(f"  [{label}] 读取宏结果: {len(df)} 行"
                  f"（OK: {ok_cnt}，NOK: {nok_cnt}）")
        else:
            print(f"  [{label}] 读取宏结果: {len(df)} 行"
                  f"（未找到 '{MSG_COL}' 列，全部视为 OK）")
        return df

    print("\n" + "=" * 60)
    print("  读取宏执行结果")
    print("=" * 60)
    result_black = read_ss_result(SS_BLACK_PATH, "黑名单")
    result_entry = read_ss_result(SS_ENTRY_PATH, "entry")

    # ── 构建标准化表格 ────────────────────────────────────────────────────────
    def build_standard(found_records, notfound_records,
                       result_df: pd.DataFrame, label: str) -> pd.DataFrame:
        """
        按行位置匹配：Phase 1 向 stuff-search 第 i 行写入 found_records[i] 的查询值，
        宏在同一行填回结果，Phase 2 直接取 result_df.iloc[i] 的数据，
        无需 key 比对，彻底规避 pandas/xlwings 数值类型差异问题。

        输出顺序（三段）：
          ① 位置 i 存在且 消息=OK     → 完整数据，备注为空
          ② 位置 i 存在但 消息≠OK     → 字段全空，备注="stuff-search查询失败(NOK)"
             位置 i 超出 result_df 范围 → 字段全空，备注="stuff-search未返回查询结果"
          ③ 无入参（notfound_records） → 字段全空，备注取 record["reason"]
        """
        def _empty_row(uid: str, reason: str) -> dict:
            row = {"ID": uid}
            for col in OUT_RESULT_COLS:
                row[col] = ""
            row["备注"] = reason
            return row

        has_msg  = (not result_df.empty) and (MSG_COL in result_df.columns)
        total_rs = len(result_df)

        rows_ok:      list = []
        rows_nok:     list = []
        rows_invalid: list = []

        for i, rec in enumerate(found_records):
            uid = rec["id"]
            if i >= total_rs:
                # ② stuff-search 行数不足（宏未处理到该行）
                rows_nok.append(_empty_row(uid, "stuff-search未返回查询结果"))
                continue

            rrow = result_df.iloc[i]
            msg  = str(rrow.get(MSG_COL, "")).strip().upper() if has_msg else "OK"

            if msg == "OK":
                # ① 直接按 STUFF_COL_MAP 映射结果列（Email → 邮箱 等）
                row = {"ID": uid}
                for sc, oc in STUFF_COL_MAP.items():
                    row[oc] = rrow.get(sc, "")
                row["备注"] = ""
                rows_ok.append(row)
            else:
                # ② NOK
                rows_nok.append(_empty_row(uid, "stuff-search查询失败(NOK)"))

        for rec in notfound_records:
            # ③ 无入参
            rows_invalid.append(
                _empty_row(rec["id"], rec.get("reason", "未找到邮箱/工号，无法查询"))
            )

        rows = rows_ok + rows_nok + rows_invalid
        print(f"  [{label}] 输出构成:"
              f" ① OK {len(rows_ok)} 行"
              f" | ② NOK/未返回 {len(rows_nok)} 行"
              f" | ③ 无入参 {len(rows_invalid)} 行"
              f" | 合计 {len(rows)} 行")

        return pd.DataFrame(rows, columns=STD_COLS)

    std_black = build_standard(bf_found, bf_notfound, result_black, "黑名单")
    std_entry = build_standard(en_found, en_notfound, result_entry, "entry")

    # 从 stuff-company Column10 回填 CLA 列
    std_entry["CLA"] = std_entry["ID"].apply(lambda uid: cla_map.get(norm(uid), ""))
    cla_filled = (std_entry["CLA"] != "").sum()
    print(f"\n  CLA 回填: {cla_filled}/{len(std_entry)} 行命中")

    # ── 行数校验 ──────────────────────────────────────────────────────────────
    print("\n" + "=" * 60)
    print("  行数一致性校验")
    print("=" * 60)

    def validate(raw_df: pd.DataFrame, std_df: pd.DataFrame,
                 found: list, notfound: list,
                 result_df: pd.DataFrame, label: str) -> bool:
        # 预期输出 = found（有入参，含宏有/无结果）+ notfound（无入参）
        expected    = len(found) + len(notfound)
        std_total   = len(std_df)
        macro_rows  = len(result_df)
        ok          = (std_total == expected)

        ok_cnt  = nok_cnt = 0
        if not result_df.empty and MSG_COL in result_df.columns:
            ok_cnt  = (result_df[MSG_COL].astype(str).str.strip().str.upper() == "OK").sum()
            nok_cnt = macro_rows - ok_cnt

        print(f"\n  [{label}]")
        print(f"    原始文件总行数        : {len(raw_df)}")
        print(f"    预期输出行数          : {expected}  (有入参 {len(found)} + 无入参 {len(notfound)})")
        print(f"      ├─ 宏返回 OK        : {ok_cnt}")
        print(f"      ├─ 宏返回 NOK       : {nok_cnt}")
        print(f"      ├─ 宏未返回         : {len(found) - macro_rows}")
        print(f"      └─ 无入参(备注)     : {len(notfound)}")
        print(f"    标准化输出行数        : {std_total}")

        if ok:
            print(f"    ✅ 行数一致（{std_total} == {expected}）")
        else:
            diff = std_total - expected
            print(f"    ❌ 行数不一致！差值: {diff:+d}")
            if macro_rows > len(found):
                print(f"       可能原因 ① 宏返回行数多于写入行数："
                      f"写入 {len(found)} 条，宏返回 {macro_rows} 条，"
                      f"请检查 stuff-search 文件是否有残留数据")
            if std_total != expected:
                print(f"       可能原因 ② build_standard 输出行丢失或重复，请检查逻辑")
        return ok

    ok_black = validate(bf_raw,   std_black, bf_found, bf_notfound,
                        result_black, "黑名单")
    ok_entry = validate(entry_hw, std_entry, en_found, en_notfound,
                        result_entry, "entry")

    # ── 输出标准化文件 ────────────────────────────────────────────────────────
    print("\n" + "=" * 60)
    print("  输出标准化文件")
    print("=" * 60)
    save(std_black, STD_BLACK_PATH)

    def _save_entry_classified(path: Path) -> None:
        with pd.ExcelWriter(path, engine="openpyxl") as writer:
            std_entry.to_excel(writer, sheet_name="entry-huawei", index=False)
            entry_wx.to_excel(writer,  sheet_name="entry-wx",     index=False)
            entry_inv.to_excel(writer, sheet_name="entry-invalid", index=False)
        print(f"  [保存] {path.relative_to(BASE_DIR)}"
              f"  (entry-huawei {len(std_entry)} 行"
              f" / entry-wx {len(entry_wx)} 行"
              f" / entry-invalid {len(entry_inv)} 行)")

    _save_entry_classified(STD_ENTRY_PATH)

    # ── 反写 input/（filter.py 入参） ─────────────────────────────────────────
    print("\n" + "=" * 60)
    print("  反写 input/（filter.py 入参）")
    print("=" * 60)
    save(std_black, IN_BLACK_PATH)
    _save_entry_classified(IN_ENTRY_STD_PATH)

    # 清理临时缓存
    for p in [nf_bf_path, nf_en_path]:
        if p.exists():
            p.unlink()

    print(f"\n{'=' * 60}")
    if ok_black and ok_entry:
        print("  ✅ Phase 2 完成，行数校验全部通过。")
    else:
        print("  ⚠️  Phase 2 完成，但存在行数不一致，请根据上方原因排查。")
    print(f"{'=' * 60}\n")


# ── 入口：选择阶段 ────────────────────────────────────────────────────────────
if __name__ == "__main__":
    print("\n" + "=" * 60)
    print("  standardize_members.py")
    print("=" * 60)
    print("  1. Phase 1 — 生成 stuff-search 查询文件（手动点查询按钮前运行）")
    print("  2. Phase 2 — 读取宏结果并写入标准化文件（手动点完查询后运行）")
    choice = input("\n  请输入 1 或 2: ").strip()

    if choice == "1":
        phase1()
    elif choice == "2":
        phase2()
    else:
        print("  无效输入，请输入 1 或 2。")
