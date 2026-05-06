"""
entry-form-3 人员分类脚本
规则:
  entry-invalid : 华为工号总长度 < 6（工号非空）
  entry-wx      : 满足任一外包规则（见下）
  entry-huawei  : 其余（含工号为空）

外包识别规则（满足任一即为外包）:
  ① 以 300 / 600 / 84 开头
  ② 以 [任意字母] + 300 / 600 / 84 开头（如 a300、b600、c84）
  ③ 包含 wx（不区分大小写）
"""

import re
import pandas as pd
from pathlib import Path

BASE_DIR   = Path(__file__).parent
INPUT_DIR  = BASE_DIR / "input"
OUTPUT_DIR = BASE_DIR / "output"
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

# 外包工号正则（不区分大小写）
# ^(300|600|84)           → 直接以 300 / 600 / 84 开头
# ^[a-zA-Z](300|600|84)  → 单字母前缀 + 300 / 600 / 84 开头
# wx                      → 任意位置含 wx
WX_PATTERN = re.compile(
    r'^(300|600|84|[a-zA-Z](300|600|84))|wx',
    re.IGNORECASE
)
INVALID_MIN_LEN = 6   # 工号总长度最小值（严格小于此值为异常）


def classify_id(work_id) -> str:
    """
    返回分类标签: 'invalid' | 'wx' | 'huawei'
    工号为空 → huawei
    """
    if pd.isna(work_id) or str(work_id).strip() == "":
        return "huawei"

    wid = str(work_id).strip()

    if len(wid) < INVALID_MIN_LEN:
        return "invalid"

    if WX_PATTERN.search(wid):
        return "wx"

    return "huawei"


# ── 读取 ──────────────────────────────────────────────────────────────────────
print("\n" + "=" * 60)
print("  读取 entry-form-3.xlsx")
print("=" * 60)

df = pd.read_excel(INPUT_DIR / "entry-form-3.xlsx")
print(f"  总行数: {len(df)}")
print(f"  列名:   {list(df.columns)}")

# ── 分类 ──────────────────────────────────────────────────────────────────────
print("\n" + "=" * 60)
print("  分类处理")
print("=" * 60)

df["_label"] = df["华为工号"].apply(classify_id)

entry_huawei  = df[df["_label"] == "huawei"].drop(columns=["_label"]).copy()
entry_wx      = df[df["_label"] == "wx"].drop(columns=["_label"]).copy()
entry_invalid = df[df["_label"] == "invalid"].drop(columns=["_label"]).copy()

# 工号为空的计入 huawei，单独提示
empty_wid = df["华为工号"].isna() | (df["华为工号"].astype(str).str.strip() == "")
empty_cnt = empty_wid.sum()

print(f"  entry-huawei  : {len(entry_huawei):>5} 行（含工号为空 {empty_cnt} 行）")
print(f"  entry-wx      : {len(entry_wx):>5} 行")
print(f"  entry-invalid : {len(entry_invalid):>5} 行（工号长度 < {INVALID_MIN_LEN} 位）")
print(f"  合计验证      : {len(entry_huawei) + len(entry_wx) + len(entry_invalid)} 行"
      f"  {'✅ 与原始一致' if len(entry_huawei) + len(entry_wx) + len(entry_invalid) == len(df) else '❌ 行数不符，请检查'}")

# ── 输出 ──────────────────────────────────────────────────────────────────────
out_path = INPUT_DIR / "entry-classified.xlsx"
with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
    entry_huawei.to_excel(writer,  sheet_name="entry-huawei",  index=False)
    entry_wx.to_excel(writer,      sheet_name="entry-wx",      index=False)
    entry_invalid.to_excel(writer, sheet_name="entry-invalid", index=False)

print(f"\n  [保存] input/entry-classified.xlsx")
print(f"         └─ sheet: entry-huawei  ({len(entry_huawei)} 行)")
print(f"         └─ sheet: entry-wx      ({len(entry_wx)} 行)")
print(f"         └─ sheet: entry-invalid ({len(entry_invalid)} 行)")
print("\n  ✅ 分类完成。\n")
