import csv
import math
from collections import Counter
from pathlib import Path
from typing import Iterable, Mapping


DASHBOARD_METRICS = [
    "total_issue_count",
    "total_pr_count",
    "total_pr_merged_count",
    "pure_external_issue_count",
    "pure_external_pr_count",
    "pure_external_pr_merged_count",
    "external_rate",
    "internal_issue_count",
    "internal_pr_count",
    "internal_pr_merged_count",
    "huawei_owned_issue_after_black_count",
    "huawei_owned_pr_after_black_merged_count",
    "eligible_issue_count",
    "eligible_issue_user_count",
    "eligible_pr_merged_count",
    "eligible_pr_user_count",
    "total_issue_user_count",
    "total_pr_user_count",
]


def _value_text(value) -> str:
    if value is None:
        return ""
    return str(value)


def _is_blank(value) -> bool:
    if value is None:
        return True
    if isinstance(value, float) and math.isnan(value):
        return True
    return str(value).strip().lower() in {"", "nan", "none"}


def build_cann_data_rows(metrics: Mapping[str, object]) -> list[tuple[str, str]]:
    rows = [("metric", "value")]
    for metric_key in DASHBOARD_METRICS:
        rows.append((metric_key, _value_text(metrics.get(metric_key, 0))))
    return rows


def build_final_summary_rows(
    metrics: Mapping[str, object],
    report_label: str = "本月",
) -> list[tuple[str, str, str, str, str]]:
    rows: list[tuple[str, str, str, str, str]] = [
        ("section", "metric_key", "metric_name", "value", "unit")
    ]
    rows.extend([
        ("1", "total_issue_count", f"{report_label}新增issue", _value_text(metrics.get("total_issue_count", 0)), "条"),
        ("1", "total_pr_count", f"{report_label}新增PR", _value_text(metrics.get("total_pr_count", 0)), "条"),
        ("1", "total_pr_merged_count", f"{report_label}新增PR已合入", _value_text(metrics.get("total_pr_merged_count", 0)), "条"),
        ("2", "pure_external_issue_count", "外部提交issue", _value_text(metrics.get("pure_external_issue_count", 0)), "条"),
        ("2", "pure_external_pr_count", "外部提交PR", _value_text(metrics.get("pure_external_pr_count", 0)), "条"),
        ("2", "pure_external_pr_merged_count", "外部已合入PR", _value_text(metrics.get("pure_external_pr_merged_count", 0)), "条"),
        ("2", "external_rate", "外部贡献率", _value_text(metrics.get("external_rate", 0)), "%"),
        ("2", "internal_issue_count", "内部提交issue", _value_text(metrics.get("internal_issue_count", 0)), "条"),
        ("2", "internal_pr_count", "内部提交PR", _value_text(metrics.get("internal_pr_count", 0)), "条"),
        ("2", "internal_pr_merged_count", "内部已合入PR", _value_text(metrics.get("internal_pr_merged_count", 0)), "条"),
        ("3", "huawei_owned_issue_after_black_count", "去黑名单后华为内部issue", _value_text(metrics.get("huawei_owned_issue_after_black_count", 0)), "条"),
        ("3", "huawei_owned_pr_after_black_merged_count", "去黑名单后华为内部已合入PR", _value_text(metrics.get("huawei_owned_pr_after_black_merged_count", 0)), "条"),
        ("4", "eligible_issue_count", "可参与内测评选issue", _value_text(metrics.get("eligible_issue_count", 0)), "条"),
        ("4", "eligible_issue_user_count", "可参与内测评选issue人数", _value_text(metrics.get("eligible_issue_user_count", 0)), "人"),
        ("4", "eligible_pr_merged_count", "可参与内测评选PR", _value_text(metrics.get("eligible_pr_merged_count", 0)), "条"),
        ("4", "eligible_pr_user_count", "可参与内测评选PR人数", _value_text(metrics.get("eligible_pr_user_count", 0)), "人"),
    ])
    return rows


def build_final_summary_text(
    metrics: Mapping[str, object],
    report_label: str = "本月",
) -> str:
    total_issue_count = _value_text(metrics.get("total_issue_count", 0))
    total_pr_count = _value_text(metrics.get("total_pr_count", 0))
    total_pr_merged_count = _value_text(metrics.get("total_pr_merged_count", 0))
    pure_external_issue_count = _value_text(metrics.get("pure_external_issue_count", 0))
    pure_external_pr_count = _value_text(metrics.get("pure_external_pr_count", 0))
    pure_external_pr_merged_count = _value_text(metrics.get("pure_external_pr_merged_count", 0))
    external_rate = _value_text(metrics.get("external_rate", 0))
    internal_issue_count = _value_text(metrics.get("internal_issue_count", 0))
    internal_pr_count = _value_text(metrics.get("internal_pr_count", 0))
    internal_pr_merged_count = _value_text(metrics.get("internal_pr_merged_count", 0))
    huawei_issue_after_black = _value_text(metrics.get("huawei_owned_issue_after_black_count", 0))
    huawei_pr_after_black = _value_text(metrics.get("huawei_owned_pr_after_black_merged_count", 0))
    eligible_issue_count = _value_text(metrics.get("eligible_issue_count", 0))
    eligible_issue_user_count = _value_text(metrics.get("eligible_issue_user_count", 0))
    eligible_pr_merged_count = _value_text(metrics.get("eligible_pr_merged_count", 0))
    eligible_pr_user_count = _value_text(metrics.get("eligible_pr_user_count", 0))

    return "\n".join([
        f"1、{report_label}在GitCode cann组织下，新增issue {total_issue_count}条；新增PR {total_pr_count}条（{total_pr_merged_count}条合入）；",
        f"2、其中，外部提交issue {pure_external_issue_count}条，PR {pure_external_pr_count}条（{pure_external_pr_merged_count}条已合入），{report_label}外部贡献率{external_rate}；内部提交issue {internal_issue_count}条，PR {internal_pr_count}条（{internal_pr_merged_count}条已合入）；",
        f"3、去除负责cann相关研发人员（黑名单）提交的issue和pr后，华为内部提交的issue {huawei_issue_after_black}条，pr {huawei_pr_after_black}条（已合入）；",
        f"4、基于3再次去除非华为自有员工提交issue和pr（已合入）后，可参与内测评选的issue {eligible_issue_count}条（{eligible_issue_user_count}人），pr {eligible_pr_merged_count}条（{eligible_pr_user_count}人）。",
    ])


def build_dept_distribution(
    rows: Iterable[Mapping[str, object]],
    dept_col: str = "四级部门",
    fallback_col: str = "三级部门",
) -> list[tuple[str, str]]:
    counter: Counter[str] = Counter()
    for row in rows:
        value = row.get(dept_col, "")
        if _is_blank(value) and fallback_col:
            value = row.get(fallback_col, "")
        dept = "未知" if _is_blank(value) else str(value).strip()
        counter[dept] += 1

    return [("department", "value")] + [
        (dept, str(count)) for dept, count in counter.most_common()
    ]


def write_csv(path: Path, rows: Iterable[Iterable[object]]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", newline="", encoding="utf-8-sig") as f:
        writer = csv.writer(f)
        writer.writerows(rows)


def export_cann_data(
    output_dir: Path,
    metrics: Mapping[str, object],
    issue_rows: Iterable[Mapping[str, object]],
    pr_rows: Iterable[Mapping[str, object]],
) -> None:
    output_dir.mkdir(parents=True, exist_ok=True)

    data_rows = build_cann_data_rows(metrics)
    issue_dept_rows = build_dept_distribution(issue_rows)
    pr_dept_rows = build_dept_distribution(pr_rows)

    write_csv(output_dir / "data.csv", data_rows)
    write_csv(output_dir / "charts-issue-dept.csv", issue_dept_rows)
    write_csv(output_dir / "charts-pr-dept.csv", pr_dept_rows)


def export_final_summary(
    output_dir: Path,
    metrics: Mapping[str, object],
    report_label: str = "本月",
) -> None:
    output_dir.mkdir(parents=True, exist_ok=True)
    rows = build_final_summary_rows(metrics, report_label=report_label)
    write_csv(output_dir / "final-summary.csv", rows)
    (output_dir / "final-summary.txt").write_text(
        build_final_summary_text(metrics, report_label=report_label),
        encoding="utf-8",
    )
