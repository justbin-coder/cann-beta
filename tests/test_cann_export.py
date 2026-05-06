import csv
import math
import tempfile
import unittest
from pathlib import Path

from cann_export import (
    build_cann_data_rows,
    build_dept_distribution,
    build_final_summary_rows,
    build_final_summary_text,
    export_cann_data,
    export_final_summary,
)


class CannExportTest(unittest.TestCase):
    def test_build_cann_data_rows_maps_business_metrics_to_dashboard_ids(self):
        rows = build_cann_data_rows({
            "total_issue_count": 10,
            "total_pr_count": 8,
            "total_pr_merged_count": 6,
            "pure_external_issue_count": 3,
            "pure_external_pr_count": 2,
            "pure_external_pr_merged_count": 1,
            "external_rate": "31.2%",
            "internal_issue_count": 7,
            "internal_pr_count": 6,
            "internal_pr_merged_count": 5,
            "huawei_owned_issue_after_black_count": 5,
            "huawei_owned_pr_after_black_merged_count": 4,
            "eligible_issue_count": 4,
            "eligible_issue_user_count": 3,
            "eligible_pr_merged_count": 2,
            "eligible_pr_user_count": 2,
        })

        self.assertEqual(rows[0], ("metric", "value"))
        data = dict(rows[1:])
        self.assertEqual(data["total_issue_count"], "10")
        self.assertEqual(data["external_rate"], "31.2%")
        self.assertEqual(data["eligible_pr_user_count"], "2")

    def test_build_dept_distribution_counts_unknown_departments(self):
        rows = [
            {"四级部门": "编译器"},
            {"四级部门": "编译器"},
            {"四级部门": ""},
            {"四级部门": None},
            {"四级部门": math.nan},
            {"四级部门": "框架"},
        ]

        self.assertEqual(
            build_dept_distribution(rows),
            [("department", "value"), ("未知", "3"), ("编译器", "2"), ("框架", "1")],
        )

    def test_build_dept_distribution_falls_back_to_third_level_dept(self):
        rows = [
            {"四级部门": "编译器", "三级部门": "软件工程"},
            {"四级部门": "",       "三级部门": "软件工程"},
            {"四级部门": None,     "三级部门": "算法部"},
            {"四级部门": math.nan, "三级部门": ""},
            {"四级部门": "",       "三级部门": None},
        ]

        self.assertEqual(
            build_dept_distribution(rows),
            [("department", "value"), ("未知", "2"), ("编译器", "1"), ("软件工程", "1"), ("算法部", "1")],
        )

    def test_export_cann_data_writes_data_and_separate_issue_pr_department_charts(self):
        with tempfile.TemporaryDirectory() as tmp:
            out_dir = Path(tmp)
            export_cann_data(
                out_dir,
                metrics={
                    "total_issue_count": 1,
                    "total_pr_count": 1,
                    "total_pr_merged_count": 1,
                    "pure_external_issue_count": 0,
                    "pure_external_pr_count": 0,
                    "pure_external_pr_merged_count": 0,
                    "external_rate": "0.0%",
                    "internal_issue_count": 1,
                    "internal_pr_count": 1,
                    "internal_pr_merged_count": 1,
                    "huawei_owned_issue_after_black_count": 1,
                    "huawei_owned_pr_after_black_merged_count": 1,
                    "eligible_issue_count": 1,
                    "eligible_issue_user_count": 1,
                    "eligible_pr_merged_count": 1,
                    "eligible_pr_user_count": 1,
                },
                issue_rows=[{"四级部门": "编译器"}],
                pr_rows=[{"四级部门": "框架"}],
            )

            self.assertTrue((out_dir / "data.csv").exists())
            self.assertTrue((out_dir / "charts-issue-dept.csv").exists())
            self.assertTrue((out_dir / "charts-pr-dept.csv").exists())
            self.assertFalse((out_dir / "charts.csv").exists())

            self.assertTrue((out_dir / "data.csv").read_bytes().startswith(b"\xef\xbb\xbf"))

            with (out_dir / "charts-pr-dept.csv").open(newline="", encoding="utf-8-sig") as f:
                self.assertEqual(list(csv.reader(f)), [["department", "value"], ["框架", "1"]])

    def test_build_final_summary_text_formats_the_four_business_statements(self):
        text = build_final_summary_text({
            "total_issue_count": 3345,
            "total_pr_count": 9540,
            "total_pr_merged_count": 5779,
            "pure_external_issue_count": 801,
            "pure_external_pr_count": 521,
            "pure_external_pr_merged_count": 204,
            "external_rate": "10.3%",
            "internal_issue_count": 2544,
            "internal_pr_count": 9019,
            "internal_pr_merged_count": 5575,
            "huawei_owned_issue_after_black_count": 747,
            "huawei_owned_pr_after_black_merged_count": 1448,
            "eligible_issue_count": 284,
            "eligible_issue_user_count": 92,
            "eligible_pr_merged_count": 328,
            "eligible_pr_user_count": 101,
        }, report_label="3月份")

        self.assertIn("1、3月份在GitCode cann组织下，新增issue 3345条；新增PR 9540条（5779条合入）；", text)
        self.assertIn("2、其中，外部提交issue 801条，PR 521条（204条已合入），3月份外部贡献率10.3%；内部提交issue 2544条，PR 9019条（5575条已合入）；", text)
        self.assertIn("3、去除负责cann相关研发人员（黑名单）提交的issue和pr后，华为内部提交的issue 747条，pr 1448条（已合入）；", text)
        self.assertIn("4、基于3再次去除非华为自有员工提交issue和pr（已合入）后，可参与内测评选的issue 284条（92人），pr 328条（101人）。", text)

    def test_export_final_summary_writes_text_and_csv(self):
        with tempfile.TemporaryDirectory() as tmp:
            out_dir = Path(tmp)
            export_final_summary(
                out_dir,
                metrics={
                    "total_issue_count": 1,
                    "total_pr_count": 2,
                    "total_pr_merged_count": 3,
                    "pure_external_issue_count": 4,
                    "pure_external_pr_count": 5,
                    "pure_external_pr_merged_count": 6,
                    "external_rate": "7%",
                    "internal_issue_count": 8,
                    "internal_pr_count": 9,
                    "internal_pr_merged_count": 10,
                    "huawei_owned_issue_after_black_count": 11,
                    "huawei_owned_pr_after_black_merged_count": 12,
                    "eligible_issue_count": 13,
                    "eligible_issue_user_count": 14,
                    "eligible_pr_merged_count": 15,
                    "eligible_pr_user_count": 16,
                },
                report_label="3月份",
            )

            self.assertTrue((out_dir / "final-summary.csv").exists())
            self.assertTrue((out_dir / "final-summary.txt").exists())
            self.assertTrue((out_dir / "final-summary.csv").read_bytes().startswith(b"\xef\xbb\xbf"))

            with (out_dir / "final-summary.csv").open(newline="", encoding="utf-8-sig") as f:
                rows = list(csv.reader(f))
            self.assertEqual(rows[0], ["section", "metric_key", "metric_name", "value", "unit"])
            self.assertEqual(rows[1], ["1", "total_issue_count", "3月份新增issue", "1", "条"])

            self.assertIn("3月份在GitCode cann组织下", (out_dir / "final-summary.txt").read_text(encoding="utf-8"))


if __name__ == "__main__":
    unittest.main()
