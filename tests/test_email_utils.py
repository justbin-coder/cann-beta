import unittest

from email_utils import pick_gitcode_email


class GitcodeEmailTest(unittest.TestCase):
    def test_bound_huawei_email_has_priority(self):
        self.assertEqual(
            pick_gitcode_email({
                "已绑定的华为邮箱": " bound@huawei.com ",
                "申请人邮箱": "applicant@example.com",
            }),
            "bound@huawei.com",
        )

    def test_applicant_email_is_fallback_when_bound_email_is_empty(self):
        self.assertEqual(
            pick_gitcode_email({
                "已绑定的华为邮箱": "nan",
                "申请人邮箱": " applicant@huawei.com ",
            }),
            "applicant@huawei.com",
        )

    def test_returns_empty_only_when_no_usable_email_exists(self):
        self.assertEqual(
            pick_gitcode_email({
                "已绑定的华为邮箱": "",
                "申请人邮箱": "None",
            }),
            "",
        )


if __name__ == "__main__":
    unittest.main()
