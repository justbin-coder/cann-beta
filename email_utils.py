def is_blank_value(value) -> bool:
    if value is None:
        return True
    text = str(value).strip()
    return text == "" or text.lower() in {"nan", "none"}


def pick_gitcode_email(row) -> str:
    for col in ("已绑定的华为邮箱", "申请人邮箱"):
        value = row.get(col, "")
        if not is_blank_value(value):
            return str(value).strip()
    return ""
