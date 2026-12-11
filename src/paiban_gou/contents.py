"""What the user is told about updating the contents (and the lists) in WPS or Word.

One place, so that every message says the same thing. The thesis comes out with the contents as a field that still
shows its placeholder text; the user updates it with a right click on that text (「更新域」). Selecting everything and
pressing F9 does the same for every field at once, and is named second. A thesis has one such field for the contents,
and one more for each list of figures or tables: each of them has to be updated."""
from __future__ import annotations

#: the step as a clause inside a longer instruction ("…，保存，再输出为 PDF"): the continued-table messages use it
UPDATE_HOW = "在目录上点右键选「更新域」更新（有图清单、表清单的，每个清单也各更新一次；也可以全选按 F9）"

CHECK_AFTER = "更新完，核对页码、层级、缩进和字体"


def update_note(placeholder: str, list_placeholder: str, *, contents: bool = True, lists: bool = False) -> str:
    """How to update the fields that still show their placeholder text, and what to look at afterwards.
    ``contents`` and ``lists``: which of the two are still to be updated."""
    if contents:
        steps = (f"在 WPS 或 Word 里更新目录：选中目录里「{placeholder}」这句占位文字，点右键，"
                 "选「更新域」（弹出选项时选「更新整个目录」），目录要更新两次")
        if lists:
            steps += (f"；图清单、表清单各是一个域，每一个都要选中里面的「{list_placeholder}」，同样右键更新；"
                      "也可以全选（Ctrl+A）按 F9，一次更新全部")
        else:
            steps += "；也可以全选（Ctrl+A）按 F9"
    else:
        steps = (f"在 WPS 或 Word 里更新图清单、表清单：每一个都选中里面的「{list_placeholder}」这句占位文字，"
                 "点右键，选「更新域」；也可以全选（Ctrl+A）按 F9")
    return f"{steps}。{CHECK_AFTER}"
