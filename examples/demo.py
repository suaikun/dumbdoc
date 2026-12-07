# -*- coding: utf-8 -*-
"""生成一份朴素 Word 示例报告并自动运行 AI 痕迹检测。"""
import os
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(ROOT, "scripts"))

from plain_docx_helper import (
    create_plain_doc,
    add_title,
    add_h1,
    add_text,
    add_code,
    add_plain_table,
    audit_docx_plainness,
)


def main():
    out = os.path.join(ROOT, "examples", "sample_plain_report.docx")
    doc = create_plain_doc()
    add_title(doc, "软件测试实验报告（示例）")

    add_h1(doc, "1. 测试用例与结果")
    add_text(doc, "针对购物车加购与结算功能，按等价类和边界值设计了 3 条核心用例并实测如下：")
    add_plain_table(
        doc,
        ["编号", "测试场景", "预期结果", "实际结果", "是否通过"],
        [
            ["TC-01", "正常加购 2 件商品", "加购成功，数量为 2", "加购成功，数量为 2", "通过"],
            ["TC-02", "边界值加购 100 件", "超出 1~99 限制，加购失败", "返回成功，数量为 100", "未通过"],
            ["TC-03", "折后恰好 99 元结算", "免运费，应付 99.00 元", "收取 10 元运费，应付 109.00 元", "未通过"],
        ],
        col_widths_cm=[1.8, 3.8, 4.2, 4.8, 2.4],
    )

    add_h1(doc, "2. 关键测试代码")
    add_code(
        doc,
        "@Test\n"
        "void 折后恰好99免运费() {\n"
        "    assertEquals(0, PriceCalculator.getShipping(99.00), 0.01);\n"
        "}"
    )

    add_h1(doc, "3. 缺陷记录")
    add_text(doc, "实测共发现两处边界错误：加购上限判断写为 > 100（应为 > 99），免运费判断写为 > 99（应为 >= 99）。")

    doc.save(out)
    issues = audit_docx_plainness(out)
    print("Generated:", out)
    print("Audit issues:", issues)


if __name__ == "__main__":
    main()
