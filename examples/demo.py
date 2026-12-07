# -*- coding: utf-8 -*-
"""Demo: generate a plain .docx report, audit it, and also test --strip on a fancy .docx."""
import os
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(ROOT, "scripts"))

from dumbdoc import (
    create_plain_doc,
    add_title,
    add_h1,
    add_text,
    add_code,
    add_plain_table,
    audit_docx,
)


def main():
    out = os.path.join(ROOT, "examples", "sample_plain_report.docx")
    doc = create_plain_doc()
    add_title(doc, "Lab 4 Report: Checkout System Testing")

    add_h1(doc, "1. Black-Box Test Cases")
    add_text(doc, "Key test cases covering cart quantity limits (1-99) and the $99 free-shipping boundary:")
    add_plain_table(
        doc,
        ["ID", "Test Case", "Expected", "Actual", "Result"],
        [
            ["TC-01", "Add 2 items", "Success, qty = 2", "Success, qty = 2", "Pass"],
            ["TC-02", "Add 100 items", "Fail (limit 1-99)", "Accepted, qty = 100 (D1)", "Fail"],
            ["TC-03", "Subtotal $99.00", "Free shipping ($99)", "$10 shipping ($109, D3)", "Fail"],
        ],
        col_widths_cm=[1.6, 3.2, 4.2, 4.8, 2.2],
        font_name="Times New Roman",
    )

    add_h1(doc, "2. Key Unit Test")
    add_code(
        doc,
        "@Test\n"
        "void freeShippingAtExact99() {\n"
        "    assertEquals(0, PriceCalculator.getShipping(99.00), 0.01);\n"
        "}",
        font_name="Times New Roman",
    )

    add_h1(doc, "3. Defect Summary")
    add_text(
        doc,
        "Found two boundary bugs: CartService.add checks quantity > 100 instead of > 99, "
        "and PriceCalculator.getShipping checks subtotal > 99 instead of >= 99.",
        font_name="Times New Roman",
    )

    doc.save(out)
    issues = audit_docx(out)
    print("Generated:", out)
    print("Audit issues:", issues)
    assert not issues, f"Expected clean report, got: {issues}"


if __name__ == "__main__":
    main()
