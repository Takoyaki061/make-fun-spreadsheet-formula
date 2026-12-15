import os

ENTRY = """Find what's missing — in one spill (Excel 365)
Paste in D2:
=IFERROR(UNIQUE(FILTER(A2:A,(A2:A<>"")*ISNA(MATCH(A2:A,B2:B,0)))),"✓ Nothing missing")

Example:
A Orders | B Shipped | D result
101      | 102       | 101
102      | 104       | 103
103      | 105       |
101      |           |
104      |           |

When to use: reconciling orders vs shipped, invoices vs payments, or roster vs sign-ins. It replaces a lookup helper column dragged down 1,000 rows, filtering the #N/As, then deleting duplicates by eye — and it updates live as column B grows. Swap A and B to ask the reverse question.

Error checklist:
• #SPILL! → clear the cells below D2.
• Everything shows as missing → IDs are text in one list and numbers in the other ("101" ≠ 101); convert both to the same type.
• One stubborn ID → trailing space; TRIM it.
• Header appears in result → keep ranges starting at row 2 (A2:A, B2:B), not A:A.
• Blank rows → already ignored by the A2:A<>"" term; don't delete it.
"""


def main() -> None:
    os.makedirs("/output", exist_ok=True)
    with open("/output/entry.txt", "w", encoding="utf-8") as f:
        f.write(ENTRY)


if __name__ == "__main__":
    main()
