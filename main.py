import os

ENTRY = """Unpaid invoices in one paste (Excel 365)
Paste in D2:
=IFERROR(SORT(UNIQUE(FILTER(A2:A1000,(A2:A1000<>"")*ISNA(MATCH(A2:A1000,B2:B1000,0))))),"All matched")
When to use: month-end reconciliation - A lists invoices sent, B payments received. It spills unpaid invoices sorted, updating as payments land, replacing ~800 Ctrl+F checks (or VLOOKUP + drag + filter + dedupe + sort, about an hour) with one paste.
Example
A: INV-101, INV-102, INV-103, INV-101, (blank)
B: INV-102, INV-104
D2 spills:
INV-101
INV-103
INV-101 once despite twice in A; blank skipped.
Error checklist
- #SPILL!: cells under D2 full; clear them so the list can spill.
- Paid invoice still shows: its B entry is outside B2:B1000, or IDs differ (trailing space, text 001 vs 1). Extend range; make IDs match exactly.
- "All matched" is success: FILTER found none, IFERROR turns its #CALC! into those words.
- Rows past 1000 ignored: raise both 1000s together, keep ranges equal, start row 2 so headers never match."""

def main():
    out_dir = "/output"
    os.makedirs(out_dir, exist_ok=True)
    with open(os.path.join(out_dir, "entry.txt"), "w", encoding="utf-8", newline="\n") as f:
        f.write(ENTRY)

if __name__ == "__main__":
    main()
