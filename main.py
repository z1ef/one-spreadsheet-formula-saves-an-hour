import os

ENTRY = """Month totals that build themselves (Excel 365)
Pain: month-end = rebuild the pivot, drag SUMIFS for each new month (~45 min x 12 a year).
Setup: bank/card export in A=Date, B=Amount, headers row 1. Paste in D2:
=LET(d,FILTER(A2:A5000,A2:A5000<>""),m,SORT(UNIQUE(EOMONTH(d,-1)+1)),HSTACK(TEXT(m,"yyyy-mm"),MAP(m,LAMBDA(x,SUMIFS(B2:B5000,A2:A5000,">="&x,A2:A5000,"<"&EDATE(x,1))))))
It spills one sorted row per month; new months appear themselves, refunds net in. No dragging, no refresh.
Example (A|B): 2026-01-03|120, 2026-01-20|80, 2026-02-02|50, 2026-02-15|70, 2026-03-01|200
D2 spills:
2026-01 | 200
2026-02 | 120
2026-03 | 200
(Jan 120+80=200; Feb 50+70=120.)
Fix-it checklist
- #SPILL!: clear whatever sits in D2:E below.
- #VALUE!: a date is text; retype it or use Data > Text to Columns.
- Total 0 or short: an amount is text (green triangle); convert to a number.
- #NAME?: no MAP/HSTACK in your Excel; needs Microsoft 365. Past row 5000: raise both 5000s together."""

def main():
    out_dir = "/output"
    os.makedirs(out_dir, exist_ok=True)
    with open(os.path.join(out_dir, "entry.txt"), "w", encoding="utf-8", newline="\n") as f:
        f.write(ENTRY)

if __name__ == "__main__":
    main()
