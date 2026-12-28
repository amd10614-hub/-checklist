# 由「常用設備聯絡資訊新.xlsx」產生 contacts.tsv (群組 / 設備 / 設備電話)
# 用法：python tools/make_contacts.py "tools/常用設備聯絡資訊新.xlsx"
import sys, openpyxl
wb = openpyxl.load_workbook(sys.argv[1] if len(sys.argv) > 1 else "tools/常用設備聯絡資訊新.xlsx")
ws = wb.worksheets[0]; grp = None; out = []
for r in ws.iter_rows(min_row=2, values_only=True):
    n, m, p = (tuple(r) + (None, None, None))[:3]
    if n is None and m: grp = str(m).strip(); continue
    if n is None: continue
    p = " ".join(("" if p is None else str(p)).split())
    out.append(f"{grp}\t{str(n).strip()}\t{p}")
open("contacts.tsv", "w", encoding="utf8").write("# 群組\t設備\t設備電話 (來源：常用設備聯絡資訊新.xlsx)\n" + "\n".join(out) + "\n")
print(len(out), "筆")
