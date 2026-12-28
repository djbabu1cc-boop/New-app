"""Convert a TRACES Form 26AS PDF (TDS section) into a two-sheet Excel workbook."""
import re
import tkinter as tk
from tkinter import filedialog, messagebox

import pdfplumber
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

AMT = r"(\(?-?[\d,]+\.\d{2}\)?)"
TAN = r"([A-Z]{4}[0-9]{5}[A-Z])"
HEADER = re.compile(rf"^(.*?)\s*\b{TAN}\b\s+{AMT}\s+{AMT}\s+{AMT}$")
TXN = re.compile(rf"^\d+\s+(\d{{2,3}}[A-Z\-]*(?:\([0-9A-Za-z]+\))?)\s+"
                 rf"\d{{1,2}}-[A-Za-z]{{3}}-\d{{4}}\s+.*?{AMT}\s+{AMT}\s+{AMT}$")
START = re.compile(r"^PART[\s\-]*(?:I|A)\s*[\-–—]\s*Details of Tax Deducted at Source", re.I)
END = re.compile(r"^PART[\s\-]*(?:[IVX]+|[A-H]\d?)\b\s*(?:[\-–—]|$)")
NOISE = re.compile(r"Assessee|Page\s+\d+\s+of|Data updated|Financial Year|Assessment Year|TRACES", re.I)


def to_float(s):
    negative = s.startswith(("(", "-"))
    value = float(s.strip("()-").replace(",", "").lstrip("-"))
    return -value if negative else value


def parse_lines(lines):
    """Return (rows, deductor_blocks, unread_lines)."""
    rows, blocks, unread, pending = [], [], [], []
    inside, current, name_open = False, None, False
    for raw in lines:
        line = " ".join(raw.split())
        if not line:
            continue
        if START.match(line):
            inside = True
            continue
        if not inside:
            continue
        if END.match(line):
            break
        if NOISE.search(line):
            continue
        txn = TXN.match(line)
        if txn:
            name_open, pending = False, []
            if current is None:
                unread.append(line)
                continue
            section, amount, deducted, deposited = txn.groups()
            row = {"section": section, "amount": to_float(amount),
                   "deducted": to_float(deducted), "tds": to_float(deposited), "block": current}
            rows.append(row)
            continue
        head = HEADER.match(line)
        if head:
            name = re.sub(r"^\d+(\s+|$)", "", head.group(1)).strip()
            # A wrapped name can start on the line(s) above the TAN.
            name = " ".join(pending + [name]).strip()
            current = {"name": name, "tan": head.group(2), "amount": to_float(head.group(3)),
                       "deducted": to_float(head.group(4)), "tds": to_float(head.group(5))}
            blocks.append(current)
            name_open, pending = True, []
            continue
        if re.search(r"\d{1,2}-[A-Za-z]{3}-\d{4}.*\.\d{2}", line):
            unread.append(line)
        elif re.search(r"[A-Z]", line) and not re.search(r"[a-z]|\.\d{2}", line):
            # Deductor names are upper case; table headers are mixed case.
            text = re.sub(r"^\d+\s+", "", line)
            if name_open and not re.match(r"^\d+\s", line):
                current["name"] = f"{current['name']} {text}".strip()
            else:
                name_open = False
                pending.append(text)
        else:
            name_open = False
    for row in rows:
        block = row.pop("block")
        row["name"], row["tan"] = block["name"], block["tan"]
        for key in ("amount", "deducted", "tds"):
            block.setdefault("sum_" + key, 0.0)
            block["sum_" + key] += row[key]
    return rows, blocks, unread


def parse_pdf(path, password=""):
    lines = []
    with pdfplumber.open(path, password=password) as pdf:
        for page in pdf.pages:
            lines += (page.extract_text() or "").splitlines()
    return parse_lines(lines)


def reconcile(blocks, unread):
    issues = []
    for b in blocks:
        for key, label in (("amount", "Amount"), ("deducted", "Tax Deducted"), ("tds", "TDS Deposited")):
            diff = b.get("sum_" + key, 0.0) - b[key]
            if abs(diff) > 0.005:
                issues.append(f"{b['name']} ({b['tan']}): {label} differs by {diff:,.2f}")
    if unread:
        issues.append(f"{len(unread)} transaction-like line(s) could not be read")
    return issues


def style_sheet(ws, money_cols):
    thin = Side(style="thin", color="BFBFBF")
    for r, row in enumerate(ws.iter_rows(), 1):
        for cell in row:
            cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)
            if r == 1:
                cell.fill = PatternFill("solid", fgColor="1F4E78")
                cell.font = Font(bold=True, color="FFFFFF")
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif cell.column in money_cols:
                cell.number_format = "#,##0.00"
                cell.alignment = Alignment(horizontal="right")
            if r == ws.max_row and r > 1:
                cell.font = Font(bold=True)
    for col in ws.columns:
        longest = max(len(str(c.value or "")) for c in col if not str(c.value).startswith("="))
        ws.column_dimensions[col[0].column_letter].width = min(max(longest + 4, 16), 60)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:E{ws.max_row - 1}"


def write_excel(rows, path):
    wb = Workbook()
    details = wb.active
    details.title = "Details"
    details.append(["Party Name", "TAN", "Section", "Amount", "TDS Deposited"])
    for r in rows:
        details.append([r["name"], r["tan"], r["section"], r["amount"], r["tds"]])
    last = len(rows) + 1
    details.append(["Grand Total", None, None, f"=SUM(D2:D{last})", f"=SUM(E2:E{last})"])
    style_sheet(details, {4, 5})

    summary = wb.create_sheet("Summary")
    summary.append(["Party Name", "TAN", "Section", "Total Amount", "Total TDS Deposited"])
    for i, key in enumerate(dict.fromkeys((r["name"], r["tan"], r["section"]) for r in rows), 2):
        crit = f"Details!$A$2:$A${last},A{i},Details!$B$2:$B${last},B{i},Details!$C$2:$C${last},C{i}"
        summary.append([*key, f"=SUMIFS(Details!$D$2:$D${last},{crit})",
                        f"=SUMIFS(Details!$E$2:$E${last},{crit})"])
    end = summary.max_row
    summary.append(["Grand Total", None, None, f"=SUM(D2:D{end})", f"=SUM(E2:E{end})"])
    style_sheet(summary, {4, 5})
    wb.save(path)


def main():
    root = tk.Tk()
    root.title("Form 26AS to Excel")
    root.geometry("520x300")
    source = tk.StringVar()
    password = tk.StringVar()
    status = tk.StringVar(value="Select a Form 26AS PDF to begin.")

    def select():
        path = filedialog.askopenfilename(filetypes=[("PDF files", "*.pdf")])
        if path:
            source.set(path)
            status.set("Ready to convert.")

    def convert():
        if not source.get():
            messagebox.showwarning("No file", "Please select a 26AS PDF first.")
            return
        status.set("Reading PDF...")
        root.update_idletasks()
        try:
            rows, blocks, unread = parse_pdf(source.get(), password.get())
        except Exception as exc:
            status.set("Could not read the PDF.")
            messagebox.showerror("Error", f"Could not open the PDF. Check the password.\n\n{exc!r}")
            return
        if not rows:
            status.set("No TDS transactions found.")
            return
        target = filedialog.asksaveasfilename(defaultextension=".xlsx", initialfile="26AS_TDS.xlsx",
                                              filetypes=[("Excel workbook", "*.xlsx")])
        if not target:
            status.set("Save cancelled.")
            return
        try:
            write_excel(rows, target)
        except OSError as exc:
            status.set("Could not save. Close the file in Excel and retry.")
            messagebox.showerror("Error", str(exc))
            return
        issues = reconcile(blocks, unread)
        result = "Matched 100% with deductor totals." if not issues else "VARIANCE:\n" + "\n".join(issues[:5])
        status.set(f"{len(rows)} rows extracted.\n{result}")

    tk.Button(root, text="Select 26AS PDF", command=select, width=22).pack(pady=(16, 4))
    tk.Label(root, textvariable=source, wraplength=480).pack()
    tk.Label(root, text="PDF Password (if any, usually DDMMYYYY)").pack(pady=(8, 2))
    tk.Entry(root, textvariable=password, show="*").pack()
    tk.Button(root, text="Convert to Excel", command=convert, width=22).pack(pady=10)
    tk.Label(root, textvariable=status, wraplength=480, justify="center").pack()
    root.mainloop()


if __name__ == "__main__":
    main()
