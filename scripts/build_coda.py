"""
Build the Coda tab in Format_2026_begrotingswijziging_raad.xlsx.
All cell content is written as Excel formulas (no VBA/macros).
"""
import copy
import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

SRC = "Format_2026_begrotingswijziging_raad.xlsx"
CODA_SRC = "Inleesformat_Coda.xlsx"
DEST = "Format_2026_begrotingswijziging_raad.xlsx"


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def copy_cell_style(src_cell, dst_cell):
    """Copy font, fill, border, alignment, number_format from src to dst."""
    if src_cell.has_style:
        dst_cell.font = copy.copy(src_cell.font)
        dst_cell.fill = copy.copy(src_cell.fill)
        dst_cell.border = copy.copy(src_cell.border)
        dst_cell.alignment = copy.copy(src_cell.alignment)
        dst_cell.number_format = src_cell.number_format


def ig(col_letter, row):
    """Return reference like 'Invullen groen'!E17"""
    return f"'Invullen groen'!{col_letter}{row}"


def prefix_formula():
    """
    Build prefix from 'Invullen groen'!L4.
    E.g. W12/2026  ->  W12-26
    Steps:
      1. Replace "/" with "-"
      2. Replace last 4 chars (full year) with last 2 chars of those 4
    """
    L4 = "'Invullen groen'!L4"
    # replaced = SUBSTITUTE(L4,"/","-")
    replaced = f'SUBSTITUTE({L4},"/","-")'
    # last4 = RIGHT(replaced,4), last2 = RIGHT(replaced,2)
    # result = SUBSTITUTE(replaced, last4, last2)
    return f'SUBSTITUTE({replaced},RIGHT({replaced},4),RIGHT({replaced},2))'


def tekstbron_formula(n):
    """Choose description source based on leading digit of E{n}."""
    E = ig("E", n)
    K = ig("K", n)
    G = ig("G", n)
    J = ig("J", n)
    return (
        f'IF(LEFT(TEXT({E},"0"),1)="6",'
        f'{K},'
        f'IF({J}>0,{G},{K}))'
    )


def clean_text_formula(text_formula):
    """Apply cleaning: remove years 2024-2029, afkortingen."""
    f = text_formula
    for year in ["2024", "2025", "2026", "2027", "2028", "2029"]:
        f = f'SUBSTITUTE({f},"{year}","")'
    # Abbreviations (only mid-sentence: we replace everywhere for simplicity)
    abbrevs = [
        ("installaties", "inst"),
        ("ruwbouw", "ruwb"),
        ("afbouw", "afb"),
        ("bijstelling", "bijst"),
        ("investeringen", "invest"),
    ]
    for long, short in abbrevs:
        f = f'SUBSTITUTE(SUBSTITUTE({f},"{long.capitalize()}","{short}"),"{long}","{short}")'
    return f


def omschrijving_formula(n):
    """
    Full description formula for Coda column E, referencing 'Invullen groen' row n.
    Prefix + " " + lower(tekstbron), max 36 chars.
    Word-boundary truncation via a helper: find last space before/at pos 36.
    """
    prefix = prefix_formula()
    raw_text = clean_text_formula(f'LOWER({tekstbron_formula(n)})')
    full = f'TRIM({prefix}&" "&{raw_text})'

    # Truncate to 36 chars, on word boundary:
    # If LEN(full)<=36 use full, else find last space <=36 and truncate.
    # Last space pos: LEN(full) - FIND("~", SUBSTITUTE(LEFT(full,36)," ","~",LEN(LEFT(full,36))-LEN(SUBSTITUTE(LEFT(full,36)," ",""))))
    left36 = f'LEFT({full},36)'
    n_spaces = f'LEN({left36})-LEN(SUBSTITUTE({left36}," ",""))'
    last_space = f'LEN({left36})-FIND("~",SUBSTITUTE({left36}," ","~",{n_spaces}))+1'
    # Truncate at last space - 1 (remove trailing space)
    truncated = f'LEFT({full},{last_space}-1)'

    formula = (
        f'=IFERROR('
        f'IF(LEN({full})<=36,{full},'
        f'IF({n_spaces}=0,{left36},{truncated})),'
        f'"")'
    )
    return formula


def amount_formula(col_letter, n):
    """Bedrag formula: integer, empty if 0."""
    ref = ig(col_letter, n)
    return f'=IFERROR(IF({ref}=0,"",INT({ref})),"")'


def grootboek_formula_exploitatie(n):
    """Kolom A for section 6.1 (exploitatie)."""
    ref = ig("E", n)
    return f'=IFERROR(IF({ref}>0,{ref},""),"")'


def econ_cat_formula(n):
    ref = ig("H", n)
    return f'=IFERROR(IF({ref}>0,{ref},""),"")'


def verbijzondering_formula(n):
    ref = ig("J", n)
    return f'=IFERROR(IF({ref}>0,{ref},""),"")'


def grootboek_formula_balans(n):
    """Kolom A for section 6.2 (balans): '+' if J>0 and J<>2999999."""
    J = ig("J", n)
    return f'=IF(AND({J}>0,{J}<>2999999),"+","")'


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def build_coda():
    wb = openpyxl.load_workbook(SRC, data_only=False)
    wb_src = openpyxl.load_workbook(CODA_SRC, data_only=False)
    ws_src = wb_src["Format 2026 begr.wijzigingen"]

    # Remove old Coda sheet and create fresh
    if "Coda" in wb.sheetnames:
        del wb["Coda"]
    # Insert at position 1 (after Raad)
    ws = wb.create_sheet("Coda", 1)

    # -----------------------------------------------------------------------
    # Step 1: Copy header rows 1-4 from Inleesformat
    # -----------------------------------------------------------------------
    for src_row in ws_src.iter_rows(min_row=1, max_row=4, max_col=9):
        for src_cell in src_row:
            dst_cell = ws.cell(row=src_cell.row, column=src_cell.column)
            # C1 gets formula instead of static value
            if src_cell.row == 1 and src_cell.column == 3:
                dst_cell.value = "='Invullen groen'!L4"
            else:
                dst_cell.value = src_cell.value
            copy_cell_style(src_cell, dst_cell)

    # Copy column widths from source
    for col_letter in ["A", "B", "C", "D", "E", "F", "G", "H", "I"]:
        if col_letter in ws_src.column_dimensions:
            ws.column_dimensions[col_letter].width = ws_src.column_dimensions[col_letter].width

    # -----------------------------------------------------------------------
    # Step 2-4: Write data rows
    # -----------------------------------------------------------------------

    # Alignment for centered '+' in balans
    center_align = Alignment(horizontal="center")
    amount_fmt = "0"

    coda_row = 5  # start after header

    # --- Section 6.1: Exploitatie ---
    # A rows 17-74 (sectie A) + B rows 78-109 (sectie B)
    exploitatie_rows = list(range(17, 75)) + list(range(78, 110))

    for n in exploitatie_rows:
        ws.cell(row=coda_row, column=1).value = grootboek_formula_exploitatie(n)
        ws.cell(row=coda_row, column=2).value = econ_cat_formula(n)
        ws.cell(row=coda_row, column=3).value = verbijzondering_formula(n)
        ws.cell(row=coda_row, column=4).value = ""  # Verdere verbijz. - empty
        ws.cell(row=coda_row, column=5).value = omschrijving_formula(n)
        for col_idx, ig_col in [(6, "L"), (7, "M"), (8, "N"), (9, "O")]:
            cell = ws.cell(row=coda_row, column=col_idx)
            cell.value = amount_formula(ig_col, n)
            cell.number_format = amount_fmt
        coda_row += 1

    # --- Section 6.2: Balans ---
    # C rows 121-167, D rows 171-216, E rows 220-272
    balans_rows = list(range(121, 168)) + list(range(171, 217)) + list(range(220, 273))
    balans_start_coda_row = coda_row
    balans_end_coda_row = None

    for n in balans_rows:
        a_cell = ws.cell(row=coda_row, column=1)
        a_cell.value = grootboek_formula_balans(n)
        a_cell.alignment = center_align

        ws.cell(row=coda_row, column=2).value = ""  # No econ cat for balans
        ws.cell(row=coda_row, column=3).value = verbijzondering_formula(n)
        ws.cell(row=coda_row, column=4).value = ""
        ws.cell(row=coda_row, column=5).value = omschrijving_formula(n)
        for col_idx, ig_col in [(6, "L"), (7, "M"), (8, "N"), (9, "O")]:
            cell = ws.cell(row=coda_row, column=col_idx)
            cell.value = amount_formula(ig_col, n)
            cell.number_format = amount_fmt
        balans_end_coda_row = coda_row
        coda_row += 1

    # --- Section 6.3: Sluitrekening balans ---
    prefix_f = prefix_formula()
    sluit_row = coda_row

    ws.cell(row=sluit_row, column=1).value = 2999999
    ws.cell(row=sluit_row, column=2).value = 86100
    ws.cell(row=sluit_row, column=3).value = ""
    ws.cell(row=sluit_row, column=4).value = ""
    ws.cell(row=sluit_row, column=5).value = (
        f'=IFERROR({prefix_f}&" sluitrekening balans","")'
    )
    for col_idx in [6, 7, 8, 9]:
        col_letter = get_column_letter(col_idx)
        cell = ws.cell(row=sluit_row, column=col_idx)
        cell.value = (
            f'=IFERROR(-SUM(Coda!{col_letter}{balans_start_coda_row}:'
            f'{col_letter}{balans_end_coda_row}),0)'
        )
        cell.number_format = amount_fmt

    # -----------------------------------------------------------------------
    # Save
    # -----------------------------------------------------------------------
    wb.save(DEST)
    print(f"Saved {DEST}")
    print(f"  Header rows: 1-4")
    print(f"  Exploitatie (6.1): Coda rows 5 to {5 + len(exploitatie_rows) - 1}")
    print(f"  Balans (6.2): Coda rows {balans_start_coda_row} to {balans_end_coda_row}")
    print(f"  Sluitrekening (6.3): Coda row {sluit_row}")


if __name__ == "__main__":
    build_coda()
