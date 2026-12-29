"""The district sheets at the front of the results Excel.

To change the groups, edit GROUPS below: each line is a sheet name (31 letters at
most) and its districts, in the order they are listed. The names must be ones used
in PINS or the three coastal districts."""
import re
from datetime import datetime

from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

COASTAL = ["Uttara Kannada", "Dakshina Kannada", "Udupi"]
GROUPS = [
    ("Coastal and Coorg", COASTAL + ["Coorg (Kodagu)"]),
    ("Belagavi and Dharwad", ["Belagavi", "Dharwad"]),
    ("Mysore Mandya and nearby", ["Mysore", "Mandya", "Ramanagara", "Chamarajanagar"]),
    ("Shimoga and Davanagere", ["Shimoga", "Davanagere"]),
    ("Hassan and Tumkur", ["Hassan", "Tumkur"]),
]

# How each district can be written in an address
SPELLINGS = {
    "Belagavi": "belgaum belagavi belagaum",
    "Dharwad": "dharwad dharwar hubli hubballi",
    "Mysore": "mysore mysuru",
    "Mandya": "mandya",
    "Ramanagara": "ramanagar ramanagara ramnagar ramanagaram",
    "Chamarajanagar": "chamrajnagar chamarajanagar chamarajanagara chamarajnagar",
    "Shimoga": "shimoga shivamogga",
    "Davanagere": "davangere davanagere davanagare",
    "Hassan": "hassan",
    "Tumkur": "tumkur tumakuru",
    "Coorg (Kodagu)": "kodagu coorg",
    # Districts outside the groups
    "Other": ("bangalore bengaluru bangalorerural bengalururural bangaloreurban "
              "bengaluruurban bellary ballari bidar bijapur bijapurkar vijayapura "
              "bagalkot bagalkote chickmagalur chikmagalur chikkamagaluru "
              "chikkaballapur chikkaballapura chitradurga gadag gulbarga kalaburagi "
              "haveri kolar koppal raichur yadgir vijayanagara vijayanagar "
              "vijaynagar"),
}
BY_NAME = {word: d for d, words in SPELLINGS.items() for word in words.split()}

# PIN codes of each district, from India Post's list
PINS = {
    "Belagavi": (
        "590001 590003 590005-590006 590008-590011 590014-590020 591101-591104 "
        "591106-591115 591117-591131 591136 591143 591147 591153 591156 591173 "
        "591201 591211-591244 591246-591248 591254 591263 591265 591287 "
        "591301-591317 591340 591344-591346 "
    ),
    "Dharwad": (
        "580001-580009 580011 580020-580021 580023-580032 580112 580114 580118 "
        "581103 581105 581107 581113 581117 581195-581196 581201 581204 "
        "581206-581207 581209 582201 582208 "
    ),
    "Mysore": (
        "570001-570012 570014-570020 570022-570023 570025-570034 571101-571108 "
        "571110 571114 571116 571118-571122 571124-571125 571129-571130 571134 "
        "571187 571189-571190 571301-571302 571311-571312 571314-571315 "
        "571601-571604 571610 571617 "
    ),
    "Mandya": (
        "571401-571405 571415-571419 571421-571436 571438 571445-571446 571448 "
        "571450 571455 571463 571475-571478 571605-571607 571802 571807 "
        "571811-571812 "
    ),
    "Ramanagara": (
        "561101 561201 562108-562109 562112 562117 562119-562121 562126-562128 "
        "562131 562138 562159-562161 562166 "
    ),
    "Chamarajanagar": (
        "571109 571111 571115 571117 571123 571126-571128 571313 571316 571320 "
        "571342 571439-571444 571457 571490 "
    ),
    "Shimoga": (
        "577115 577201-577205 577211 577214 577216 577220 577222 577226-577227 "
        "577229 577232-577233 577243 577245 577301-577302 577401 577411-577419 "
        "577421-577436 577451-577453 "
    ),
    "Davanagere": (
        "577001-577009 577213 577215 577217-577219 577221 577223-577225 "
        "577230-577231 577512-577514 577516 577521 577525 577528 577530 577534 "
        "577544 577551-577553 577556 577566 577589 577601 "
    ),
    "Hassan": (
        "573101-573103 573111-573113 573115-573131 573133-573137 573141-573142 "
        "573144 573162 573164-573165 573201-573202 573210-573220 573225-573226 "
    ),
    "Tumkur": (
        "561202 572101-572107 572111-572130 572132-572142 572168 572175 572201 "
        "572211-572228 "
    ),
    "Coorg (Kodagu)": (
        "571201-571202 571211-571219 571231-571232 571234-571237 571247-571254 "
    ),
}
# PIN codes that cover two districts, the main one first
SHARED = {
    "562120": ["Ramanagara", "Other"],
    "571124": ["Mysore", "Chamarajanagar"],
    "571312": ["Mysore", "Chamarajanagar"],
    "571316": ["Chamarajanagar", "Mysore"],
    "571430": ["Mandya", "Chamarajanagar"],
    "571442": ["Chamarajanagar", "Mysore"],
    "577225": ["Davanagere", "Shimoga"],
    "577521": ["Davanagere", "Other"],
}
BY_PIN = {}
for _district, _text in PINS.items():
    for _part in _text.split():
        _first, _, _last = _part.partition("-")
        for _pin in range(int(_first), int(_last or _first) + 1):
            BY_PIN[str(_pin)] = [_district]
BY_PIN.update(SHARED)


def _written(address):
    """The district written just before "Karnataka", or "" if it isn't one."""
    parts = [p.strip().lower() for p in re.split(r"[,\n]", address)]
    at = [i for i, p in enumerate(parts) if p.startswith("karnataka")]
    if not at or not at[-1]:
        return ""
    return BY_NAME.get(re.sub(r"[^a-z]", "", parts[at[-1] - 1]), "")


def district_of(address, pin, coastal=""):
    """The district of a company, or "" if it is in none of the groups. "(check)"
    means the PIN code and the written district disagree."""
    if coastal:
        return coastal
    written, by_pin = _written(address or ""), BY_PIN.get(str(pin or ""), [])
    if not written:
        district = by_pin[0] if by_pin else ""
        return "" if district == "Other" else district
    if not pin or written in by_pin:
        return "" if written == "Other" else written
    if written != "Other":
        return f"{written} (check)"
    return f"{by_pin[0]} (check)" if by_pin else ""


def base(district):
    """A district's plain name, without "(check)"."""
    return re.split(r" /| \(check", district)[0]


GROUP_OF = {d: sheet for sheet, districts in GROUPS for d in districts}
DISTRICTS = list(GROUP_OF)      # in the order of the sheets


COLUMNS = [("District", 20), ("Company Name", 44), ("Industry", 30),
           ("Registered Address", 62), ("PIN Code", 10), ("Date Of Registration", 14),
           ("Class", 14), ("Company Email", 30), ("Company Website", 28), ("CIN", 25)]


def group_rows(rows, read, rank_of, extra=()):
    """[(sheet name, its rows)]. Rows are sorted by district; inside a district the
    highlighted industries come first. read(row) gives (CIN, name, date). "extra"
    names more columns to copy."""
    found = {}
    for row in rows:
        district = district_of(str(row.get("Registered Address") or ""),
                               row.get("PIN Code"), str(row.get("District") or ""))
        if district:
            cin, name, date = read(row)
            get = {str(k).strip().lower(): v for k, v in row.items()}.get
            found.setdefault(base(district), []).append({
                "District": district, "Company Name": name, "Industry": row.get("Industry"),
                "Registered Address": row.get("Registered Address"),
                "PIN Code": row.get("PIN Code"), "Date Of Registration": _date(date),
                "Class": get("class"), "Company Email": row.get("Company Email"),
                "Company Website": row.get("Company Website"), "CIN": cin,
                "rank": rank_of(cin), **{c: row.get(c) for c in extra}})
    out = []
    for sheet, districts in GROUPS:
        mine = []
        for d in districts:
            mine += sorted(found.get(d, []), key=lambda r: (
                99 if r["rank"] is None else r["rank"], r["Industry"] or "",
                r["Company Name"]))
        out.append((sheet, mine))
    return out


def _date(text):
    m = re.match(r"(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})", text)
    try:
        return datetime(int(m[3]), int(m[2]), int(m[1])) if m else text
    except ValueError:
        return text


def write_sheets(book, groups, hidden, colours, extra=()):
    """Add one sheet per group to an openpyxl workbook. "extra" names more columns,
    put after the company name."""
    columns = COLUMNS[:2] + [(c, 13) for c in extra] + COLUMNS[2:]
    columns = [c for c in columns if c[0] not in hidden]
    line = Border(bottom=Side(style="thin", color="D9D9D9"))
    font = Font(name="Arial", size=10)
    fills = [PatternFill("solid", fgColor=c) for c in colours]
    top, wrap = Alignment(vertical="top"), Alignment(vertical="top", wrap_text=True)
    for name, rows in groups:
        ws = book.create_sheet(name)
        ws.append([c for c, _ in columns])
        for i, (_, width) in enumerate(columns, start=1):
            cell = ws.cell(1, i)
            cell.font = Font(name="Arial", size=10, bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="1F3A5F")
            cell.alignment = Alignment(vertical="center", wrap_text=True)
            ws.column_dimensions[get_column_letter(i)].width = width
        ws.row_dimensions[1].height = 30
        for row in rows:
            ws.append([row[c] or None for c, _ in columns])
            for cell, (column, width) in zip(ws[ws.max_row], columns):
                cell.font, cell.border = font, line
                cell.alignment = wrap if width >= 30 else top
                if cell.data_type == "f":       # never a formula
                    cell.data_type = "s"
                if column == "Date Of Registration":
                    cell.number_format = "dd-mm-yyyy"
                if row["rank"] is not None:
                    cell.fill = fills[row["rank"]]
        ws.freeze_panes = "C2"
        ws.auto_filter.ref = ws.dimensions
        ws.page_setup.orientation = "landscape"
        ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.print_title_rows = "1:1"
