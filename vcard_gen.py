"""
Convert an Excel sheet of contacts into a single .vcf (vCard) file
that can be imported into a phone's Contacts app.

Usage:
    python excel_to_vcard.py contacts.xlsx contacts.vcf

Expected Excel columns (header row required, order doesn't matter):
    First Name, Last Name, Phone, Email, Company, Title

Any of these columns can be missing/blank for a given row -- the
script will just skip that field for that person.
"""

import sys
import openpyxl


# Map vCard fields to the possible column header names we'll look for
# in the spreadsheet (case-insensitive). Add aliases here if your
# headers are named differently.
COLUMN_ALIASES = {
    "first": ["first name", "first", "given name"],
    "last": ["last name", "last", "surname", "family name"],
    "phone": ["phone", "phone number", "cell", "mobile"],
    "email": ["email", "email address"],
    "company": ["company", "org", "organization"],
    "title": ["title", "job title", "position"],
}


def find_column_indexes(header_row):
    """Match spreadsheet headers to the fields we care about."""
    header_map = {}
    normalized = [str(h).strip().lower() if h else "" for h in header_row]

    for field, aliases in COLUMN_ALIASES.items():
        for alias in aliases:
            if alias in normalized:
                header_map[field] = normalized.index(alias)
                break

    return header_map


def build_vcard(row, header_map):
    """Build a single vCard block (as a string) from one spreadsheet row."""

    def get(field):
        idx = header_map.get(field)
        if idx is None or idx >= len(row):
            return ""
        value = row[idx]
        return str(value).strip() if value is not None else ""

    first = get("first")
    last = get("last")
    phone = get("phone")
    email = get("email")
    company = get("company")
    title = get("title")

    full_name = f"{first} {last}".strip()
    if not full_name:
        return None  # skip rows with no name at all

    lines = ["BEGIN:VCARD", "VERSION:3.0"]
    lines.append(f"N:{last};{first};;;")
    lines.append(f"FN:{full_name}")

    if phone:
        lines.append(f"TEL;TYPE=CELL:{phone}")
    if email:
        lines.append(f"EMAIL:{email}")
    if company:
        lines.append(f"ORG:{company}")
    if title:
        lines.append(f"TITLE:{title}")

    lines.append("END:VCARD")
    return "\n".join(lines)


def main():
    if len(sys.argv) != 3:
        print("Usage: python excel_to_vcard.py <input.xlsx> <output.vcf>")
        sys.exit(1)

    input_path, output_path = sys.argv[1], sys.argv[2]

    wb = openpyxl.load_workbook(input_path, data_only=True)
    ws = wb.active

    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        print("Spreadsheet appears to be empty.")
        sys.exit(1)

    header_row, data_rows = rows[0], rows[1:]
    header_map = find_column_indexes(header_row)

    if "first" not in header_map and "last" not in header_map:
        print("Could not find a name column. Check your headers against "
              "COLUMN_ALIASES in the script and adjust if needed.")
        sys.exit(1)

    vcards = []
    skipped = 0
    for row in data_rows:
        if row is None or all(cell is None for cell in row):
            continue
        vcard = build_vcard(row, header_map)
        if vcard:
            vcards.append(vcard)
        else:
            skipped += 1

    with open(output_path, "w", encoding="utf-8") as f:
        f.write("\n".join(vcards))

    print(f"Wrote {len(vcards)} contacts to {output_path}")
    if skipped:
        print(f"Skipped {skipped} row(s) with no name.")


if __name__ == "__main__":
    main()
