"""
Excel to VCF Converter
Usage: python excel_to_vcf.py contacts.xlsx [output.vcf]
"""

import sys
import pandas as pd


def excel_to_vcf(excel_file, output=None):
    if not output:
        output = excel_file.rsplit('.', 1)[0] + '.vcf'

    df = pd.read_excel(excel_file)

    # Auto-detect column names
    cols = df.columns.tolist()
    name_col = next((c for c in cols if c.lower() in ('name', 'full name', 'fn')), None)
    phone_col = next((c for c in cols if c.lower() in ('phone', 'number', 'tel', 'mobile')), None)
    email_col = next((c for c in cols if c.lower() in ('email', 'e-mail')), None)
    print(f"Detected columns - Name: {name_col}, Phone: {phone_col}, Email: {email_col}")

    with open(output, 'w', encoding='utf-8') as f:
        count = 0
        for _, row in df.iterrows():
            name = str(row.get(name_col, '')).strip() if name_col and pd.notna(row.get(name_col)) else ''
            phone = str(row.get(phone_col, '')).strip() if phone_col and pd.notna(row.get(phone_col)) else ''
            email = str(row.get(email_col, '')).strip() if email_col and pd.notna(row.get(email_col)) else ''

            if not name and not phone:
                continue

            # Split name into first/last for N field
            parts = name.split(' ', 1)
            first = parts[0] if parts else ''
            last = parts[1] if len(parts) > 1 else ''

            f.write("BEGIN:VCARD\n")
            f.write("VERSION:3.0\n")
            f.write(f"N:{last};{first};;;\n")
            f.write(f"FN:{name}\n")
            if phone:
                # Clean phone number formatting
                phone = phone.replace('.0', '')  # Excel sometimes adds .0 to numbers
                f.write(f"TEL;TYPE=CELL:{phone}\n")
            if email:
                f.write(f"EMAIL:{email}\n")
            f.write("END:VCARD\n")
            count += 1

    print(f"Done! Saved {count} contacts to: {output}")
    print("Transfer this .vcf file to your phone and open it to import contacts.")


if __name__ == '__main__':
    if len(sys.argv) < 2:
        print(__doc__)
        sys.exit(1)

    excel_file = sys.argv[1]
    output = sys.argv[2] if len(sys.argv) > 2 else None
    excel_to_vcf(excel_file, output)
