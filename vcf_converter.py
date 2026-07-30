"""
VCF Contact Converter
Usage:
  To convert VCF to Excel:  python vcf_converter.py to_excel file1.vcf [file2.vcf]
  To convert Excel to VCF:  python vcf_converter.py to_vcf contacts.xlsx
"""

import sys
import os
import glob
import vobject
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import PatternFill


def parse_vcf(filepath):
    contacts = []
    with open(filepath, 'rb') as f:
        content = f.read().decode('utf-8', errors='replace')

    # Remove QUOTED-PRINTABLE encoding markers that cause vobject to fail
    # Process line by line to handle encoded lines manually
    lines = content.replace('\r\n', '\n').replace('\r', '\n').split('\n')
    cleaned_lines = []
    for line in lines:
        # Remove CHARSET and ENCODING params that cause decode issues
        if 'ENCODING=QUOTED-PRINTABLE' in line.upper():
            # Strip the encoding param and decode QP manually
            import quopri
            parts = line.split(':', 1)
            if len(parts) == 2:
                # Remove encoding/charset params from the property
                prop = parts[0].split(';')[0]
                try:
                    value = quopri.decodestring(parts[1].encode()).decode('utf-8', errors='replace')
                except Exception:
                    value = parts[1]
                line = f"{prop}:{value}"
        cleaned_lines.append(line)

    content = '\n'.join(cleaned_lines)

    # Split into individual vcard blocks and parse each separately
    blocks = content.split('END:VCARD')
    skipped = 0
    for block in blocks:
        block = block.strip()
        if not block:
            continue
        block += '\nEND:VCARD'
        try:
            for vcard in vobject.readComponents(block):
                name = str(vcard.fn.value) if hasattr(vcard, 'fn') else ''
                phones = []
                if hasattr(vcard, 'tel_list'):
                    phones = [str(t.value) for t in vcard.tel_list]
                email = str(vcard.email.value) if hasattr(vcard, 'email') else ''
                for phone in (phones or ['']):
                    contacts.append({'Name': name, 'Phone': phone, 'Email': email, 'Source': filepath})
        except Exception:
            # Fallback: extract name and phone manually with regex
            import re
            name_match = re.search(r'FN[^:]*:(.*)', block)
            phone_matches = re.findall(r'TEL[^:]*:(.*)', block)
            email_match = re.search(r'EMAIL[^:]*:(.*)', block)
            name = name_match.group(1).strip() if name_match else ''
            email = email_match.group(1).strip() if email_match else ''
            if phone_matches:
                for phone in phone_matches:
                    contacts.append({'Name': name, 'Phone': phone.strip(), 'Email': email, 'Source': filepath})
            elif name:
                contacts.append({'Name': name, 'Phone': '', 'Email': email, 'Source': filepath})
            else:
                skipped += 1

    if skipped:
        print(f"  Warning: {skipped} empty/unreadable entries in {filepath}")
    return contacts


def vcf_to_excel(vcf_files, output='contacts.xlsx'):
    contacts = []
    for f in vcf_files:
        contacts.extend(parse_vcf(f))

    df = pd.DataFrame(contacts)
    # Normalize phone for duplicate detection
    df['Phone_normalized'] = df['Phone'].str.replace(r'[\s\-\+\(\)]', '', regex=True)
    # Mark duplicates
    df['Dup_by_Name'] = df.duplicated(subset='Name', keep=False) & (df['Name'] != '')
    df['Dup_by_Phone'] = df.duplicated(subset='Phone_normalized', keep=False) & (df['Phone_normalized'] != '')

    df.to_excel(output, index=False)

    # Highlight duplicates in yellow
    wb = load_workbook(output)
    ws = wb.active
    yellow = PatternFill(start_color='FFFF00', end_color='FFFF00', fill_type='solid')
    headers = [cell.value for cell in ws[1]]
    name_col = headers.index('Dup_by_Name') + 1
    phone_col = headers.index('Dup_by_Phone') + 1

    for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
        if row[name_col - 1].value:
            row[0].fill = yellow
        if row[phone_col - 1].value:
            row[1].fill = yellow

    wb.save(output)
    print(f"Saved {len(df)} contacts to {output}")
    print("Duplicates are highlighted in yellow. Remove unwanted rows and save.")


def excel_to_vcf(excel_file, output='contacts_clean.vcf'):
    df = pd.read_excel(excel_file)
    with open(output, 'w', encoding='utf-8') as f:
        for _, row in df.iterrows():
            name = str(row.get('Name', '')) if pd.notna(row.get('Name')) else ''
            phone = str(row.get('Phone', '')) if pd.notna(row.get('Phone')) else ''
            email = str(row.get('Email', '')) if pd.notna(row.get('Email')) else ''
            f.write("BEGIN:VCARD\n")
            f.write("VERSION:3.0\n")
            f.write(f"FN:{name}\n")
            if phone:
                f.write(f"TEL:{phone}\n")
            if email:
                f.write(f"EMAIL:{email}\n")
            f.write("END:VCARD\n")
    print(f"Saved {len(df)} contacts to {output}")


if __name__ == '__main__':
    if len(sys.argv) < 3:
        print(__doc__)
        sys.exit(1)

    mode = sys.argv[1]
    if mode == 'to_excel':
        inputs = sys.argv[2:]
        vcf_files = []
        for inp in inputs:
            if os.path.isdir(inp):
                vcf_files.extend(glob.glob(os.path.join(inp, '*.vcf')))
            else:
                vcf_files.append(inp)
        if not vcf_files:
            print("No .vcf files found.")
            sys.exit(1)
        print(f"Found {len(vcf_files)} VCF files: {vcf_files}")
        vcf_to_excel(vcf_files)
    elif mode == 'to_vcf':
        excel_to_vcf(sys.argv[2])
    else:
        print(__doc__)
