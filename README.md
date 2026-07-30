# VCF Contact Converter

A Python tool to convert VCF (vCard) contact files to Excel and back. Useful for merging multiple contact files, cleaning up duplicates, and bulk editing contacts.

## Features

- Convert one or multiple `.vcf` files to a single Excel spreadsheet
- Automatically detects and highlights duplicate contacts (by name and phone number)
- Handles encoded/malformed VCF entries gracefully
- Convert cleaned Excel back to `.vcf` format for re-importing to your phone or email client

## Installation

```bash
pip install vobject pandas openpyxl
```

## Usage

### VCF to Excel

```bash
# Single file
python vcf_converter.py to_excel contacts.vcf

# Multiple files
python vcf_converter.py to_excel file1.vcf file2.vcf

# All VCF files in a directory
python vcf_converter.py to_excel /path/to/vcf/folder
```

This creates `contacts.xlsx` with duplicates highlighted in yellow.

### Excel to VCF

After cleaning up the spreadsheet (removing duplicates, fixing names, etc.):

```bash
python vcf_converter.py to_vcf contacts.xlsx
```

This creates `contacts_clean.vcf` ready to import.

## Workflow

1. Export contacts from your phone/email as `.vcf` files
2. Run `to_excel` to get a spreadsheet with all contacts
3. Review and remove duplicates (highlighted in yellow)
4. Run `to_vcf` to generate a clean contact file
5. Import the clean `.vcf` back to your device

## License

MIT
