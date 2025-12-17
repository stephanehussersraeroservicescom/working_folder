#!/usr/bin/env python3
"""
Extract part numbers from UL Specialties Excel files.
"""

import os
import re
import csv
import openpyxl
from pathlib import Path

# Product class mapping based on prefix patterns
# Mapping: base_prefix (without treatment) -> (product_class_code, product_class_name, moq, uom, lead_time_weeks)
PRODUCT_CLASS_MAP = {
    # From product_classes_export.csv
    'ULBOL': ('ULBOLFR', 'Bolero', 500, 'LY', '12-14'),
    'ULBRDI': ('ULDIHPFR', 'Brisa Distressed', 500, 'LY', '12-14'),
    'ULBRDIHP': ('ULDIHPFR', 'Brisa Distressed', 500, 'LY', '12-14'),
    'ULDIHP': ('ULDIHPFR', 'Brisa Distressed HP', 500, 'LY', '12-14'),
    'ULDI': ('ULDIFR', 'Brisa Distressed', 500, 'LY', '12-14'),
    'ULBRFR': ('ULBRFR', 'Brisa Fresco', 500, 'LY', '12-14'),
    'ULBRHP': ('ULBRHPFR', 'Brisa Original', 500, 'LY', '12-14'),
    'ULBR': ('ULBRHPFR', 'Brisa Original', 500, 'LY', '12-14'),
    'ULBRIO': ('ULBRIOFR', 'Brisa Indoor/Outdoor', 500, 'LY', '12-14'),
    'ULBRSP': ('ULBRSPFR', 'Brisa Spectra', 500, 'LY', '12-14'),
    'ULSP': ('ULSPFR', 'Brisa Spectra', 500, 'LY', '12-14'),
    'ULBRMK': ('ULBRMKFR', 'Brisa Mokume', 500, 'LY', '12-14'),
    'ULBF': ('ULBFFR', 'Buffalino', 500, 'LY', '12-14'),
    'ULBU': ('ULBUFR', 'Buffalino', 500, 'LY', '12-14'),
    'ULCR': ('ULCRFR', 'Cora', 500, 'LY', '12-14'),
    'ULCI': ('ULCIFR', 'Cirac', 500, 'LY', '12-14'),
    'ULCS': ('ULCSFR', 'Coast', 500, 'LY', '12-14'),
    'ULCO': ('ULCOFR', 'Contour', 500, 'LY', '12-14'),
    'ULCV': ('ULCVFR', 'Cove', 500, 'LY', '12-14'),
    'ULCORA': ('ULCORAFR', 'Cora', 500, 'LY', '12-14'),
    'ULDW': ('ULDWFR', 'Dwell', 500, 'LY', '12-14'),
    'ULECO': ('ULECOFR', 'Ecotech', 500, 'LY', '12-14'),
    'ULET': ('ULETFR', 'Ecotech', 500, 'LY', '12-14'),
    'ULFS': ('ULFSFR', 'Fusion', 500, 'LY', '12-14'),
    'ULFSAL': ('ULFSALFR', 'Fusion Alloy', 500, 'LY', '12-14'),
    'ULFSIO': ('ULFSIOFR', 'Fusion Ion', 500, 'LY', '12-14'),
    'ULFSSH': ('ULFSSHFR', 'Fusion Shimmer', 500, 'LY', '12-14'),
    'ULFSST': ('ULFSSTFR', 'Fusion Stretch', 500, 'LY', '12-14'),
    'ULGM': ('ULGMFR', 'Geom', 500, 'LY', '12-14'),
    'ULGEO': ('ULGEOFR', 'Geom', 500, 'LY', '12-14'),
    'ULNFGEO': ('ULGEOFR', 'Geom', 500, 'LY', '12-14'),  # Special case: NF treatment embedded in prefix
    'ULHM': ('ULHMFR', 'Hammered', 500, 'LY', '12-14'),
    'ULHA': ('ULHAFR', 'Hammered', 500, 'LY', '12-14'),
    'ULHX': ('ULHXFR', 'Helix', 500, 'LY', '12-14'),
    'ULLN': ('ULLNFR', 'Linen', 500, 'LY', '12-14'),
    'ULMV': ('ULMVFR', 'Matte Vincenza', 500, 'LY', '12-14'),
    'ULMT': ('ULMTFR', 'MetroTech', 500, 'LY', '12-14'),
    'ULOS': ('ULOSFR', 'Ostrich', 500, 'LY', '12-14'),
    'ULPRL': ('ULPRLFR', 'Pearlized', 500, 'LY', '12-14'),
    'ULPN': ('ULPNFR', 'Pony', 500, 'LY', '12-14'),
    'ULPY': ('ULPYFR', 'Pony', 500, 'LY', '12-14'),
    'ULPRO': ('ULPROFR', 'Pro', 500, 'LY', '12-14'),
    'ULPROM': ('ULPROMFR', 'Promessa', 500, 'LY', '12-14'),
    'ULPROMMV': ('ULPROMMVFR', 'Promessa Matte Vincenza', 500, 'LY', '12-14'),
    'ULPU': ('ULPUFR', 'Pumice', 500, 'LY', '12-14'),
    'ULRA': ('ULRAFR', 'Raffia', 500, 'LY', '12-14'),
    'ULRPRO': ('ULRPROFR', 'Reef Pro', 500, 'LY', '12-14'),
    'ULTO': ('ULTOFR', 'Tottori', 500, 'LY', '12-14'),
    'ULUT': ('ULUTFR', 'Ultratech', 500, 'LY', '12-14'),
    'ULVN': ('ULVNFR', 'Vienna', 500, 'LY', '12-14'),
    'ULVI': ('ULVIFR', 'Viva', 500, 'LY', '12-14'),
    'ULVBIO': ('ULVBIOFR', 'Volar Bio', 500, 'LY', '12-14'),
    'ULWI': ('ULWIFR', 'Wired', 500, 'LY', '12-14'),
    # Default fallback for standard Ultraleather
    'UL': ('ULFR', 'Ultraleather', 500, 'LY', '12-14'),
}

# Treatment indicators to strip when computing root
TREATMENT_INDICATORS = ['FRB', 'FRC', 'FR', 'NF']


def parse_a1_value(a1_value):
    """
    Parse cell A1 value to extract prefix, color_code, and color_name.

    Examples:
        ULBOL0044 White -> prefix=ULBOL, color_code=0044, color_name=White
        ULBOLNF0044 White -> prefix=ULBOLNF, color_code=0044, color_name=White
        ULBOLFR0044 WHITE -> prefix=ULBOLFR, color_code=0044, color_name=WHITE
    """
    if not a1_value or not isinstance(a1_value, str):
        return None, None, None

    a1_value = a1_value.strip()

    # Pattern: PREFIX followed by 4-digit code, then space/hyphen and color name
    # Match letters/hyphens, then 4-digit number, then rest is color name
    match = re.match(r'^([A-Z]+[-]?)(\d{4})\s*[-]?\s*(.*)$', a1_value, re.IGNORECASE)
    if match:
        prefix = match.group(1).upper()
        color_code = match.group(2)
        color_name = match.group(3).strip()
        return prefix, color_code, color_name

    return None, None, None


def get_base_prefix(prefix):
    """
    Remove treatment indicators from prefix to get base prefix.

    Examples:
        ULBOLNF -> ULBOL
        ULBOLFR -> ULBOL
        ULBOLFRB -> ULBOL
        ULBOL -> ULBOL
    """
    if not prefix:
        return prefix

    upper_prefix = prefix.upper()

    # Remove treatment indicators from the end
    for treatment in TREATMENT_INDICATORS:
        if upper_prefix.endswith(treatment):
            return upper_prefix[:-len(treatment)]

    return upper_prefix


def get_product_class(prefix):
    """
    Map prefix to product class info.
    Returns (product_class_code, product_class_name, moq, uom, lead_time_weeks)
    """
    base = get_base_prefix(prefix)

    # Try exact match first, then progressively shorter prefixes
    # Sort by length descending to match longer prefixes first
    sorted_prefixes = sorted(PRODUCT_CLASS_MAP.keys(), key=len, reverse=True)

    for key in sorted_prefixes:
        if base.startswith(key):
            return PRODUCT_CLASS_MAP[key]

    # Default fallback
    return PRODUCT_CLASS_MAP['UL']


def compute_root_part(wfng_value):
    """
    Compute root_part_mill_order from WFNG tab's A1 value.
    Remove treatment indicators and color name.

    Examples:
        ULBOL0044 White -> ULBOL0044
        ULBOLFRB0044 White -> ULBOL0044 (remove FRB)
    """
    prefix, color_code, _ = parse_a1_value(wfng_value)
    if not prefix or not color_code:
        return None

    base_prefix = get_base_prefix(prefix)
    return f"{base_prefix}{color_code}"


def extract_treatment_from_tab(tab_name):
    """Get treatment from tab name."""
    return tab_name.strip()


def process_excel_file(filepath):
    """
    Process a single Excel file and extract part data.
    Returns list of row dictionaries.
    """
    rows = []

    try:
        wb = openpyxl.load_workbook(filepath, data_only=True)
    except Exception as e:
        print(f"Error loading {filepath}: {e}")
        return rows

    sheet_names = wb.sheetnames

    # Get root from WFNG tab
    wfng_value = None
    if 'Mill Orders WFNG' in sheet_names:
        ws = wb['Mill Orders WFNG']
        wfng_value = ws['A1'].value

    root_part = compute_root_part(wfng_value) if wfng_value else None

    # Process each tab except WFNG and Depleted
    for sheet_name in sheet_names:
        # Skip WFNG and Depleted tabs
        if sheet_name in ['Mill Orders WFNG', 'Depleted']:
            continue

        ws = wb[sheet_name]
        a1_value = ws['A1'].value

        if not a1_value or not isinstance(a1_value, str):
            continue

        # Skip if A1 looks like a header (e.g., "MILL ORDER")
        if a1_value.strip().upper() in ['MILL ORDER', 'MILL ORDERS']:
            continue

        prefix, color_code, color_name = parse_a1_value(a1_value)

        if not prefix or not color_code:
            print(f"  Warning: Could not parse A1 '{a1_value}' in tab '{sheet_name}' of {filepath}")
            continue

        # Construct part_number
        part_number = f"{prefix}{color_code}"

        # Get treatment from tab name
        treatment = extract_treatment_from_tab(sheet_name)

        # Get product class info
        pc_code, pc_name, moq, uom, lead_time = get_product_class(prefix)

        row = {
            'product_class_code': pc_code,
            'product_class_name': pc_name,
            'part_number': part_number,
            'color_code': color_code,
            'color_name': color_name,
            'treatment': treatment,
            'root_part_mill_order': root_part if root_part else '',
            'moq': moq,
            'uom': uom,
            'lead_time_weeks': lead_time
        }
        rows.append(row)

    return rows


def main():
    base_dir = Path("UL specialties")
    output_file = "ul_specialties_extracted.csv"

    all_rows = []
    processed_files = 0
    skipped_files = 0

    # Process all folders
    for folder in sorted(base_dir.iterdir()):
        if not folder.is_dir():
            continue

        print(f"\nProcessing folder: {folder.name}")

        # Get all xlsx files
        xlsx_files = [f for f in folder.iterdir()
                      if f.suffix.lower() == '.xlsx'
                      and not f.name.startswith('.')
                      and not f.name.startswith('~')
                      and 'TEMPLATE' not in f.name
                      and 'Inventory Summary' not in f.name]

        for xlsx_file in sorted(xlsx_files):
            rows = process_excel_file(xlsx_file)
            if rows:
                all_rows.extend(rows)
                processed_files += 1
            else:
                skipped_files += 1
                print(f"  Skipped (no data): {xlsx_file.name}")

    # Sort rows by product_class_code, root_part_mill_order, treatment
    all_rows.sort(key=lambda x: (x['product_class_code'], x['root_part_mill_order'], x['treatment']))

    # Write to CSV
    fieldnames = ['product_class_code', 'product_class_name', 'part_number', 'color_code',
                  'color_name', 'treatment', 'root_part_mill_order', 'moq', 'uom', 'lead_time_weeks']

    with open(output_file, 'w', newline='', encoding='utf-8') as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        writer.writeheader()
        writer.writerows(all_rows)

    print(f"\n{'='*60}")
    print(f"Extraction complete!")
    print(f"Files processed: {processed_files}")
    print(f"Files skipped: {skipped_files}")
    print(f"Total rows extracted: {len(all_rows)}")
    print(f"Output saved to: {output_file}")


if __name__ == '__main__':
    main()
