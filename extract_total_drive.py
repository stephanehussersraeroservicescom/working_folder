#!/usr/bin/env python3
"""
Extract part numbers from total/drive-download Excel files.
"""

import os
import re
import csv
import openpyxl
from pathlib import Path

# Product class mapping based on prefix patterns
# Mapping: base_prefix (without treatment) -> (product_class_code, product_class_name, moq, uom, lead_time_weeks)
PRODUCT_CLASS_MAP = {
    # BHC and variants
    'BHCSS': ('BHC-SS', 'TapiSuede BHC-SS', 99, 'LY', '12-14'),
    'BHC-SS': ('BHC-SS', 'TapiSuede BHC-SS', 99, 'LY', '12-14'),
    'BHCSSFL': ('BHC-SSFL', 'TapiSuede BHC-SS Flannel', 99, 'LY', '12-14'),
    'BHC-SSFL': ('BHC-SSFL', 'TapiSuede BHC-SS Flannel', 99, 'LY', '12-14'),
    'BHCSSW': ('BHC-SSW', 'TapiSuede BHC-SS Wide', 99, 'LY', '12-14'),
    'BHC-SSW': ('BHC-SSW', 'TapiSuede BHC-SS Wide', 99, 'LY', '12-14'),
    'BHCGU': ('BHC-GU', 'Ultrasuede BHC-GU', 66, 'LY', '12-14'),
    'BHC-GU': ('BHC-GU', 'Ultrasuede BHC-GU', 66, 'LY', '12-14'),
    'BHCGUW': ('BHC-GUW', 'Ultrasuede BHC-GU Wide', 66, 'LY', '12-14'),
    'BHC-GUW': ('BHC-GUW', 'Ultrasuede BHC-GU Wide', 66, 'LY', '12-14'),
    'BHCW': ('BHCW', 'Ultrasuede BHC Wide', 66, 'LY', '12-14'),
    'BHCM': ('BHCM', 'Ultrasuede BHC Melange', 66, 'LY', '12-14'),
    'BHC-PDB': ('BHC', 'Ultrasuede BHC', 66, 'LY', '12-14'),
    'BHC': ('BHC', 'Ultrasuede BHC', 66, 'LY', '12-14'),

    # Tapis Seating / Promessa numbered series
    '590-': ('590FR', 'Promessa Paloma', 500, 'LY', '12-14'),
    '591-': ('591FR', 'Promessa Pumice', 500, 'LY', '12-14'),
    '592-': ('592FR', 'Promessa Roccia Pro', 500, 'LY', '12-14'),
    '593-': ('593FR', 'Promessa MetroTech', 500, 'LY', '12-14'),
    '291-': ('291FR', 'Tapis Seating Promessa', 500, 'LY', '12-14'),

    # TapiSuede commercial/seating variants
    'TCSPRMT': ('TCSPRMTFR', 'TapiSuede Promessa MetroTech', 99, 'LY', '12-14'),
    'TCSPM': ('TCSPMFR', 'TapiSuede Promessa', 99, 'LY', '12-14'),
    'TCS': ('TCSFR', 'TapiSuede Commercial', 99, 'LY', '12-14'),

    # Ultrasuede variants
    'USML': ('USMLFRC', 'US Melange', 99, 'LY', '12-14'),
    'USTW': ('USTWFRC', 'US Twill', 99, 'LY', '12-14'),
    'USNU': ('USNUFRC', 'Ultrasuede NU', 99, 'LY', '12-14'),
    'USST': ('USSTFRC', 'Ultrasuede ST', 99, 'LY', '12-14'),
    'USGILT': ('USGILTFRC', 'UltraSuede Gilt', 99, 'LY', '12-14'),
    'US': ('USFRC', 'Ultrasuede', 99, 'LY', '12-14'),

    # Wovens (Grospoint, Geneve, Brussels)
    'GP': ('GPFR', 'Grospoint', 200, 'LY', '12-14'),
    'GV': ('GVFR', 'Geneve', 200, 'LY', '12-14'),
    'BR': ('BRLFR', 'Brussels', 200, 'LY', '12-14'),

    # Tapisuede
    'TS': ('TSFRC', 'TapiSuede', 99, 'LY', '12-14'),
    'TSFL': ('TSFLFRC', 'TapiSuede Flannels', 99, 'LY', '12-14'),
    'TSST': ('TSSTFRC', 'TapiSuede 2-Way Stretch', 99, 'LY', '12-14'),
    'TSSR': ('TSSRFRC', 'TapiSuede Super Soft', 99, 'LY', '12-14'),

    # Victoria/New Victoria
    'NVCT': ('NVCTFR', 'Victoria', 200, 'LY', '12-14'),
    'VCT': ('VCTFR', 'Victoria', 200, 'LY', '12-14'),
    'VC': ('VCTFR', 'Victoria', 200, 'LY', '12-14'),

    # Alpaca
    'ALP': ('ALPFR', 'Alpaca', 200, 'LY', '12-14'),

    # Aria
    'ARIA': ('ARIAFR', 'Aria', 200, 'LY', '12-14'),

    # Ultraleather (from UL specialties but may appear here too)
    'ULFRB': ('ULFRB', 'Standard Ultraleather ULFRB', 33, 'LY', '12-14'),
    'ULFR': ('ULFR', 'Ultraleather', 500, 'LY', '12-14'),
    'ULNF': ('ULFR', 'Ultraleather', 500, 'LY', '12-14'),
    'UL': ('ULFR', 'Ultraleather', 500, 'LY', '12-14'),

    # UF Select
    'UFSI': ('UFSIFR', 'UF Select', 500, 'LY', '12-14'),
}

# Treatment indicators to strip when computing root
TREATMENT_INDICATORS = ['FRB', 'FRC', 'FR', 'NF']

# Tab names to look for WFNG/root part
WFNG_TAB_NAMES = ['Mill Orders WFNG', 'WFNG Mill Page']

# Tabs to skip
SKIP_TABS = ['Depleted', 'R&D', 'Sheet1']


def parse_a1_value(a1_value):
    """
    Parse cell A1 value to extract prefix, color_code, and color_name.
    Handles various formats including hyphens in prefixes.
    """
    if not a1_value or not isinstance(a1_value, str):
        return None, None, None

    a1_value = a1_value.strip()

    # Skip values that are clearly headers or descriptions
    if a1_value.upper() in ['MILL ORDER', 'MILL ORDERS', 'PART #', 'PATNAM', 'COLOR #']:
        return None, None, None

    # Skip values with colons (like "GP0001 LA Mid Blue: FR WITH SCOTCH GUARD")
    if ':' in a1_value:
        # Try to parse just the part before the colon
        a1_value = a1_value.split(':')[0].strip()

    # Pattern 1: Numeric prefix like "590-1420 Burdeos" or "590-1420FR12 Burdeos"
    match = re.match(r'^(\d{3})-(\d{4})([A-Z0-9]*)\s+(.*)$', a1_value, re.IGNORECASE)
    if match:
        prefix = f"{match.group(1)}-"
        color_code = match.group(2)
        suffix = match.group(3)  # Could be "FR12" or empty
        color_name = match.group(4).strip()
        # Include suffix in prefix if present
        if suffix:
            prefix = f"{match.group(1)}-{match.group(2)}{suffix}"
            return prefix, color_code, color_name
        return prefix, color_code, color_name

    # Pattern 2: PREFIX (letters/hyphens) followed by 4-digit code, then color name
    # Handle prefixes like BHC-SS-, BHCSS, US, etc.
    match = re.match(r'^([A-Z]+(?:-[A-Z]+)*-?)(\d{4})\s*[-]?\s*(.*)$', a1_value, re.IGNORECASE)
    if match:
        prefix = match.group(1).upper()
        color_code = match.group(2)
        color_name = match.group(3).strip()
        return prefix, color_code, color_name

    # Pattern 3: Handle BHC(M?)5612 style prefixes
    match = re.match(r'^([A-Z]+)\([A-Z?]+\)(\d{4})\s*(.*)$', a1_value, re.IGNORECASE)
    if match:
        prefix = match.group(1).upper()
        color_code = match.group(2)
        color_name = match.group(3).strip()
        return prefix, color_code, color_name

    return None, None, None


def get_base_prefix(prefix):
    """
    Remove treatment indicators from prefix to get base prefix.
    """
    if not prefix:
        return prefix

    upper_prefix = prefix.upper()

    # Remove trailing hyphen first
    if upper_prefix.endswith('-'):
        upper_prefix = upper_prefix[:-1]

    # Remove treatment indicators from the end
    for treatment in TREATMENT_INDICATORS:
        if upper_prefix.endswith(treatment):
            base = upper_prefix[:-len(treatment)]
            # Remove trailing hyphen if present
            if base.endswith('-'):
                base = base[:-1]
            return base

    return upper_prefix


def get_product_class(prefix):
    """
    Map prefix to product class info.
    Returns (product_class_code, product_class_name, moq, uom, lead_time_weeks)
    """
    base = get_base_prefix(prefix)

    # Normalize: remove hyphens for matching
    base_normalized = base.replace('-', '')

    # Try exact match first (with hyphens)
    if base in PRODUCT_CLASS_MAP:
        return PRODUCT_CLASS_MAP[base]

    # Try normalized match (without hyphens)
    if base_normalized in PRODUCT_CLASS_MAP:
        return PRODUCT_CLASS_MAP[base_normalized]

    # Try progressively shorter prefixes
    sorted_prefixes = sorted(PRODUCT_CLASS_MAP.keys(), key=len, reverse=True)
    for key in sorted_prefixes:
        key_normalized = key.replace('-', '')
        if base_normalized.startswith(key_normalized):
            return PRODUCT_CLASS_MAP[key]

    # Default fallback - return generic based on first letters
    if base_normalized.startswith('BHC'):
        return PRODUCT_CLASS_MAP['BHC']
    if base_normalized.startswith('US'):
        return PRODUCT_CLASS_MAP['US']
    if base_normalized.startswith('UL'):
        return PRODUCT_CLASS_MAP['UL']

    # Generic fallback
    return ('UNKNOWN', 'Unknown Product', 100, 'LY', '12-14')


def compute_root_part(wfng_value):
    """
    Compute root_part_mill_order from WFNG tab's A1 value.
    """
    prefix, color_code, _ = parse_a1_value(wfng_value)
    if not prefix or not color_code:
        return None

    base_prefix = get_base_prefix(prefix)
    return f"{base_prefix}{color_code}"


def get_wfng_value(workbook):
    """
    Get the WFNG tab's A1 value from a workbook.
    Handles multiple possible tab names.
    """
    for tab_name in WFNG_TAB_NAMES:
        if tab_name in workbook.sheetnames:
            ws = workbook[tab_name]
            return ws['A1'].value
    return None


def should_skip_tab(tab_name):
    """Check if a tab should be skipped."""
    # Skip known non-data tabs
    if tab_name in SKIP_TABS:
        return True
    if tab_name in WFNG_TAB_NAMES:
        return True
    return False


def extract_treatment_from_tab(tab_name):
    """Get treatment from tab name."""
    # Clean up tab names
    tab = tab_name.strip()

    # Handle parenthetical treatments like "(NF) NY"
    if tab.startswith('(') and ')' in tab:
        # Extract content in parentheses
        inner = tab[1:tab.index(')')]
        return inner

    return tab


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

    # Check if this file has the expected structure
    has_wfng = any(tab in sheet_names for tab in WFNG_TAB_NAMES)
    if not has_wfng:
        # Skip files without WFNG tab
        return rows

    # Get root from WFNG tab
    wfng_value = get_wfng_value(wb)
    root_part = compute_root_part(wfng_value) if wfng_value else None

    # Process each tab except WFNG and Depleted
    for sheet_name in sheet_names:
        if should_skip_tab(sheet_name):
            continue

        ws = wb[sheet_name]
        a1_value = ws['A1'].value

        if not a1_value or not isinstance(a1_value, str):
            continue

        # Skip if A1 looks like a header
        if a1_value.strip().upper() in ['MILL ORDER', 'MILL ORDERS', 'PART #', 'PATNAM']:
            continue

        prefix, color_code, color_name = parse_a1_value(a1_value)

        if not prefix or not color_code:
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
    base_dir = Path("total/drive-download-20251217T210534Z-1-001")
    output_file = "total_drive_extracted.csv"

    all_rows = []
    processed_files = 0
    skipped_files = 0

    # Folder names to skip (non-product data)
    skip_folder_names = {'Cleaning Kits', 'Deduction files', 'JAMCO CORES', 'NY Samples',
                         'Quarterly Inventory ', 'Sample Roll', 'Commercial Seating',
                         'MONTAGE UF SELECT', 'TPL', 'TVSS', 'Argentina', 'Obsolete ',
                         'EOM UF Inventory Files', '2025', 'LINEAR METER', 'LINEAR YARD',
                         'Pattonair'}

    # Find ALL xlsx files recursively
    all_xlsx_files = list(base_dir.rglob("*.xlsx"))
    print(f"Found {len(all_xlsx_files)} total Excel files")

    # Filter out files we don't want
    xlsx_files = []
    for f in all_xlsx_files:
        # Skip based on filename
        if f.name.startswith('.') or f.name.startswith('~'):
            continue
        if 'TEMPLATE' in f.name:
            continue
        if 'Inventory Summary' in f.name or 'Inventory' in f.name:
            continue
        if 'List' in f.name or 'Sheet' in f.name:
            continue

        # Skip files in certain folders
        skip = False
        for part in f.parts:
            if part in skip_folder_names:
                skip = True
                break
        if skip:
            continue

        xlsx_files.append(f)

    print(f"Processing {len(xlsx_files)} product Excel files")

    # Process each file
    for xlsx_file in sorted(xlsx_files):
        rows = process_excel_file(xlsx_file)
        if rows:
            all_rows.extend(rows)
            processed_files += 1
        else:
            skipped_files += 1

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
