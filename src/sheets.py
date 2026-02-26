"""
Utility functions for identifying and extracting product tabs from Excel files.

See docs/tab_classification.md for classification rules.
"""

import openpyxl
from pathlib import Path

# Known boilerplate/standard tabs that appear across most files
BOILERPLATE_TABS = frozenset({
    'PRISFÖRSLAG',      # Price proposal summary
    'EFFEKTIVITET',     # Efficiency data
    'DROPDOWN',         # Data validation dropdowns
    'LÄNKNING',         # Linking/references
    'MALL',             # Template
    'STORLEKSBESKRIVNING',  # Size description
})


def is_boilerplate(sheet_name: str) -> bool:
    """
    Determine if a sheet name is boilerplate (non-product).

    Args:
        sheet_name: The name of the Excel sheet/tab

    Returns:
        True if the sheet is boilerplate, False if it's a product tab
    """
    name = sheet_name.strip().upper()

    # Direct match against known boilerplate
    if name in BOILERPLATE_TABS:
        return True

    # Pattern-based exclusions
    if name.startswith('SHEET'):        # Sheet1, Sheet9, etc.
        return True
    if name.startswith('COPY OF'):      # Duplicates
        return True
    if 'ANTECKNINGAR' in name:          # Notes
        return True
    if 'MÖTE' in name:                  # Meeting
        return True
    if 'TP,MALL' in name:               # Template file marker
        return True

    return False


def get_product_tabs(file_path: str | Path) -> list[str]:
    """
    Extract list of product tab names from an Excel file.

    Args:
        file_path: Path to the Excel (.xlsx) file

    Returns:
        List of sheet names that contain product data
    """
    wb = openpyxl.load_workbook(file_path, read_only=True)
    product_tabs = [name for name in wb.sheetnames if not is_boilerplate(name)]
    wb.close()
    return product_tabs


def get_all_tabs(file_path: str | Path) -> list[str]:
    """
    Get all tab names from an Excel file.

    Args:
        file_path: Path to the Excel (.xlsx) file

    Returns:
        List of all sheet names
    """
    wb = openpyxl.load_workbook(file_path, read_only=True)
    tabs = list(wb.sheetnames)
    wb.close()
    return tabs
