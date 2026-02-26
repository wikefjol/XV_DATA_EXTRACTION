# XV Data Extraction

> Extract structured product data (operations, times, materials) from Excel files.

## Commands

```bash
# Activate venv (required - openpyxl not in system python)
source .venv/bin/activate

# Run extraction (not yet implemented)
python -m src.extract

# Test
python -m pytest tests/
```

## Architecture

**Repo**: `wikefjol/XV_DATA_EXTRACTION`

Python data extraction pipeline. Reads Excel files with product specifications, extracts structured data from specific sections.

```
DATA_EXTRACTION/
├── src/               # Extraction modules
│   └── sheets.py      # Tab classification (get_product_tabs)
├── data/              # Source Excel files (19 files, ~130 product tabs)
├── docs/              # Documentation
│   ├── tab_classification.md
│   └── excel_structure.md   # Section layouts, column mappings
└── .venv/             # Python virtualenv (openpyxl installed)
```

## Code Style

- Python 3.11+, type hints on all functions
- Use `pathlib.Path` over `os.path`
- Use `openpyxl` with `read_only=True` for performance
- Return `list[dict]` from extraction functions for easy CSV conversion

## Workflow

1. Check `gh issue view <N>` for extraction target details
2. Read `docs/excel_structure.md` for column mappings and section patterns
3. Use `get_product_tabs()` to iterate products, not raw sheet names
4. Test against multiple files - structure varies slightly between clients

## Testing

- `pytest tests/`
- Spot-check extracted values against source Excel manually
- Verify all 19 files process without errors

## Boundaries

- YOU MUST NOT hardcode row numbers - search for section headers
- YOU MUST handle missing/empty sections gracefully (some products don't have all sections)
- IMPORTANT: Column C contains operation names, but empty C means skip that row

## Context Pointers

- Tab classification rules: `docs/tab_classification.md`
- Excel section structure: `docs/excel_structure.md`
- GitHub issues: `gh issue list`

## Current Focus

**Active**: #1 Extract SÖMNAD section data
  - Next: Implement `extract_somnad(file_path, sheet_name)` function
  - Done when: Function extracts operation/antal_delar/min_moment for all product tabs
  - Issue: `gh issue view 1`
**Last session**: Created sheets.py, documented tab classification, created issues #1-5
**Next up**: #2 FINISH extraction (same structure as SÖMNAD)

## Gotchas

- Must `source .venv/bin/activate` before running - openpyxl not in system Python
- Excel formulas appear as strings (e.g., `=F$158`) - use `data_only=True` to get computed values
- Some cells have leading/trailing whitespace - always `.strip()` text values
- HODAKOVA files have slightly different row offsets than BUBBLEROOM - don't hardcode
