# Excel File Structure

Each Excel file contains product tabs with a standardized (but not fixed-position) structure.

## File Organization

- **19 files** in `data/`, each representing a client/project
- **~130 product tabs** total across all files
- Use `src/sheets.get_product_tabs(file)` to get product tab names (excludes boilerplate)

## Section Layout (Per Product Tab)

Sections appear in roughly this order, but row numbers vary:

```
Rows ~5-25:    Summary/pricing references
Rows ~26-55:   PLAGGBESKRIVNING (garment description/sketch)
Rows ~58-80:   MÖNSTERDELAR OCH MARKERINGAR
Rows ~85-130:  UTKLIPP PRISINDIKATION
Rows ~135-175: UTKLIPP ORDER
Rows ~175-190: SÖMNAD
Rows ~190-205: FINISH/KONTROLL
Rows ~205-220: MATERIAL / TOTAL KOSTNAD
```

## Section Detection

**DO NOT hardcode row numbers.** Search for headers in column C:

| Section | Header Text (col C) | End Marker |
|---------|--------------------| -----------|
| SÖMNAD | `"SÖMNAD"` (exact match, alone in cell) | `"Totalt minuter SÖMNAD"` |
| FINISH | Contains `"FINISH"` (may be "FINISH/KONTROLL") | `"Totalt minuter FINISH"` |
| Mönsterdelar | `"MÖNSTERDELAR OCH MARKERINGAR"` | `"Totalt"` row after FUSING subsection |

## Column Mappings

### SÖMNAD and FINISH sections

Same structure for both:

| Column | Content | Example |
|--------|---------|---------|
| C | Operation name (Produktionsmoment) | "Mellanlägg", "Sy etikett", "Trådklipp" |
| D | Tot antal minuter (formula) | `=E178*F178*G178*D$157` |
| E | Antal delar (number of parts) | `36.0`, `2.0` |
| F | Antal produkter (formula ref) | `=F$158` |
| G | Min/moment (minutes per operation) | `1.0`, `0.2`, `0.15` |
| H | Kostnad/min (formula) | `=(D178*H$157)/F$158` |

**Extraction targets**: C (operation), E (antal_delar), G (min_moment)

### Mönsterdelar section

| Column | Content | Example |
|--------|---------|---------|
| C | Mönsterdel (pattern piece name) | "QLY 1", "FUSING" |
| D | Antal mönsterdelar | `4`, `2` |
| H | Antal Markeringar/stämhack | `2`, `0` |

## Example: SÖMNAD Section (BLAZER FLOWER)

```
Row 175: ['', '', 'SÖMNAD', '', '', '', '', '', '', '']
Row 177: ['', '', 'Produktionsmoment', 'Tot antal minuter', 'Antal delar', 'Antal produkter', 'Min/moment', ...]
Row 178: ['', '', 'Mellanlägg', '=E178*F178*G178*D$157', '=D79', '=F$158', '1.0', ...]
Row 180: ['', '', 'Sy på blommor', '=E180*F180*G180*D$157', '36.0', '=F$158', '0.2', ...]
Row 181: ['', '', 'Sy veck i sidan', '=E181*F181*G181*D$157', '2.0', '=F$158', '1.0', ...]
Row 183: ['', '', 'Sy etikett', '=E183*F183*G183*D$157', '2.0', '=F$158', '1.0', ...]
Row 184: ['', '', '', '=E184*...', '2.0', '=F$158', '', ...]  ← SKIP (empty operation name)
Row 187: ['', '', 'Totalt minuter SÖMNAD', '=SUM(D178:D186)', '', '', '', ...]
```

## Getting Computed Values

By default, openpyxl returns formulas as strings. To get computed values:

```python
# Returns formulas (default)
wb = openpyxl.load_workbook(file, read_only=True)

# Returns computed values (slower, requires Excel to have calculated)
wb = openpyxl.load_workbook(file, data_only=True)
```

For extraction, `data_only=True` is usually what you want for numeric columns (D, E, G, H).

## Known Variations

- **HODAKOVA files**: Row offsets differ by ~5-10 rows from BUBBLEROOM
- **Some products**: Missing operations (empty rows with formulas but no operation name)
- **FINISH header**: Sometimes "FINISH", sometimes "FINISH/KONTROLL"
- **Cell whitespace**: Always `.strip()` text values from column C
