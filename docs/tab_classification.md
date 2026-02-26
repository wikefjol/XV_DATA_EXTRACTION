# Tab Classification Rules

Excel files in `data/` contain multiple tabs. Some are **product tabs** (containing product-specific data we need to extract), others are **boilerplate tabs** (standard/template sheets).

## Boilerplate Tabs (Exclude)

These tabs appear across most files and contain non-product data:

| Tab Name | Frequency | Purpose |
|----------|-----------|---------|
| `PRISFÖRSLAG` | 18/19 files | Price proposal summary |
| `EFFEKTIVITET` | 17/19 files | Efficiency calculations |
| `DROPDOWN` | 17/19 files | Data validation dropdown values |
| `LÄNKNING` | 17/19 files | Linking/reference data |
| `MALL` | 3 files | Template sheet |
| `STORLEKSBESKRIVNING` | 1 file | Size description reference |

### Pattern-Based Exclusions

Also exclude tabs matching these patterns:

- `Sheet<N>` - Default unnamed sheets (Sheet1, Sheet9, etc.)
- `Copy of ...` - Duplicate/draft sheets
- Contains `Anteckningar` - Notes
- Contains `Möte` - Meeting notes
- Contains `TP,MALL` - Template file markers

## Product Tabs (Include)

Everything else is a product tab. These have unique names describing garments/products:

**Examples:**
- `HORSEHAIR BLAZER`
- `Xana Kimono Dress`
- `Ruffled Denim`
- `ARBETSROCK`
- `LOUNGE BYXA DAM`

## Usage

```python
from src.sheets import get_product_tabs, is_boilerplate

# Get product tabs from a file
products = get_product_tabs("data/TP, BUBBLEROOM AW 25, TIME & PRICE.xlsx")
# Returns: ['BLAZER FLOWER', 'PUFF SLEEVE JACKET', 'ASYMETRIC TOP', ...]

# Check individual tab
is_boilerplate("DROPDOWN")  # True
is_boilerplate("BLAZER FLOWER")  # False
```

## Data Source

Analysis based on 19 Excel files in `data/` folder, containing 130+ unique tab names. Classification determined by frequency analysis - tabs appearing in 3+ files with generic names are boilerplate.
