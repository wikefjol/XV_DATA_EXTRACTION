# XV Data Extraction

Structured data extraction pipeline for product specifications from Excel files.

## Overview

Excel files in `data/` contain product data across multiple tabs. Each file represents a client/project, with individual tabs for each product. This pipeline extracts structured product data from those tabs.

## Quick Start

```python
from src.sheets import get_product_tabs

# Get product tabs from a file
file = "data/TP, BUBBLEROOM AW 25, TIME & PRICE.xlsx"
for product_tab in get_product_tabs(file):
    print(product_tab)
    # → BLAZER FLOWER, PUFF SLEEVE JACKET, ...
```

## Documentation

- [Tab Classification Rules](docs/tab_classification.md) - How product vs boilerplate tabs are identified

## Dependencies

```
openpyxl
```
