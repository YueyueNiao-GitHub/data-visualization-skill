# Excel (XLSX/CSV) Complete Guide

Source: anthropics/skills@xlsx (90 copies on GitHub, r/codex survey)

## Library Selection

| Task | Library |
|---|---|
| Data analysis, bulk operations, simple export | **pandas** |
| Formulas, formatting, Excel-specific features | **openpyxl** |
| Complex charts with Excel-native support | **xlsxwriter** |

## Reading Data

```python
import pandas as pd

# Single sheet (default: first sheet)
df = pd.read_excel('file.xlsx')

# All sheets as dict
all_sheets = pd.read_excel('file.xlsx', sheet_name=None)

# Specific sheet
df = pd.read_excel('file.xlsx', sheet_name='Sheet2')

# With type hints (avoids inference issues)
df = pd.read_excel('file.xlsx', dtype={'id': str, 'code': str})

# Large files - read specific columns only
df = pd.read_excel('file.xlsx', usecols=['A', 'C', 'E'])

# Parse dates
df = pd.read_excel('file.xlsx', parse_dates=['date_column'])

# CSV
df = pd.read_csv('file.csv', encoding='utf-8')
```

## Creating New Excel Files

```python
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

wb = Workbook()
sheet = wb.active
sheet.title = "Analysis"

# Add data
sheet['A1'] = 'Category'
sheet['B1'] = 'Value'
sheet.append(['Data', 100])

# CRITICAL: Use Excel formulas, not Python calculations
sheet['B10'] = '=SUM(B2:B9)'         # NOT: sheet['B10'] = total
sheet['C5'] = '=(C4-C2)/C2'          # NOT: sheet['C5'] = growth_rate
sheet['D20'] = '=AVERAGE(D2:D19)'    # NOT: sheet['D20'] = avg

# Formatting
sheet['A1'].font = Font(bold=True, size=12, name='Arial')
sheet['A1'].fill = PatternFill('solid', start_color='1F4E79')
sheet['A1'].font = Font(bold=True, color='FFFFFF')
sheet['A1'].alignment = Alignment(horizontal='center', vertical='center')

# Column width
sheet.column_dimensions['A'].width = 20
sheet.row_dimensions[1].height = 25

# Borders
thin = Side(style='thin', color='CCCCCC')
sheet['A1'].border = Border(top=thin, left=thin, right=thin, bottom=thin)

wb.save('output.xlsx')
```

## Editing Existing Files

```python
from openpyxl import load_workbook

# Load (preserves formulas)
wb = load_workbook('existing.xlsx')
sheet = wb.active  # or wb['SheetName']

# WARNING: data_only=True reads calculated values but PERMANENTLY removes formulas on save
# wb = load_workbook('existing.xlsx', data_only=True)  # Use only for read-only analysis

# Multiple sheets
for sheet_name in wb.sheetnames:
    sheet = wb[sheet_name]

# Modify
sheet['A1'] = 'New Value'
sheet.insert_rows(2)   # Insert at row 2
sheet.delete_cols(3)   # Delete column 3

# Add sheet
new_sheet = wb.create_sheet('Summary')

wb.save('modified.xlsx')
```

## Recalculating Formulas (MANDATORY if formulas used)

```bash
# After any openpyxl write with formulas, run recalc
python scripts/recalc.py output.xlsx

# With timeout (default 30s)
python scripts/recalc.py output.xlsx 60
```

recalc.py output format:
```json
{
  "status": "success",          // or "errors_found"
  "total_errors": 0,
  "total_formulas": 42,
  "error_summary": {            // only if errors_found
    "#REF!": {
      "count": 2,
      "locations": ["Sheet1!B5", "Sheet1!C10"]
    }
  }
}
```

Fix errors then recalculate again. Never deliver a file with formula errors.

## Financial Model Standards

### Color Coding (Industry Standard)
- **Blue text (0,0,255)**: Hardcoded inputs, scenario variables
- **Black text (0,0,0)**: ALL formulas and calculations
- **Green text (0,128,0)**: Cross-sheet links (same workbook)
- **Red text (255,0,0)**: External file links
- **Yellow background (255,255,0)**: Key assumptions / cells needing attention

### Number Formatting
- Years: text strings ("2024" not "2,024")
- Currency: `$#,##0` with units in headers ("Revenue ($mm)")
- Zeros: display as "-" → `$#,##0;($#,##0);-`
- Percentages: `0.0%` (one decimal)
- Multiples: `0.0x` (EV/EBITDA, P/E)
- Negative numbers: parentheses `(123)` not minus `-123`

### Formula Best Practices
- Place ALL assumptions in dedicated cells, reference them
- Use `=B5*(1+$B$6)` not `=B5*1.05`
- Document hardcodes: "Source: Company 10-K, FY2024, Page 45"
- Check for #REF!, #DIV/0! after each recalculate

## Common Pitfalls

- **NaN handling**: Check with `pd.notna()` before using values
- **Row offset**: DataFrame row 5 = Excel row 6 (1-indexed)
- **Column mapping**: Column 64 = BL (not BK)
- **Far-right columns**: FY data often in columns 50+
- **Division by zero**: Always check denominator with IFERROR
- **Cross-sheet**: Use `Sheet1!A1` format

## Installing Dependencies

```bash
pip install pandas openpyxl xlsxwriter
# LibreOffice: required for formula recalculation
# brew install --cask libreoffice (macOS)
```
