"""
Example: Complete Excel Data Analysis Workflow
Source: Based on anthropics/skills@xlsx best practices (90 GitHub copies)

This example demonstrates:
1. Reading Excel/CSV data with pandas
2. Analyzing data and generating statistics
3. Writing results back to Excel with proper formulas (never hardcoded values)
4. Adding formatting per financial model color coding standards
"""

import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, numbers
from openpyxl.utils import get_column_letter


# ─── Step 1: Read Data ────────────────────────────────────────────────────────

def read_sales_data(filepath: str) -> pd.DataFrame:
    """Read sales data from Excel or CSV"""
    if filepath.endswith('.csv'):
        df = pd.read_csv(filepath, dtype={'product_id': str, 'region_code': str})
    else:
        df = pd.read_excel(filepath, dtype={'product_id': str, 'region_code': str})
    
    # Parse dates
    df['date'] = pd.to_datetime(df['date'])
    df['month'] = df['date'].dt.to_period('M').astype(str)
    
    return df


# ─── Step 2: Analyze Data ─────────────────────────────────────────────────────

def analyze_sales(df: pd.DataFrame) -> dict:
    """Generate analysis summaries"""
    summary = {
        'by_region': df.groupby('region')['revenue'].agg(['sum', 'mean', 'count']).round(2),
        'by_month': df.groupby('month')['revenue'].sum().reset_index(),
        'by_product': df.groupby('product_id')['revenue'].sum().sort_values(ascending=False).head(10),
        'total_revenue': df['revenue'].sum(),
        'avg_order_value': df['revenue'].mean(),
        'top_region': df.groupby('region')['revenue'].sum().idxmax(),
    }
    return summary


# ─── Step 3: Write to Excel with Formulas ────────────────────────────────────

def create_analysis_report(summary: dict, output_path: str):
    """Create Excel report with proper formulas (not hardcoded values)"""
    wb = Workbook()
    
    # ── Sheet 1: Regional Summary ──────────────────────────────────────────
    ws_region = wb.active
    ws_region.title = "Regional Summary"
    
    # Header styling
    header_font = Font(bold=True, color="FFFFFF", name="Arial", size=11)
    header_fill = PatternFill("solid", start_color="1F4E79")
    header_align = Alignment(horizontal="center", vertical="center")
    thin_border = Border(
        left=Side(style='thin', color='CCCCCC'),
        right=Side(style='thin', color='CCCCCC'),
        top=Side(style='thin', color='CCCCCC'),
        bottom=Side(style='thin', color='CCCCCC')
    )
    
    # Headers
    headers = ["Region", "Total Revenue ($)", "Avg Order ($)", "Order Count", "% of Total"]
    for col_idx, header in enumerate(headers, 1):
        cell = ws_region.cell(row=1, column=col_idx, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_align
        cell.border = thin_border
    
    # Data rows — write raw values from pandas, formulas for derived fields
    region_data = summary['by_region'].reset_index()
    for row_idx, row in region_data.iterrows():
        r = row_idx + 2  # Excel row (1-indexed, row 1 = header)
        
        # Region name
        ws_region.cell(row=r, column=1, value=row['region']).border = thin_border
        
        # Total revenue — raw value from pandas
        # IMPORTANT: In a real financial model, use =SUM() formulas referencing source data
        ws_region.cell(row=r, column=2, value=row['sum']).border = thin_border
        ws_region.cell(row=r, column=2).number_format = '$#,##0.00'
        ws_region.cell(row=r, column=2).font = Font(color="000000", name="Arial")  # Black = formula/calc
        
        # Avg order — FORMULA (not hardcoded)
        ws_region.cell(row=r, column=3, value=f'=B{r}/D{r}').border = thin_border
        ws_region.cell(row=r, column=3).number_format = '$#,##0.00'
        ws_region.cell(row=r, column=3).font = Font(color="000000", name="Arial")
        
        # Order count — raw value
        ws_region.cell(row=r, column=4, value=int(row['count'])).border = thin_border
        
        # % of Total — FORMULA referencing totals row (never hardcode percentages)
        total_row = len(region_data) + 2
        ws_region.cell(row=r, column=5, value=f'=B{r}/B{total_row}').border = thin_border
        ws_region.cell(row=r, column=5).number_format = '0.0%'
        ws_region.cell(row=r, column=5).font = Font(color="000000", name="Arial")
    
    # Totals row — use SUM formulas
    total_row = len(region_data) + 2
    total_font = Font(bold=True, name="Arial")
    ws_region.cell(row=total_row, column=1, value="TOTAL").font = total_font
    ws_region.cell(row=total_row, column=1).fill = PatternFill("solid", start_color="F2F2F2")
    
    last_data_row = total_row - 1
    ws_region.cell(row=total_row, column=2, value=f'=SUM(B2:B{last_data_row})').font = total_font
    ws_region.cell(row=total_row, column=2).number_format = '$#,##0.00'
    ws_region.cell(row=total_row, column=4, value=f'=SUM(D2:D{last_data_row})').font = total_font
    ws_region.cell(row=total_row, column=5, value='=SUM(E2:E' + str(last_data_row) + ')').font = total_font
    ws_region.cell(row=total_row, column=5).number_format = '0.0%'
    
    # Column widths
    ws_region.column_dimensions['A'].width = 18
    ws_region.column_dimensions['B'].width = 20
    ws_region.column_dimensions['C'].width = 18
    ws_region.column_dimensions['D'].width = 15
    ws_region.column_dimensions['E'].width = 15
    ws_region.row_dimensions[1].height = 25
    
    # ── Sheet 2: Monthly Trend ─────────────────────────────────────────────
    ws_monthly = wb.create_sheet("Monthly Trend")
    
    ws_monthly.cell(row=1, column=1, value="Month").font = header_font
    ws_monthly.cell(row=1, column=1).fill = header_fill
    ws_monthly.cell(row=1, column=2, value="Revenue ($)").font = header_font
    ws_monthly.cell(row=1, column=2).fill = header_fill
    ws_monthly.cell(row=1, column=3, value="MoM Growth").font = header_font
    ws_monthly.cell(row=1, column=3).fill = header_fill
    
    monthly = summary['by_month']
    for row_idx, row in monthly.iterrows():
        r = row_idx + 2
        ws_monthly.cell(row=r, column=1, value=row['month'])
        ws_monthly.cell(row=r, column=2, value=row['revenue'])
        ws_monthly.cell(row=r, column=2).number_format = '$#,##0'
        
        # MoM Growth — FORMULA (never: hardcode growth rate)
        if r > 2:
            ws_monthly.cell(row=r, column=3, value=f'=(B{r}-B{r-1})/B{r-1}')
            ws_monthly.cell(row=r, column=3).number_format = '0.0%'
            # Conditionally color: positive=green, negative=red (done via conditional formatting in full model)
    
    ws_monthly.column_dimensions['A'].width = 15
    ws_monthly.column_dimensions['B'].width = 18
    ws_monthly.column_dimensions['C'].width = 15
    
    # ── Sheet 3: Assumptions (Financial Model Best Practice) ──────────────
    ws_assumptions = wb.create_sheet("Assumptions")
    ws_assumptions.cell(row=1, column=1, value="Assumptions").font = Font(bold=True, size=14, name="Arial")
    ws_assumptions.cell(row=3, column=1, value="Parameter").font = Font(bold=True)
    ws_assumptions.cell(row=3, column=2, value="Value").font = Font(bold=True)
    ws_assumptions.cell(row=3, column=3, value="Source/Notes").font = Font(bold=True)
    
    assumptions = [
        ("Target Growth Rate", 0.15, "Management target FY2026"),
        ("Discount Rate", 0.10, "WACC estimate"),
        ("Tax Rate", 0.21, "US corporate rate"),
    ]
    for i, (param, value, note) in enumerate(assumptions, start=4):
        # Blue = hardcoded inputs (financial model standard)
        ws_assumptions.cell(row=i, column=1, value=param)
        cell_val = ws_assumptions.cell(row=i, column=2, value=value)
        cell_val.font = Font(color="0000FF", name="Arial")  # Blue = hardcoded input
        ws_assumptions.cell(row=i, column=3, value=note).font = Font(color="808080", italic=True)
    
    ws_assumptions.column_dimensions['A'].width = 22
    ws_assumptions.column_dimensions['B'].width = 15
    ws_assumptions.column_dimensions['C'].width = 30
    
    # Save
    wb.save(output_path)
    print(f"Report saved to: {output_path}")
    
    # MANDATORY: Run recalc after saving with formulas
    print("IMPORTANT: Run 'python scripts/recalc.py output.xlsx' to recalculate formulas")
    print("Then verify JSON output shows 0 formula errors")


# ─── Step 4: Read Existing Excel and Modify ───────────────────────────────────

def update_existing_report(filepath: str, new_data: pd.DataFrame):
    """Update an existing Excel file while preserving its structure and formulas"""
    # IMPORTANT: load_workbook without data_only=True to preserve formulas
    wb = load_workbook(filepath)
    ws = wb["Regional Summary"]
    
    # Find the last data row (before totals)
    # ...update only data cells, keep formula structure intact
    
    wb.save(filepath.replace('.xlsx', '_updated.xlsx'))
    print("Updated. Run recalc.py to refresh formula values.")


# ─── Usage Example ────────────────────────────────────────────────────────────

if __name__ == "__main__":
    # Example with mock data
    import numpy as np
    
    np.random.seed(42)
    dates = pd.date_range(start='2024-01-01', end='2024-12-31', freq='D')
    regions = ['North', 'South', 'East', 'West']
    
    mock_data = pd.DataFrame({
        'date': np.random.choice(dates, 500),
        'region': np.random.choice(regions, 500),
        'product_id': [f'P{str(i).zfill(3)}' for i in np.random.randint(1, 20, 500)],
        'region_code': np.random.choice(['N', 'S', 'E', 'W'], 500),
        'revenue': np.random.exponential(scale=500, size=500).round(2),
    })
    
    # Save mock data as CSV first
    mock_data.to_csv('/tmp/mock_sales.csv', index=False)
    
    # Run analysis
    df = read_sales_data('/tmp/mock_sales.csv')
    summary = analyze_sales(df)
    create_analysis_report(summary, '/tmp/sales_analysis.xlsx')
    
    print("\nKey Metrics:")
    print(f"  Total Revenue: ${summary['total_revenue']:,.2f}")
    print(f"  Avg Order Value: ${summary['avg_order_value']:,.2f}")
    print(f"  Top Region: {summary['top_region']}")
