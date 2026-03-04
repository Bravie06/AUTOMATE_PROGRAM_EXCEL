import argparse
import pandas as pd
import re
import numpy as np

# Column mapping from raw data to standard KPIs
KPI_MAPPING = {
    'Cell Avail excl BLU': 'AVAILABILITY',
    'ORA_4G_CSSR_Without_VoLTE_new': 'CSSR',
    'ORA_4G_Call_Drop_Wo_VoLTE_new': 'DCR',
    'ORA_CSFB_SR': 'CSFB SR',
    'E-UTRAN Intra-Freq HO SR': 'Intra-Freq HO SR',
    'ORA_LTE_DL_User_Throughput_new': 'DL Throughput',
    'ORA_INTERRAT_HOSR_L2W': 'INTERRAT HOSR L2W',
    'Average CQI': 'CQI',
    'E-UTRAN Inter-Freq HO SR': 'Inter-Freq HO SR',
    'ORA_4G_ERAB_Setup_SR_new': 'ERAB SR',
    'ORA_LTE_UL_User_Throughput_new': 'UL Throughput',
    'ORA_4G_LTE_DL_Traffic_Volume': 'DL TRAFFIC',
    'ORA_4G_LTE_UL_Traffic_Volume': 'UL TRAFFIC',
    'DL_PRB_Load': 'DL PRB',
    'UL_PRB_Load': 'UL PRB'
}

# The desired order of KPIs in the final report
KPI_ORDER = [
    'AVAILABILITY', 'CSSR', 'DCR', 'CSFB SR', 'Intra-Freq HO SR',
    'DL Throughput', 'INTERRAT HOSR L2W', 'CQI', 'Inter-Freq HO SR',
    'ERAB SR', 'UL Throughput', 'DL TRAFFIC', 'UL TRAFFIC', 'DL PRB', 'UL PRB'
]

# Determine aggregation method per KPI
AGG_MAPPING = {}
for kpi in KPI_ORDER:
    if 'TRAFFIC' in kpi:
        AGG_MAPPING[kpi] = 'sum'
    else:
        AGG_MAPPING[kpi] = 'mean'

def parse_lncel_name(lncel_name):
    # Regex to find the band block e.g., _L8_, _L18_, _L26_
    match = re.search(r'_L(\d+)_', lncel_name)
    if match:
        band = f"L{match.group(1)}"
        # Row label is everything before the band block
        row_label = lncel_name[:match.start()]
    else:
        band = "Unknown"
        row_label = lncel_name

    # Site Code is the first two parts
    parts = lncel_name.split('_')
    site_code = f"{parts[0]}_{parts[1]}" if len(parts) >= 2 else lncel_name
    
    return band, row_label, site_code

def process_data(input_file, output_file):
    print(f"Reading input file: {input_file}...")
    # Read excel file
    try:
        df = pd.read_excel(input_file)
    except Exception as e:
        print(f"Error reading {input_file}: {e}")
        return

    # Filter columns that are in KPI_MAPPING along with identifier columns
    cols_to_keep = ['Period start time', 'LNCEL name'] + list(KPI_MAPPING.keys())
    missing_cols = [c for c in cols_to_keep if c not in df.columns]
    if missing_cols:
        print(f"Warning: Missing expected columns in raw data: {missing_cols}")
        # Proceed with what we have
        cols_to_keep = [c for c in cols_to_keep if c in df.columns]

    df = df[cols_to_keep].copy()

    # Rename KPI columns
    rename_dict = {k: v for k, v in KPI_MAPPING.items() if k in df.columns}
    df.rename(columns=rename_dict, inplace=True)

    # Convert numeric columns
    for col in rename_dict.values():
        df[col] = pd.to_numeric(df[col], errors='coerce')

    # Parse identifiers
    df[['Band', 'Row Labels', 'SITE CODE']] = df['LNCEL name'].apply(
        lambda x: pd.Series(parse_lncel_name(str(x)))
    )

    # Set STATUS and CATEGORIE
    df['STATUS'] = ""
    df['CATEGORIE'] = ""

    # Format Date
    # Example format of 'Period start time' could be string or datetime
    df['Period start time'] = pd.to_datetime(df['Period start time'])
    
    # Filter for the last 7 days from the data
    valid_dates = df['Period start time'].dropna().dt.date
    if not valid_dates.empty:
        unique_dates = sorted(valid_dates.unique())
        last_7_dates = unique_dates[-7:] if len(unique_dates) > 7 else unique_dates
        df = df[df['Period start time'].dt.date.isin(last_7_dates)]
    
    df['Date'] = df['Period start time'].dt.strftime('%d-%b')
    
    # We aggregate to Site Level (SITE CODE, Row Labels) grouped by Date and Band
    group_cols = ['Band', 'STATUS', 'SITE CODE', 'CATEGORIE', 'Row Labels', 'Date']
    
    # Define aggregation dict for existing columns
    agg_dict = {kpi: AGG_MAPPING[kpi] for kpi in rename_dict.values()}
    
    print("Aggregating data...")
    agg_df = df.groupby(group_cols, as_index=False).agg(agg_dict)

    # Now we need to create the final report layout
    print("Generating report structure...")
    
    # Now we need to create the final report layout
    print("Generating report structure...")
    
    # We will use openpyxl directly to build the customized layout
    from openpyxl import Workbook
    from openpyxl.utils.dataframe import dataframe_to_rows
    from openpyxl.styles import Alignment, Font, PatternFill

    wb = Workbook()
    ws = wb.active
    ws.title = "Report"
    
    # Header styling
    header_font = Font(bold=True)
    alignment_center = Alignment(horizontal="center", vertical="center")

    bands = sorted(agg_df['Band'].unique())
    print(f"Found Bands: {bands}")
    
    current_row = 1
    sheets_written = 0

    for band in bands:
        if band == "Unknown":
            continue
            
        band_df = agg_df[agg_df['Band'] == band]
        
        # Pivot table
        # Index cols
        idx_cols = ['STATUS', 'SITE CODE', 'CATEGORIE', 'Row Labels']
        pivot_df = band_df.pivot(index=idx_cols, columns='Date', values=list(rename_dict.values()))
        
        unique_dates_sorted = sorted(band_df['Date'].unique())
        date_col_order = unique_dates_sorted
        
        ordered_cols = []
        for kpi in KPI_ORDER:
            if kpi in pivot_df.columns.levels[0]:
                for d in date_col_order:
                    if d in pivot_df.columns.levels[1]:
                        ordered_cols.append((kpi, d))
        
        # Reindex columns
        pivot_df = pivot_df.reindex(columns=pd.MultiIndex.from_tuples(ordered_cols, names=['KPI', 'Date']))
        
        # We don't need pandas to write the headers since we want a very specific layout.
        # Let's extract row data.
        # reset_index flattens the index so it's part of the columns.
        flattened_df = pivot_df.reset_index()
        
        # --- WRITE HEADERS ---
        # Top-level header row:
        # Col A-C (Empty), Col D (Band), Col E: (AVAILABILITY)... Col 7: (CSSR)... (centered over their dates)
        
        # First row (Index headers e.g. Band name and KPI names)
        ws.cell(row=current_row, column=4, value=band).font = header_font
        
        kpi_start_col = 5
        for kpi in KPI_ORDER:
            if kpi in pivot_df.columns.levels[0]:
                # Found this KPI in our pivot
                ws.cell(row=current_row, column=kpi_start_col, value=kpi).font = header_font
                ws.cell(row=current_row, column=kpi_start_col).alignment = alignment_center
                kpi_start_col += len(date_col_order)
                
        current_row += 1
        
        # Second row (Sub-headers: STATUS, SITE CODE, CATEGORIE, Row Labels, [Dates... repeat])
        col_idx = 1
        for col_name in idx_cols:
            ws.cell(row=current_row, column=col_idx, value=col_name).font = header_font
            col_idx += 1
            
        for kpi in KPI_ORDER:
            if kpi in pivot_df.columns.levels[0]:
                for d in date_col_order:
                    if d in pivot_df.columns.levels[1]:
                        ws.cell(row=current_row, column=col_idx, value=d).font = header_font
                        col_idx += 1
                        
        current_row += 1
        
        # --- WRITE DATA ---
        for r_idx, row in enumerate(dataframe_to_rows(flattened_df, index=False, header=False)):
            for c_idx, value in enumerate(row):
                ws.cell(row=current_row, column=c_idx + 1, value=value)
            current_row += 1
            
        sheets_written += 1
        print(f"Generated section for: {band}")
        
        # Two empty rows separating bands
        current_row += 2
        
    if sheets_written == 0:
        print("No valid bands. Writing empty sheet.")
        ws.cell(row=1, column=1, value="No valid bands found")

    wb.save(output_file)
    print(f"Report successfully saved to {output_file}")


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description='Generate Telecom KPIs Report from raw data Excel file.')
    parser.add_argument('-i', '--input', type=str, required=True, help='Path to raw data excel file')
    parser.add_argument('-o', '--output', type=str, required=True, help='Path to output report excel file')
    
    args = parser.parse_args()
    process_data(args.input, args.output)
