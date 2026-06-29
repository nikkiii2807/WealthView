import os
import re
import pdfplumber
import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import io

def to_float(val_str):
    """
    Safely converts a string to float by stripping currency signs, 
    footnotes, commas, and other non-numeric characters using regex.
    """
    try:
        val_clean = str(val_str).replace(",", "").strip()
        match = re.search(r"(-?\d+\.?\d*)", val_clean)
        if match:
            return float(match.group(1))
        return 0.0
    except:
        return 0.0

def parse_pdf(pdf_file):
    """
    Parses a PDF file (path or file-like object) to extract Mutual Fund holdings details.
    """
    print("Parsing PDF statement...")
    pdf = pdfplumber.open(pdf_file)
    pdf_data = []

    # Regex pattern to match Folio No and ISIN (with or without space)
    # Folio number is typically digits/digits (e.g. 91075442582/0)
    # ISIN starts with INF or IN and has 12 chars
    # We use (?:/[^\sINF]*)? to make the slash and check digit/characters optional (e.g., matching 170496458, 910197325321/()
    pattern = re.compile(r"(\d+(?:/[^\sINF]*)?)\s*(INF[A-Z0-9]{9}|IN[A-Z0-9]{10})")
    
    # Date pattern (e.g., 17-Apr-2026, 17/04/2026, 17-Apr-26)
    date_pattern = re.compile(r"(\d{2}[-/](?:\d{2}|[A-Za-z]{3})[-/]\d{2,4})")

    for page_num, page in enumerate(pdf.pages):
        text = page.extract_text()
        if not text:
            continue
        for line in text.split("\n"):
            match = pattern.search(line)
            if match:
                folio, isin = match.groups()
                concat_id = folio + isin
                
                # Check for NAV Date to separate row elements
                date_match = date_pattern.search(line)
                if date_match:
                    date_str = date_match.group(1)
                    date_idx = line.find(date_str)
                    
                    # Text before date contains: Folio/ISIN, Scheme name, Cost Value, Unit Balance
                    part_before = line[:date_idx].strip()
                    tokens_before = part_before.split()
                    
                    # Text after date contains: NAV, Market Value, Registrar
                    part_after = line[date_idx + len(date_str):].strip()
                    tokens_after = part_after.split()
                    
                    try:
                        # Extract Unit Balance (last token of part_before)
                        unit_balance = to_float(tokens_before[-1])
                        # Extract Cost Value (second to last token of part_before)
                        cost_val = to_float(tokens_before[-2])
                        # Reconstruct scheme name from tokens in between
                        start_idx = 2 if (tokens_before[1] == isin) else 1
                        scheme_tokens = tokens_before[start_idx:-2]
                        scheme_name = " ".join(scheme_tokens)
                    except Exception as e:
                        print(f"Warning parsing numeric values before date on line: '{line}'. Error: {e}")
                        unit_balance, cost_val, scheme_name = 0.0, 0.0, ""
                    
                    try:
                        # Extract NAV (first token of part_after)
                        nav = to_float(tokens_after[0])
                        # Extract Market Value (second token of part_after)
                        mkt_val = to_float(tokens_after[1])
                        # Extract Registrar (third token)
                        registrar = tokens_after[2] if len(tokens_after) > 2 else ""
                    except Exception as e:
                        print(f"Warning parsing numeric values after date on line: '{line}'. Error: {e}")
                        nav, mkt_val, registrar = 0.0, 0.0, ""
                    
                    pdf_data.append({
                        "Concat": concat_id,
                        "Folio No": folio,
                        "ISIN": isin,
                        "Scheme Name PDF": scheme_name,
                        "Cost Value": cost_val,
                        "Unit Balance": unit_balance,
                        "NAV Date": date_str,
                        "NAV": nav,
                        "Market Value": mkt_val,
                        "Registrar": registrar
                    })
    
    print(f"Extracted {len(pdf_data)} records from PDF.")
    return pd.DataFrame(pdf_data)

def parse_excel(excel_file):
    """
    Parses an uploaded Excel statement to extract Mutual Fund holdings.
    Performs dynamic column detection based on names.
    """
    print("Parsing Excel statement...")
    # Load workbook and search for content
    df = pd.read_excel(excel_file)
    df = df.dropna(how='all')
    
    col_map = {}
    for col in df.columns:
        c_low = str(col).lower()
        if 'isin' in c_low:
            col_map['ISIN'] = col
        elif 'folio' in c_low:
            col_map['Folio No'] = col
        elif 'cost' in c_low:
            col_map['Cost Value'] = col
        elif 'market' in c_low or 'current' in c_low or 'valuation' in c_low:
            col_map['Market Value'] = col
        elif 'unit' in c_low or 'balance' in c_low:
            col_map['Unit Balance'] = col
        elif 'nav' in c_low and 'date' not in c_low:
            col_map['NAV'] = col
        elif 'date' in c_low:
            col_map['NAV Date'] = col
        elif 'registrar' in c_low or 'rtam' in c_low:
            col_map['Registrar'] = col
            
    # Heuristics: if columns aren't found directly, search first few rows for header strings
    if 'ISIN' not in col_map or 'Folio No' not in col_map:
        for r_idx in range(min(5, len(df))):
            row_vals = df.iloc[r_idx].astype(str).str.lower().tolist()
            if any('isin' in val for val in row_vals) and any('folio' in val for val in row_vals):
                df.columns = df.iloc[r_idx]
                df = df.iloc[r_idx+1:]
                col_map = {}
                for col in df.columns:
                    c_low = str(col).lower()
                    if 'isin' in c_low:
                        col_map['ISIN'] = col
                    elif 'folio' in c_low:
                        col_map['Folio No'] = col
                    elif 'cost' in c_low:
                        col_map['Cost Value'] = col
                    elif 'market' in c_low or 'current' in c_low or 'valuation' in c_low:
                        col_map['Market Value'] = col
                    elif 'unit' in c_low or 'balance' in c_low:
                        col_map['Unit Balance'] = col
                    elif 'nav' in c_low and 'date' not in c_low:
                        col_map['NAV'] = col
                    elif 'date' in c_low:
                        col_map['NAV Date'] = col
                    elif 'registrar' in c_low or 'rtam' in c_low:
                        col_map['Registrar'] = col
                break
                
    records = []
    # If columns mapping still lacks ISIN/Folio, return empty df
    if 'ISIN' not in col_map or 'Folio No' not in col_map:
        print("Could not map columns dynamically for ISIN and Folio.")
        return pd.DataFrame()
        
    for _, row in df.iterrows():
        isin_val = str(row[col_map['ISIN']]).strip() if 'ISIN' in col_map else ""
        folio_val = str(row[col_map['Folio No']]).strip() if 'Folio No' in col_map else ""
        
        if not isin_val or isin_val == 'nan' or not folio_val or folio_val == 'nan':
            continue
            
        # Clean ISIN
        isin_match = re.search(r'(IN[A-Z0-9]{10})', isin_val.upper())
        if not isin_match:
            continue
        isin_clean = isin_match.group(1)
        
        # Clean Folio: take first whitespace-separated segment
        folio_clean = str(folio_val).split()[0]
        
        # Try numeric conversions
        def clean_num(val):
            try:
                return float(str(val).replace(",", "").strip())
            except:
                return 0.0
                
        cost_val = clean_num(row[col_map['Cost Value']]) if 'Cost Value' in col_map else 0.0
        mkt_val = clean_num(row[col_map['Market Value']]) if 'Market Value' in col_map else 0.0
        units = clean_num(row[col_map['Unit Balance']]) if 'Unit Balance' in col_map else 0.0
        nav = clean_num(row[col_map['NAV']]) if 'NAV' in col_map else 0.0
        
        date_str = str(row[col_map['NAV Date']]).strip() if 'NAV Date' in col_map else "17-Apr-2026"
        if date_str == "nan" or not date_str:
            date_str = "17-Apr-2026"
            
        reg = str(row[col_map['Registrar']]).strip() if 'Registrar' in col_map else ""
        if reg == "nan":
            reg = ""
            
        records.append({
            "Concat": folio_clean + isin_clean,
            "Folio No": folio_clean,
            "ISIN": isin_clean,
            "Cost Value": cost_val,
            "Unit Balance": units,
            "NAV Date": date_str,
            "NAV": nav,
            "Market Value": mkt_val,
            "Registrar": reg
        })
        
    print(f"Extracted {len(records)} records from Excel.")
    return pd.DataFrame(records)

def build_workbook(pdf_df, master_excel_path):
    """
    Creates an openpyxl Workbook object containing 'MF Details' and 'Final Summary' sheets
    using the master Excel sheet and the parsed statement dataframe.
    """
    print(f"Loading master file: {master_excel_path}")
    master_df = pd.read_excel(master_excel_path)
    
    # Clean the master dataframe
    master_df = master_df.dropna(subset=["Concat"])
    master_df.columns = [c.strip() for c in master_df.columns]
    master_df["Concat"] = master_df["Concat"].astype(str).str.strip()
    master_df["Investor"] = master_df["Investor"].astype(str).str.strip()
    master_df["Scheme Name"] = master_df["Scheme Name"].astype(str).str.strip()
    master_df["Sector"] = master_df["Sector"].astype(str).str.strip()
    
    # Map PDF records by Concat ID for quick lookup
    # To support different formatting of folio numbers (with/without check-digits and slashes),
    # we map each PDF record to both its raw Concat ID and its normalized base Concat ID.
    # Convert all keys to uppercase to ensure case-insensitive matching.
    pdf_lookup = {}
    for _, row in pdf_df.iterrows():
        raw_concat = str(row["Concat"]).strip().upper()
        pdf_lookup[raw_concat] = row
        
        # Extract base folio (without slash) and construct a normalized base Concat ID
        folio_str = str(row.get("Folio No", "")).strip()
        isin_str = str(row.get("ISIN", "")).strip().upper()
        base_folio = folio_str.split('/')[0].strip()
        normalized_concat = (base_folio + isin_str).upper()
        pdf_lookup[normalized_concat] = row
    
    # Group master_df by Investor, preserving order
    investors = []
    for inv in master_df["Investor"]:
        if inv not in investors:
            investors.append(inv)
            
    wb = openpyxl.Workbook()
    default_sheet = wb.active
    wb.remove(default_sheet)
    
    # Styles
    font_header = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    fill_header = PatternFill(start_color="1D3557", end_color="1D3557", fill_type="solid")
    align_center = Alignment(horizontal="center", vertical="center")
    align_left = Alignment(horizontal="left", vertical="center")
    align_right = Alignment(horizontal="right", vertical="center")
    
    thin_side = Side(border_style="thin", color="D3D3D3")
    border_all = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    
    # ------------------
    # Sheet 1: MF Details
    # ------------------
    ws_details = wb.create_sheet(title="MF Details")
    headers_details = [
        "Scheme Name", "PAN", "Sector", "NAV Date", "Concat", 
        "Cost Value", "Market Value", "Unit Balance", "NAV", "Registrar",
        "", "", "", "", "Investor"
    ]
    ws_details.append(headers_details)
    
    # Style the headers
    for col_idx in range(1, len(headers_details) + 1):
        cell = ws_details.cell(row=1, column=col_idx)
        cell.font = font_header
        cell.fill = fill_header
        cell.alignment = align_center if col_idx not in [1, 15] else align_left

    current_row = 2
    subtotal_rows_details = []
    
    for investor in investors:
        df_inv = master_df[master_df["Investor"] == investor]
        
        # Add Section Header Row for Investor
        ws_details.merge_cells(start_row=current_row, start_column=1, end_row=current_row, end_column=15)
        sec_cell = ws_details.cell(row=current_row, column=1, value=f"{investor.upper()} - PORTFOLIO HOLDINGS")
        sec_cell.font = Font(name="Calibri", size=11, bold=True, color="1D3557")
        sec_cell.alignment = align_left
        
        for col_idx in range(1, 16):
            c = ws_details.cell(row=current_row, column=col_idx)
            c.border = border_all
            c.fill = PatternFill(start_color="F0F4F8", end_color="F0F4F8", fill_type="solid")
            
        ws_details.row_dimensions[current_row].height = 24
        current_row += 1
        
        first_scheme_row = current_row
        for _, row in df_inv.iterrows():
            concat_id = str(row["Concat"]).strip().upper()
            matched_pdf = pdf_lookup.get(concat_id)
            
            ws_details.cell(row=current_row, column=1, value=row["Scheme Name"]).alignment = align_left
            ws_details.cell(row=current_row, column=2, value=row["PAN"] if pd.notna(row["PAN"]) else "").alignment = align_center
            ws_details.cell(row=current_row, column=3, value=row["Sector"]).alignment = align_center
            ws_details.cell(row=current_row, column=4, value=matched_pdf["NAV Date"] if matched_pdf is not None else "").alignment = align_center
            ws_details.cell(row=current_row, column=5, value=row["Concat"]).alignment = align_center
            
            cell_cost = ws_details.cell(row=current_row, column=6, value=matched_pdf["Cost Value"] if matched_pdf is not None else 0.0)
            cell_cost.number_format = '#,##0.00'
            cell_cost.alignment = align_right
            
            cell_mkt = ws_details.cell(row=current_row, column=7, value=matched_pdf["Market Value"] if matched_pdf is not None else 0.0)
            cell_mkt.number_format = '#,##0.00'
            cell_mkt.alignment = align_right
            
            cell_units = ws_details.cell(row=current_row, column=8, value=matched_pdf["Unit Balance"] if matched_pdf is not None else 0.0)
            cell_units.number_format = '#,##0.000'
            cell_units.alignment = align_right
            
            cell_nav = ws_details.cell(row=current_row, column=9, value=matched_pdf["NAV"] if matched_pdf is not None else 0.0)
            cell_nav.number_format = '#,##0.0000'
            cell_nav.alignment = align_right
            
            ws_details.cell(row=current_row, column=10, value=matched_pdf["Registrar"] if matched_pdf is not None else "").alignment = align_center
            
            for c in range(11, 15):
                ws_details.cell(row=current_row, column=c, value="")
                
            ws_details.cell(row=current_row, column=15, value=row["Investor"]).alignment = align_left
            
            for c in range(1, 16):
                ws_details.cell(row=current_row, column=c).border = border_all
                
            ws_details.row_dimensions[current_row].height = 20
            current_row += 1
            
        last_scheme_row = current_row - 1
        
        # Add Subtotal Row
        ws_details.merge_cells(start_row=current_row, start_column=1, end_row=current_row, end_column=5)
        sub_title_cell = ws_details.cell(row=current_row, column=1, value=f"Total - {investor}")
        sub_title_cell.font = Font(name="Calibri", size=11, bold=True, color="1D3557")
        sub_title_cell.alignment = align_left
        
        cell_sub_cost = ws_details.cell(row=current_row, column=6, value=f"=SUM(F{first_scheme_row}:F{last_scheme_row})")
        cell_sub_cost.number_format = '#,##0.00'
        cell_sub_cost.font = Font(name="Calibri", size=11, bold=True, color="1D3557")
        cell_sub_cost.alignment = align_right
        
        cell_sub_mkt = ws_details.cell(row=current_row, column=7, value=f"=SUM(G{first_scheme_row}:G{last_scheme_row})")
        cell_sub_mkt.number_format = '#,##0.00'
        cell_sub_mkt.font = Font(name="Calibri", size=11, bold=True, color="1D3557")
        cell_sub_mkt.alignment = align_right
        
        cell_sub_units = ws_details.cell(row=current_row, column=8, value=f"=SUM(H{first_scheme_row}:H{last_scheme_row})")
        cell_sub_units.number_format = '#,##0.000'
        cell_sub_units.font = Font(name="Calibri", size=11, bold=True, color="1D3557")
        cell_sub_units.alignment = align_right
        
        for c in range(9, 15):
            ws_details.cell(row=current_row, column=c, value="")
            
        ws_details.cell(row=current_row, column=15, value=investor).alignment = align_left
        ws_details.cell(row=current_row, column=15).font = Font(name="Calibri", size=11, bold=True, color="1D3557")
        
        # Style the Subtotal Row
        fill_sub = PatternFill(start_color="E8F0FE", end_color="E8F0FE", fill_type="solid")
        border_sub = Border(left=thin_side, right=thin_side, top=Side(border_style="thin", color="1D3557"), bottom=Side(border_style="thin", color="1D3557"))
        for col_idx in range(1, 16):
            cell_sub = ws_details.cell(row=current_row, column=col_idx)
            cell_sub.fill = fill_sub
            cell_sub.border = border_sub
            
        subtotal_rows_details.append(current_row)
        ws_details.row_dimensions[current_row].height = 22
        current_row += 1
        
        # Spacer Row
        for col_idx in range(1, 16):
            ws_details.cell(row=current_row, column=col_idx, value="")
        ws_details.row_dimensions[current_row].height = 15
        current_row += 1
        
    # Grand Total Row
    ws_details.merge_cells(start_row=current_row, start_column=1, end_row=current_row, end_column=5)
    grand_title_cell = ws_details.cell(row=current_row, column=1, value="Grand Total")
    grand_title_cell.font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    grand_title_cell.alignment = align_left
    
    cost_sum_formula = f"={'+'.join(f'F{r}' for r in subtotal_rows_details)}" if subtotal_rows_details else "=0"
    cell_grand_cost = ws_details.cell(row=current_row, column=6, value=cost_sum_formula)
    cell_grand_cost.number_format = '#,##0.00'
    cell_grand_cost.font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    cell_grand_cost.alignment = align_right
    
    mkt_sum_formula = f"={'+'.join(f'G{r}' for r in subtotal_rows_details)}" if subtotal_rows_details else "=0"
    cell_grand_mkt = ws_details.cell(row=current_row, column=7, value=mkt_sum_formula)
    cell_grand_mkt.number_format = '#,##0.00'
    cell_grand_mkt.font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    cell_grand_mkt.alignment = align_right
    
    units_sum_formula = f"={'+'.join(f'H{r}' for r in subtotal_rows_details)}" if subtotal_rows_details else "=0"
    cell_grand_units = ws_details.cell(row=current_row, column=8, value=units_sum_formula)
    cell_grand_units.number_format = '#,##0.000'
    cell_grand_units.font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    cell_grand_units.alignment = align_right
    
    for c in range(9, 16):
        ws_details.cell(row=current_row, column=c, value="")
        
    fill_grand = PatternFill(start_color="1D3557", end_color="1D3557", fill_type="solid")
    border_grand = Border(left=thin_side, right=thin_side, top=thin_side, bottom=Side(border_style="double", color="FFFFFF"))
    for col_idx in range(1, 16):
        cell_grand = ws_details.cell(row=current_row, column=col_idx)
        cell_grand.fill = fill_grand
        cell_grand.border = border_grand
        
    ws_details.row_dimensions[current_row].height = 24
    ws_details.views.sheetView[0].showGridLines = True
    
    # ------------------
    # Sheet 2: Final Summary
    # ------------------
    ws_summary = wb.create_sheet(title="Final Summary")
    ws_summary.merge_cells("A1:H1")
    title_cell = ws_summary["A1"]
    title_cell.value = "MUTUAL FUND PORTFOLIO SUMMARY"
    title_cell.font = Font(name="Calibri", size=16, bold=True, color="FFFFFF")
    title_cell.fill = PatternFill(start_color="457B9D", end_color="457B9D", fill_type="solid")
    title_cell.alignment = Alignment(horizontal="center", vertical="center")
    ws_summary.row_dimensions[1].height = 40
    
    ws_summary.merge_cells("A2:H2")
    sub_cell = ws_summary["A2"]
    sub_cell.value = "Calculated using live SUMIFS formulas linked to detailed transaction records"
    sub_cell.font = Font(name="Calibri", size=10, italic=True, color="333333")
    sub_cell.alignment = Alignment(horizontal="center", vertical="center")
    ws_summary.row_dimensions[2].height = 20
    
    headers_summary = [
        "Investor", "Unique ID (Concat)", "Scheme Name", "Sector",
        "Cost Value (INR)", "Market Value (INR)", "Gain / Loss", "ROI (%)"
    ]
    for col_idx, h_text in enumerate(headers_summary, start=1):
        cell = ws_summary.cell(row=3, column=col_idx, value=h_text)
        cell.font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        cell.fill = PatternFill(start_color="1D3557", end_color="1D3557", fill_type="solid")
        cell.alignment = align_center if col_idx not in [1, 3] else align_left
        cell.border = border_all
    ws_summary.row_dimensions[3].height = 25
    
    current_row = 4
    subtotal_rows_summary = []
    
    for investor in investors:
        df_inv = master_df[master_df["Investor"] == investor]
        
        # Add Section Header Row for Investor Summary
        ws_summary.merge_cells(start_row=current_row, start_column=1, end_row=current_row, end_column=8)
        sec_cell = ws_summary.cell(row=current_row, column=1, value=f"{investor.upper()} - PORTFOLIO SUMMARY")
        sec_cell.font = Font(name="Calibri", size=11, bold=True, color="1D3557")
        sec_cell.alignment = align_left
        
        for col_idx in range(1, 9):
            c = ws_summary.cell(row=current_row, column=col_idx)
            c.border = border_all
            c.fill = PatternFill(start_color="F0F4F8", end_color="F0F4F8", fill_type="solid")
            
        ws_summary.row_dimensions[current_row].height = 24
        current_row += 1
        
        first_scheme_row = current_row
        for _, row in df_inv.iterrows():
            ws_summary.cell(row=current_row, column=1, value=row["Investor"]).alignment = align_left
            ws_summary.cell(row=current_row, column=2, value=row["Concat"]).alignment = align_center
            ws_summary.cell(row=current_row, column=3, value=row["Scheme Name"]).alignment = align_left
            ws_summary.cell(row=current_row, column=4, value=row["Sector"]).alignment = align_center
            
            # SUMIFS formulas
            cost_formula = f"=SUMIFS('MF Details'!$F:$F,'MF Details'!$E:$E,'Final Summary'!B{current_row},'MF Details'!$O:$O,'Final Summary'!A{current_row})"
            cell_cost = ws_summary.cell(row=current_row, column=5, value=cost_formula)
            cell_cost.number_format = '#,##0.00'
            cell_cost.alignment = align_right
            
            mkt_formula = f"=SUMIFS('MF Details'!$G:$G,'MF Details'!$E:$E,'Final Summary'!B{current_row},'MF Details'!$O:$O,'Final Summary'!A{current_row})"
            cell_mkt = ws_summary.cell(row=current_row, column=6, value=mkt_formula)
            cell_mkt.number_format = '#,##0.00'
            cell_mkt.alignment = align_right
            
            gain_formula = f"=F{current_row}-E{current_row}"
            cell_gain = ws_summary.cell(row=current_row, column=7, value=gain_formula)
            cell_gain.number_format = '#,##0.00'
            cell_gain.alignment = align_right
            
            roi_formula = f"=IF(E{current_row}=0,0,(F{current_row}-E{current_row})/E{current_row})"
            cell_roi = ws_summary.cell(row=current_row, column=8, value=roi_formula)
            cell_roi.number_format = '0.00%'
            cell_roi.alignment = align_right
            
            for col_idx in range(1, 9):
                ws_summary.cell(row=current_row, column=col_idx).border = border_all
                
            ws_summary.row_dimensions[current_row].height = 20
            current_row += 1
            
        last_scheme_row = current_row - 1
        
        # Add Subtotal Row
        ws_summary.merge_cells(start_row=current_row, start_column=1, end_row=current_row, end_column=4)
        sub_title_cell = ws_summary.cell(row=current_row, column=1, value=f"Total - {investor}")
        sub_title_cell.font = Font(name="Calibri", size=11, bold=True, color="1D3557")
        sub_title_cell.alignment = align_left
        
        cell_sub_cost = ws_summary.cell(row=current_row, column=5, value=f"=SUM(E{first_scheme_row}:E{last_scheme_row})")
        cell_sub_cost.number_format = '#,##0.00'
        cell_sub_cost.font = Font(name="Calibri", size=11, bold=True, color="1D3557")
        cell_sub_cost.alignment = align_right
        
        cell_sub_mkt = ws_summary.cell(row=current_row, column=6, value=f"=SUM(F{first_scheme_row}:F{last_scheme_row})")
        cell_sub_mkt.number_format = '#,##0.00'
        cell_sub_mkt.font = Font(name="Calibri", size=11, bold=True, color="1D3557")
        cell_sub_mkt.alignment = align_right
        
        cell_sub_gain = ws_summary.cell(row=current_row, column=7, value=f"=F{current_row}-E{current_row}")
        cell_sub_gain.number_format = '#,##0.00'
        cell_sub_gain.font = Font(name="Calibri", size=11, bold=True, color="1D3557")
        cell_sub_gain.alignment = align_right
        
        cell_sub_roi = ws_summary.cell(row=current_row, column=8, value=f"=IF(E{current_row}=0,0,(F{current_row}-E{current_row})/E{current_row})")
        cell_sub_roi.number_format = '0.00%'
        cell_sub_roi.font = Font(name="Calibri", size=11, bold=True, color="1D3557")
        cell_sub_roi.alignment = align_right
        
        fill_sub = PatternFill(start_color="E8F0FE", end_color="E8F0FE", fill_type="solid")
        border_sub = Border(left=thin_side, right=thin_side, top=Side(border_style="thin", color="1D3557"), bottom=Side(border_style="thin", color="1D3557"))
        for col_idx in range(1, 9):
            cell_sub = ws_summary.cell(row=current_row, column=col_idx)
            cell_sub.fill = fill_sub
            cell_sub.border = border_sub
            
        subtotal_rows_summary.append(current_row)
        ws_summary.row_dimensions[current_row].height = 22
        current_row += 1
        
        # Spacer Row
        for col_idx in range(1, 9):
            ws_summary.cell(row=current_row, column=col_idx, value="")
        ws_summary.row_dimensions[current_row].height = 15
        current_row += 1
        
    # Grand Total Row
    total_row = current_row
    ws_summary.merge_cells(start_row=total_row, start_column=1, end_row=total_row, end_column=4)
    grand_title_cell = ws_summary.cell(row=total_row, column=1, value="Grand Total")
    grand_title_cell.font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    grand_title_cell.alignment = align_left
    
    cost_sum_formula = f"={'+'.join(f'E{r}' for r in subtotal_rows_summary)}" if subtotal_rows_summary else "=0"
    cell_grand_cost = ws_summary.cell(row=total_row, column=5, value=cost_sum_formula)
    cell_grand_cost.number_format = '#,##0.00'
    cell_grand_cost.font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    cell_grand_cost.alignment = align_right
    
    mkt_sum_formula = f"={'+'.join(f'F{r}' for r in subtotal_rows_summary)}" if subtotal_rows_summary else "=0"
    cell_grand_mkt = ws_summary.cell(row=total_row, column=6, value=mkt_sum_formula)
    cell_grand_mkt.number_format = '#,##0.00'
    cell_grand_mkt.font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    cell_grand_mkt.alignment = align_right
    
    cell_grand_gain = ws_summary.cell(row=total_row, column=7, value=f"=F{total_row}-E{total_row}")
    cell_grand_gain.number_format = '#,##0.00'
    cell_grand_gain.font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    cell_grand_gain.alignment = align_right
    
    cell_grand_roi = ws_summary.cell(row=total_row, column=8, value=f"=IF(E{total_row}=0,0,(F{total_row}-E{total_row})/E{total_row})")
    cell_grand_roi.number_format = '0.00%'
    cell_grand_roi.font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    cell_grand_roi.alignment = align_right
    
    fill_grand = PatternFill(start_color="1D3557", end_color="1D3557", fill_type="solid")
    border_grand = Border(left=thin_side, right=thin_side, top=thin_side, bottom=Side(border_style="double", color="FFFFFF"))
    for col_idx in range(1, 9):
        cell_grand = ws_summary.cell(row=total_row, column=col_idx)
        cell_grand.fill = fill_grand
        cell_grand.border = border_grand
        
    ws_summary.row_dimensions[total_row].height = 25
    ws_summary.views.sheetView[0].showGridLines = True
    
    for ws in [ws_details, ws_summary]:
        for col in ws.columns:
            max_len = 0
            col_letter = get_column_letter(col[0].column)
            for cell in col:
                val = cell.value
                if val:
                    if ws.title == "Final Summary" and cell.coordinate in ["A1", "A2"]:
                        continue
                    max_len = max(max_len, len(str(val)))
            ws.column_dimensions[col_letter].width = max(max_len + 3, 12)
            
    return wb

def generate_excel(pdf_df, master_excel_path, output_excel_path):
    """
    Stand-alone script runner function: Generates openpyxl workbook and saves it to disk.
    """
    wb = build_workbook(pdf_df, master_excel_path)
    print(f"Saving workbook to: {output_excel_path}")
    wb.save(output_excel_path)
    print("Excel saved to disk successfully.")

def process_and_generate_bytes_from_df(pdf_df, master_excel_path):
    """
    Given a consolidated parsed DataFrame of holdings, merges it with the master Excel file
    and returns: (detailed_dataframe, workbook_bytes). Saves update to disk.
    """
    wb = build_workbook(pdf_df, master_excel_path)
    
    # Also save to disk so D:\Yash-AI\IRR\final_portfolio_summary.xlsx is kept updated locally!
    try:
        wb.save("final_portfolio_summary.xlsx")
        print("Updated final_portfolio_summary.xlsx on disk.")
    except Exception as e:
        print(f"Warning: could not save to disk (it might be open elsewhere): {e}")
        
    buffer = io.BytesIO()
    wb.save(buffer)
    buffer.seek(0)
    
    # Build details DataFrame
    df_master = pd.read_excel(master_excel_path)
    df_master = df_master.dropna(subset=["Concat"])
    df_master.columns = [c.strip() for c in df_master.columns]
    df_master["Concat"] = df_master["Concat"].astype(str).str.strip()
    df_master["Investor"] = df_master["Investor"].astype(str).str.strip()
    df_master["Scheme Name"] = df_master["Scheme Name"].astype(str).str.strip()
    df_master["Sector"] = df_master["Sector"].astype(str).str.strip()
    
    # Map PDF records to both raw and normalized base Concat IDs
    # Convert all keys to uppercase to ensure case-insensitive matching.
    pdf_lookup = {}
    for _, row in pdf_df.iterrows():
        raw_concat = str(row["Concat"]).strip().upper()
        pdf_lookup[raw_concat] = row
        
        folio_str = str(row.get("Folio No", "")).strip()
        isin_str = str(row.get("ISIN", "")).strip().upper()
        base_folio = folio_str.split('/')[0].strip()
        normalized_concat = (base_folio + isin_str).upper()
        pdf_lookup[normalized_concat] = row
    
    details_list = []
    for _, row in df_master.iterrows():
        concat_id = str(row["Concat"]).strip().upper()
        matched = pdf_lookup.get(concat_id)
        details_list.append({
            "Scheme Name": row["Scheme Name"],
            "PAN": row["PAN"] if pd.notna(row["PAN"]) else "",
            "Sector": row["Sector"],
            "NAV Date": matched["NAV Date"] if matched is not None else "",
            "Concat": concat_id,
            "Cost Value": matched["Cost Value"] if matched is not None else 0.0,
            "Market Value": matched["Market Value"] if matched is not None else 0.0,
            "Unit Balance": matched["Unit Balance"] if matched is not None else 0.0,
            "NAV": matched["NAV"] if matched is not None else 0.0,
            "Registrar": matched["Registrar"] if matched is not None else "",
            "Investor": row["Investor"]
        })
        
    df_details = pd.DataFrame(details_list)
    return df_details, buffer.getvalue()

def process_and_generate_bytes(file_object, file_type, master_excel_path):
    """
    Processes an uploaded statement (PDF or Excel) against the master Excel file
    and returns: (detailed_dataframe, workbook_bytes).
    This function operates fully in memory.
    """
    if file_type.lower() == 'pdf':
        pdf_df = parse_pdf(file_object)
    elif file_type.lower() in ['xlsx', 'xls']:
        pdf_df = parse_excel(file_object)
    else:
        raise ValueError("Unsupported file type. Must be PDF or Excel.")
        
    return process_and_generate_bytes_from_df(pdf_df, master_excel_path)

if __name__ == "__main__":
    pdf_path = "Ami17_april.pdf"
    master_path = "Book3.xlsx"
    output_path = "final_portfolio_summary.xlsx"
    
    pdf_df = parse_pdf(pdf_path)
    generate_excel(pdf_df, master_path, output_path)
