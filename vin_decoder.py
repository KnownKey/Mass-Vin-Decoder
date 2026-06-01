import requests
import sys
import re
import argparse
import pandas as pd
from datetime import datetime
from pathlib import Path
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

def parse_vins(input_str):
    """
    Parses a string of VINs separated by newlines, commas, or spaces.
    """
    # Replace common separators with a single space, then split
    vins = re.split(r'[\n,\s]+', input_str.strip())
    # Filter out empty strings
    vins = [vin.upper() for vin in vins if vin]
    return vins

def decode_vins_batch(vins):
    """
    Calls the NHTSA DecodeVINValuesBatch API.
    """
    url = "https://vpic.nhtsa.dot.gov/api/vehicles/DecodeVINValuesBatch/"
    
    # The API expects a semicolon-separated string of VINs
    data_string = ";".join(vins)
    
    payload = {
        "DATA": data_string,
        "format": "json"
    }
    
    try:
        response = requests.post(url, data=payload, timeout=15)
        response.raise_for_status()
        return response.json()
    except requests.exceptions.RequestException as e:
        print(f"Error connecting to NHTSA API: {e}")
        return None

def get_column_letter(col_num):
    letter = ""
    while col_num > 0:
        col_num -= 1
        letter = chr(65 + (col_num % 26)) + letter
        col_num //= 26
    return letter

def export_to_excel(results, output_path):
    """
    Exports NHTSA API results to an Excel file with specific formatting.
    """
    if not results or "Results" not in results:
        print("No results to export.")
        return

    # Define columns to extract
    columns = [
        ("VIN", "VIN"),
        ("Year", "ModelYear"),
        ("Make", "Make"),
        ("Model", "Model"),
        ("Body Class", "BodyClass"),
        ("Trim", "Trim")
    ]

    # Convert results to a list of dictionaries
    data = []
    for res in results["Results"]:
        row = {}
        for label, key in columns:
            row[label] = res.get(key, "N/A")
        data.append(row)

    df = pd.DataFrame(data)
    generated_at = datetime.now()
    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        sheet_name = "VIN Decode Results"
        # We start writing data from row 3 (1-indexed for Excel, but pandas uses 0-indexed startrow)
        # So startrow=2 means row 3.
        df.to_excel(writer, sheet_name=sheet_name, index=False, startrow=2)
        
        ws = writer.sheets[sheet_name]
        
        # Styles
        header_font = Font(bold=True, size=11)
        header_fill = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")
        header_alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        center_alignment = Alignment(horizontal="center", vertical="center")
        border = Border(
            left=Side(style="thin"),
            right=Side(style="thin"),
            top=Side(style="thin"),
            bottom=Side(style="thin"),
        )
        italic_small_font = Font(italic=True, size=9)

        # Metadata rows 1 and 2
        ws["A1"] = (
            f"VIN Decode data from NHTSA vPIC API (https://vpic.nhtsa.dot.gov/api/); "
            f"file generated {generated_at.strftime('%B %d, %Y')}."
        )
        ws["A1"].font = italic_small_font
        ws["A2"] = "Values are returned directly from the NHTSA API; no model calculations are applied."
        ws["A2"].font = italic_small_font

        # Format Header Row (Row 3)
        for col_num, col_name in enumerate(df.columns, 1):
            cell = ws.cell(row=3, column=col_num)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = header_alignment
            cell.border = border

        # Format Data Rows
        for row_num in range(4, len(df) + 4):
            for col_num in range(1, len(df.columns) + 1):
                cell = ws.cell(row=row_num, column=col_num)
                cell.border = border
                cell.alignment = center_alignment

        # Set column widths
        ws.column_dimensions["A"].width = 20  # VIN
        ws.column_dimensions["B"].width = 10  # Year
        ws.column_dimensions["C"].width = 15  # Make
        ws.column_dimensions["D"].width = 20  # Model
        ws.column_dimensions["E"].width = 25  # Body Class
        ws.column_dimensions["F"].width = 15  # Trim
        
        ws.row_dimensions[3].height = 25

    print(f"Results exported to {output_path}")

def display_results(results):
    """
    Prints the results in a formatted table.
    """
    if not results or "Results" not in results:
        print("No results found.")
        return

    # Define columns to display
    columns = [
        ("VIN", "VIN"),
        ("Year", "ModelYear"),
        ("Make", "Make"),
        ("Model", "Model"),
        ("Body Class", "BodyClass"),
        ("Trim", "Trim")
    ]

    # Calculate column widths
    header = [col[0] for col in columns]
    rows = []
    
    for res in results["Results"]:
        row = []
        for _, key in columns:
            val = res.get(key, "N/A")
            row.append(str(val) if val is not None else "N/A")
        rows.append(row)

    if not rows:
        print("No data rows found.")
        return

    # Simple table formatting
    widths = [len(h) for h in header]
    for row in rows:
        for i, val in enumerate(row):
            widths[i] = max(widths[i], len(val))

    # Print Header
    fmt = " | ".join([f"{{:<{w}}}" for w in widths])
    print("\n" + fmt.format(*header))
    print("-" * (sum(widths) + 3 * (len(widths) - 1)))

    # Print Rows
    for row in rows:
        print(fmt.format(*row))
    print()

def main():
    parser = argparse.ArgumentParser(description="Mass VIN Decoder (NHTSA API)")
    parser.add_argument("-o", "--output", help="Excel output path. Defaults to VIN_Decoded_YYYYMMDD.xlsx")
    args = parser.parse_args()

    print("=== Mass VIN Decoder (NHTSA API) ===")
    print("Paste your VINs below (separated by spaces, commas, or newlines).")
    print("Press Enter and then Ctrl+D (or Ctrl+Z on Windows) to start decoding.\n")

    try:
        user_input = sys.stdin.read()
    except EOFError:
        user_input = ""

    if not user_input.strip():
        print("No VINs provided. Exiting.")
        return

    vins = parse_vins(user_input)
    
    if not vins:
        print("No valid VINs found.")
        return

    if len(vins) > 50:
        print(f"Note: API supports 50 VINs per request. Only the first 50 will be processed.")
        vins = vins[:50]

    print(f"Decoding {len(vins)} VIN(s)...")
    results = decode_vins_batch(vins)
    
    if results:
        display_results(results)
        
        # Determine output path
        if args.output:
            output_path = args.output
        else:
            date_stamp = datetime.now().strftime("%Y%m%d")
            output_path = f"VIN_Decoded_{date_stamp}.xlsx"
        
        export_to_excel(results, output_path)

if __name__ == "__main__":
    main()
