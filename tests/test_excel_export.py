import os
import pandas as pd
from openpyxl import load_workbook
from vin_decoder import export_to_excel

def test_export_to_excel():
    # Mock NHTSA API results based on VIN 5YFP4MCE9PP154515
    mock_results = {
        "Results": [
            {
                "VIN": "5YFP4MCE9PP154515",
                "ModelYear": "2023",
                "Make": "TOYOTA",
                "Model": "Corolla",
                "BodyClass": "Sedan/Saloon",
                "Trim": "SE"
            }
        ]
    }
    output_path = "test_output.xlsx"
    
    try:
        # Run export
        export_to_excel(mock_results, output_path)
        
        # Verify file exists
        assert os.path.exists(output_path), "Excel file was not created"
        
        # Verify content with pandas
        df = pd.read_excel(output_path, skiprows=2)
        assert df.iloc[0]["VIN"] == "5YFP4MCE9PP154515"
        assert df.iloc[0]["Year"] == 2023
        
        # Verify formatting with openpyxl
        wb = load_workbook(output_path)
        ws = wb.active
        
        # Row 1 Metadata
        assert "VIN Decode data from NHTSA" in ws["A1"].value
        assert ws["A1"].font.italic is True
        
        # Row 3 Headers
        header_cell = ws["A3"]
        assert header_cell.font.bold is True
        assert header_cell.fill.start_color.index == "00F2F2F2" or header_cell.fill.start_color.rgb == "00F2F2F2"
        assert header_cell.border.left.style == "thin"
        
        # Row 4 Data
        data_cell = ws["A4"]
        assert data_cell.border.left.style == "thin"
        assert data_cell.alignment.horizontal == "center"
        
        print("Excel export verification PASSED")
        
    finally:
        if os.path.exists(output_path):
            os.remove(output_path)

if __name__ == "__main__":
    test_export_to_excel()
