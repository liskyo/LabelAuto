import openpyxl
import os

def read_excel_data(file_path):
    """
    Reads data from the specified Excel file and returns a dictionary 
    organized by Tab name (Label Type).
    """
    if not os.path.exists(file_path):
        raise FileNotFoundError(f"Excel file not found: {file_path}")

    try:
        wb = openpyxl.load_workbook(file_path, data_only=True)
        # Assuming data is in the first sheet, or specific sheet? 
        # User didn't specify sheet name, usually it's the active one.
        sheet = wb.active
        
        # Helper to get value
        def get_val(cell_ref):
            val = sheet[cell_ref].value
            return str(val) if val is not None else ""

        # Logic for "TO" field: strip < and >
        # New Feature: If contains Chinese characters, return empty string
        def get_to_val(cell_ref):
            val = get_val(cell_ref)
            
            # Check for Chinese characters
            for char in val:
                if '\u4e00' <= char <= '\u9fff':
                    return ""
            
            return val.replace("<", "").replace(">", "")

        data = {
            "tab1": { # 嘜頭貼紙
                "Header": get_val("D2"),
                "Header2": get_val("D3"),
                "SO": get_val("D4"),
                "PO": get_val("D6"),
                "PN": get_val("D8"),
                "ModelName": get_val("D10"),
                "SN": get_val("D12"),
                "CartonNo": get_val("D14"),
                "QTY": get_val("D16"),
                "TO": get_to_val("D2")
            },
            "tab2": { # 產品貼紙
                "ModelName": get_val("D22"),
                "SKU": get_val("D10"),
                "EAN": get_val("D26"),
                "GPN": get_val("D8"),
                "QTY": get_val("D30")
            },
            "tab3": { # PSU貼紙
                "AC": get_val("D34"),
                "DC1": get_val("D36"),
                "DC2": get_val("E36"),
                "ModelName": get_val("D22"),
                "SKU": get_val("D10"),
                "PN": get_val("D8")
            },
            "tab4": { # 小貼紙
                "EAN": get_val("D26"),
                "SN": get_val("D12")
            }
        }
        
        wb.close()
        return data

    except Exception as e:
        raise Exception(f"Error reading Excel file: {str(e)}")
