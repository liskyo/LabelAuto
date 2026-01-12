import os
import shutil
import time

# Try to import pywin32
try:
    import win32com.client
except ImportError:
    win32com = None

class BartenderConnector:
    def __init__(self):
        self.bt_app = None
        self.is_connected = False

    def connect(self):
        if win32com is None:
            print("Warning: pywin32 not installed. BarTender automation will not work.")
            return False
            
        try:
            # Try to attach to existing instance or create new
            try:
                self.bt_app = win32com.client.GetActiveObject("BarTender.Application")
            except Exception:
                self.bt_app = win32com.client.Dispatch("BarTender.Application")
            
            if self.bt_app:
                self.bt_app.Visible = True # Optional: make it visible to user
                self.is_connected = True
                return True
        except Exception as e:
            print(f"Failed to connect to BarTender: {e}")
            return False
        return False

    def generate_label(self, template_path, data_dict, output_path):
        """
        Safely generates the label by COPYING the template first, 
        then modifying the copy. This prevents any damage to the original template.
        """
        # 1. Check template existence
        if not os.path.exists(template_path):
            return False, f"Template not found: {template_path}"

        # 2. Simulation Mode check
        if not self.is_connected:
            if not self.connect():
                print(f"[SIMULATION] Copying {template_path} to {output_path}")
                print(f"[SIMULATION] Setting Data: {data_dict}")
                try:
                    shutil.copy2(template_path, output_path)
                    return True, "Simulation Success (File Copied, No Data Set)"
                except Exception as e:
                    return False, f"Simulation Copy Failed: {e}"

        try:
            # 3. CRITICAL FIX: Copy template to output_path FIRST
            shutil.copy2(template_path, output_path)
            
            # 4. Open the *OUTPUT* file (the copy)
            bt_format = self.bt_app.Formats.Open(output_path, False, "")
            if not bt_format:
                return False, "Failed to open the copied label file."

            # Debug: List all available NamedSubStrings in the format
            # (Snippet removed for brevity in preview, but logic is same)
            
            # Helper to set data
            self._set_data_to_format(bt_format, data_dict)

            # 6. Save the *Copy*
            bt_format.Save()
            
            # 7. Close
            bt_format.Close(1) # 1 = btSaveChanges
            
            return True, f"Successfully created {os.path.basename(output_path)}"

        except Exception as e:
            error_msg = f"BarTender Error: {str(e)}"
            return False, error_msg

    def get_preview_image(self, template_path, data_dict, output_image_path):
        """
        Generates a preview image of the label with the given data.
        Returns (Success, ErrorMsg)
        """
        if not self.is_connected:
            if not self.connect():
                 return False, "BarTender not available for preview."

        temp_copy_path = output_image_path + ".temp.btw"
        try:
            # 1. Copy Template securely
            shutil.copy2(template_path, temp_copy_path)
            
            # 2. Open Copy
            bt_format = self.bt_app.Formats.Open(temp_copy_path, False, "")
            if not bt_format:
                 return False, "Failed to open template for preview."

            # 3. Set Data
            self._set_data_to_format(bt_format, data_dict)
            
            # 4. Export Image
            # ExportToFile(FileName, FileType, ColorDepth, Resolution, Overwrite)
            # FileType: 1 = jpg, 2 = bmp, 3 = png (Check BT docs, usually string works in newer versions or constants)
            # Try passing string "jpg" first if supported, or use Constants.
            # btColors24Bit = 24
            # Resolution = 300 (DPI)
            # Note: ExportToFile signature varies by version. 
            # Safer: ExportPrintPreviewToFile(FileName) generates a preview image.
            
            # Method 1: ExportToFile
            # bt_format.ExportToFile(output_image_path, "JPG", 0, 300, 150000) 
            
            # Method 2: Export to clipboard then save? No.
            
            # Let's try standard ExportToFile with constant for JPG
            # Assuming widely supported.
            try:
                # FIX: Increase DPI from 100 to 300 for clearer, larger preview of small labels
                bt_format.ExportToFile(output_image_path, "JPG", 0, 300, 0) # 0=Colors, 300=DPI, 0=Overwrite
            except Exception:
                # Fallback to ExportPrintPreviewToFile if available
                bt_format.ExportPrintPreviewToFile(output_image_path)

            bt_format.Close(0) # Do not save changes to the temp file
            
            # Cleanup temp file
            if os.path.exists(temp_copy_path):
                os.remove(temp_copy_path)
                
            return True, "Preview generated."

        except Exception as e:
            # Cleanup
            if os.path.exists(temp_copy_path):
                try: os.remove(temp_copy_path)
                except: pass
            return False, f"Preview Error: {e}"

    def _set_data_to_format(self, bt_format, data_dict):
        """
        Helper method to set data to a closed/open format object.
        """
        # Get visible substrings
        found_keys = []
        try:
            for i in range(1, bt_format.NamedSubStrings.Count + 1):
                item = bt_format.NamedSubStrings.Item(i)
                found_keys.append(item.Name)
        except:
            pass

        for key, value in data_dict.items():
            if value is None or str(value).strip() == "":
                continue
            
            if key not in found_keys:
                print(f"[Preview/Gen] Warning: Field '{key}' not found in template.")
                continue

            try:
                item = bt_format.NamedSubStrings.Item(key)
                item.Value = str(value)
            except Exception as e:
                print(f"[Error] Failed to set field '{key}': {e}")


    def quit(self):
        if self.bt_app:
            try:
                self.bt_app.Quit(0) # 0 = btDoNotSaveChanges
            except:
                pass
            self.bt_app = None
            self.is_connected = False
