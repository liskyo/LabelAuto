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
            print(f"\n--- Available NamedSubStrings in {os.path.basename(output_path)} ---")
            found_keys = []
            try:
                for i in range(1, bt_format.NamedSubStrings.Count + 1):
                    item = bt_format.NamedSubStrings.Item(i)
                    found_keys.append(item.Name)
                    print(f"  - '{item.Name}' (Current Value: '{item.Value}')")
            except Exception as e:
                print(f"  [Debug Warning] Could not list substrings: {e}")
            print("----------------------------------------------------------\n")

            # 5. Set Data using Object Model to strictly preserve properties
            for key, value in data_dict.items():
                if value is None or str(value).strip() == "":
                    # print(f"Skipping empty value for field: {key}")
                    continue
                
                # Check if key exists in the format (Case Sensitive usually, but let's check exact match)
                if key not in found_keys:
                    print(f"[Warning] NamedSubString '{key}' not found in template. Skipping.")
                    continue

                try:
                    # Access the Item directly. 
                    # Note: BarTender collections are often 1-based, but accessing by string key works.
                    item = bt_format.NamedSubStrings.Item(key)
                    
                    # Log what we are doing
                    print(f"Setting '{key}' to '{value}'")
                    
                    # Set the value
                    item.Value = str(value)
                    
                except Exception as e:
                    print(f"[Error] Failed to set field '{key}': {e}")

            # 6. Save the *Copy*
            bt_format.Save()
            
            # 7. Close
            bt_format.Close(1) # 1 = btSaveChanges
            
            return True, f"Successfully created {os.path.basename(output_path)}"

        except Exception as e:
            error_msg = f"BarTender Error: {str(e)}"
            return False, error_msg

    def quit(self):
        if self.bt_app:
            try:
                self.bt_app.Quit(0) # 0 = btDoNotSaveChanges
            except:
                pass
            self.bt_app = None
            self.is_connected = False
