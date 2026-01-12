
import os
import sys
import unittest
# Add current directory to path to import our modules
sys.path.append(r"C:\Users\sky.lo\Desktop\標籤自動化系統")

import excel_handler
import utils
import bartender_handler

class TestLabelSystem(unittest.TestCase):
    def test_01_excel_read(self):
        print("\n[TEST] Testing Excel Import...")
        excel_path = r"C:\Users\sky.lo\Desktop\標籤自動化系統\貼紙產出需用資訊.xlsx"
        if not os.path.exists(excel_path):
            print(f"Skipping Excel test: File not found at {excel_path}")
            return

        data = excel_handler.read_excel_data(excel_path)
        
        # Check Structure
        self.assertIn("tab1", data)
        self.assertIn("tab2", data)
        
        # Check TO logic (stripping < and >)
        # We assume D2 might have <DATA>
        to_val = data["tab1"].get("TO", "")
        print(f"   -> 'TO' value read: '{to_val}'")
        self.assertNotIn("<", to_val)
        self.assertNotIn(">", to_val)
        print("   -> Excel Read Success.")

    def test_02_filename_generation(self):
        print("\n[TEST] Testing Filename Generation...")
        output_dir = r"C:\Users\sky.lo\Desktop\標籤自動化系統\output"
        utils.ensure_dir(output_dir)
        
        # Determine expected filename
        # If no files exist, it should be ..._001.btw
        fname = utils.get_next_filename("TestLabel", output_dir)
        print(f"   -> Generated Filename: {os.path.basename(fname)}")
        self.assertTrue(fname.endswith(".btw"))

    def test_03_bartender_simulation(self):
        print("\n[TEST] Testing BarTender Handler (Simulation)...")
        connector = bartender_handler.BartenderConnector()
        # It might fail to connect if no BT installed, but should handle gracefully in generate_label
        
        data = {"Header": "TEST_DATA"}
        output_path = r"C:\Users\sky.lo\Desktop\標籤自動化系統\output\Test_Gen.btw"
        template = r"C:\Users\sky.lo\Desktop\標籤自動化系統\model\Test.btw"
        
        success, msg = connector.generate_label(template, data, output_path)
        print(f"   -> Generation Result: {success}, Message: {msg}")
        
        if success:
            # If success (even simulation), file should exist
            self.assertTrue(os.path.exists(output_path))
            print("   -> File creation verified.")

if __name__ == '__main__':
    unittest.main()
