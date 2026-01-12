
import os
import sys

# Ensure requirements are met (basic check)
try:
    import customtkinter
    import openpyxl
    import pywin32_system32 # Sometimes needed for pywin32
except ImportError as e:
    print("缺少必要套件 (Missing dependencies):", e)
    print("請執行: pip install customtkinter openpyxl pywin32")
    input("按任一鍵離開...")
    sys.exit(1)

import gui

if __name__ == "__main__":
    app = gui.LabelApp()
    app.protocol("WM_DELETE_WINDOW", app.on_closing)
    app.mainloop()
