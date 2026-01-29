
import os
import subprocess
import sys

# Requirements: pyinstaller
# pip install pyinstaller

def build_exe():
    print("Starting build process...")
    
    # Define the PyInstaller command
    # --noconfirm: overwrite directory
    # --onefile: bundle into single exe (good for distribution, slightly slower startup)
    # --windowed: hide console (GUI app)
    # --collect-all customtkinter: ensure all theme files are included
    # --name "LabelSystem": output name
    
    cmd = [
        "pyinstaller",
        "--noconfirm",
        "--onefile", 
        "--windowed",
        "--name", "LabelSystem_v4_含中文版",
        "--collect-all", "customtkinter",
        "main.py"
    ]
    
    print(f"Running command: {' '.join(cmd)}")
    try:
        subprocess.check_call(cmd, shell=True)
        print("\nBuild Complete!")
        print(f"Executable is located in: {os.path.join(os.getcwd(), 'dist', 'LabelSystem_v4_含中文版.exe')}")
        print("\nIMPORTANT DISTIBUTION NOTE:")
        print("Please copy the 'model' folder and '貼紙產出需用資訊.xlsx' to the same directory as the .exe before zipping/sending.")
    except subprocess.CalledProcessError as e:
        print(f"Build failed: {e}")

if __name__ == "__main__":
    build_exe()
