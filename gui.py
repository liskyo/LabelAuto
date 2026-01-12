
import customtkinter as ctk
import tkinter as tk
from tkinter import filedialog, messagebox
import os
import threading

# Import our handlers
import excel_handler
import bartender_handler
import utils

# Set default theme
ctk.set_appearance_mode("Dark")
ctk.set_default_color_theme("blue")

class LabelApp(ctk.CTk):
    def __init__(self):
        super().__init__()

        self.title("標籤貼紙自動化系統 (Label Automation System)")
        self.geometry("1000x800")

        # Core Handlers
        self.bt_connector = bartender_handler.BartenderConnector()
        
        # State Variables
        # Use relative paths for portability
        base_dir = os.path.abspath(os.getcwd())
        default_excel = os.path.join(base_dir, "貼紙產出需用資訊.xlsx")
        default_output = os.path.join(base_dir, "output")
        
        self.current_excel_path = tk.StringVar(value=default_excel)
        self.output_dir = tk.StringVar(value=default_output)
        
        # Data storage for each tab (to hold StringVar for entries)
        self.tab_data = {} 
        
        # Helper to get model path
        def get_model_path(filename):
            return os.path.join(base_dir, "model", filename)

        # Config for Tabs: Name -> { default_model, fields }
        self.tab_config = {
            "嘜頭貼紙": {
                "default_model": get_model_path("嘜頭貼紙.btw"),
                "fields": ["Header", "Header2", "SO", "PO", "PN", "ModelName", "SN", "Carton NO", "QTY", "TO"],
                "data_key": "tab1" # key in excel_handler return dict
            },
            "產品貼紙": {
                "default_model": get_model_path("產品貼紙.btw"),
                "fields": ["ModelName", "SKU", "EAN", "GPN", "QTY"],
                "data_key": "tab2"
            },
            "PSU貼紙": {
                "default_model": get_model_path("Rating Label.btw"),
                "fields": ["AC", "DC1", "DC2", "ModelName", "SKU", "PN"],
                "data_key": "tab3"
            },
            "小貼紙": {
                "default_model": get_model_path("EAN Label.btw"),
                "fields": ["EAN", "SN"],
                "data_key": "tab4"
            }
        }

        self._create_layout()

    def _create_layout(self):
        # Grid layout
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(1, weight=1)

        # --- Sidebar (Top/Left) ---
        self.sidebar_frame = ctk.CTkFrame(self, width=200, corner_radius=0)
        self.sidebar_frame.grid(row=0, column=0, rowspan=2, sticky="nsew")
        self.sidebar_frame.grid_rowconfigure(4, weight=1)

        ctk.CTkLabel(self.sidebar_frame, text="全域設定", font=ctk.CTkFont(size=20, weight="bold")).grid(row=0, column=0, padx=20, pady=(20, 10))
        
        # Excel Import
        ctk.CTkLabel(self.sidebar_frame, text="Excel 來源檔案:").grid(row=1, column=0, padx=20, pady=(10, 0), sticky="w")
        self.entry_excel_path = ctk.CTkEntry(self.sidebar_frame, textvariable=self.current_excel_path)
        self.entry_excel_path.grid(row=2, column=0, padx=20, pady=(0, 10), sticky="ew")
        ctk.CTkButton(self.sidebar_frame, text="匯入 Excel 資料", command=self.import_excel_data).grid(row=3, column=0, padx=20, pady=10)

        # Output Dir
        ctk.CTkLabel(self.sidebar_frame, text="匯出資料夾:").grid(row=5, column=0, padx=20, pady=(10, 0), sticky="w")
        ctk.CTkEntry(self.sidebar_frame, textvariable=self.output_dir).grid(row=6, column=0, padx=20, pady=(0, 10), sticky="ew")
        
        # --- Main Content (Tabs) ---
        self.tab_view = ctk.CTkTabview(self)
        self.tab_view.grid(row=0, column=1, rowspan=2, padx=20, pady=20, sticky="nsew")

        for tab_name, config in self.tab_config.items():
            self.tab_view.add(tab_name)
            self._build_tab_content(tab_name, config)

    def _build_tab_content(self, tab_name, config):
        tab_frame = self.tab_view.tab(tab_name)
        tab_frame.grid_columnconfigure(0, weight=1)
        
        # Model Path Selection
        model_frame = ctk.CTkFrame(tab_frame)
        model_frame.grid(row=0, column=0, padx=10, pady=10, sticky="ew")
        
        ctk.CTkLabel(model_frame, text="Model 格式檔 (.btw):").pack(side="left", padx=10)
        
        # Model path variable
        model_var = tk.StringVar(value=config["default_model"])
        self.tab_data[tab_name] = {"model_path": model_var, "fields": {}}
        
        entry_model = ctk.CTkEntry(model_frame, textvariable=model_var, width=400)
        entry_model.pack(side="left", padx=10, expand=True, fill="x")
        
        btn_browse_model = ctk.CTkButton(model_frame, text="瀏覽...", width=60, 
                                         command=lambda v=model_var: self.browse_file(v, [("BarTender", "*.btw")]))
        btn_browse_model.pack(side="left", padx=10)

        # Fields Area
        fields_frame = ctk.CTkScrollableFrame(tab_frame, label_text="標籤內容資訊")
        fields_frame.grid(row=1, column=0, padx=10, pady=10, sticky="nsew")
        tab_frame.grid_rowconfigure(1, weight=1)

        row_idx = 0
        for field in config["fields"]:
            ctk.CTkLabel(fields_frame, text=f"{field}:").grid(row=row_idx, column=0, padx=10, pady=5, sticky="e")
            
            field_var = tk.StringVar()
            self.tab_data[tab_name]["fields"][field] = field_var
            
            entry = ctk.CTkEntry(fields_frame, textvariable=field_var, width=300)
            entry.grid(row=row_idx, column=1, padx=10, pady=5, sticky="ew")
            row_idx += 1

        # Generate Button
        btn_generate = ctk.CTkButton(tab_frame, text=f"生成 {tab_name} .btw", 
                                     height=40, font=ctk.CTkFont(size=16, weight="bold"),
                                     command=lambda t=tab_name: self.generate_label_action(t))
        btn_generate.grid(row=2, column=0, padx=20, pady=20, sticky="ew")

    def browse_file(self, string_var, file_types):
        path = filedialog.askopenfilename(filetypes=file_types)
        if path:
            string_var.set(path)

    def import_excel_data(self):
        path = self.current_excel_path.get()
        if not os.path.exists(path):
            messagebox.showerror("錯誤", f"找不到 Excel 檔案: {path}")
            return
            
        try:
            data = excel_handler.read_excel_data(path)
            
            # Populate fields
            for tab_name, config in self.tab_config.items():
                target_key = config["data_key"] # tab1, tab2...
                if target_key in data:
                    tab_values = data[target_key]
                    # Update each field in the GUI
                    for field_name, value in tab_values.items():
                        if field_name in self.tab_data[tab_name]["fields"]:
                            self.tab_data[tab_name]["fields"][field_name].set(value)
            
            messagebox.showinfo("成功", "Excel 資料匯入完成！")
            
        except Exception as e:
            messagebox.showerror("匯入失敗", f"讀取 Excel 時發生錯誤:\n{str(e)}")

    def generate_label_action(self, tab_name):
        # 1. Gather data from GUI
        try:
            utils.ensure_dir(self.output_dir.get())
            
            model_path = self.tab_data[tab_name]["model_path"].get()
            if not os.path.exists(model_path):
                 messagebox.showwarning("警告", f"找不到 Model 檔案: {model_path}\n請確認路徑。")
                 return

            # Construct data dictionary for BarTender
            data_dict = {}
            for field, var in self.tab_data[tab_name]["fields"].items():
                data_dict[field] = var.get()

            # 2. Generate Output Filename
            # Format: TabName + Date + _001
            # Removing " 分頁N_" prefix if exists or just use tab_name as is.
            # Using tab_name directly as requested: "分頁名稱+今日日期_001"
            base_name = tab_name
            output_file = utils.get_next_filename(base_name, self.output_dir.get())
            
            # 3. Call BarTender Handler (in a separate thread to not freeze UI? 
            # COM objects in threads can be tricky with apartment threading. 
            # For simplicity, main thread for now, or ensure proper CoInitialize if threading.)
            # Win32com is sensitive to threads. Let's keep it on main thread for this simple app.
            
            success, msg = self.bt_connector.generate_label(model_path, data_dict, output_file)
            
            if success:
                messagebox.showinfo("成功", f"已建立檔案:\n{output_file}")
            else:
                messagebox.showerror("失敗", f"生成失敗:\n{msg}")

        except Exception as e:
            messagebox.showerror("錯誤", f"發生未預期的錯誤:\n{str(e)}")

    def on_closing(self):
        # Cleanup BarTender connection
        if self.bt_connector:
            self.bt_connector.quit()
        self.destroy()

if __name__ == "__main__":
    app = LabelApp()
    app.protocol("WM_DELETE_WINDOW", app.on_closing)
    app.mainloop()
