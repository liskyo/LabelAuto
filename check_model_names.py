
import os
import win32com.client
import glob

def check_models():
    base_dir = os.path.abspath(os.getcwd())
    model_dir = os.path.join(base_dir, "model")
    
    # Check if BT is available
    try:
        bt_app = win32com.client.Dispatch("BarTender.Application")
        bt_app.Visible = True
    except Exception as e:
        print("無法連接 BarTender，請確認已安裝且未開啟對話視窗。")
        print(f"錯誤: {e}")
        return

    print(f"正在檢查資料夾: {model_dir}")
    print("-" * 60)

    for btw_file in glob.glob(os.path.join(model_dir, "*.btw")):
        filename = os.path.basename(btw_file)
        print(f"正在讀取模版: {filename}")
        
        try:
            bt_format = bt_app.Formats.Open(btw_file, False, "")
            
            # 使用 Python 風格的迭代 (for item in collection)
            # 這在 COM 物件中通常比用 index (Item(i)) 更穩定
            count = 0
            
            try:
                # 嘗試直接列舉
                for item in bt_format.NamedSubStrings:
                    print(f"    - 名稱: '{item.Name}' | 數值: '{item.Value}'")
                    count += 1
            except TypeError:
                # 如果無法直接列舉，嘗試用舊方法但加強錯誤處理
                print("    (無法直接列舉，嘗試索引模式...)")
                count_prop = bt_format.NamedSubStrings.Count
                for i in range(1, count_prop + 1):
                    try:
                        item = bt_format.NamedSubStrings.Item(i)
                        print(f"    - 名稱: '{item.Name}' | 數值: '{item.Value}'")
                    except Exception as ex:
                        print(f"    [讀取第 {i} 個項目時發生錯誤]: {ex}")
                        
            if count == 0:
                print("  [警告] 未找到任何具名資料來源！請確認模版設定。")
            else:
                print(f"  共找到 {count} 個具名欄位。")

            bt_format.Close(0) # 不存檔關閉
            
        except Exception as e:
            print(f"  無法開啟或讀取模版: {e}")
        
        print("-" * 60)
    
    bt_app.Quit(0)
    print("檢查完成。")

if __name__ == "__main__":
    check_models()
