import os
import datetime
import glob

def get_next_filename(base_name, output_dir, extension=".btw"):
    """
    Generate the next filename with sequence number:
    Format: {base_name}{YYYYMMDD}_{SEQ}.btw
    Example: 嘜頭貼紙20260109_001.btw
    """
    today_str = datetime.datetime.now().strftime("%Y%m%d")
    # Pattern to search for existing files
    search_pattern = os.path.join(output_dir, f"{base_name}{today_str}_*{extension}")
    existing_files = glob.glob(search_pattern)
    
    max_seq = 0
    for file_path in existing_files:
        try:
            # Extract sequence number from filename
            # filename: base_name + YYYYMMDD + _ + SEQ + .btw
            filename = os.path.basename(file_path)
            # Remove extension
            name_no_ext = os.path.splitext(filename)[0]
            # Split by '_' to get the last part
            parts = name_no_ext.split('_')
            if len(parts) >= 2:
                seq_str = parts[-1]
                if seq_str.isdigit():
                    seq = int(seq_str)
                    if seq > max_seq:
                        max_seq = seq
        except Exception:
            continue
            
    next_seq = max_seq + 1
    new_filename = f"{base_name}{today_str}_{next_seq:03d}{extension}"
    return os.path.join(output_dir, new_filename)

def ensure_dir(path):
    if not os.path.exists(path):
        os.makedirs(path)
