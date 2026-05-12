import os

# Đường dẫn tới thư mục giải nén
base_path = "/Users/Henry/Downloads/MVĐ (DMCL) TV TOPPER S MINILED SERIES Phase 2 -22.04 copy/xl" 

def search_protection(directory):
    for root, dirs, files in os.walk(directory):
        for file in files:
            if file.endswith(".xml"):
                file_path = os.path.join(root, file)
                with open(file_path, 'r', encoding='utf-8', errors='ignore') as f:
                    content = f.read()
                    if "protection" in content.lower():
                        print(f"⚠️ Tìm thấy từ khóa 'protection' trong: {file_path}")

print("--- Đang quét các file XML để tìm khóa ---")
search_protection(base_path)