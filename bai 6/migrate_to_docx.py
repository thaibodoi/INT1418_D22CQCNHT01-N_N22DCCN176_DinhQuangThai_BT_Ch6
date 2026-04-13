import docx
import os

def convert_to_docx(directory):
    for filename in os.listdir(directory):
        if filename.endswith(".word"):
            path = os.path.join(directory, filename)
            new_filename = filename.replace(".word", ".docx")
            new_path = os.path.join(directory, new_filename)
            
            with open(path, 'r', encoding='utf-8') as f:
                content = f.read()
            
            # Tạo tệp docx mới
            doc = docx.Document()
            doc.add_paragraph(content)
            doc.save(new_path)
            print(f"Đã chuyển đổi {filename} -> {new_filename}")
            
            # Xóa tệp cũ
            os.remove(path)

if __name__ == "__main__":
    convert_to_docx("data")
