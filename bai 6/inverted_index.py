import os
import re
import docx
from collections import defaultdict

class InvertedIndex:
    def __init__(self):
        self.doc_table = []
        self.term_table = defaultdict(lambda: defaultdict(int))

    def create_index(self, dir_name, stoplist_file):
        """
        Khởi tạo chỉ mục đảo ngược từ thư mục và tệp StopList.
        DocTable bao gồm tất cả các tệp trong thư mục ngoại trừ StopList.
        TermTable chỉ bao gồm các từ bắt đầu bằng chữ 'C'.
        """
        # Đường dẫn đầy đủ đến tệp StopList
        stoplist_path = os.path.join(dir_name, stoplist_file)
        
        # Đọc danh sách từ dừng
        stop_words = set()
        if os.path.exists(stoplist_path):
            with open(stoplist_path, 'r', encoding='utf-8') as f:
                for line in f:
                    stop_words.add(line.strip().lower())

        # Liệt kê tất cả các tệp trong thư mục
        all_files = os.listdir(dir_name)
        self.doc_table = [f for f in all_files if f != stoplist_file]

        for file_name in self.doc_table:
            file_path = os.path.join(dir_name, file_name)
            if not os.path.isfile(file_path):
                continue
            
            content = ""
            # Đọc nội dung tệp dựa trên phần mở rộng
            if file_name.endswith('.docx'):
                try:
                    doc = docx.Document(file_path)
                    content = "\n".join([p.text for p in doc.paragraphs])
                except Exception as e:
                    print(f"Lỗi khi đọc tệp {file_name}: {e}")
                    continue
            else:
                with open(file_path, 'r', encoding='utf-8') as f:
                    content = f.read()

            # Tách từ sử dụng regex để loại bỏ dấu câu
            words = re.findall(r'\b\w+\b', content.lower())
            
            for word in words:
                # Đã loại bỏ lọc chữ 'C' theo yêu cầu (để nội dung 'apple' có thể tìm thấy)
                # Chỉ bỏ qua các từ nằm trong StopList
                if word not in stop_words:
                    self.term_table[word][file_name] += 1
        
        return self.doc_table, self.term_table

    def find(self, word, weight, n):
        """
        Tìm top N tài liệu liên quan đến từ 'word' với trọng số 'weight'.
        Trả về: list các tuple (file_name, score, count)
        """
        word = word.lower()
        if word not in self.term_table:
            return []

        results = []
        for file_name, freq in self.term_table[word].items():
            score = freq * weight
            results.append((file_name, score, freq))

        # Sắp xếp theo điểm số giảm dần
        results.sort(key=lambda x: x[1], reverse=True)
        return results[:n]

    def find_from_file(self, word_file, n):
        """
        Tìm từ tệp truy vấn. Trả về thông tin chi tiết về điểm và tần suất từng từ.
        Trả về: list các tuple (file_name, total_score, detail_counts_dict)
        """
        if not os.path.exists(word_file):
            return []

        doc_data = defaultdict(lambda: {"score": 0, "details": {}})
        
        with open(word_file, 'r', encoding='utf-8') as f:
            for line in f:
                parts = line.strip().split()
                if len(parts) < 2: continue
                
                word = parts[0].lower()
                try:
                    weight = int(parts[1])
                except ValueError: continue

                if word in self.term_table:
                    for file_name, freq in self.term_table[word].items():
                        score = freq * weight
                        doc_data[file_name]["score"] += score
                        doc_data[file_name]["details"][word] = freq

        # Sắp xếp theo tổng điểm
        sorted_docs = sorted(doc_data.items(), key=lambda x: x[1]["score"], reverse=True)
        
        results = []
        for file_name, data in sorted_docs[:n]:
            results.append((file_name, data["score"], data["details"]))
        return results

    def find_special(self, query):
        """
        Tìm kiếm đặc biệt hỗ trợ phép toán AND và NOT.
        Ví dụ: "cat và không coffee" -> Phải có 'cat' và KHÔNG có 'coffee'.
        """
        # Chuẩn hóa truy vấn: hỗ trợ 'không', 'Không', 'khong', 'Ko', 'ko', 'not'
        q = query.lower().replace("và", "and")
        for not_word in ["không", "khong", "ko", "not"]:
            q = q.replace(f" {not_word} ", " not ")
        
        parts = [p.strip() for p in q.split("and")]
        
        pos_words = []
        neg_words = []
        
        for part in parts:
            if part.startswith("not "):
                neg_words.append(part.replace("not ", "").strip())
            else:
                pos_words.append(part.strip())

        matched_files = []
        for file_name in self.doc_table:
            # Kiểm tra tất cả từ khóa khẳng định phải có
            has_all_pos = True
            for pw in pos_words:
                if pw not in self.term_table or file_name not in self.term_table[pw]:
                    has_all_pos = False
                    break
            
            if not has_all_pos:
                continue
                
            # Kiểm tra không được có bất kỳ từ khóa phủ định nào
            has_any_neg = False
            for nw in neg_words:
                if nw in self.term_table and file_name in self.term_table[nw]:
                    has_any_neg = True
                    break
            
            if not has_any_neg:
                matched_files.append(file_name)
                
        return matched_files

# Ví dụ sử dụng chương trình
if __name__ == "__main__":
    idx = InvertedIndex()
    dir_path = "data"
    stop_file = "StopList.txt"
    word_query_file = "WordFile.txt"

    print("--- 1. Khởi tạo chỉ mục (CreateIndex) ---")
    doc_table, term_table = idx.create_index(dir_path, stop_file)
    print(f"Danh sách tài liệu: {doc_table}")
    print(f"Số lượng từ khóa trong TermTable: {len(term_table)}")

    print("\n--- 2. Tìm kiếm (Find) cho từ 'Cat' với trọng số 2, top 2 ---")
    results_simple = idx.find("Cat", 2, 2)
    for res in results_simple:
        print(f"Tài liệu: {res[0]} | Điểm: {res[1]} | Số lần: {res[2]}")

    print("\n--- 3. Tìm kiếm từ tệp (Find từ WordFile.txt), top 3 ---")
    results_file = idx.find_from_file(word_query_file, 3)
    for res in results_file:
        print(f"Tài liệu: {res[0]} | Tổng điểm: {res[1]} | Chi tiết: {res[2]}")

    print("\n--- 4. Tìm kiếm đặc biệt (FindSpecial) ---")
    results_special = idx.find_special("Cat và không coffee")
    print(f"Kết quả (Có Cat và KHÔNG có Coffee): {results_special}")
