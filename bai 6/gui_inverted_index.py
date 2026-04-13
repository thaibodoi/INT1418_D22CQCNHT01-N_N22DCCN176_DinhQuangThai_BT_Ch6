import tkinter as tk
from tkinter import ttk, messagebox, scrolledtext
import os
import docx
from inverted_index import InvertedIndex

class InvertedIndexGUI:
    def __init__(self, root):
        self.root = root
        self.root.title("Hệ thống Inverted Index Pro")
        self.root.geometry("1200x800")
        
        # Khởi tạo logic Inverted Index
        self.idx = InvertedIndex()
        self.dir_path = "data"
        self.stop_file = "StopList.txt"
        self.idx.create_index(self.dir_path, self.stop_file)

        self.setup_ui()
        self.refresh_file_list()

    def setup_ui(self):
        # --- Sidebar (Danh sách tệp) ---
        sidebar = ttk.Frame(self.root, padding="10", relief="groove")
        sidebar.pack(side="left", fill="y")

        ttk.Label(sidebar, text="Dữ liệu Hệ thống:", font=("Arial", 12, "bold")).pack(pady=(0, 10))
        
        self.file_listbox = tk.Listbox(sidebar, width=30, height=30, font=("Arial", 10))
        self.file_listbox.pack(fill="both", expand=True)
        self.file_listbox.bind('<<ListboxSelect>>', self.on_file_selected)

        ttk.Button(sidebar, text="Làm mới Hệ thống", command=self.refresh_system).pack(pady=10, fill="x")

        # --- Vùng chính (Notebook Tabs) ---
        self.notebook = ttk.Notebook(self.root)
        self.notebook.pack(side="right", fill="both", expand=True, padx=10, pady=10)

        # TAB 1: TÌM KIẾM
        self.search_tab = ttk.Frame(self.notebook, padding="10")
        self.notebook.add(self.search_tab, text="🔍 Tìm kiếm & Xem tệp")
        self.setup_search_tab()

        # TAB 2: QUẢN LÝ CẤU HÌNH (StopList & WordFile)
        self.config_tab = ttk.Frame(self.notebook, padding="10")
        self.notebook.add(self.config_tab, text="⚙️ Quản lý Dữ liệu")
        self.setup_config_tab()

    def setup_search_tab(self):
        # Bảng điều khiển Tìm kiếm
        controls = ttk.Frame(self.search_tab)
        controls.pack(fill="x", pady=(0, 10))

        # Tìm kiếm đơn lẻ
        basic_fm = ttk.LabelFrame(controls, text="Tìm kiếm Cơ bản", padding="10")
        basic_fm.pack(fill="x", pady=5)
        
        ttk.Label(basic_fm, text="Từ khóa:").grid(row=0, column=0, padx=5)
        self.word_entry = ttk.Entry(basic_fm, width=15)
        self.word_entry.grid(row=0, column=1, padx=5)
        self.word_entry.insert(0, "Cat")
        
        ttk.Label(basic_fm, text="Trọng số:").grid(row=0, column=2, padx=5)
        self.weight_entry = ttk.Entry(basic_fm, width=8)
        self.weight_entry.grid(row=0, column=3, padx=5)
        self.weight_entry.insert(0, "2")
        
        ttk.Button(basic_fm, text="Tìm (Find)", command=self.search_single).grid(row=0, column=4, padx=5)
        ttk.Button(basic_fm, text="Tìm từ WordFile.txt", command=self.search_from_file).grid(row=0, column=5, padx=5)

        # Tìm kiếm Đặc biệt
        special_fm = ttk.LabelFrame(controls, text="Tìm kiếm Đặc biệt (Boolean)", padding="10")
        special_fm.pack(fill="x", pady=5)
        self.special_entry = ttk.Entry(special_fm, width=60)
        self.special_entry.pack(side="left", padx=5)
        self.special_entry.insert(0, "Cat và không coffee")
        ttk.Button(special_fm, text="Tìm đặc biệt", command=self.search_special).pack(side="left", padx=5)

        # Hiển thị tệp & Kết quả
        display_fm = ttk.Frame(self.search_tab)
        display_fm.pack(fill="both", expand=True)

        self.content_txt = scrolledtext.ScrolledText(display_fm, wrap=tk.WORD, width=45, font=("Courier", 10))
        self.content_txt.pack(side="left", fill="both", expand=True, padx=(0, 5))

        self.results_txt = scrolledtext.ScrolledText(display_fm, wrap=tk.WORD, width=45, font=("Courier", 10), bg="#f8f9fa")
        self.results_txt.pack(side="right", fill="both", expand=True, padx=(5, 0))

    def setup_config_tab(self):
        # Chia đôi màn hình: Trái (WordFile), Phải (StopList)
        config_split = ttk.Frame(self.config_tab)
        config_split.pack(fill="both", expand=True)

        # --- Editor WordFile.txt (Cột Trái) ---
        wf_frame = ttk.LabelFrame(config_split, text="Trình sửa WordFile.txt (Truy vấn hàng loạt)", padding="10")
        wf_frame.pack(side="left", fill="both", expand=True, padx=5)

        # Treeview cho WordFile
        self.wf_tree = ttk.Treeview(wf_frame, columns=("Word", "Weight"), show="headings", height=15)
        self.wf_tree.heading("Word", text="Từ khóa")
        self.wf_tree.heading("Weight", text="Trọng số")
        self.wf_tree.column("Word", width=150)
        self.wf_tree.column("Weight", width=80)
        self.wf_tree.pack(fill="both", expand=True)

        # Các ô nhập liệu để thêm từ
        wf_input_fm = ttk.Frame(wf_frame)
        wf_input_fm.pack(fill="x", pady=5)
        ttk.Label(wf_input_fm, text="Từ:").pack(side="left")
        self.wf_word_in = ttk.Entry(wf_input_fm, width=12)
        self.wf_word_in.pack(side="left", padx=5)
        ttk.Label(wf_input_fm, text="N:").pack(side="left")
        self.wf_weight_in = ttk.Entry(wf_input_fm, width=5)
        self.wf_weight_in.pack(side="left", padx=5)
        ttk.Button(wf_input_fm, text="Thêm", command=self.add_wf_row).pack(side="left", padx=2)
        ttk.Button(wf_input_fm, text="Xóa", command=self.delete_wf_row).pack(side="left", padx=2)

        ttk.Button(wf_frame, text="✅ LƯU WORDFILE.TXT", command=self.save_wordfile).pack(fill="x", pady=5)

        # --- Editor StopList (Cột Phải) ---
        sl_frame = ttk.LabelFrame(config_split, text="Trình sửa StopList (Từ dừng)", padding="10")
        sl_frame.pack(side="right", fill="both", expand=True, padx=5)

        self.sl_editor = scrolledtext.ScrolledText(sl_frame, wrap=tk.WORD, height=15, font=("Arial", 10))
        self.sl_editor.pack(fill="both", expand=True)

        ttk.Button(sl_frame, text="✅ LƯU STOPLIST.TXT", command=self.save_stoplist).pack(fill="x", pady=5)

        # Load dữ liệu ban đầu
        self.load_config_data()

    def load_config_data(self):
        # Load WordFile
        for i in self.wf_tree.get_children(): self.wf_tree.delete(i)
        if os.path.exists("WordFile.txt"):
            with open("WordFile.txt", "r", encoding="utf-8") as f:
                for line in f:
                    pts = line.split()
                    if len(pts) >= 2: self.wf_tree.insert("", tk.END, values=(pts[0], pts[1]))
        
        # Load StopList (từ data/StopList.txt)
        sl_path = os.path.join(self.dir_path, self.stop_file)
        if os.path.exists(sl_path):
            with open(sl_path, "r", encoding="utf-8") as f:
                self.sl_editor.delete(1.0, tk.END)
                self.sl_editor.insert(tk.END, f.read())

    def add_wf_row(self):
        w = self.wf_word_in.get().strip()
        n = self.wf_weight_in.get().strip()
        if w and n:
            self.wf_tree.insert("", tk.END, values=(w, n))
            self.wf_word_in.delete(0, tk.END)
            self.wf_weight_in.delete(0, tk.END)

    def delete_wf_row(self):
        selected = self.wf_tree.selection()
        for item in selected: self.wf_tree.delete(item)

    def save_wordfile(self):
        with open("WordFile.txt", "w", encoding="utf-8") as f:
            for item in self.wf_tree.get_children():
                vals = self.wf_tree.item(item, "values")
                f.write(f"{vals[0]} {vals[1]}\n")
        messagebox.showinfo("Thành công", "Đã lưu WordFile.txt")
        self.refresh_system()

    def save_stoplist(self):
        sl_path = os.path.join(self.dir_path, self.stop_file)
        content = self.sl_editor.get(1.0, tk.END).strip()
        with open(sl_path, "w", encoding="utf-8") as f:
            f.write(content)
        messagebox.showinfo("Thành công", "Đã lưu StopList.txt")
        self.refresh_system()

    def refresh_system(self):
        self.idx.create_index(self.dir_path, self.stop_file)
        self.refresh_file_list()
        self.load_config_data()

    def refresh_file_list(self):
        self.file_listbox.delete(0, tk.END)
        # Docs
        files = [f for f in os.listdir(self.dir_path) if f.endswith(".docx")]
        for f in sorted(files): self.file_listbox.insert(tk.END, f)
        
        # Queries & Config
        self.file_listbox.insert(tk.END, "--- CẤU HÌNH ---")
        if os.path.exists("WordFile.txt"): self.file_listbox.insert(tk.END, "WordFile.txt")
        if os.path.exists(os.path.join(self.dir_path, self.stop_file)): 
            self.file_listbox.insert(tk.END, "StopList.txt")

    def on_file_selected(self, event):
        selection = self.file_listbox.curselection()
        if not selection: return
        file_name = self.file_listbox.get(selection[0])
        if file_name.startswith("---"): return

        self.content_txt.delete(1.0, tk.END)
        try:
            if file_name == "WordFile.txt":
                with open(file_name, 'r', encoding='utf-8') as f: content = f.read()
            elif file_name == "StopList.txt":
                with open(os.path.join(self.dir_path, file_name), 'r', encoding='utf-8') as f: content = f.read()
            else:
                file_path = os.path.join(self.dir_path, file_name)
                doc = docx.Document(file_path)
                content = "\n".join([p.text for p in doc.paragraphs])
            self.content_txt.insert(tk.END, content)
        except Exception as e:
            messagebox.showerror("Lỗi", f"Lỗi mở tệp: {e}")

    def update_res(self, txt):
        self.results_txt.config(state="normal")
        self.results_txt.delete(1.0, tk.END)
        self.results_txt.insert(tk.END, txt)
        self.results_txt.config(state="disabled")

    def search_single(self):
        w = self.word_entry.get().strip()
        try: weight = int(self.weight_entry.get().strip())
        except: return
        if not w: return
        
        res = self.idx.find(w, weight, 10)
        out = f"KẾT QUẢ TÌM TỪ: '{w.upper()}'\n" + "="*40 + "\n\n"
        if not res: out += "Không tìm thấy.\n"
        else:
            for i, (fn, sc, co) in enumerate(res, 1):
                out += f"{i}. Tên tệp: {fn}\n   - Lần xuất hiện: {co}\n   - Tổng điểm: {sc}\n" + "-"*15 + "\n"
        self.update_res(out)

    def search_from_file(self):
        res = self.idx.find_from_file("WordFile.txt", 10)
        out = "XẾP HẠNG TỪ WORDFILE.TXT\n" + "="*40 + "\n\n"
        if not res: out += "Không tìm thấy.\n"
        else:
            for i, (fn, sc, de) in enumerate(res, 1):
                out += f"{i}. Tên tệp: {fn}\n   - TỔNG ĐIỂM: {sc}\n   - Chi tiết: {list(de.items())}\n" + "-"*15 + "\n"
        self.update_res(out)

    def search_special(self):
        q = self.special_entry.get().strip()
        res = self.idx.find_special(q)
        out = f"TÌM KIẾM ĐẶC BIỆT:\n'{q}'\n" + "="*40 + "\n\n"
        if not res: out += "Không thấy tệp thỏa mãn.\n"
        else:
            for i, fn in enumerate(res, 1): out += f"{i}. {fn}\n"
        self.update_res(out)

if __name__ == "__main__":
    root = tk.Tk()
    app = InvertedIndexGUI(root)
    root.mainloop()
