import tkinter as tk
from tkinter import filedialog
import customtkinter as ctk
from tkinterdnd2 import DND_FILES, TkinterDnD
from comparator import compare_documents

class App(ctk.CTk):
    def __init__(self):
        super().__init__()

        # Setup DND
        self.TkDnDVersion = TkinterDnD._require(self)

        self.title("Word Document Comparator")
        self.geometry("800x600")

        # UI Layout - Header Frame
        header_frame = ctk.CTkFrame(self)
        header_frame.pack(pady=20, padx=20, fill="x")

        # Template Selector (Left)
        self.template_frame = self.create_file_selector(header_frame, "Template Document")
        self.template_frame.grid(row=0, column=0, padx=10, pady=10, sticky="nsew")

        # Filled Selector (Right)
        self.filled_frame = self.create_file_selector(header_frame, "Filled Document")
        self.filled_frame.grid(row=0, column=1, padx=10, pady=10, sticky="nsew")

        header_frame.grid_columnconfigure((0, 1), weight=1)

        # Compare Button
        self.btn_compare = ctk.CTkButton(self, text="Compare", command=self.compare_docs)
        self.btn_compare.pack(pady=10)

        # Result Box
        self.result_box = ctk.CTkTextbox(self, width=600, height=200)
        self.result_box.pack(pady=10, padx=20, fill="both", expand=True)

    def create_file_selector(self, parent, label_text):
        frame = ctk.CTkFrame(parent)

        label = ctk.CTkLabel(frame, text=label_text)
        label.pack(pady=5)

        entry_box = ctk.CTkEntry(frame, width=250)
        entry_box.pack(side="left", padx=5)

        # Setup Drag and Drop on Entry
        entry_box.drop_target_register(DND_FILES)
        entry_box.dnd_bind('<<Drop>>', lambda event: self.on_drop(event, entry_box))

        browse_btn = ctk.CTkButton(frame, text="...", width=30, command=lambda: self.browse_file(entry_box))
        browse_btn.pack(side="left", padx=2)

        clear_btn = ctk.CTkButton(frame, text="X", width=30, fg_color="red", hover_color="darkred", command=lambda: entry_box.delete(0, "end"))
        clear_btn.pack(side="left", padx=2)

        return frame

    def on_drop(self, event, entry):
        # 彻底的路径清理
        # tkinterdnd2 在 Windows 上通常返回类似 {path1} {path2} 或 {path1}
        # 使用 tk.Tk().tk.splitlist 可以正确解析它
        data = event.data
        try:
            paths = self.tk.splitlist(data)
            path = paths[0]
        except Exception:
            path = data.replace('{', '').replace('}', '').strip()

        entry.delete(0, "end")
        entry.insert(0, path)

    def browse_file(self, entry):
        filename = filedialog.askopenfilename(filetypes=[("Word files", "*.docx")])
        if filename:
            entry.delete(0, "end")
            entry.insert(0, filename)

    def compare_docs(self):
        # Extract entries from frames. Need a way to map frames to specific entry fields.
        # Quick and dirty approach for now: find children of frames
        template_entry = self.template_frame.winfo_children()[1]
        filled_entry = self.filled_frame.winfo_children()[1]

        template_path = template_entry.get()
        filled_path = filled_entry.get()

        if not template_path or not filled_path:
            self.result_box.delete("1.0", "end")
            self.result_box.insert("1.0", "Please select both a template and a filled document.")
            return

        result = compare_documents(template_path, filled_path)
        self.result_box.delete("1.0", "end")
        self.result_box.insert("1.0", result)

if __name__ == "__main__":
    app = App()
    app.mainloop()
