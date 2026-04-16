import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext
import os
import classify_excel
import threading
from dotenv import load_dotenv

load_dotenv()

class ClassificationApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Crane EM Report Classifier")
        self.root.geometry("600x400")

        # Crane Type Selection
        self.crane_type_var = tk.StringVar(value="QC")
        type_frame = tk.LabelFrame(root, text="Crane Type")
        type_frame.pack(fill="x", padx=10, pady=5)
        
        tk.Radiobutton(type_frame, text="QC", variable=self.crane_type_var, value="QC").pack(side="left", padx=20)
        tk.Radiobutton(type_frame, text="ARMGC", variable=self.crane_type_var, value="ARMGC").pack(side="left", padx=20)

        # File Selection (Primary Target)
        file_frame = tk.LabelFrame(root, text="Excel File Input (Target EM Report)")
        file_frame.pack(fill="x", padx=10, pady=5)

        self.file_path_var = tk.StringVar()
        self.entry_path = tk.Entry(file_frame, textvariable=self.file_path_var, width=50)
        self.entry_path.pack(side="left", padx=10, pady=10, expand=True, fill="x")
        
        btn_browse = tk.Button(file_frame, text="Select File", command=self.browse_file)
        btn_browse.pack(side="right", padx=10)

        # Mapping File Selection
        map_frame = tk.LabelFrame(root, text="Task List Mapping File (Optional)")
        map_frame.pack(fill="x", padx=10, pady=5)
        
        self.map_path_var = tk.StringVar(value=r"C:\Users\baewoong.kim\.gemini\EMReport\HPNT QC TC WORK ITEM LIST.xlsx")
        self.entry_map = tk.Entry(map_frame, textvariable=self.map_path_var, width=50)
        self.entry_map.pack(side="left", padx=10, pady=10, expand=True, fill="x")
        
        btn_map_browse = tk.Button(map_frame, text="Select File", command=self.browse_map_file)
        btn_map_browse.pack(side="right", padx=10)

        # Action Button
        self.btn_run = tk.Button(root, text="START CLASSIFICATION", command=self.run_analysis, bg="#4CAF50", fg="white", font=("Arial", 12, "bold"))
        self.btn_run.pack(pady=10, ipadx=20)

        # Log Area
        log_frame = tk.LabelFrame(root, text="Log")
        log_frame.pack(fill="both", expand=True, padx=10, pady=5)
        
        self.log_text = scrolledtext.ScrolledText(log_frame, height=10)
        self.log_text.pack(fill="both", expand=True, padx=5, pady=5)

    def browse_file(self):
        filename = filedialog.askopenfilename(
            initialdir=os.getcwd(),
            title="Select Excel File",
            filetypes=(("Excel files", "*.xls *.xlsx"), ("all files", "*.*"))
        )
        if filename:
            self.file_path_var.set(filename)

    def browse_map_file(self):
        filename = filedialog.askopenfilename(
            initialdir=os.getcwd(),
            title="Select Task List Mapping File",
            filetypes=(("Excel files", "*.xlsx *.xls"), ("all files", "*.*"))
        )
        if filename:
            self.map_path_var.set(filename)

    def log(self, message):
        self.log_text.insert(tk.END, message + "\n")
        self.log_text.see(tk.END)

    def run_analysis(self):
        file_path = self.file_path_var.get()
        crane_type = self.crane_type_var.get()
        map_path = self.map_path_var.get()

        if not file_path or not os.path.exists(file_path):
            messagebox.showerror("Error", "Please select a valid file.")
            return

        self.btn_run.config(state="disabled")
        self.log(f"Starting analysis for {crane_type}...")
        
        # Run in thread to keep UI responsive
        thread = threading.Thread(target=self.process_thread, args=(file_path, crane_type, map_path))
        thread.start()

    def process_thread(self, file_path, crane_type, map_path):
        try:
            success, result = classify_excel.process_single_file(file_path, crane_type=crane_type, mapping_path=map_path)
            if success:
                self.root.after(0, lambda: self.log(f"[SUCCESS] Saved to: {result}"))
                self.root.after(0, lambda: messagebox.showinfo("Success", f"File classified successfully!\nSaved to: {result}"))
            else:
                self.root.after(0, lambda: self.log(f"[ERROR] {result}"))
                self.root.after(0, lambda: messagebox.showerror("Analysis Failed", result))
        except Exception as e:
            self.root.after(0, lambda: self.log(f"[CRITICAL ERROR] {e}"))
        finally:
            self.root.after(0, lambda: self.btn_run.config(state="normal"))

if __name__ == "__main__":
    root = tk.Tk()
    app = ClassificationApp(root)
    root.mainloop()
