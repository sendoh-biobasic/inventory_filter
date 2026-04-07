import pandas as pd
import re
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import os


class InventoryApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Inventory Filter Tool")
        self.root.geometry("750x550")

        self.raw_file_path = tk.StringVar()
        self.log_file_path = tk.StringVar()
        self.output_dir_path = tk.StringVar()

        main_frame = ttk.Frame(root, padding="20")
        main_frame.pack(expand=True, fill="both")

        ttk.Label(main_frame, text="1. Select Raw Material Biochemicals:").grid(row=0, column=0, sticky="w")
        ttk.Entry(main_frame, textvariable=self.raw_file_path, width=70).grid(row=1, column=0, pady=5)
        ttk.Button(main_frame, text="Browse", command=self.select_raw).grid(row=1, column=1, padx=5)

        ttk.Label(main_frame, text="2. Select QF 68-Receiving Track Log:").grid(row=2, column=0, sticky="w",
                                                                                            pady=10)
        ttk.Entry(main_frame, textvariable=self.log_file_path, width=70).grid(row=3, column=0, pady=5)
        ttk.Button(main_frame, text="Browse", command=self.select_log).grid(row=3, column=1, padx=5)

        ttk.Label(main_frame, text="3. Select Output Folder:").grid(row=4, column=0, sticky="w", pady=10)
        ttk.Entry(main_frame, textvariable=self.output_dir_path, width=70).grid(row=5, column=0, pady=5)
        ttk.Button(main_frame, text="Browse", command=self.select_output).grid(row=5, column=1, padx=5)

        self.run_btn = ttk.Button(main_frame, text="RUN", command=self.run_process)
        self.run_btn.grid(row=6, column=0, columnspan=2, pady=25)

        self.log_box = tk.Listbox(main_frame, height=10, width=100)
        self.log_box.grid(row=8, column=0, columnspan=2, pady=5)

    def add_log(self, msg):
        self.log_box.insert(tk.END, f"> {msg}")
        self.log_box.see(tk.END)
        self.root.update()

    def select_raw(self):
        path = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsm *.xlsx")])
        if path: self.raw_file_path.set(path)

    def select_log(self):
        path = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsm *.xlsx")])
        if path: self.log_file_path.set(path)

    def select_output(self):
        path = filedialog.askdirectory()
        if path: self.output_dir_path.set(path)

    def extract_id(self, val):
        if pd.isna(val): return None
        s = str(val).strip()
        if len(s) < 7: return None
        prefix = s[:7].upper()
        if re.match(r'^[A-Z]\d{6}$|^\d{7}$', prefix):
            return prefix
        return None

    def run_process(self):
        raw_p = self.raw_file_path.get()
        log_p = self.log_file_path.get()
        out_d = self.output_dir_path.get()

        if not raw_p or not log_p or not out_d:
            messagebox.showwarning("Warning", "Please select all required paths!")
            return

        save_p = os.path.join(out_d, "Filtered_Inventory_Report.xlsx")

        try:
            self.log_box.delete(0, tk.END)
            self.add_log("Starting process...")

            # 1. Collect IDs from Track Log
            log_sheets = ['NON-SANGON', 'Sangon-AIR', 'SANGON OCEAN']
            received_ids = set()
            for sheet in log_sheets:
                try:
                    df_log = pd.read_excel(log_p, sheet_name=sheet, engine='openpyxl')
                    for col in df_log.columns:
                        found = df_log[col].apply(self.extract_id).dropna().unique()
                        received_ids.update(found)
                    self.add_log(f"Loaded Receiving Sheet: [{sheet}]")
                except:
                    self.add_log(f"Skipped Sheet: [{sheet}]")

            # 2. Process Raw Material File
            df_sample = pd.read_excel(raw_p, sheet_name='Step 4 raw material', header=None, nrows=10, engine='openpyxl')
            header_row_index = 0
            for i, row in df_sample.iterrows():
                row_str = "".join([str(x) for x in row.values]).replace(" ", "").lower()
                if "30%" in row_str:
                    header_row_index = i
                    break

            df_raw = pd.read_excel(raw_p, sheet_name='Step 4 raw material', header=header_row_index, engine='openpyxl')

            # Limit columns to A-M (indices 0 to 12)
            # We use min() to avoid error if file has fewer than 13 columns
            max_cols = min(13, len(df_raw.columns))
            df_raw = df_raw.iloc[:, 0:max_cols]
            self.add_log(f"Processing {max_cols} columns (A-M range).")

            # Find percentage column
            percent_col = None
            for col in df_raw.columns:
                if "30%" in str(col).replace(" ", ""):
                    percent_col = col
                    break
            if percent_col is None:
                percent_col = df_raw.columns[9] if len(df_raw.columns) > 9 else df_raw.columns[-1]

            # Percentage Filter
            numeric_vals = pd.to_numeric(df_raw[percent_col], errors='coerce')
            df_filtered = df_raw[numeric_vals <= 0.3].copy()

            # K-Column Content Filter (Index 10)
            if len(df_filtered.columns) >= 11:
                k_col_name = df_filtered.columns[10]
                exclude_list = ["SANGON 杂项", "BBI-MADE"]
                df_filtered = df_filtered[~df_filtered[k_col_name].astype(str).str.strip().isin(exclude_list)]
                self.add_log("Filtered K-column keywords.")

            # 3. ID Matching
            def is_received(row):
                for cell in row:
                    clean_id = self.extract_id(cell)
                    if clean_id and clean_id in received_ids:
                        return True
                return False

            mask_received = df_filtered.apply(is_received, axis=1)
            final_df = df_filtered[~mask_received].copy()

            # --- FIXED: Dynamic Header Cleaning ---
            # Instead of using a fixed list, we generate it based on current columns
            final_df.columns = ["" if "Unnamed" in str(col) else col for col in final_df.columns]

            self.add_log(f"Exporting {len(final_df)} records...")

            # 4. Save
            final_df.to_excel(save_p, index=False)
            self.add_log(f"SUCCESS: File saved to folder.")
            messagebox.showinfo("Success", f"Process Completed!\nFile: {save_p}")

        except Exception as e:
            self.add_log(f"ERROR: {str(e)}")
            messagebox.showerror("System Error", str(e))


if __name__ == "__main__":
    root = tk.Tk()
    app = InventoryApp(root)
    root.mainloop()