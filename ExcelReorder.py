import tkinter as tk
from tkinter import ttk, messagebox
from tkinterdnd2 import DND_FILES, TkinterDnD
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from pathlib import Path
import copy

"""
This is a simple excel file column re-ordering tool using tkinter UI.
Assisted by Claude.
Contact:    Martin
Email:      huim13a@gmail.com
Github:     mmh11
"""

class ExcelReorderApp:
    def __init__(self, root):
        self.root = root
        self.root.title("ExcelReorder")
        self.root.geometry("700x450")
        
        self.reference_file = None
        self.target_file = None
        
        self.setup_ui()
    
    def setup_ui(self):
        # Title
        title = tk.Label(self.root, text="Excel 欄位排列工具", 
                        font=("Arial", 16, "bold"))
        title.pack(pady=20)
        
        # Reference file area
        ref_frame = tk.LabelFrame(self.root, text="欄位正確嘅對照文件", 
                                  padx=20, pady=20)
        ref_frame.pack(fill="x", padx=20, pady=10)
        
        self.ref_label = tk.Label(ref_frame, text="拖放文件至此或者點擊選取電腦文件", 
                                 bg="lightgray", relief="solid", height=3)
        self.ref_label.pack(fill="x")
        self.ref_label.drop_target_register(DND_FILES)
        self.ref_label.dnd_bind('<<Drop>>', lambda e: self.drop_reference(e))
        self.ref_label.bind("<Button-1>", self.browse_reference)
        
        # Target file area
        target_frame = tk.LabelFrame(self.root, text="欄位排列錯誤嘅文件", 
                                     padx=20, pady=20)
        target_frame.pack(fill="x", padx=20, pady=10)
        
        self.target_label = tk.Label(target_frame, text="拖放文件至此或者點擊選取電腦文件", 
                                    bg="lightgray", relief="solid", height=3)
        self.target_label.pack(fill="x")
        self.target_label.drop_target_register(DND_FILES)
        self.target_label.dnd_bind('<<Drop>>', lambda e: self.drop_target(e))
        self.target_label.bind("<Button-1>", self.browse_target)
        
        # Process button
        self.process_btn = tk.Button(self.root, text="確認選取文件並開始排列欄位", 
                                     command=self.process_files,
                                     bg="#4CAF50", fg="white", 
                                     font=("Arial", 12, "bold"),
                                     height=2, state="disabled")
        self.process_btn.pack(pady=20, padx=20, fill="x")
    
    def drop_reference(self, event):
        file_path = event.data.strip('{}')
        if file_path.endswith(('.xlsx', '.xls')):
            self.reference_file = file_path
            self.ref_label.config(text=Path(file_path).name, bg="lightgreen")
            self.check_ready()
    
    def drop_target(self, event):
        file_path = event.data.strip('{}')
        if file_path.endswith(('.xlsx', '.xls')):
            self.target_file = file_path
            self.target_label.config(text=Path(file_path).name, bg="lightgreen")
            self.check_ready()
    
    def browse_reference(self, event):
        from tkinter import filedialog
        file_path = filedialog.askopenfilename(
            filetypes=[("Excel files", "*.xlsx *.xls")]
        )
        if file_path:
            self.reference_file = file_path
            self.ref_label.config(text=Path(file_path).name, bg="lightgreen")
            self.check_ready()
    
    def browse_target(self, event):
        from tkinter import filedialog
        file_path = filedialog.askopenfilename(
            filetypes=[("Excel files", "*.xlsx *.xls")]
        )
        if file_path:
            self.target_file = file_path
            self.target_label.config(text=Path(file_path).name, bg="lightgreen")
            self.check_ready()
    
    def check_ready(self):
        if self.reference_file and self.target_file:
            self.process_btn.config(state="normal")
    
    def copy_cell(self, source_cell, target_cell):
        """Copy cell value and all formatting from source to target"""
        # Copy value
        target_cell.value = source_cell.value
        
        # Copy formatting
        if source_cell.has_style:
            target_cell.font = copy.copy(source_cell.font)
            target_cell.border = copy.copy(source_cell.border)
            target_cell.fill = copy.copy(source_cell.fill)
            target_cell.number_format = copy.copy(source_cell.number_format)
            target_cell.protection = copy.copy(source_cell.protection)
            target_cell.alignment = copy.copy(source_cell.alignment)
    
    def process_files(self):
        try:
            # Load workbooks
            ref_wb = load_workbook(self.reference_file)
            target_wb = load_workbook(self.target_file)
            
            # Get first sheets
            ref_ws = ref_wb.active
            target_ws = target_wb.active
            
            # Get headers from both sheets (assuming row 1)
            ref_headers = {}
            target_headers = {}
            
            for col_idx, col in enumerate(ref_ws.iter_cols(min_row=1, max_row=1), start=1):
                header_value = col[0].value
                if header_value:
                    ref_headers[header_value] = col_idx
            
            for col_idx, col in enumerate(target_ws.iter_cols(min_row=1, max_row=1), start=1):
                header_value = col[0].value
                if header_value:
                    target_headers[header_value] = col_idx
            
            # Create mapping of where each column should go
            column_mapping = {}  # old_position -> new_position
            new_position = 1
            
            # First, map columns that exist in reference
            for header in ref_headers.keys():
                if header in target_headers:
                    old_pos = target_headers[header]
                    column_mapping[old_pos] = new_position
                    new_position += 1
            
            # Then add extra columns not in reference
            for header, old_pos in target_headers.items():
                if header not in ref_headers:
                    column_mapping[old_pos] = new_position
                    new_position += 1
            
            # Create a new workbook to store reordered data
            from openpyxl import Workbook
            new_wb = Workbook()
            new_ws = new_wb.active
            new_ws.title = target_ws.title
            
            # Copy columns in the new order
            max_row = target_ws.max_row
            
            for old_col, new_col in column_mapping.items():
                old_letter = get_column_letter(old_col)
                new_letter = get_column_letter(new_col)
                
                # Copy column width
                if old_letter in target_ws.column_dimensions:
                    new_ws.column_dimensions[new_letter].width = target_ws.column_dimensions[old_letter].width
                
                # Copy all cells in this column
                for row in range(1, max_row + 1):
                    source_cell = target_ws.cell(row=row, column=old_col)
                    target_cell = new_ws.cell(row=row, column=new_col)
                    self.copy_cell(source_cell, target_cell)
            
            # Copy row heights
            for row in range(1, max_row + 1):
                if row in target_ws.row_dimensions:
                    new_ws.row_dimensions[row].height = target_ws.row_dimensions[row].height
            
            # Copy merged cells
            for merged_range in target_ws.merged_cells.ranges:
                # Find the new positions for the merged range
                min_col = merged_range.min_col
                max_col = merged_range.max_col
                
                if min_col in column_mapping and max_col in column_mapping:
                    new_min_col = column_mapping[min_col]
                    new_max_col = column_mapping[max_col]
                    
                    new_ws.merge_cells(
                        start_row=merged_range.min_row,
                        start_column=new_min_col,
                        end_row=merged_range.max_row,
                        end_column=new_max_col
                    )
            
            # Save the new file
            output_path = Path(self.target_file)
            output_file = output_path.parent / f"{output_path.stem}(已重新排列){output_path.suffix}"
            new_wb.save(output_file)
            
            # Prepare success message
            common_cols = [h for h in ref_headers.keys() if h in target_headers]
            missing_in_target = [h for h in ref_headers.keys() if h not in target_headers]
            extra_in_target = [h for h in target_headers.keys() if h not in ref_headers]
            
            msg = f"✓ Reordering complete!\n\nSaved to: {output_file.name}\n\nColumns reordered: {len(common_cols)}"
            if missing_in_target:
                msg += f"\n\n⚠ Columns in reference but not in target:\n{', '.join(missing_in_target)}"
            if extra_in_target:
                msg += f"\n\n⚠ Extra columns in target (kept at end):\n{', '.join(extra_in_target)}"
            
            messagebox.showinfo("Success", msg)
            
            # Close workbooks
            ref_wb.close()
            target_wb.close()
            new_wb.close()
            
        except Exception as e:
            messagebox.showerror("Error", f"An error occurred:\n{str(e)}")

if __name__ == "__main__":
    root = TkinterDnD.Tk()
    app = ExcelReorderApp(root)
    root.mainloop()
