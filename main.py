import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import os
from pathlib import Path
from docx import Document
import datetime
import shutil

class LabReportGenerator:
    def __init__(self, root):
        self.root = root
        self.root.title("Lab Report Generator")
        self.root.geometry("800x600")
        self.root.configure(bg='#f0f0f0')
        
        # Templates directory
        self.templates_dir = Path("templates")
        self.reports_dir = Path("reports")
        
        # Create reports directory if it doesn't exist
        self.reports_dir.mkdir(exist_ok=True)
        
        # Available test templates mapping
        self.test_templates = {
            "CBC": "CBC FORMATE.docx",
            "Blood Group": "blood group formate.docx",
            "Widal": "WIDAL TEST FORMATE.docx",
            "SGPT": "SGPT FORMATE.docx",
            "SGOT": "SGOT.docx",
            "Blood Sugar": "BLOOD SUGAR FORMAT.docx",
            "Blood Sugar Random": "Blood sugar random.docx",
            "Blood Urea": "BLOOD UREA FORMATE.docx",
            "Creatinine": "creatinine formate.docx",
            "Cholesterol": "CHOLESTROL FORMATE.docx",
            "Lipid Profile": "lipid profile formate.docx",
            "LFT": "LFT FORMATE.docx",
            "Kidney Function": "kidney function and hb1ac formate.docx",
            "HbA1c": "HbA1c test report.docx",
            "HB Sugar Creatinine": "HB SUGAR CREATININE FORMATE.docx",
            "Haemoglobin": "HAEMOGLOBIN FORMATE.docx",
            "ESR": "ESR TEST.docx",
            "CRP": "C R P TEST.docx",
            "ASO": "ASO.docx",
            "RA Factor": "r a factor.docx",
            "VDRL": "VDRL.docx",
            "HBsAg": "HBsAg.docx",
            "HIV": "HIV TEST.docx",
            "Dengue": "DENGUE TEST.docx",
            "Malaria": "RAPID MP FORMATE.docx",
            "Pregnancy": "PREGNANCY TEST.docx",
            "Urine Routine": "URINE ROUTINE FULL.docx",
            "Urine Culture": "URINE CULTURE FORMATE.docx",
            "Urine Culture Sterile": "URINE CULTURE STERILE FORMATE.docx",
            "Urine Sugar": "URINE SUGAR INDEX.docx",
            "Faecal Report": "FAECES REPORT.docx",
            "Serum Bilirubin": "SERUM BILIRUBIN FORMATE.docx",
            "Bilirubin Total": "BILIRUBIN TOTAL.docx",
            "Alkaline Phosphate": "ALKALINE PHOSPHATE.docx",
            "NA K CL": "NA K CL.docx",
            "Uric Acid": "URIC ACID.docx",
            "TC DC": "TC DC FORMATE.docx"
        }
        
        self.setup_ui()
        
    def setup_ui(self):
        # Main frame
        main_frame = ttk.Frame(self.root, padding="20")
        main_frame.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        
        # Configure grid weights
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(0, weight=1)
        main_frame.columnconfigure(1, weight=1)
        
        # Title
        title_label = ttk.Label(main_frame, text="Lab Report Generator", 
                               font=("Arial", 16, "bold"))
        title_label.grid(row=0, column=0, columnspan=2, pady=(0, 20))
        
        # Patient name input
        ttk.Label(main_frame, text="Patient Name:").grid(row=1, column=0, sticky=tk.W, pady=5)
        self.patient_name_var = tk.StringVar()
        patient_entry = ttk.Entry(main_frame, textvariable=self.patient_name_var, width=40)
        patient_entry.grid(row=1, column=1, sticky=(tk.W, tk.E), pady=5)
        
        # Test selection frame
        test_frame = ttk.LabelFrame(main_frame, text="Select Tests", padding="10")
        test_frame.grid(row=2, column=0, columnspan=2, sticky=(tk.W, tk.E, tk.N, tk.S), pady=10)
        test_frame.columnconfigure(0, weight=1)
        
        # Search frame
        search_frame = ttk.Frame(test_frame)
        search_frame.grid(row=0, column=0, sticky=(tk.W, tk.E), pady=(0, 10))
        search_frame.columnconfigure(1, weight=1)
        
        ttk.Label(search_frame, text="Search:").grid(row=0, column=0, sticky=tk.W, padx=(0, 5))
        self.search_var = tk.StringVar()
        self.search_var.trace('w', self.filter_tests)
        search_entry = ttk.Entry(search_frame, textvariable=self.search_var, width=30)
        search_entry.grid(row=0, column=1, sticky=(tk.W, tk.E))
        
        # Create scrollable frame for test checkboxes
        canvas = tk.Canvas(test_frame, height=300)
        scrollbar = ttk.Scrollbar(test_frame, orient="vertical", command=canvas.yview)
        self.scrollable_frame = ttk.Frame(canvas)
        
        self.scrollable_frame.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )
        
        canvas.create_window((0, 0), window=self.scrollable_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        
        # Test checkboxes
        self.test_vars = {}
        self.test_checkboxes = {}
        self.all_test_names = sorted(self.test_templates.keys())
        
        # Create all checkboxes initially
        self.create_test_checkboxes()
        
        canvas.grid(row=1, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        scrollbar.grid(row=1, column=1, sticky=(tk.N, tk.S))
        
        test_frame.rowconfigure(1, weight=1)
        
        # Buttons frame
        button_frame = ttk.Frame(main_frame)
        button_frame.grid(row=3, column=0, columnspan=2, pady=20)
        
        # Generate button
        generate_btn = ttk.Button(button_frame, text="Generate Report", 
                                 command=self.generate_report, style="Accent.TButton")
        generate_btn.pack(side=tk.LEFT, padx=5)
        
        # Clear button
        clear_btn = ttk.Button(button_frame, text="Clear Selection", 
                              command=self.clear_selection)
        clear_btn.pack(side=tk.LEFT, padx=5)
        
        # Open reports folder button
        open_folder_btn = ttk.Button(button_frame, text="Open Reports Folder", 
                                    command=self.open_reports_folder)
        open_folder_btn.pack(side=tk.LEFT, padx=5)
        
        # Status label
        self.status_var = tk.StringVar()
        self.status_var.set("Ready to generate reports")
        status_label = ttk.Label(main_frame, textvariable=self.status_var)
        status_label.grid(row=4, column=0, columnspan=2, pady=10)
    
    def create_test_checkboxes(self):
        """Create all test checkboxes"""
        # Clear existing checkboxes
        for widget in self.scrollable_frame.winfo_children():
            widget.destroy()
        
        self.test_vars = {}
        self.test_checkboxes = {}
        
        row = 0
        col = 0
        for test_name in self.all_test_names:
            var = tk.BooleanVar()
            self.test_vars[test_name] = var
            cb = ttk.Checkbutton(self.scrollable_frame, text=test_name, variable=var)
            cb.grid(row=row, column=col, sticky=tk.W, padx=5, pady=2)
            self.test_checkboxes[test_name] = cb
            
            col += 1
            if col > 2:  # 3 columns
                col = 0
                row += 1
    
    def filter_tests(self, *args):
        """Filter tests based on search text"""
        search_text = self.search_var.get().lower()
        
        if not search_text:
            # Show all tests
            for test_name, cb in self.test_checkboxes.items():
                cb.grid()
        else:
            # Hide/show tests based on search
            for test_name, cb in self.test_checkboxes.items():
                if search_text in test_name.lower():
                    cb.grid()
                else:
                    cb.grid_remove()
        
    def clear_selection(self):
        """Clear all test selections"""
        for var in self.test_vars.values():
            var.set(False)
        self.patient_name_var.set("")
        self.status_var.set("Selection cleared")
        
    def open_reports_folder(self):
        """Open the reports folder in file explorer"""
        import subprocess
        import platform
        
        reports_path = self.reports_dir.absolute()
        if platform.system() == "Windows":
            os.startfile(reports_path)
        elif platform.system() == "Darwin":  # macOS
            subprocess.run(["open", str(reports_path)])
        else:  # Linux
            subprocess.run(["xdg-open", str(reports_path)])
    
    def generate_report(self):
        """Generate the merged report"""
        patient_name = self.patient_name_var.get().strip()
        if not patient_name:
            messagebox.showerror("Error", "Please enter patient name")
            return
            
        # Get selected tests
        selected_tests = [test for test, var in self.test_vars.items() if var.get()]
        if not selected_tests:
            messagebox.showerror("Error", "Please select at least one test")
            return
            
        try:
            self.status_var.set("Generating report...")
            self.root.update()
            
            # Get template file paths
            template_files = []
            for test_name in selected_tests:
                template_file = self.test_templates[test_name]
                template_path = self.templates_dir / template_file
                if template_path.exists():
                    template_files.append(template_path)
                else:
                    messagebox.showwarning("Warning", f"Template file not found: {template_file}")
            
            if not template_files:
                messagebox.showerror("Error", "No valid template files found")
                return
            
            # Generate filename with timestamp
            timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
            filename = f"{patient_name}_{timestamp}.docx"
            filepath = self.reports_dir / filename
            
            # Ultra simple: Just copy the first file and append others
            merged_doc = Document(template_files[0])
            
            # Add other documents one by one
            for template_path in template_files[1:]:
                # Open the template
                template_doc = Document(template_path)
                
                # Skip the first few elements (header/formatting) and copy only the content
                # Skip first 3 elements which are usually headers
                elements_to_copy = template_doc.element.body[3:]
                
                # Copy only the content part (skip headers)
                for element in elements_to_copy:
                    merged_doc.element.body.append(element)
            
            # Save the merged document
            merged_doc.save(filepath)
            
            self.status_var.set(f"Report generated successfully: {filename}")
            messagebox.showinfo("Success", f"Report generated successfully!\nSaved as: {filename}")
            
        except Exception as e:
            error_msg = f"Error generating report: {str(e)}"
            self.status_var.set(error_msg)
            messagebox.showerror("Error", error_msg)

def main():
    root = tk.Tk()
    app = LabReportGenerator(root)
    root.mainloop()

if __name__ == "__main__":
    main()
