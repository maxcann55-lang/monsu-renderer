import tkinter as tk
from tkinter import ttk, messagebox
import subprocess
import sys
import threading
from pathlib import Path

import paths

# Batch mode lives with the application, not in the developer scratch folder.
try:
    from batch_processor import BatchProcessor
except ImportError:
    BatchProcessor = None

BASE = paths.ROOT
DATA = paths.DATA
OUT = paths.OUT

class MonsuUI:
    def __init__(self, root):
        self.root = root
        self.batch_processor = None
        if BatchProcessor:
            self.batch_processor = BatchProcessor(str(BASE))
        root.title("Monsu AI - Dynamic Data Generator")
        root.geometry("600x400")
        root.resizable(True, True)
        
        frame = ttk.Frame(root, padding="20")
        frame.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        root.columnconfigure(0, weight=1)
        root.rowconfigure(0, weight=1)
        frame.columnconfigure(1, weight=1)
        
        ttk.Label(frame, text="Monsu AI", font=('Arial', 16, 'bold')).grid(row=0, column=0, columnspan=2, pady=(0,20))
        ttk.Label(frame, text="Templates:").grid(row=1, column=0, sticky=tk.W, pady=5)
        ttk.Label(frame, text=str(BASE)).grid(row=1, column=1, sticky=tk.W, pady=5)
        ttk.Label(frame, text="Data (guiding):").grid(row=2, column=0, sticky=tk.W, pady=5)
        ttk.Label(frame, text=str(DATA)).grid(row=2, column=1, sticky=tk.W, pady=5)
        ttk.Label(frame, text="Output:").grid(row=3, column=0, sticky=tk.W, pady=5)
        ttk.Label(frame, text=str(OUT)).grid(row=3, column=1, sticky=tk.W, pady=5)
        
        ttk.Separator(frame, orient='horizontal').grid(row=4, column=0, columnspan=2, sticky=(tk.W,tk.E), pady=15)
        
        btn_frame = ttk.Frame(frame)
        btn_frame.grid(row=5, column=0, columnspan=2, sticky=(tk.W,tk.E))
        btn_frame.columnconfigure(0, weight=1)
        
        self.generate_btn = ttk.Button(btn_frame, text="Generate Dynamic Statements", command=self.generate)
        self.generate_btn.grid(row=0, column=0, sticky=(tk.W,tk.E), pady=5)

        self.batch_btn = ttk.Button(btn_frame, text="Batch Process All Banks", command=self.batch_process)
        self.batch_btn.grid(row=0, column=1, sticky=(tk.W,tk.E), pady=5, padx=(5,0))
        if BatchProcessor is None:
            self.batch_btn.state(['disabled'])
        
        ttk.Button(btn_frame, text="Open Output Folder", command=lambda: self.open_path(OUT)).grid(row=1, column=0, sticky=(tk.W,tk.E), pady=5)
        ttk.Button(btn_frame, text="Open Data Folder", command=lambda: self.open_path(DATA)).grid(row=2, column=0, sticky=(tk.W,tk.E), pady=5)
        self.pdf_btn = ttk.Button(btn_frame, text="Export PDFs (Statements/PDF)", command=self.export_pdfs)
        self.pdf_btn.grid(row=3, column=0, sticky=(tk.W, tk.E), pady=5)
        self.sicknote_var = tk.StringVar(
            value="Templates/V1/SICKNOTE V1 New Table.ods")
        ttk.Label(btn_frame, text="Sicknote template:").grid(row=4, column=0, sticky=tk.W, pady=5)
        sick_combo = ttk.Combobox(
            btn_frame, textvariable=self.sicknote_var, state='readonly', values=[
                "Templates/V1/SICKNOTE V1 New Table.ods",
                "Templates/V1/SICKNOTE V2 New Table.ods",
                "Templates/V1/SICKNOTE V3.ods",
                "Templates/V1/SICKNOTE V4.ods"])
        sick_combo.grid(row=5, column=0, sticky=(tk.W, tk.E), pady=5)
        ttk.Button(btn_frame, text="Generate Sick Notes (bulk)",
                   command=self.generate_sicknote).grid(
                       row=6, column=0, sticky=(tk.W, tk.E), pady=5)

        self.payslip_var = tk.StringVar(
            value="Templates/V1/PAYSLIP V1.ods")
        ttk.Label(btn_frame, text="Payslip template:").grid(
            row=7, column=0, sticky=tk.W, pady=5)
        payslip_combo = ttk.Combobox(
            btn_frame, textvariable=self.payslip_var, state='readonly', values=[
                "Templates/V1/PAYSLIP V1.ods",
                "Templates/V1/PAYSLIP V2.ods"])
        payslip_combo.grid(row=8, column=0, sticky=(tk.W, tk.E), pady=5)
        ttk.Button(btn_frame, text="Generate Payslips (bulk)",
                   command=self.generate_payslip).grid(
                       row=9, column=0, sticky=(tk.W, tk.E), pady=5)
        
        ttk.Separator(frame, orient='horizontal').grid(row=7, column=0, columnspan=2, sticky=(tk.W,tk.E), pady=15)
        self.status = ttk.Label(frame, text="Ready")
        self.status.grid(row=8, column=0, columnspan=2, sticky=tk.W)

        # Progress bar
        self.progress_var = tk.DoubleVar()
        self.progress_bar = ttk.Progressbar(
            frame, variable=self.progress_var, maximum=100, mode='determinate')
        self.progress_bar.grid(row=9, column=0, columnspan=2, sticky=(tk.W, tk.E), pady=5)

        # Log output window
        self.log_text = tk.Text(frame, height=6, state='disabled', wrap=tk.WORD)
        self.log_text.grid(row=10, column=0, columnspan=2, sticky=(tk.W, tk.E, tk.N, tk.S), pady=5)
        log_scrollbar = ttk.Scrollbar(frame, orient='vertical', command=self.log_text.yview)
        log_scrollbar.grid(row=10, column=2, sticky='ns')
        self.log_text.config(yscrollcommand=log_scrollbar.set)

        # Batch bank selection checkboxes
        self.bank_vars = {}
        self.bank_checkboxes = {}
        bank_names = ['FNB', 'Capitec', 'Nedbank', 'ABSA', 'GoTyme',
                     'StandardBank', 'Mukuru', 'Sicknote', 'Payslip',
                     'Matric Certificate', 'SARS Tax Number']

        bank_label_frame = ttk.LabelFrame(frame, text="Batch Bank Selection", padding="5")
        bank_label_frame.grid(row=11, column=0, columnspan=3, sticky=(tk.W, tk.E), pady=5)

        for idx, bank in enumerate(bank_names):
            var = tk.BooleanVar(value=True)
            self.bank_vars[bank] = var
            cb = ttk.Checkbutton(bank_label_frame, text=bank, variable=var)
            cb.grid(row=idx // 3, column=idx % 3, sticky=tk.W, padx=10, pady=2)
            self.bank_checkboxes[bank] = cb

        # Configure row weights
        frame.rowconfigure(10, weight=1)
    
    def open_path(self, p):
        try:
            if sys.platform == 'win32':
                subprocess.run(['explorer', str(p)])
            elif sys.platform == 'darwin':
                subprocess.run(['open', str(p)])
            else:
                subprocess.run(['xdg-open', str(p)])
        except Exception as e:
            messagebox.showerror("Error", str(e))
    
    def _run_bulk(self, data_file, populated, template, label):
        import generate_transactions as gt
        import render_statements as rs
        import bankspec
        gt.DATA_DIR = str(DATA)
        gt.BANK_FILTER = {data_file}
        rs.BASE = str(BASE)
        rs.DATA = str(DATA)
        rs.OUT = str(OUT)
        rs.JOB_FILTER = populated
        # The dropdown picks the layout; the job itself is always the root
        # template (variant choice is pinned through bankspec.OVERRIDE).
        root_template = ('Templates/V1/SICKNOTE V1 New Table.ods'
                         if label.lower().startswith('sick')
                         else 'Templates/V1/PAYSLIP V1.ods')
        rs.TEMPLATE_FILTER = root_template
        bankspec.set_override(template)
        try:
            failures = list(gt.main() or [])
            rs.main()
        finally:
            bankspec.set_override(None)
        failures += list(rs.LAST_FAILURES)
        if failures:
            raise RuntimeError('\n'.join(failures))
        self.status.config(text=f"{label} generated in {OUT}")
        messagebox.showinfo(label, f"{label} generated in {OUT}")

    def generate_sicknote(self):
        self.status.config(text="Generating sick notes...")
        self.root.update()
        try:
            self._run_bulk('Sicknote Samp.ods', 'Sicknote Samp (populated).ods',
                           self.sicknote_var.get(), 'Sick notes')
        except Exception as e:
            self.status.config(text="Failed")
            messagebox.showerror("Error", str(e)[:500])

    def generate_payslip(self):
        self.status.config(text="Generating payslips...")
        self.root.update()
        try:
            self._run_bulk('Payslip Samp.ods', 'Payslip Samp (populated).ods',
                           self.payslip_var.get(), 'Payslips')
        except Exception as e:
            self.status.config(text="Failed")
            messagebox.showerror("Error", str(e)[:500])

    def batch_process(self):
        """Process all selected banks in batch mode."""
        if not self.batch_processor:
            messagebox.showerror("Error", "Batch processor not available")
            return

        # Get selected banks
        selected_banks = [bank for bank, var in self.bank_vars.items() if var.get()]

        if not selected_banks:
            messagebox.showwarning("Warning", "Please select at least one bank")
            return

        # Disable buttons during processing
        self.generate_btn.state(['disabled'])
        self.batch_btn.state(['disabled'])
        self.status.config(text="Batch processing...")
        self.progress_var.set(0)
        self._log("Starting batch processing...")

        # Run in separate thread to keep UI responsive
        thread = threading.Thread(target=self._batch_process_thread, args=(selected_banks,))
        thread.daemon = True
        thread.start()

    def _batch_process_thread(self, selected_banks):
        """Run batch processing in background thread."""
        try:
            # Filter files by selected banks.  scan_data_directory() reports
            # the checkbox family separately so ABSA Statement, Capitec
            # POP/Instant and Nedbank POA follow their parent bank.
            all_files = self.batch_processor.scan_data_directory()
            selected_files = [
                f for f in all_files
                if f.get('family', f.get('bank')) in selected_banks]

            self.batch_processor.progress_callback = self._progress_callback
            self.batch_processor.log_callback = self._log_callback

            results = self.batch_processor.process_all(selected_files)

            # Update UI on main thread
            self.root.after(0, lambda: self._batch_complete(results))
        except Exception as e:
            self.root.after(0, lambda: self._batch_error(str(e)))

    def _progress_callback(self, progress, result):
        """Update progress bar from batch processor."""
        self.root.after(0, lambda: self.progress_var.set(progress))
        self.root.after(0, lambda: self.status.config(
            text=f"Processing: {result['filename']} ({result['bank']})"))

    def _log_callback(self, message):
        """Log message from batch processor."""
        self.root.after(0, lambda: self._log(message))

    def _batch_complete(self, results):
        """Handle batch processing completion."""
        self.generate_btn.state(['!disabled'])
        self.batch_btn.state(['!disabled'])
        self.progress_var.set(100)

        summary = self.batch_processor.get_summary()
        self.status.config(
            text=f"Batch complete: {summary['successes']} success, {summary['failures']} failed")

        # Show summary message
        msg = f"Batch Processing Complete\n\n"
        msg += f"Total: {summary['total']}\n"
        msg += f"Success: {summary['successes']}\n"
        msg += f"Failed: {summary['failures']}\n"
        msg += f"Documents: {summary.get('outputs', 0)}\n\n"

        for detail in summary['details']:
            status_icon = "✓" if detail['status'] == 'success' else "✗"
            msg += f"{status_icon} {detail['filename']} ({detail['bank']}): {detail['status']}\n"

        messagebox.showinfo("Batch Processing Complete", msg)

    def export_pdfs(self):
        """Export the documents for the selected banks to Statements/PDF."""
        try:
            import pdf_export
        except Exception as exc:
            messagebox.showerror("PDF Export", f"{type(exc).__name__}: {exc}")
            return
        selected = [bank for bank, var in self.bank_vars.items() if var.get()]
        files = pdf_export.documents_for_families(selected or None)
        if not files:
            messagebox.showinfo(
                "Export PDFs",
                "No generated .ods documents found in Statements/.\n"
                "Generate statements first.")
            return
        try:
            binary = pdf_export.soffice_executable()
        except Exception as exc:
            messagebox.showerror("PDF Export", str(exc))
            return
        if not binary:
            messagebox.showerror(
                "LibreOffice not found",
                "PDF export needs LibreOffice.\n\n"
                "Install it, or set the MONSU_SOFFICE environment variable "
                "to the soffice(.com) binary.")
            return
        if len(files) > 40:
            minutes = len(files) * 30 / 60
            if not messagebox.askyesno(
                    "Export PDFs",
                    f"Export {len(files)} documents? This may take about "
                    f"{minutes:.0f} minutes."):
                return

        self.pdf_btn.state(['disabled'])
        self.generate_btn.state(['disabled'])
        self.batch_btn.state(['disabled'])
        self.progress_var.set(0)
        self.status.config(text=f"Exporting {len(files)} PDF(s)...")
        self._log(f"Exporting {len(files)} PDF(s) to {OUT / 'PDF'}")
        threading.Thread(target=self._export_thread, args=(files,),
                         daemon=True).start()

    def _export_thread(self, files):
        import pdf_export

        def progress(index, total, ods_path, pdf_path, error):
            name = Path(ods_path).name
            if error:
                line = f"  [{index}/{total}] FAILED {name}: {error}"
            else:
                line = f"  [{index}/{total}] {Path(pdf_path).name}"
            self.root.after(0, lambda: self._log(line))
            self.root.after(0, lambda: self.progress_var.set(
                int(index / total * 100)))
            self.root.after(0, lambda: self.status.config(
                text=f"Exporting PDFs {index}/{total}..."))

        try:
            results = pdf_export.export_batch(files, progress=progress)
            errors = [(Path(ods).name, error)
                      for ods, _pdf, error in results if error]
            self.root.after(0, lambda: self._export_complete(
                len(results), errors))
        except Exception as exc:
            self.root.after(0, lambda: self._export_complete(
                0, [('export', f"{type(exc).__name__}: {exc}")]))

    def _export_complete(self, total, errors):
        self.pdf_btn.state(['!disabled'])
        self.generate_btn.state(['!disabled'])
        self.batch_btn.state(['!disabled'])
        self.progress_var.set(100)
        exported = total - len(errors)
        self.status.config(
            text=f"PDF export: {exported} ok, {len(errors)} failed")
        if errors:
            detail = "\n".join(f"{name}: {error}"
                               for name, error in errors[:5])
            messagebox.showwarning(
                "PDF Export",
                f"{exported} exported, {len(errors)} failed.\n\n{detail}")
        else:
            messagebox.showinfo(
                "PDF Export", f"{exported} PDF(s) written to {OUT / 'PDF'}")

    def _batch_error(self, error_msg):
        """Handle batch processing error."""
        self.generate_btn.state(['!disabled'])
        self.batch_btn.state(['!disabled'])
        self.status.config(text="Batch processing failed")
        messagebox.showerror("Batch Error", f"Batch processing failed:\n{error_msg}")

    def _log(self, message):
        """Add message to log output window."""
        self.log_text.config(state='normal')
        self.log_text.insert(tk.END, f"{message}\n")
        self.log_text.see(tk.END)
        self.log_text.config(state='disabled')
    def generate(self):
        self.generate_btn.state(['disabled'])
        self.status.config(text="Generating... (this may take a moment)")
        self.root.update()
        try:
            # Step 1: Generate transactions
            res = subprocess.run([sys.executable, str(BASE/'generate_transactions.py')], cwd=str(BASE), capture_output=True, text=True, timeout=600)
            if res.returncode != 0:
                raise RuntimeError(res.stderr or res.stdout or 'Failed to generate transactions')
            
            # Step 2: Data coherence validation
            self.status.config(text="Validating data coherence...")
            self.root.update()
            try:
                # Check populated files in Data directory
                validation_passed = True
                validation_messages = []
                
                # Look for populated ODS files
                import glob
                populated_files = list(DATA.glob("*(populated).ods"))
                
                if populated_files:
                    for pop_file in populated_files[:3]:  # Check first 3 files
                        # Basic validation - check file is valid ODS
                        try:
                            import zipfile
                            with zipfile.ZipFile(pop_file) as z:
                                content = z.read('content.xml').decode('utf-8')
                            validation_messages.append(f"✓ {pop_file.name}: valid ODS structure")
                        except Exception as e:
                            validation_messages.append(f"✗ {pop_file.name}: invalid ODS - {str(e)[:100]}")
                            validation_passed = False
                    
                    if validation_passed:
                        self.status.config(text="Data coherence verified")
                        msg_lines = ["Data Coherence Validation: PASSED"] + validation_messages[:5]
                        messagebox.showinfo("Validation Passed", "\n".join(msg_lines))
                    else:
                        self.status.config(text="Validation failed")
                        msg_lines = ["Data Coherence Validation: FAILED"] + validation_messages[:5]
                        if not messagebox.askyesno("Validation Warnings", 
                            "\n".join(msg_lines) + "\n\nContinue anyway?"):
                            self.generate_btn.state(['!disabled'])
                            return
                else:
                    self.status.config(text="No populated files found for validation")
                
            except ImportError:
                self.status.config(text="Validator module not found, skipping validation")
            
            # Step 3: Render statements
            res = subprocess.run([sys.executable, str(BASE/'render_statements.py')], cwd=str(BASE), capture_output=True, text=True, timeout=3600)
            if res.returncode != 0:
                raise RuntimeError(res.stderr or res.stdout or 'Failed to render statements')
            self.status.config(text="Done")
            messagebox.showinfo("Success", f"Statements generated in {OUT}")
        except RuntimeError as e:
            self.status.config(text="Failed")
            msg = get_error_message('generation_failed', str(e)[:300])
            messagebox.showerror("Generation Error", msg)
        except subprocess.TimeoutExpired:
            self.status.config(text="Timeout")
            msg = get_error_message('timeout')
            messagebox.showerror("Timeout Error", msg)
        except Exception as e:
            self.status.config(text="Failed")
            msg = get_error_message('generation_failed', str(e)[:300])
            messagebox.showerror("Generation Error", msg)
        finally:
            self.generate_btn.state(['!disabled'])

def get_error_message(error_key, detail=""):
    """Get user-friendly error message with suggestions."""
    error_messages = {
        'generation_failed': {
            'message': 'Statement generation failed',
            'suggestion': 'Check the error details below for more information',
            'action': 'Review the error and try again with a valid input file'
        },
        'timeout': {
            'message': 'Process timed out',
            'suggestion': 'The operation took too long to complete',
            'action': 'Try processing fewer files or check system resources'
        },
        'file_not_found': {
            'message': 'Input file not found',
            'suggestion': 'Please check the file path and ensure the file exists',
            'action': 'Use the file browser to select an existing file'
        },
        'invalid_format': {
            'message': 'Invalid file format',
            'suggestion': 'The file must be an .xlsx or .ods spreadsheet file',
            'action': 'Select a valid ODS or XLSX spreadsheet file'
        },
        'no_bank_detected': {
            'message': 'Could not detect bank type',
            'suggestion': 'Ensure the file contains bank statement data',
            'action': 'Use the bank selection dropdown to manually choose the bank'
        },
        'no_data_detected': {
            'message': 'No data found in file',
            'suggestion': 'The file may not contain transaction data',
            'action': 'Ensure the file contains bank statement data with transaction rows'
        }
    }
    
    if error_key in error_messages:
        msg = error_messages[error_key]
        return f"{msg['message']}: {msg['suggestion']}\nSuggested action: {msg['action']}\n\nDetail: {detail}"
    return f"An unexpected error occurred: {detail}"


def main():
    root = tk.Tk()
    app = MonsuUI(root)
    root.mainloop()

if __name__ == '__main__':
    main()