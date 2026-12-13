import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
import subprocess
import sys
import webbrowser
from pathlib import Path
import shutil
import threading
import queue
import traceback
import bankspec
import paths
from backend_api.generation_runner import (
    ALL_TEMPLATES,
    BANK_FAMILY,
    TEMPLATE_ORDER,
    GenerationInputError,
    bank_for_template,
    detect_bank,
    run_generation,
)

BASE = paths.ROOT
DATA = paths.DATA
OUT = paths.OUT
TEMPLATES = paths.ROOT

# Option keys, bank mapping and template order live in the shared runner so the
# Tkinter window and the hosted PC agent cannot drift apart.

class QueueWriter:
    """File-like object that forwards pipeline output into the Tk log queue.

    Written text is split on newlines and each complete line is queued, so the
    Output Log fills up live while generate/render run instead of staying
    blank for the whole run.  The original stream is still written to, so a
    console launch keeps its log file behaviour.
    """
    def __init__(self, q, stream=None):
        self.q = q
        self.stream = stream
        self.buf = ''

    def write(self, s):
        if not s:
            return 0
        if self.stream is not None:
            try:
                self.stream.write(s)
            except Exception:
                pass
        self.buf += s
        while '\n' in self.buf:
            line, self.buf = self.buf.split('\n', 1)
            if line.strip():
                self.q.put(line.rstrip())
        return len(s)

    def flush(self):
        if self.buf.strip():
            self.q.put(self.buf.rstrip())
        self.buf = ''
        if self.stream is not None:
            try:
                self.stream.flush()
            except Exception:
                pass

    def isatty(self):
        return False


class MonsuFullUI:
    def __init__(self, root):
        self.root = root
        root.title("Monsu AI - Full Dynamic Statement Generator")
        root.geometry("800x700")
        root.minsize(700, 650)
        
        self.q = queue.Queue()
        self.proc = None
        
        main = ttk.Frame(root, padding="15")
        main.grid(row=0, column=0, sticky=(tk.W,tk.E,tk.N,tk.S))
        root.columnconfigure(0, weight=1)
        root.rowconfigure(0, weight=1)
        
        # Title
        ttk.Label(main, text="Monsu AI - Dynamic Statement Generator", font=('Arial', 14, 'bold')).grid(row=0, column=0, sticky=tk.W, pady=(0,15))
        
        # PDF Upload
        pdf_frame = ttk.LabelFrame(main, text="1) Upload PDF with Variables (optional)", padding="10")
        pdf_frame.grid(row=1, column=0, sticky=(tk.W,tk.E), pady=5)
        pdf_frame.columnconfigure(1, weight=1)
        
        ttk.Button(pdf_frame, text="Browse PDF", command=self.browse_pdf).grid(row=0, column=0, sticky=tk.W)
        self.pdf_path = tk.StringVar()
        ttk.Entry(pdf_frame, textvariable=self.pdf_path).grid(row=0, column=1, sticky=(tk.W,tk.E), padx=5)
        
        # Guiding Data
        data_frame = ttk.LabelFrame(main, text="2) Select Guiding Data (.ods / .xlsx) - from Monsu AI/Data", padding="10")
        data_frame.grid(row=2, column=0, sticky=(tk.W,tk.E), pady=5)
        data_frame.columnconfigure(1, weight=1)
        
        ttk.Button(data_frame, text="Browse Data File", command=self.browse_data).grid(row=0, column=0, sticky=tk.W)
        self.data_path = tk.StringVar()
        ttk.Entry(data_frame, textvariable=self.data_path).grid(row=0, column=1, sticky=(tk.W,tk.E), padx=5)
        ttk.Button(data_frame, text="Open Data Folder", command=lambda: self.open_path(DATA)).grid(row=0, column=2, padx=5)
        
        # Template Selection
        tpl_frame = ttk.LabelFrame(main, text="3) Choose Guiding Template (.ods)", padding="10")
        tpl_frame.grid(row=3, column=0, sticky=(tk.W,tk.E), pady=5)
        tpl_frame.columnconfigure(1, weight=1)
        
        self.tpl_var = tk.StringVar()
        tpl_combo = ttk.Combobox(tpl_frame, textvariable=self.tpl_var, state='readonly')
        # Only one entry per ledger family; V1/V2/V3 are chosen per data row.
        choices = [(self.template_label(entry), entry)
                   for entry in TEMPLATE_ORDER
                   if self.template_available(entry)]
        self._tpl_values = dict(choices)
        templates = [ALL_TEMPLATES] + [label for label, _ in choices]
        tpl_combo['values'] = templates
        if templates:
            tpl_combo.current(0)
        tpl_combo.grid(row=0, column=0, sticky=(tk.W,tk.E), columnspan=2)
        ttk.Button(tpl_frame, text="PDF Layout…", command=self.open_pdf_layout).grid(row=0, column=2, padx=5)
        ttk.Button(tpl_frame, text="Open Templates Folder", command=lambda: self.open_path(TEMPLATES)).grid(row=0, column=3, padx=5)
        
        # Actions
        action_frame = ttk.LabelFrame(main, text="4) Generate", padding="10")
        action_frame.grid(row=4, column=0, sticky=(tk.W,tk.E), pady=5)
        action_frame.columnconfigure(0, weight=1)
        action_frame.columnconfigure(1, weight=1)
        
        self.gen_btn = ttk.Button(action_frame, text="Generate Dynamic Statements (Preserve Layout + Unique Coherent Transactions)", command=self.generate)
        self.gen_btn.grid(row=0, column=0, columnspan=2, sticky=(tk.W,tk.E))
        
        ttk.Button(action_frame, text="Open Output Folder", command=lambda: self.open_path(OUT)).grid(row=1, column=0, sticky=(tk.W,tk.E), pady=(5,0), padx=(0,2))
        ttk.Button(action_frame, text="Open PDF Folder", command=lambda: self.open_path(OUT / "PDF")).grid(row=1, column=1, sticky=(tk.W,tk.E), pady=(5,0), padx=(2,0))
        self.pdf_btn = ttk.Button(action_frame, text="Export PDFs to Statements/PDF", command=self.export_pdfs)
        self.pdf_btn.grid(row=2, column=0, sticky=(tk.W,tk.E), pady=(5,0), padx=(0,2))
        ttk.Button(action_frame, text="Preview Latest PDF (Browser)", command=self.preview_pdf).grid(row=2, column=1, sticky=(tk.W,tk.E), pady=(5,0), padx=(2,0))
        
        # Log
        log_frame = ttk.LabelFrame(main, text="Output Log", padding="10")
        log_frame.grid(row=5, column=0, sticky=(tk.W,tk.E,tk.N,tk.S), pady=5)
        log_frame.columnconfigure(0, weight=1)
        log_frame.rowconfigure(0, weight=1)
        main.rowconfigure(5, weight=1)
        
        self.log = scrolledtext.ScrolledText(log_frame, wrap=tk.WORD, height=20)
        self.log.grid(row=0, column=0, sticky=(tk.W,tk.E,tk.N,tk.S))
        self.log.config(state='disabled')
        
        self.status = tk.StringVar(value="Ready")
        ttk.Label(main, textvariable=self.status).grid(row=6, column=0, sticky=tk.W, pady=(5,0))
        
        self.root.after(100, self.poll_queue)
    
    def log_msg(self, msg):
        self.log.config(state='normal')
        self.log.insert(tk.END, msg + '\n')
        self.log.see(tk.END)
        self.log.config(state='disabled')
    
    def poll_queue(self):
        while True:
            try:
                msg = self.q.get_nowait()
            except queue.Empty:
                break
            # Widget updates travel as tuples so the worker thread never
            # touches a widget directly (Tk calls off the main thread are
            # undefined behaviour and can freeze the window).
            if isinstance(msg, tuple):
                if msg[0] == 'status':
                    self.status.set(msg[1])
                elif msg[0] == 'done':
                    self.gen_btn.state(['!disabled'])
                elif msg[0] == 'pdf_done':
                    self.pdf_btn.state(['!disabled'])
                    self.gen_btn.state(['!disabled'])
                    total, failed, errors = msg[1], msg[2], msg[3]
                    if failed:
                        detail = '\n'.join(f'{name}: {error}'
                                           for name, error in errors)
                        self.status.set(f'PDF export: {total - failed} ok, '
                                        f'{failed} failed')
                        messagebox.showwarning(
                            'PDF export finished',
                            f'{total - failed} exported, {failed} failed.\n\n'
                            f'{detail}')
                    else:
                        self.status.set(f'PDF export complete: {total} PDF(s)')
                        messagebox.showinfo(
                            'PDF export complete',
                            f'{total} PDF(s) written to {OUT / "PDF"}')
                continue
            self.log_msg(msg)
        self.root.after(100, self.poll_queue)
    
    def open_path(self, p):
        try:
            if sys.platform == 'win32':
                subprocess.run(['explorer', str(p)])
            else:
                subprocess.run(['xdg-open', str(p)])
        except Exception as e:
            messagebox.showerror("Error", str(e))

    @staticmethod
    def template_label(entry):
        """Friendly combo-box text for a family label or standalone path."""
        if entry in bankspec.FAMILY_BY_LABEL:
            return entry
        return Path(entry).stem

    @staticmethod
    def template_available(entry):
        if entry in bankspec.FAMILY_BY_LABEL:
            return bool(bankspec.family_variant_paths(entry))
        return bankspec.resolve_path(entry) is not None

    def open_pdf_layout(self):
        """Edit per-variant page rows / paper size / scale for this template."""
        label = self.tpl_var.get() if hasattr(self, 'tpl_var') else None
        entry = None
        if label and label != ALL_TEMPLATES:
            entry = self._tpl_values.get(label, label)
        try:
            import pdf_layout_ui
            pdf_layout_ui.open_layout_dialog(self.root, family=entry)
        except Exception as exc:
            messagebox.showerror("PDF Layout",
                                 f"{type(exc).__name__}: {exc}")
    
    def preview_pdf(self):
        """Open the first available PDF from Statements/PDF in the default browser."""
        pdf_dir = OUT / "PDF"
        if not pdf_dir.exists():
            messagebox.showinfo("Preview", "No PDF folder found at Statements/PDF")
            return
        pdfs = [f for f in pdf_dir.iterdir() if f.suffix.lower() == '.pdf']
        if not pdfs:
            # Try the output folder directly
            pdfs = [f for f in OUT.iterdir() if f.suffix.lower() == '.pdf']
        if pdfs:
            pdfs.sort(key=lambda p: p.stat().st_mtime, reverse=True)
            chosen = str(pdfs[0])
            try:
                webbrowser.open(chosen)
                self.log_msg(f"Preview opened in browser: {pdfs[0].name}")
            except Exception as e:
                messagebox.showerror("Preview Error", str(e))
        else:
            messagebox.showinfo("Preview", "No PDFs found in Statements/ or Statements/PDF/")

    def export_pdfs(self):
        """Render the selected documents (or all) to Statements/PDF."""
        import pdf_export
        families = self._export_families()
        files = pdf_export.documents_for_families(families)
        if not files:
            messagebox.showinfo(
                'Export PDFs',
                'No generated .ods documents found in Statements/.\n'
                'Generate statements first.')
            return
        try:
            binary = pdf_export.soffice_executable()
        except Exception as exc:
            messagebox.showerror('PDF export', str(exc))
            return
        if not binary:
            messagebox.showerror(
                'LibreOffice not found',
                'PDF export needs LibreOffice.\n\n'
                'Install it, or set the MONSU_SOFFICE environment variable '
                'to the soffice(.com) binary.')
            return
        if len(files) > 40:
            minutes = len(files) * 30 / 60
            if not messagebox.askyesno(
                    'Export PDFs',
                    f'Export {len(files)} documents? LibreOffice takes about '
                    f'25-30 seconds each, so this may take ~{minutes:.0f} '
                    f'minutes.'):
                return
        scope = ', '.join(families) if families else 'all documents'
        self.pdf_btn.state(['disabled'])
        self.gen_btn.state(['disabled'])
        self.status.set(f'Exporting {len(files)} PDF(s)...')
        self.log_msg(f'Exporting {len(files)} PDF(s) to {OUT / "PDF"} '
                     f'({scope})')
        threading.Thread(target=self._export_worker, args=(files,),
                         daemon=True).start()

    def _export_families(self):
        """Bank family to export: template first, else selected data file."""
        label = self.tpl_var.get() if hasattr(self, 'tpl_var') else None
        entry = self._tpl_values.get(label, label) if label else None
        token = None
        if entry and entry != ALL_TEMPLATES:
            token = self.bank_for_template(entry)
        if not token:
            data_src = self.data_path.get() if hasattr(self, 'data_path') else ''
            if data_src:
                token = self.detect_bank(Path(data_src).name)
        return [BANK_FAMILY[token]] if token in BANK_FAMILY else None

    def _export_worker(self, files):
        """Run the (slow) LibreOffice export off the UI thread."""
        import pdf_export

        def progress(index, total, ods_path, pdf_path, error):
            name = Path(ods_path).name
            if error:
                self.q.put(f'  [{index}/{total}] FAILED {name}: {error}')
            else:
                self.q.put(f'  [{index}/{total}] {Path(pdf_path).name}')
            self.q.put(('status', f'Exporting PDFs {index}/{total}...'))

        try:
            results = pdf_export.export_batch(files, progress=progress)
            errors = [(Path(ods).name, error)
                      for ods, _pdf, error in results if error]
            exported = len(results) - len(errors)
            self.q.put(f'=== PDF EXPORT COMPLETE: {exported} exported, '
                       f'{len(errors)} failed ===')
            self.q.put(f'PDFs written to: {OUT / "PDF"}')
            self.q.put(('pdf_done', len(results), len(errors), errors[:5]))
        except BaseException as exc:
            self.q.put(f'PDF EXPORT FAILED: {type(exc).__name__}: {exc}')
            self.q.put(''.join(traceback.format_exception(exc)).rstrip())
            self.q.put(('pdf_done', 0, 1,
                        [('export', f'{type(exc).__name__}: {exc}')]))

    def browse_pdf(self):
        f = filedialog.askopenfilename(filetypes=[("PDF Files", "*.pdf")])
        if f:
            self.pdf_path.set(f)
            self.log_msg(f"PDF selected: {f}")
    
    def browse_data(self):
        # Half of the inputs are .xlsx (Mukuru, GoTyme, Capitec POP/Instant,
        # ABSA Statement, Nedbank POA), so an ODS-only filter hid them.
        f = filedialog.askopenfilename(initialdir=str(DATA), filetypes=[
            ("Guiding data", "*.ods *.xlsx"),
            ("ODS Files", "*.ods"),
            ("Excel Files", "*.xlsx"),
            ("All Files", "*.*"),
        ])
        if f:
            self.data_path.set(f)
            self.log_msg(f"Data file selected: {f}")
    
    def detect_bank(self, name):
        """Delegate to the shared runner so hosted jobs use the same mapping."""
        return detect_bank(name)

    def bank_for_template(self, tpl):
        """Delegate to the shared runner so hosted jobs use the same mapping."""
        return bank_for_template(tpl)

    @staticmethod
    def copy_data_if_needed(src):
        """Kept for the Tk flow; the shared runner now performs the copy."""
        return None

    def generate(self):
        # Read every Tk variable here, on the main thread: the worker must
        # only ever touch plain values and the queue.
        data_src = self.data_path.get() or None
        pdf_src = self.pdf_path.get() or None
        tpl_label = self.tpl_var.get() if hasattr(self, 'tpl_var') else None
        # The combo shows friendly family labels; map back to the picker
        # entry (a family label or a concrete standalone template path).
        tpl_file = self._tpl_values.get(tpl_label, tpl_label)

        self.gen_btn.state(['disabled'])
        self.status.set("Generating...")
        self.log.config(state='normal')
        self.log.delete('1.0', tk.END)
        self.log.config(state='disabled')

        threading.Thread(target=self._worker, args=(data_src, pdf_src, tpl_file),
                         daemon=True).start()

    def _worker(self, data_src, pdf_src, tpl_file):
        """Run generate + render off the UI thread.

        stdout/stderr are redirected into the log queue so every print() from
        the pipeline shows up live - otherwise the window sits silent for the
        whole run and reads as a hang. The pipeline itself now lives in the
        shared runner so hosted jobs execute the exact same code path.
        """
        real_out, real_err = sys.stdout, sys.stderr
        writer = QueueWriter(self.q, real_out)
        sys.stdout = sys.stderr = writer
        try:
            result = run_generation(
                data_key=None,
                template_key=tpl_file,
                pdf_key=None,
                log=self.q.put,
                export_pdfs=False,
                data_source=data_src,
                pdf_source=pdf_src,
            )
            summary = result.summary
            self.q.put(f"Generated {summary['generatedDocuments']} document(s)")
            problems = int(summary.get("pipelineProblems") or 0)
            if problems:
                self.q.put(f"=== FINISHED WITH {problems} PROBLEM(S) ===")
                self.q.put(('status', f'Done with {problems} problem(s)'))
            else:
                self.q.put("=== COMPLETE ===")
                self.q.put(('status', 'Ready'))
            self.q.put(f"Statements in: {OUT}")
        except GenerationInputError as exc:
            code = str(exc)
            self.q.put(f"FAILED: {code}")
            self.q.put(('status', 'Failed'))
        except BaseException as exc:
            self.q.put(f"FAILED: {type(exc).__name__}: {exc}")
            self.q.put(('status', 'Failed'))
        finally:
            try:
                writer.flush()
            finally:
                sys.stdout, sys.stderr = real_out, real_err
            # The pin is per-run: never let a previous dropdown choice affect a
            # later bulk run in the same process.
            bankspec.set_override(None)
            self.q.put(('done',))

def main():
    root = tk.Tk()
    app = MonsuFullUI(root)
    root.mainloop()

if __name__ == '__main__':
    main()
