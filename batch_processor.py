#!/usr/bin/env python3
"""Batch processing for Monsu AI.

Runs the real generation pipeline **once per selected document family**, in
process, using the same module filters the full UI uses.  The previous version
spawned ``generate_transactions.py`` + ``render_statements.py`` for every file
it found in ``Data/``; each spawn ignored the scanned file, regenerated every
bank, and took minutes, so a batch of ten files ran the whole pipeline ten
times.

Only files registered in ``generate_transactions.BANKS`` are considered real
inputs, so ``*(populated).ods``, ``*.before-*`` backups and stray samples never
enter a batch.
"""
from __future__ import annotations

import sys
import threading
from pathlib import Path

# Generator label -> checkbox family shown in the UI.  Sub-families (ABSA
# Statement, Capitec POP/Instant, Nedbank POA) belong to their parent bank.
FAMILIES = {
    'FNB': 'FNB',
    'Nedbank': 'Nedbank',
    'Capitec': 'Capitec',
    'ABSA': 'ABSA',
    'GoTyme': 'GoTyme',
    'StandardBank': 'StandardBank',
    'Mukuru': 'Mukuru',
    'ABSA Statement': 'ABSA',
    'Capitec POP': 'Capitec',
    'Capitec Instant': 'Capitec',
    'Nedbank POA': 'Nedbank',
    'Sicknote': 'Sicknote',
    'Payslip': 'Payslip',
    'Matric Certificate': 'Matric Certificate',
    'SARS Tax Number': 'SARS Tax Number',
}


class _LogWriter:
    """File-like object that forwards pipeline output to the batch log."""

    def __init__(self, log):
        self.log = log
        self.buf = ''
        self.busy = False

    def write(self, text):
        if not text:
            return 0
        # Re-entrancy guard: a log callback may itself print(), which writes
        # back into this stream.  Forward only the outer line.
        if self.busy:
            return len(text)
        self.buf += text
        self.busy = True
        try:
            while '\n' in self.buf:
                line, self.buf = self.buf.split('\n', 1)
                if line.strip():
                    self.log(line.rstrip())
        finally:
            self.busy = False
        return len(text)

    def flush(self):
        text, self.buf = self.buf, ''
        if text.strip() and not self.busy:
            self.busy = True
            try:
                self.log(text.rstrip())
            finally:
                self.busy = False

    def isatty(self):
        return False


class BatchProcessor:
    """Process selected input files through generate + render."""

    def __init__(self, base_dir=None):
        import paths

        self.base_dir = Path(base_dir) if base_dir else paths.ROOT
        self.data_dir = paths.DATA
        self.output_dir = paths.OUT
        self.results = []
        self.success_count = 0
        self.failure_count = 0
        self.is_running = False
        self.stop_requested = False
        self.progress_callback = None
        self.log_callback = None
        self._console = None
        self._lock = threading.Lock()

    # -- pipeline access ----------------------------------------------------
    def _pipeline(self):
        if str(self.base_dir) not in sys.path:
            sys.path.insert(0, str(self.base_dir))
        import generate_transactions as gt
        import render_statements as rs
        return gt, rs

    def scan_data_directory(self):
        """Return the configured generator inputs that exist in Data/."""
        gt, _rs = self._pipeline()
        populated = getattr(gt, 'POPULATED_NAME', {})
        files = []
        if not self.data_dir.is_dir():
            return files
        for input_file, (label, _process) in gt.BANKS.items():
            path = self.data_dir / input_file
            if not path.is_file():
                continue
            files.append({
                'filename': input_file,
                'filepath': str(path),
                'bank': label,
                'family': FAMILIES.get(label, label),
                'populated': populated.get(
                    input_file, path.stem + ' (populated).ods'),
                'selected': True,
            })
        return files

    def _entry_for(self, item):
        """Normalise a scan entry, plain path or filename to a scan entry."""
        if isinstance(item, dict):
            entry = dict(item)
            entry.setdefault('filename', Path(entry.get('filepath', '')).name)
            entry.setdefault('filepath', str(self.data_dir / entry['filename']))
            if 'bank' not in entry or not entry['bank']:
                entry['bank'] = self._detect_label(entry['filename'])
            entry.setdefault('family', FAMILIES.get(entry['bank'], entry['bank']))
            entry.setdefault(
                'populated',
                entry['filename'].rsplit('.', 1)[0] + ' (populated).ods')
            entry.setdefault('selected', True)
            return entry
        name = Path(str(item)).name
        entry = next(
            (e for e in self.scan_data_directory() if e['filename'] == name),
            None)
        if entry is not None:
            return entry
        label = self._detect_label(name)
        return {
            'filename': name,
            'filepath': str(self.data_dir / name),
            'bank': label,
            'family': FAMILIES.get(label, label),
            'populated': name.rsplit('.', 1)[0] + ' (populated).ods',
            'selected': True,
        }

    def _detect_label(self, filename):
        """Best-effort generator label from a filename (longest token wins)."""
        gt, _rs = self._pipeline()
        upper = (filename or '').upper()
        for input_file, (label, _process) in gt.BANKS.items():
            if input_file.upper() == upper:
                return label
        best = None
        for input_file, (label, _process) in gt.BANKS.items():
            token = input_file.rsplit('.', 1)[0].upper()
            if token in upper and (best is None or len(token) > len(best[0])):
                best = (token, label)
        return best[1] if best else 'Unknown'

    def _detect_bank(self, filename):
        """Backwards-compatible alias: filename -> generator label."""
        return self._detect_label(filename)

    # -- one document family ------------------------------------------------
    def process_bank(self, entry):
        """Generate and render one document family."""
        entry = self._entry_for(entry)
        result = {
            'filename': entry['filename'],
            'filepath': entry['filepath'],
            'bank': entry['bank'],
            'family': entry['family'],
            'status': 'pending',
            'output_files': [],
            'errors': [],
        }
        self._log(f"Processing: {entry['bank']} ({entry['filename']})")

        gt, rs = self._pipeline()
        saved = {
            'gt_data': gt.DATA_DIR,
            'gt_filter': set(gt.BANK_FILTER),
            'rs_base': rs.BASE,
            'rs_data': rs.DATA,
            'rs_out': rs.OUT,
            'rs_template': rs.TEMPLATE_FILTER,
            'rs_job': rs.JOB_FILTER,
        }
        real_out, real_err = sys.stdout, sys.stderr
        self._console = real_out
        writer = _LogWriter(self._log)
        sys.stdout = sys.stderr = writer
        try:
            gt.DATA_DIR = str(self.data_dir)
            gt.BANK_FILTER = {entry['filename']}
            rs.BASE = str(self.base_dir)
            rs.DATA = str(self.data_dir)
            rs.OUT = str(self.output_dir)
            rs.TEMPLATE_FILTER = None
            rs.JOB_FILTER = entry['populated']

            self._log('  Step 1: generating variables...')
            gen_failures = list(gt.main() or [])

            self._log('  Step 2: rendering documents...')
            written = rs.main() or []
            render_failures = list(getattr(rs, 'LAST_FAILURES', []))

            failures = gen_failures + render_failures
            result['output_files'] = [str(path) for path in written]
            if failures:
                result['status'] = 'failed'
                result['errors'].extend(failures)
                self.failure_count += 1
                self._log(f"  FAILED: {len(failures)} problem(s)")
                for problem in failures[:5]:
                    self._log(f"    - {problem}")
            elif not written:
                result['status'] = 'no_output'
                result['errors'].append('pipeline produced no documents')
                self.failure_count += 1
                self._log('  FAILED: pipeline produced no documents')
            else:
                result['status'] = 'success'
                self.success_count += 1
                self._log(f"  SUCCESS: {len(written)} document(s) generated")
        except Exception as exc:
            result['status'] = 'error'
            result['errors'].append(f'{type(exc).__name__}: {exc}')
            self.failure_count += 1
            self._log(f"  FAILED: {type(exc).__name__}: {exc}")
        finally:
            writer.flush()
            sys.stdout, sys.stderr = real_out, real_err
            self._console = None
            gt.DATA_DIR = saved['gt_data']
            gt.BANK_FILTER = saved['gt_filter']
            rs.BASE = saved['rs_base']
            rs.DATA = saved['rs_data']
            rs.OUT = saved['rs_out']
            rs.TEMPLATE_FILTER = saved['rs_template']
            rs.JOB_FILTER = saved['rs_job']
            try:
                import bankspec
                bankspec.set_override(None)
            except Exception:
                pass
        return result

    # -- selection ----------------------------------------------------------
    def process_all(self, file_list=None):
        """Process the selected files, running each distinct family once."""
        with self._lock:
            self.results = []
            self.success_count = 0
            self.failure_count = 0
            self.is_running = True
            self.stop_requested = False

            items = self.scan_data_directory() if file_list is None else file_list
            entries = [self._entry_for(item) for item in items]
            if not entries:
                self.results.append({
                    'filename': 'No files found',
                    'status': 'info',
                    'message': 'No input files found in Data directory',
                    'bank': '',
                    'output_files': [],
                    'errors': [],
                })
                self.is_running = False
                return self.results

            # One pipeline run per family, not per discovered file.
            unique = {}
            for entry in entries:
                unique.setdefault(entry['bank'], entry)

            total = len(unique)
            for index, entry in enumerate(unique.values(), 1):
                if self.stop_requested:
                    break
                result = self.process_bank(entry)
                self.results.append(result)
                if self.progress_callback:
                    self.progress_callback(int(index / total * 100), result)

            self.is_running = False
            return self.results

    def stop(self):
        """Request stop after the family currently running finishes."""
        self.stop_requested = True

    def get_summary(self):
        return {
            'total': self.success_count + self.failure_count,
            'successes': self.success_count,
            'failures': self.failure_count,
            'outputs': sum(len(r.get('output_files', [])) for r in self.results),
            'details': self.results,
        }

    def _log(self, message):
        if self.log_callback:
            self.log_callback(message)
            return
        stream = self._console or sys.__stdout__
        try:
            stream.write(str(message) + '\n')
        except Exception:
            pass
