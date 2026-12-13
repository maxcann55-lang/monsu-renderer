"""Per-template-variant PDF page layout editor.

Choose one template (for example ``Mukuru New Table``), pick its V1/V2/V3
layout, then set the page size, text scale and the logical rows that start a
new page.  Plans are saved to ``pdf_layouts.json`` keyed by the relative
template path, so every generated statement that used that variant inherits
the same layout automatically (see :func:`pdf_export.spec_for`).

The right-hand pane renders real LibreOffice pages for the selected sample, so
the page breaks and scale are visible before saving.  Auto-fit suggests breaks
from the template's row heights, and Save validates the plan against the
sample's actual PDF (page count, page size and a last-page anchor).
"""
from __future__ import annotations

import io
import queue
import re
import threading
import tkinter as tk
from tkinter import messagebox, ttk
from pathlib import Path

from PIL import Image, ImageTk

import bankspec
import pdf_export


PAGE_MARK = 'PAGE'

# A bare spreadsheet range like ``A1:J83`` (qualified sheet names are accepted
# too; the sheet prefix is validated separately).
_RANGE_RE = re.compile(r'^[A-Za-z]{1,3}\d+(?::[A-Za-z]{1,3}\d+)?$')


def _variant_label(rel):
    """V1/V2/V3 label for a template path (folder name wins)."""
    path = Path(rel)
    folder = path.parent.name
    if folder.upper() in ('V1', 'V2', 'V3', 'V4'):
        return folder.upper()
    stem = path.stem
    tail = stem.split()[-1].lower()
    if tail in ('v2', 'v3', 'v4'):
        return tail.upper()
    return 'V1'


def _trim(text, limit=80):
    text = ' '.join(str(text).split())
    return text if len(text) <= limit else text[:limit - 1] + '…'


def _num(value):
    """Compact number text for entries (595.28, not 595.2800)."""
    text = f'{float(value):.4f}'.rstrip('0').rstrip('.')
    return text or '0'


def families():
    """User-facing families that own more than one template variant."""
    labels = list(bankspec.FAMILY_LABELS.values())
    for extra in bankspec.DOCUMENT_VARIANTS:
        resolved = [bankspec.resolve_path(p) for p in extra]
        resolved = [str(p) for p in resolved if p is not None]
        if resolved:
            labels.append(bankspec.base_name(extra[0]))
    return labels


def variants_for(family):
    """Relative template paths belonging to *family* (or a concrete path)."""
    if family in bankspec.FAMILY_BY_LABEL:
        return list(bankspec.TEMPLATE_VARIANTS[bankspec.FAMILY_BY_LABEL[family]])
    if family in families():
        for group in bankspec.DOCUMENT_VARIANTS:
            if bankspec.base_name(group[0]) == family:
                return list(group)
    # A concrete template path: use its V1/V2/V3 siblings when we can find
    # them, otherwise just that one file.
    kind = bankspec.family_for(family)
    if kind is not None:
        return list(bankspec.TEMPLATE_VARIANTS[kind])
    stem = bankspec.base_name(family)
    for group in bankspec.DOCUMENT_VARIANTS:
        if bankspec.base_name(group[0]) == stem:
            return list(group)
    return [str(family)]


class PdfLayoutDialog:
    def __init__(self, parent, family=None):
        self.win = tk.Toplevel(parent)
        self.win.title('PDF Page Layout — per template variant')
        self.win.geometry('980x680')
        self.win.minsize(820, 560)
        self.win.transient(parent)

        self.rows = []
        self.breaks = set()
        self.dirty = False
        self._loading = False
        self._variant_paths = {}
        self._loaded_label = ''
        self.template_path = ''
        self._sample_paths = {}
        self._preview_after = None
        self._preview_generation = 0
        self._preview_queue = queue.Queue()
        self._validation_queue = queue.Queue()
        self._validation_token = 0
        self._poll_id = None
        self._photos = []
        self._preview_pages = []
        self._last_canvas_width = 0
        self._syncing_scale = False
        self.validation_text = ''

        frame = ttk.Frame(self.win, padding=12)
        frame.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        self.win.columnconfigure(0, weight=1)
        self.win.rowconfigure(0, weight=1)
        frame.columnconfigure(0, weight=1)
        frame.rowconfigure(3, weight=1)

        ttk.Label(frame, text='PDF Page Layout',
                  font=('Arial', 13, 'bold')).grid(
            row=0, column=0, sticky=tk.W, pady=(0, 8))

        # ---------------------------------------------------------- selector
        top = ttk.LabelFrame(frame, text='Template variant', padding='8')
        top.grid(row=1, column=0, sticky=(tk.W, tk.E), pady=4)
        top.columnconfigure(1, weight=1)

        ttk.Label(top, text='Family:').grid(row=0, column=0, sticky=tk.W)
        self.family_var = tk.StringVar()
        self.family_combo = ttk.Combobox(top, textvariable=self.family_var,
                                         state='readonly',
                                         values=families())
        self.family_combo.grid(row=0, column=1, sticky=(tk.W, tk.E), padx=6)

        ttk.Label(top, text='Variant:').grid(row=0, column=2, sticky=tk.W,
                                             padx=(10, 0))
        self.variant_var = tk.StringVar()
        self.variant_combo = ttk.Combobox(top, textvariable=self.variant_var,
                                          state='readonly', width=8)
        self.variant_combo.grid(row=0, column=3, sticky=tk.W, padx=6)

        self.tpl_label = ttk.Label(top, text='', foreground='#555')
        self.tpl_label.grid(row=1, column=0, columnspan=4, sticky=tk.W,
                            pady=(6, 0))

        # ------------------------------------------------------------ paper
        paper = ttk.LabelFrame(frame, text='Page size, scale and margins',
                               padding='8')
        paper.grid(row=2, column=0, sticky=(tk.W, tk.E), pady=4)
        for col in range(8):
            paper.columnconfigure(col, weight=0)
        paper.columnconfigure(7, weight=1)

        ttk.Label(paper, text='Paper:').grid(row=0, column=0, sticky=tk.W)
        self.paper_var = tk.StringVar(value='Custom')
        self.paper_combo = ttk.Combobox(paper, textvariable=self.paper_var,
                                        state='readonly',
                                        values=list(pdf_export.PAPER_SIZES))
        self.paper_combo.grid(row=0, column=1, sticky=tk.W, padx=6)

        ttk.Label(paper, text='Width (pt):').grid(row=0, column=2, sticky=tk.W,
                                                  padx=(12, 0))
        self.width_var = tk.StringVar()
        ttk.Entry(paper, textvariable=self.width_var, width=10).grid(
            row=0, column=3, sticky=tk.W, padx=6)

        ttk.Label(paper, text='Height (pt):').grid(row=0, column=4,
                                                   sticky=tk.W, padx=(12, 0))
        self.height_var = tk.StringVar()
        ttk.Entry(paper, textvariable=self.height_var, width=10).grid(
            row=0, column=5, sticky=tk.W, padx=6)

        ttk.Label(paper, text='Scale %:').grid(row=0, column=6, sticky=tk.W,
                                               padx=(12, 0))
        self.scale_auto = tk.BooleanVar(value=True)
        ttk.Checkbutton(paper, text='Auto', variable=self.scale_auto,
                        command=self._sync_scale_state).grid(
            row=0, column=7, sticky=tk.W, padx=6)
        self.scale_var = tk.StringVar(value='100')
        self.scale_spin = ttk.Spinbox(paper, textvariable=self.scale_var,
                                      from_=10, to=200, increment=5, width=6,
                                      command=self._on_scale_edited)
        self.scale_spin.grid(row=0, column=8, sticky=tk.W, padx=6)
        self.scale_spin.bind('<Return>', lambda event: self._on_scale_edited())

        ttk.Label(paper, text='Ranges (one per line):').grid(
            row=1, column=0, sticky=tk.NW, pady=(8, 0))
        ranges_wrap = ttk.Frame(paper)
        ranges_wrap.grid(row=1, column=1, columnspan=8,
                         sticky=(tk.W, tk.E), padx=6, pady=(8, 0))
        ranges_wrap.columnconfigure(0, weight=1)
        self.ranges_text = tk.Text(ranges_wrap, height=2, width=36,
                                   wrap=tk.NONE, font=('Consolas', 9))
        self.ranges_text.grid(row=0, column=0, sticky=(tk.W, tk.E))
        ranges_scroll = ttk.Scrollbar(ranges_wrap, orient=tk.VERTICAL,
                                       command=self.ranges_text.yview)
        ranges_scroll.grid(row=0, column=1, sticky=(tk.N, tk.S))
        self.ranges_text.configure(yscrollcommand=ranges_scroll.set)
        ttk.Label(paper, text='Leave blank to use row breaks.',
                  foreground='#777').grid(row=2, column=1, sticky=tk.W,
                                          padx=6)

        margins = ttk.Frame(paper)
        margins.grid(row=3, column=0, columnspan=9, sticky=(tk.W, tk.E),
                     pady=(8, 0))
        self.margin_vars = {}
        self._syncing_margins = False
        for col, (side, label) in enumerate(
                (('top', 'Top'), ('right', 'Right'),
                 ('bottom', 'Bottom'), ('left', 'Left'))):
            ttk.Label(margins, text=f'{label} (pt):').grid(
                row=0, column=col * 2, sticky=tk.W,
                padx=(0 if col == 0 else 12, 0))
            var = tk.StringVar(value='0')
            ttk.Entry(margins, textvariable=var, width=8).grid(
                row=0, column=col * 2 + 1, sticky=tk.W, padx=6)
            self.margin_vars[side] = var
        self.link_sides = tk.BooleanVar(value=True)
        ttk.Checkbutton(margins, text='Link sides', variable=self.link_sides,
                        command=self._link_toggled).grid(
            row=0, column=8, sticky=tk.W, padx=(12, 0))

        self.dim_hint = ttk.Label(paper, text='', foreground='#555')
        self.dim_hint.grid(row=4, column=0, columnspan=9, sticky=tk.W,
                           pady=(6, 0))

        # -------------------------------------------------------- rows + plan
        body = ttk.PanedWindow(frame, orient=tk.HORIZONTAL)
        body.grid(row=3, column=0, sticky=(tk.W, tk.E, tk.N, tk.S), pady=4)

        left = ttk.LabelFrame(body, text='Logical rows (double-click to add / '
                                         'remove a page break)', padding='6')
        left.columnconfigure(0, weight=1)
        left.rowconfigure(1, weight=1)
        self.info_label = ttk.Label(left, text='')
        self.info_label.grid(row=0, column=0, sticky=tk.W, pady=(0, 4))
        self.tree = ttk.Treeview(left, columns=('row', 'text', 'break'),
                                 show='headings', selectmode='browse')
        self.tree.heading('row', text='Row')
        self.tree.heading('text', text='Content')
        self.tree.heading('break', text='Break')
        self.tree.column('row', width=52, anchor=tk.E, stretch=False)
        self.tree.column('text', width=430, anchor=tk.W)
        self.tree.column('break', width=60, anchor=tk.CENTER, stretch=False)
        self.tree.grid(row=1, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        self.tree.tag_configure('break', background='#fff3cd')
        scroll = ttk.Scrollbar(left, orient=tk.VERTICAL,
                               command=self.tree.yview)
        scroll.grid(row=1, column=1, sticky=(tk.N, tk.S))
        self.tree.configure(yscrollcommand=scroll.set)
        self.tree.bind('<Double-1>', lambda e: self.toggle_selected())
        self.tree.bind('<space>', lambda e: self.toggle_selected())

        right = ttk.LabelFrame(body, text='Live PDF preview', padding='6')
        right.columnconfigure(0, weight=1)
        right.rowconfigure(2, weight=1)

        tools = ttk.Frame(right)
        tools.grid(row=0, column=0, columnspan=2, sticky=(tk.W, tk.E),
                   pady=(0, 4))
        tools.columnconfigure(1, weight=1)
        ttk.Label(tools, text='Sample:').grid(row=0, column=0, sticky=tk.W)
        self.sample_var = tk.StringVar()
        self.sample_combo = ttk.Combobox(tools, textvariable=self.sample_var,
                                         state='readonly', width=30)
        self.sample_combo.grid(row=0, column=1, sticky=(tk.W, tk.E), padx=4)
        self.live_preview = tk.BooleanVar(value=True)
        ttk.Checkbutton(tools, text='Live', variable=self.live_preview,
                        command=self._live_toggled).grid(row=0, column=2,
                                                         padx=4)
        ttk.Button(tools, text='Render',
                   command=self.render_preview_now).grid(row=0, column=3)

        self.preview_status = ttk.Label(
            right, text='Preview appears after a short pause.',
            foreground='#555')
        self.preview_status.grid(row=1, column=0, columnspan=2, sticky=tk.W,
                                 pady=(0, 4))

        canvas_wrap = ttk.Frame(right)
        canvas_wrap.grid(row=2, column=0, columnspan=2,
                         sticky=(tk.W, tk.E, tk.N, tk.S))
        canvas_wrap.columnconfigure(0, weight=1)
        canvas_wrap.rowconfigure(0, weight=1)
        self.preview_canvas = tk.Canvas(canvas_wrap, background='#f4f4f4',
                                        highlightthickness=0, width=360,
                                        height=260)
        self.preview_canvas.grid(row=0, column=0,
                                 sticky=(tk.W, tk.E, tk.N, tk.S))
        preview_scroll = ttk.Scrollbar(canvas_wrap, orient=tk.VERTICAL,
                                       command=self.preview_canvas.yview)
        preview_scroll.grid(row=0, column=1, sticky=(tk.N, tk.S))
        self.preview_canvas.configure(yscrollcommand=preview_scroll.set)
        self.preview_canvas.bind('<MouseWheel>', self._on_preview_wheel)
        self.preview_canvas.bind('<Configure>', self._on_canvas_resize)

        self.summary = tk.Text(right, width=34, height=6, wrap=tk.WORD,
                               state='disabled')
        self.summary.grid(row=3, column=0, columnspan=2,
                          sticky=(tk.W, tk.E), pady=(4, 0))
        summary_scroll = ttk.Scrollbar(right, orient=tk.VERTICAL,
                                       command=self.summary.yview)
        summary_scroll.grid(row=3, column=2, sticky=(tk.N, tk.S))
        self.summary.configure(yscrollcommand=summary_scroll.set)

        body.add(left, weight=3)
        body.add(right, weight=2)

        # ----------------------------------------------------------- actions
        buttons = ttk.Frame(frame)
        buttons.grid(row=4, column=0, sticky=(tk.W, tk.E), pady=(6, 0))
        buttons.columnconfigure(0, weight=1)
        self.status_var = tk.StringVar(value='')
        ttk.Label(buttons, textvariable=self.status_var).grid(
            row=0, column=0, sticky=tk.W)

        ttk.Button(buttons, text='Toggle break',
                   command=self.toggle_selected).grid(row=0, column=1, padx=4)
        ttk.Button(buttons, text='Clear breaks',
                   command=self.clear_breaks).grid(row=0, column=2, padx=4)
        ttk.Button(buttons, text='Auto-fit breaks',
                   command=self.auto_fit).grid(row=0, column=3, padx=4)
        ttk.Button(buttons, text='Reset to defaults',
                   command=self.reset_defaults).grid(row=0, column=4, padx=4)
        ttk.Button(buttons, text='Save', command=self.save).grid(
            row=0, column=5, padx=4)
        ttk.Button(buttons, text='Close', command=self.close).grid(
            row=0, column=6, padx=4)

        self.width_var.trace_add('write', lambda *a: self._on_geometry())
        self.height_var.trace_add('write', lambda *a: self._on_geometry())
        self.scale_var.trace_add('write', lambda *a: self._on_scale_edited())
        for side, var in self.margin_vars.items():
            var.trace_add('write',
                          lambda *a, _side=side: self._on_margin_changed(_side))
        self.ranges_text.bind('<KeyRelease>',
                              lambda e: self._on_geometry())
        self.paper_combo.bind('<<ComboboxSelected>>', self._apply_paper)
        self.family_combo.bind('<<ComboboxSelected>>', self._family_changed)
        self.variant_combo.bind('<<ComboboxSelected>>', self._variant_changed)
        self.sample_combo.bind('<<ComboboxSelected>>',
                               lambda e: self.schedule_preview(150))
        self.win.protocol('WM_DELETE_WINDOW', self.close)

        start = family if family else families()[0]
        family_choices = families()
        if start not in family_choices:
            found = None
            for label in family_choices:
                if pdf_export.rel_template(start) in [
                        pdf_export.rel_template(p) for p in variants_for(label)]:
                    found = label
                    break
            if found is not None:
                start = found
            else:
                # A standalone template (POA, notification, ...) is not part
                # of a multi-variant family; expose it as its own entry.
                family_choices = [start] + family_choices
                self.family_combo['values'] = family_choices
        self.family_var.set(start)
        self._preferred_template = (pdf_export.rel_template(family)
                                    if family else None)
        self._family_changed()
        if self._preferred_template:
            label = next(
                (name for name, path in self._variant_paths.items()
                 if pdf_export.rel_template(path) == self._preferred_template),
                None)
            if label and label != self.variant_var.get():
                self.variant_var.set(label)
                self._load_variant()
        self._poll_id = self.win.after(150, self._poll_workers)
        self.win.grab_set()

    # ------------------------------------------------------------- loading
    def _family_changed(self):
        if self._loading:
            return
        rels = variants_for(self.family_var.get())
        labels = [_variant_label(r) for r in rels]
        if len(set(labels)) != len(labels):
            # Several variants can share a folder (sicknote V1..V4 all live in
            # Templates/V1); fall back to the unique file stems.
            labels = [Path(r).stem for r in rels]
        self._variant_paths = dict(zip(labels, rels))
        self.variant_combo['values'] = labels
        if not labels:
            self.status_var.set('No template variants found for this family.')
            return
        self.variant_combo.current(0)
        self._load_variant()

    def _variant_changed(self):
        if self._confirm_discard():
            self._load_variant()
        else:
            self.variant_var.set(getattr(self, '_loaded_label', ''))

    def _current_template(self):
        label = self.variant_var.get()
        return self._variant_paths.get(label)

    def _load_variant(self):
        rel = self._current_template()
        if not rel:
            return
        resolved = bankspec.resolve_path(rel)
        self.template_path = str(resolved) if resolved else str(Path(pdf_export.BASE) / rel)
        self._loading = True
        try:
            spec = pdf_export.plan_for_template(rel)
            if spec is None:
                spec = pdf_export.default_spec_for_template(rel)
            self.breaks = set(spec.breaks)
            self.width_var.set(_num(spec.width))
            self.height_var.set(_num(spec.height))
            self.scale_auto.set(spec.scale is None)
            self.scale_var.set(str(spec.scale if spec.scale is not None else 100))
            self.ranges_text.delete('1.0', tk.END)
            if spec.ranges:
                self.ranges_text.insert('1.0', '\n'.join(spec.ranges))
            self._syncing_margins = True
            try:
                for side in ('top', 'right', 'bottom', 'left'):
                    self.margin_vars[side].set(
                        _num(getattr(spec, f'margin_{side}')))
            finally:
                self._syncing_margins = False
            self.link_sides.set(len({
                round(getattr(spec, f'margin_{side}'), 4)
                for side in ('top', 'right', 'bottom', 'left')}) == 1)
            preset = spec.paper if spec.paper in pdf_export.PAPER_SIZES else 'Custom'
            self.paper_var.set(preset)
            self._sync_scale_state()
            self._load_rows()
        finally:
            self._loading = False
        self.dirty = False
        self._loaded_label = next(
            (label for label, path in self._variant_paths.items()
             if path == rel), self.variant_var.get())
        self.variant_var.set(self._loaded_label)
        source = ('saved plan' if pdf_export.plan_for_template(rel)
                  else 'family defaults')
        self.tpl_label.config(text=f'{rel}   [{source}]')
        self._validation_token += 1
        self.validation_text = ''
        self._load_samples()
        self._refresh()
        self.schedule_preview(300)

    def _load_rows(self):
        try:
            rows = bankspec._read_rows(self.template_path)
        except Exception as exc:
            rows = []
            self.status_var.set(f'Could not read template rows: {exc}')
        self.rows = rows
        self.tree.delete(*self.tree.get_children())
        for idx, row in enumerate(rows):
            text = ' | '.join(str(c).strip() for c in row[:6] if str(c).strip())
            self.tree.insert('', tk.END, iid=str(idx),
                             values=(idx + 1, _trim(text), ''),
                             tags=())
        self.info_label.config(
            text=f'{len(rows)} logical rows in this template '
                 f'(row 1 is the first spreadsheet row)')

    def _load_samples(self):
        """Offer generated statements for this variant, then the template."""
        rel = self._current_template()
        self._sample_paths = {}
        if not rel:
            self.sample_combo['values'] = []
            return
        try:
            candidates = pdf_export.sample_files(rel)
        except Exception:
            candidates = []
        template_norm = (Path(self.template_path).resolve()
                         if self.template_path else None)
        labels = []
        for path in candidates:
            try:
                is_template = Path(path).resolve() == template_norm
            except OSError:
                is_template = False
            base = 'Template (demo rows)' if is_template else Path(path).name
            label = base
            suffix = 2
            while label in self._sample_paths:
                label = f'{base} ({suffix})'
                suffix += 1
            self._sample_paths[label] = path
            labels.append(label)
        self.sample_combo['values'] = labels
        if labels:
            self.sample_combo.current(0)
        else:
            self.sample_var.set('')

    def _current_sample(self):
        return self._sample_paths.get(self.sample_var.get())

    # ------------------------------------------------------------- actions
    def _selected_index(self):
        sel = self.tree.selection()
        if not sel:
            return None
        return int(sel[0])

    def toggle_selected(self):
        idx = self._selected_index()
        if idx is None:
            self.status_var.set('Select a row first.')
            return
        if idx <= 0:
            self.status_var.set('A break cannot be placed before row 1.')
            return
        if idx in self.breaks:
            self.breaks.discard(idx)
        else:
            self.breaks.add(idx)
        self.dirty = True
        self._refresh()
        self.schedule_preview()

    def clear_breaks(self):
        if not self.breaks:
            return
        self.breaks.clear()
        self.dirty = True
        self._refresh()
        self.schedule_preview()

    def auto_fit(self):
        """Suggest breaks from the template's logical row heights."""
        if not self.rows:
            return
        try:
            spec = self._spec_from_form()
        except ValueError as exc:
            messagebox.showerror('PDF Layout', str(exc), parent=self.win)
            return
        breaks = pdf_export.auto_breaks(
            self.template_path, spec.width, spec.height, scale=spec.scale,
            row_count=len(self.rows))
        self.breaks = set(breaks)
        self.dirty = True
        self._refresh()
        self.status_var.set(
            f'Auto-fit suggested {len(breaks)} break(s) — check the preview '
            f'and adjust as needed.')
        self.schedule_preview(100)

    def _set_scale_display(self, value):
        self._syncing_scale = True
        try:
            self.scale_var.set(_num(value))
        finally:
            self._syncing_scale = False

    def _on_scale_edited(self, *_args):
        """Make the scale field authoritative as soon as the user edits it."""
        if self._loading or self._syncing_scale:
            return
        if self.scale_auto.get():
            self.scale_auto.set(False)
        self._on_geometry()

    def _sync_scale_state(self):
        if self.scale_auto.get():
            # Show the template's real print scale instead of a stale 100%.
            try:
                scale = pdf_export.template_scale(self.template_path)
            except Exception:
                scale = 100.0
            self._set_scale_display(scale)
        self._on_geometry()

    def _on_margin_changed(self, side):
        """Keep the four margin fields in sync while "Link sides" is on."""
        if self._loading or self._syncing_margins:
            return
        if self.link_sides.get():
            value = self.margin_vars[side].get()
            self._syncing_margins = True
            try:
                for other, var in self.margin_vars.items():
                    if other != side:
                        var.set(value)
            finally:
                self._syncing_margins = False
        self._on_geometry()

    def _link_toggled(self):
        if self._loading:
            return
        if self.link_sides.get():
            value = self.margin_vars['top'].get()
            self._syncing_margins = True
            try:
                for side in ('right', 'bottom', 'left'):
                    self.margin_vars[side].set(value)
            finally:
                self._syncing_margins = False
            self._on_geometry()

    def _apply_paper(self, _event=None):
        size = pdf_export.PAPER_SIZES.get(self.paper_var.get())
        if size is not None:
            self.width_var.set(_num(size[0]))
            self.height_var.set(_num(size[1]))

    def _on_geometry(self):
        if not self._loading:
            self.dirty = True
        try:
            w = float(self.width_var.get())
            h = float(self.height_var.get())
        except (TypeError, ValueError):
            self.dim_hint.config(text='Width and height must be numbers in pt.')
            return
        hint = (f'{w:.2f} x {h:.2f} pt  =  {w / 72 * 25.4:.1f} x '
                f'{h / 72 * 25.4:.1f} mm')
        try:
            margins = {side: float(var.get())
                       for side, var in self.margin_vars.items()}
        except (TypeError, ValueError):
            margins = None
            hint += '  |  margins must be numbers'
        if margins is not None:
            negative = [side for side, value in margins.items() if value < 0]
            if negative:
                hint += '  |  margins cannot be negative'
            elif margins['left'] + margins['right'] >= w:
                hint += '  |  left + right margins are too large'
            elif margins['top'] + margins['bottom'] >= h:
                hint += '  |  top + bottom margins are too large'
            else:
                hint += (f'  |  margins T{margins["top"]:.1f} '
                         f'R{margins["right"]:.1f} '
                         f'B{margins["bottom"]:.1f} '
                         f'L{margins["left"]:.1f} pt')
        ranges = pdf_export.normalize_ranges(self.ranges_text.get('1.0', tk.END))
        if ranges:
            hint += f'  |  {len(ranges)} explicit range page(s)'
        self.dim_hint.config(text=hint)
        self._refresh_summary()
        self.schedule_preview()

    def _refresh(self):
        self.breaks = {b for b in self.breaks if 0 < b < len(self.rows)}
        for iid in self.tree.get_children():
            idx = int(iid)
            marked = idx in self.breaks
            vals = list(self.tree.item(iid, 'values'))
            vals[2] = PAGE_MARK if marked else ''
            self.tree.item(iid, values=vals, tags=('break',) if marked else ())
        self._refresh_summary()
        ranges = pdf_export.normalize_ranges(self.ranges_text.get('1.0', tk.END))
        if ranges:
            self.status_var.set(
                f'{len(ranges)} page(s) from ranges '
                f'({len(self.breaks)} break(s) ignored)')
        else:
            self.status_var.set(
                f'{len(self.breaks) + 1} page(s), {len(self.breaks)} break(s)')

    def _refresh_summary(self):
        ranges = pdf_export.normalize_ranges(self.ranges_text.get('1.0', tk.END))
        lines = []
        if ranges:
            for number, rng in enumerate(ranges, 1):
                lines.append(f'Page {number}: range {rng}')
        else:
            pages = self._page_ranges()
            for number, (start, end) in enumerate(pages, 1):
                lines.append(f'Page {number}: rows {start}–{end}')
            if not pages:
                lines.append('No rows loaded.')
        try:
            w = float(self.width_var.get())
            h = float(self.height_var.get())
        except (TypeError, ValueError):
            w = h = 0
        if self.scale_auto.get():
            try:
                auto_scale = pdf_export.template_scale(self.template_path)
            except Exception:
                auto_scale = 100.0
            scale = f'auto (template {auto_scale:.0f}%)'
        else:
            scale = f'{self.scale_var.get()}%'
        try:
            margins = {side: float(var.get())
                       for side, var in self.margin_vars.items()}
            margin_text = (f'Margins: top {margins["top"]:.2f}, right '
                           f'{margins["right"]:.2f}, bottom '
                           f'{margins["bottom"]:.2f}, left '
                           f'{margins["left"]:.2f} pt')
        except (TypeError, ValueError):
            margin_text = 'Margins: invalid'
        lines += ['', f'Size: {w:.2f} x {h:.2f} pt', margin_text,
                  f'Scale: {scale}',
                  '', 'Saved plans apply to every generated',
                  'statement that uses this template variant.']
        if self.validation_text:
            lines += ['', self.validation_text]
        self.summary.config(state='normal')
        self.summary.delete('1.0', tk.END)
        self.summary.insert('1.0', '\n'.join(lines))
        self.summary.config(state='disabled')

    def _page_ranges(self):
        if not self.rows:
            return []
        starts = sorted(b for b in self.breaks if 0 < b < len(self.rows))
        bounds = [0] + starts + [len(self.rows)]
        return [(bounds[i] + 1, bounds[i + 1])
                for i in range(len(bounds) - 1)]

    # ------------------------------------------------------------ preview
    def _live_toggled(self):
        if self.live_preview.get():
            self.schedule_preview(100)
        else:
            self._preview_generation += 1
            self._cancel_preview()

    def render_preview_now(self):
        self._cancel_preview()
        self._start_preview()

    def _cancel_preview(self):
        if self._preview_after is not None:
            try:
                self.win.after_cancel(self._preview_after)
            except tk.TclError:
                pass
            self._preview_after = None

    def schedule_preview(self, delay=500):
        """Debounce preview rebuilds; only runs while Live is enabled."""
        # Invalidate any render already running for the previous plan.
        self._preview_generation += 1
        self._cancel_preview()
        if self._loading or not self.live_preview.get():
            return
        self._preview_after = self.win.after(delay, self._start_preview)

    def _start_preview(self):
        self._preview_after = None
        if not self.template_path:
            return
        try:
            spec = self._spec_from_form()
        except ValueError as exc:
            self.preview_status.config(text=str(exc))
            self._draw_preview_message(str(exc))
            return
        sample = self._current_sample()
        if not sample:
            message = 'No sample file available for this template yet.'
            self.preview_status.config(text=message)
            self._draw_preview_message(message)
            return
        self._preview_generation += 1
        generation = self._preview_generation
        self.preview_status.config(
            text=f'Rendering {Path(sample).name}… (LibreOffice)')
        self._draw_preview_message('Rendering preview…\n'
                                   'LibreOffice is converting the sample.')

        def work():
            try:
                pages = pdf_export.render_preview(sample, spec, dpi=72)
            except Exception as exc:      # noqa: BLE001 - shown in the dialog
                self._preview_queue.put(
                    (generation, None, f'{type(exc).__name__}: {exc}'))
                return
            self._preview_queue.put((generation, pages, None))

        threading.Thread(target=work, daemon=True).start()

    def _poll_workers(self):
        try:
            if not self.win.winfo_exists():
                return
        except tk.TclError:
            return
        try:
            while True:
                generation, pages, error = self._preview_queue.get_nowait()
                if generation != self._preview_generation:
                    continue
                if error:
                    self.preview_status.config(
                        text=f'Preview failed: {error}')
                    self._draw_preview_message('Preview failed.\n\n' + error)
                else:
                    self._show_pages(pages)
        except queue.Empty:
            pass
        try:
            while True:
                token, result = self._validation_queue.get_nowait()
                if token != self._validation_token:
                    continue
                self._apply_validation(result)
        except queue.Empty:
            pass
        try:
            self._poll_id = self.win.after(150, self._poll_workers)
        except tk.TclError:
            pass

    def _show_pages(self, pages):
        self._preview_pages = pages
        self._photos = []
        self.preview_canvas.delete('all')
        width = self.preview_canvas.winfo_width()
        if width < 80:
            width = 360
        target = max(220, width - 24)
        y = 10
        for page in pages:
            image = Image.open(io.BytesIO(page['png']))
            if image.mode not in ('RGB', 'RGBA'):
                image = image.convert('RGB')
            image.thumbnail((target, 1200), Image.LANCZOS)
            photo = ImageTk.PhotoImage(image)
            self._photos.append(photo)
            self.preview_canvas.create_text(
                12, y, anchor='nw',
                text=f"Page {page['number']} — {page['width']:.1f} × "
                     f"{page['height']:.1f} pt",
                font=('Arial', 9, 'bold'), fill='#333')
            y += 20
            x = max(12, (width - image.width) // 2)
            self.preview_canvas.create_rectangle(
                x - 1, y - 1, x + image.width + 1, y + image.height + 1,
                outline='#999')
            self.preview_canvas.create_image(x, y, anchor='nw', image=photo)
            y += image.height + 24
        self.preview_canvas.config(scrollregion=(0, 0, width, y))
        self.preview_canvas.yview_moveto(0)
        self.preview_status.config(
            text=f"{len(pages)} page(s) from {self.sample_var.get()}")

    def _draw_preview_message(self, text):
        self._preview_pages = []
        self._photos = []
        self.preview_canvas.delete('all')
        width = self.preview_canvas.winfo_width()
        if width < 80:
            width = 360
        self.preview_canvas.create_text(
            14, 14, anchor='nw', text=text, width=max(200, width - 28),
            fill='#555', font=('Arial', 10), justify=tk.LEFT)
        self.preview_canvas.config(scrollregion=(0, 0, width, 200))

    def _on_preview_wheel(self, event):
        self.preview_canvas.yview_scroll(int(-event.delta / 120), 'units')

    def _on_canvas_resize(self, event):
        if (self._preview_pages
                and abs(event.width - self._last_canvas_width) > 24):
            self._last_canvas_width = event.width
            self._show_pages(self._preview_pages)

    # --------------------------------------------------------- validation
    def _start_validation(self, spec):
        sample = self._current_sample()
        if not sample:
            self.validation_text = 'Validation skipped: no sample file.'
            self._refresh_summary()
            return
        self._validation_token += 1
        token = self._validation_token
        try:
            anchor = pdf_export.anchor_for_template(self.template_path)
        except Exception:
            anchor = None

        def work():
            try:
                result = pdf_export.validate_plan(sample, spec, anchor=anchor)
            except Exception as exc:      # noqa: BLE001 - reported in dialog
                result = {
                    'ok': False,
                    'page_count': 0,
                    'expected': (len(pdf_export.normalize_ranges(spec.ranges))
                                 or len(spec.breaks) + 1),
                    'sizes': [],
                    'errors': [f'{type(exc).__name__}: {exc}'],
                    'warnings': [],
                }
            self._validation_queue.put((token, result))

        threading.Thread(target=work, daemon=True).start()

    def _apply_validation(self, result):
        lines = []
        if result.get('ok'):
            lines.append(f"Validation: OK — {result.get('page_count', 0)} "
                         f"page(s), size matches the plan.")
        else:
            lines.append('Validation FAILED:')
            lines.extend('• ' + error
                         for error in result.get('errors', []))
        lines.extend('Warning: ' + warning
                     for warning in result.get('warnings', []))
        self.validation_text = '\n'.join(lines)
        self._refresh_summary()
        if not result.get('ok'):
            self.status_var.set('Plan saved, but validation found a problem.')
            messagebox.showwarning(
                'PDF Layout',
                'The plan was saved, but validation found problems:\n\n'
                + '\n'.join(result.get('errors', [])), parent=self.win)
        elif result.get('warnings'):
            self.status_var.set('Plan saved; validation has a warning.')
            messagebox.showinfo(
                'PDF Layout', 'Plan saved. ' +
                '\n'.join(result.get('warnings', [])), parent=self.win)
        else:
            self.status_var.set(
                f"Saved and validated: {result.get('page_count', 0)} page(s).")

    # ---------------------------------------------------------------- save
    def _parse_ranges(self):
        """Read and validate the one-range-per-line entry."""
        ranges = pdf_export.normalize_ranges(
            self.ranges_text.get('1.0', tk.END))
        cleaned = []
        for item in ranges:
            bare = item.rsplit('.', 1)[-1] if '.' in item else item
            if not _RANGE_RE.match(bare.strip()):
                raise ValueError(
                    f'Invalid spreadsheet range {item!r}. Use cell ranges '
                    f'like A1:J83, one per line.')
            cleaned.append(item)
        return cleaned

    def _spec_from_form(self):
        try:
            width = float(self.width_var.get())
            height = float(self.height_var.get())
        except (TypeError, ValueError):
            raise ValueError('Width and height must be numbers (points).')
        if width <= 0 or height <= 0:
            raise ValueError('Width and height must be greater than zero.')
        if self.scale_auto.get():
            scale = None
        else:
            try:
                scale = int(float(self.scale_var.get()))
            except (TypeError, ValueError):
                raise ValueError('Scale must be a number between 10 and 200.')
            if not 10 <= scale <= 200:
                raise ValueError('Scale must be between 10 and 200%.')
        margins = {}
        for side in ('top', 'right', 'bottom', 'left'):
            try:
                value = float(self.margin_vars[side].get())
            except (TypeError, ValueError):
                raise ValueError(
                    f'{side.title()} margin must be a number (points).')
            if value < 0:
                raise ValueError(
                    f'{side.title()} margin cannot be negative.')
            margins[side] = value
        if margins['left'] + margins['right'] >= width:
            raise ValueError(
                'Left + right margins are too large for the page width.')
        if margins['top'] + margins['bottom'] >= height:
            raise ValueError(
                'Top + bottom margins are too large for the page height.')
        ranges = self._parse_ranges()
        breaks = sorted(b for b in self.breaks if 0 < b < len(self.rows))
        if ranges:
            # Explicit ranges own the page count; row breaks are ignored.
            breaks = []
        return pdf_export.PageSpec(
            width=width, height=height, scale=scale, breaks=breaks,
            ranges=ranges,
            margin_top=margins['top'], margin_right=margins['right'],
            margin_bottom=margins['bottom'], margin_left=margins['left'],
            paper=self.paper_var.get() or 'custom')

    def save(self):
        rel = self._current_template()
        if not rel:
            messagebox.showerror('PDF Layout', 'No template selected.',
                                 parent=self.win)
            return
        try:
            spec = self._spec_from_form()
        except ValueError as exc:
            messagebox.showerror('PDF Layout', str(exc), parent=self.win)
            return
        try:
            pdf_export.save_plan(rel, spec)
        except Exception as exc:
            messagebox.showerror('PDF Layout',
                                 f'Could not save plan:\n{exc}',
                                 parent=self.win)
            return
        page_count = len(spec.ranges) if spec.ranges else len(spec.breaks) + 1
        self.dirty = False
        self.tpl_label.config(text=f'{rel}   [saved plan]')
        self.validation_text = ''
        self._refresh_summary()
        self.status_var.set(f'Saved {page_count} page plan for '
                            f'{_variant_label(rel)} — applies to all generated '
                            f'files from this template. Validating…')
        messagebox.showinfo(
            'PDF Layout',
            f'Saved page plan for {Path(rel).name}.\n\n'
            f'Every statement generated from this template will use '
            f'{page_count} page(s), {spec.width:.2f} x '
            f'{spec.height:.2f} pt, margins top/right/bottom/left '
            f'{spec.margin_top:.2f}/{spec.margin_right:.2f}/'
            f'{spec.margin_bottom:.2f}/{spec.margin_left:.2f} pt, '
            f'scale '
            f'{"auto" if spec.scale is None else str(spec.scale) + "%"}.\n\n'
            f'Validating the plan against the selected sample now.',
            parent=self.win)
        self._start_validation(spec)

    def reset_defaults(self):
        rel = self._current_template()
        if not rel:
            return
        if not messagebox.askyesno(
                'PDF Layout',
                'Remove the saved plan for this template and restore the '
                'family defaults?', parent=self.win):
            return
        try:
            pdf_export.delete_plan(rel)
        except Exception as exc:
            messagebox.showerror('PDF Layout', f'Could not reset:\n{exc}',
                                 parent=self.win)
            return
        self._load_variant()
        self.status_var.set('Restored family defaults for this template.')

    def _confirm_discard(self):
        if not self.dirty:
            return True
        return messagebox.askyesno(
            'PDF Layout', 'Discard unsaved layout changes?', parent=self.win)

    def close(self):
        if not self._confirm_discard():
            return
        self._cancel_preview()
        self._preview_generation += 1
        self._validation_token += 1
        if self._poll_id is not None:
            try:
                self.win.after_cancel(self._poll_id)
            except tk.TclError:
                pass
            self._poll_id = None
        try:
            self.win.grab_release()
        except tk.TclError:
            pass
        self.win.destroy()


def open_layout_dialog(parent, family=None):
    """Open the editor for *family* (a label or a concrete template path)."""
    return PdfLayoutDialog(parent, family=family)
