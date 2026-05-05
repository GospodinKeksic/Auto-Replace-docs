"""
Batch Document Word Replacer
Replaces/deletes words in .odt, .docx, .doc files across folders.
Uses python-docx, odfpy, and LibreOffice CLI.
"""

import os
import re
import shutil
import subprocess
import tempfile
import threading
import tkinter as tk
from tkinter import filedialog

import customtkinter as ctk

# ─── Document Processors ────────────────────────────────────────────────────

def find_libreoffice():
    """Locate the LibreOffice soffice executable."""
    candidates = [
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        shutil.which("soffice") or "",
    ]
    for path in candidates:
        if path and os.path.isfile(path):
            return path
    return None


def process_docx(filepath, replacements, case_sensitive):
    """Find and replace text in a .docx file using python-docx."""
    from docx import Document
    from docx.opc.constants import RELATIONSHIP_TYPE as RT

    doc = Document(filepath)
    changed = False

    def replace_in_paragraph(paragraph):
        nonlocal changed
        full_text = paragraph.text
        new_text = full_text
        for find_word, replace_word in replacements:
            if not find_word:
                continue
            if case_sensitive:
                if find_word in new_text:
                    new_text = new_text.replace(find_word, replace_word)
            else:
                pattern = re.compile(re.escape(find_word), re.IGNORECASE)
                new_text = pattern.sub(replace_word, new_text)

        if new_text != full_text:
            changed = True
            # Preserve formatting: clear all runs, put text in first run
            if paragraph.runs:
                for i, run in enumerate(paragraph.runs):
                    if i == 0:
                        run.text = new_text
                    else:
                        run.text = ""
            else:
                paragraph.text = new_text

    # Body paragraphs
    for para in doc.paragraphs:
        replace_in_paragraph(para)

    # Tables
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for para in cell.paragraphs:
                    replace_in_paragraph(para)

    # Headers and footers
    for section in doc.sections:
        for header_footer in [section.header, section.footer,
                              section.first_page_header, section.first_page_footer,
                              section.even_page_header, section.even_page_footer]:
            if header_footer and header_footer.is_linked_to_previous is False:
                for para in header_footer.paragraphs:
                    replace_in_paragraph(para)
                for table in header_footer.tables:
                    for row in table.rows:
                        for cell in row.cells:
                            for para in cell.paragraphs:
                                replace_in_paragraph(para)

    if changed:
        doc.save(filepath)
    return changed


def process_odt(filepath, replacements, case_sensitive):
    """Find and replace text in an .odt file using odfpy."""
    from odf.opendocument import load
    from odf import text as odf_text
    from odf.text import P, H, Span
    from xml.etree import ElementTree

    doc = load(filepath)
    changed = False

    def walk_and_replace(element):
        nonlocal changed
        # Process text content of this element
        if hasattr(element, 'childNodes'):
            for child in element.childNodes:
                if hasattr(child, 'data') and child.data:
                    original = child.data
                    new_text = original
                    for find_word, replace_word in replacements:
                        if not find_word:
                            continue
                        if case_sensitive:
                            if find_word in new_text:
                                new_text = new_text.replace(find_word, replace_word)
                        else:
                            pattern = re.compile(re.escape(find_word), re.IGNORECASE)
                            new_text = pattern.sub(replace_word, new_text)
                    if new_text != original:
                        child.data = new_text
                        changed = True
                elif hasattr(child, 'childNodes'):
                    walk_and_replace(child)

    # Process body content
    body = doc.body
    walk_and_replace(body)

    # Also process styles (headers/footers can be in master pages)
    if hasattr(doc, 'masterstyles') and doc.masterstyles:
        walk_and_replace(doc.masterstyles)

    if changed:
        doc.save(filepath)
    return changed


def process_doc(filepath, replacements, case_sensitive, soffice_path, log_callback):
    """
    Find and replace text in a .doc file.
    Converts to .docx via LibreOffice, processes, then converts back.
    """
    if not soffice_path:
        log_callback(f"  ⚠ Skipped (LibreOffice not found): {filepath}")
        return False

    temp_dir = tempfile.mkdtemp(prefix="doc_replace_")
    try:
        basename = os.path.splitext(os.path.basename(filepath))[0]
        temp_docx = os.path.join(temp_dir, basename + ".docx")

        # Convert .doc → .docx
        result = subprocess.run(
            [soffice_path, "--headless", "--convert-to", "docx",
             "--outdir", temp_dir, filepath],
            capture_output=True, text=True, timeout=60,
            creationflags=subprocess.CREATE_NO_WINDOW if os.name == 'nt' else 0
        )
        if not os.path.isfile(temp_docx):
            log_callback(f"  ⚠ Conversion to docx failed: {filepath}")
            return False

        # Process the temporary .docx
        changed = process_docx(temp_docx, replacements, case_sensitive)

        if changed:
            # Convert back .docx → .doc
            temp_dir2 = tempfile.mkdtemp(prefix="doc_replace2_")
            try:
                result = subprocess.run(
                    [soffice_path, "--headless", "--convert-to", "doc",
                     "--outdir", temp_dir2, temp_docx],
                    capture_output=True, text=True, timeout=60,
                    creationflags=subprocess.CREATE_NO_WINDOW if os.name == 'nt' else 0
                )
                converted_doc = os.path.join(temp_dir2, basename + ".doc")
                if os.path.isfile(converted_doc):
                    shutil.copy2(converted_doc, filepath)
                else:
                    log_callback(f"  ⚠ Conversion back to .doc failed: {filepath}")
                    return False
            finally:
                shutil.rmtree(temp_dir2, ignore_errors=True)
        return changed
    except subprocess.TimeoutExpired:
        log_callback(f"  ⚠ Timeout processing: {filepath}")
        return False
    except Exception as e:
        log_callback(f"  ⚠ Error: {filepath} — {e}")
        return False
    finally:
        shutil.rmtree(temp_dir, ignore_errors=True)


# ─── Supported extensions ────────────────────────────────────────────────────

SUPPORTED_EXTENSIONS = {".docx", ".odt", ".doc"}


# ─── GUI Application ────────────────────────────────────────────────────────

class ReplacementRow(ctk.CTkFrame):
    """A single find→replace/delete row in the UI."""

    def __init__(self, parent, on_remove, **kwargs):
        super().__init__(parent, fg_color="transparent", **kwargs)
        self.on_remove = on_remove
        self.mode = "delete"  # "delete" or "replace"

        self.find_var = ctk.StringVar()
        self.replace_var = ctk.StringVar()

        # Mode toggle: Delete / Replace
        self.mode_frame = ctk.CTkFrame(self, fg_color="transparent", width=130)
        self.mode_frame.pack(side="left", padx=(0, 6))
        self.mode_frame.pack_propagate(False)

        self.delete_btn = ctk.CTkButton(
            self.mode_frame, text="🗑 Delete", width=62, height=30,
            corner_radius=6, font=("Segoe UI", 11, "bold"),
            fg_color="#5c2e2e", hover_color="#6e3a3a", text_color="#ff8a8a",
            command=lambda: self._set_mode("delete"),
        )
        self.delete_btn.pack(side="left", padx=(0, 3))

        self.replace_btn = ctk.CTkButton(
            self.mode_frame, text="↔ Replace", width=62, height=30,
            corner_radius=6, font=("Segoe UI", 11, "bold"),
            fg_color="#2b2b2b", hover_color="#3a3a3a", text_color="#888888",
            command=lambda: self._set_mode("replace"),
        )
        self.replace_btn.pack(side="left")

        # Find entry
        self.find_entry = ctk.CTkEntry(
            self, placeholder_text="Word to delete...", textvariable=self.find_var,
            width=200, height=36, font=("Segoe UI", 13),
            border_width=1, corner_radius=8,
        )
        self.find_entry.pack(side="left", padx=(0, 6))

        # Arrow + Replace entry (hidden in delete mode)
        self.arrow_label = ctk.CTkLabel(self, text="→", font=("Segoe UI", 16, "bold"),
                                        text_color="#888888", width=24)

        self.replace_entry = ctk.CTkEntry(
            self, placeholder_text="Replace with...",
            textvariable=self.replace_var,
            width=200, height=36, font=("Segoe UI", 13),
            border_width=1, corner_radius=8,
        )

        # Remove button
        self.remove_btn = ctk.CTkButton(
            self, text="✕", width=36, height=36, corner_radius=8,
            font=("Segoe UI", 14, "bold"),
            fg_color="#3a1f1f", hover_color="#5c2e2e", text_color="#ff6b6b",
            command=self._remove,
        )
        self.remove_btn.pack(side="right", padx=(4, 0))

        # Start in delete mode (replace fields hidden)
        self._set_mode("delete")

    def _set_mode(self, mode):
        self.mode = mode
        if mode == "delete":
            self.delete_btn.configure(fg_color="#5c2e2e", text_color="#ff8a8a")
            self.replace_btn.configure(fg_color="#2b2b2b", text_color="#888888")
            self.arrow_label.pack_forget()
            self.replace_entry.pack_forget()
            self.find_entry.configure(placeholder_text="Word to delete...")
            self.replace_var.set("")
        else:
            self.replace_btn.configure(fg_color="#1a3a5c", text_color="#8ac4ff")
            self.delete_btn.configure(fg_color="#2b2b2b", text_color="#888888")
            self.find_entry.configure(placeholder_text="Find word...")
            # Insert arrow and replace entry after find_entry
            self.arrow_label.pack(side="left", padx=(0, 6), before=self.remove_btn)
            self.replace_entry.pack(side="left", padx=(0, 6), before=self.remove_btn)

    def _remove(self):
        self.on_remove(self)

    def get_pair(self):
        return (self.find_var.get(), self.replace_var.get())


class App(ctk.CTk):
    def __init__(self):
        super().__init__()

        ctk.set_appearance_mode("dark")
        ctk.set_default_color_theme("blue")

        self.title("Batch Document Replacer")
        self.geometry("720x780")
        self.minsize(680, 600)
        self.resizable(True, True)

        self.soffice_path = find_libreoffice()
        self.replacement_rows = []
        self.is_running = False

        self._build_ui()

    def _build_ui(self):
        # ── Main container ────────────────────────────────────────────
        main = ctk.CTkFrame(self, fg_color="transparent")
        main.pack(fill="both", expand=True, padx=20, pady=16)

        # ── Title ─────────────────────────────────────────────────────
        title = ctk.CTkLabel(
            main, text="📄 Batch Document Replacer",
            font=("Segoe UI", 22, "bold"),
        )
        title.pack(anchor="w", pady=(0, 4))

        subtitle = ctk.CTkLabel(
            main,
            text="Replace or delete words in .docx, .odt, and .doc files across folders",
            font=("Segoe UI", 12), text_color="#888888",
        )
        subtitle.pack(anchor="w", pady=(0, 14))

        # ── Folder selector ───────────────────────────────────────────
        folder_frame = ctk.CTkFrame(main, corner_radius=10)
        folder_frame.pack(fill="x", pady=(0, 12))

        folder_label = ctk.CTkLabel(folder_frame, text="Target Folder",
                                    font=("Segoe UI", 13, "bold"))
        folder_label.pack(anchor="w", padx=14, pady=(10, 4))

        path_row = ctk.CTkFrame(folder_frame, fg_color="transparent")
        path_row.pack(fill="x", padx=14, pady=(0, 10))

        self.folder_var = ctk.StringVar()
        self.folder_entry = ctk.CTkEntry(
            path_row, textvariable=self.folder_var, height=36,
            font=("Segoe UI", 12), placeholder_text="Select a folder...",
            border_width=1, corner_radius=8,
        )
        self.folder_entry.pack(side="left", fill="x", expand=True, padx=(0, 8))

        browse_btn = ctk.CTkButton(
            path_row, text="Browse", width=90, height=36, corner_radius=8,
            font=("Segoe UI", 13, "bold"), command=self._browse_folder,
        )
        browse_btn.pack(side="right")

        # ── Replacements section ──────────────────────────────────────
        repl_frame = ctk.CTkFrame(main, corner_radius=10)
        repl_frame.pack(fill="x", pady=(0, 12))

        repl_header = ctk.CTkFrame(repl_frame, fg_color="transparent")
        repl_header.pack(fill="x", padx=14, pady=(10, 4))

        repl_label = ctk.CTkLabel(repl_header, text="Replacements",
                                  font=("Segoe UI", 13, "bold"))
        repl_label.pack(side="left")

        add_btn = ctk.CTkButton(
            repl_header, text="+ Add Row", width=100, height=30,
            corner_radius=8, font=("Segoe UI", 12, "bold"),
            fg_color="#1a3a2a", hover_color="#2a5a3a", text_color="#66d9a0",
            command=self._add_row,
        )
        add_btn.pack(side="right")

        # Scrollable area for rows
        self.rows_container = ctk.CTkScrollableFrame(
            repl_frame, height=140, fg_color="transparent",
            corner_radius=0,
        )
        self.rows_container.pack(fill="x", padx=14, pady=(0, 10))

        # Start with one row
        self._add_row()

        # ── Options row ───────────────────────────────────────────────
        options_frame = ctk.CTkFrame(main, corner_radius=10)
        options_frame.pack(fill="x", pady=(0, 12))

        self.case_var = ctk.BooleanVar(value=False)
        case_check = ctk.CTkCheckBox(
            options_frame, text="Case-sensitive matching",
            variable=self.case_var, font=("Segoe UI", 12),
            corner_radius=6, checkbox_width=22, checkbox_height=22,
        )
        case_check.pack(anchor="w", padx=14, pady=10)

        # ── Start button ──────────────────────────────────────────────
        self.start_btn = ctk.CTkButton(
            main, text="▶  Start Replacing", height=44, corner_radius=10,
            font=("Segoe UI", 15, "bold"), command=self._start,
        )
        self.start_btn.pack(fill="x", pady=(0, 12))

        # ── Progress bar ──────────────────────────────────────────────
        self.progress = ctk.CTkProgressBar(main, height=6, corner_radius=3)
        self.progress.pack(fill="x", pady=(0, 8))
        self.progress.set(0)

        # ── Log area ──────────────────────────────────────────────────
        log_label = ctk.CTkLabel(main, text="Log", font=("Segoe UI", 13, "bold"))
        log_label.pack(anchor="w", pady=(0, 4))

        self.log_box = ctk.CTkTextbox(
            main, height=180, font=("Consolas", 11),
            corner_radius=10, border_width=1,
            state="disabled",
        )
        self.log_box.pack(fill="both", expand=True)

        # ── LibreOffice status ────────────────────────────────────────
        lo_status = "✅ LibreOffice found" if self.soffice_path else "⚠ LibreOffice not found — .doc files will be skipped"
        lo_color = "#66d9a0" if self.soffice_path else "#ffaa66"
        lo_label = ctk.CTkLabel(main, text=lo_status, font=("Segoe UI", 11),
                                text_color=lo_color)
        lo_label.pack(anchor="w", pady=(6, 0))

    def _browse_folder(self):
        path = filedialog.askdirectory(title="Select folder with documents")
        if path:
            self.folder_var.set(path)

    def _add_row(self):
        row = ReplacementRow(self.rows_container, on_remove=self._remove_row)
        row.pack(fill="x", pady=3)
        self.replacement_rows.append(row)

    def _remove_row(self, row):
        if len(self.replacement_rows) <= 1:
            return  # Keep at least one row
        row.destroy()
        self.replacement_rows.remove(row)

    def _log(self, message):
        self.log_box.configure(state="normal")
        self.log_box.insert("end", message + "\n")
        self.log_box.see("end")
        self.log_box.configure(state="disabled")

    def _start(self):
        if self.is_running:
            return

        folder = self.folder_var.get().strip()
        if not folder or not os.path.isdir(folder):
            self._log("❌ Please select a valid folder.")
            return

        replacements = [r.get_pair() for r in self.replacement_rows]
        replacements = [(f, r) for f, r in replacements if f]
        if not replacements:
            self._log("❌ Please add at least one find word.")
            return

        self.is_running = True
        self.start_btn.configure(state="disabled", text="⏳  Processing...")
        self.progress.set(0)

        # Clear log
        self.log_box.configure(state="normal")
        self.log_box.delete("1.0", "end")
        self.log_box.configure(state="disabled")

        case_sensitive = self.case_var.get()

        thread = threading.Thread(
            target=self._run_replacements,
            args=(folder, replacements, case_sensitive),
            daemon=True,
        )
        thread.start()

    def _run_replacements(self, folder, replacements, case_sensitive):
        # Collect all supported files
        all_files = []
        for root, dirs, files in os.walk(folder):
            for fname in files:
                ext = os.path.splitext(fname)[1].lower()
                full_path = os.path.join(root, fname)
                if ext in SUPPORTED_EXTENSIONS:
                    all_files.append(full_path)

        total = len(all_files)
        if total == 0:
            self.after(0, lambda: self._log("⚠ No supported documents found in the selected folder."))
            self.after(0, self._finish)
            return

        self.after(0, lambda: self._log(f"🔍 Found {total} document(s) to process."))
        self.after(0, lambda: self._log(f"📝 Replacements: {len(replacements)} rule(s)\n"))

        modified_count = 0
        error_count = 0

        for i, filepath in enumerate(all_files):
            rel = os.path.relpath(filepath, folder)
            ext = os.path.splitext(filepath)[1].lower()

            try:
                if ext == ".docx":
                    changed = process_docx(filepath, replacements, case_sensitive)
                elif ext == ".odt":
                    changed = process_odt(filepath, replacements, case_sensitive)
                elif ext == ".doc":
                    changed = process_doc(
                        filepath, replacements, case_sensitive,
                        self.soffice_path,
                        lambda msg: self.after(0, lambda m=msg: self._log(m))
                    )
                else:
                    changed = False

                if changed:
                    modified_count += 1
                    self.after(0, lambda r=rel: self._log(f"  ✅ Modified: {r}"))
                else:
                    self.after(0, lambda r=rel: self._log(f"  ⏭ No changes: {r}"))

            except Exception as e:
                error_count += 1
                self.after(0, lambda r=rel, err=e: self._log(f"  ❌ Error: {r} — {err}"))

            # Update progress
            progress_val = (i + 1) / total
            self.after(0, lambda v=progress_val: self.progress.set(v))

        summary = (
            f"\n{'─' * 50}\n"
            f"✅ Done! Processed {total} file(s).\n"
            f"   Modified: {modified_count}  |  Unchanged: {total - modified_count - error_count}  |  Errors: {error_count}"
        )
        self.after(0, lambda: self._log(summary))
        self.after(0, self._finish)

    def _finish(self):
        self.is_running = False
        self.start_btn.configure(state="normal", text="▶  Start Replacing")


if __name__ == "__main__":
    app = App()
    app.mainloop()
