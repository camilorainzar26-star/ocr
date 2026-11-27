"""
Open a window for the PDF converter.

Run this file and the window appears. No extra packages.
Choose PDF files, one folder, or several folders, then click Convert.
"""

from __future__ import annotations

import ctypes
import queue
import sys
import threading
import tkinter as tk
import uuid
from ctypes import wintypes
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

import pdf_to_pdf

HERE = Path(__file__).resolve().parent
OUTPUT_DIR = HERE / "output"


class GUID(ctypes.Structure):
    _fields_ = [
        ("Data1", ctypes.c_ulong),
        ("Data2", ctypes.c_ushort),
        ("Data3", ctypes.c_ushort),
        ("Data4", ctypes.c_ubyte * 8),
    ]


def _guid(text: str) -> GUID:
    value = uuid.UUID(text)
    return GUID(
        value.time_low,
        value.time_mid,
        value.time_hi_version,
        (ctypes.c_ubyte * 8).from_buffer_copy(value.bytes[8:]),
    )


def _com_method(pointer, index, restype, *argtypes):
    table = ctypes.cast(pointer, ctypes.POINTER(ctypes.POINTER(ctypes.c_void_p)))[0]
    prototype = ctypes.WINFUNCTYPE(restype, ctypes.c_void_p, *argtypes)
    return prototype(table[index])


def pick_folders(owner, title: str) -> list[Path] | None:
    """Open the Windows folder dialog so several folders can be chosen at once.

    Returns None when that dialog cannot be opened.
    """
    if sys.platform != "win32":
        return None
    ole32 = ctypes.windll.ole32
    ole32.CoInitialize(None)
    dialog = ctypes.c_void_p()
    created = ole32.CoCreateInstance(
        ctypes.byref(_guid("DC1C5A9C-E88A-4dde-A5A1-60F82A20AEF7")),
        None,
        1,
        ctypes.byref(_guid("D57C7288-D4AD-4768-BE02-9D969532D960")),
        ctypes.byref(dialog),
    )
    if created != 0 or not dialog.value:
        return None
    try:
        options = ctypes.c_uint()
        _com_method(dialog, 10, ctypes.HRESULT, ctypes.POINTER(ctypes.c_uint))(dialog, ctypes.byref(options))
        # Pick folders, allow more than one, and only real paths.
        flags = options.value | 0x20 | 0x40 | 0x200 | 0x800
        _com_method(dialog, 9, ctypes.HRESULT, ctypes.c_uint)(dialog, flags)
        _com_method(dialog, 17, ctypes.HRESULT, ctypes.c_wchar_p)(dialog, title)
        shown = _com_method(dialog, 3, ctypes.HRESULT, wintypes.HWND)(dialog, wintypes.HWND(owner))
        if shown != 0:
            return []  # The person closed the dialog.
        results = ctypes.c_void_p()
        got = _com_method(dialog, 27, ctypes.HRESULT, ctypes.POINTER(ctypes.c_void_p))(dialog, ctypes.byref(results))
        if got != 0 or not results.value:
            return []
        try:
            count = ctypes.c_uint()
            _com_method(results, 3, ctypes.HRESULT, ctypes.POINTER(ctypes.c_uint))(results, ctypes.byref(count))
            paths: list[Path] = []
            for index in range(count.value):
                item = ctypes.c_void_p()
                _com_method(results, 4, ctypes.HRESULT, ctypes.c_uint, ctypes.POINTER(ctypes.c_void_p))(
                    results, index, ctypes.byref(item)
                )
                if not item.value:
                    continue
                try:
                    name = ctypes.c_wchar_p()
                    _com_method(item, 5, ctypes.HRESULT, ctypes.c_int, ctypes.POINTER(ctypes.c_wchar_p))(
                        item, 0x80058000, ctypes.byref(name)
                    )
                    if name.value:
                        paths.append(Path(name.value))
                    if name:
                        ole32.CoTaskMemFree(name)
                finally:
                    _com_method(item, 2, ctypes.c_ulong)(item)
            return paths
        finally:
            _com_method(results, 2, ctypes.c_ulong)(results)
    finally:
        _com_method(dialog, 2, ctypes.c_ulong)(dialog)


class QueueWriter:
    def __init__(self, log_queue: queue.Queue) -> None:
        self.log_queue = log_queue

    def write(self, text: str) -> None:
        if text:
            self.log_queue.put(text)

    def flush(self) -> None:
        return None


def unique_dest(out_dir: Path, pdf: Path, used: set[Path]) -> Path:
    dest = out_dir / pdf.name
    number = 2
    while dest.resolve() in used or dest.resolve() == pdf.resolve():
        dest = out_dir / f"{pdf.stem} ({number}){pdf.suffix}"
        number += 1
    used.add(dest.resolve())
    return dest


def collect_pdfs(paths: list[Path], out_dir: Path, recursive: bool) -> list[Path]:
    found: list[Path] = []
    seen: set[Path] = set()
    for path in paths:
        if path.is_file() and path.suffix.lower() == ".pdf":
            batch = [path.resolve()]
        elif path.is_dir():
            batch = pdf_to_pdf.find_pdfs(path.resolve(), recursive, out_dir.resolve())
        else:
            print(f"Missing: {path}")
            continue
        for pdf in batch:
            if pdf.suffix.lower() != ".pdf" or pdf in seen:
                continue
            seen.add(pdf)
            found.append(pdf)
    return found


def convert_selection(paths: list[Path], out_dir: Path, recursive: bool, page_from: int, page_to: int) -> int:
    pdf_to_pdf.configure_stdio()
    if sys.platform != "win32":
        print("This script draws PDF pages with Windows. Run it on Windows 10 or 11.")
        return 1
    exe = pdf_to_pdf.find_tesseract()
    if exe is None:
        print("Tesseract is not installed.")
        print("Install Tesseract OCR once. After that, this script works offline.")
        print("Include the English, Russian, and Chinese language files.")
        return 1
    try:
        languages = pdf_to_pdf.resolve_languages("", pdf_to_pdf.installed_languages(exe))
    except RuntimeError as exc:
        print(exc)
        return 1
    print(f"OCR languages: {languages}")
    if page_from or page_to:
        print(f"Page range: {page_from or 1} to {page_to or 'end'}")
    out_dir.mkdir(parents=True, exist_ok=True)
    pdfs = collect_pdfs(paths, out_dir, recursive)
    if not pdfs:
        print("No PDF files in the selection.")
        return 1
    used: set[Path] = set()
    jobs = [(pdf, unique_dest(out_dir, pdf, used)) for pdf in pdfs]
    print(f"Output: {out_dir}")
    print(f"PDFs: {len(jobs)}")
    return pdf_to_pdf.convert(jobs, exe, languages, 300, page_from or 1, page_to or 0)


class ConverterWindow:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.running = False
        self.paths: list[Path] = []
        self.log_queue: queue.Queue = queue.Queue()
        root.title("Searchable PDF")
        root.geometry("760x620")
        root.minsize(640, 480)

        intro = (
            "Select PDF files, one folder, or several folders.\n"
            "Each file becomes a searchable PDF in the output folder. "
            "Leave the page boxes blank to read every page."
        )
        ttk.Label(root, text=intro, justify="left", wraplength=720).pack(fill="x", padx=12, pady=(12, 6))

        list_frame = ttk.Frame(root)
        list_frame.pack(fill="both", expand=True, padx=12, pady=4)
        scroll = ttk.Scrollbar(list_frame)
        scroll.pack(side="right", fill="y")
        self.box = tk.Listbox(list_frame, selectmode=tk.EXTENDED, yscrollcommand=scroll.set)
        self.box.pack(side="left", fill="both", expand=True)
        scroll.config(command=self.box.yview)

        button_row = ttk.Frame(root)
        button_row.pack(fill="x", padx=12, pady=6)
        ttk.Button(button_row, text="Add files", command=self.add_files).pack(side="left")
        ttk.Button(button_row, text="Add folder", command=self.add_folder).pack(side="left", padx=(6, 0))
        ttk.Button(button_row, text="Add folders", command=self.add_folders).pack(side="left", padx=(6, 0))
        self.recursive = tk.BooleanVar(value=False)
        ttk.Checkbutton(button_row, text="Include subfolders", variable=self.recursive).pack(side="left", padx=(10, 0))
        ttk.Button(button_row, text="Remove", command=self.remove_selected).pack(side="left", padx=(16, 0))
        ttk.Button(button_row, text="Clear", command=self.clear_files).pack(side="left", padx=(6, 0))

        options = ttk.Frame(root)
        options.pack(fill="x", padx=12, pady=4)
        ttk.Label(options, text="Output folder").pack(side="left")
        self.output_var = tk.StringVar(value=str(OUTPUT_DIR))
        ttk.Entry(options, textvariable=self.output_var).pack(side="left", fill="x", expand=True, padx=8)
        ttk.Button(options, text="Browse", command=self.browse_output).pack(side="left")

        pages = ttk.Frame(root)
        pages.pack(fill="x", padx=12, pady=4)
        ttk.Label(pages, text="From page").pack(side="left")
        self.from_page = ttk.Entry(pages, width=6)
        self.from_page.pack(side="left", padx=(6, 14))
        ttk.Label(pages, text="To page").pack(side="left")
        self.to_page = ttk.Entry(pages, width=6)
        self.to_page.pack(side="left", padx=(6, 14))
        ttk.Label(pages, text="Blank reads every page").pack(side="left")

        self.log = tk.Text(root, height=10, wrap="word", state="disabled")
        self.log.pack(fill="both", expand=False, padx=12, pady=(4, 8))

        self.button = ttk.Button(root, text="Convert", command=self.start)
        self.button.pack(padx=12, pady=(0, 12), anchor="e")
        root.protocol("WM_DELETE_WINDOW", self.close)
        self.root.after(100, self.drain)

    def refresh(self) -> None:
        self.box.delete(0, tk.END)
        for path in self.paths:
            self.box.insert(tk.END, str(path))

    def add_paths(self, new_paths: list[Path]) -> None:
        existing = {str(path).lower() for path in self.paths}
        for path in new_paths:
            key = str(path).lower()
            if key not in existing:
                self.paths.append(path)
                existing.add(key)
        self.refresh()

    def add_files(self) -> None:
        picked = filedialog.askopenfilenames(
            title="Select PDF files",
            filetypes=[("PDF", "*.pdf"), ("All files", "*.*")],
        )
        self.add_paths([Path(item) for item in picked])

    def add_folder(self) -> None:
        folder = filedialog.askdirectory(title="Select a folder of PDF files")
        if folder:
            self.add_paths([Path(folder)])

    def add_folders(self) -> None:
        try:
            picked = pick_folders(self.root.winfo_id(), "Select folders of PDF files")
        except Exception as exc:
            messagebox.showinfo("Searchable PDF", f"Could not open the folder list.\n{exc}")
            return
        if picked is None:
            folder = filedialog.askdirectory(title="Select a folder of PDF files")
            picked = [Path(folder)] if folder else []
        self.add_paths(picked)

    def remove_selected(self) -> None:
        for index in reversed(self.box.curselection()):
            del self.paths[index]
        self.refresh()

    def clear_files(self) -> None:
        self.paths.clear()
        self.refresh()

    def browse_output(self) -> None:
        folder = filedialog.askdirectory(title="Select the output folder")
        if folder:
            self.output_var.set(folder)

    def page_arg(self, value: str) -> str | None:
        value = value.strip()
        if not value:
            return ""
        if value.isdigit() and int(value) >= 1:
            return value
        return None

    def start(self) -> None:
        if self.running:
            return
        if not self.paths:
            messagebox.showinfo("Searchable PDF", "Add at least one PDF file or a folder first.")
            return
        target = self.output_var.get().strip()
        if not target:
            messagebox.showinfo("Searchable PDF", "Choose a folder for the searchable PDFs.")
            return
        first = self.page_arg(self.from_page.get())
        last = self.page_arg(self.to_page.get())
        if first is None or last is None:
            messagebox.showinfo("Searchable PDF", "Page numbers must be 1 or higher.")
            return
        if first and last and int(last) < int(first):
            messagebox.showinfo("Searchable PDF", "To page cannot be before From page.")
            return
        self.running = True
        self.button.configure(state="disabled")
        self.append(f"Converting {len(self.paths)} selection(s)...\n")
        threading.Thread(
            target=self.run_convert,
            args=(list(self.paths), Path(target), self.recursive.get(), int(first or 0), int(last or 0)),
            daemon=True,
        ).start()

    def run_convert(self, paths: list[Path], out_dir: Path, recursive: bool, page_from: int, page_to: int) -> None:
        writer = QueueWriter(self.log_queue)
        old_out, old_err = sys.stdout, sys.stderr
        sys.stdout = writer
        sys.stderr = writer
        try:
            code = convert_selection(paths, out_dir, recursive, page_from, page_to)
            self.log_queue.put(f"\nFinished (code {code}).\n")
        except Exception as exc:
            self.log_queue.put(f"\nFailed: {exc}\n")
        finally:
            sys.stdout = old_out
            sys.stderr = old_err
            self.log_queue.put(None)

    def drain(self) -> None:
        try:
            while True:
                item = self.log_queue.get_nowait()
                if item is None:
                    self.running = False
                    self.button.configure(state="normal")
                    continue
                self.append(item)
        except queue.Empty:
            pass
        if self.root.winfo_exists():
            self.root.after(100, self.drain)

    def append(self, text: str) -> None:
        self.log.configure(state="normal")
        self.log.insert("end", text)
        self.log.see("end")
        self.log.configure(state="disabled")

    def close(self) -> None:
        self.root.destroy()


def main() -> None:
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    root = tk.Tk()
    ConverterWindow(root)
    root.mainloop()


if __name__ == "__main__":
    main()
