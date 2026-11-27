
## Tesseract

Run the downloaded `tesseract-ocr-w64-setup-....exe`.

- Accept the default folder: `C:\Program Files\Tesseract-OCR`.
- English is enough from the installer. You do not need to download other languages inside the installer.
- OSD is not used. You can leave it unchecked.

When setup finishes, `C:\Program Files\Tesseract-OCR\tesseract.exe` should exist.

## Russian and Chinese

On the tessdata page, open each file and use its **Download** button:

| File | Language |
|---|---|
| `eng.traineddata` | English. Already installed with Tesseract in most setups. Download it only if that file is missing. |
| `rus.traineddata` | Russian |
| `chi_sim.traineddata` | Chinese, simplified |

Copy the downloaded files into:

`C:\Program Files\Tesseract-OCR\tessdata`

Leave the names unchanged. Windows may ask for administrator permission to copy into `Program Files`.

Traditional Chinese is a different file, `chi_tra.traineddata`. This tool does not load it unless you ask for it.

Check the languages:

```bat
python pdf_to_pdf.py --languages
```

You should see `eng`, `rus`, and `chi_sim`.


## Use the window

Double-click `open_ui.bat`.

- **Add files** selects one or more PDFs.
- **Add folder** selects one folder.
- **Add folders** selects several folders. Hold Ctrl or Shift while clicking.
- **Include subfolders** also reads PDFs inside folders you added.
- **Remove** and **Clear** change the list.
- **Output folder** is where the searchable PDFs are written. **Browse** changes it.
- **From page** and **To page** read only that range. Leave both blank to read every page. The result contains only the pages you chose.
- **Convert** starts the work.

The window uses English, Russian, and simplified Chinese together when those three files are installed.

## Use the command

Put PDFs in the `input` folder, then double-click `convert_folder.bat`. Results go to the `output` folder, with the same file names.

Or run:

```bat
python pdf_to_pdf.py
python pdf_to_pdf.py --from-page 2 --to-page 4
python pdf_to_pdf.py "C:\scans\one.pdf" --out "C:\scans\out"
```

Page numbers start at 1. `--from-page 2` reads from page 2 through the end. `--to-page 4` reads from page 1 through page 4.
