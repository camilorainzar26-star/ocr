"""
Turn scanned PDFs into searchable PDFs that still look the same.

Python's standard library only. No pip packages.
Windows draws each page. Tesseract reads the words, including English,
Russian, and Chinese when those language files are installed.
The new PDF keeps the picture and places invisible text on the words.

Put the uneditable PDFs in the input folder next to this script.
The editable PDFs are written to the output folder.

Examples:
    python pdf_to_pdf.py
    python pdf_to_pdf.py --from-page 2 --to-page 4
"""

from __future__ import annotations

import argparse
import json
import os
import shutil
import subprocess
import sys
import tempfile
import threading
import time
from pathlib import Path


# Windows PowerShell calls the OCR and PDF APIs that are already in Windows.
# Those APIs are not in Python's standard library, and this keeps the script
# free of extra packages.
PS_SCRIPT = r"""
param(
    [string]$ListFile = "",
    [Parameter(Mandatory = $true)][string]$WorkDir,
    [string]$Language = "",
    [int]$Dpi = 300,
    [int]$PageFrom = 1,
    [int]$PageTo = 0,
    [switch]$ListLanguages
)

$ErrorActionPreference = "Stop"
$ProgressPreference = "SilentlyContinue"

function Say([string]$Text) {
    [Console]::Out.WriteLine($Text)
    [Console]::Out.Flush()
}

function Get-ErrorText($Err) {
    $ex = $Err.Exception
    if ($null -eq $ex) { return [string]$Err }
    $guard = 0
    while ($null -ne $ex.InnerException -and $guard -lt 8) {
        $ex = $ex.InnerException
        $guard++
    }
    if ($ex.Message) { return [string]$ex.Message }
    return [string]$ex
}

function Fail([string]$Message) {
    $utf8 = New-Object System.Text.UTF8Encoding $false
    [System.IO.File]::WriteAllText((Join-Path $WorkDir "fatal.txt"), $Message, $utf8)
    Say "FATAL"
    exit 2
}

function ConvertTo-JsonString([string]$Value) {
    if ($null -eq $Value) { return '""' }
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append('"')
    foreach ($ch in $Value.ToCharArray()) {
        $c = [int]$ch
        if ($c -eq 8) { [void]$sb.Append('\b') }
        elseif ($c -eq 9) { [void]$sb.Append('\t') }
        elseif ($c -eq 10) { [void]$sb.Append('\n') }
        elseif ($c -eq 12) { [void]$sb.Append('\f') }
        elseif ($c -eq 13) { [void]$sb.Append('\r') }
        elseif ($c -eq 34) { [void]$sb.Append('\"') }
        elseif ($c -eq 92) { [void]$sb.Append('\\') }
        elseif ($c -lt 32) { [void]$sb.AppendFormat('\u{0:x4}', $c) }
        else { [void]$sb.Append($ch) }
    }
    [void]$sb.Append('"')
    return $sb.ToString()
}

try {
    $utf8out = New-Object System.Text.UTF8Encoding -ArgumentList $false
    $stdout = New-Object System.IO.StreamWriter -ArgumentList ([Console]::OpenStandardOutput()), $utf8out, 256
    $stdout.AutoFlush = $true
    [Console]::SetOut($stdout)

    if ($Dpi -lt 72) { $Dpi = 72 }
    if ($Dpi -gt 600) { $Dpi = 600 }
    $script:Dpi = $Dpi

    Add-Type -AssemblyName System.Runtime.WindowsRuntime
    $null = [Windows.Storage.StorageFile, Windows.Storage, ContentType=WindowsRuntime]
    $null = [Windows.Data.Pdf.PdfDocument, Windows.Data.Pdf, ContentType=WindowsRuntime]
    $null = [Windows.Data.Pdf.PdfPageRenderOptions, Windows.Data.Pdf, ContentType=WindowsRuntime]
    $null = [Windows.Storage.Streams.InMemoryRandomAccessStream, Windows.Storage.Streams, ContentType=WindowsRuntime]
    $null = [Windows.Graphics.Imaging.BitmapDecoder, Windows.Graphics.Imaging, ContentType=WindowsRuntime]
    $null = [Windows.Graphics.Imaging.BitmapEncoder, Windows.Graphics.Imaging, ContentType=WindowsRuntime]
    $null = [Windows.Graphics.Imaging.BitmapPixelFormat, Windows.Graphics.Imaging, ContentType=WindowsRuntime]
    $null = [Windows.Graphics.Imaging.BitmapAlphaMode, Windows.Graphics.Imaging, ContentType=WindowsRuntime]
    $script:HaveColor = $false
    try {
        $null = [Windows.UI.Color, Windows.Foundation, ContentType=WindowsRuntime]
        $script:HaveColor = $true
    } catch {
        $script:HaveColor = $false
    }

    $script:AsTaskGeneric = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {
        $_.Name -eq "AsTask" -and $_.GetParameters().Count -eq 1 -and
        $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1'
    } | Select-Object -First 1)

    $script:AsTaskAction = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {
        $_.Name -eq "AsTask" -and -not $_.IsGenericMethod -and $_.GetParameters().Count -eq 1 -and
        $_.GetParameters()[0].ParameterType.Name -eq "IAsyncAction"
    } | Select-Object -First 1)

    if ($null -eq $script:AsTaskGeneric -or $null -eq $script:AsTaskAction) {
        Fail "Could not load the Windows PDF reader."
    }

    function Await($Operation, $ResultType) {
        $method = $script:AsTaskGeneric.MakeGenericMethod($ResultType)
        $holder = [object[]]::new(1)
        $holder[0] = $Operation
        $task = $method.Invoke($null, $holder)
        $null = $task.Wait()
        return $task.Result
    }

    function Wait-Action($Action) {
        $holder = [object[]]::new(1)
        $holder[0] = $Action
        $task = $script:AsTaskAction.Invoke($null, $holder)
        $null = $task.Wait()
    }

    function Save-Jpeg($Bitmap, $Path) {
        $out = New-Object Windows.Storage.Streams.InMemoryRandomAccessStream
        try {
            $encoder = Await ([Windows.Graphics.Imaging.BitmapEncoder]::CreateAsync([Windows.Graphics.Imaging.BitmapEncoder]::JpegEncoderId, $out)) ([Windows.Graphics.Imaging.BitmapEncoder])
            $encoder.SetSoftwareBitmap($Bitmap)
            Wait-Action ($encoder.FlushAsync())
            $null = $out.Seek([uint64]0)
            if ([int64]$out.Size -le 0) { throw "Could not save the page image." }
            $net = [System.IO.WindowsRuntimeStreamExtensions]::AsStream($out)
            try {
                $file = [System.IO.File]::Create($Path)
                try { $net.CopyTo($file) } finally { $file.Dispose() }
            } finally { $net.Dispose() }
        } finally {
            $out.Dispose()
        }
    }

    $utf8 = New-Object System.Text.UTF8Encoding $false
    if ($ListLanguages) { exit 0 }

    if ([string]::IsNullOrWhiteSpace($ListFile) -or -not (Test-Path -LiteralPath $ListFile)) {
        Fail "The list of PDFs was not found."
    }
    $paths = [System.IO.File]::ReadAllLines($ListFile, $utf8)

    for ($idx = 0; $idx -lt $paths.Count; $idx++) {
        $path = $paths[$idx]
        if ([string]::IsNullOrWhiteSpace($path)) { continue }

        Say "START $idx"
        $jsonPath = Join-Path $WorkDir ("{0:D4}.jsonl" -f $idx)
        $json = $null
        $pdf = $null
        try {
            $json = New-Object System.IO.StreamWriter $jsonPath, $false, $utf8
            $file = Await ([Windows.Storage.StorageFile]::GetFileFromPathAsync($path)) ([Windows.Storage.StorageFile])
            $pdf = Await ([Windows.Data.Pdf.PdfDocument]::LoadFromFileAsync($file)) ([Windows.Data.Pdf.PdfDocument])
            if ($pdf.PageCount -eq 0) {
                throw "The PDF has no pages."
            }
            if ($PageFrom -lt 1) { $PageFrom = 1 }
            if ($PageTo -lt 1 -or $PageTo -gt $pdf.PageCount) { $PageTo = $pdf.PageCount }
            if ($PageFrom -gt $pdf.PageCount) {
                throw "This PDF has $($pdf.PageCount) pages. The selected range starts at page $PageFrom."
            }
            $rendered = 0

            for ($i = 0; $i -lt $pdf.PageCount; $i++) {
                $pageNumber = $i + 1
                if ($pageNumber -lt $PageFrom) { continue }
                if ($pageNumber -gt $PageTo) { break }
                $rendered++
                $page = $null
                $stream = $null
                $bitmap = $null
                try {
                    $page = $pdf.GetPage([uint32]$i)
                    $dipW = [int][Math]::Round([double]$page.Size.Width)
                    $dipH = [int][Math]::Round([double]$page.Size.Height)

                    $limit = 4500.0
                    $destW = [double]$page.Size.Width * ($script:Dpi / 96.0)
                    $destH = [double]$page.Size.Height * ($script:Dpi / 96.0)
                    $longSide = [Math]::Max($destW, $destH)
                    if ($longSide -gt $limit -and $longSide -gt 0) {
                        $fit = $limit / $longSide
                        $destW = $destW * $fit
                        $destH = $destH * $fit
                    }
                    if ($destW -lt 40) { $destW = 40 }
                    if ($destH -lt 40) { $destH = 40 }

                    $options = New-Object Windows.Data.Pdf.PdfPageRenderOptions
                    $options.DestinationWidth = [uint32][Math]::Round($destW)
                    $options.DestinationHeight = [uint32][Math]::Round($destH)
                    if ($script:HaveColor) {
                        $white = New-Object Windows.UI.Color
                        $white.A = 255
                        $white.R = 255
                        $white.G = 255
                        $white.B = 255
                        $options.BackgroundColor = $white
                    }

                    $stream = New-Object Windows.Storage.Streams.InMemoryRandomAccessStream
                    Wait-Action ($page.RenderToStreamAsync($stream, $options))
                    if ($stream.Size -eq 0) {
                        throw "Windows could not draw this page."
                    }
                    $null = $stream.Seek([uint64]0)

                    $decoder = Await ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync($stream)) ([Windows.Graphics.Imaging.BitmapDecoder])
                    try {
                        $bitmap = Await ($decoder.GetSoftwareBitmapAsync(
                            [Windows.Graphics.Imaging.BitmapPixelFormat]::Bgra8,
                            [Windows.Graphics.Imaging.BitmapAlphaMode]::Premultiplied
                        )) ([Windows.Graphics.Imaging.SoftwareBitmap])
                    } catch {
                        $bitmap = Await ($decoder.GetSoftwareBitmapAsync()) ([Windows.Graphics.Imaging.SoftwareBitmap])
                    }

                    $jpgName = "{0:D4}_{1:D4}.jpg" -f $idx, ($i + 1)
                    Save-Jpeg $bitmap (Join-Path $WorkDir $jpgName)
                    $pixW = [int]$bitmap.PixelWidth
                    $pixH = [int]$bitmap.PixelHeight
                    $json.WriteLine(('{{"t":"page","n":{0},"w":{1},"h":{2},"pw":{3},"ph":{4},"img":{5}}}' -f ($i + 1), $dipW, $dipH, $pixW, $pixH, (ConvertTo-JsonString $jpgName)))
                    $json.Flush()
                    Say "PAGE $idx $($i + 1) $($pdf.PageCount)"
                } catch {
                    $json.WriteLine(('{{"t":"error","m":{0}}}' -f (ConvertTo-JsonString (Get-ErrorText $_))))
                    $json.Flush()
                    Say "PAGE $idx $($i + 1) $($pdf.PageCount)"
                    break
                } finally {
                    if ($null -ne $bitmap) { try { $bitmap.Dispose() } catch {} }
                    if ($null -ne $stream) { try { $stream.Dispose() } catch {} }
                    if ($null -ne $page) { try { $page.Dispose() } catch {} }
                }
            }
            if ($rendered -eq 0) {
                throw "No pages were inside the selected range."
            }
        } catch {
            $message = Get-ErrorText $_
            if ($null -ne $json) {
                $json.WriteLine(('{{"t":"error","m":{0}}}' -f (ConvertTo-JsonString $message)))
                $json.Flush()
            } else {
                [System.IO.File]::WriteAllText($jsonPath, ('{{"t":"error","m":{0}}}' -f (ConvertTo-JsonString $message)) + "`r`n", $utf8)
            }
        } finally {
            if ($null -ne $json) {
                try { $json.Flush() } catch {}
                try { $json.Dispose() } catch {}
                $json = $null
            }
            if ($null -ne $pdf) {
                try { $pdf.Dispose() } catch {}
                $pdf = $null
            }
        }
        Say "DONE $idx"
    }

    Say "ALLDONE"
    exit 0
} catch {
    Fail (Get-ErrorText $_)
}
"""


def configure_stdio() -> None:
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass


def powershell_exe() -> str:
    root = os.environ.get("SystemRoot", r"C:\Windows")
    candidate = os.path.join(root, "System32", "WindowsPowerShell", "v1.0", "powershell.exe")
    if os.path.isfile(candidate):
        return candidate
    return "powershell.exe"


def find_pdfs(root: Path, recursive: bool, out_dir: Path) -> list[Path]:
    iterator = root.rglob("*.pdf") if recursive else root.glob("*.pdf")
    out_dir = out_dir.resolve()
    found: list[Path] = []
    for path in iterator:
        if not path.is_file():
            continue
        resolved = path.resolve()
        # Skip PDFs that already sit in a separate output folder. Do not skip
        # the input folder itself when the new PDFs are written beside them.
        if out_dir != root.resolve() and (resolved == out_dir or out_dir in resolved.parents):
            continue
        found.append(resolved)
    return sorted(found, key=lambda item: str(item).lower())


def friendly_error(message: str) -> str:
    text = " ".join(message.split())
    lowered = text.lower()
    if "password" in lowered or "0x8007052b" in lowered:
        return "This PDF is password protected. Remove the password, then run the conversion again."
    if any(code in lowered for code in ("0x80004005", "0x80048014", "0x80048040")):
        return "Windows could not open this PDF. It may be damaged, or it is not a standard PDF."
    if "hresult" in lowered:
        return "Windows could not open this PDF. It may be damaged or password protected."
    return text


def pdf_header_problem(path: Path) -> str | None:
    try:
        with path.open("rb") as handle:
            blob = handle.read(1024)
    except OSError as exc:
        return str(exc)
    if b"%PDF-" not in blob:
        return "This file is not a PDF."
    return None


# Names Tesseract uses for its language files.
_LANG_ALIASES = {
    "en": "eng",
    "en-us": "eng",
    "english": "eng",
    "ru": "rus",
    "ru-ru": "rus",
    "russian": "rus",
    "zh": "chi_sim",
    "zh-cn": "chi_sim",
    "chinese": "chi_sim",
    "zh-tw": "chi_tra",
}
_LANG_LABELS = {
    "eng": "English",
    "rus": "Russian",
    "chi_sim": "Chinese Simplified",
    "chi_tra": "Chinese Traditional",
}
_PREFERRED_LANGS = ("eng", "rus", "chi_sim")

_TOUNICODE = b"""/CIDInit /ProcSet findresource begin
12 dict begin
begincmap
/CIDSystemInfo << /Registry (Adobe) /Ordering (UCS) /Supplement 0 >> def
/CMapName /Adobe-Identity-UCS def
/CMapType 2 def
1 begincodespacerange
<0000> <FFFF>
endcodespacerange
1 beginbfrange
<0000> <FFFF> <0000>
endbfrange
endcmap
CMapName currentdict /CMap defineresource pop
end
end
"""


def find_tesseract() -> Path | None:
    candidates = [
        os.environ.get("TESSERACT_EXE", ""),
        r"C:\Program Files\Tesseract-OCR\tesseract.exe",
        r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe",
    ]
    for candidate in candidates:
        if candidate and Path(candidate).is_file():
            return Path(candidate)
    found = shutil.which("tesseract")
    if found:
        return Path(found)
    return None


def tessdata_dir(exe: Path) -> Path:
    return exe.parent / "tessdata"


def installed_languages(exe: Path) -> list[str]:
    folder = tessdata_dir(exe)
    if not folder.is_dir():
        return []
    return sorted(path.stem for path in folder.glob("*.traineddata") if path.stem != "osd")


def resolve_languages(requested: str, available: list[str]) -> str:
    if not requested:
        chosen = [code for code in _PREFERRED_LANGS if code in available]
        if not chosen and available:
            chosen = available
        if not chosen:
            raise RuntimeError("Tesseract has no language files.")
        return "+".join(chosen)
    chosen = []
    for piece in requested.replace(",", "+").split("+"):
        key = piece.strip()
        if not key:
            continue
        code = _LANG_ALIASES.get(key.lower(), key)
        if code not in available:
            names = ", ".join(available) or "none"
            raise RuntimeError(f"Tesseract language '{code}' is not installed. Installed: {names}")
        chosen.append(code)
    if not chosen:
        raise RuntimeError("No OCR language was selected.")
    return "+".join(chosen)


def read_tesseract_words(image: Path, exe: Path, languages: str) -> list[dict]:
    creation = getattr(subprocess, "CREATE_NO_WINDOW", 0)
    completed = subprocess.run(
        [
            str(exe),
            str(image),
            "stdout",
            "--tessdata-dir",
            str(tessdata_dir(exe)),
            "-l",
            languages,
            "--psm",
            "3",
            "tsv",
        ],
        capture_output=True,
        creationflags=creation,
    )
    if completed.returncode != 0:
        detail = completed.stderr.decode("utf-8", errors="replace").strip()
        raise OSError(detail or f"Tesseract could not read {image.name}")
    words = []
    for line in completed.stdout.decode("utf-8", errors="replace").splitlines()[1:]:
        columns = line.split("\t")
        if len(columns) < 12 or columns[0] != "5":
            continue
        text = columns[11].strip()
        if not text:
            continue
        try:
            if float(columns[10]) < 0:
                continue
            words.append(
                {
                    "x": int(float(columns[6])),
                    "y": int(float(columns[7])),
                    "w": max(1, int(float(columns[8]))),
                    "h": max(1, int(float(columns[9]))),
                    "s": text,
                }
            )
        except ValueError:
            continue
    return words


def pdf_utf16(text: str) -> bytes:
    encoded = text.encode("utf-16-be")
    literal = bytearray(b"(\xfe\xff")
    for byte in encoded:
        if byte in (0x28, 0x29, 0x5C):
            literal.extend(b"\\" + bytes((byte,)))
        elif byte < 32 or byte > 126:
            literal.extend(f"\\{byte:03o}".encode("ascii"))
        else:
            literal.append(byte)
    literal.append(0x29)
    return bytes(literal)


def pdf_hex_text(text: str) -> bytes:
    codes = []
    for char in text.replace("\r", " ").replace("\n", " "):
        code = ord(char)
        if code < 32 or code > 0xFFFF:
            continue
        codes.append(f"{code:04X}")
    if not codes:
        return b""
    return f"<{''.join(codes)}>".encode("ascii")


def read_jsonl(path: Path) -> tuple[list[dict], str | None]:
    pages: list[dict] = []
    current: dict | None = None
    error: str | None = None
    if not path.is_file():
        return pages, "the OCR step did not return a result"
    for line_no, raw in enumerate(path.read_text(encoding="utf-8").splitlines(), 1):
        raw = raw.strip()
        if not raw:
            continue
        try:
            record = json.loads(raw)
        except json.JSONDecodeError:
            error = f"could not read the OCR output near line {line_no}"
            break
        kind = record.get("t")
        if kind == "page":
            current = {
                "n": int(record.get("n") or len(pages) + 1),
                "w": int(record.get("w") or 0),
                "h": int(record.get("h") or 0),
                "pix_w": int(record.get("pw") or 0),
                "pix_h": int(record.get("ph") or 0),
                "img": str(record.get("img") or ""),
                "words": [],
            }
            pages.append(current)
        elif kind == "word" and current is not None:
            text = str(record.get("s") or "").strip()
            if text:
                current["words"].append(
                    {
                        "x": int(record.get("x") or 0),
                        "y": int(record.get("y") or 0),
                        "w": int(record.get("w") or 1),
                        "h": int(record.get("h") or 1),
                        "s": text,
                    }
                )
        elif kind == "error":
            error = str(record.get("m") or "unknown error")
    return pages, error


def _stream(extra: str, data: bytes) -> bytes:
    extra = extra.strip()
    body = f"{extra} /Length {len(data)}" if extra else f"/Length {len(data)}"
    return f"<< {body} >>\nstream\n".encode("ascii") + data + b"\nendstream"


def _char_units(code: int) -> int:
    # Matches the /W widths on the font. A full em made every letter look
    # like it had a space after it once a viewer ignored the stretch.
    if code == 32:
        return 300
    if code < 0x0250 or 0x1E00 <= code <= 0x1EFF:
        return 500
    if 0x0400 <= code <= 0x052F:
        return 550
    if code >= 0x2E80:
        return 1000
    return 600


def _is_cjk(char: str) -> bool:
    code = ord(char)
    return (
        0x2E80 <= code <= 0x9FFF
        or 0xF900 <= code <= 0xFAFF
        or 0xAC00 <= code <= 0xD7AF
        or 0x3000 <= code <= 0x303F
        or 0xFF00 <= code <= 0xFFEF
    )


def _is_punct(char: str) -> bool:
    return char in ":：,，.。!！?？;；、()（）[]【】\"“”'‘’"


def _tighten(text: str) -> str:
    """Drop spaces that were inserted inside Chinese, Japanese, or Korean text."""
    chars = list(text.replace("\u3000", " "))
    kept: list[str] = []
    for index, char in enumerate(chars):
        if char != " ":
            kept.append(char)
            continue
        nxt = next((item for item in chars[index + 1 :] if item != " "), "")
        if not kept or not nxt:
            continue
        if _is_cjk(kept[-1]) and _is_cjk(nxt):
            continue
        if _is_cjk(kept[-1]) and _is_punct(nxt):
            continue
        if _is_punct(kept[-1]) and _is_cjk(nxt):
            continue
        if kept[-1] != " ":
            kept.append(" ")
    return "".join(kept).strip()


def _text_units(text: str) -> int:
    total = 0
    for char in text:
        code = ord(char)
        if 32 <= code <= 0xFFFF:
            total += _char_units(code)
    return max(total, 1)


def _reading_lines(words: list[dict]) -> list[dict]:
    """Join words on one line. Close letters stay one word. A real gap becomes one space."""
    pending = [dict(word) for word in words if str(word.get("s") or "").strip()]
    pending.sort(key=lambda word: (word["y"] + word["h"] * 0.5, word["x"]))
    raw_lines: list[dict] = []
    for word in pending:
        center = word["y"] + word["h"] * 0.5
        match = None
        for line in raw_lines:
            if abs(center - line["cy"]) <= max(line["h"], word["h"]) * 0.5:
                match = line
                break
        if match is None:
            raw_lines.append({"cy": center, "h": word["h"], "words": [word]})
            continue
        match["words"].append(word)
        count = len(match["words"])
        match["cy"] = (match["cy"] * (count - 1) + center) / count
        match["h"] = max(match["h"], word["h"])

    lines: list[dict] = []
    for line in raw_lines:
        row = sorted(line["words"], key=lambda word: word["x"])
        text = _tighten(row[0]["s"])
        left = row[0]["x"]
        top = row[0]["y"]
        right = row[0]["x"] + row[0]["w"]
        bottom = row[0]["y"] + row[0]["h"]
        for previous, word in zip(row, row[1:]):
            gap = word["x"] - (previous["x"] + previous["w"])
            height = max(1, min(previous["h"], word["h"]))
            piece = _tighten(word["s"])
            if not piece:
                continue
            previous_text = text.rstrip()
            if previous_text:
                before, after = previous_text[-1], piece[0]
                cjk_pair = (_is_cjk(before) and _is_cjk(after)) or (
                    (_is_cjk(before) and _is_punct(after)) or (_is_punct(before) and _is_cjk(after))
                )
                # Chinese has no spaces between characters, even when the last
                # character or the punctuation sits a little apart.
                if not cjk_pair and gap > height * 0.18:
                    text += " "
            text += piece
            right = max(right, word["x"] + word["w"])
            top = min(top, word["y"])
            bottom = max(bottom, word["y"] + word["h"])
        lines.append({
            "x": left,
            "y": top,
            "w": max(1, right - left),
            "h": max(1, bottom - top),
            "s": _tighten(text),
        })
    return lines


def _page_content(page: dict, page_w: float, page_h: float) -> bytes:
    content = bytearray()
    content.extend(f"q\n{page_w:.2f} 0 0 {page_h:.2f} 0 0 cm\n/Im0 Do\nQ\n".encode("ascii"))
    words = page["words"]
    if not words or page["pix_w"] <= 0 or page["pix_h"] <= 0:
        return bytes(content)
    scale_x = page_w / page["pix_w"]
    scale_y = page_h / page["pix_h"]
    content.extend(b"BT\n3 Tr\n0 Tc\n100 Tz\n")
    for word in _reading_lines(words):
        shown = pdf_hex_text(word["s"])
        if not shown:
            continue
        box_w = max(word["w"] * scale_x, 0.5)
        box_h = max(word["h"] * scale_y, 1.0)
        x = word["x"] * scale_x
        y = page_h - (word["y"] + word["h"]) * scale_y
        font_size = box_w * 1000.0 / _text_units(word["s"])
        if font_size > box_h:
            font_size = box_h
        font_size = max(font_size, 0.5)
        content.extend(
            f"/F1 {font_size:.2f} Tf\n1 0 0 1 {x:.2f} {y:.2f} Tm\n".encode("ascii")
        )
        content.extend(shown)
        content.extend(b" Tj\n")
    content.extend(b"ET\n")
    return bytes(content)


def build_searchable_pdf(title: str, pages: list[dict], image_dir: Path) -> bytes:
    count = len(pages)
    font_id = 3
    info_id = 6

    def content_id(index: int) -> int:
        return 7 + index * 3

    def image_id(index: int) -> int:
        return 8 + index * 3

    def page_id(index: int) -> int:
        return 9 + index * 3

    objects: list[bytes] = [b""] * (6 + count * 3 + 1)
    objects[1] = b"<< /Type /Catalog /Pages 2 0 R >>"
    kids = " ".join(f"{page_id(index)} 0 R" for index in range(count))
    objects[2] = f"<< /Type /Pages /Kids [{kids}] /Count {count} >>".encode("ascii")
    objects[3] = (
        b"<< /Type /Font /Subtype /Type0 /BaseFont /Identity /Encoding /Identity-H "
        b"/DescendantFonts [4 0 R] /ToUnicode 5 0 R >>"
    )
    objects[4] = (
        b"<< /Type /Font /Subtype /CIDFontType2 /BaseFont /Identity "
        b"/CIDSystemInfo << /Registry (Adobe) /Ordering (Identity) /Supplement 0 >> "
        b"/FontDescriptor << /FontName /Identity /Flags 32 /FontBBox [0 -200 1000 1000] "
        b"/ItalicAngle 0 /Ascent 800 /Descent -200 /CapHeight 700 /StemV 80 >> "
        b"/DW 1000 /W [32 [300] 33 591 500 1024 1327 550 11904 40959 1000 44032 55215 1000] >>"
    )
    objects[5] = _stream("", _TOUNICODE.strip() + b"\n")
    objects[6] = b"<< /Producer (Tesseract) /Title " + pdf_utf16(title) + b" >>"

    for index, page in enumerate(pages):
        image_path = image_dir / page["img"]
        jpeg = image_path.read_bytes()
        if not jpeg.startswith(b"\xff\xd8"):
            raise OSError(f"Page {page['n']} image is not a JPEG.")
        page_w = page["w"] * 72 / 96 if page["w"] else 612
        page_h = page["h"] * 72 / 96 if page["h"] else 792
        objects[content_id(index)] = _stream("", _page_content(page, page_w, page_h))
        objects[image_id(index)] = _stream(
            "/Type /XObject /Subtype /Image "
            f"/Width {page['pix_w']} /Height {page['pix_h']} "
            "/ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /DCTDecode",
            jpeg,
        )
        objects[page_id(index)] = (
            f"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 {page_w:.2f} {page_h:.2f}] "
            f"/Resources << /Font << /F1 {font_id} 0 R >> /XObject << /Im0 {image_id(index)} 0 R >> >> "
            f"/Contents {content_id(index)} 0 R >>"
        ).encode("ascii")

    output = bytearray(b"%PDF-1.4\n%\xe2\xe3\xcf\xd3\n")
    offsets = [0] * len(objects)
    for number in range(1, len(objects)):
        offsets[number] = len(output)
        output.extend(f"{number} 0 obj\n".encode("ascii"))
        output.extend(objects[number])
        if not objects[number].endswith(b"\n"):
            output.extend(b"\n")
        output.extend(b"endobj\n")
    xref = len(output)
    output.extend(f"xref\n0 {len(objects)}\n".encode("ascii"))
    output.extend(b"0000000000 65535 f \n")
    for number in range(1, len(objects)):
        output.extend(f"{offsets[number]:010d} 00000 n \n".encode("ascii"))
    output.extend(
        f"trailer\n<< /Size {len(objects)} /Root 1 0 R /Info {info_id} 0 R >>\n".encode("ascii")
    )
    output.extend(f"startxref\n{xref}\n%%EOF\n".encode("ascii"))
    return bytes(output)


def write_pdf(dest: Path, title: str, pages: list[dict], image_dir: Path) -> None:
    ready = [page for page in pages if page.get("img") and (image_dir / page["img"]).is_file()]
    if not ready:
        raise OSError("no page images were produced")
    payload = build_searchable_pdf(title, ready, image_dir)
    dest.parent.mkdir(parents=True, exist_ok=True)
    last_error: OSError | None = None
    for attempt in range(8):
        try:
            dest.write_bytes(payload)
            return
        except OSError as exc:
            last_error = exc
            time.sleep(0.15 * (attempt + 1))
    raise last_error if last_error is not None else OSError(f"Could not write {dest}")


def language_rows(path: Path) -> list[tuple[str, str]]:
    if not path.is_file():
        return []
    rows = []
    for line in path.read_text(encoding="utf-8").splitlines():
        if not line.strip():
            continue
        tag, _, name = line.partition("\t")
        rows.append((tag.strip(), name.strip()))
    return rows


def run_powershell(work: Path, list_file: Path | None, language: str, dpi: int, list_only: bool,
                   on_line, page_from: int = 1, page_to: int = 0) -> tuple[int, str]:
    script = work / "ocr.ps1"
    script.write_text(PS_SCRIPT, encoding="ascii", newline="\r\n")
    command = [
        powershell_exe(),
        "-NoProfile",
        "-NonInteractive",
        "-ExecutionPolicy",
        "Bypass",
        "-File",
        str(script),
        "-WorkDir",
        str(work),
        "-Dpi",
        str(dpi),
        "-PageFrom",
        str(page_from if page_from > 0 else 1),
        "-PageTo",
        str(page_to if page_to > 0 else 0),
    ]
    if list_file is not None:
        command.extend(["-ListFile", str(list_file)])
    if language:
        command.extend(["-Language", language])
    if list_only:
        command.append("-ListLanguages")

    creation = getattr(subprocess, "CREATE_NO_WINDOW", 0)
    process = subprocess.Popen(
        command,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        text=True,
        encoding="utf-8",
        errors="replace",
        creationflags=creation,
    )
    errors: list[str] = []

    def drain_errors() -> None:
        assert process.stderr is not None
        for line in process.stderr:
            errors.append(line)

    thread = threading.Thread(target=drain_errors, daemon=True)
    thread.start()
    try:
        assert process.stdout is not None
        for line in process.stdout:
            on_line(line.rstrip("\r\n"))
        code = process.wait()
    finally:
        if process.poll() is None:
            process.kill()
            process.wait()
        thread.join(timeout=5)
    return code, "".join(errors).strip()


def print_tesseract_languages(codes: list[str]) -> None:
    if not codes:
        print("Tesseract is installed, but it has no language files.")
        return
    print("Tesseract languages:")
    for code in codes:
        label = _LANG_LABELS.get(code, "")
        print(f"  {code}  {label}" if label else f"  {code}")


def convert(jobs: list[tuple[Path, Path]], exe: Path, languages: str, dpi: int,
             page_from: int = 1, page_to: int = 0) -> int:
    started = time.perf_counter()
    converted = 0
    partial = 0
    failed: list[str] = []
    pages_done = 0
    finished: set[int] = set()
    fatal = {"seen": False}

    runnable: list[tuple[Path, Path]] = []
    for pdf, dest in jobs:
        problem = pdf_header_problem(pdf)
        if problem:
            failed.append(f"{pdf.name}: {problem}")
            print(f"{pdf.name}", flush=True)
            print(f"  failed: {problem}", flush=True)
            continue
        runnable.append((pdf, dest))

    if not runnable:
        print()
        print("Converted: 0")
        print(f"Failed:    {len(failed)}")
        for item in failed:
            print(f"  {item}")
        return 1

    with tempfile.TemporaryDirectory(prefix="pdfocr-") as temp_name:
        work = Path(temp_name)
        list_path = work / "files.txt"
        list_path.write_text("".join(f"{pdf}\n" for pdf, _dest in runnable), encoding="utf-8")

        def handle(line: str) -> None:
            nonlocal converted, partial, pages_done
            if not line:
                return
            parts = line.split()
            kind = parts[0]
            if kind == "ENGINE" and len(parts) >= 2:
                print(f"OCR language: {parts[1]}", flush=True)
                return
            if kind == "FATAL":
                fatal["seen"] = True
                message = ""
                fatal_path = work / "fatal.txt"
                if fatal_path.is_file():
                    message = fatal_path.read_text(encoding="utf-8").strip()
                print(message or "Could not draw the PDF.", flush=True)
                return
            if kind == "START" and len(parts) >= 2:
                index = int(parts[1])
                if 0 <= index < len(runnable):
                    label = runnable[index][0].name
                    print(f"[{index + 1}/{len(runnable)}] {label}", flush=True)
                return
            if kind == "PAGE" and len(parts) >= 4:
                index = int(parts[1])
                print(f"  page {parts[2]}/{parts[3]}", flush=True)
                return
            if kind == "DONE" and len(parts) >= 2:
                index = int(parts[1])
                if index in finished or not (0 <= index < len(runnable)):
                    return
                finished.add(index)
                pdf, dest = runnable[index]
                pages, error = read_jsonl(work / f"{index:04d}.jsonl")
                if error:
                    error = friendly_error(error)
                if not pages:
                    failed.append(f"{pdf.name}: {error or 'no pages were drawn'}")
                    print(f"  failed: {error or 'no pages were drawn'}", flush=True)
                    return
                try:
                    for page in pages:
                        image = work / page["img"]
                        if image.is_file():
                            page["words"] = read_tesseract_words(image, exe, languages)
                    write_pdf(dest, pdf.stem, pages, work)
                except OSError as exc:
                    failed.append(f"{pdf.name}: {exc}")
                    print(f"  failed: could not write the PDF ({exc})", flush=True)
                    return
                page_count = len(pages)
                pages_done += page_count
                if error:
                    partial += 1
                    failed.append(f"{pdf.name}: {error}")
                    print(f"  wrote {dest}", flush=True)
                    print(f"  stopped early: {error}", flush=True)
                else:
                    converted += 1
                    print(f"  wrote {dest}", flush=True)
                return
            if kind != "ALLDONE":
                print(line, flush=True)

        code, errors = run_powershell(work, list_path, "", dpi, False, handle, page_from, page_to)
        if fatal["seen"] or code != 0:
            fatal_path = work / "fatal.txt"
            message = fatal_path.read_text(encoding="utf-8").strip() if fatal_path.is_file() else errors
            print(message or f"Could not draw the PDFs (code {code}).")
            return 2 if fatal["seen"] else 1

        for index, (pdf, _dest) in enumerate(runnable):
            if index not in finished:
                failed.append(f"{pdf.name}: stopped before this file finished")
                print(f"[{index + 1}/{len(runnable)}] {pdf.name}")
                print("  failed: stopped before this file finished")

    elapsed = time.perf_counter() - started
    print()
    print(f"Converted: {converted}")
    if partial:
        print(f"Partial:   {partial}")
    if failed:
        print(f"Failed:    {len(failed)}")
        for item in failed:
            print(f"  {item}")
    print(f"Pages:     {pages_done}")
    print(f"Time:      {elapsed:.0f}s")
    return 0 if not failed else 1


def parse_args(argv: list[str]) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Make scanned PDFs searchable and selectable, keeping the original page look. No extra Python packages."
    )
    parser.add_argument(
        "folder",
        nargs="?",
        help="Input folder of uneditable PDFs. Default: the input folder next to this script.",
    )
    parser.add_argument("--out", help="Output folder for the editable PDFs. Default: the output folder next to this script.")
    parser.add_argument("--lang", default="", help="Tesseract languages, for example eng+rus+chi_sim. Default: English, Russian, and Chinese when installed")
    parser.add_argument("--dpi", type=int, default=300, help="Page render detail, 72 to 600. Default: 300")
    parser.add_argument("--from-page", type=int, default=0, help="First page to read. Default: 1")
    parser.add_argument("--to-page", type=int, default=0, help="Last page to read. Default: the last page")
    parser.add_argument("--recursive", action="store_true", help="Also convert PDFs in subfolders")
    parser.add_argument("--skip-existing", action="store_true", help="Skip a PDF when the editable file is already in the output folder")
    parser.add_argument("--languages", action="store_true", help="Show installed Tesseract languages and exit")
    args = parser.parse_args(argv)
    if args.lang and any(char.isspace() for char in args.lang):
        parser.error("--lang must look like eng+rus+chi_sim")
    if not 72 <= args.dpi <= 600:
        parser.error("--dpi must be from 72 to 600")
    if args.from_page < 0 or args.to_page < 0:
        parser.error("Page numbers start at 1")
    if args.from_page and args.to_page and args.to_page < args.from_page:
        parser.error("--to-page cannot be before --from-page")
    return args


def main(argv: list[str] | None = None) -> int:
    configure_stdio()
    if sys.platform != "win32":
        print("This script draws PDF pages with Windows. Run it on Windows 10 or 11.")
        return 1
    args = parse_args(sys.argv[1:] if argv is None else argv)
    exe = find_tesseract()
    if exe is None:
        print("Tesseract is not installed.")
        print("Install Tesseract OCR once. After that, this script works offline.")
        print("Include the English, Russian, and Chinese language files.")
        return 1
    available = installed_languages(exe)
    if args.languages:
        print_tesseract_languages(available)
        return 0 if available else 1
    try:
        languages = resolve_languages(args.lang, available)
    except RuntimeError as exc:
        print(exc)
        return 1
    print(f"OCR languages: {languages}")
    first = args.from_page or 1
    last = str(args.to_page) if args.to_page else "end"
    if args.from_page or args.to_page:
        print(f"Page range: {first} to {last}")

    here = Path(__file__).resolve().parent
    if args.folder:
        target = Path(args.folder).expanduser()
        if not target.exists():
            print(f"Folder not found: {target}")
            return 1
    else:
        target = here / "input"
        target.mkdir(parents=True, exist_ok=True)
    out_dir = Path(args.out).expanduser().resolve() if args.out else (here / "output")
    out_dir.mkdir(parents=True, exist_ok=True)

    if target.is_file():
        if target.suffix.lower() != ".pdf":
            print("Give the input folder, or a single .pdf file.")
            return 1
        root = target.parent.resolve()
        pdfs = [target.resolve()]
    elif target.is_dir():
        root = target.resolve()
        pdfs = [
            path
            for path in find_pdfs(root, args.recursive, out_dir)
            if not path.stem.endswith("_editable")
        ]
    else:
        print(f"Folder not found: {target}")
        return 1

    if out_dir == root:
        print("The output folder must be different from the input folder.")
        return 1
    if not pdfs:
        print(f"No PDF files in {root}")
        print("Put the uneditable PDFs in the input folder, then run this again.")
        return 1

    jobs: list[tuple[Path, Path]] = []
    skipped = 0
    for pdf in pdfs:
        dest = (out_dir / pdf.relative_to(root)).with_suffix(".pdf")
        if dest.resolve() == pdf.resolve():
            print(f"Skipped {pdf.name} because it is the same file as the output.")
            continue
        if args.skip_existing and dest.exists():
            skipped += 1
            continue
        jobs.append((pdf, dest))

    print(f"Input:  {root}")
    print(f"Output: {out_dir}")
    print(f"PDFs: {len(pdfs)}")
    if skipped:
        print(f"Skipping {skipped} that are already in the output folder.")
    if not jobs:
        print("Nothing to convert.")
        return 0
    return convert(jobs, exe, languages, args.dpi, args.from_page or 1, args.to_page or 0)


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except KeyboardInterrupt:
        print("\nStopped. Editable PDFs already written were kept.")
        raise SystemExit(1)
