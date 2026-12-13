"""
Microsoft Word COM helpers (Windows) for refreshing cached fields and exporting PDFs.

Invokes Word.Application cleanly via PowerShell with file paths passed through
environment variables so Hebrew and Unicode paths are handled safely.
"""

import os
import shutil
import subprocess
from typing import Dict, Optional


_WORD_COM_PS_SCRIPT = r"""
$ErrorActionPreference = 'Stop'
$docxPath = $env:DC_DOCX_PATH
$pdfPath  = $env:DC_PDF_PATH
$saveDocx = ($env:DC_SAVE_DOCX -eq '1')

$word = $null
$doc  = $null
$wdDoNotSave = [ref]0
try {
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0
    try { $word.AutomationSecurity = 3 } catch {}

    $readOnly = -not $saveDocx
    $doc = $word.Documents.Open($docxPath, $false, $readOnly, $false)

    # Refresh fields across all story ranges (body, headers, footers, footnotes)
    try { $null = $doc.Fields.Update() } catch {}
    foreach ($sr in $doc.StoryRanges) {
        $cur = $sr
        while ($null -ne $cur) {
            try { $null = $cur.Fields.Update() } catch {}
            try { $cur = $cur.NextStoryRange } catch { $cur = $null }
        }
    }
    foreach ($toc in $doc.TablesOfContents) {
        try { $toc.Update() } catch {}
    }

    $pages = 0
    try { $pages = [int]$doc.ComputeStatistics(2) } catch {}

    if ($saveDocx) {
        $doc.Save()
    }
    if ($pdfPath -and $pdfPath.Trim().Length -gt 0) {
        $pdfDir = Split-Path -Parent $pdfPath
        if ($pdfDir -and -not (Test-Path $pdfDir)) {
            New-Item -ItemType Directory -Path $pdfDir -Force | Out-Null
        }
        $doc.ExportAsFixedFormat($pdfPath, 17)
    }
    Write-Output "PAGES=$pages"
} finally {
    if ($null -ne $doc) {
        try { $doc.Close($wdDoNotSave) } catch {}
    }
    if ($null -ne $word) {
        try { $word.Quit($wdDoNotSave) } catch {}
    }
}
"""


def refresh_docx_fields(docx_path: str,
                        export_pdf_path: Optional[str] = None,
                        save_docx: bool = True,
                        timeout: int = 120) -> Dict[str, object]:
    """Refresh all Word fields (SEQ, REF, PAGEREF, TOC, IPhO point formulas) via Word COM.

    Args:
        docx_path: Path to existing `.docx` file.
        export_pdf_path: Optional `.pdf` output path to export via Word.
        save_docx: If True, saves updated cached field values back into `docx_path`.
        timeout: Maximum seconds to wait for Word COM.

    Returns:
        {"docx_path": str, "pdf_path": Optional[str], "pages": int}
    """
    if os.name != "nt":
        raise RuntimeError("Microsoft Word COM field refresh is only supported on Windows.")

    ps = shutil.which("powershell") or shutil.which("pwsh")
    if not ps:
        raise RuntimeError("PowerShell executable not found on PATH for Word COM automation.")

    abs_docx = os.path.abspath(docx_path)
    if not os.path.isfile(abs_docx):
        raise FileNotFoundError(f"DOCX file not found: {abs_docx}")

    abs_pdf = os.path.abspath(export_pdf_path) if export_pdf_path else ""
    env = os.environ.copy()
    env["DC_DOCX_PATH"] = abs_docx
    env["DC_PDF_PATH"] = abs_pdf
    env["DC_SAVE_DOCX"] = "1" if save_docx else "0"

    res = subprocess.run(
        [ps, "-NoProfile", "-NonInteractive", "-Command", _WORD_COM_PS_SCRIPT],
        env=env,
        capture_output=True,
        encoding="utf-8",
        errors="replace",
        timeout=timeout,
    )
    if res.returncode != 0:
        detail = (res.stderr or res.stdout or "").strip()
        raise RuntimeError(f"Word COM automation failed (exit {res.returncode}): {detail}")

    pages = 0
    for line in (res.stdout or "").splitlines():
        if line.startswith("PAGES="):
            try:
                pages = int(line.split("=", 1)[1].strip())
            except ValueError:
                pass

    return {
        "docx_path": abs_docx,
        "pdf_path": abs_pdf or None,
        "pages": pages,
    }


def export_docx_to_pdf(docx_path: str,
                       pdf_path: str,
                       update_fields: bool = True,
                       timeout: int = 120) -> Dict[str, object]:
    """Export a `.docx` document to PDF using Microsoft Word COM."""
    return refresh_docx_fields(
        docx_path,
        export_pdf_path=pdf_path,
        save_docx=update_fields,
        timeout=timeout,
    )
