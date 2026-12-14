"""Convert .doc / .pdf inputs to .docx through the user's installed Word."""
from __future__ import annotations

import os
import subprocess
import sys
from pathlib import Path


class ConversionError(Exception):
    """Conversion failure; the message is user-facing (pt-BR)."""


WORD_REQUIRED = (
    "Para abrir arquivos .doc ou .pdf é preciso ter o Microsoft Word instalado. "
    "Salve o arquivo como .docx e tente de novo."
)

# Paths travel only through the BC_IN / BC_OUT environment variables, never
# through the script text, so quotes and accents in names are harmless.
# Documents.Open args: FileName, ConfirmConversions, ReadOnly, AddToRecentFiles.
# 16 = wdFormatXMLDocument (.docx); DisplayAlerts 0 = wdAlertsNone.
_SCRIPT = r"""
$ErrorActionPreference = 'Stop'
$word = $null
$doc = $null
try {
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $doc = $word.Documents.Open($env:BC_IN, $false, $true, $false)
    $doc.SaveAs2($env:BC_OUT, 16)
}
catch {
    [Console]::Error.WriteLine($_.Exception.Message)
    exit 1
}
finally {
    if ($doc -ne $null) {
        try { $doc.Close($false) } catch {}
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($doc)
    }
    if ($word -ne $null) {
        try { $word.Quit() } catch {}
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($word)
    }
}
"""


def _is_windows() -> bool:
    return sys.platform == "win32"


def _decode(data: bytes | str | None) -> str:
    """Console output as text; never raises on undecodable bytes."""
    if data is None:
        return ""
    if isinstance(data, str):
        return data
    try:  # PowerShell writes in the console (OEM) code page on Windows
        return data.decode("oem" if _is_windows() else "utf-8", errors="replace")
    except LookupError:  # "oem" exists only on Windows
        return data.decode("utf-8", errors="replace")


def ensure_docx(path: Path, workdir: Path, *, runner=subprocess.run, timeout: int = 180) -> Path:
    path = Path(path)
    ext = path.suffix.lower()
    if ext == ".docx":
        return path
    if ext not in (".doc", ".pdf"):
        raise ConversionError(
            f"Formato não suportado: {path.suffix or '(sem extensão)'}. "
            "Use arquivos .docx, .doc ou .pdf."
        )
    if not _is_windows():
        raise ConversionError(WORD_REQUIRED)

    out = Path(workdir) / (path.stem + ".docx")
    env = dict(os.environ, BC_IN=str(path), BC_OUT=str(out))
    cmd = ["powershell", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass",
           "-Command", _SCRIPT]
    try:
        # CREATE_NO_WINDOW: no console flash from the windowed app.
        proc = runner(cmd, env=env, capture_output=True, timeout=timeout,
                      creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    except subprocess.TimeoutExpired:
        raise ConversionError(
            f"A conversão de {path.name} demorou demais e foi cancelada. "
            "Tente de novo ou salve o arquivo como .docx."
        ) from None
    except FileNotFoundError:
        raise ConversionError(WORD_REQUIRED) from None

    if proc.returncode != 0:
        err = _decode(proc.stderr) + _decode(proc.stdout)
        if "80040154" in err or "REGDB_E_CLASSNOTREG" in err:
            raise ConversionError(WORD_REQUIRED)
        detail = err.strip() or f"código {proc.returncode}"
        raise ConversionError(f"Não foi possível converter {path.name} com o Word: {detail}")
    if not out.exists():
        raise ConversionError(f"O Word não gerou o arquivo convertido de {path.name}.")
    return out
