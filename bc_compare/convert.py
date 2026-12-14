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

PASSWORD_PROTECTED = (
    "O documento {name} está protegido por senha. Remova a senha no Word "
    "(Arquivo > Informações > Proteger Documento), salve como .docx e tente "
    "de novo."
)

# Paths travel only through the BC_IN / BC_OUT environment variables, never
# through the script text, so quotes and accents in names are harmless.
# Documents.Open args: FileName, ConfirmConversions, ReadOnly,
# AddToRecentFiles, PasswordDocument, PasswordTemplate, Revert,
# WritePasswordDocument, WritePasswordTemplate, Format (0 = auto),
# Encoding, Visible, OpenAndRepair, DocumentDirection, NoEncodingDialog.
# A dummy password makes a protected file fail at once instead of waiting
# on a hidden password dialog; it is ignored by files without one.
# 16 = wdFormatXMLDocument (.docx); DisplayAlerts 0 = wdAlertsNone.
# The id of the WINWORD process the script starts is printed first, so the
# caller can end it if the conversion hangs.
_PID_PREFIX = "BC_WORD_PID="
_SCRIPT = r"""
$ErrorActionPreference = 'Stop'
$word = $null
$doc = $null
try {
    $before = @(Get-Process -Name WINWORD -ErrorAction SilentlyContinue |
                ForEach-Object { $_.Id })
    $word = New-Object -ComObject Word.Application
    $started = Get-Process -Name WINWORD -ErrorAction SilentlyContinue |
        Where-Object { $before -notcontains $_.Id } | Select-Object -First 1
    if ($started -ne $null) {
        [Console]::Out.WriteLine('BC_WORD_PID=' + $started.Id)
        [Console]::Out.Flush()
    }
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $doc = $word.Documents.Open($env:BC_IN, $false, $true, $false, 'x', 'x', $false, 'x', 'x', 0, [Type]::Missing, $false, $false, 0, $true)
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


def _word_pid(output: bytes | str | None) -> int | None:
    """The WINWORD process id the script printed, if any."""
    for line in _decode(output).splitlines():
        line = line.strip()
        if line.startswith(_PID_PREFIX) and line[len(_PID_PREFIX):].isdigit():
            return int(line[len(_PID_PREFIX):])
    return None


def _kill(pid: int, runner) -> None:
    """End a Word process left behind by a cancelled conversion."""
    try:
        runner(["taskkill", "/PID", str(pid), "/F"], capture_output=True,
               timeout=30,
               creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    except (OSError, subprocess.SubprocessError):
        pass  # nothing more we can do; the timeout is still reported


def _is_password_error(err: str) -> bool:
    low = err.lower()
    return ("password" in low or "senha" in low or "5408" in low
            or "800a1520" in low)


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
    except subprocess.TimeoutExpired as exc:
        # Killing PowerShell does not end the Word it started (a COM
        # server, not its child): end that one by its id.
        pid = _word_pid(exc.output)
        if pid is not None:
            _kill(pid, runner)
        raise ConversionError(
            f"A conversão de {path.name} demorou demais e foi cancelada. "
            "Tente de novo ou salve o arquivo como .docx."
        ) from None
    except FileNotFoundError:
        raise ConversionError(WORD_REQUIRED) from None

    if proc.returncode != 0:
        out_lines = [line for line in _decode(proc.stdout).splitlines()
                     if not line.strip().startswith(_PID_PREFIX)]
        err = _decode(proc.stderr) + "\n".join(out_lines)
        if "80040154" in err or "REGDB_E_CLASSNOTREG" in err:
            raise ConversionError(WORD_REQUIRED)
        if _is_password_error(err):
            raise ConversionError(PASSWORD_PROTECTED.format(name=path.name))
        detail = err.strip() or f"código {proc.returncode}"
        raise ConversionError(f"Não foi possível converter {path.name} com o Word: {detail}")
    if not out.exists():
        raise ConversionError(f"O Word não gerou o arquivo convertido de {path.name}.")
    return out
