"""Desktop window (pywebview) and the API the UI calls.

``webview`` is imported lazily (in ``main`` and the dialog helpers), so
``Api`` can be imported and tested without pywebview installed. Every API
method returns JSON-safe values and never raises: failures come back as
``{"ok": False, "erro": "<mensagem>"}`` and a cancelled dialog as
``{"ok": False, "cancelado": True}``.
"""
from __future__ import annotations

import json
import os
import shutil
import sys
import tempfile
import threading
from pathlib import Path

from .convert import ConversionError, ensure_docx
from .differ import compare
from .docx_reader import READ_ERRORS, DocxReadError, read_docx
from .model import Comment, Comparison, Document
from .redline_writer import CommentError, write_redline
from .render import changes_json, render_views, summary

DEFAULT_AUTHOR = "BC Compare"
MAX_RECENTS = 8
_OPEN_TYPES = ("Documentos Word (*.docx;*.doc;*.pdf)",)
_SAVE_TYPES = ("Documento Word (*.docx)",)
_SUPPORTED = (".docx", ".doc", ".pdf")


class _UserError(Exception):
    """A failure whose message is shown to the user as is (pt-BR)."""


def _config_dir() -> Path:
    """%APPDATA%\\BC Compare where APPDATA exists (Windows), else
    ~/.bc_compare."""
    appdata = os.environ.get("APPDATA")
    if appdata:
        return Path(appdata) / "BC Compare"
    return Path.home() / ".bc_compare"


def _ui_dir() -> Path:
    """The ui/ folder: bundled under sys._MEIPASS when frozen (PyInstaller
    data "bc_compare/ui"), next to this module otherwise."""
    if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
        return Path(sys._MEIPASS) / "bc_compare" / "ui"
    return Path(__file__).resolve().parent / "ui"


def _error(message: str) -> dict:
    return {"ok": False, "erro": message}


class Api:
    """Methods exposed to the UI as ``window.pywebview.api`` (js_api).

    Only the public methods are exposed; state lives in private attributes.
    """

    def __init__(self) -> None:
        self._window = None
        self._lock = threading.Lock()
        self._cmp: Comparison | None = None
        self._paths: tuple[str, str] | None = None
        self._workdir: Path | None = None

    # --- dialogs (monkeypatched in tests) ---------------------------------

    def _open_dialog(self) -> str | None:
        import webview
        res = self._window.create_file_dialog(webview.FileDialog.OPEN,
                                              file_types=_OPEN_TYPES)
        return res[0] if res else None

    def _save_dialog(self, default_name: str, directory: str) -> str | None:
        import webview
        res = self._window.create_file_dialog(
            webview.FileDialog.SAVE, directory=directory,
            save_filename=default_name, file_types=_SAVE_TYPES)
        if not res:
            return None
        return res if isinstance(res, str) else res[0]

    # --- API ----------------------------------------------------------------

    def escolher_arquivo(self) -> dict:
        try:
            path = self._open_dialog()
        except Exception as exc:  # noqa: BLE001 - never raise into the UI
            return _error(f"Não foi possível abrir a janela de arquivos: {exc}")
        if not path:
            return {"ok": False, "cancelado": True}
        return {"ok": True, "caminho": str(path)}

    def comparar(self, original: str, modificado: str,
                 manter_numeracao: bool = False) -> dict:
        with self._lock:
            self.limpar()
            self._cmp = self._paths = None
            try:
                self._workdir = Path(tempfile.mkdtemp(prefix="bc_compare_"))
                try:
                    orig = self._read("original", original)
                    mod = self._read("modificado", modificado)
                finally:
                    # Everything is in memory now: converted copies go.
                    self.limpar()
                cmp = compare(orig, mod)
                views = render_views(cmp,
                                     keep_auto_numbering=bool(manter_numeracao))
                result = {"ok": True, "views": views,
                          "alteracoes": changes_json(cmp),
                          "resumo": summary(cmp),
                          "nomes": [Path(original).name, Path(modificado).name]}
            except _UserError as exc:
                self.limpar()
                return _error(str(exc))
            except Exception as exc:  # noqa: BLE001
                self.limpar()
                return _error(f"Erro inesperado ao comparar: {exc}")
            self._cmp = cmp
            self._paths = (str(original), str(modificado))
        self._add_recent(str(original), str(modificado))
        return result

    def visualizar(self, manter_numeracao: bool) -> dict:
        """Re-render the views of the current comparison (numbering option)."""
        if self._cmp is None:
            return _error("Compare dois documentos primeiro.")
        try:
            return {"ok": True, "views": render_views(
                self._cmp, keep_auto_numbering=bool(manter_numeracao))}
        except Exception as exc:  # noqa: BLE001
            return _error(f"Erro inesperado ao exibir a comparação: {exc}")

    def exportar(self, autor: str, manter_numeracao: bool,
                 comentarios: list[dict]) -> dict:
        if self._cmp is None or self._paths is None:
            return _error("Compare dois documentos antes de exportar.")
        try:
            comments = [Comment(id=i, uid=str(c["uid"]), start=int(c["start"]),
                                end=int(c["end"]), text=str(c["texto"]))
                        for i, c in enumerate(comentarios or [], 1)]
        except (KeyError, TypeError, ValueError):
            return _error("Comentário inválido: selecione o trecho de novo.")
        modified = Path(self._paths[1])
        try:
            chosen = self._save_dialog(f"{modified.stem} - redline.docx",
                                       str(modified.parent))
        except Exception as exc:  # noqa: BLE001
            return _error(f"Não foi possível abrir a janela para salvar: {exc}")
        if not chosen:
            return {"ok": False, "cancelado": True}
        out = Path(chosen)
        if out.suffix.lower() != ".docx":
            out = out.with_name(out.name + ".docx")
        try:
            write_redline(self._cmp, out,
                          author=(autor or "").strip() or DEFAULT_AUTHOR,
                          keep_auto_numbering=bool(manter_numeracao),
                          comments=comments)
        except CommentError as exc:  # pt-BR, about the user's comments
            return _error(str(exc))
        except OSError:
            return _error(f'Não foi possível salvar "{out.name}". Se ele estiver '
                          "aberto no Word, feche-o e tente de novo.")
        except Exception as exc:  # noqa: BLE001 - internal; never raw
            return _error("Não foi possível gerar o redline. Detalhe técnico: "
                          f"{exc}")
        return {"ok": True, "caminho": str(out)}

    def recentes(self) -> list[dict]:
        try:
            data = json.loads((_config_dir() / "recentes.json")
                              .read_text(encoding="utf-8"))
        except (OSError, ValueError):
            return []
        if not isinstance(data, list):
            return []
        return [{"original": d["original"], "modificado": d["modificado"]}
                for d in data
                if isinstance(d, dict) and isinstance(d.get("original"), str)
                and isinstance(d.get("modificado"), str)][:MAX_RECENTS]

    def limpar(self) -> None:
        """Delete the temporary folder of the comparison being read (it is
        deleted right after reading; this is also called on close)."""
        if self._workdir is not None:
            shutil.rmtree(self._workdir, ignore_errors=True)
            self._workdir = None

    # --- helpers --------------------------------------------------------------

    def _read(self, label: str, raw: str) -> Document:
        if not raw:
            raise _UserError(f"Escolha o documento {label}.")
        path = Path(raw)
        if path.suffix.lower() in _SUPPORTED and not path.is_file():
            raise _UserError(f'O documento {label} "{path.name}" não foi '
                             "encontrado.")
        # One folder per input: "a.doc" and "a.pdf" both convert to a.docx.
        sub = self._workdir / label
        sub.mkdir()
        try:
            return read_docx(ensure_docx(path, sub))
        except ConversionError as exc:
            raise _UserError(str(exc)) from None
        except DocxReadError as exc:
            raise _UserError(f'Não foi possível ler o documento {label} '
                             f'"{path.name}". {exc}') from None
        except READ_ERRORS:
            raise _UserError(f'Não foi possível ler o documento {label} '
                             f'"{path.name}". Verifique se é um arquivo Word '
                             "válido e se não está protegido por senha."
                             ) from None

    def _add_recent(self, original: str, modificado: str) -> None:
        entry = {"original": original, "modificado": modificado}
        items = [entry] + [r for r in self.recentes() if r != entry]
        folder = _config_dir()
        try:
            folder.mkdir(parents=True, exist_ok=True)
            (folder / "recentes.json").write_text(
                json.dumps(items[:MAX_RECENTS], ensure_ascii=False, indent=1),
                encoding="utf-8")
        except OSError:
            pass  # recents are a convenience; never fail a comparison

    def _on_drop(self, zone: str, event: dict) -> None:
        """DOM drop handler (registered from Python, the only place pywebview
        gives the full path of a dropped file)."""
        files = (event.get("dataTransfer") or {}).get("files") or []
        path = files[0].get("pywebviewFullPath") if files else None
        if path:
            script = f"BC.definirArquivo({json.dumps(zone)}, {json.dumps(path)})"
        else:
            script = "BC.mostrarErro({})".format(json.dumps(
                "Não foi possível ler o arquivo solto. Clique na área para "
                "escolher o arquivo."))
        self._window.evaluate_js(script)

    def _bind_drop_zones(self) -> None:
        from webview.dom import DOMEventHandler
        for zone in ("original", "modificado"):
            el = self._window.dom.get_element(f"#zona-{zone}")
            if el is not None:
                el.events.drop += DOMEventHandler(
                    lambda e, z=zone: self._on_drop(z, e), True, True)


def main() -> None:
    import webview
    api = Api()
    window = webview.create_window(
        "BC Compare", url=str(_ui_dir() / "index.html"), js_api=api,
        width=1440, height=900, min_size=(1024, 640), text_select=True)
    api._window = window
    window.events.loaded += api._bind_drop_zones
    window.events.closed += api.limpar
    webview.start()
    api.limpar()


if __name__ == "__main__":
    main()
