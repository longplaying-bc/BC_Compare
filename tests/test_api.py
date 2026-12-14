"""Desktop API (app.Api) without a window: dialogs are monkeypatched."""
from __future__ import annotations

import json
import sys
import zipfile
from pathlib import Path

import pytest

from bc_compare import app
from bc_compare.app import Api
from tests.docx_factory import make_docx

A = "Cláusula primeira: o objeto do contrato é a prestação de serviços."
B = "O prazo de 30 dias corridos será contado da assinatura."
B2 = "O prazo de 45 dias corridos será contado da assinatura."
C = "Cláusula terceira: o contrato vigorará por doze meses."


@pytest.fixture(autouse=True)
def appdata(tmp_path, monkeypatch):
    """Recents go to a temporary APPDATA, never the real profile."""
    path = tmp_path / "appdata"
    monkeypatch.setenv("APPDATA", str(path))
    return path


@pytest.fixture
def docs(tmp_path):
    return (make_docx(tmp_path / "Contrato v1.docx", [A, B, C]),
            make_docx(tmp_path / "Contrato v2.docx", [A, B2, C]))


def _json_safe(value):
    assert json.loads(json.dumps(value)) == value


def test_comparar_returns_views_and_changes(docs):
    api = Api()
    res = api.comparar(str(docs[0]), str(docs[1]), False)
    _json_safe(res)
    assert res["ok"] is True
    assert set(res["views"]) == {"original", "modified", "redline"}
    assert 'class="ins"' in res["views"]["redline"]
    assert res["nomes"] == ["Contrato v1.docx", "Contrato v2.docx"]
    assert res["resumo"]["total"] == len(res["alteracoes"]) == 1
    change = res["alteracoes"][0]
    assert change["kind"] == "replace"
    assert change["uid"].startswith("m:")
    assert f'data-uid="{change["uid"]}"' in res["views"]["redline"]


def test_comparar_keep_numbering_and_visualizar(docs):
    api = Api()
    assert api.visualizar(True)["ok"] is False  # nothing compared yet
    api.comparar(str(docs[0]), str(docs[1]), True)
    res = api.visualizar(False)
    _json_safe(res)
    assert res["ok"] is True and set(res["views"]) == {
        "original", "modified", "redline"}


def test_comparar_error_is_message_not_exception(tmp_path, docs):
    api = Api()
    missing = tmp_path / "nao_existe.docx"
    res = api.comparar(str(missing), str(docs[1]), False)
    assert res["ok"] is False
    assert "nao_existe.docx" in res["erro"]
    assert "não foi encontrado" in res["erro"]

    bad = tmp_path / "quebrado.docx"
    bad.write_bytes(b"isto nao e um zip")
    res = api.comparar(str(bad), str(docs[1]), False)
    assert res["ok"] is False and "quebrado.docx" in res["erro"]

    res = api.comparar(str(tmp_path / "notas.txt"), str(docs[1]), False)
    assert res["ok"] is False and "Formato não suportado" in res["erro"]

    res = api.comparar("", str(docs[1]), False)
    assert res["ok"] is False and res["erro"]


def test_comparar_unexpected_error_is_message(docs, monkeypatch):
    def boom(*a, **k):
        raise RuntimeError("falha interna")
    monkeypatch.setattr(app, "compare", boom)
    res = Api().comparar(str(docs[0]), str(docs[1]), False)
    assert res["ok"] is False and "falha interna" in res["erro"]


def test_workdir_per_comparison_and_per_input(docs, monkeypatch):
    seen = []

    def fake_ensure(path, workdir, **kw):
        seen.append(Path(workdir))
        assert Path(workdir).is_dir()
        return Path(path)
    monkeypatch.setattr(app, "ensure_docx", fake_ensure)
    api = Api()
    assert api.comparar(str(docs[0]), str(docs[1]), False)["ok"]
    first = seen[0].parent
    assert seen[0] != seen[1] and seen[1].parent == first
    assert api.comparar(str(docs[0]), str(docs[1]), False)["ok"]
    second = seen[2].parent
    # Deleted as soon as both documents are read.
    assert second != first and not first.exists() and not second.exists()
    api.limpar()  # idempotent


def _comment_target(api, docs):
    res = api.comparar(str(docs[0]), str(docs[1]), False)
    return res["alteracoes"][0]["uid"]


def test_exportar_with_comment_writes_comments_part(tmp_path, docs,
                                                    monkeypatch):
    api = Api()
    uid = _comment_target(api, docs)
    chosen = []

    def save_dialog(default_name, directory):
        chosen.append((default_name, directory))
        return str(tmp_path / "saida")  # no extension: .docx is added
    monkeypatch.setattr(api, "_save_dialog", save_dialog)
    res = api.exportar("Fulana", False, [
        {"uid": uid, "start": 0, "end": 7, "texto": "Conferir prazo"}])
    _json_safe(res)
    assert res == {"ok": True, "caminho": str(tmp_path / "saida.docx")}
    assert chosen == [("Contrato v2 - redline.docx", str(docs[1].parent))]
    with zipfile.ZipFile(tmp_path / "saida.docx") as z:
        comments = z.read("word/comments.xml").decode()
        document = z.read("word/document.xml").decode()
    assert "Conferir prazo" in comments and 'w:author="Fulana"' in comments
    assert 'w:author="Fulana"' in document


def test_exportar_empty_author_uses_default(tmp_path, docs, monkeypatch):
    api = Api()
    _comment_target(api, docs)
    monkeypatch.setattr(api, "_save_dialog",
                        lambda name, d: str(tmp_path / "r.docx"))
    assert api.exportar("   ", True, [])["ok"]
    with zipfile.ZipFile(tmp_path / "r.docx") as z:
        assert 'w:author="BC Compare"' in z.read("word/document.xml").decode()


def test_exportar_bad_comment_and_cancel(tmp_path, docs, monkeypatch):
    api = Api()
    assert api.exportar("x", False, [])["ok"] is False  # nothing compared
    uid = _comment_target(api, docs)
    monkeypatch.setattr(api, "_save_dialog", lambda name, d: None)
    assert api.exportar("x", False, []) == {"ok": False, "cancelado": True}
    monkeypatch.setattr(api, "_save_dialog",
                        lambda name, d: str(tmp_path / "r.docx"))
    res = api.exportar("x", False, [
        {"uid": uid, "start": 0, "end": 9999, "texto": "longe demais"}])
    assert res["ok"] is False and "Comentário" in res["erro"]
    res = api.exportar("x", False, [
        {"uid": "m:body:999", "start": 0, "end": 1, "texto": "?"}])
    assert res["ok"] is False and res["erro"]
    res = api.exportar("x", False, [{"uid": uid, "texto": "sem posição"}])
    assert res["ok"] is False and res["erro"]


def test_exportar_write_error_is_message(tmp_path, docs, monkeypatch):
    api = Api()
    _comment_target(api, docs)
    target = tmp_path / "pasta_inexistente" / "r.docx"
    monkeypatch.setattr(api, "_save_dialog", lambda name, d: str(target))
    res = api.exportar("x", False, [])
    assert res["ok"] is False and "r.docx" in res["erro"]


def test_recentes_keeps_last_8_without_content(tmp_path, appdata):
    api = Api()
    assert api.recentes() == []
    files = []
    for i in range(10):
        o = make_docx(tmp_path / f"o{i}.docx", [A, f"Texto {i} secreto."])
        m = make_docx(tmp_path / f"m{i}.docx", [A, f"Texto {i} mudado."])
        files.append((str(o), str(m)))
        assert api.comparar(str(o), str(m), False)["ok"]
    # Comparing an older pair again moves it to the top, without duplicates.
    assert api.comparar(*files[5], False)["ok"]
    rec = api.recentes()
    _json_safe(rec)
    assert len(rec) == 8
    assert rec[0] == {"original": files[5][0], "modificado": files[5][1]}
    assert [(r["original"], r["modificado"]) for r in rec[1:]] == [
        files[i] for i in (9, 8, 7, 6, 4, 3, 2)]
    stored = appdata / "BC Compare" / "recentes.json"
    raw = stored.read_text(encoding="utf-8")
    assert "secreto" not in raw and "mudado" not in raw
    assert json.loads(raw) == rec
    # A fresh instance reads the same list; a corrupt file reads as empty.
    assert Api().recentes() == rec
    stored.write_text("{nao é json", encoding="utf-8")
    assert Api().recentes() == []


def test_recentes_failed_comparison_not_added(tmp_path, docs):
    api = Api()
    api.comparar(str(tmp_path / "x.docx"), str(docs[1]), False)
    assert api.recentes() == []


def test_config_dir_without_appdata(monkeypatch, tmp_path):
    monkeypatch.delenv("APPDATA", raising=False)
    monkeypatch.setattr(Path, "home", classmethod(lambda cls: tmp_path))
    assert app._config_dir() == tmp_path / ".bc_compare"


def test_escolher_arquivo(monkeypatch):
    api = Api()
    monkeypatch.setattr(api, "_open_dialog", lambda: r"C:\docs\a.docx")
    assert api.escolher_arquivo() == {"ok": True, "caminho": r"C:\docs\a.docx"}
    monkeypatch.setattr(api, "_open_dialog", lambda: None)
    assert api.escolher_arquivo() == {"ok": False, "cancelado": True}

    def boom():
        raise RuntimeError("sem janela")
    monkeypatch.setattr(api, "_open_dialog", boom)
    res = api.escolher_arquivo()
    assert res["ok"] is False and res["erro"]


class _Window:
    def __init__(self):
        self.js = []

    def evaluate_js(self, script):
        self.js.append(script)


def test_dropped_file_full_path_goes_to_ui():
    api = Api()
    api._window = _Window()
    event = {"dataTransfer": {"files": [
        {"name": "a'b.docx", "pywebviewFullPath": "C:\\x\\a'b.docx"}]}}
    api._on_drop("original", event)
    assert api._window.js == [
        'BC.definirArquivo("original", "C:\\\\x\\\\a\'b.docx")']
    api._on_drop("modificado", {"dataTransfer": {"files": [{"name": "x"}]}})
    assert "BC.mostrarErro(" in api._window.js[-1]


def test_api_exposes_only_ui_methods():
    public = {n for n in dir(Api()) if not n.startswith("_")}
    assert public == {"escolher_arquivo", "comparar", "visualizar",
                      "exportar", "recentes", "limpar"}


def test_ui_dir_frozen(monkeypatch, tmp_path):
    assert (app._ui_dir() / "index.html").is_file()
    monkeypatch.setattr(sys, "_MEIPASS", str(tmp_path), raising=False)
    monkeypatch.setattr(sys, "frozen", True, raising=False)
    assert app._ui_dir() == tmp_path / "bc_compare" / "ui"


def test_app_imports_without_webview():
    # R3: pywebview is imported lazily, so the API works without it.
    src = Path(app.__file__).read_text(encoding="utf-8")
    assert "\nimport webview" not in src and "\nfrom webview" not in src


def test_exportar_internal_error_is_wrapped(tmp_path, docs, monkeypatch):
    api = Api()
    _comment_target(api, docs)
    monkeypatch.setattr(api, "_save_dialog",
                        lambda name, d: str(tmp_path / "r.docx"))

    def boom(*a, **k):
        raise ValueError("runs of body:3 do not match its XML")
    monkeypatch.setattr(app, "write_redline", boom)
    res = api.exportar("x", False, [])
    assert res["ok"] is False
    assert res["erro"] == ("Não foi possível gerar o redline. Detalhe "
                           "técnico: runs of body:3 do not match its XML")
