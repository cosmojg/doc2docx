import shutil
import subprocess
import sys
import types
import zipfile
from pathlib import Path

import pytest

import doc2docx
from doc2docx import __version__, convert, libreoffice, resolve_paths, windows


class FakeWord:
    """Stands in for Word.Application, so the Windows code can be tested anywhere."""

    def __init__(self, broken=()):
        self.broken = set(broken)
        self.opened, self.saved, self.closed, self.quit = [], [], [], False
        self.Documents = self

    def Open(self, path):
        name = Path(path).name
        self.opened.append(name)
        return types.SimpleNamespace(
            SaveAs=lambda out, FileFormat: self.save(name, out, FileFormat),
            Close=lambda save_changes: self.closed.append((name, save_changes)),
        )

    def save(self, name, out, file_format):
        if name in self.broken:
            raise OSError("file is corrupt")
        assert file_format == 16
        Path(out).write_text("converted")
        self.saved.append(out)

    def Quit(self):
        self.quit = True


@pytest.fixture
def word(monkeypatch):
    fake = FakeWord()
    client = types.ModuleType("win32com.client")
    client.Dispatch = lambda name: fake
    package = types.ModuleType("win32com")
    package.client = client
    monkeypatch.setitem(sys.modules, "win32com", package)
    monkeypatch.setitem(sys.modules, "win32com.client", client)
    return fake


def test_version():
    assert __version__ == "0.3.0"


def test_import_does_not_need_word():
    assert "win32com" not in sys.modules
    assert callable(doc2docx.convert)


def test_single_file(word, tmp_path):
    source = tmp_path / "letter.doc"
    source.write_text("old")
    windows(resolve_paths(source, None), keep_active=False)
    assert word.saved == [str(tmp_path / "letter.docx")]
    assert word.closed == [("letter.doc", 0)]
    assert word.quit


def test_keep_active_leaves_word_open(word, tmp_path):
    (tmp_path / "letter.doc").write_text("old")
    windows(resolve_paths(tmp_path / "letter.doc", None), keep_active=True)
    assert not word.quit


def test_single_failure_is_raised_and_word_still_closes(word, tmp_path):
    word.broken.add("bad.doc")
    (tmp_path / "bad.doc").write_text("old")
    with pytest.raises(OSError, match="corrupt"):
        windows(resolve_paths(tmp_path / "bad.doc", None), keep_active=False)
    assert word.closed == [("bad.doc", 0)]
    assert word.quit


def test_folder_skips_docx_and_temporary_files(word, tmp_path):
    for name in ("a.doc", "b.doc", "done.docx", "~$a.doc"):
        (tmp_path / name).write_text("old")
    windows(resolve_paths(tmp_path, None), keep_active=False)
    assert word.opened == ["a.doc", "b.doc"]


def test_folder_converts_the_rest_then_reports_what_failed(word, tmp_path):
    word.broken.add("b.doc")
    for name in ("a.doc", "b.doc", "c.doc"):
        (tmp_path / name).write_text("old")
    with pytest.raises(RuntimeError, match=r"b\.doc"):
        windows(resolve_paths(tmp_path, None), keep_active=False)
    assert [Path(p).name for p in word.saved] == ["a.docx", "c.docx"]
    assert word.quit


needs_libreoffice = pytest.mark.skipif(
    sys.platform in ("win32", "darwin") or not shutil.which("soffice"),
    reason="needs Linux and LibreOffice",
)


@pytest.fixture(scope="module")
def real_doc(tmp_path_factory):
    """A real Word 97 file, written by LibreOffice."""
    folder = tmp_path_factory.mktemp("real")
    (folder / "hello.txt").write_text("A real Word 97 document")
    subprocess.run(
        ["soffice", f"-env:UserInstallation={(folder / 'p').as_uri()}", "--headless"]
        + ["--convert-to", "doc:MS Word 97", "--outdir", str(folder), str(folder / "hello.txt")],
        check=True,
        capture_output=True,
    )
    return folder / "hello.doc"


def text_of(docx):
    return zipfile.ZipFile(docx).read("word/document.xml").decode()


@needs_libreoffice
def test_linux_single_file(real_doc, tmp_path):
    convert(real_doc, tmp_path / "renamed.docx")
    assert "A real Word 97 document" in text_of(tmp_path / "renamed.docx")


@needs_libreoffice
def test_linux_folder(real_doc, tmp_path):
    for name in ("a.doc", "with space.doc", "UPPER.DOC", "~$a.doc"):
        shutil.copy(real_doc, tmp_path / name)
    convert(tmp_path)
    assert sorted(p.name for p in tmp_path.glob("*.docx")) == ["UPPER.docx", "a.docx", "with space.docx"]


@needs_libreoffice
def test_linux_reports_a_file_it_cannot_read(real_doc, tmp_path):
    shutil.copy(real_doc, tmp_path / "good.doc")
    with pytest.raises(RuntimeError, match=r"missing\.doc"):
        libreoffice({"batch": False, "input": str(tmp_path / "missing.doc"), "output": str(tmp_path / "x.docx")})


def test_linux_without_libreoffice_says_what_to_install(monkeypatch, tmp_path):
    monkeypatch.setattr(shutil, "which", lambda name: None)
    with pytest.raises(RuntimeError, match="Install it"):
        libreoffice({"batch": True, "input": str(tmp_path), "output": str(tmp_path)})
