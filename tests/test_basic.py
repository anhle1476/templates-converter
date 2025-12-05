import os
from pathlib import Path
import io
import shutil
import tempfile
import pytest
from click.testing import CliRunner

import convert_templates as ct


def make_tree(struct):
    base = Path(tempfile.mkdtemp(prefix="tpl_test_"))
    for rel, content in struct.items():
        p = base / rel
        p.parent.mkdir(parents=True, exist_ok=True)
        with open(p, "wb") as f:
            f.write(content)
    return base


def test_gather_and_sort():
    base = make_tree({
        "a/one.docx": b"",
        "b/two.pdf": b"",
        "b/c/three.xml": b"",
        "d/skip.txt": b"",
    })
    files = ct._gather_files(base, [".docx", ".pdf", ".xml"])
    assert len(files) == 3
    by_name = ct._sort_files(files, base, "name")
    assert [p.name for p in by_name] == ["one.docx", "three.xml", "two.pdf"]
    by_path = ct._sort_files(files, base, "path")
    assert [ct._rel_path(p, base).as_posix() for p in by_path] == ["a/one.docx", "b/c/three.xml", "b/two.pdf"]
    shutil.rmtree(base, ignore_errors=True)


def test_rewrite_image_links():
    md = """# Title\n\n![img](image1.png) text ![alt](folder/image2.jpg)\n"""
    link_map = {"image1.png": "assets/x/image1.png", "image2.jpg": "assets/y/image2.jpg"}
    out = ct._rewrite_image_links(md, link_map)
    assert "assets/x/image1.png" in out
    assert "assets/y/image2.jpg" in out


def test_save_attachments(tmp_path):
    attachments = [
        {"filename": "image1.png", "content": b"abc"},
        {"filename": "image2.jpg", "content": b"xyz"},
    ]
    m = ct._save_attachments(attachments, tmp_path, Path("sub/dir"))
    assert (tmp_path / "sub/dir" / "image1.png").exists()
    assert (tmp_path / "sub/dir" / "image2.jpg").exists()
    assert os.path.normpath(m["image1.png"]).startswith(os.path.normpath(str(tmp_path.parent))) is False


def test_no_files_cli(tmp_path):
    runner = CliRunner()
    input_dir = tmp_path / "empty"
    input_dir.mkdir(parents=True, exist_ok=True)
    output_file = tmp_path / "out.md"
    result = runner.invoke(ct.main, ["--input", str(input_dir), "--output", str(output_file), "--include-ext", ".none"])
    assert result.exit_code == 0
    assert output_file.exists()
    with open(output_file, "r", encoding="utf-8") as f:
        content = f.read()
    assert "No files found" in content


def test_doc_preconversion_stub(tmp_path, monkeypatch):
    base = tmp_path / "docs"
    base.mkdir()
    doc_file = base / "legacy.doc"
    doc_file.write_bytes(b"dummy")
    tmp_docx = base / "legacy_converted.docx"
    tmp_docx.write_bytes(b"converted")
    def fake_doc_to_docx(src, method):
        return tmp_docx
    monkeypatch.setattr(ct, "_doc_to_docx", fake_doc_to_docx)
    def fake_convert_with_md(path):
        return ct.MarkdownResult(text="# H1\n\ncontent", attachments=[])
    monkeypatch.setattr(ct, "_convert_with_markitdown", fake_convert_with_md)
    runner = CliRunner()
    out = tmp_path / "combined.md"
    result = runner.invoke(ct.main, ["--input", str(base), "--output", str(out), "--include-ext", ".doc"])
    assert result.exit_code == 0
    data = out.read_text(encoding="utf-8")
    assert "START FILE" in data and "END FILE" in data
