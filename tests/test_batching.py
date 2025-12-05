from pathlib import Path
from click.testing import CliRunner
import convert_templates as ct


def test_batch_split_and_naming(tmp_path, monkeypatch):
    base = tmp_path / "inputs"
    base.mkdir()
    # Create two DOCX files (empty content on disk; we mock conversion)
    (base / "a.docx").write_bytes(b"x")
    (base / "b.docx").write_bytes(b"y")

    def fake_convert_with_md(path):
        # 8 words content, plus delimiter overhead
        return ct.MarkdownResult(text="word " * 8, attachments=[])

    monkeypatch.setattr(ct, "_convert_with_markitdown", fake_convert_with_md)
    runner = CliRunner()
    out = tmp_path / "combined.md"
    # word-limit set low to force split (first doc fits, second triggers flush)
    result = runner.invoke(ct.main, [
        "--input", str(base),
        "--output", str(out),
        "--include-ext", ".docx",
        "--word-limit", "10",
    ])
    assert result.exit_code in (0, 1)
    # Expect two files: combined_1.md and combined_2.md
    f1 = tmp_path / "combined_1.md"
    f2 = tmp_path / "combined_2.md"
    assert f1.exists() and f2.exists()
    d1 = f1.read_text(encoding="utf-8")
    d2 = f2.read_text(encoding="utf-8")
    assert "START FILE" in d1 and "END FILE" in d1
    assert "START FILE" in d2 and "END FILE" in d2


def test_single_batch_renamed(tmp_path, monkeypatch):
    base = tmp_path / "inputs"
    base.mkdir()
    (base / "a.pdf").write_bytes(b"x")

    def fake_convert_with_md(path):
        return ct.MarkdownResult(text="one two three", attachments=[])

    monkeypatch.setattr(ct, "_convert_with_markitdown", fake_convert_with_md)
    runner = CliRunner()
    out = tmp_path / "single.md"
    result = runner.invoke(ct.main, [
        "--input", str(base),
        "--output", str(out),
        "--include-ext", ".pdf",
        "--word-limit", "1000",
    ])
    assert result.exit_code in (0, 1)
    # Only one output should be renamed to base name
    assert out.exists()
    content = out.read_text(encoding="utf-8")
    assert "START FILE" in content and "END FILE" in content
