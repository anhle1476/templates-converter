import os
import sys
import re
import shutil
import tempfile
from pathlib import Path
from typing import List, Tuple, Optional, Dict
import logging
import click


class MarkdownResult:
    def __init__(self, text: str, attachments: Optional[List[Dict]] = None):
        self.text = text
        self.attachments = attachments or []


def _ensure_markitdown():
    try:
        from markitdown import MarkItDown
        return MarkItDown
    except Exception as e:
        raise RuntimeError("markitdown is required. Install with: pip install \"markitdown[pdf,docx]\"") from e


def _convert_with_markitdown(path: Path) -> MarkdownResult:
    MarkItDown = _ensure_markitdown()
    md = MarkItDown(enable_plugins=False)
    res = md.convert(str(path))
    text = getattr(res, "text_content", None)
    if text is None:
        text = getattr(res, "markdown", "")
    attachments = []
    atts = getattr(res, "attachments", [])
    for a in atts:
        fn = getattr(a, "filename", None) or getattr(a, "name", None) or "attachment"
        content = getattr(a, "content", None) or getattr(a, "data", None)
        if content is not None:
            attachments.append({"filename": fn, "content": content})
    return MarkdownResult(text=text or "", attachments=attachments)


def _rewrite_image_links(md_text: str, link_map: Dict[str, str]) -> str:
    pattern = re.compile(r"!\[[^\]]*\]\(([^)]+)\)")
    def repl(m):
        orig = m.group(1)
        base = os.path.basename(orig)
        if base in link_map:
            return m.group(0).replace(orig, link_map[base])
        return m.group(0)
    return pattern.sub(repl, md_text)


def _save_attachments(attachments: List[Dict], assets_dir: Path, rel_dir: Path) -> Dict[str, str]:
    saved = {}
    target_dir = assets_dir / rel_dir
    target_dir.mkdir(parents=True, exist_ok=True)
    for a in attachments:
        fn = a["filename"]
        content = a["content"]
        safe_fn = Path(fn).name
        out_path = target_dir / safe_fn
        with open(out_path, "wb") as f:
            f.write(content)
        saved[safe_fn] = str(Path(os.path.relpath(out_path, assets_dir.parent)))
    return saved


def _convert_doc_to_docx_via_word(src: Path) -> Optional[Path]:
    try:
        import win32com.client  # type: ignore
        word = win32com.client.Dispatch("Word.Application")
        word.Visible = False
        tmp_dir = Path(tempfile.mkdtemp(prefix="doc2docx_"))
        out_path = tmp_dir / (src.stem + ".docx")
        doc = word.Documents.Open(str(src))
        doc.SaveAs(str(out_path), FileFormat=16)
        doc.Close()
        word.Quit()
        return out_path
    except Exception:
        return None


def _convert_doc_to_docx_via_libreoffice(src: Path) -> Optional[Path]:
    try:
        tmp_dir = Path(tempfile.mkdtemp(prefix="doc2docx_"))
        cmd = [
            "soffice",
            "--headless",
            "--convert-to",
            "docx",
            "--outdir",
            str(tmp_dir),
            str(src),
        ]
        import subprocess
        subprocess.run(cmd, check=True, stdout=subprocess.PIPE, stderr=subprocess.PIPE)
        out_path = tmp_dir / (src.stem + ".docx")
        if out_path.exists():
            return out_path
        return None
    except Exception:
        return None


def _doc_to_docx(src: Path, method: str) -> Optional[Path]:
    if method == "word":
        return _convert_doc_to_docx_via_word(src)
    if method == "libreoffice":
        return _convert_doc_to_docx_via_libreoffice(src)
    if method == "auto":
        out = _convert_doc_to_docx_via_word(src)
        if out is not None:
            return out
        return _convert_doc_to_docx_via_libreoffice(src)
    return None


def _gather_files(input_dir: Path, include_exts: List[str]) -> List[Path]:
    result = []
    for root, dirs, files in os.walk(input_dir):
        dirs.sort()
        files.sort()
        for name in files:
            ext = Path(name).suffix.lower()
            if ext in include_exts:
                result.append(Path(root) / name)
    return result


def _sort_files(files: List[Path], base: Path, mode: str) -> List[Path]:
    if mode == "none":
        return files
    if mode == "path":
        return sorted(files, key=lambda p: str(p.relative_to(base)).lower())
    return sorted(files, key=lambda p: p.name.lower())


def _rel_path(p: Path, base: Path) -> Path:
    return Path(os.path.relpath(p, base))


def _process_file(p: Path, base: Path, assets_dir: Path) -> Tuple[str, List[Dict]]:
    res = _convert_with_markitdown(p)
    rel_dir = _rel_path(p, base).parent
    link_map = _save_attachments(res.attachments, assets_dir, rel_dir)
    text = _rewrite_image_links(res.text, link_map) if link_map else res.text
    return text, res.attachments


@click.command()
@click.option("--input", "input_dir", required=True, type=click.Path(path_type=Path), help="Input folder containing templates")
@click.option("--output", "output_file", required=False, type=click.Path(path_type=Path), help="Output markdown file")
@click.option("--sort", "sort_mode", default="name", type=click.Choice(["name", "path", "none"], case_sensitive=False), help="Sort mode for files")
@click.option("--assets-dir", "assets_dir", default=None, type=click.Path(path_type=Path), help="Directory to save attachments")
@click.option("--verbose", is_flag=True, help="Enable verbose logging")
@click.option("--doc-support", default="auto", type=click.Choice(["auto", "word", "libreoffice", "off"], case_sensitive=False), help="Method to support legacy .doc files")
@click.option("--include-ext", default=".pdf,.doc,.docx", help="Comma-separated list of file extensions to include (XML is ignored)")
@click.option("--word-limit", default=500000, type=int, help="Maximum words per output markdown file")
def main(input_dir: Path, output_file: Optional[Path], sort_mode: str, assets_dir: Optional[Path], verbose: bool, doc_support: str, include_ext: str, word_limit: int):
    logging.basicConfig(level=logging.DEBUG if verbose else logging.INFO, format="%(levelname)s %(message)s")
    if not input_dir.exists() or not input_dir.is_dir():
        logging.error("Input folder is invalid")
        sys.exit(2)
    if output_file is None:
        output_file = Path.cwd() / f"{input_dir.name}_combined.md"
    if assets_dir is None:
        assets_dir = output_file.parent / "assets"
    include_exts = [e.strip().lower() for e in include_ext.split(",") if e.strip()]
    allowed_exts = {".pdf", ".doc", ".docx"}
    include_exts = [e for e in include_exts if e in allowed_exts]
    files = _gather_files(input_dir, include_exts)
    if not files:
        logging.warning("No matching files found")
        with open(output_file, "w", encoding="utf-8") as out:
            out.write(f"No files found in {input_dir}\n")
        logging.info("Wrote empty output %s", output_file)
        sys.exit(0)
    files = _sort_files(files, input_dir, sort_mode)
    # Reorder by format priority while preserving intra-group order
    priority = [".pdf", ".doc", ".docx"]
    grouped = {ext: [] for ext in priority}
    for p in files:
        ext = p.suffix.lower()
        if ext in grouped:
            grouped[ext].append(p)
    files = grouped[".pdf"] + grouped[".doc"] + grouped[".docx"]
    logging.info("Found %d files", len(files))
    out_lines = []
    current_words = 0
    written_files: List[Path] = []
    base_stem = output_file.stem
    base_parent = output_file.parent
    batch_index = 1
    processed = 0
    failed = 0
    for p in files:
        rel = _rel_path(p, input_dir)
        src = p
        if p.suffix.lower() == ".doc" and doc_support != "off":
            tmp_docx = _doc_to_docx(p, doc_support)
            if tmp_docx is None:
                logging.error(".doc conversion failed: %s", rel)
                failed += 1
                continue
            src = tmp_docx
            logging.info("Converted .doc to .docx: %s", rel)
        logging.info("Converting: %s", rel)
        try:
            text, attachments = _process_file(src, input_dir, assets_dir)
            doc_block = [
                f">>>>>>>>>>>> START FILE: {rel} >>>>>>>>>>>",
                text,
                f">>>>>>>>>>>> END FILE: {rel} <<<<<<<<<<<<",
            ]
            doc_text = "\n".join(doc_block) + "\n"
            doc_words = len(doc_text.split())
            if current_words > 0 and current_words + doc_words > word_limit:
                out_name = base_parent / f"{base_stem}_{batch_index}.md"
                with open(out_name, "w", encoding="utf-8", newline="\n") as out:
                    out.write("\n".join(out_lines) + ("\n" if out_lines else ""))
                logging.info("Flushed batch %d: %s (words=%d)", batch_index, out_name, current_words)
                written_files.append(out_name)
                batch_index += 1
                out_lines = []
                current_words = 0
            out_lines.append(doc_block[0])
            out_lines.append(doc_block[1])
            out_lines.append(doc_block[2])
            current_words += doc_words
            processed += 1
        except Exception as e:
            logging.error("Conversion failed: %s (%s)", rel, e)
            failed += 1
        finally:
            if src != p and src.exists():
                try:
                    tmpdir = src.parent
                    if src.suffix.lower() == ".docx":
                        src.unlink(missing_ok=True)
                    if tmpdir.name.startswith("doc2docx_") and not any(tmpdir.iterdir()):
                        shutil.rmtree(tmpdir, ignore_errors=True)
                except Exception:
                    pass
    # Flush last batch
    if out_lines:
        out_name = base_parent / f"{base_stem}_{batch_index}.md"
        with open(out_name, "w", encoding="utf-8", newline="\n") as out:
            out.write("\n".join(out_lines) + ("\n" if out_lines else ""))
        logging.info("Flushed batch %d: %s (words=%d)", batch_index, out_name, current_words)
        written_files.append(out_name)
    # Apply naming rule: single file keeps original output name
    if len(written_files) == 1:
        try:
            final_path = output_file
            if final_path.exists():
                final_path.unlink()
            written_files[0].rename(final_path)
            logging.info("Wrote output: %s", final_path)
        except Exception as e:
            logging.error("Rename failed: %s", e)
    else:
        for p in written_files:
            logging.info("Wrote output: %s", p)
    logging.info("Processed: %d, Failed: %d", processed, failed)
    sys.exit(0 if processed > 0 and failed == 0 else 1)


if __name__ == "__main__":
    main()
