"""Tests for the CLI argument parser, batch-mode helpers, and dry-run."""

import logging
import subprocess
import sys
from pathlib import Path

import pymupdf
import pytest

from pdf_docx_to_markdown import ConversionConfig
from pdf_docx_to_markdown.cli import (
    REPORT_NAME,
    _build_argument_parser,
    _collect_files,
    _should_prompt_between_files,
    main,
)


class TestArgumentParser:
    def test_defaults(self):
        args = _build_argument_parser().parse_args([])
        assert args.paths == []
        assert args.output_dir is None
        assert args.recursive is False
        assert args.dry_run is False
        assert args.yes is False
        assert args.verbose is False
        assert args.quiet is False
        assert args.h1_threshold == 6
        assert args.h2_threshold == 3
        assert args.h3_threshold == 2
        assert args.font_sample_pages == 20

    def test_single_file(self):
        args = _build_argument_parser().parse_args(["my.pdf"])
        assert args.paths == ["my.pdf"]

    def test_output_dir_short_flag(self):
        args = _build_argument_parser().parse_args(["-o", "/tmp/out"])
        assert args.output_dir == "/tmp/out"

    def test_recursive_flag(self):
        args = _build_argument_parser().parse_args(["-r"])
        assert args.recursive is True

    def test_dry_run_flag(self):
        args = _build_argument_parser().parse_args(["-n"])
        assert args.dry_run is True
        args = _build_argument_parser().parse_args(["--dry-run"])
        assert args.dry_run is True

    def test_yes_flag(self):
        args = _build_argument_parser().parse_args(["-y"])
        assert args.yes is True
        args = _build_argument_parser().parse_args(["--yes"])
        assert args.yes is True

    def test_verbose_and_quiet(self):
        args = _build_argument_parser().parse_args(["-v"])
        assert args.verbose is True
        args = _build_argument_parser().parse_args(["-q"])
        assert args.quiet is True

    def test_custom_thresholds(self):
        args = _build_argument_parser().parse_args(
            [
                "--h1-threshold",
                "10",
                "--h2-threshold",
                "5",
                "--h3-threshold",
                "2",
                "--font-sample-pages",
                "50",
            ]
        )
        assert args.h1_threshold == 10
        assert args.h2_threshold == 5
        assert args.h3_threshold == 2
        assert args.font_sample_pages == 50


class TestCollectFiles:
    def _seed(self, root: Path, recursive: bool = False):
        (root / "a.pdf").write_bytes(b"fake")
        (root / "b.docx").write_bytes(b"fake")
        (root / "c.txt").write_bytes(b"ignore")
        if recursive:
            sub = root / "sub"
            sub.mkdir()
            (sub / "d.pdf").write_bytes(b"fake")

    def test_flat(self, tmp_path: Path):
        self._seed(tmp_path)
        files = _collect_files(tmp_path, recursive=False)
        names = {f.name for f in files}
        assert names == {"a.pdf", "b.docx"}

    def test_recursive(self, tmp_path: Path):
        self._seed(tmp_path, recursive=True)
        files = _collect_files(tmp_path, recursive=True)
        names = {f.name for f in files}
        assert names == {"a.pdf", "b.docx", "d.pdf"}

    def test_flat_skips_subdirs(self, tmp_path: Path):
        self._seed(tmp_path, recursive=True)
        files = _collect_files(tmp_path, recursive=False)
        names = {f.name for f in files}
        assert "d.pdf" not in names

    def test_recursive_skips_venv(self, tmp_path: Path):
        venv = tmp_path / ".venv" / "lib"
        venv.mkdir(parents=True)
        (venv / "hidden.pdf").write_bytes(b"fake")
        (tmp_path / "keep.pdf").write_bytes(b"fake")
        names = {f.name for f in _collect_files(tmp_path, recursive=True)}
        assert names == {"keep.pdf"}

    def test_empty_dir(self, tmp_path: Path):
        assert _collect_files(tmp_path) == []


class TestConversionConfig:
    def test_defaults(self):
        cfg = ConversionConfig()
        assert cfg.heading1_threshold == 6
        assert cfg.heading2_threshold == 3
        assert cfg.heading3_threshold == 2
        assert cfg.font_sample_pages == 20
        assert cfg.output_dir is None

    def test_custom(self):
        cfg = ConversionConfig(heading1_threshold=10, font_sample_pages=50)
        assert cfg.heading1_threshold == 10
        assert cfg.font_sample_pages == 50


class TestPrompting:
    def test_yes_disables_prompt(self):
        assert _should_prompt_between_files(True) is False


class TestDryRun:
    def test_dry_run_single_file(self, tmp_path: Path):
        pdf_path = tmp_path / "sample.pdf"
        doc = pymupdf.open()
        doc.new_page()
        doc.save(str(pdf_path))
        doc.close()

        ret = main([str(pdf_path), "-o", str(tmp_path), "-n"])
        assert ret == 0
        assert not list(tmp_path.glob("*.md"))

    def test_dry_run_batch(self, tmp_path: Path, monkeypatch):
        (tmp_path / "a.pdf").write_bytes(b"%PDF-fake")
        (tmp_path / "b.docx").write_bytes(b"fake")
        monkeypatch.chdir(tmp_path)

        ret = main(["-n"])
        assert ret == 0
        assert not (tmp_path / "md_output").exists()

    @pytest.mark.parametrize("flags", [[], ["--dry-run"]])
    def test_missing_input_fails_without_creating_output(self, tmp_path: Path, flags):
        output = tmp_path / "out"

        assert main([str(tmp_path / "missing.pdf"), "-o", str(output), *flags]) == 1
        assert not output.exists()


class TestBatchCwdAndYes:
    def _pdf(self, path: Path) -> None:
        doc = pymupdf.open()
        page = doc.new_page()
        page.insert_text((72, 72), "Hello", fontsize=12)
        doc.save(str(path))
        doc.close()

    def test_batch_uses_cwd(self, tmp_path: Path, monkeypatch):
        self._pdf(tmp_path / "a.pdf")
        monkeypatch.chdir(tmp_path)
        out = tmp_path / "out"
        ret = main(["-y", "-o", str(out)])
        assert ret == 0
        assert (out / "a.md").exists()

    def test_yes_skips_prompt(self, tmp_path: Path, monkeypatch):
        self._pdf(tmp_path / "a.pdf")
        self._pdf(tmp_path / "b.pdf")
        monkeypatch.chdir(tmp_path)

        def boom(*_args, **_kwargs):
            raise AssertionError("input should not be called")

        monkeypatch.setattr("builtins.input", boom)
        ret = main(["-y", "-o", str(tmp_path / "out")])
        assert ret == 0
        assert (tmp_path / "out" / "a.md").exists()
        assert (tmp_path / "out" / "b.md").exists()

    def test_non_tty_skips_prompt(self, tmp_path: Path, monkeypatch):
        self._pdf(tmp_path / "a.pdf")
        self._pdf(tmp_path / "b.pdf")
        monkeypatch.chdir(tmp_path)

        class FakeStdin:
            def isatty(self):
                return False

        monkeypatch.setattr("pdf_docx_to_markdown.cli.sys.stdin", FakeStdin())
        monkeypatch.setattr(
            "builtins.input",
            lambda *_a, **_k: (_ for _ in ()).throw(AssertionError("input called")),
        )
        ret = main(["-o", str(tmp_path / "out")])
        assert ret == 0
        assert (tmp_path / "out" / "a.md").exists()
        assert (tmp_path / "out" / "b.md").exists()

    def test_recursive_mirrors_paths_and_prunes_output(self, tmp_path: Path, monkeypatch, caplog):
        for folder in ("first", "second"):
            path = tmp_path / folder
            path.mkdir()
            self._pdf(path / "report.pdf")
        output = tmp_path / "exports"
        output.mkdir()
        (output / "old.pdf").write_bytes(b"not a PDF")
        (tmp_path / "~$open.docx").write_bytes(b"Word lock file")
        monkeypatch.chdir(tmp_path)

        with caplog.at_level(logging.INFO):
            assert main(["-r", "-n", "-o", str(output)]) == 0
        assert str(output / "first" / "report.md") in caplog.text
        assert str(output / "second" / "report.md") in caplog.text
        assert sorted(path.name for path in output.iterdir()) == ["old.pdf"]

        assert main(["-r", "-y", "-o", str(output)]) == 0
        assert (output / "first" / "report.md").is_file()
        assert (output / "second" / "report.md").is_file()
        assert not (output / "exports").exists()

    def test_conflicting_inputs_are_skipped_before_writing(self, tmp_path: Path, monkeypatch, caplog):
        self._pdf(tmp_path / "report.pdf")
        (tmp_path / "Report.docx").write_bytes(b"conflicting input")
        self._pdf(tmp_path / "okay.pdf")
        output = tmp_path / "md_output"
        output.mkdir()
        (output / "report.md").write_text("existing output", encoding="utf-8")
        monkeypatch.chdir(tmp_path)

        assert main(["-n"]) == 1
        assert not (output / "okay.md").exists()
        assert main(["-y"]) == 1
        assert "Output path conflict" in caplog.text
        assert (output / "report.md").read_text(encoding="utf-8") == "existing output"
        assert (output / "okay.md").is_file()

    def test_output_directory_conflict_is_reported_in_dry_run(self, tmp_path: Path, monkeypatch, caplog):
        self._pdf(tmp_path / "report.pdf")
        nested = tmp_path / "report.md"
        nested.mkdir()
        self._pdf(nested / "other.pdf")
        monkeypatch.chdir(tmp_path)

        assert main(["-r", "-n"]) == 1
        assert "Output path conflict for report.pdf" in caplog.text
        assert not (tmp_path / "md_output").exists()

    def test_write_failure_does_not_stop_batch(self, tmp_path: Path, monkeypatch, caplog):
        self._pdf(tmp_path / "a.pdf")
        self._pdf(tmp_path / "b.pdf")
        output = tmp_path / "md_output"
        (output / "a.md").mkdir(parents=True)
        monkeypatch.chdir(tmp_path)

        assert main(["-y"]) == 1
        assert "Could not convert" in caplog.text
        assert (output / "b.md").is_file()

    def test_quiet_pdf_batch_has_no_progress_output(self, tmp_path: Path):
        self._pdf(tmp_path / "sample.pdf")
        script = Path(__file__).resolve().parents[1] / "pdf_docx_to_markdown.py"

        run = subprocess.run(
            [sys.executable, str(script), "--quiet"],
            cwd=tmp_path,
            capture_output=True,
            text=True,
            check=True,
        )

        assert not (run.stdout or run.stderr)
        assert (tmp_path / "md_output" / "sample.md").is_file()

    def test_report_lists_every_document_with_its_outcome(self, tmp_path: Path, monkeypatch):
        self._pdf(tmp_path / "good.pdf")
        (tmp_path / "broken.pdf").write_bytes(b"not a PDF")
        self._pdf(tmp_path / "same.pdf")
        (tmp_path / "same.docx").write_bytes(b"conflict")
        with pymupdf.open() as pdf:
            pdf.new_page()
            pdf.save(tmp_path / "empty.pdf")
        monkeypatch.chdir(tmp_path)

        assert main(["-n"]) == 1
        assert not (tmp_path / "md_output").exists()
        assert main(["-y"]) == 1
        report = (tmp_path / "md_output" / REPORT_NAME).read_text(encoding="utf-8")
        assert f"{tmp_path / 'good.pdf'}: converted\n" in report
        assert f"{tmp_path / 'broken.pdf'}: FAILED\n" in report
        assert f"{tmp_path / 'same.docx'}: NOT CONVERTED, output path conflict\n" in report
        assert f"{tmp_path / 'empty.pdf'}: converted\n  - Page 1: empty" in report

        assert main([str(tmp_path / "empty.pdf")]) == 0
        report = (tmp_path / "md_output" / REPORT_NAME).read_text(encoding="utf-8")
        assert "Page 1: empty" in report
        assert "good.pdf" not in report

    def test_files_and_folders_can_be_given_together(self, tmp_path: Path, monkeypatch):
        work = tmp_path / "work"
        folder = tmp_path / "Client files"
        (folder / "2026").mkdir(parents=True)
        work.mkdir()
        self._pdf(tmp_path / "single.pdf")
        self._pdf(folder / "a.pdf")
        self._pdf(folder / "2026" / "b.pdf")
        monkeypatch.chdir(work)
        given = [str(tmp_path / "single.pdf"), "../single.pdf", str(folder)]

        assert main([*given, "-y", "-o", "flat"]) == 0
        assert {path.relative_to(work).as_posix() for path in work.rglob("*.md")} == {
            "flat/single.md", "flat/Client files/a.md",
        }

        assert main([*given, "-y", "-r"]) == 0
        assert {path.relative_to(work).as_posix() for path in work.rglob("md_output/**/*.md")} == {
            "md_output/single.md", "md_output/Client files/a.md", "md_output/Client files/2026/b.md",
        }
