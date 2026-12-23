"""Runs CONVERT_DOCS.bat with a stand-in for pip, so nothing is downloaded."""

import shutil
import subprocess
import sys
import sysconfig
from pathlib import Path

import pymupdf
import pytest
from docx import Document

ROOT = Path(__file__).resolve().parents[1]

pytestmark = pytest.mark.skipif(sys.platform != "win32", reason="the launcher is a Windows batch file")


@pytest.fixture
def project(tmp_path: Path) -> Path:
    folder = tmp_path / "my tools"
    folder.mkdir()
    for name in ("CONVERT_DOCS.bat", "pyproject.toml", "pdf_docx_to_markdown.py"):
        shutil.copy(ROOT / name, folder)
    shutil.copytree(ROOT / "pdf_docx_to_markdown", folder / "pdf_docx_to_markdown")
    # Found before the real Explorer, which would open a window.
    (folder / "explorer.cmd").write_text("@exit /b 0\n")

    subprocess.run([sys.executable, "-m", "venv", "--without-pip", str(folder / ".venv")], check=True)
    packages = folder / ".venv" / "Lib" / "site-packages"
    (packages / "installed.pth").write_text(sysconfig.get_path("purelib"))
    (packages / "pip").mkdir()
    (packages / "pip" / "__init__.py").touch()
    (packages / "pip" / "__main__.py").write_text(
        "import sys\nopen('pip.log', 'a').write(' '.join(sys.argv[1:]) + '\\n')\n"
    )
    return folder


def _run(project: Path, *arguments: str, cwd: Path | None = None) -> str:
    command = subprocess.list2cmdline([str(project / "CONVERT_DOCS.bat"), *arguments])
    run = subprocess.run(
        f'cmd /c "{command}"',  # the outer quotes are the ones Explorer adds
        cwd=cwd or project,
        stdin=subprocess.DEVNULL,
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        timeout=120,
    )
    assert run.returncode == 0, run.stdout + run.stderr
    return run.stdout


def _install_count(project: Path) -> int:
    log = project / "pip.log"
    return len(log.read_text().splitlines()) if log.exists() else 0


def _docx(path: Path) -> Path:
    doc = Document()
    doc.add_paragraph("Hello")
    path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(path))
    return path


def test_dependencies_are_installed_again_only_when_they_change(project: Path):
    _docx(project / "report.docx")
    _run(project)
    assert _install_count(project) == 1
    assert (project / "md_output" / "report.md").is_file()

    _run(project)
    assert _install_count(project) == 1

    settings = project / "pyproject.toml"
    settings.write_text(settings.read_text(encoding="utf-8").replace("tqdm>=4.66.0", "tqdm>=4.67.0"), encoding="utf-8")
    _run(project)
    assert _install_count(project) == 2


def test_dropped_files_and_folders_are_converted(project: Path, tmp_path: Path):
    _docx(project / "stays.docx")
    single = _docx(tmp_path / "somewhere" / "my report (final).docx")
    nested = _docx(tmp_path / "Client files" / "2026" / "offer.docx")

    _run(project, str(single), str(nested.parents[1]), cwd=tmp_path)

    output = project / "md_output"
    assert {path.relative_to(output).as_posix() for path in output.rglob("*.md")} == {
        "my report (final).md", "Client files/2026/offer.md",
    }


def test_ocr_converter_next_to_the_folder_is_used(project: Path, tmp_path: Path):
    ocr = tmp_path / "pdf-image-ocr-to-markdown"
    ocr.mkdir()
    (ocr / "convert_to_markdown.py").write_text(
        "import sys, pathlib\n"
        "out = pathlib.Path(sys.argv[3])\n"
        "out.mkdir()\n"
        "(out / 'page_1.md').write_text('Recognised text')\n"
    )
    image = pymupdf.Pixmap(pymupdf.csRGB, pymupdf.IRect(0, 0, 50, 50), False)
    image.clear_with(200)
    with pymupdf.open() as pdf:
        page = pdf.new_page()
        page.insert_image(page.rect, stream=image.tobytes("png"))
        pdf.save(project / "scan.pdf")

    _run(project)

    assert "Recognised text" in (project / "md_output" / "scan.md").read_text(encoding="utf-8")
