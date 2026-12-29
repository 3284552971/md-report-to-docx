#!/usr/bin/env python3
"""Render DOCX to page PNGs on Windows with LibreOffice and pypdfium2."""

from __future__ import annotations

import argparse
import os
import shutil
import subprocess
import sys
import tempfile
import time
from pathlib import Path


SKILL_DIR = Path(__file__).resolve().parent.parent
VENDOR_DIR = SKILL_DIR / "scripts" / "vendor"
sys.path.insert(0, str(VENDOR_DIR))

import pypdfium2 as pdfium


def find_soffice(explicit=None):
    candidates = [
        explicit,
        os.environ.get("LIBREOFFICE_HOME"),
        r"D:\Program Files\LibreOffice\program",
        r"D:\ProgramData\LibreOffice\program",
        r"C:\Program Files\LibreOffice\program",
        r"C:\Program Files (x86)\LibreOffice\program",
    ]
    path_candidate = shutil.which("soffice.com") or shutil.which("soffice.exe")
    if path_candidate:
        candidates.append(str(Path(path_candidate).parent))

    for candidate in candidates:
        if not candidate:
            continue
        path = Path(candidate)
        if path.is_file():
            return path
        for name in ("soffice.com", "soffice.exe"):
            executable = path / name
            if executable.exists():
                return executable
    raise FileNotFoundError("LibreOffice soffice executable was not found.")


def render_pdf_pages(pdf_path, output_dir, dpi):
    document = pdfium.PdfDocument(str(pdf_path))
    scale = dpi / 72
    paths = []
    for page_index in range(len(document)):
        page = document[page_index]
        bitmap = page.render(scale=scale)
        image = bitmap.to_pil()
        output_path = output_dir / f"page-{page_index + 1}.png"
        image.save(output_path)
        paths.append(output_path)
        image.close()
        bitmap.close()
        page.close()
    document.close()
    return paths


def render(input_path, output_dir, soffice=None, dpi=144, emit_pdf=False):
    input_path = input_path.resolve()
    output_dir.mkdir(parents=True, exist_ok=True)
    soffice_path = find_soffice(soffice)

    with tempfile.TemporaryDirectory(
        prefix="lo-profile-", ignore_cleanup_errors=True
    ) as profile:
        with tempfile.TemporaryDirectory(
            prefix="lo-convert-", ignore_cleanup_errors=True
        ) as convert:
            profile_url = Path(profile).resolve().as_uri()
            command = [
                str(soffice_path),
                f"-env:UserInstallation={profile_url}",
                "--headless",
                "--invisible",
                "--nologo",
                "--nodefault",
                "--nofirststartwizard",
                "--norestore",
                "--convert-to",
                "pdf",
                "--outdir",
                str(Path(convert).resolve()),
                str(input_path),
            ]
            result = subprocess.run(
                command,
                check=False,
                capture_output=True,
                text=True,
                timeout=180,
            )
            pdf_path = Path(convert) / f"{input_path.stem}.pdf"
            if result.returncode != 0 or not pdf_path.exists():
                raise RuntimeError(
                    "LibreOffice conversion failed.\n"
                    f"stdout:\n{result.stdout}\nstderr:\n{result.stderr}"
                )

            pages = render_pdf_pages(pdf_path, output_dir, dpi)
            if not pages:
                raise RuntimeError("No page PNG files were generated.")
            if emit_pdf:
                shutil.copy2(pdf_path, output_dir / pdf_path.name)
            time.sleep(1)

    print(f"LibreOffice: {soffice_path}")
    print(f"Rendered pages: {len(pages)}")
    print(f"Output directory: {output_dir.resolve()}")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("input", type=Path)
    parser.add_argument("--output-dir", type=Path, required=True)
    parser.add_argument("--soffice")
    parser.add_argument("--dpi", type=int, default=144)
    parser.add_argument("--emit-pdf", action="store_true")
    args = parser.parse_args()
    render(
        args.input,
        args.output_dir,
        soffice=args.soffice,
        dpi=args.dpi,
        emit_pdf=args.emit_pdf,
    )


if __name__ == "__main__":
    main()
