"""
Empacota apenas os ficheiros necessarios (Excel e CSV HR/RR da Polar H10)
em recolhas_upload.zip, mantendo a estrutura YYYY_MM_DD/.

Ignora videos, fotos, PDFs, WBGT, Anemometro e ficheiros _acc.csv / _ecg.csv.
Executar com:
    py empacotar_recolhas.py
"""

from __future__ import annotations

import re
import zipfile
from pathlib import Path

_DATE_FOLDER_RE = re.compile(r"^\d{4}_\d{2}_\d{2}$")


def should_include_file(path: Path) -> bool:
    name_low = path.name.lower()
    if name_low.startswith("~"):
        return False
    if name_low.endswith(".xlsx"):
        if "wbgt" in name_low or "anemometro" in name_low:
            return False
        return True
    if name_low.endswith(".csv"):
        if name_low.endswith("_acc.csv") or name_low.endswith("_ecg.csv"):
            return False
        return True
    return False


def create_upload_zip(root_dir: Path, output_zip: Path) -> tuple[int, int]:
    date_folders = sorted([p for p in root_dir.iterdir() if p.is_dir() and _DATE_FOLDER_RE.match(p.name)])
    included_files: list[Path] = []
    for folder in date_folders:
        for file_path in sorted(folder.rglob("*")):
            if file_path.is_file() and should_include_file(file_path):
                included_files.append(file_path)

    with zipfile.ZipFile(output_zip, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=6) as zf:
        for file_path in included_files:
            arcname = file_path.relative_to(root_dir).as_posix()
            zf.write(file_path, arcname=arcname)

    return len(date_folders), len(included_files)


def main() -> None:
    root_dir = Path(__file__).resolve().parent
    output_zip = root_dir / "recolhas_upload.zip"
    n_folders, n_files = create_upload_zip(root_dir, output_zip)
    size_mb = output_zip.stat().st_size / (1024 * 1024)
    print(f"Ficheiro criado: {output_zip.name}")
    print(f"Subpastas YYYY_MM_DD: {n_folders}")
    print(f"Ficheiros incluidos: {n_files}")
    print(f"Tamanho final: {size_mb:.2f} MB")


if __name__ == "__main__":
    main()
