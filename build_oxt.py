"""Packs the folder src/ into Eingabehilfen.oxt (python build_oxt.py)."""
import pathlib
import zipfile

SRC = pathlib.Path(__file__).parent / "src"
ZIEL = pathlib.Path(__file__).parent / "Eingabehilfen.oxt"

with zipfile.ZipFile(ZIEL, "w", zipfile.ZIP_DEFLATED) as z:
    for datei in sorted(SRC.rglob("*")):
        if datei.is_file() and "__pycache__" not in datei.parts:
            z.write(datei, datei.relative_to(SRC).as_posix())
print("geschrieben:", ZIEL)
