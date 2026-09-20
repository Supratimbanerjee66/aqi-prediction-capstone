"""Convert src/capstone_analysis.py (percent format) into notebooks/AQI_Prediction_Capstone.ipynb."""
import re, sys
from pathlib import Path
import nbformat as nbf

root = Path(__file__).resolve().parent.parent
src = (root / "src" / "capstone_analysis.py").read_text(encoding="utf8")
blocks = re.split(r"^# %%(.*)$", src, flags=re.M)      # ['', header1, body1, header2, body2, ...]
nb = nbf.v4.new_notebook()
for header, body in zip(blocks[1::2], blocks[2::2]):
    body = body.strip("\n")
    if "[markdown]" in header:
        text = "\n".join(l[2:] if l.startswith("# ") else l.lstrip("#") for l in body.splitlines())
        nb.cells.append(nbf.v4.new_markdown_cell(text))
    else:
        cell = nbf.v4.new_code_cell(body)
        m = re.search(r"id=(\w+)", header)
        if m: cell.metadata["tags"] = [m.group(1)]
        nb.cells.append(cell)
nb.metadata["kernelspec"] = {"display_name": "Python 3", "language": "python", "name": "python3"}
out = root / "notebooks" / "AQI_Prediction_Capstone.ipynb"
nbf.write(nb, out); print("wrote", out, len(nb.cells), "cells")
