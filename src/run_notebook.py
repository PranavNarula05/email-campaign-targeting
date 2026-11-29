r"""
Step 1 of 3: run the analysis notebook from start to finish and save it with all outputs.
(Same as opening it in VS Code / Jupyter and clicking "Run All".)

Run:  .venv\Scripts\python src\run_notebook.py
"""
from pathlib import Path

import nbformat
from nbclient import NotebookClient

NB = Path(__file__).resolve().parents[1] / "notebooks" / "email_campaign_targeting.ipynb"
nb = nbformat.read(NB, as_version=4)
NotebookClient(nb, timeout=1200, kernel_name="python3", resources={"metadata": {"path": str(NB.parent)}}).execute()
nbformat.write(nb, NB)
print("executed and saved", NB)
