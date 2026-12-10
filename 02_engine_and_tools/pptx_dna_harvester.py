"""Thin forwarding wrapper -> Single Source of Truth in `skills/elem-edu-pptx/scripts/pptx_dna_harvester.py`."""
from pathlib import Path
import runpy

if __name__ == "__main__":
    target = Path(__file__).resolve().parent.parent / "skills" / "elem-edu-pptx" / "scripts" / "pptx_dna_harvester.py"
    runpy.run_path(str(target), run_name="__main__")
