"""Thin forwarding wrapper -> Single Source of Truth in `skills/elem-edu-pptx/scripts/blueprint_extractor.py`."""
from pathlib import Path
import runpy

if __name__ == "__main__":
    target = Path(__file__).resolve().parent.parent / "skills" / "elem-edu-pptx" / "scripts" / "blueprint_extractor.py"
    runpy.run_path(str(target), run_name="__main__")
