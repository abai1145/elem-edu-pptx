"""Thin forwarding shim -> Single Source of Truth: `../skills/elem-edu-pptx/scripts/ppt_motion_kit.py`."""
import importlib.util
import runpy
from pathlib import Path

_TARGET = Path(__file__).resolve().parent.parent / "skills" / "elem-edu-pptx" / "scripts" / "ppt_motion_kit.py"

if __name__ == "__main__":
    runpy.run_path(str(_TARGET), run_name="__main__")
else:
    _spec = importlib.util.spec_from_file_location("ppt_motion_kit", _TARGET)
    _mod = importlib.util.module_from_spec(_spec)
    _spec.loader.exec_module(_mod)
    globals().update({k: v for k, v in vars(_mod).items() if not k.startswith("__")})
