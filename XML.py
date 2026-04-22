from pathlib import Path
import runpy


if __name__ == "__main__":
    script = Path(__file__).resolve().parent / "processo" / "XML.py"
    runpy.run_path(str(script), run_name="__main__")
