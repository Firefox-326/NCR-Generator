"""Console entry point — launches the Streamlit web app.

Usage:
    ncr-generator        # after `pip install -e .`
"""
import subprocess
import sys
from pathlib import Path


def main() -> None:
    """Locate app.py and start the Streamlit server."""
    here = Path(__file__).resolve().parent
    app = here / "app.py"
    if not app.exists():
        # Non-editable install: fall back to app.py in the current folder.
        app = Path.cwd() / "app.py"
    if not app.exists():
        print(
            "app.py not found. Run this command from the project directory, "
            "or install in editable mode: pip install -e ."
        )
        raise SystemExit(1)
    subprocess.run([sys.executable, "-m", "streamlit", "run", str(app)], check=False)


if __name__ == "__main__":
    main()
