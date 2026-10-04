"""Shared location for generated simulation results and charts."""

from pathlib import Path


OUTPUT_DIR = Path(__file__).resolve().parent / "outputs"


def result_path(filename):
    """Resolve relative result names under outputs; preserve absolute paths."""
    path = Path(filename)
    if not path.is_absolute():
        path = OUTPUT_DIR / path
    path.parent.mkdir(parents=True, exist_ok=True)
    return path
