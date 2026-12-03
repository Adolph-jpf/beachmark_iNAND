"""Compatibility entry point for the shared CSV check."""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))
from benchmark.cli import main

if __name__ == "__main__":
    raise SystemExit(main(["--check", *sys.argv[1:]]))
