"""The interpreter that has the design checks' dependencies, by the one lookup the shell resolver (`dependency-python`) owns.

DESIGN_AUTHOR_PYTHON first, then the default places under the data dir (references/contract.md "Runtime"), then python3 on PATH when it
has them. This module does not repeat the rule; it asks the resolver, so the entry scripts and the Python scripts cannot disagree.
"""
import os
import subprocess
from pathlib import Path

RESOLVER = Path(__file__).resolve().parent / 'dependency-python'


def resolve():
    """The interpreter's path, or None when none is found (nothing is installed)."""
    try:
        run = subprocess.run([str(RESOLVER)], capture_output=True, text=True, env=os.environ)
    except OSError:
        return None
    return run.stdout.strip() or None if run.returncode == 0 else None
