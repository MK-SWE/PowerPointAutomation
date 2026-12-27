"""Utility script to list all placeholder keys in a PowerPoint file."""

import sys
import os
from pathlib import Path

# Add src to path
sys.path.append(str(Path(__file__).resolve().parents[1] / "src"))

from pptx import Presentation
from ppt_engine.ppt_engine import extract_placeholders

def main():
    if len(sys.argv) != 2:
        print("Usage: python scripts/print_placeholders.py <pptx_path>")
        sys.exit(1)
    pptx_path = sys.argv[1]
    if not os.path.isfile(pptx_path):
        print(f"Error: file not found – {pptx_path}")
        sys.exit(1)
    prs = Presentation(pptx_path)
    placeholders = extract_placeholders(prs)
    if placeholders:
        for ph in sorted(placeholders):
            print(ph.strip())
    else:
        print("No placeholders found.")

if __name__ == "__main__":
    main()
