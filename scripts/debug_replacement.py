from pptx import Presentation
import sys
import os
from pathlib import Path

# Add src to path
sys.path.append(str(Path(__file__).resolve().parent.parent / "src"))

from ppt_engine.ppt_engine import replace_in_text_frame

def debug_replacement():
    template_path = "data/templates/template.pptx"
    prs = Presentation(template_path)
    
    data = {
        "41_comp_EGP": "REPLACED_VAL"
    }
    
    # Try slide 3 (index 2)
    slide = prs.slides[2]
    print(f"Slide 2 (actual slide 3) has {len(slide.shapes)} shapes")
    
    for shape in slide.shapes:
        if shape.has_text_frame:
            text = shape.text_frame.text
            if "{{41_comp_EGP}}" in text:
                print(f"Found placeholder in shape '{shape.name}'")
                print(f"Original text: {text}")
                replace_in_text_frame(shape.text_frame, data)
                print(f"After text: {shape.text_frame.text}")
                
    # Also check if it's in a table
    for shape in slide.shapes:
        if shape.has_table:
            for row in shape.table.rows:
                for cell in row.cells:
                    text = cell.text_frame.text
                    if "{{41_comp_EGP}}" in text:
                        print(f"Found placeholder in table cell")
                        replace_in_text_frame(cell.text_frame, data)
                        print(f"After text: {cell.text_frame.text}")

if __name__ == "__main__":
    debug_replacement()
