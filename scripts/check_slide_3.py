from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

def check_slide_3(path):
    prs = Presentation(path)
    slide = prs.slides[2] # Index 2 is Slide 3
    print(f"Slide 3 shapes:")
    for shape in slide.shapes:
        print(f"  - {shape.name} (Type: {shape.shape_type})")
        if shape.has_chart:
            print("    HAS CHART")
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            print(f"    Group with {len(shape.shapes)} shapes")
            for s in shape.shapes:
                print(f"      * {s.name} (Type: {s.shape_type})")

if __name__ == "__main__":
    check_slide_3("data/templates/template.pptx")
