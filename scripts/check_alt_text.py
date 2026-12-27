from pptx import Presentation

def check_alt_text(path):
    prs = Presentation(path)
    for s_idx, slide in enumerate(prs.slides):
        for shape in slide.shapes:
            if shape.has_chart:
                print(f"\n--- Slide {s_idx} Chart ---")
                print(f"  Name: {shape.name}")
                try:
                    # Descr is often where alt text lives
                    if hasattr(shape, 'click_add_text'): # random check
                        pass
                    # Use lxml to find descr in non-visual properties
                    elm = shape.element
                    # cNvPr is what we want
                    cnvpr = elm.xpath('.//p:cNvPr')
                    if cnvpr:
                        descr = cnvpr[0].get('descr')
                        title = cnvpr[0].get('title')
                        print(f"  Descr: {descr}")
                        print(f"  Title: {title}")
                except Exception as e:
                    print(f"  Error: {e}")

if __name__ == "__main__":
    check_alt_text("data/templates/template.pptx")
