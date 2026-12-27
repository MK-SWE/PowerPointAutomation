from pptx import Presentation

def build_presentation(template, data, output):

    prs = Presentation(template)

    for slide in prs.slides:
        for shape in slide.shapes:

            if not hasattr(shape, "text"):
                continue

            text = shape.text

            for key, value in data.items():
                placeholder = f"{{{{{key}}}}}"
                text = text.replace(placeholder, str(value))

            shape.text = text

    prs.save(output)