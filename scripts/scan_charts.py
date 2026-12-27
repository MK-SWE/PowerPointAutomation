from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
import re
from pathlib import Path

def scan_charts(template_path):
    prs = Presentation(template_path)
    pattern = re.compile(r"\{\{.*?\}\}")

    for s_idx, slide in enumerate(prs.slides):
        for shape in slide.shapes:
            if shape.has_chart:
                chart = shape.chart
                print(f"\n--- Slide {s_idx} Chart: {shape.name} (Type: {chart.chart_type}) ---")
                
                # Title
                if chart.has_title:
                    text = chart.chart_title.text_frame.text
                    if pattern.search(text):
                        print(f"  [FOUND] Title: {text}")
                
                # Axes
                try:
                    if chart.category_axis.has_title:
                        text = chart.category_axis.axis_title.text_frame.text
                        if pattern.search(text):
                            print(f"  [FOUND] Category Axis Title: {text}")
                except: pass
                
                try:
                    if chart.value_axis.has_title:
                        text = chart.value_axis.axis_title.text_frame.text
                        if pattern.search(text):
                            print(f"  [FOUND] Value Axis Title: {text}")
                except: pass

                # Plots and Categories
                for p_idx, plot in enumerate(chart.plots):
                    cats = list(plot.categories)
                    found_cats = [c for c in cats if isinstance(c, str) and pattern.search(c)]
                    if found_cats:
                        print(f"  [FOUND] Plot {p_idx} Categories with placeholders: {found_cats}")
                    else:
                        print(f"  Plot {p_idx} Categories: {cats[:5]}...")

                # Series and Points
                for ser_idx, series in enumerate(chart.series):
                    name = series.name if series.name else "None"
                    if pattern.search(name):
                        print(f"  [FOUND] Series {ser_idx} Name: {name}")
                    
                    # Points / Data Labels
                    for pt_idx, point in enumerate(series.points):
                        try:
                            if point.has_data_label:
                                text = point.data_label.text_frame.text
                                if pattern.search(text):
                                    print(f"  [FOUND] Series {ser_idx} Point {pt_idx} Data Label: {text}")
                        except: pass

if __name__ == "__main__":
    template_path = "data/templates/template.pptx"
    scan_charts(template_path)
