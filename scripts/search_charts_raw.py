import zipfile
import re

def search_charts(path):
    with zipfile.ZipFile(path, 'r') as z:
        for name in z.namelist():
            if 'ppt/charts/chart' in name and name.endswith('.xml'):
                content = z.read(name).decode('utf-8', errors='ignore')
                # Look for anything between tags that has {{
                matches = re.findall(r">([^<]*?\{\{.*?\}%[^<]*?)<", content.replace('}', '%')) # simple escape
                # Better: just look for {{ in the raw XML
                matches = re.findall(r"\{\{.*?\}\}", content)
                if matches:
                    print(f"\n--- Chart File: {name} ---")
                    for m in matches:
                        print(f"  {m}")

if __name__ == "__main__":
    search_charts("data/templates/template.pptx")
