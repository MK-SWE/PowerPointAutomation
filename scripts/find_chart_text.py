import zipfile
import re

def find_any_placeholder_in_charts(path):
    with zipfile.ZipFile(path, 'r') as z:
        for name in z.namelist():
            if 'ppt/charts/chart' in name and name.endswith('.xml'):
                content = z.read(name).decode('utf-8', errors='ignore')
                # Find any text between tags that has {{
                matches = re.findall(r"<[^>]*>([^<]*?\{\{.*?\}\}[^<]*)<", content)
                if matches:
                    print(f"\n--- {name} ---")
                    for m in matches:
                        print(f"  Match: {m}")

if __name__ == "__main__":
    find_any_placeholder_in_charts("data/templates/template.pptx")
