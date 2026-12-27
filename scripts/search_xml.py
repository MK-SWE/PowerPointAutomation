import zipfile
import re
import os

def search_pptx(path):
    with zipfile.ZipFile(path, 'r') as z:
        for name in z.namelist():
            if name.endswith('.xml'):
                content = z.read(name).decode('utf-8', errors='ignore')
                matches = re.findall(r"\{\{.*?\}\}", content)
                if matches:
                    print(f"\n--- File: {name} ---")
                    for m in matches[:10]: # show first 10
                        print(f"  {m}")
                    if len(matches) > 10:
                        print(f"  ... and {len(matches)-10} more")

if __name__ == "__main__":
    search_pptx("data/templates/template.pptx")
