import zipfile
import re

def deep_search(path):
    with zipfile.ZipFile(path, 'r') as z:
        for name in z.namelist():
            content = z.read(name).decode('utf-8', errors='ignore')
            for match in re.finditer(r"\{\{.*?\}\}", content):
                start = max(0, match.start() - 50)
                end = min(len(content), match.end() + 50)
                context = content[start:end].replace('\n', ' ')
                print(f"\n--- {name} ---")
                print(f"  ...{context}...")

if __name__ == "__main__":
    deep_search("data/templates/template.pptx")
