import zipfile
import io
import re

def search_embeddings(path):
    with zipfile.ZipFile(path, 'r') as z:
        for name in z.namelist():
            if 'ppt/embeddings' in name and (name.endswith('.xlsx') or name.endswith('.bin')):
                print(f"\n--- Embedding: {name} ---")
                try:
                    data = z.read(name)
                    # Use regex on raw binary data to find {{...}}
                    matches = re.findall(b"\{\{.*?\}\}", data)
                    if matches:
                        for m in matches:
                            print(f"  {m.decode('utf-8', errors='ignore')}")
                    else:
                        print("  No placeholders found in raw binary.")
                except Exception as e:
                    print(f"  Error: {e}")

if __name__ == "__main__":
    search_embeddings("data/templates/template.pptx")
