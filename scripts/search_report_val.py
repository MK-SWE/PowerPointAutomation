import zipfile
import re

def search_value_in_report(path, val):
    with zipfile.ZipFile(path, 'r') as z:
        for name in z.namelist():
            if 'ppt/charts/chart' in name and name.endswith('.xml'):
                content = z.read(name).decode('utf-8', errors='ignore')
                if val in content:
                    print(f"Found {val} in {name}")
                else:
                    # check for float variant
                    if f"{float(val.replace(',',''))}" in content:
                        print(f"Found float {val} in {name}")

if __name__ == "__main__":
    search_value_in_report("data/output/report.pptx", "13,237,809,904")
