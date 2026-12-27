Running the placeholder‑listing script

  1. Install the project dependencies (if you haven’t already)

     # From the repository root
     python -m venv .venv          # optional but recommended
     source .venv/bin/activate     # on Windows: .venv\Scripts\activate
     pip install -r requirements.txt

  2. Run the script, giving it the PowerPoint file you want to inspect

     python scripts/print_placeholders.py path/to/your/presentation.pptx
      - Replace path/to/your/presentation.pptx with the actual location of the PPTX file (e.g., data/templates/template.pptx).

  3. Result
      - The script prints each unique placeholder (the text inside {{ … }}) on its own line.
      - If no placeholders are found it prints No placeholders found.

  Example

  $ python scripts/print_placeholders.py data/templates/template.pptx
  41_comp_EGP
  total_revenue
  report_date

  That’s all you need—just point the script at any .pptx file and it will list the placeholders for you.
