## SBB Quarter Report Tables to Excel

Extracts tables from SBB quarterly report PDFs and exports them to formatted Excel files.

```bash
pip install -r requirements.txt
```

1. Place your SBB quarterly report PDF(s) in the `inputs/` folder
2. Run the extractor:

`filename` - PDF filename without extension (`2025_q1`)

`--batch`, `-b` - Process all PDF files in the inputs folder

`--pages`, `-p` - Override pages to extract (`"1,2,5"` or `"1-10"`)

`--config`, `-c` - Path to custom config file

```bash
# Process a specific file
python src/main.py 2025_q1

# Process all PDFs in inputs folder
python src/main.py --batch

# Extract from specific pages
python src/main.py 2025_q1 --pages "10,15,20"

# Interactive mode (prompts for filename)
python src/main.py
```

3. Find the formatted Excel file(s) in the `outputs/` folder

