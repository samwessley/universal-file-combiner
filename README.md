## Universal File Combiner (General Ledger)

This repo contains a Python script that combines multiple General Ledger Excel exports (`.xlsx`) into **one output Excel file** without parsing/retyping your data.

### What “without losing/changing data” means here

- The combiner reads cell values using `openpyxl` (not `pandas`) to avoid type coercion.
- By default it copies **displayed values** (`data_only=True`). This is important because some GL exports include formulas (e.g. `=A2`) that would become incorrect if moved into a new workbook.

### Quick start

From the repo root:

```bash
python3 combine_general_ledgers.py \
  --input-dir "Example TB Files" \
  --output "combined_general_ledger.xlsx"
```

### Web UI (ZIP upload → combined download)

Run the Streamlit app:

```bash
python3 -m pip install -r requirements.txt
streamlit run app_streamlit.py
```

Then upload a `.zip` containing your `.xlsx` GL exports and download the combined `.xlsx`.

### Google Colab (shared in Drive)

Use the notebook `Universal_GL_Combiner_Colab.ipynb`.

- Put `gl_combiner.py` (and optionally the rest of this repo) into a shared Google Drive folder.
- Open the notebook in Colab.
- Set `REPO_DIR` to the Drive folder path.
- Upload a `.zip` (or point to a `.zip` in Drive).

The notebook calls the same function as the CLI/UI (`gl_combiner.combine_to_bytes(...)`), so behavior is identical.

### Modes

- **raw-stack (default)**: Copies each input sheet’s used range as-is into one combined sheet (`Combined_Raw`), stacked top-to-bottom. This is the safest mode when formats differ a lot.
- **table-union**: Attempts to detect the header row in each file, unions the columns across files, and appends rows into one normalized table (`Combined_Table`). Missing columns are left blank.

### Multiple tabs + Excel row limits

- If an input workbook has **multiple sheets/tabs**, they are combined **left-to-right** (tab order), then the combiner moves to the next file.
- The output fills **as many rows as possible per output sheet**. If the combined data exceeds Excel’s max row limit (1,048,576), it automatically continues in a new output sheet:
  - `Combined_Raw`, `Combined_Raw_2`, `Combined_Raw_3`, …
  - `Combined_Table`, `Combined_Table_2`, `Combined_Table_3`, …

### Ordering (earliest first)

Inputs are combined in **chronological order** by default:

- First, it tries to infer the month/year from the filename (e.g. `GL_Jan-24.xlsx`).
- If that fails, it falls back to scanning the sheet for the earliest transaction date in a `Date` column.

Example:

```bash
python3 combine_general_ledgers.py \
  --input-dir "Example TB Files" \
  --output "combined_general_ledger.xlsx" \
  --mode table-union
```

### Common options

- `--sheet "General Ledger"`: pick a specific sheet name (otherwise first sheet is used)
- `--keep-formulas`: copy formulas instead of displayed values (not recommended for stacked output)
- `--include-source-sheets`: also copy each source workbook into its own sheet in the output (for auditing)


