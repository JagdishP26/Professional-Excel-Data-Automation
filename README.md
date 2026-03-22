# File Automation

A Python script to process Excel sheets and combine detail data.

## Usage

Run the script with the default input file:

```bash
uv run python src/main.py
```

Or specify a custom input Excel file:

```bash
uv run python src/main.py /path/to/your/file.xlsx
```

## Project Structure

- `src/`: Source code
  - `main.py`: Main script
  - `sheet_spec.py`: Sheet configuration class
- `data/`: Input data files
- `pyproject.toml`: Project configuration