# Directory Structure

```
excel-export-library/
│
├── excel_export/              # Main package
│   ├── __init__.py           # Export main classes
│   ├── excel_export.py       # ExcelExporter class
│   ├── config.py             # Configuration
│   └── value.py              # FieldConfig and NullStrategy
│
├── example.py                # Usage examples
├── requirements.txt          # Dependencies
├── README.md                 # Documentation
├── LICENSE                   # MIT License
└── .gitignore               # Git ignore

```

## Setup Guide

### 1. Create project folder

```bash
mkdir excel-export-library
cd excel-export-library
```

### 2. Create structure

```bash
mkdir excel_export
```

### 3. Copy files

Copy the following files into their respective folders:

**Inside `excel_export/`:**

- `__init__.py`
- `excel_export.py`
- `config.py`
- `value.py`

**In the root folder:**

- `example.py`
- `requirements.txt`
- `README.md`
- `LICENSE`
- `.gitignore`

### 4. Install dependencies

```bash
pip install -r requirements.txt
```

### 5. Run example

```bash
python example.py
```

### 6. Initialize git repository

```bash
git init
git add .
git commit -m "Initial commit"
```

### 7. Push to GitHub

```bash
# Create a new repo on GitHub, then:
git remote add origin https://github.com/YOUR_USERNAME/excel-export-library.git
git branch -M main
git push -u origin main
```

## Use in other projects

After publishing on GitHub, others can install directly:

```bash
pip install git+https://github.com/YOUR_USERNAME/excel-export-library.git
```

Or clone locally and install:

```bash
git clone https://github.com/YOUR_USERNAME/excel-export-library.git
cd excel-export-library
pip install -e .
```

## Further Development

If you want to publish to PyPI so users can `pip install excel-export-library`, you need:

1. File `setup.py` or `pyproject.toml`
2. A registered PyPI account
3. Build and upload the package

Reference: https://packaging.python.org/tutorials/packaging-projects/
