# Excel Export Library

A simple Python library to export data to Excel (.xlsx) files with clean and flexible formatting.

## Installation

```bash
pip install pandas xlsxwriter pydantic pydantic-settings
```

## Features

- ✅ Export lists of objects/dictionaries to Excel
- ✅ Export pandas DataFrame to Excel
- ✅ Support nested fields (dot notation: user.profile.name)
- ✅ Auto formatting: currency, number, percentage, date, datetime
- ✅ Flexible handling of null values (empty, dash, N/A, zero, skip row)
- ✅ Add title and info section
- ✅ Auto filter and freeze header row
- ✅ Automatically adjust column widths
- ✅ Support data transformation with custom functions

## Basic Usage

### 1. Export list of objects

```python
from excel_export import ExcelExporter, FieldConfig

# Sample data
users = [
    {"id": 1, "name": "John Doe", "age": 25, "salary": 15000000},
    {"id": 2, "name": "Jane Smith", "age": 30, "salary": 20000000},
]

# Configure columns
fields = [
    FieldConfig(source_path="id", header_name="ID", format_type="number", width=10),
    FieldConfig(source_path="name", header_name="Full Name", width=30),
    FieldConfig(source_path="age", header_name="Age", format_type="number", width=10),
    FieldConfig(source_path="salary", header_name="Salary", format_type="currency", width=20),
]

# Export
exporter = ExcelExporter()
exporter.create_workbook()
exporter.add_title("EMPLOYEE LIST", merge_columns=4)
exporter.add_structured_data(users, fields)
exporter.save("employees.xlsx")

```

### 2. Export with nested fields

```python
data = [
    {
        "id": 1,
        "user": {
            "name": "John Doe",
            "profile": {
                "address": "New York"
            }
        }
    }
]

fields = [
    FieldConfig(source_path="id", header_name="ID"),
    FieldConfig(source_path="user.name", header_name="Name"),
    FieldConfig(source_path="user.profile.address", header_name="Address"),
]

exporter = ExcelExporter()
exporter.create_workbook()
exporter.add_structured_data(data, fields)
exporter.save("output.xlsx")
```

### 3. Export DataFrame

```python
import pandas as pd

df = pd.DataFrame({
    "Name": ["A", "B", "C"],
    "Score": [8.5, 9.0, 7.5]
})

exporter = ExcelExporter()
exporter.create_workbook()
exporter.add_dataframe(
    df,
    column_styles={"Score": "number"}
)
exporter.save("dataframe.xlsx")
```

### 4. Add info section

```python
from datetime import datetime

exporter = ExcelExporter()
exporter.create_workbook()
exporter.add_info_section({
    "Exported by": "John Doe",
    "Export Date": datetime.now(),
    "Total Records": 100
})
exporter.add_structured_data(data, fields)
exporter.save("report.xlsx")
```

### 5. Transform data

```python
def format_phone(phone):
    """Format phone number"""
    if phone:
        return f"0{phone}"
    return ""

fields = [
    FieldConfig(
        source_path="phone",
        header_name="Phone",
        transform=format_phone
    ),
]

```

### 6. Handle null values

```python
from excel_export import NullStrategy

fields = [
    # Display empty
    FieldConfig(source_path="name", header_name="Name",
                null_strategy=NullStrategy.EMPTY_STRING),

    # Display "-"
    FieldConfig(source_path="address", header_name="Address",
                null_strategy=NullStrategy.DASH),

    # Display "N/A"
    FieldConfig(source_path="email", header_name="Email",
                null_strategy=NullStrategy.NA),

    # Display 0 (for numbers)
    FieldConfig(source_path="salary", header_name="Salary",
                format_type="currency",
                null_strategy=NullStrategy.ZERO),

    # Skip rows with null value
    FieldConfig(source_path="code", header_name="Code",
                null_strategy=NullStrategy.SKIP_ROW),
]

```

### 7. Create multiple sheets

```python
exporter = ExcelExporter()
exporter.create_workbook()

# Sheet 1
exporter.add_title("EMPLOYEES", merge_columns=3)
exporter.add_structured_data(employees, employee_fields)

# Sheet 2
exporter.create_new_sheet("Departments")
exporter.add_title("DEPARTMENTS", merge_columns=2)
exporter.add_structured_data(departments, dept_fields)

exporter.save("company.xlsx")

```

## Configuration

Customize in `config.py`:

```python
class Settings(BaseSettings):
    # Font
    font_name: str = "Times New Roman"
    title_font_size: int = 16
    header_font_size: int = 11
    data_font_size: int = 10

    # Colors
    title_bg_color: str = "#366092"
    header_bg_color: str = "#4472C4"

    # Format
    currency_format: str = '#,##0" VND"'
    number_format: str = "#,##0"
    percentage_format: str = "0.00%"
    date_format: str = "dd/mm/yyyy"

```

## Format Types

- `data`: Left-aligned text (default)
- `data_center`: Center-aligned text
- `number`: Number with thousand separators
- `currency`: Currency (VND)
- `percentage`: Percentage
- `date`: Date (dd/mm/yyyy)
- `datetime`: Date & Time (dd/mm/yyyy hh:mm:ss)

## License

MIT
