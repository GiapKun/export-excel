"""
Examples of using ExcelExporter
"""
from datetime import datetime
from excel_export import ExcelExporter, FieldConfig, NullStrategy


def example_basic():
    """Basic example: Export list of dictionaries"""
    
    # Sample data
    employees = [
        {
            "id": 1,
            "name": "John Doe",
            "age": 25,
            "salary": 50000,
            "join_date": datetime(2020, 1, 15)
        },
        {
            "id": 2,
            "name": "Jane Smith",
            "age": 30,
            "salary": 65000,
            "join_date": datetime(2019, 6, 20)
        },
        {
            "id": 3,
            "name": "Bob Johnson",
            "age": 28,
            "salary": 55000,
            "join_date": datetime(2021, 3, 10)
        },
    ]
    
    # Configure columns
    fields = [
        FieldConfig(source_path="id", header_name="ID", format_type="number", width=10),
        FieldConfig(source_path="name", header_name="Full Name", width=30),
        FieldConfig(source_path="age", header_name="Age", format_type="number", width=10),
        FieldConfig(source_path="salary", header_name="Salary", format_type="currency", width=20),
        FieldConfig(source_path="join_date", header_name="Join Date", format_type="date", width=15),
    ]
    
    # Export
    exporter = ExcelExporter()
    exporter.create_workbook()
    exporter.add_title("EMPLOYEE LIST", merge_columns=5)
    exporter.add_info_section({
        "Exported by": "Admin",
        "Export date": datetime.now(),
        "Total records": len(employees)
    })
    exporter.add_structured_data(employees, fields)
    exporter.save("employees.xlsx")
    print("✓ Created employees.xlsx")


def example_nested():
    """Example with nested objects"""
    
    data = [
        {
            "id": 1,
            "user": {
                "name": "John Doe",
                "email": "john@example.com",
                "profile": {
                    "address": "New York",
                    "phone": "555-0123"
                }
            },
            "department": "IT"
        },
        {
            "id": 2,
            "user": {
                "name": "Jane Smith",
                "email": "jane@example.com",
                "profile": {
                    "address": "Los Angeles",
                    "phone": "555-0456"
                }
            },
            "department": "HR"
        },
    ]
    
    fields = [
        FieldConfig(source_path="id", header_name="ID", format_type="number", width=10),
        FieldConfig(source_path="user.name", header_name="Name", width=25),
        FieldConfig(source_path="user.email", header_name="Email", width=30),
        FieldConfig(source_path="user.profile.address", header_name="Address", width=20),
        FieldConfig(source_path="user.profile.phone", header_name="Phone", width=15),
        FieldConfig(source_path="department", header_name="Department", width=15),
    ]
    
    exporter = ExcelExporter()
    exporter.create_workbook()
    exporter.add_title("USER LIST", merge_columns=6)
    exporter.add_structured_data(data, fields)
    exporter.save("users_nested.xlsx")
    print("✓ Created users_nested.xlsx")


def example_transform():
    """Example with transform functions"""
    
    def format_phone(phone):
        """Format phone number"""
        if phone:
            return f"+1-{phone}"
        return ""
    
    def upper_name(name):
        """Convert name to uppercase"""
        return name.upper() if name else ""
    
    data = [
        {"id": 1, "name": "john doe", "phone": "5550123", "score": 0.85},
        {"id": 2, "name": "jane smith", "phone": "5550456", "score": 0.92},
    ]
    
    fields = [
        FieldConfig(source_path="id", header_name="ID", format_type="number", width=10),
        FieldConfig(
            source_path="name", 
            header_name="NAME", 
            width=30,
            transform=upper_name
        ),
        FieldConfig(
            source_path="phone", 
            header_name="Phone",
            width=20,
            transform=format_phone
        ),
        FieldConfig(source_path="score", header_name="Score", format_type="percentage", width=12),
    ]
    
    exporter = ExcelExporter()
    exporter.create_workbook()
    exporter.add_title("TRANSFORMED DATA", merge_columns=4)
    exporter.add_structured_data(data, fields)
    exporter.save("transformed.xlsx")
    print("✓ Created transformed.xlsx")


def example_null_handling():
    """Example of handling null values"""
    
    data = [
        {"id": 1, "name": "John Doe", "email": "john@example.com", "phone": None, "salary": 50000},
        {"id": 2, "name": "Jane Smith", "email": None, "phone": "555-0123", "salary": None},
        {"id": 3, "name": None, "email": "bob@example.com", "phone": "555-0456", "salary": 60000},
    ]
    
    fields = [
        FieldConfig(
            source_path="id", 
            header_name="ID", 
            format_type="number", 
            width=10
        ),
        FieldConfig(
            source_path="name", 
            header_name="Name", 
            width=25,
            null_strategy=NullStrategy.DASH  # Display "-" if null
        ),
        FieldConfig(
            source_path="email", 
            header_name="Email", 
            width=30,
            null_strategy=NullStrategy.NA  # Display "N/A" if null
        ),
        FieldConfig(
            source_path="phone", 
            header_name="Phone", 
            width=15,
            null_strategy=NullStrategy.EMPTY_STRING  # Display empty if null
        ),
        FieldConfig(
            source_path="salary", 
            header_name="Salary", 
            format_type="currency",
            width=20,
            null_strategy=NullStrategy.ZERO  # Display 0 if null
        ),
    ]
    
    exporter = ExcelExporter()
    exporter.create_workbook()
    exporter.add_title("NULL VALUE HANDLING", merge_columns=5)
    exporter.add_structured_data(data, fields)
    exporter.save("null_handling.xlsx")
    print("✓ Created null_handling.xlsx")


def example_multiple_sheets():
    """Example creating multiple sheets"""
    
    employees = [
        {"id": 1, "name": "John Doe", "position": "Developer"},
        {"id": 2, "name": "Jane Smith", "position": "Designer"},
    ]
    
    departments = [
        {"id": 1, "name": "IT", "manager": "Alice Johnson"},
        {"id": 2, "name": "HR", "manager": "Bob Wilson"},
    ]
    
    employee_fields = [
        FieldConfig(source_path="id", header_name="ID", format_type="number", width=10),
        FieldConfig(source_path="name", header_name="Name", width=30),
        FieldConfig(source_path="position", header_name="Position", width=20),
    ]
    
    dept_fields = [
        FieldConfig(source_path="id", header_name="ID", format_type="number", width=10),
        FieldConfig(source_path="name", header_name="Department", width=20),
        FieldConfig(source_path="manager", header_name="Manager", width=30),
    ]
    
    exporter = ExcelExporter()
    exporter.create_workbook("Employees")
    
    # Sheet 1: Employees
    exporter.add_title("EMPLOYEE LIST", merge_columns=3)
    exporter.add_structured_data(employees, employee_fields)
    
    # Sheet 2: Departments
    exporter.create_new_sheet("Departments")
    exporter.add_title("DEPARTMENT LIST", merge_columns=3)
    exporter.add_structured_data(departments, dept_fields)
    
    exporter.save("company.xlsx")
    print("✓ Created company.xlsx with 2 sheets")


def example_dataframe():
    """Example exporting DataFrame"""
    import pandas as pd
    
    df = pd.DataFrame({
        "Name": ["John Doe", "Jane Smith", "Bob Johnson"],
        "Math": [85, 90, 75],
        "Physics": [70, 85, 90],
        "Chemistry": [80, 75, 85],
    })
    
    # Calculate average
    df["Average"] = df[["Math", "Physics", "Chemistry"]].mean(axis=1)
    
    column_styles = {
        "Math": "number",
        "Physics": "number",
        "Chemistry": "number",
        "Average": "number",
    }
    
    exporter = ExcelExporter()
    exporter.create_workbook()
    exporter.add_title("STUDENT SCORES", merge_columns=5)
    exporter.add_dataframe(df, column_styles=column_styles)
    exporter.save("scores.xlsx")
    print("✓ Created scores.xlsx")


if __name__ == "__main__":
    print("=== Running examples ===\n")
    
    example_basic()
    example_nested()
    example_transform()
    example_null_handling()
    example_multiple_sheets()
    example_dataframe()
    
    print("\n✓ All examples completed!")