from datetime import date, datetime
from typing import Any, Dict, List, Tuple

import pandas as pd
import xlsxwriter
from pydantic import BaseModel

from .config import settings
from .value import FieldConfig, NullStrategy


class ExcelExporter:
    """
    Class to export data to Excel files with beautiful formatting
    """

    def __init__(self):
        self.workbook = None
        self.worksheet = None
        self.current_row = 1
        self.formats = {}

    def create_workbook(self, sheet_name: str = None) -> "ExcelExporter":
        """
        Create a new workbook
        
        Args:
            sheet_name: Sheet name (default: "Sheet1")
        """
        if sheet_name is None:
            sheet_name = settings.default_sheet_name

        self.workbook = xlsxwriter.Workbook(None, {"remove_timezone": True})
        self.worksheet = self.workbook.add_worksheet(sheet_name)
        self.current_row = 1
        self._setup_formats()
        return self

    def _setup_formats(self):
        """Setup formats for workbook"""
        self.formats = {
            "title": self.workbook.add_format({
                "font_name": settings.font_name,
                "font_size": settings.title_font_size,
                "bold": True,
                "font_color": "white",
                "bg_color": settings.title_bg_color,
                "align": "center",
                "valign": "vcenter",
                "border": 1,
            }),
            "header": self.workbook.add_format({
                "font_name": settings.font_name,
                "font_size": settings.header_font_size,
                "bold": True,
                "font_color": "white",
                "bg_color": settings.header_bg_color,
                "align": "center",
                "valign": "vcenter",
                "border": 1,
                "text_wrap": True,
            }),
            "data": self.workbook.add_format({
                "font_name": settings.font_name,
                "font_size": settings.data_font_size,
                "align": "left",
                "valign": "vcenter",
                "border": 1
            }),
            "data_center": self.workbook.add_format({
                "font_name": settings.font_name,
                "font_size": settings.data_font_size,
                "align": "center",
                "valign": "vcenter",
                "border": 1
            }),
            "number": self.workbook.add_format({
                "font_name": settings.font_name,
                "font_size": settings.data_font_size,
                "align": "right",
                "valign": "vcenter",
                "border": 1,
                "num_format": settings.number_format
            }),
            "currency": self.workbook.add_format({
                "font_name": settings.font_name,
                "font_size": settings.data_font_size,
                "align": "right",
                "valign": "vcenter",
                "border": 1,
                "num_format": settings.currency_format
            }),
            "percentage": self.workbook.add_format({
                "font_name": settings.font_name,
                "font_size": settings.data_font_size,
                "align": "center",
                "valign": "vcenter",
                "border": 1,
                "num_format": settings.percentage_format
            }),
            "date": self.workbook.add_format({
                "font_name": settings.font_name,
                "font_size": settings.data_font_size,
                "align": "center",
                "valign": "vcenter",
                "border": 1,
                "num_format": settings.date_format
            }),
            "datetime": self.workbook.add_format({
                "font_name": settings.font_name,
                "font_size": settings.data_font_size,
                "align": "center",
                "valign": "vcenter",
                "border": 1,
                "num_format": settings.datetime_format
            }),
        }

    def _get_nested_value(self, obj: Any, path: str) -> Any:
        """
        Get value from nested object/dict using dot notation
        Example: "property.butler.fullname"
        """
        keys = path.split(".")
        value = obj

        try:
            for key in keys:
                if value is None:
                    return None

                if isinstance(value, BaseModel):
                    value = getattr(value, key, None)
                elif isinstance(value, dict):
                    value = value.get(key)
                elif isinstance(value, list):
                    if key.isdigit():
                        idx = int(key)
                        value = value[idx] if idx < len(value) else None
                    else:
                        value = getattr(value[0], key, None) if value else None
                else:
                    value = getattr(value, key, None)

            return value
        except Exception:
            return None

    def _handle_null_value(self, value: Any, strategy: NullStrategy, format_type: str) -> Any:
        """Handle null value based on strategy"""
        if value is not None:
            return value

        if strategy == NullStrategy.EMPTY_STRING:
            return settings.default_null_display
        elif strategy == NullStrategy.DASH:
            return "-"
        elif strategy == NullStrategy.NA:
            return "N/A"
        elif strategy == NullStrategy.ZERO:
            return 0 if format_type in ["number", "currency"] else settings.default_null_display
        elif strategy == NullStrategy.SKIP_ROW:
            return None

        return settings.default_null_display

    def _transform_value(self, value: Any, config: FieldConfig) -> Any:
        """Transform value according to config"""
        value = self._handle_null_value(
            value=value,
            strategy=config.null_strategy,
            format_type=config.format_type
        )

        if value is None and config.null_strategy == NullStrategy.SKIP_ROW:
            return None

        if config.transform:
            try:
                value = config.transform(value)
            except Exception:
                pass

        if isinstance(value, (datetime, date)):
            if config.format_type in ["date", "datetime"]:
                return value
            else:
                if isinstance(value, datetime):
                    return value.strftime("%d/%m/%Y %H:%M:%S")
                else:
                    return value.strftime("%d/%m/%Y")

        if hasattr(value, "value"):
            return value.value

        return value

    def _prepare_data_from_objects(
        self, objects: List[Any], field_configs: List[FieldConfig]
    ) -> Tuple[pd.DataFrame, Dict[str, str], Dict[str, int]]:
        """Prepare DataFrame from objects and field configs"""
        rows = []

        for obj in objects:
            row_data = {}
            skip_row = False

            for config in field_configs:
                raw_value = self._get_nested_value(obj, config.source_path)
                value = self._transform_value(raw_value, config)

                if value is None and config.null_strategy == NullStrategy.SKIP_ROW:
                    skip_row = True
                    break

                row_data[config.header_name] = value

            if not skip_row:
                rows.append(row_data)

        columns = [config.header_name for config in field_configs]
        df = pd.DataFrame(rows, columns=columns)

        column_styles = {config.header_name: config.format_type for config in field_configs}
        column_widths = {
            config.header_name: config.width
            for config in field_configs
            if config.width is not None
        }

        return df, column_styles, column_widths

    def add_title(
        self, title: str, merge_columns: int = 20, row_height: int = None
    ) -> "ExcelExporter":
        """
        Add title to sheet
        
        Args:
            title: Title content
            merge_columns: Number of columns to merge (default: 20)
            row_height: Row height (default: 25)
        """
        if merge_columns < 1:
            merge_columns = 1

        if row_height is None:
            row_height = settings.default_row_height

        if merge_columns > 1:
            self.worksheet.merge_range(
                self.current_row - 1, 0,
                self.current_row - 1, merge_columns - 1,
                title, self.formats["title"]
            )
        else:
            self.worksheet.write(
                self.current_row - 1, 0, title, self.formats["title"]
            )

        self.worksheet.set_row(self.current_row - 1, row_height)
        self.current_row += 2
        return self

    def add_info_section(self, info_data: Dict[str, Any]) -> "ExcelExporter":
        """
        Add information section
        
        Args:
            info_data: Dictionary containing key-value pairs
        """
        label_format = self.workbook.add_format({
            "font_name": settings.font_name,
            "font_size": settings.data_font_size,
            "bold": True,
            "align": "left",
            "valign": "vcenter",
        })

        for key, value in info_data.items():
            self.worksheet.write(self.current_row - 1, 0, f"{key}:", label_format)

            if isinstance(value, (int, float)):
                format_to_use = self.formats["number"]
            elif isinstance(value, datetime):
                format_to_use = self.formats["datetime"]
            elif isinstance(value, date):
                format_to_use = self.formats["date"]
            else:
                format_to_use = self.formats["data"]

            self.worksheet.write(self.current_row - 1, 1, value, format_to_use)
            self.current_row += 1

        self.current_row += 1
        return self

    def add_structured_data(
        self,
        objects: List[Any],
        field_configs: List[FieldConfig],
        auto_filter: bool = None,
        freeze_header: bool = None
    ) -> "ExcelExporter":
        """
        Add structured data from list of objects
        
        Args:
            objects: List of objects or dictionaries
            field_configs: List of FieldConfig to map fields
            auto_filter: Enable auto filter (default: True)
            freeze_header: Freeze header row (default: True)
        """
        if not objects:
            return self

        if auto_filter is None:
            auto_filter = settings.auto_filter_enabled
        if freeze_header is None:
            freeze_header = settings.freeze_header_enabled

        df, column_styles, column_widths = self._prepare_data_from_objects(
            objects=objects, field_configs=field_configs
        )

        return self.add_dataframe(
            df=df,
            column_styles=column_styles,
            column_widths=column_widths,
            auto_filter=auto_filter,
            freeze_header=freeze_header
        )

    def add_dataframe(
        self,
        df: pd.DataFrame,
        column_styles: Dict[str, str] = None,
        column_widths: Dict[str, int] = None,
        auto_filter: bool = None,
        freeze_header: bool = None
    ) -> "ExcelExporter":
        """
        Add DataFrame to sheet
        
        Args:
            df: Pandas DataFrame
            column_styles: Dictionary mapping column names to format types
            column_widths: Dictionary mapping column names to widths
            auto_filter: Enable auto filter
            freeze_header: Freeze header row
        """
        if df.empty:
            return self

        if auto_filter is None:
            auto_filter = settings.auto_filter_enabled
        if freeze_header is None:
            freeze_header = settings.freeze_header_enabled

        start_row = self.current_row - 1

        # Write headers
        for col_idx, column in enumerate(df.columns):
            self.worksheet.write(start_row, col_idx, column, self.formats["header"])

        # Write data
        for row_idx, row in df.iterrows():
            excel_row = start_row + (row_idx - df.index[0]) + 1
            for col_idx, (col_name, value) in enumerate(row.items()):
                format_name = "data"
                if column_styles and col_name in column_styles:
                    format_name = column_styles[col_name]
                elif pd.api.types.is_numeric_dtype(df[col_name]):
                    format_name = "number"
                elif pd.api.types.is_datetime64_any_dtype(df[col_name]):
                    format_name = "datetime"

                if pd.isna(value):
                    value = settings.default_null_display

                format_to_use = self.formats.get(format_name, self.formats["data"])
                self.worksheet.write(excel_row, col_idx, value, format_to_use)

        self._set_column_widths(df, column_widths)

        if auto_filter:
            end_row = start_row + len(df)
            end_col = len(df.columns) - 1
            self.worksheet.autofilter(start_row, 0, end_row, end_col)

        if freeze_header:
            self.worksheet.freeze_panes(start_row + 1, 0)

        self.current_row = start_row + len(df) + 3
        return self

    def _set_column_widths(
        self, df: pd.DataFrame, custom_widths: Dict[str, int] = None
    ):
        """Auto set column widths"""
        for col_idx, column in enumerate(df.columns):
            if custom_widths and column in custom_widths:
                width = custom_widths[column]
            else:
                max_length = len(str(column))

                total_rows = len(df)
                if total_rows > 0:
                    if total_rows <= 100:
                        sample_data = df[column].astype(str)
                    else:
                        sample_data = df[column].sample(n=100, random_state=42).astype(str)

                    if not sample_data.empty:
                        sample_max = sample_data.str.len().max()
                        max_length = max(max_length, sample_max)

                width = min(max(max_length + 2, 8), 50)

            self.worksheet.set_column(col_idx, col_idx, width)

    def create_new_sheet(self, sheet_name: str) -> "ExcelExporter":
        """
        Create new sheet in current workbook
        
        Args:
            sheet_name: New sheet name
        """
        self.worksheet = self.workbook.add_worksheet(sheet_name)
        self.current_row = 1
        return self

    def save(self, filename: str) -> None:
        """
        Save workbook to file
        
        Args:
            filename: File name (auto add .xlsx if not present)
        """
        if not filename.endswith(".xlsx"):
            filename += ".xlsx"

        self.workbook.filename = filename
        self.workbook.close()
        print(f"✓ Exported file: {filename}")


# Export main classes and enums
__all__ = ["ExcelExporter", "FieldConfig", "NullStrategy"]