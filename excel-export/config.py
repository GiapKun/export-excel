from pydantic_settings import BaseSettings


class Settings(BaseSettings):
    # Font settings
    font_name: str = "Times New Roman"
    title_font_size: int = 16
    header_font_size: int = 11
    data_font_size: int = 10

    # Color settings
    title_bg_color: str = "#366092"
    header_bg_color: str = "#4472C4"

    # Default settings
    default_sheet_name: str = "Sheet1"
    default_row_height: int = 25
    default_null_display: str = ""

    # Number format
    currency_format: str = '#,##0" VNĐ"'
    number_format: str = "#,##0"
    percentage_format: str = "0.00%"
    date_format: str = "dd/mm/yyyy"
    datetime_format: str = "dd/mm/yyyy hh:mm:ss"

    # Export settings
    auto_filter_enabled: bool = True
    freeze_header_enabled: bool = True


settings = Settings()
