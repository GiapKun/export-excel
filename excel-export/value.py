from enum import Enum
from typing import Callable, Optional
from loguru import logger


class NullStrategy(str, Enum):
    EMPTY_STRING = "empty_string"
    DASH = "dash"
    NA = "na"
    ZERO = "zero"
    SKIP_ROW = "skip_row"


class FieldConfig:
    def __init__(
        self,
        source_path: str,
        header_name: str,
        format_type: str = "data",
        null_strategy: NullStrategy = NullStrategy.EMPTY_STRING,
        transform: Optional[Callable] = None,
        width: Optional[int] = None,
    ):
        # Validate source_path
        if not source_path or not isinstance(source_path, str):
            logger.error("source_path must be a non-empty string")
        if source_path.strip() == "":
            logger.error("source_path must not be blank")

        # Validate header_name
        if not header_name or not isinstance(header_name, str):
            logger.error("header_name must be a non-empty string")

        # Validate format_type
        valid_formats = ["data", "data_center", "number", "currency", "percentage", "date", "datetime"]
        if format_type not in valid_formats:
            logger.error(f"Invalid format_type: {format_type}")

        # Validate width
        if width is not None:
            if not isinstance(width, int) or width < 1:
                logger.error("width must be a positive integer (>= 1)")
            if width > 255:
                logger.error("width must not exceed 255 (Excel limit)")

        # Validate transform
        if transform is not None and not callable(transform):
            logger.error("transform must be a function")

        self.source_path = source_path.strip()
        self.header_name = header_name.strip()
        self.format_type = format_type
        self.null_strategy = null_strategy
        self.transform = transform
        self.width = width
