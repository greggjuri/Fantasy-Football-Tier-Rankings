"""
CSV to Excel conversion utilities.

This module provides functions to convert position ranking CSV files
to Excel format for further processing.
"""

import logging
from pathlib import Path
from typing import Optional

import pandas as pd

from config import get_csv_path, get_xlsx_path, validate_position

# Configure logging
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(name)s - %(levelname)s - %(message)s'
)
logger = logging.getLogger(__name__)


def csv_to_excel(position: str) -> Optional[Path]:
    """
    Convert a CSV file for a given position to Excel format.

    Args:
        position: The position code (QB, RB, WR, TE)

    Returns:
        Path to the created Excel file if successful, None otherwise

    Raises:
        ValueError: If the position is invalid
        FileNotFoundError: If the source CSV file doesn't exist
        Exception: For other errors during conversion
    """
    # Validate position
    if not validate_position(position):
        raise ValueError(
            f"Invalid position '{position}'. Must be one of: QB, RB, WR, TE"
        )

    csv_path = get_csv_path(position)
    xlsx_path = get_xlsx_path(position)

    # Check if source file exists
    if not csv_path.exists():
        logger.error(f"CSV file not found: {csv_path}")
        raise FileNotFoundError(f"CSV file not found: {csv_path}")

    try:
        logger.info(f"Converting {csv_path} to {xlsx_path}")

        # Read CSV file
        df = pd.read_csv(csv_path)

        # Write to Excel
        df.to_excel(xlsx_path, index=False, header=True)

        logger.info(f"Successfully created {xlsx_path}")
        return xlsx_path

    except pd.errors.EmptyDataError:
        logger.error(f"CSV file is empty: {csv_path}")
        raise
    except Exception as e:
        logger.error(f"Error converting {csv_path} to Excel: {e}")
        raise
