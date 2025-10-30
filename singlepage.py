"""
Fantasy Football Tier Rankings - Main Processing Module.

This module consolidates individual position ranking Excel files into a single
formatted workbook with color-coded tiers for easy reference during drafting.
"""

import logging
from typing import List, Optional

from openpyxl import load_workbook, Workbook
from openpyxl.styles import PatternFill
from openpyxl.worksheet.worksheet import Worksheet

from config import (
    POSITIONS,
    POSITION_COLUMNS,
    SOURCE_COLUMNS,
    COLUMN_HEADERS,
    NUM_COLUMNS,
    COLOR_EVEN_TIER,
    COLOR_ODD_TIER,
    get_output_path,
    get_xlsx_path,
    validate_position,
)
from csvtoxlsx import csv_to_excel

# Configure logging
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(name)s - %(levelname)s - %(message)s'
)
logger = logging.getLogger(__name__)


def get_position_columns(position: str) -> Optional[List[str]]:
    """
    Get the column letters for a given position.

    Args:
        position: The position code (QB, RB, WR, TE)

    Returns:
        List of column letters, or None if position is invalid
    """
    return POSITION_COLUMNS.get(position)


def add_column_headers(worksheet: Worksheet, position: str) -> None:
    """
    Add column headers to the worksheet for a given position.

    Args:
        worksheet: The openpyxl worksheet to modify
        position: The position code (QB, RB, WR, TE)
    """
    columns = get_position_columns(position)
    if not columns:
        logger.warning(f"Invalid position '{position}' - skipping headers")
        return

    for col_index in range(NUM_COLUMNS):
        cell = columns[col_index] + "1"
        worksheet[cell] = COLUMN_HEADERS[col_index]

    logger.debug(f"Added headers for {position}")


def copy_position_data(position: str) -> None:
    """
    Copy data from a position-specific Excel file to the consolidated workbook.

    This function:
    1. Creates or loads the consolidated workbook
    2. Adds headers for the position
    3. Copies all player data from the source file
    4. Saves the consolidated workbook

    Args:
        position: The position code (QB, RB, WR, TE)

    Raises:
        ValueError: If the position is invalid
        FileNotFoundError: If source files cannot be found or created
    """
    if not validate_position(position):
        raise ValueError(f"Invalid position '{position}'")

    output_path = get_output_path()
    position_path = get_xlsx_path(position)

    # Load or create the consolidated workbook
    try:
        logger.info(f"Loading consolidated workbook: {output_path}")
        wb = load_workbook(str(output_path))
        ws = wb.active
    except FileNotFoundError:
        logger.info(f"Creating new consolidated workbook: {output_path}")
        wb = Workbook()
        ws = wb.active
        ws.title = "data"
        wb.save(str(output_path))

    # Add headers for this position
    add_column_headers(ws, position)

    # Load the source workbook (convert from CSV if necessary)
    try:
        logger.info(f"Loading position data from: {position_path}")
        source_wb = load_workbook(str(position_path))
    except FileNotFoundError:
        logger.info(f"Position file not found, converting from CSV: {position}")
        try:
            csv_to_excel(position)
            source_wb = load_workbook(str(position_path))
        except Exception as e:
            logger.error(f"Failed to convert CSV for {position}: {e}")
            raise

    source_ws = source_wb.active
    dest_columns = get_position_columns(position)

    # Copy data from source to destination
    logger.info(f"Copying {position} data to consolidated workbook")
    for row in range(2, source_ws.max_row + 1):
        for col_index in range(NUM_COLUMNS):
            dest_cell = dest_columns[col_index] + str(row)
            source_cell = SOURCE_COLUMNS[col_index] + str(row)
            ws[dest_cell] = source_ws[source_cell].value

    # Save the consolidated workbook
    wb.save(str(output_path))
    logger.info(f"Successfully copied {position} data")


def apply_tier_formatting(position: str) -> None:
    """
    Apply alternating row colors based on tier values.

    Rows with even tier numbers get one color, odd tiers get another.
    This makes it easier to visually distinguish tiers during drafting.

    Args:
        position: The position code (QB, RB, WR, TE)

    Raises:
        ValueError: If the position is invalid
        FileNotFoundError: If required files don't exist
    """
    if not validate_position(position):
        raise ValueError(f"Invalid position '{position}'")

    output_path = get_output_path()
    position_path = get_xlsx_path(position)

    # Load workbooks
    try:
        wb = load_workbook(str(output_path))
        ws = wb.active

        source_wb = load_workbook(str(position_path))
        source_ws = source_wb.active
    except FileNotFoundError as e:
        logger.error(f"Failed to load workbook: {e}")
        raise

    dest_columns = get_position_columns(position)
    tier_column = dest_columns[2]  # Tier is the 3rd column (index 2)

    # Apply formatting based on tier values
    logger.info(f"Applying tier formatting for {position}")
    for row in range(2, source_ws.max_row + 1):
        tier_value = ws[tier_column + str(row)].value

        # Skip rows with no tier value
        if tier_value is None:
            continue

        # Determine color based on even/odd tier
        try:
            color = COLOR_EVEN_TIER if int(tier_value) % 2 == 0 else COLOR_ODD_TIER
        except (ValueError, TypeError):
            logger.warning(f"Invalid tier value at row {row}: {tier_value}")
            continue

        # Apply color to all columns for this position
        fill = PatternFill(fill_type="solid", fgColor=color)
        for col_index in range(NUM_COLUMNS):
            cell = dest_columns[col_index] + str(row)
            ws[cell].fill = fill

    # Save the formatted workbook
    wb.save(str(output_path))
    logger.info(f"Successfully applied formatting for {position}")


def main() -> None:
    """
    Main entry point for the Fantasy Football Tier Rankings processor.

    This function:
    1. Copies data for all positions to the consolidated workbook
    2. Applies tier-based formatting to all positions
    """
    logger.info("Starting Fantasy Football Tier Rankings processing")

    # Copy data for all positions
    for position in POSITIONS:
        try:
            logger.info(f"Processing {position}...")
            copy_position_data(position)
        except Exception as e:
            logger.error(f"Failed to process {position}: {e}")
            raise

    # Apply formatting for all positions
    for position in POSITIONS:
        try:
            apply_tier_formatting(position)
        except Exception as e:
            logger.error(f"Failed to format {position}: {e}")
            raise

    logger.info("Processing complete!")
    logger.info(f"Output saved to: {get_output_path()}")


if __name__ == "__main__":
    main()
