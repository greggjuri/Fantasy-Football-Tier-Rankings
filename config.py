"""
Configuration file for Fantasy Football Tier Rankings.

This module centralizes all configuration values, making the application
easier to maintain and customize.
"""

import os
from pathlib import Path

# ============================================================================
# PATH CONFIGURATION
# ============================================================================

# Base directory for data files (defaults to current directory if not set)
DATA_DIR = os.getenv("FANTASY_FOOTBALL_DATA_DIR", ".")

# Input/Output file patterns
CSV_FILENAME_PATTERN = "UDK - Position Rankings - {position}.csv"
XLSX_FILENAME_PATTERN = "UDK - Position Rankings - {position}.xlsx"
OUTPUT_FILENAME = "All in one.xlsx"

# ============================================================================
# POSITION CONFIGURATION
# ============================================================================

# Valid fantasy football positions
POSITIONS = ["QB", "RB", "WR", "TE"]

# Column mappings for each position in the output workbook
POSITION_COLUMNS = {
    "QB": ["A", "B", "C", "D", "E"],
    "RB": ["G", "H", "I", "J", "K"],
    "WR": ["M", "N", "O", "P", "Q"],
    "TE": ["S", "T", "U", "V", "W"],
}

# Source columns from input files (maps to output columns)
SOURCE_COLUMNS = ["A", "B", "I", "C", "H"]

# Column headers
COLUMN_HEADERS = ["Name", "Team", "Tier", "Bye", "ADP"]

# Number of columns per position
NUM_COLUMNS = 5

# ============================================================================
# FORMATTING CONFIGURATION
# ============================================================================

# Colors for alternating tier rows (even/odd)
COLOR_EVEN_TIER = "C6E0B4"  # Light green
COLOR_ODD_TIER = "D9E1F2"   # Light blue

# ============================================================================
# HELPER FUNCTIONS
# ============================================================================

def get_csv_path(position: str) -> Path:
    """
    Get the full path to a CSV file for a given position.

    Args:
        position: The position code (QB, RB, WR, TE)

    Returns:
        Path object for the CSV file
    """
    filename = CSV_FILENAME_PATTERN.format(position=position)
    return Path(DATA_DIR) / filename


def get_xlsx_path(position: str) -> Path:
    """
    Get the full path to an XLSX file for a given position.

    Args:
        position: The position code (QB, RB, WR, TE)

    Returns:
        Path object for the XLSX file
    """
    filename = XLSX_FILENAME_PATTERN.format(position=position)
    return Path(DATA_DIR) / filename


def get_output_path() -> Path:
    """
    Get the full path to the consolidated output file.

    Returns:
        Path object for the output file
    """
    return Path(DATA_DIR) / OUTPUT_FILENAME


def validate_position(position: str) -> bool:
    """
    Validate that a position code is supported.

    Args:
        position: The position code to validate

    Returns:
        True if position is valid, False otherwise
    """
    return position in POSITIONS
