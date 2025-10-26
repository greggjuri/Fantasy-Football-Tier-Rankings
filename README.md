# Fantasy Football Tier Rankings

A Python tool that converts Fantasy Footballers position ranking CSV files to a consolidated, color-coded Excel workbook for easy tier-based drafting.

## Features

- Converts CSV files to Excel format for QB, RB, WR, and TE positions
- Consolidates all positions into a single workbook
- Color-codes player tiers for easy visual reference during drafts
  - Even tiers: Light green
  - Odd tiers: Light blue
- Configurable file paths and formatting options
- Comprehensive error handling and logging
- Type-annotated code with full documentation

## Prerequisites

- Python 3.7 or higher
- Fantasy Footballers Ultimate Draft Kit CSV files (not included)

**Note:** CSV files are copyrighted property of Fantasy Footballers. You need to purchase the Ultimate Draft Kit to download them to your local machine. No copyrighted material is included in this code.

## Installation

1. Clone this repository:
```bash
git clone https://github.com/yourusername/Fantasy-Football-Tier-Rankings.git
cd Fantasy-Football-Tier-Rankings
```

2. Install required dependencies:
```bash
pip install -r requirements.txt
```

## Configuration

By default, the application looks for CSV files in the current directory. To use a different location, set the `FANTASY_FOOTBALL_DATA_DIR` environment variable:

### Linux/Mac:
```bash
export FANTASY_FOOTBALL_DATA_DIR="/path/to/your/fantasy/football/data"
```

### Windows:
```cmd
set FANTASY_FOOTBALL_DATA_DIR=C:\path\to\your\fantasy\football\data
```

### Alternative: Edit config.py directly
You can also modify the `DATA_DIR` variable in `config.py` to set a permanent default path.

## File Organization

Place your Fantasy Footballers CSV files in your data directory with the following naming convention:
- `UDK - Position Rankings - QB.csv`
- `UDK - Position Rankings - RB.csv`
- `UDK - Position Rankings - WR.csv`
- `UDK - Position Rankings - TE.csv`

## Usage

Run the main script:
```bash
python singlepage.py
```

The script will:
1. Convert all CSV files to Excel format (if not already converted)
2. Create a consolidated workbook named `All in one.xlsx`
3. Copy data for all positions into separate columns
4. Apply color-coded formatting based on tier values

### Output

The output file `All in one.xlsx` will contain:
- Columns A-E: Quarterback (QB) rankings
- Columns G-K: Running Back (RB) rankings
- Columns M-Q: Wide Receiver (WR) rankings
- Columns S-W: Tight End (TE) rankings

Each position section includes:
- Name
- Team
- Tier (color-coded)
- Bye Week
- Average Draft Position (ADP)

## Project Structure

```
Fantasy-Football-Tier-Rankings/
├── config.py           # Centralized configuration and constants
├── csvtoxlsx.py        # CSV to Excel conversion utilities
├── singlepage.py       # Main processing script
├── requirements.txt    # Python dependencies
└── README.md          # This file
```

## Customization

You can customize the following in `config.py`:
- File naming patterns
- Column layouts for each position
- Color schemes for tier formatting
- Column headers
- Data directory location

## Logging

The application provides detailed logging output showing:
- File operations (loading, creating, saving)
- Data processing steps
- Any errors or warnings encountered

## Troubleshooting

**Problem:** `FileNotFoundError` for CSV files
- **Solution:** Ensure CSV files are in the correct directory and named properly

**Problem:** `ValueError: Invalid position`
- **Solution:** Only QB, RB, WR, and TE positions are supported

**Problem:** Import errors
- **Solution:** Install dependencies with `pip install -r requirements.txt`

## License

This code is provided as-is. CSV data files are copyrighted by Fantasy Footballers and must be obtained separately through their Ultimate Draft Kit.
