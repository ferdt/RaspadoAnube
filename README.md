# Rally Data Scraper

Extracts classification and timing data from the Anube rally timing website and generates detailed Excel reports.

## Features

- **Automated Scraping**: Fetches data from Anube rally pages.
- **Comprehensive Data**:
  - General Classification
  - Detailed timing for all stages (T01, T02, etc.)
  - Transposed "ControlesTotales" sheet for specific car numbers (Dorsales)
- **Smart Formatting**:
  - Automatically handles duplicate column headers in timing tables.
  - Filters out metadata columns (Driver, Vehicle, etc.) to keep the data clean.

## Prerequisites

- Python 3.12 or higher
- Internet connection

## Installation

1. Clone or download this repository.
2. Install the required Python packages:

   ```bash
   pip install -r requirements.txt
   ```

## Configuration

Edit the `input.txt` file to specify the target rally and the car numbers you want to track:

```text
RallyURL: https://times.anube.es/rallies/classic/index/<RALLY_ID>
Dorsales: 1, 7, 15
```

- **RallyURL**: Full URL to the rally index page.
- **Dorsales**: Comma-separated list of car numbers.

## Usage

### Option 1: Double-click (Windows)

Simply double-click the `run_scraper.bat` file.

### Option 2: Command Line

Run the script using Python:

```bash
python rally_scraper.py input.txt
```

## Output

The script generates an Excel file named `rally_<ID>_output.xlsx` containing:
1. **Clasificación General**: Overall standings.
2. **Stage Sheets (T01, T02...)**: Full timing data for each stage.
3. **ControlesTotales**: A special sheet where:
   - Rows = Control points from all stages.
   - Columns = Selected Dorsales.
   - Values = Timing/Penalty data for that control.
