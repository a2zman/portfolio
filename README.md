# Portfolio Net Worth Calculator

This is a small Python script that reads a portfolio from a CSV or Excel file, fetches current prices using `yfinance`, and writes portfolio net worth to a CSV file.

## Files
- `portfolio.csv` - sample input file with `ticker,quantity` columns
- `portfolio.py` - main script
- `requirements.txt` - required Python packages

## Usage
1. Install Python and command line developer tools if needed.
2. Create a virtual environment:

```bash
cd /Users/xzhang/Documents/projects/portfolio-manager
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
```

3. Run the script with a CSV input:

```bash
python portfolio.py --input portfolio.csv
```

4. Run the script with the mounted Excel workbook. The workbook must contain a worksheet named `Portfolio`, and that sheet must use headers `ticker` and `quantity`:

```bash
python portfolio.py --input "/Volumes/Finance/Misc/market holding.xlsx"
```

5. Results are printed to console and saved to a CSV file named like `portfolio_results_YYYYMMDD_HHMMSS.csv`.

## Building a Standalone Executable

To create a standalone macOS executable with PyInstaller:

```bash
cd /Users/xzhang/Documents/projects/portfolio-manager
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt pyinstaller
python3 -m PyInstaller --onefile portfolio.py
```

After the build completes, the executable will be available at:

```bash
dist/portfolio
```

## Running the Executable

Run the bundled executable with the same options as the Python script:

```bash
./dist/portfolio --input portfolio.csv
```

Or specify a custom output file:

```bash
./dist/portfolio --input portfolio.csv --output portfolio_results.csv
```

If the executable is copied to another machine, make sure it is executable:

```bash
chmod +x /path/to/portfolio
```
