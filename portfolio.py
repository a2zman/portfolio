"""Portfolio manager: Calculate net worth from ticker holdings."""
import argparse
import datetime
import io
import logging
import time
from pathlib import Path
from typing import Union

import pandas as pd
import yfinance as yf
import openpyxl

logger = logging.getLogger(__name__)


def load_portfolio(source: Union[str, Path]) -> pd.DataFrame:
    """Load portfolio from CSV or Excel file.
    
    Args:
        source: Path to portfolio CSV or Excel file (.csv, .xlsx, .xls)
        
    Returns:
        Normalized DataFrame with 'ticker' and 'quantity' columns
        
    Raises:
        FileNotFoundError: If file does not exist
        ValueError: If file format is unsupported or data is invalid
    """
    source_path = str(source)
    source_lower = source_path.lower()

    if source_lower.endswith((".xlsx", ".xls")):
        df = load_portfolio_excel(source_path)
    elif source_lower.endswith(".csv"):
        df = load_portfolio_csv(Path(source_path))
    else:
        raise ValueError(
            "Unsupported input format. Provide a local CSV path or a local Excel file path (.xlsx/.xls)."
        )

    return normalize_portfolio_df(df)


def load_portfolio_csv(csv_path: Path) -> pd.DataFrame:
    """Load portfolio from CSV file.
    
    Expected columns: ticker (str), quantity (float)
    """
    if not csv_path.exists():
        raise FileNotFoundError(f"Portfolio file not found: {csv_path}")

    return pd.read_csv(csv_path, dtype={"ticker": str, "quantity": float})


def load_portfolio_excel(source: Union[str, Path]) -> pd.DataFrame:
    """Load portfolio from Excel file.
    
    Expected worksheet: 'Portfolio'
    Expected columns: ticker (str), quantity (float)
    """
    local_path = Path(source)
    if not local_path.exists():
        raise FileNotFoundError(f"Excel file not found: {local_path}")

    workbook_bytes = local_path.read_bytes()
    return load_portfolio_excel_bytes(workbook_bytes)


def load_portfolio_excel_bytes(workbook_bytes: bytes) -> pd.DataFrame:
    """Load portfolio from Excel workbook bytes.
    
    Ensures proper resource cleanup via finally block.
    """
    workbook_bytes_io = io.BytesIO(workbook_bytes)
    workbook = openpyxl.load_workbook(workbook_bytes_io, data_only=True)
    try:
        if "Portfolio" not in workbook.sheetnames:
            raise ValueError("Excel workbook must contain a worksheet named 'Portfolio'.")
        sheet = workbook["Portfolio"]
        return dataframe_from_excel_sheet(sheet)
    finally:
        workbook.close()
        workbook_bytes_io.close()


def dataframe_from_excel_sheet(sheet: openpyxl.worksheet.worksheet.Worksheet) -> pd.DataFrame:
    """Convert Excel sheet to DataFrame."""
    rows = list(sheet.iter_rows(values_only=True))
    if not rows:
        raise ValueError("The Excel sheet is empty.")

    headers = [str(value).strip() if value is not None else "" for value in rows[0]]
    return pd.DataFrame(rows[1:], columns=headers)


def normalize_portfolio_df(df: pd.DataFrame) -> pd.DataFrame:
    """Normalize and validate portfolio DataFrame.
    
    - Standardizes column names to lowercase
    - Converts tickers to uppercase
    - Validates quantities are numeric and non-negative
    - Removes empty rows
    """
    df = df.rename(columns={c: str(c).strip().lower() for c in df.columns})
    if "ticker" not in df.columns or "quantity" not in df.columns:
        raise ValueError("Portfolio data must contain 'ticker' and 'quantity' columns.")

    df = df[["ticker", "quantity"]].copy()
    df["ticker"] = df["ticker"].astype(str).str.strip().str.upper()
    
    # Remove empty tickers first
    df = df[df["ticker"].astype(str).str.strip() != ""]
    
    # Convert quantity to numeric - coerce invalid values to NaN
    df["quantity"] = pd.to_numeric(df["quantity"], errors="coerce")
    
    # Check for values that failed to convert
    if df["quantity"].isna().any():
        raise ValueError("Quantity column contains non-numeric values")
    
    # Validate no negative quantities
    if (df["quantity"] < 0).any():
        raise ValueError("Negative quantities are not allowed")

    if df.empty:
        raise ValueError("Portfolio contains no valid ticker and quantity rows.")

    return df.copy()


def fetch_current_price(ticker: str, max_retries: int = 3) -> float:
    """Fetch current price for a ticker with retry logic.
    
    Tries multiple data sources in order:
    1. Historical close price (5d period)
    2. Fast info last_price
    3. Regular market price
    
    Args:
        ticker: Stock ticker symbol
        max_retries: Number of retry attempts for network failures
        
    Returns:
        Latest price as float
        
    Raises:
        ValueError: If no valid price could be retrieved after retries
    """
    for attempt in range(max_retries):
        try:
            ticker_obj = yf.Ticker(ticker)
            hist = ticker_obj.history(period="5d", actions=False)
            if not hist.empty and "Close" in hist.columns:
                close_price = hist["Close"].dropna()
                if not close_price.empty:
                    return float(close_price.iloc[-1])

            info = ticker_obj.fast_info
            if info and info.get("last_price") is not None:
                return float(info["last_price"])

            market_price = ticker_obj.info.get("regularMarketPrice") if hasattr(ticker_obj, "info") else None
            if market_price is not None:
                return float(market_price)
            
            # No data source returned a price
            raise ValueError(f"No price data available for {ticker}")
                
        except (ValueError, TypeError, KeyError) as e:
            if attempt < max_retries - 1:
                wait_time = 2 ** attempt
                logger.warning(f"Attempt {attempt + 1} failed for {ticker}, retrying in {wait_time}s: {e}")
                time.sleep(wait_time)
                continue
            logger.error(f"Failed to fetch price for {ticker} after {max_retries} attempts: {e}")
            raise ValueError(f"Unable to retrieve a valid price for ticker '{ticker}' after {max_retries} attempts") from e
        except Exception as e:
            if attempt < max_retries - 1:
                wait_time = 2 ** attempt
                logger.warning(f"Unexpected error for {ticker}, retrying in {wait_time}s: {e}")
                time.sleep(wait_time)
                continue
            logger.error(f"Unexpected error for {ticker}: {e}")
            raise


def build_output_rows(df: pd.DataFrame) -> pd.DataFrame:
    """Fetch prices and calculate net worth for each holding.
    
    Args:
        df: DataFrame with 'ticker' and 'quantity' columns
        
    Returns:
        DataFrame with added 'current_price' and 'net_worth' columns plus TOTAL row
        
    Raises:
        ValueError: If price fetching fails for any ticker
    """
    prices = []
    for ticker in df["ticker"]:
        try:
            price = fetch_current_price(ticker)
            prices.append(price)
            logger.debug(f"Fetched price for {ticker}: ${price:.2f}")
        except ValueError as e:
            logger.error(f"Price validation failed for {ticker}: {e}")
            raise
        except Exception as e:
            logger.error(f"Unexpected error fetching price for {ticker}: {e}", exc_info=True)
            raise ValueError(f"Price fetch failed for {ticker}: {e}") from e

    df = df.copy()
    df["current_price"] = prices
    df["net_worth"] = df["quantity"] * df["current_price"]

    # Sort holdings in descending order by net worth
    df = df.sort_values(by="net_worth", ascending=False).reset_index(drop=True)

    total_value = df["net_worth"].sum()
    total_row = pd.DataFrame(
        [{
            "ticker": "TOTAL",
            "quantity": 0.0,
            "current_price": 0.0,
            "net_worth": total_value,
        }]
    )

    return pd.concat([df, total_row], ignore_index=True)


def print_summary(df: pd.DataFrame) -> None:
    """Print formatted portfolio summary.
    
    Args:
        df: DataFrame with portfolio data including TOTAL row
        
    Raises:
        ValueError: If TOTAL row is missing
    """
    main_rows = df[df["ticker"] != "TOTAL"].copy()
    total_rows = df[df["ticker"] == "TOTAL"]
    
    if total_rows.empty:
        raise ValueError("TOTAL row not found in portfolio data")
    
    total_row = total_rows.iloc[0]

    print("\nPortfolio Net Worth")
    print("--------------------")
    print(main_rows.to_string(index=False, formatters={
        "quantity": "{:,.2f}".format,
        "current_price": "{:,.2f}".format,
        "net_worth": "{:,.2f}".format,
    }))
    print("--------------------")
    print(f"TOTAL NET WORTH: ${total_row['net_worth']:,.2f}\n")


def save_output_csv(df: pd.DataFrame, output_path: Path) -> None:
    """Save portfolio results to CSV file.
    
    Creates parent directories if they don't exist.
    
    Args:
        df: Portfolio DataFrame to save
        output_path: Path to output CSV file
    """
    output_path.parent.mkdir(parents=True, exist_ok=True)
    df.to_csv(output_path, index=False, float_format="%.2f")


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Calculate portfolio net worth from a CSV or Excel file of tickers and quantities.")
    parser.add_argument("--input", "-i", default="/Volumes/Finance/Misc/portfolio/market holding.xlsx",
                        help="Input portfolio CSV or Excel file (default: '/Volumes/Finance/Misc/portfolio/market holding.xlsx').")
    # Allow `-o` to be passed without a following filename (nargs='?' with a const sentinel).
    # - If `--output` is omitted -> args.output is None (do not save)
    # - If `--output` is passed with no value -> args.output == "" (use generated default filename)
    parser.add_argument("--output", "-o", nargs="?", const="", default=None,
                        help="Output CSV file path. If `-o` is provided without a filename, a default name will be used.")
    return parser.parse_args()


def main() -> None:
    """Main entry point for portfolio manager."""
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s - %(name)s - %(levelname)s - %(message)s"
    )
    
    args = parse_args()
    input_path = Path(str(args.input).replace("\\ ", " "))
    
    try:
        logger.info(f"Loading portfolio from {input_path}")
        portfolio = load_portfolio(input_path)
        logger.info(f"Successfully loaded {len(portfolio)} tickers")

        timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")

        logger.info("Fetching current prices...")
        result_df = build_output_rows(portfolio)

        if args.output is None:
            logger.info("No output file specified; results will not be saved to disk.")
        else:
            # args.output == "" means `-o` was supplied without a filename; generate default
            if args.output == "":
                output_path = Path(f"portfolio_results_{timestamp}.csv")
            else:
                output_path = Path(args.output)

            logger.info(f"Saving results to {output_path}")
            save_output_csv(result_df, output_path)
            logger.info(f"Successfully saved results to {output_path}")

        print_summary(result_df)
        
    except FileNotFoundError as e:
        logger.error(f"File not found: {e}")
        raise
    except ValueError as e:
        logger.error(f"Validation error: {e}")
        raise
    except Exception as e:
        logger.error(f"Unexpected error: {e}", exc_info=True)
        raise


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        logger.info("Interrupted by user")
        exit(1)
    except Exception as e:
        logger.error(f"Fatal error: {e}")
        exit(1)
