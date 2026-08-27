import requests
import pandas as pd
from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import ColorScaleRule

URL = "https://en.wikipedia.org/wiki/List_of_countries_by_intentional_homicide_rate"
OUTPUT_CSV = "crime_rate_by_country.csv"
OUTPUT_XLSX = "crime_rate_by_country.xlsx"

HEADERS = {
    # Identify the scraper honestly, per Wikipedia's User-Agent policy
    "User-Agent": "CrimeRateScraperBot/1.0 (educational project; contact: your_email@example.com)"
}


def fetch_page(url):
    response = requests.get(url, headers=HEADERS, timeout=10)
    response.raise_for_status()
    return response.text


def parse_with_pandas(html):
    """
    Fast path: pandas.read_html() auto-detects <table> elements.
    Wikipedia's main data table is usually the first 'wikitable sortable'.
    """
    tables = pd.read_html(html, attrs={"class": "wikitable"})
    # The main homicide-rate table is typically the largest one
    main_table = max(tables, key=len)
    return main_table


def parse_with_bs4(html):
    """
    Fallback: manual parsing with BeautifulSoup, in case table structure
    or column count changes and pandas.read_html misparses it.
    """
    soup = BeautifulSoup(html, "lxml")
    table = soup.find("table", {"class": "wikitable"})

    headers = [th.get_text(strip=True) for th in table.find("tr").find_all(["th", "td"])]

    rows = []
    for tr in table.find_all("tr")[1:]:
        cells = tr.find_all(["td", "th"])
        if not cells:
            continue
        row = [cell.get_text(strip=True) for cell in cells]
        rows.append(row)

    df = pd.DataFrame(rows, columns=headers[: len(rows[0])] if rows else headers)
    return df


def clean_data(df):
    # Standardize column names
    df.columns = [str(c).strip() for c in df.columns]

    # Try to find the country and rate columns regardless of exact naming
    country_col = next((c for c in df.columns if "countr" in c.lower() or "territor" in c.lower()), df.columns[0])
    rate_col = next((c for c in df.columns if "rate" in c.lower()), None)

    rename_map = {country_col: "Country"}
    if rate_col:
        rename_map[rate_col] = "Homicide_Rate"
    df = df.rename(columns=rename_map)

    # Clean numeric columns: strip footnote markers, commas, non-numeric chars
    if "Homicide_Rate" in df.columns:
        df["Homicide_Rate"] = (
            df["Homicide_Rate"]
            .astype(str)
            .str.replace(r"\[.*?\]", "", regex=True)  # remove [1], [note] etc.
            .str.replace(",", "", regex=False)
            .str.extract(r"([\d.]+)")[0]
        )
        df["Homicide_Rate"] = pd.to_numeric(df["Homicide_Rate"], errors="coerce")

    # Clean country names (remove footnote markers too)
    df["Country"] = df["Country"].astype(str).str.replace(r"\[.*?\]", "", regex=True).str.strip()

    df = df.dropna(subset=["Country"])
    if "Homicide_Rate" in df.columns:
        df = df.dropna(subset=["Homicide_Rate"])
        df = df.sort_values("Homicide_Rate", ascending=False).reset_index(drop=True)

    df = df.drop_duplicates(subset="Country")
    return df


def save_to_excel(df, path):
    """
    Writes a formatted, ready-to-open Excel workbook:
      - Bold white-on-blue header row, frozen so it stays visible while scrolling
      - Auto-sized columns based on content width
      - Alternating light-gray row banding for readability
      - A red-yellow-green color scale on the Homicide_Rate column so high/low
        values are visually obvious at a glance
      - Data as an Excel Table (filterable/sortable dropdowns built in)
    """
    wb = Workbook()
    ws = wb.active
    ws.title = "Crime Rate by Country"

    header_font = Font(name="Arial", bold=True, color="FFFFFF", size=11)
    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    band_fill = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")
    body_font = Font(name="Arial", size=10)

    # Header row
    for col_idx, col_name in enumerate(df.columns, start=1):
        cell = ws.cell(row=1, column=col_idx, value=col_name)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")

    # Data rows
    for row_idx, row in enumerate(df.itertuples(index=False), start=2):
        for col_idx, value in enumerate(row, start=1):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            cell.font = body_font
            if row_idx % 2 == 0:
                cell.fill = band_fill

    # Auto-size columns based on longest content
    for col_idx, col_name in enumerate(df.columns, start=1):
        col_letter = get_column_letter(col_idx)
        max_len = max(
            [len(str(col_name))] + [len(str(v)) for v in df.iloc[:, col_idx - 1]]
        )
        ws.column_dimensions[col_letter].width = min(max_len + 4, 40)

    # Freeze header row
    ws.freeze_panes = "A2"

    # Color scale (red = high homicide rate, green = low) on the rate column, if present
    if "Homicide_Rate" in df.columns:
        rate_col_idx = list(df.columns).index("Homicide_Rate") + 1
        rate_col_letter = get_column_letter(rate_col_idx)
        last_row = len(df) + 1
        color_range = f"{rate_col_letter}2:{rate_col_letter}{last_row}"
        rule = ColorScaleRule(
            start_type="min", start_color="63BE7B",   # green = lowest rate
            mid_type="percentile", mid_value=50, mid_color="FFEB84",
            end_type="max", end_color="F8696B",        # red = highest rate
        )
        ws.conditional_formatting.add(color_range, rule)

    # Turn the range into an Excel Table for built-in filter/sort dropdowns
    from openpyxl.worksheet.table import Table, TableStyleInfo
    last_col_letter = get_column_letter(len(df.columns))
    table_ref = f"A1:{last_col_letter}{len(df) + 1}"
    table = Table(displayName="CrimeRateTable", ref=table_ref)
    table.tableStyleInfo = TableStyleInfo(
        name="TableStyleMedium2", showRowStripes=False
    )
    ws.add_table(table)

    wb.save(path)


def main():
    print(f"Fetching: {URL}")
    html = fetch_page(URL)

    try:
        df = parse_with_pandas(html)
        print("Parsed table using pandas.read_html().")
    except Exception as e:
        print(f"pandas.read_html failed ({e}), falling back to BeautifulSoup parsing.")
        df = parse_with_bs4(html)

    print(f"Raw table shape: {df.shape}")
    print("Raw columns:", list(df.columns))

    df = clean_data(df)

    print(f"\nCleaned data: {len(df)} countries")
    print(df.head(10))

    df.to_csv(OUTPUT_CSV, index=False)
    print(f"Saved CSV to: {OUTPUT_CSV}")

    save_to_excel(df, OUTPUT_XLSX)
    print(f"Saved formatted Excel workbook to: {OUTPUT_XLSX}")


if __name__ == "__main__":
    main()