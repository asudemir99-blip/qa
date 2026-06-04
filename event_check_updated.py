

import os
import requests
import pandas as pd
from bs4 import BeautifulSoup

def run_event_module_check(excel_path, output_excel):
    """
    Reads URLs from the master Excel/CSV, filters for URLs containing 'events',
    checks the webpage for full, empty, or missing Event Modules,
    and appends the results to the output Excel in a dedicated sheet.
    """
    if not os.path.exists(excel_path):
        return "ERROR: Master Excel/CSV file not found!"

    print("\n--- STARTING EVENT MODULE CHECK ---")
    
    # Read input file (Supports both Excel and CSV)
    try:
        if excel_path.lower().endswith('.csv'):
            input_df = pd.read_csv(excel_path)
        else:
            input_df = pd.read_excel(excel_path)
    except Exception as e:
        return f"ERROR: Failed to read master file: {str(e)}"

    # Find columns containing URLs
    url_columns = [col for col in input_df.columns if input_df[col].astype(str).str.contains('http', case=False, na=False).any()]
    
    if not url_columns:
        return "INFO: No URL columns discovered in the master file."

    # Extract all unique URLs and sanitize whitespace
    all_urls = set()
    for col in url_columns:
        all_urls.update(input_df[col].dropna().astype(str).str.strip().tolist())

    # Filter URLs containing 'events'
    event_urls = [url for url in all_urls if "events" in url.lower() and url.startswith("http")]

    if not event_urls:
        return "INFO: No URLs containing 'events' found in the master file."

    # CHANGED: Reverted to the lightweight User-Agent that successfully bypasses the 403 Forbidden restriction
    headers = {
        "User-Agent": "Mozilla/5.0"
    }

    output_rows = []

    for url in event_urls:
        print(f"SCRAPING URL: {url}")
        try:
            response = requests.get(url, headers=headers, timeout=15)
            response.raise_for_status()

            soup = BeautifulSoup(response.text, "html.parser")

            # Check for Full Event Module
            has_full_module = (
                soup.find(class_="filters__filterable__content") is not None
                or soup.find(class_="event-tile") is not None
                or soup.find(attrs={"data-module": "responsiveImage"}) is not None
            )

            # Check for Empty Event Module
            has_empty_module = (
                soup.find(class_="filters__filters-static") is not None
                or soup.find(class_="filter closed") is not None
            )

            if has_full_module:
                result_status = "EVENT MODULE EXISTS"
            elif has_empty_module:
                result_status = "EVENT MODULE EMPTY"
            else:
                result_status = "NO EVENT MODULE FOUND"

            output_rows.append({
                "Target URL": url,
                "Event Module Status": result_status,
                "HTTP Status Code": response.status_code,
                "Execution Status": "Success"
            })

        except Exception as err:
            # Captures exact status code if available during HTTP errors
            status_code = "ERROR"
            if hasattr(err, 'response') and err.response is not None:
                status_code = err.response.status_code
                
            output_rows.append({
                "Target URL": url,
                "Event Module Status": "UNKNOWN",
                "HTTP Status Code": status_code,
                "Execution Status": f"Failed: {str(err)}"
            })

    if not output_rows:
        return "INFO: No Event Module metrics were processed."


    output_df = pd.DataFrame(output_rows)


    try:
        if os.path.exists(output_excel):
            with pd.ExcelWriter(output_excel, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
                output_df.to_excel(writer, sheet_name="Event Module Check", index=False)
        else:
            with pd.ExcelWriter(output_excel, engine="openpyxl", mode="w") as writer:
                output_df.to_excel(writer, sheet_name="Event Module Check", index=False)
        return "SUCCESS"
    except Exception as e:
        return f"ERROR: Excel Write Failed: {str(e)}"