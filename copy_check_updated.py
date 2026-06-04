import html
from bs4 import BeautifulSoup
import pandas as pd
import os
import re
from glob import glob

def run_copy_check(html_folder, excel_path, output_excel):
    mapping_path = r"\\43.194.28.191\fileshare\Groups\Sony Global Business Services\005 MCS\02)Comms_Services\Internal\SEU_COMMS\SEU Comms & RPA Common\QA Project\Product Names and HTML Tags.xlsx"

    def normalize_string(text):
        if not text:
            return ""
        text = html.unescape(text)
        text = re.sub(r'[\u2011\u2013\u2014]', '-', text)
        text = " ".join(text.split())
        return text.strip().lower()

    if not os.path.exists(excel_path):
        return f"ERROR: Master Excel file not found: {excel_path}"
        
    df = pd.read_excel(excel_path)
    region_columns = [str(col).strip() for col in df.columns]

    html_files = glob(os.path.join(html_folder, "*.html"))
    if not html_files:
        return "ERROR: No HTML files found in the specified folder."

    if not os.path.exists(mapping_path):
        return f"ERROR: Mapping Excel file not found: {mapping_path}"
        
    map_df = pd.read_excel(mapping_path, sheet_name=None)
    mapping_dict = {}

    for sheet_name in ["Product Names", "Special Names"]:
        if sheet_name in map_df:
            temp_df = map_df[sheet_name].dropna(subset=[sheet_name, "Fixed"])
            for _, row in temp_df.iterrows():
                key = str(row[sheet_name]).strip()
                fixed = str(row["Fixed"]).strip()
                if key and fixed:
                    mapping_dict[normalize_string(key)] = fixed

    output_rows = []

    for html_path in html_files:
        html_filename = os.path.basename(html_path).upper()
        matched_region = None

        for region in region_columns:
            if region.upper() in html_filename:
                matched_region = region
                break

        if not matched_region:
            continue

        mask = ~df.iloc[:, 0].astype(str).str.contains("Pre-header|Subjectline", case=False, na=False)
        excel_values = df.loc[mask, matched_region].dropna().astype(str).tolist()

        with open(html_path, "r", encoding="utf-8") as file:
            soup = BeautifulSoup(file, "html.parser")

        # excel_values = df[matched_region].dropna().astype(str).tolist()

        # with open(html_path, "r", encoding="utf-8") as file:
        #     soup = BeautifulSoup(file, "html.parser")

        elements_with_id = soup.find_all(id=True)
        url_pattern = re.compile(r"^https?://", re.IGNORECASE)

        for excel_value in excel_values:
            excel_value_clean = excel_value.strip()
            if not excel_value_clean:
                continue

            excel_norm = normalize_string(excel_value_clean)
            is_url = bool(url_pattern.match(excel_value_clean))
            found = False

            if is_url:
                for element in elements_with_id:
                    element_id = element.get("id")
                    links = element.find_all("a", href=True)
                    for link in links:
                        href = link["href"].strip()
                        if href.lower() == excel_value_clean.lower():
                            output_rows.append({
                                "HTML File": html_filename,
                                "Region": matched_region,
                                "Type": "URL",
                                "Excel Value": excel_value_clean,
                                "ID": element_id,
                                "Found": "Matched",
                                "Validation": "CORRECT",
                                "Issue": ""
                            })
                            found = True
                            break
                    if found: 
                        break
            else:
                for element in elements_with_id:
                    element_id = element.get("id")
                    raw_text = element.get_text(" ", strip=True)
                    html_norm = normalize_string(raw_text)

                    if excel_norm in html_norm:
                        validation_status = "CORRECT"
                        validation_reason = ""
                        html_raw = str(element)

                        for name_key, fixed_value in mapping_dict.items():
                            name_key_norm = normalize_string(name_key)
                            if name_key_norm in html_norm:
                                if fixed_value not in html_raw:
                                    validation_status = "INCORRECT"
                                    validation_reason = f"Required HTML format not found | Expected: '{fixed_value}'"
                                break

                        output_rows.append({
                            "HTML File": html_filename,
                            "Region": matched_region,
                            "Type": "TEXT",
                            "Excel Value": excel_value_clean,
                            "ID": element_id,
                            "Found": "Matched",
                            "Validation": validation_status,
                            "Issue": validation_reason
                        })
                        found = True
                        break

            if not found:
                output_rows.append({
                    "HTML File": html_filename,
                    "Region": matched_region,
                    "Type": "URL" if is_url else "TEXT",
                    "Excel Value": excel_value_clean,
                    "ID": "",
                    "Found": "Mismatched",
                    "Validation": "INCORRECT",
                    "Issue": "Value not found in HTML"
                })

    output_df = pd.DataFrame(output_rows)

    # with pd.ExcelWriter(output_excel, engine="openpyxl") as writer:
    #     output_df.to_excel(writer, sheet_name="Copy Results", index=False)

    try:
        if os.path.exists(output_excel):
            with pd.ExcelWriter(output_excel, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
                output_df.to_excel(writer, sheet_name="Copy Results", index=False)
        else:
            with pd.ExcelWriter(output_excel, engine="openpyxl", mode="w") as writer:
                output_df.to_excel(writer, sheet_name="Copy Results", index=False)
        print("✔ Copy Results sekmesi başarıyla eklendi.")
    except Exception as e:
        print(f"❌ Copy Excel Yazma Hatası: {str(e)}")

    return "Success"