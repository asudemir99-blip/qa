

import os
import re
import extract_msg
from bs4 import BeautifulSoup
import pandas as pd

def extract_hex_colors(element):
    """Helper function to extract hex color codes from an HTML element"""
    colors = set()
    if element.get('bgcolor'):
        colors.add(element.get('bgcolor').lower())
    
    style = element.get('style', '')
    if style:
        hex_matches = re.findall(r'#[0-9a-fA-F]{3,6}', style)
        for match in hex_matches:
            colors.add(match.lower())
    return colors

def get_color_name(hex_code):
    """Returns human-readable name for specific hex codes"""
    hex_code = hex_code.lower()
    if hex_code == "#5787f4":
        return "blue"
    elif hex_code == "#f25529":
        return "orange"
    return "other"

def analyze_msg_file(msg_file_path, region, target_cta_texts, template_type):
    """Analyzes a single MSG/OFT file based on selection mode (Alpha Universe / Generics)"""
    results = []
    filename = os.path.basename(msg_file_path)
    
    try:
        msg = extract_msg.Message(msg_file_path)
        html_body = msg.htmlBody
    except Exception as e:
        print(f"❌ Error: Could not read file ({filename}). Detail: {e}")
        return [{
            'Region': region, 'File Name': filename, 'Status': 'ERROR',
            'Matched CTA': '-', 'Hex Code': '-', 
            'Details': f"Could not read file: {e}"
        }]

    if not html_body:
        print(f"⚠️ Warning: No HTML content found inside {filename}.")
        return [{
            'Region': region, 'File Name': filename, 'Status': 'WARNING',
            'Matched CTA': '-', 'Hex Code': '-',
            'Details': "HTML content is empty."
        }]

    soup = BeautifulSoup(html_body, 'html.parser')
    links = soup.find_all('a')
    
    cleaned_targets = [str(text).strip().lower() for text in target_cta_texts if pd.notna(text)]

    match_found = False
    for link in links:
        text = link.get_text(strip=True).replace("\n", " ")
        if not text:
            img = link.find('img')
            if img and img.get('alt'):
                text = img.get('alt').strip()
            else:
                continue

        if not any(target in text.lower() for target in cleaned_targets):
            continue

        match_found = True
        detected_colors = set()

        # Extract colors from link and top 3 levels of parents
        detected_colors.update(extract_hex_colors(link))
        parent = link.parent
        for _ in range(3):
            if parent and parent.name != 'body':
                detected_colors.update(extract_hex_colors(parent))
                parent = parent.parent

        # Determine dominant color
        colors_list = list(detected_colors)
        primary_hex = "-"
        color_name = "-"
        
        if colors_list:
            if "#5787f4" in colors_list:
                primary_hex = "#5787f4"
            elif "#f25529" in colors_list:
                primary_hex = "#f25529"
            else:
                primary_hex = colors_list[0]
            color_name = get_color_name(primary_hex)

        # Logic separation by Template Type
        if template_type == "Alpha Universe":
            if primary_hex == "#5787f4":
                status = "SUCCESS"
                detail = "Verified successfully. Correct Alpha Universe color (Blue)."
            elif primary_hex == "#f25529":
                status = "FAILED"
                detail = "Invalid CTA color for Alpha Universe! (Orange detected)."
            elif primary_hex != "-":
                status = "FAILED"
                detail = f"Invalid CTA color for Alpha Universe! ({primary_hex} detected)."
            else:
                status = "UNCERTAIN"
                detail = "No hex color code detected on the CTA button."
        
        else:  # Generics Mode
            if primary_hex in ["#5787f4", "#f25529"]:
                status = "SUCCESS"
                detail = f"Color detected and registered as {color_name}."
            elif primary_hex != "-":
                status = "SUCCESS"
                detail = f"Color detected and registered as custom color ({primary_hex})."
            else:
                status = "UNCERTAIN"
                detail = "No hex color code detected on the CTA button."

        # Terminal output logger
        print(f"File: {filename} | Mode: {template_type} | {status} | CTA: '{text}' | Color: {color_name}")

        results.append({
            'Region': region,
            'File Name': filename,
            'Status': status,
            'Matched CTA': text,
            'Hex Code': primary_hex,
            'Details': detail
        })
        
    if not match_found:
        results.append({
            'Region': region,
            'File Name': filename,
            'Status': 'SKIPPED',
            'Matched CTA': '-',
            'Hex Code': '-',
            'Details': "No link matching the Excel CTA texts was found."
        })

    return results

def run_cta_check(folder_path, excel_path, template_type, output_excel):
    """Main function called from UI"""
    print("--- Automation Started ---")
    
    if excel_path.endswith('.csv'):
        df = pd.read_csv(excel_path)
    else:
        df = pd.read_excel(excel_path)
    
    first_column = df.columns[0]
    cta_rows = df[df[first_column].astype(str).str.contains('Subjectline|CTA', case=False, na=False)]
    
    if cta_rows.empty:
        return "ERROR: No rows containing 'CTA' or 'Subjectline' found in the Excel file."

    files_in_folder = [f for f in os.listdir(folder_path) if f.lower().endswith(('.msg', '.oft'))]
    
    if not files_in_folder:
        return f"ERROR: No (.msg/.oft) files found in: {folder_path}"

    all_results = []

    for filename in files_in_folder:
        match = re.match(r'^([a-zA-Z]{4})', filename)
        if not match:
            continue
            
        region = match.group(1).upper()
        
        if region in df.columns:
            target_texts = cta_rows[region].dropna().tolist()
            if target_texts:
                full_file_path = os.path.join(folder_path, filename)
                print(f"\n🔍 Scanning: '{filename}' for region {region}...")
                file_results = analyze_msg_file(full_file_path, region, target_texts, template_type)
                if file_results:
                    all_results.extend(file_results)
        else:
            print(f"ℹ️ Skipped: Column '{region}' for file '{filename}' was not found in Excel.")

    if all_results:
        output_df = pd.DataFrame(all_results)
        sheet_name = "CTA Button Check"
        
        try:
            # Eğer dosya zaten varsa (veya main_updated.py üzerinden yönetiliyorsa) append modunda yazarız.
            if os.path.exists(output_excel):
                with pd.ExcelWriter(output_excel, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
                    output_df.to_excel(writer, sheet_name=sheet_name, index=False)
            else:
                with pd.ExcelWriter(output_excel, engine='openpyxl', mode='w') as writer:
                    output_df.to_excel(writer, sheet_name=sheet_name, index=False)
            return "SUCCESS"
        except Exception as e:
            return f"ERROR: Writing to Excel file failed: {e}"
    else:
        return "INFO: No reportable data found."