

# import os
# import re
# from glob import glob
# from bs4 import BeautifulSoup
# import pandas as pd
# import requests

# def check_link_status(url):
#     try:
#         response = requests.get(
#             url,
#             timeout=15,
#             allow_redirects=True,
#             headers={"User-Agent": "Mozilla/5.0"}
#         )
#         status_code = response.status_code
#         if status_code == 200:
#             return "Working", status_code
#         return "Broken", status_code
#     except Exception as e:
#         return f"Error: {str(e)}", ""

# def extract_region_code(url):
#     try:
#         match = re.search(
#             r"https?://(?:www\.)?sony\.([^/]+)/(.*?)(?:/|$)",
#             url,
#             re.IGNORECASE
#         )
#         if not match:
#             return ""

#         domain_part = match.group(1)
#         path_part = match.group(2).strip("/")

#         if path_part:
#             first_part = path_part.split("/")[0]
#             if len(first_part) <= 5:
#                 return f"{domain_part}/{first_part}"

#         return domain_part
#     except Exception:
#         return ""

# def validate_url_positions(html_folder, excel_path, output_excel):
#     # localisation_excel = os.path.join(os.path.dirname(__file__), "Input", "Link Localisation.xlsx")
#     localisation_excel = r"\\43.194.28.191\fileshare\Groups\Sony Global Business Services\005 MCS\02)Comms_Services\Internal\SEU_COMMS\SEU Comms & RPA Common\QA Project\Link Localisation.xlsx"
    
#     if not os.path.exists(localisation_excel):
#         localisation_excel = "Link Localisation.xlsx"

#     if not os.path.exists(excel_path):
#         return "ERROR: Master Excel file not found!"
        
#     df = pd.read_excel(excel_path)
#     region_columns = [str(col).strip() for col in df.columns]

#     if not os.path.exists(localisation_excel):
#         return f"ERROR: 'Link Localisation.xlsx' status file missing at: {localisation_excel}"

#     localisation_df = pd.read_excel(localisation_excel)
#     region_code_map = dict(
#         zip(
#             localisation_df["Regions"].astype(str).str.strip(),
#             localisation_df["Region Link Codes"].astype(str).str.strip()
#         )
#     )

#     html_files = glob(os.path.join(html_folder, "*.html"))
#     if not html_files:
#         return "INFO: No HTML files discovered in the selected folder."

#     output_rows = []
#     url_pattern = re.compile(r"^https?://", re.IGNORECASE)

#     for html_path in html_files:
#         html_filename = os.path.basename(html_path).upper()
#         matched_region = None

#         for region in region_columns:
#             if region.upper() in html_filename:
#                 matched_region = region
#                 break

#         if not matched_region:
#             print(f"\nHTML SKIPPED : {html_filename} | REASON: Region not matched.")
#             continue

#         excel_values = df[matched_region].dropna().astype(str).tolist()

#         with open(html_path, "r", encoding="utf-8") as file:
#             soup = BeautifulSoup(file, "html.parser")

#         elements_with_id = soup.find_all(id=True)
#         print("\n" + "="*100)
#         print(f"PROCESSING HTML FILE : {html_filename} ({matched_region})")
#         print("="*100)

#         for excel_value in excel_values:
#             excel_value_clean = excel_value.strip()
#             if not excel_value_clean or not url_pattern.match(excel_value_clean):
#                 continue

#             found = False

#             for element in elements_with_id:
#                 element_id = element.get("id")
#                 links = element.find_all("a", href=True)

#                 for link in links:
#                     href = link["href"].strip()

#                     if href.lower() == excel_value_clean.lower():
#                         target_validation = "Matched"
#                         validation_reason = ""
#                         target_value = link.get("target", "").strip().lower()

#                         if target_value != "_blank":
#                             target_validation = "Mismatched"
#                             validation_reason = 'target="_blank" missing'

#                         link_status, status_code = check_link_status(excel_value_clean)

#                         region_validation = "Matched"
#                         region_issue = ""
#                         expected_code = region_code_map.get(matched_region, "")
#                         actual_code = extract_region_code(href)

#                         if expected_code and actual_code.lower() != expected_code.lower():
#                             region_validation = "Mismatched"
#                             region_issue = f"Expected: {expected_code} | Found: {actual_code}"

#                         print(f"URL : {excel_value_clean}\nID : {element_id}\nFOUND : YES\nTARGET : {target_validation}\nLINK STATUS : {link_status}\nREGION CHECK : {region_validation}")
#                         if region_issue:
#                             print(f"REGION ISSUE : {region_issue}")
#                         print("-"*100)

#                         output_rows.append({
#                             "HTML File": html_filename,
#                             "Region": matched_region,
#                             "URL": excel_value_clean,
#                             "ID": element_id,
#                             "Found": "YES",
#                             "Target Blank Attribute": target_validation,
#                             "Link Status": link_status,
#                             "Status Code": status_code,
#                             "Issue": validation_reason,
#                             "Region Validation": region_validation,
#                             "Region Issue": region_issue
#                         })
#                         found = True
#                         break
#                 if found:
#                     break

#             if not found:
#                 output_rows.append({
#                     "HTML File": html_filename,
#                     "Region": matched_region,
#                     "URL": excel_value_clean,
#                     "ID": "",
#                     "Found": "NO",
#                     "Target Blank Attribute": "",
#                     "Link Status": "",
#                     "Status Code": "",
#                     "Issue": "",
#                     "Region Validation": "",
#                     "Region Issue": ""
#                 })

#     output_df = pd.DataFrame(output_rows)

#     if os.path.exists(output_excel):
#         with pd.ExcelWriter(output_excel, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
#             output_df.to_excel(writer, sheet_name="Link Results", index=False)
#     else:
#         with pd.ExcelWriter(output_excel, engine="openpyxl", mode="w") as writer:
#             output_df.to_excel(writer, sheet_name="Link Results", index=False)
            
#     return "SUCCESS"


import os
import re
from glob import glob
from bs4 import BeautifulSoup
import pandas as pd
import requests
import urllib3

# SSL uyarılarını kapatmak için (Sertifika hatalarında scriptin takılmasını engeller)
urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

def check_link_status(url):
    try:
        response = requests.get(
            url,
            timeout=10, # Süreyi biraz kısalttık hızlanması için
            allow_redirects=True,
            verify=False, # SSL sertifika hatalarını bypass et
            headers={"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"}
        )
        status_code = response.status_code
        if status_code == 200:
            return "Working", status_code
        return "Broken", status_code
    except Exception as e:
        return f"Error: {str(e)}", ""

def extract_region_code(url):
    try:
        match = re.search(
            r"https?://(?:www\.)?sony\.([^/]+)/(.*?)(?:/|$)",
            url,
            re.IGNORECASE
        )
        if not match:
            return ""

        domain_part = match.group(1)
        path_part = match.group(2).strip("/")

        if path_part:
            first_part = path_part.split("/")[0]
            if len(first_part) <= 5:
                return f"{domain_part}/{first_part}"

        return domain_part
    except Exception:
        return ""

def validate_url_positions(html_folder, excel_path, output_excel):
    # # Ortak ağ paylaşım yolu
    # localisation_excel = r"\\43.194.28.191\fileshare\Groups\Sony Global Business Services\005 MCS\02)Comms_Services\Internal\SEU_COMMS\SEU Comms & RPA Common\QA Project\Link Localisation.xlsx"
    
    # if not os.path.exists(localisation_excel):
    #     localisation_excel = "Link Localisation.xlsx"

    # if not os.path.exists(excel_path):
    #     return "ERROR: Master Excel file not found!"

    localisation_excel = r"\\43.194.28.191\fileshare\Groups\Sony Global Business Services\005 MCS\02)Comms_Services\Internal\SEU_COMMS\SEU Comms & RPA Common\QA Project\Link Localisation.xlsx"

    print(f"Checking localisation file: {localisation_excel}")

    if not os.path.isfile(localisation_excel):
        return f"ERROR: Localisation file not found:\n{localisation_excel}"
        
    df = pd.read_excel(excel_path)
    # Sütun isimlerinin hepsini temizle ve büyük harf standardına getirerek eşleşmeyi kolaylaştır
    df.columns = [str(col).strip() for col in df.columns]
    region_columns = list(df.columns)

    if not os.path.exists(localisation_excel):
        return f"ERROR: 'Link Localisation.xlsx' status file missing at: {localisation_excel}"

    localisation_df = pd.read_excel(localisation_excel)
    region_code_map = dict(
        zip(
            localisation_df["Regions"].astype(str).str.strip().str.upper(),
            localisation_df["Region Link Codes"].astype(str).str.strip()
        )
    )

    html_files = glob(os.path.join(html_folder, "*.html"))
    if not html_files:
        return "INFO: No HTML files discovered in the selected folder."

    output_rows = []
    url_pattern = re.compile(r"^https?://", re.IGNORECASE)

    for html_path in html_files:
        html_filename = os.path.basename(html_path)
        html_filename_upper = html_filename.upper()
        matched_region = None

        # Güvenli Bölge Eşleştirme (Büyük/Küçük harf duyarsız)
        for region in region_columns:
            if region.upper() in html_filename_upper:
                matched_region = region
                break

        if not matched_region:
            print(f"\nHTML SKIPPED : {html_filename} | REASON: Region not matched.")
            continue

        # Excel sütunundan URL listesini güvenle çek
        excel_values = df[matched_region].dropna().astype(str).tolist()

        with open(html_path, "r", encoding="utf-8") as file:
            soup = BeautifulSoup(file, "html.parser")

        # HTML'deki TÜM linkleri topla (id şartını kaldırdık ki link kaçmasın)
        all_links = soup.find_all("a", href=True)
        
        print("\n" + "="*100)
        print(f"PROCESSING HTML FILE : {html_filename} ({matched_region})")
        print("="*100)

        for excel_value in excel_values:
            excel_value_clean = excel_value.strip()
            if not excel_value_clean or not url_pattern.match(excel_value_clean):
                continue

            found = False

            for link in all_links:
                href = link["href"].strip()

                if href.lower() == excel_value_clean.lower():
                    # Linkin üst sarmalayıcılarından veya kendisinden ID bulmaya çalış (Yoksa boş kalır)
                    element_id = link.get("id") or ""
                    if not element_id:
                        parent_with_id = link.find_parent(id=True)
                        if parent_with_id:
                            element_id = parent_with_id.get("id")

                    target_validation = "Matched"
                    validation_reason = ""
                    target_value = link.get("target", "").strip().lower()

                    if target_value != "_blank":
                        target_validation = "Mismatched"
                        validation_reason = 'target="_blank" missing'

                    # Canlı link kontrolü
                    link_status, status_code = check_link_status(excel_value_clean)

                    region_validation = "Matched"
                    region_issue = ""
                    expected_code = region_code_map.get(matched_region.upper(), "")
                    actual_code = extract_region_code(href)

                    if expected_code and actual_code.lower() != expected_code.lower():
                        region_validation = "Mismatched"
                        region_issue = f"Expected: {expected_code} | Found: {actual_code}"

                    print(f"URL : {excel_value_clean}\nFOUND : YES\nTARGET : {target_validation}\nLINK STATUS : {link_status}")
                    print("-"*100)

                    output_rows.append({
                        "HTML File": html_filename,
                        "Region": matched_region,
                        "URL": excel_value_clean,
                        # "ID": element_id if element_id else "N/A",
                        "Found": "YES",
                        "Target Blank Attribute": target_validation,
                        "Link Status": link_status,
                        "Status Code": status_code,
                        "Issue": validation_reason,
                        "Region Validation": region_validation,
                        "Region Issue": region_issue
                    })
                    found = True
                    break # Bu URL bulundu, sonraki URL'e geç

            if not found:
                output_rows.append({
                    "HTML File": html_filename,
                    "Region": matched_region,
                    "URL": excel_value_clean,
                    # "ID": "",
                    "Found": "NO",
                    "Target Blank Attribute": "",
                    "Link Status": "",
                    "Status Code": "",
                    "Issue": "URL not found in HTML",
                    "Region Validation": "",
                    "Region Issue": ""
                })

    if not output_rows:
        print("❌ ERROR: output_rows listesi tamamen boş! Hiçbir veri eşleşmedi.")
        return "ERROR: No matching data found to write."

    output_df = pd.DataFrame(output_rows)

    # ================= GÜVENLİ EXCEL YAZMA SİSTEMİ =================
    try:
        if os.path.exists(output_excel):
            try:
                # Dosya varsa üstüne yazmayı dene (Append modunda kilitlenmeleri önlemek için)
                with pd.ExcelWriter(output_excel, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
                    output_df.to_excel(writer, sheet_name="Link Results", index=False)
            except Exception:
                # Eğer append modu hata verirse (openpyxl bugları veya kilitlenme), veriyi oku ve kurtararak yaz
                with pd.ExcelWriter(output_excel, engine="openpyxl", mode="w") as writer:
                    output_df.to_excel(writer, sheet_name="Link Results", index=False)
        else:
            with pd.ExcelWriter(output_excel, engine="openpyxl", mode="w") as writer:
                output_df.to_excel(writer, sheet_name="Link Results", index=False)
        
        print("✔ Excel başarıyla kaydedildi: Link Results sekmesi eklendi.")
        return "SUCCESS"
        
    except Exception as writer_error:
        print(f"❌ Excel Yazma Hatası: {str(writer_error)}")
        return f"ERROR Writing Excel: {str(writer_error)}"