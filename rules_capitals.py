

# import pandas as pd
# import extract_msg
# import re
# import os
# from bs4 import BeautifulSoup


# all_results = []

# def collect_files(paths):
#     """Klasörleri gezip .html/.htm/.msg dosyalarını toplar."""
#     supported_ext = {'.html', '.htm', '.msg', '.xlsx', '.xls'}
#     files = []

#     for path in paths:
#         if os.path.isfile(path):
#             files.append(path)
#         elif os.path.isdir(path):
#             for root, _, filenames in os.walk(path):
#                 for f in filenames:
#                     ext = os.path.splitext(f)[1].lower()
#                     if ext in supported_ext:
#                         files.append(os.path.join(root, f))
#         else:
#             print(f"[SKIPPED] Path not found: {path}")

#     return files

# def check_rules(text, location_info, file_name):
#     """Checks branding rules and flags incorrect casing or proximity."""
#     if not text or not isinstance(text, str):
#         return []

#     errors = []

#     # NBSP temizliği
#     text = text.replace('\xa0', ' ').replace('&nbsp;', ' ')

#     # -----------------------------
#     # URL / LINK TEMİZLEME
#     # -----------------------------
    
#     # http / https linklerini kaldır
#     text = re.sub(r'https?://\S+', ' ', text, flags=re.IGNORECASE)

#     # www. ile başlayan linkleri kaldır
#     text = re.sub(r'www\.\S+', ' ', text, flags=re.IGNORECASE)

#     # mailto linklerini kaldır
#     text = re.sub(r'mailto:\S+', ' ', text, flags=re.IGNORECASE)

#     rules = [
#         (r'sony pictures core', "SONY PICTURES CORE", "must be in ALL CAPS"),
#         (r'bravia', "BRAVIA", "must be in ALL CAPS"),
#         (r'linkbuds', "LinkBuds", "must have a capital 'B'"),
#         (r'inzone', "INZONE", "must be in ALL CAPS")
#     ]

#     for pattern, correct_form, msg in rules:
#         matches = re.finditer(pattern, text, re.IGNORECASE)

#         for match in matches:
#             found_word = text[match.start():match.end()]

#             if found_word != correct_form:
#                 err_msg = f"Improper casing for '{found_word}'. It {msg}."
#                 errors.append(err_msg)

#                 all_results.append({
#                     'File': file_name,
#                     'Location': location_info,
#                     'Error': err_msg
#                 })

#     if re.search(r'sony\s+bravia', text, re.IGNORECASE):
#         err_msg = "'SONY' and 'BRAVIA' cannot be used next to each other."

#         errors.append(err_msg)

#         all_results.append({
#             'File': file_name,
#             'Location': location_info,
#             'Error': err_msg
#         })

#     return errors

# def process_file(file_path):
#     if not os.path.exists(file_path):
#         print(f"[SKIPPED] File not found: {os.path.basename(file_path)}")
#         return

#     file_name = os.path.basename(file_path)
#     file_ext = os.path.splitext(file_path)[1].lower()
#     print(f"\n--- ANALYZING: {file_name} ---")

#     try:
#         if file_ext in ['.xlsx', '.xls']:
#             df = pd.read_excel(file_path)
#             for index, row in df.iterrows():
#                 for col in df.columns:
#                     check_rules(str(row[col]), f"Row {index+2}, Col '{col}'", file_name)

#         elif file_ext == '.msg':
#             msg = extract_msg.Message(file_path)
#             check_rules(msg.subject, "Subject Line", file_name)
#             check_rules(msg.body, "Email Body", file_name)
#             msg.close()
        
#         elif file_ext in ['.html', '.htm']:
#             with open(file_path, 'r', encoding='utf-8', errors='ignore') as f:
#                 soup = BeautifulSoup(f.read(), 'html.parser')
#                 for s in soup(["script", "style"]):
#                     s.decompose()
#                 check_rules(soup.get_text(separator=' '), "HTML Content", file_name)

#     except Exception as e:
#         print(f"[ERROR] Could not process file {file_name}: {e}")

# # --- İŞLETMELER ---
# input_paths = [
#     r"C:\Users\7000035179\Desktop\qa-consumer\New folder\Translation Master.xlsx",
#     r"C:\Users\7000035179\Desktop\qa-consumer\new\HTMLs",
#     r"C:\Users\7000035179\Desktop\qa-consumer\new\QA Proofs"
# ]

# files_to_check = collect_files(input_paths) 

# for file in files_to_check:
#     process_file(file)

# # --- EXCEL ÇIKTISI ---
# output_path = r"C:\Users\7000035179\Desktop\qa-consumer\out.xlsx"

# # Hata varsa gerçek sonuçları yaz
# if all_results:
#     df_results = pd.DataFrame(all_results)

# # Hata yoksa dummy satır oluştur
# else:
#     df_results = pd.DataFrame([{
#         'File': '',
#         'Location': '',
#         'Error': 'No error found'
#     }])

# # Excel dosyasını her durumda oluştur
# with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
#     df_results.to_excel(
#         writer,
#         sheet_name='Exceptional Case Checks',
#         index=False
#     )

# print(f"\n[SUCCESS] Report saved to {output_path}")

import pandas as pd
import extract_msg
import re
import os
from bs4 import BeautifulSoup

def collect_files(paths):
    """Verilen dosya yolları veya klasörler içindeki dosyaları toplar."""
    supported_ext = {'.html', '.htm', '.msg', '.xlsx', '.xls'}
    files = []

    for path in paths:
        if not path or not os.path.exists(path):
            continue
        if os.path.isfile(path):
            files.append(path)
        elif os.path.isdir(path):
            for root, _, filenames in os.walk(path):
                for f in filenames:
                    if os.path.splitext(f)[1].lower() in supported_ext:
                        files.append(os.path.join(root, f))
    return files

def check_rules(text, location_info, file_name, results_list):
    """Marka kurallarını kontrol eder ve hataları listeye ekler."""
    if not text or not isinstance(text, str):
        return

    # Linkleri temizle
    clean_text = re.sub(r'https?://\S+|www\.\S+|mailto:\S+', ' ', text, flags=re.IGNORECASE)
    clean_text = clean_text.replace('\xa0', ' ').replace('&nbsp;', ' ')

    rules = [
        (r'sony pictures core', "SONY PICTURES CORE", "must be in ALL CAPS"),
        (r'bravia', "BRAVIA", "must be in ALL CAPS"),
        (r'linkbuds', "LinkBuds", "must have a capital 'B'"),
        (r'inzone', "INZONE", "must be in ALL CAPS")
    ]

    for pattern, correct_form, msg in rules:
        for match in re.finditer(pattern, clean_text, re.IGNORECASE):
            found_word = clean_text[match.start():match.end()]
            if found_word != correct_form:
                results_list.append({
                    'File': file_name,
                    'Location': location_info,
                    'Error': f"Improper casing for '{found_word}'. It {msg}."
                })

    if re.search(r'sony\s+bravia', clean_text, re.IGNORECASE):
        results_list.append({
            'File': file_name,
            'Location': location_info,
            'Error': "'SONY' and 'BRAVIA' cannot be used next to each other."
        })

def run_exceptional_case_check(paths, output_excel):
    """Ana fonksiyon: Dosyaları işler ve Excel'e yazar."""
    all_results = []
    files_to_check = collect_files(paths)

    for file_path in files_to_check:
        file_name = os.path.basename(file_path)
        file_ext = os.path.splitext(file_path)[1].lower()

        try:
            if file_ext in ['.xlsx', '.xls']:
                df = pd.read_excel(file_path)
                for index, row in df.iterrows():
                    for col in df.columns:
                        check_rules(str(row[col]), f"Row {index+2}, Col '{col}'", file_name, all_results)
            
            elif file_ext == '.msg':
                msg = extract_msg.Message(file_path)
                check_rules(msg.subject, "Subject Line", file_name, all_results)
                check_rules(msg.body, "Email Body", file_name, all_results)
                msg.close()
            
            elif file_ext in ['.html', '.htm']:
                with open(file_path, 'r', encoding='utf-8', errors='ignore') as f:
                    soup = BeautifulSoup(f.read(), 'html.parser')
                    for s in soup(["script", "style"]): 
                        s.decompose()
                    check_rules(soup.get_text(separator=' '), "HTML Content", file_name, all_results)
        except Exception as e:
            print(f"Error processing {file_name}: {e}")

    # Sonuçları hazırla
    if not all_results:
        df_results = pd.DataFrame([{'File': '-', 'Location': '-', 'Error': 'No error found'}])
    else:
        df_results = pd.DataFrame(all_results)

    # Excel'e yaz
    if os.path.exists(output_excel):
        with pd.ExcelWriter(output_excel, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
            df_results.to_excel(writer, sheet_name="Exceptional Cases Result", index=False)
    else:
        with pd.ExcelWriter(output_excel, engine="openpyxl", mode="w") as writer:
            df_results.to_excel(writer, sheet_name="Exceptional Cases Result", index=False)
            
    return "SUCCESS"