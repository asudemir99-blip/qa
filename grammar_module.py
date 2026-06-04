
import os
import re
# import time
import requests
import enchant
import extract_msg
import email
import pandas as pd
from datetime import datetime
from email import policy
from difflib import SequenceMatcher

# Sabit Ignore Dosyası Yolu
IGNORE_FILE = r"\\43.194.28.191\fileshare\Groups\Sony Global Business Services\005 MCS\02)Comms_Services\Internal\SEU_COMMS\SEU Comms & RPA Common\QA Project\Product Names and HTML Tags.xlsx"
uk_dict = enchant.Dict("en_GB")

def load_ignore_words(file_path):
    ignore_set = set()
    try:
        if os.path.exists(file_path):
            df_special = pd.read_excel(file_path, sheet_name="Special Names")
            if "Special Names" in df_special.columns:
                ignore_set.update(df_special["Special Names"].dropna().astype(str).str.lower().str.strip())
            
            df_product = pd.read_excel(file_path, sheet_name="Product Names")
            if "Product Names" in df_product.columns:
                ignore_set.update(df_product["Product Names"].dropna().astype(str).str.lower().str.strip())
            print(f"[INFO] {len(ignore_set)} adet özel kelime yüklendi.")
    except Exception as e:
        print(f"[ERROR] Excel okuma hatası: {e}")
    return ignore_set

def extract_email_text(path):
    try:
        if path.endswith(".msg"):
            msg = extract_msg.Message(path)
            text = msg.body or ""
            msg.close()
            return text
        elif path.endswith(".eml"):
            with open(path, "rb") as f:
                msg = email.message_from_binary_file(f, policy=policy.default)
            body = msg.get_body(preferencelist=("plain",))
            return body.get_content() if body else ""
    except Exception:
        return ""
    return ""

def clean_line(line):
    line = line.strip()
    if len(line) < 3: 
        return None
    if any(x in line for x in ["ZjQcmQRYFpfptBannerStart", "ZjQcmQRYFpfptBannerEnd"]): 
        return None
    if re.search(r"http|www|\.jpg|\.png|&#\d+;|&[a-zA-Z]+;", line, re.I): 
        return None
    return line

def get_best_suggestion(word):
    suggestions = uk_dict.suggest(word)
    if not suggestions: 
        return None
    best, best_ratio = None, 0
    for s in suggestions:
        if " " in s or abs(len(s) - len(word)) > 2: 
            continue
        ratio = SequenceMatcher(None, word.lower(), s.lower()).ratio()
        if ratio < 0.75: 
            continue
        if ratio > best_ratio:
            best_ratio, best = ratio, s
    return best

def check_spelling_and_grammar(text, ignore_set):
    findings = []
    current_year = datetime.now().year
    
    # 1. Year Check
    years = re.findall(r"\b(19|20)\d{2}\b", text)
    for year in years:
        if int(year) != current_year:
            findings.append({
                "Type": "Year Check", "Error": year,
                "Message": f"Incorrect year found: {year}. Expected {current_year}.",
                "Suggestions": str(current_year)
            })

    # 2. Spelling Check
    words = re.findall(r"\b[a-zA-Z]+\b", text)
    for word in words:
        if word.lower() in ignore_set or word.isupper(): 
            continue
        if len(word) > 2 and not word[0].isupper() and not uk_dict.check(word):
            suggestion = get_best_suggestion(word)
            if suggestion:
                findings.append({"Type": "Spelling", "Error": word, "Message": "Spelling error", "Suggestions": suggestion})

    # 3. Grammar Check
    url = "https://api.languagetool.org/v2/check"
    try:
        response = requests.post(url, data={"text": text, "language": "en-GB"}, timeout=10)
        if response.status_code == 200:
            result = response.json()
            ignore_phrases = ["trade mark", "trademark", "copyright", "registered", "rights reserved", "privacy statement"]
            for match in result.get("matches", []):
                wrong = text[match["offset"]:match["offset"] + match["length"]]
                if wrong.lower() in ignore_set or wrong.isupper() or not wrong.strip() or any(p in text.lower() for p in ignore_phrases):
                    continue
                findings.append({
                    "Type": "Grammar", "Error": wrong, "Message": match.get("message", ""),
                    "Suggestions": ", ".join([r["value"] for r in match.get("replacements", [])[:3]])
                })
    except Exception:
        pass
    return findings

def run_grammar_check(folder_path, output_excel):
    ignore_set = load_ignore_words(IGNORE_FILE)
    output_rows = []
    files = [f for f in os.listdir(folder_path) if f.endswith((".msg", ".eml")) and "gben" in f.lower()]
    
    if not files: 
        return "INFO: No relevant email files found."

    for filename in files:
        path = os.path.join(folder_path, filename)
        text = extract_email_text(path)
        for line in text.splitlines():
            line = clean_line(line)
            if not line:
                continue
            findings = check_spelling_and_grammar(line, ignore_set)
            for f in findings:
                output_rows.append({"File Name": filename, "Original Line": line[:100], **f})

    # df = pd.DataFrame(output_rows)s
    
    # # Dosya varsa Append (ekle), yoksa Write (yeni oluştur)
    # if os.path.exists(output_excel):
    #     with pd.ExcelWriter(output_excel, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
    #         df.to_excel(writer, sheet_name="Grammar Check", index=False)
    # else:
    #     with pd.ExcelWriter(output_excel, engine="openpyxl", mode="w") as writer:
    #         df.to_excel(writer, sheet_name="Grammar Check", index=False)
    if not output_rows:
        print("ℹ️ Grammar Check: Raporlanacak hiçbir dil bilgisi hatası bulunamadı.")
        return "INFO: No grammar issues found."

    output_df = pd.DataFrame(output_rows)

    # ================= GÜVENLİ RAPOR BİRLEŞTİRME SİSTEMİ =================
    try:
        if os.path.exists(output_excel):
            # Eğer dosya varsa, diğer sekmeleri silmeden "Grammar Check" sekmesini ekle/güncelle
            with pd.ExcelWriter(output_excel, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
                output_df.to_excel(writer, sheet_name="Grammar Check", index=False)
        else:
            # Dosya yoksa sıfırdan oluştur
            with pd.ExcelWriter(output_excel, engine="openpyxl", mode="w") as writer:
                output_df.to_excel(writer, sheet_name="Grammar Check", index=False)
        
        print("✔ Excel başarıyla güncellendi: Grammar Check sekmesi eklendi.")
        return "SUCCESS"
    except Exception as writer_error:
        print(f"❌ Grammar Excel Yazma Hatası: {str(writer_error)}")
        return f"ERROR Writing Excel: {str(writer_error)}"
            
    return "SUCCESS"



