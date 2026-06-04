import os
import re
import unicodedata
import pandas as pd
from bs4 import BeautifulSoup
import extract_msg


def clean_preheader(text):
    if not text:
        return ""

    # Banner sonrası temizle
    text = re.split(
        r'ZjQcmQRYFpfptBannerStart',
        text,
        flags=re.IGNORECASE
    )[0]

    # Caution sonrası temizle
    text = re.split(
        r'Caution\s*:',
        text,
        flags=re.IGNORECASE
    )[0]

    # Unicode normalize
    text = unicodedata.normalize("NFKC", text)

    # Görünmez karakter temizliği
    cleaned = []

    for ch in text:
        cat = unicodedata.category(ch)

        if cat in ["Cf", "Cc", "Mn"]:
            continue

        cleaned.append(ch)

    text = "".join(cleaned)

    # Fazla boşluk temizle
    text = re.sub(r'\s+', ' ', text).strip()

    return text


def normalize_text(text):
    if pd.isna(text):
        return ""

    text = clean_preheader(str(text))
    text = re.sub(r'\s+', ' ', text).strip()

    return text.lower()


def get_preheader_from_excel(df, region_code):

    region_col = None
    preheader_row = None

    # Region kolonunu bul
    for col in range(df.shape[1]):

        value = str(df.iloc[0, col]).strip()

        if value.upper() == region_code.upper():
            region_col = col
            break

    # Pre-header satırını bul
    for row in range(df.shape[0]):

        value = str(df.iloc[row, 0]).strip().lower()

        if value == "pre-header":
            preheader_row = row
            break

    if region_col is None or preheader_row is None:
        return None

    value = df.iloc[preheader_row, region_col]

    if pd.isna(value):
        return ""

    return str(value).strip()


def get_subjectline_from_excel(df, region_code):

    region_col = None
    subjectline_row = None

    # Region kolonunu bul
    for col in range(df.shape[1]):

        value = str(df.iloc[0, col]).strip()

        if value.upper() == region_code.upper():
            region_col = col
            break

    # Subjectline satırını bul
    for row in range(df.shape[0]):

        value = str(df.iloc[row, 0]).strip().lower()

        if value == "subjectline":
            subjectline_row = row
            break

    if region_col is None or subjectline_row is None:
        return None

    value = df.iloc[subjectline_row, region_col]

    if pd.isna(value):
        return ""

    return str(value).strip()

def sanitize_filename(text):
    if pd.isna(text):
        return ""

    text = str(text)

    # Windows'ta yasak karakterler
    text = re.sub(r'[<>:"/\\|?*]', '_', text)

    # Birden fazla alt çizgiyi teke düşür
    text = re.sub(r'_+', '_', text)

    return text.strip()


def run_preheader_check(
    mail_folder,
    excel_path,
    output_excel
):

    if not os.path.exists(excel_path):
        return "ERROR: Master Excel file not found!"

    if not os.path.exists(mail_folder):
        return "ERROR: Mail folder not found!"

    # Translation Master oku
    df = pd.read_excel(
        excel_path,
        header=None
    )

    output_rows = []

    for file in os.listdir(mail_folder):

        if not file.lower().endswith(".msg"):
            continue

        full_path = os.path.join(
            mail_folder,
            file
        )

        region_code = file[:4]

        try:

            msg = extract_msg.Message(full_path)

            content = (
                msg.htmlBody
                if msg.htmlBody
                else msg.body
            )

            soup = BeautifulSoup(
                content,
                "html.parser"
            )

            text = soup.get_text(
                separator=" "
            )

            # -----------------------
            # PREHEADER CHECK
            # -----------------------

            mail_preheader = clean_preheader(text)

            excel_preheader = get_preheader_from_excel(
                df,
                region_code
            )

            if excel_preheader is None:

                preheader_result = "NO REGION"
                excel_preheader_val = ""

            else:

                excel_preheader_val = excel_preheader

                if (
                    normalize_text(mail_preheader)
                    ==
                    normalize_text(excel_preheader)
                ):
                    preheader_result = "MATCH"
                else:
                    preheader_result = "MISMATCH"

            # -----------------------
            # SUBJECTLINE CHECK
            # -----------------------

            excel_subjectline = get_subjectline_from_excel(
                df,
                region_code
            )

            file_without_ext = os.path.splitext(file)[0]

            if excel_subjectline is None:

                subjectline_check = "NO REGION"

            else:

                safe_subjectline = sanitize_filename(
                    excel_subjectline
                )

                expected_filename = (
                    f"{region_code}_{safe_subjectline}"
                )

                if (
                    normalize_text(expected_filename)
                    ==
                    normalize_text(file_without_ext)
                ):

                    subjectline_check = "YES"

                else:

                    subjectline_check = "NO"

            output_rows.append({
                "Region": region_code,
                "File Name": file,
                "Result": preheader_result,
                "Mail Pre-Header": mail_preheader,
                "Excel Pre-Header": excel_preheader_val,
                "Subjectline Check": subjectline_check
            })

        except Exception as e:

            output_rows.append({
                "Region": region_code,
                "File Name": file,
                "Result": "ERROR",
                "Mail Pre-Header": "",
                "Excel Pre-Header": "",
                "Subjectline Check": "",
                "Error": str(e)
            })

    if not output_rows:
        return "INFO: No .msg files discovered."

    output_df = pd.DataFrame(output_rows)

    if os.path.exists(output_excel):

        with pd.ExcelWriter(
            output_excel,
            engine="openpyxl",
            mode="a",
            if_sheet_exists="replace"
        ) as writer:

            output_df.to_excel(
                writer,
                sheet_name="Preheader Subjectline Check",
                index=False
            )

    else:

        with pd.ExcelWriter(
            output_excel,
            engine="openpyxl",
            mode="w"
        ) as writer:

            output_df.to_excel(
                writer,
                sheet_name="Preheader Subjectline Check",
                index=False
            )

    return "SUCCESS"