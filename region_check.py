# import os
# import pandas as pd
# import extract_msg

# # =========================
# # PATHLER
# # =========================
# qa_proofs_path = r"C:\Users\7000035179\Desktop\qa-consumer\new\QA Proofs"
# htmls_path = r"C:\Users\7000035179\Desktop\qa-consumer\new\HTMLs"
# translation_master_path = r"C:\Users\7000035179\Desktop\qa-consumer\new\Translation Master.xlsx"


# # =========================
# # EXCELDEN REGIONLARI AL
# # =========================
# df = pd.read_excel(
#     translation_master_path,
#     header=None
# )

# ilk_satir = df.iloc[0].astype(str).tolist()

# region_kodlari = []

# for item in ilk_satir:

#     item = item.strip()

#     if len(item) == 4 and item.isalpha():
#         region_kodlari.append(item)

# region_kodlari = list(set(region_kodlari))

# print("Bulunan Regionlar:")
# print(region_kodlari)


# # =========================
# # DOSYA İSMİNDEN REGION BUL
# # =========================
# def region_bul(dosya_adi):

#     for region in region_kodlari:

#         if region in dosya_adi:
#             return region

#     return None


# # =========================
# # DOSYA CONTENT OKU
# # =========================
# def dosya_icerigi_oku(dosya_yolu):

#     ext = os.path.splitext(dosya_yolu)[1].lower()

#     try:

#         # MSG DOSYASI
#         if ext == ".msg":

#             msg = extract_msg.Message(dosya_yolu)

#             content = ""

#             if msg.subject:
#                 content += msg.subject + "\n"

#             if msg.body:
#                 content += msg.body

#             return content

#         # HTML / TXT DOSYASI
#         else:

#             with open(
#                 dosya_yolu,
#                 "r",
#                 encoding="utf-8",
#                 errors="ignore"
#             ) as f:

#                 return f.read()

#     except Exception as e:

#         return f"HATA: {str(e)}"


# # =========================
# # REGION KONTROL
# # =========================
# def kontrol_region_kodu(icerik, region):

#     son_kisim = icerik[-500:].upper()

#     return "yes" if region.upper() in son_kisim else "no"


# # =========================
# # TÜM DOSYALARI TARA
# # =========================
# tum_klasorler = [
#     qa_proofs_path,
#     htmls_path
# ]

# print("\n| Dosya | Region | Sonuç |")
# print("|---|---|---|")

# for klasor in tum_klasorler:

#     for dosya_adi in os.listdir(klasor):

#         dosya_yolu = os.path.join(
#             klasor,
#             dosya_adi
#         )

#         if not os.path.isfile(dosya_yolu):
#             continue

#         bulunan_region = region_bul(dosya_adi)

#         if not bulunan_region:
#             continue

#         icerik = dosya_icerigi_oku(
#             dosya_yolu
#         )

#         sonuc = kontrol_region_kodu(
#             icerik,
#             bulunan_region
#         )

#         print(
#             f"| {dosya_adi} | "
#             f"{bulunan_region} | "
#             f"{sonuc} |"
#         )

import os
import pandas as pd
import extract_msg

def run_region_check(mail_folder, html_folder, excel_path, output_excel):
    if not os.path.exists(excel_path):
        return "ERROR: Master Excel file not found!"

    # 1. Excel'den Region Kodlarını Al
    df = pd.read_excel(excel_path, header=None)
    ilk_satir = df.iloc[0].astype(str).tolist()

    region_kodlari = []
    for item in ilk_satir:
        item = item.strip()
        if len(item) == 4 and item.isalpha():
            region_kodlari.append(item)

    region_kodlari = list(set(region_kodlari))
    if not region_kodlari:
        return "INFO: No region codes found in master excel."

    # Yardımcı Fonksiyonlar
    def region_bul(dosya_adi):
        for region in region_kodlari:
            if region.upper() in dosya_adi.upper():
                return region
        return None

    def dosya_icerigi_oku(dosya_yolu):
        ext = os.path.splitext(dosya_yolu)[1].lower()
        try:
            if ext == ".msg":
                msg = extract_msg.Message(dosya_yolu)
                content = ""
                if msg.subject:
                    content += msg.subject + "\n"
                if msg.body:
                    content += msg.body
                return content
            else:
                with open(dosya_yolu, "r", encoding="utf-8", errors="ignore") as f:
                    return f.read()
        except Exception as e:
            return f"HATA: {str(e)}"

    def kontrol_region_kodu(icerik, region):
        son_kisim = icerik[-500:].upper()
        return "YES" if region.upper() in son_kisim else "NO"

    # 2. Klasörleri Tara ve Veriyi Topla
    output_rows = []
    # gui.py'den gelen mail (QA Proofs) ve html klasörlerini listeye alıyoruz
    tum_klasorler = []
    if mail_folder and os.path.exists(mail_folder):
        tum_klasorler.append(mail_folder)
    if html_folder and os.path.exists(html_folder):
        tum_klasorler.append(html_folder)

    for klasor in tum_klasorler:
        for dosya_adi in os.listdir(klasor):
            dosya_yolu = os.path.join(klasor, dosya_adi)
            if not os.path.isfile(dosya_yolu):
                continue

            bulunan_region = region_bul(dosya_adi)
            if not bulunan_region:
                continue

            icerik = dosya_icerigi_oku(dosya_yolu)
            sonuc = kontrol_region_kodu(icerik, bulunan_region)

            output_rows.append({
                "File Name": dosya_adi,
                "Region": bulunan_region,
                "Result": sonuc
            })

    if not output_rows:
        return "INFO: No matching files found to check."

    # 3. Sonuçları Excel'e Yazdır (Sayfa Adı: Region Check)
    output_df = pd.DataFrame(output_rows)

    if os.path.exists(output_excel):
        with pd.ExcelWriter(output_excel, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
            output_df.to_excel(writer, sheet_name="Region Check", index=False)
    else:
        with pd.ExcelWriter(output_excel, engine="openpyxl", mode="w") as writer:
            output_df.to_excel(writer, sheet_name="Region Check", index=False)

    return "SUCCESS"