import os
import re
from glob import glob
import requests
import pandas as pd
from extract_msg import Message



def run_redirect_check(folder_path, output_excel):
    """
    Seçilen Proof Mails klasöründeki .msg ve .oft dosyalarını tarar, 
    içlerindeki URL'leri bulup yönlendirmelerini takip eder, 
    cid ve ccid parametrelerini ayıklayarak Excel'e kaydeder.
    """
    if not os.path.exists(folder_path):
        return "ERROR: Proof Mails folder not found!"

    # Hem .msg hem de .oft uzantılı proof mail dosyalarını listele
    msg_files = glob(os.path.join(folder_path, "*.msg")) + glob(os.path.join(folder_path, "*.oft"))
    
    if not msg_files:
        return "INFO: No .msg or .oft files discovered in the selected folder."

    # URL yakalama regex deseni
    url_pattern = r'https?://[^\s"\'>]+'

    # Tüm mailler genelinde nihai URL tekilleştirmesi için küme
    visited_final_urls = set()
    output_rows = []

    for msg_path in msg_files:
        filename = os.path.basename(msg_path)
        print(f"\nPROCESSING MSG FILE: {filename}")

        try:
            # .msg / .oft dosyasını oku
            msg = Message(msg_path)
            body = ""
            
            if msg.htmlBody:
                body = msg.htmlBody.decode(errors="ignore")
            elif msg.body:
                body = msg.body

            # Gövdeden URL'leri çıkart
            urls = re.findall(url_pattern, body)
            # Bu mail içerisindeki kaynak URL'leri kendi içinde tekilleştir
            urls = list(dict.fromkeys(urls))

            if not urls:
                continue

            for url in urls:
                # Teknik linkleri ve imaj dosyalarını filtrele
                if "w3.org" in url or url.lower().endswith(('.png', '.jpg', '.jpeg', '.gif', '.svg')):
                    continue

                try:
                    # Yönlendirmeleri takip et (Redirect check)
                    response = requests.get(url, allow_redirects=True, timeout=15)
                    final_url = response.url

                    # Eğer bu nihai yönlendirme URL'i daha önce işlendiyse atla
                    if final_url in visited_final_urls:
                        continue
                    
                    visited_final_urls.add(final_url)

                    # CID ve CCID Değerlerini Ayıkla
                    # cid_match = re.search(r'cid=([^&]+)', final_url)
                    # ccid_match = re.search(r'ccid=([^&]+)', final_url)

                    # cid = cid_match.group(1) if cid_match else "NOT FOUND"
                    # ccid = ccid_match.group(1) if ccid_match else "NOT FOUND"

                    # # Excel satırını oluştur
                    # output_rows.append({
                    #     "Mail File Name": filename,
                    #     "Original URL": url,
                    #     "Redirected URL": final_url,
                    #     "CID": cid,
                    #     "CCID": ccid,
                    #     "Status": "Success"
                    # })

                    # CCID Değerini Ayıkla
                    ccid_match = re.search(r'ccid=([^&]+)', final_url)
                    # ccid = ccid_match.group(1) if ccid_match else "NOT FOUND"
                    ccid = "Found" if ccid_match else "Not Found"

                    # Excel satırını oluştur
                    output_rows.append({
                        "Mail File Name": filename,
                        "Original URL": url,
                        "Redirected URL": final_url,
                        "CCID": ccid
                    })

                # except Exception as url_err:
                #     # Bağlantı sorunları veya korumalı linkler için hata satırı kaydet
                #     output_rows.append({
                #         "Mail File Name": filename,
                #         "Original URL": url,
                #         "Redirected URL": "COULD NOT RESOLVE",
                #         "CID": "ERROR",
                #         "CCID": "ERROR",
                #         "Status": f"Failed: {str(url_err)}"
                #     })
                
                
                except Exception as url_err:
                    print(f"URL error: {url_err}")

                    output_rows.append({
                        "Mail File Name": filename,
                        "Original URL": url,
                        "Redirected URL": "COULD NOT RESOLVE",
                        "CCID": "NOT FOUND"
                    })

        except Exception as msg_err:
            print(f"Warning: Error reading MSG file: {filename} | {msg_err}")
            continue

    if not output_rows:
        return "INFO: No valid URLs processed from mail files."

    # Dataframe oluşturma
    output_df = pd.DataFrame(output_rows)

    # Var olan Excel dosyasına yeni sayfa (Sheet) olarak ekleme mantığı
    try:
        if os.path.exists(output_excel):
            with pd.ExcelWriter(output_excel, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
                output_df.to_excel(writer, sheet_name="Redirect Link Results", index=False)
        else:
            with pd.ExcelWriter(output_excel, engine="openpyxl", mode="w") as writer:
                output_df.to_excel(writer, sheet_name="Redirect Link Results", index=False)
        return "SUCCESS"
    except Exception as e:
        return f"ERROR: Excel Write Failed: {str(e)}"