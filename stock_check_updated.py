import asyncio
import os
import re
import unicodedata
import pandas as pd
from playwright.async_api import async_playwright

# İçeride kalmasını istediğiniz sabit dosya yolu
STOCK_COPIES = r"\\43.194.28.191\fileshare\Groups\Sony Global Business Services\005 MCS\02)Comms_Services\Internal\SEU_COMMS\SEU Comms & RPA Common\QA Project\Stock Copies.xlsx"

RE_SPACES = re.compile(r"\s+")
RE_HIDDEN = re.compile(r'[\u200b-\u200d\uFEFF]')

def normalize_text(t: str) -> str:
    if not t or pd.isna(t):
        return ""
    t = unicodedata.normalize('NFKC', str(t))
    t = t.replace('\xa0', ' ')
    t = RE_HIDDEN.sub('', t)
    t = RE_SPACES.sub(' ', t).strip()
    return t

def get_region_link_and_keyword_data(translation_excel):

    if not os.path.exists(translation_excel):
        return "ERROR: Translation Master file not found!"
    if not os.path.exists(STOCK_COPIES):
        return f"ERROR: Stock Copies file missing at: {STOCK_COPIES}"

    translation_df = pd.read_excel(translation_excel, header=None)
    stock_df = pd.read_excel(STOCK_COPIES, header=None)
    results = []

    for col in translation_df.columns:
        region_name = str(translation_df.iloc[0, col]).strip()
        column_values = translation_df[col].astype(str)

        product_links = column_values[
            column_values.str.contains("products", case=False, na=False)
        ].tolist()

        if not product_links:
            continue

        matched_stock_col = None
        for stock_col in stock_df.columns:
            stock_region = str(stock_df.iloc[0, stock_col]).strip()
            if stock_region.lower() == region_name.lower():
                matched_stock_col = stock_col
                break

        if matched_stock_col is None:
            print(f"[UYARI] Stock file içinde region bulunamadı: {region_name}")
            continue

        keyword = str(stock_df.iloc[1, matched_stock_col]).strip()

        for link in product_links:
            results.append({
                "region": region_name,
                "url": str(link).strip(),
                "keyword": keyword
            })

    return results

async def close_popups(page):
    try:
        cookie_button = page.locator("#onetrust-accept-btn-handler").first
        await cookie_button.wait_for(state="visible", timeout=2000)
        await cookie_button.click(force=True)
        await page.wait_for_timeout(500)
    except Exception:
        pass

    popup_selectors = [
        ".prospect-popup-close", "[aria-label='Close']", ".modal-close",
        ".popup-close", ".newsletter-close", "button.close"
    ]
    for selector in popup_selectors:
        try:
            popup = page.locator(selector).first
            if await popup.is_visible():
                await popup.click(force=True)
                await page.wait_for_timeout(500)
                break
        except Exception:
            pass

async def run_stock_check_async(excel_path, output_excel):
    all_data = get_region_link_and_keyword_data(excel_path)
    
    if isinstance(all_data, str) and "ERROR" in all_data:
        return all_data
    
    if not all_data:
        return "INFO: No links matching 'products' found to process stock check."

    output_rows = []

    async with async_playwright() as p:
        browser = await p.chromium.launch(
            headless=True,
            args=[
                "--disable-blink-features=AutomationControlled",
                "--disable-features=IsolateOrigins,site-per-process",
                "--use-fake-ui-for-media-stream",
                "--use-fake-device-for-media-stream"
            ]
        )

        context = await browser.new_context(
            viewport={"width": 1920, "height": 1080},
            ignore_https_errors=True,
            user_agent="Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/122.0.0.0 Safari/537.36",
            locale="tr-TR,tr;q=0.9,en-US;q=0.8,en;q=0.7",
            extra_http_headers={
                "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,image/avif,image/webp,image/apng,*/*;q=0.8",
                "Accept-Language": "tr-TR,tr;q=0.9,en-US;q=0.8,en;q=0.7",
                "Sec-Ch-Ua": '"Chromium";v="122", "Not(A:Brand";v="24", "Google Chrome";v="122"',
                "Sec-Ch-Ua-Mobile": "?0",
                "Sec-Ch-Ua-Platform": '"Windows"',
                "Sec-Fetch-Dest": "document",
                "Sec-Fetch-Mode": "navigate",
                "Sec-Fetch-Site": "none",
                "Sec-Fetch-User": "?1",
                "Upgrade-Insecure-Requests": "1"
            }
        )

        page = await context.new_page()

        # Performans için statik dosyaları engelleme
        await page.route(
            "**/*.{png,jpg,jpeg,gif,svg,css,woff,otf,woff2,ttf}", 
            lambda route: route.abort()
        )

        # Stealth maskeleme script enjeksiyonu
        await page.add_init_script("""
            Object.defineProperty(navigator, 'webdriver', { get: () => undefined });
            Object.defineProperty(navigator, 'plugins', { get: () => [1, 2, 3, 4, 5] });
            Object.defineProperty(navigator, 'languages', { get: () => ['tr-TR', 'tr', 'en-US', 'en'] });
            window.chrome = { runtime: {} };
        """)

        for item in all_data:
            region = item["region"]
            url = item["url"]
            keyword = item["keyword"]

            normalized_keyword = normalize_text(keyword)
            if not normalized_keyword:
                continue

            stock_status = "Error"  # Default durum fallback'i
            execution_log = "Success"

            try:
                print(f"Checking Stock -> Region: {region} | URL: {url}")
                await page.goto(url, wait_until="domcontentloaded", timeout=40000)
                await close_popups(page)
                await page.wait_for_timeout(1000)

                search_script = """
                (target) => {
                    const normalize = (t) => {
                        return t
                            .normalize('NFKC')
                            .replace(/[\\u200b-\\u200d\\uFEFF]/g, '')
                            .replace(/\\u00a0/g, ' ')
                            .replace(/\\s+/g, ' ')
                            .trim();
                    };
                    let collectedText = '';
                    if (document.body) {
                        collectedText = document.body.innerText || document.body.textContent || '';
                    }
                    const finalText = normalize(collectedText).toLowerCase();
                    const finalTarget = normalize(target).toLowerCase();
                    return finalText.includes(finalTarget);
                }
                """

                found = await page.evaluate(search_script, normalized_keyword)
                
                # Mantık: Text sitede bulunduysa (Örn: 'Out of stock' yazısı var) -> Stok yok ("No")
                # Text bulunamadıysa (Örn: Sitede o uyarı yok, ürün satılabilir durumda) -> Stok var ("Yes")
                stock_status = "No" if found else "Yes"

            except Exception as e:
                execution_log = f"Exception: {str(e)}"
                stock_status = "Check Failed"

            output_rows.append({
                "Region": region,
                "URL": url,
                "Keyword Searched": keyword,
                "Text Found In Page": "YES" if stock_status == "No" else ("NO" if stock_status == "Yes" else "ERROR"),
                "Stock": stock_status,
                "Log": execution_log
            })

        await browser.close()

    # Excel Yazma Aşaması (url_updated.py mantığıyla birebir aynı)
    output_df = pd.DataFrame(output_rows)
    if os.path.exists(output_excel):
        with pd.ExcelWriter(output_excel, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
            output_df.to_excel(writer, sheet_name="Stock Results", index=False)
    else:
        with pd.ExcelWriter(output_excel, engine="openpyxl", mode="w") as writer:
            output_df.to_excel(writer, sheet_name="Stock Results", index=False)

    return "SUCCESS"

def run_stock_check(excel_path, output_excel):
    """Tkinter / Senkron taraftan çağrılabilmesi için sarmalayıcı fonksiyon"""
    return asyncio.run(run_stock_check_async(excel_path, output_excel))