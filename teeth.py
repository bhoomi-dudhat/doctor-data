import pandas as pd
import time
import re
from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from webdriver_manager.chrome import ChromeDriverManager
from datetime import datetime
from bs4 import BeautifulSoup
import os

# === Folder Setup ===
input_folder = r"C:\Users\abc\Desktop\input_sheets"
output_folder = r"C:\Users\abc\Desktop\all_sheets"
os.makedirs(output_folder, exist_ok=True)

# === Setup headless browser ===
options = Options()
options.add_argument("--headless=new")
options.add_argument("--disable-gpu")
options.add_argument("--no-sandbox")
options.add_argument("--window-size=1920,1080")
driver = webdriver.Chrome(service=Service(ChromeDriverManager().install()), options=options)
wait = WebDriverWait(driver, 30)

# === Extract profile path from image src ===
def extract_profile_path(url):
    match = re.search(r"/Profile/PublicThumbnail/(.+)", url)
    return match.group(1) if match else None

# === Format address components ===
def parse_address_block(lines):
    clinic = lines[0] if len(lines) > 0 else "Null"
    addr_line = lines[1] if len(lines) > 1 else "Null"
    postcode = city = country = "Null"
    if len(lines) > 2:
        match = re.match(r"(.+),\s*(\S+)\s*,\s*(\S+)$", lines[2])
        if match:
            postcode, city, country = match.group(1), match.group(2), match.group(3)
    return clinic, addr_line, postcode, city, country

# === Scrape a single profile ===
def scrape_profile(url, no):
    print(f"Scraping [{no+1}]: {url}")
    data = {
        "No": no + 1,
        "Profile Link": url,
        "Name": "", "Profile Details 2": "", "GDC Number": "", "Treatemnts": "",
        "Contact Details 1 Clinic Name": "", "Contact Details 1 Address": "", "Contact Details 1 Postcode": "",
        "Contact Details 1 City": "", "Contact Details 1 Country": "", "Contact Details 1 Number": "",
        "Contact Details 1 Email": "", "Contact Details 1 Website": "", "Contact Details 1 FB": "", "Contact Details 1 Insta": "",

        "Contact Details 2 Clinic Name": "", "Contact Details 2 Address": "", "Contact Details 2 Postcode": "",
        "Contact Details 2 City": "", "Contact Details 2 Country": "", "Contact Details 2 Number": "",
        "Contact Details 2 Email": "", "Contact Details 2 Website": "",

        "Contact Details 3 Clinic Name": "", "Contact Details 3 Address": "", "Contact Details 3 Postcode": "",
        "Contact Details 3 City": "", "Contact Details 3 Country": "", "Contact Details 3 Number": "",
        "Contact Details 3 Email": "", "Contact Details 3 Website": "",

        "Office hours Monday": "", "Office hours Tuesday": "", "Office hours Wednesday": "",
        "Office hours Thursday": "", "Office hours Friday": "", "Office hours Saturday": "", "Office hours Sunday": "",
        "Payment accepted 1": "", "Payment accepted 2": "", "Payment accepted 3": "",
        "Biography": "", "Photo URL": ""
    }

    try:
        driver.get(url)
        time.sleep(1)
        try:
            wait.until(EC.element_to_be_clickable((By.ID, "onetrust-accept-btn-handler"))).click()
        except: pass

        wait.until(EC.presence_of_element_located((By.CLASS_NAME, "ProfileCard-module_profileTitle__B7pic")))
        soup = BeautifulSoup(driver.page_source, "html.parser")

        # Name
        name = soup.select_one(".ProfileCard-module_profileTitle__B7pic")
        if name:
            data["Name"] = name.get_text(strip=True)

        # Profile Details 2
        details = soup.select(".ProfileCard-module_details__ProUT")
        for d in details:
            if "provider since" in d.text.lower():
                data["Profile Details 2"] = d.text.strip()
                break

        # GDC Number
        gdc = soup.find_all("p", class_="dlbodyText2")
        for p in gdc:
            if "GDC number" in p.text:
                data["GDC Number"] = p.text.strip()

        # Treatments
        treat_section = soup.select("div[data-anchor-id='treatments_offered'] li")
        data["Treatemnts"] = ", ".join(t.get_text(strip=True) for t in treat_section)

        # Payment Accepted
        payments = soup.select("div[data-anchor-id='payment_accepted'] li")
        for i, p in enumerate(payments[:3]):
            data[f"Payment accepted {i+1}"] = p.get_text(strip=True)

        # Biography
        bio = soup.select_one("div[data-anchor-id='biography'] div.content")
        if bio:
            data["Biography"] = bio.get_text(strip=True)

        # Photo URL
        img = soup.find("img", alt="DoctorProfilePicture")
        if img:
            data["Photo URL"] = img.get("src")

        # Office Hours
        hours = soup.select(".WorkingTimeItem-module_timesheetRow__xC-ZM")
        for h in hours:
            parts = h.get_text(separator="|").split("|")
            if len(parts) == 2:
                data[f"Office hours {parts[0]}"] = parts[1]

        # Contact Details
        blocks = soup.select(".DoctorContactDetails-module_doctorContactDetailsItem__z-qCw")
        for i, block in enumerate(blocks[:3]):
            lines = block.get_text(separator="|").split("|")
            clinic, addr, postcode, city, country = parse_address_block(lines)
            data[f"Contact Details {i+1} Clinic Name"] = clinic
            data[f"Contact Details {i+1} Address"] = addr
            data[f"Contact Details {i+1} Postcode"] = postcode
            data[f"Contact Details {i+1} City"] = city
            data[f"Contact Details {i+1} Country"] = country

            for detail in lines[2:]:
                if "@" in detail:
                    data[f"Contact Details {i+1} Email"] = detail
                elif re.search(r"\+?\d[\d\s\-()]{5,}", detail):
                    data[f"Contact Details {i+1} Number"] = detail
                elif re.match(r"https?://|www\.", detail) or ".com" in detail or ".co.uk" in detail:
                    data[f"Contact Details {i+1} Website"] = detail

        # Social Links
        socials = soup.select(".DoctorContactDetails-module_socialsMediaIcons__se7Lq a")
        for link in socials:
            href = link.get("href", "")
            if "facebook" in href:
                data["Contact Details 1 FB"] = href
            elif "instagram" in href:
                data["Contact Details 1 Insta"] = href
            elif "http" in href:
                data["Contact Details 1 Website"] = href

    except Exception as e:
        print(f"Error scraping: {e}")

    return data

# === Loop through Excel files ===
base_url = "https://www.invisalign.co.uk/doctor-profile/"
print("Scraping started at:", datetime.now().strftime("%H:%M:%S"))

for file in os.listdir(input_folder):
    if file.endswith(".xlsx"):
        file_path = os.path.join(input_folder, file)
        df = pd.read_excel(file_path)
        urls = df["ProfileImage-module_ProfileImage__I0jpa src"].dropna()

        all_data = []
        for i, img_url in enumerate(urls):
            prof_path = extract_profile_path(img_url)
            if prof_path:
                full_url = base_url + prof_path
                max_retries = 3
                for attempt in range(max_retries):
                    result = scrape_profile(full_url, i)
                    if result and result["Name"]:
                        all_data.append(result)
                        break
                    else:
                        print(f"Retry {attempt+1} failed for profile: {full_url}")
                        time.sleep(2)

        original_name = os.path.splitext(file)[0]
        filename = f"invisalign_profiles_{original_name}.xlsx"
        output_file = os.path.join(output_folder, filename)

        df_output = pd.DataFrame(all_data).fillna("Null")
        df_output.to_excel(output_file, index=False)

        print(f"✅ Saved: {output_file}")
        print(f"🔢 Total valid profiles: {len(all_data)}")

# === Quit driver ===
driver.quit()
print("✅ All files processed.")
