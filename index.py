from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support.ui import Select
from selenium.webdriver.support import expected_conditions as EC
import pandas as pd
import time
start_time = time.time()

# ----------------- SETUP -----------------
chromedriver_path = r"C:\Users\user\Downloads\chromedriver-win32\chromedriver-win32\chromedriver.exe"
service = Service(chromedriver_path)
driver = webdriver.Chrome(service=service)

# Open Siebel login page
driver.get("https://ripl-dms.renault-india.com/siebel/app/edealer/enu?SWECmd=Start&")
time.sleep(3)

# Login
driver.find_element(By.ID, "s_swepi_1").send_keys("CLKBCRESER")
driver.find_element(By.ID, "s_swepi_2").send_keys("Cuddalore@0205")
driver.find_element(By.ID, "s_swepi_22").click()
time.sleep(3)

# ----------------- STEP 2: Read Excel -----------------
df = pd.read_excel("input.xlsx")  # Excel file in the same folder

# Prepare list to collect valid output rows
output_rows = []

# Loop through all input rows
for index, row in df.iterrows():
    vin_value = row["VIN"]
    engine_value = row["Engine_number"]

    # ----------------- Click Vehicles tab -----------------
    js_vehicles_click = """
    var elements = document.querySelectorAll('a.ui-tabs-anchor');
    for (var i=0; i<elements.length; i++) {
        if (elements[i].textContent.includes('Vehicles')) {
            elements[i].click();
            break;
        }
    }
    """
    driver.execute_script(js_vehicles_click)
    time.sleep(3)

    # ----------------- STEP 1: Click Query button -----------------
    query_btn = WebDriverWait(driver, 10).until(
        EC.element_to_be_clickable((By.XPATH, "//button[contains(@class,'siebui-icon-newquery')]"))
    )
    driver.execute_script("arguments[0].click();", query_btn)
    time.sleep(2)

    # ----------------- STEP 3: Process Engine Number -----------------
    engine_processed = engine_value[engine_value.find('E'):] if 'E' in engine_value else engine_value[-7:]

    # ----------------- STEP 4: Fill the input fields -----------------
    vin_input = WebDriverWait(driver, 10).until(
        EC.presence_of_element_located((By.NAME, "s_1_1_0_0"))
    )
    vin_input.clear()
    vin_input.send_keys(vin_value)

    engine_input = driver.find_element(By.NAME, "s_1_1_4_0")
    engine_input.clear()
    engine_input.send_keys(engine_processed)

    # ----------------- STEP 5: Click Go -----------------
    go_btn = driver.find_element(By.XPATH, "//button[contains(@class,'siebui-icon-executequery')]")
    driver.execute_script("arguments[0].click();", go_btn)
    time.sleep(3)

    # ----------------- STEP 6: Click Asset Number -----------------
    asset_number_link = WebDriverWait(driver, 10).until(
        EC.element_to_be_clickable((By.ID, "s_1_1_2_0_mb"))
    )
    driver.execute_script("arguments[0].click();", asset_number_link)
    time.sleep(3)

    # Odometer
    odometer_td = WebDriverWait(driver, 10).until(
        EC.presence_of_element_located((By.ID, "1_s_4_l_Current_Mileage"))
    )
    odometer_text = odometer_td.get_attribute("title").strip()
    odometer = int(odometer_text.replace(",", ""))


    # Date and time
    date_td = driver.find_element(By.ID, "1_s_4_l_Closed_Date")
    date_val = date_td.get_attribute("title")

    # Organization name
    org_input = driver.find_element(By.ID, "1_s_4_l_Organization")
    organization = org_input.text.strip()

    # RO Type
    ro_td = driver.find_element(By.ID, "1_s_2_l_IBM_RO_Type")
    ro_type = ro_td.get_attribute("title")

    valid_ro_types = ["1FS", "2FS", "3FS", "PM"]

    if ro_type in valid_ro_types:
        output_rows.append({
            "VIN": vin_value,
            "Engine number": engine_processed,
            "RO Type": ro_type,
            "Odometer Reading": odometer,
            "Date": date_val,
            "organization name": organization
        })
        print(f"Row {index+1}: Data saved.")
    else:
        print(f"Row {index+1}: RO Type not valid, no data saved.")

    # Click Home tab to return to homepage if not the last row
    if index != len(df) - 1:
        js_home_click = """
        var elements = document.querySelectorAll('a.ui-tabs-anchor');
        for (var i=0; i<elements.length; i++) {
            if (elements[i].textContent.includes('Home')) {
                elements[i].click();
                break;
            }
        }
        """
        driver.execute_script(js_home_click)
        time.sleep(5)

# Save all valid output data to Excel
df_output = pd.DataFrame(output_rows)
df_output.to_excel("output.xlsx", index=False)
print("All data processed and saved to output.xlsx")

# ----------------- Track total execution time -----------------
end_time = time.time()
elapsed_time = end_time - start_time
elapsed_minutes = int(elapsed_time // 60)
elapsed_seconds = int(elapsed_time % 60)
print(f"Program finished in {elapsed_minutes} min {elapsed_seconds} sec")

driver.quit()