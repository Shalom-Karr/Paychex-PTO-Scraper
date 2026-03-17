import pandas as pd
import os
import time
import re
import numpy as np
from datetime import datetime, timedelta
from concurrent.futures import ThreadPoolExecutor
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.chrome.service import Service
from selenium.common.exceptions import TimeoutException, StaleElementReferenceException, NoSuchElementException
from colorama import init, Fore, Style
from webdriver_manager.chrome import ChromeDriverManager
from dotenv import load_dotenv

load_dotenv()

# --- FIX: Force colors for Windows PowerShell ---
init(autoreset=True, convert=True)

# --- CONFIGURATION ---
DRIVER_PATH = os.path.abspath('.\\chromedriver.exe')
INITIAL_WEBSITE_URL = "https://myapps.paychex.com/"
PAYCHEX_USERNAME = os.getenv("PAYCHEX_USERNAME")
PAYCHEX_PASSWORD = os.getenv("PAYCHEX_PASSWORD")

EXCEL_FILE_PATH = 'employee_pto_data.xlsx'
SHEET_NAME = 'Sheet1'
LINK_IDENTIFIER_COLUMN = 'Employee ID'
PROCESSING_RESULT_COLUMN = 'PTO Hours'

NUM_THREADS = 3 
ERROR_SCREENSHOT_DIR = "error_screenshots"

if not os.path.exists(ERROR_SCREENSHOT_DIR):
    os.makedirs(ERROR_SCREENSHOT_DIR)

class PaychexPTOWorker:
    def __init__(self, thread_id):
        self.thread_id = thread_id
        self.tag = f"[Thread-{thread_id}]"
        
        service = Service(ChromeDriverManager().install())
        options = webdriver.ChromeOptions()
        options.add_argument("--start-maximized")
        options.add_experimental_option('excludeSwitches', ['enable-logging'])
        
        self.driver = webdriver.Chrome(service=service, options=options)
        self.wait = WebDriverWait(self.driver, 15)
        self.short_wait = WebDriverWait(self.driver, 5) 
        self.last_balance_element = None 
        self.last_captured_value = None 

    def log(self, message, progress="", level="INFO"):
        t_stamp = datetime.now().strftime('%H:%M:%S')
        prog_tag = f" {progress}" if progress else ""
        
        if level == "ERROR": color = Fore.RED + Style.BRIGHT
        elif level == "SUCCESS": color = Fore.GREEN + Style.BRIGHT
        elif level == "WARN": color = Fore.YELLOW
        else: color = Fore.WHITE

        print(f"{Fore.CYAN}[{t_stamp}] {self.tag}{prog_tag} {color}{message}")

    def capture_failure(self, emp_id):
        try:
            timestamp = datetime.now().strftime("%H-%M-%S")
            filename = f"{ERROR_SCREENSHOT_DIR}\\PTO_Error_{emp_id}_{timestamp}.png"
            self.driver.save_screenshot(filename)
        except: pass

    def handle_2fa(self):
        self.log("!!! 2FA REQUIRED !!! Please approve on device.", level="WARN")
        people_icon_loc = (By.CSS_SELECTOR, "[data-payxautoid='paychex.app.landing.shared.partyListIcon.partyListButton']")
        for _ in range(24): 
            if len(self.driver.find_elements(*people_icon_loc)) > 0:
                self.log("Login detected!", level="SUCCESS")
                return True
            time.sleep(5)
        return False

    def login(self):
        self.driver.get(INITIAL_WEBSITE_URL)
        try:
            self.wait.until(EC.visibility_of_element_located((By.CSS_SELECTOR, "input[data-payxautoid='payx.login.usernameOnly.card.username.input']"))).send_keys(PAYCHEX_USERNAME)
            self.driver.find_element(By.CSS_SELECTOR, "button[data-payxautoid='payx.login.usernameOnly.card.signInButton']").click()
            
            self.wait.until(EC.visibility_of_element_located((By.CSS_SELECTOR, "input[data-payxautoid='payx.login.usernamePassword.card.password.input']"))).send_keys(PAYCHEX_PASSWORD)
            self.driver.find_element(By.CSS_SELECTOR, "button[data-payxautoid='payx.login.usernamePassword.card.signInButton']").click()

            if self.handle_2fa():
                self.wait.until(EC.element_to_be_clickable((By.CSS_SELECTOR, "[data-payxautoid='paychex.app.landing.shared.partyListIcon.partyListButton']"))).click()
                time.sleep(3)
                return True
            return False
        except Exception as e:
            self.log(f"Login failed: {e}", level="ERROR")
            return False

    def soft_reset_ui(self):
        """Attempts to close drawers using multiple known Close Button IDs."""
        try:
            # 1. Try hitting Escape
            webdriver.ActionChains(self.driver).send_keys(Keys.ESCAPE).perform()
            time.sleep(0.5)
            
            # 2. Try Standard Overview Close Button
            close_btns = self.driver.find_elements(By.CSS_SELECTOR, "[data-payxautoid='paychex.app.party.overviewDrawer.closeButton']")
            if close_btns and close_btns[0].is_displayed():
                close_btns[0].click()
                time.sleep(0.5)

            # 3. Try Time-Off Specific Close Button (FIX: Added based on your HTML dump)
            to_close_btns = self.driver.find_elements(By.CSS_SELECTOR, "[data-payxautoid='paychex.app.party.adminPartyDrawer.timeOff.header.unifiedHeader.close']")
            if to_close_btns and to_close_btns[0].is_displayed():
                to_close_btns[0].click()
                time.sleep(0.5)

            # 4. Clear Search
            search_box = self.driver.find_elements(By.CSS_SELECTOR, "input[data-payxautoid='paychex.app.party.search.input']")
            if search_box:
                search_box[0].send_keys(Keys.CONTROL + "a")
                search_box[0].send_keys(Keys.DELETE)
            
            time.sleep(1)
        except: pass

    def hard_reset(self):
        """Full page reload."""
        try:
            self.driver.get(INITIAL_WEBSITE_URL)
            time.sleep(5) 
            self.wait.until(EC.element_to_be_clickable((By.CSS_SELECTOR, "[data-payxautoid='paychex.app.landing.shared.partyListIcon.partyListButton']"))).click()
            time.sleep(3)
        except Exception as e:
            self.log(f"Hard Reset Failed: {e}", level="ERROR")

    def process_employee(self, employee_id, prog_str):
        search_input_loc = (By.CSS_SELECTOR, "input[data-payxautoid='paychex.app.party.search.input']")
        emp_result_loc = (By.CSS_SELECTOR, "div.partylist-person-container")
        time_off_card_loc = (By.CSS_SELECTOR, "[data-payxautoid='paychex.app.party.overviewDrawer.launch.card.timeOff.content']")
        balance_loc = (By.CSS_SELECTOR, "[data-payxautoid='paychex.app.party.views.timeOff.policy.0.upperRight.label']")
        
        # --- ROBUST NO-POLICY LOCATORS ---
        no_policy_id = (By.CSS_SELECTOR, "[data-payxautoid='paychex.app.party.partyList.drawer.timeOff.emptyState.title']")
        no_policy_class = (By.CLASS_NAME, "empty-state-container")

        self.log(f"STARTING: {employee_id}", prog_str)
        TOTAL_ATTEMPTS = 6

        for attempt in range(TOTAL_ATTEMPTS):
            try:
                # 1. Search
                try:
                    search_input = self.wait.until(EC.element_to_be_clickable(search_input_loc))
                except TimeoutException:
                    self.soft_reset_ui()
                    search_input = self.wait.until(EC.element_to_be_clickable(search_input_loc))

                search_input.click()
                search_input.clear()
                search_input.send_keys(str(employee_id))
                time.sleep(1.5)

                # 2. Click Result
                result_btn = self.wait.until(EC.element_to_be_clickable(emp_result_loc))
                
                if self.last_balance_element:
                    try:
                        result_btn.click()
                        self.short_wait.until(EC.staleness_of(self.last_balance_element))
                    except: pass
                else:
                    result_btn.click()

                # 3. Extraction
                raw_text = ""
                is_no_policy = False
                
                try:
                    # A. Check Dashboard (Fast Check)
                    balance_elem = self.short_wait.until(EC.visibility_of_element_located(balance_loc))
                    raw_text = balance_elem.text
                    self.last_balance_element = balance_elem 
                except TimeoutException:
                    # B. Check Card 
                    # FIX: If card click fails, we assume drawer might ALREADY be open from previous error.
                    try:
                        card = self.wait.until(EC.element_to_be_clickable(time_off_card_loc))
                        card.click()
                    except Exception as click_error:
                        # Log that we couldn't click, but continue to check for content anyway
                        pass 
                    
                    try:
                        # C. Drawer Open -> Look for Balance (Short wait)
                        balance_elem = self.short_wait.until(EC.visibility_of_element_located(balance_loc))
                        raw_text = balance_elem.text
                        self.last_balance_element = balance_elem
                    except TimeoutException:
                        # D. Look for "No Policy" (FULL WAIT)
                        try:
                            # FIX: Use presence_of_element_located (doesn't require visibility, just existence)
                            self.wait.until(EC.presence_of_element_located(no_policy_id))
                            raw_text = "No Policy"
                            is_no_policy = True
                            self.log("Detected: No Policy (ID Present)", prog_str, level="WARN")
                        except TimeoutException:
                            try:
                                # Fallback: Check class presence
                                self.short_wait.until(EC.presence_of_element_located(no_policy_class))
                                raw_text = "No Policy"
                                is_no_policy = True
                                self.log("Detected: No Policy (Class Present)", prog_str, level="WARN")
                            except TimeoutException:
                                # Ultimate Fallback: Source scan
                                if "Everyone needs time off" in self.driver.page_source:
                                    raw_text = "No Policy"
                                    is_no_policy = True
                                    self.log("Detected: No Policy (Source Scan)", prog_str, level="WARN")
                                else:
                                    raise Exception("Drawer empty: Neither Balance nor 'No Policy' text found.")

                # Safety Check
                if not is_no_policy and self.last_captured_value is not None and raw_text == self.last_captured_value:
                    time.sleep(2.0)
                    try:
                        raw_text = self.driver.find_element(*balance_loc).text
                    except: pass

                self.last_captured_value = raw_text

                # 4. Cleaning
                if is_no_policy:
                    final_val = "No Policy"
                elif "hours" in raw_text.lower():
                    match = re.search(r'[-\d.]+', raw_text)
                    final_val = match.group(0) if match else "Parse Error"
                else:
                    final_val = raw_text if raw_text else "0"

                self.log(f"SUCCESS: Captured {final_val}", prog_str, level="SUCCESS")
                self.soft_reset_ui()
                return final_val

            except Exception as e:
                self.log(f"Attempt {attempt+1}/{TOTAL_ATTEMPTS} Failed: {str(e)[:50]}", prog_str, level="WARN")
                
                # --- DEBUG HTML DUMP ---
                try:
                    drawer_elem = self.driver.find_element(By.TAG_NAME, "png-party-time-off-drawer")
                    html_dump = drawer_elem.get_attribute('outerHTML')
                    print(f"{Fore.MAGENTA}--- [DEBUG HTML START] ---\n{html_dump}\n--- [DEBUG HTML END] ---")
                except: pass
                # -----------------------

                if attempt == TOTAL_ATTEMPTS - 1:
                    self.capture_failure(employee_id)
                    self.log(f"GIVING UP on {employee_id}", prog_str, level="ERROR")
                    return "Error"
                elif attempt == 2:
                    self.log("Reloading Page...", prog_str, level="ERROR")
                    self.hard_reset()
                else:
                    self.soft_reset_ui()
                    time.sleep(2)

    def close(self):
        self.driver.quit()

def pto_task(chunk, t_id):
    try:
        print(f"DEBUG: Thread {t_id} starting...") # ADDED
        worker = PaychexPTOWorker(t_id)
        
        if not worker.login():
            print(f"DEBUG: Thread {t_id} Login Failed") # ADDED
            worker.close(); return chunk
        
        total = len(chunk)
        start_time = time.time()

        for i, (idx, row) in enumerate(chunk.iterrows(), 1):
            # ETR Calc
            etr_str = "Calc..."
            if i > 1:
                avg = (time.time() - start_time) / (i - 1)
                rem = int(avg * (total - (i - 1)))
                etr_str = str(timedelta(seconds=rem))

            prog_str = f"[{i}/{total}] (ETR: {etr_str})"
            eid = str(row[LINK_IDENTIFIER_COLUMN])
            res = worker.process_employee(eid, prog_str)
            chunk.at[idx, PROCESSING_RESULT_COLUMN] = res
        
        worker.close()
        return chunk
    except Exception as e:
        print(f"\nCRITICAL ERROR IN THREAD {t_id}: {e}\n") # ADDED
        import traceback
        traceback.print_exc() # ADDED
        return chunk

if __name__ == "__main__":
    start_main = time.time()
    print(f"{Fore.CYAN}{Style.BRIGHT}" + "="*60)
    print(f"{Fore.YELLOW}   🚀  PAYCHEX PTO SCRAPER - ULTIMATE EDITION")
    print(f"{Fore.CYAN}" + "="*60 + "\n")
    
    df = pd.read_excel(EXCEL_FILE_PATH, sheet_name=SHEET_NAME, dtype={LINK_IDENTIFIER_COLUMN: str})
    
    if PROCESSING_RESULT_COLUMN not in df.columns: df[PROCESSING_RESULT_COLUMN] = ""
    df[PROCESSING_RESULT_COLUMN] = df[PROCESSING_RESULT_COLUMN].astype(object)

    row_count = len(df)
    active_browsers = 1 if row_count < 20 else NUM_THREADS
    print(f"📄 File Loaded: {row_count} employees.")
    print(f"🌍 Browsers Launching: {active_browsers}\n")
    
    chunk_size = int(np.ceil(row_count / active_browsers))
    chunks = [df.iloc[i:i + chunk_size].copy() for i in range(0, row_count, chunk_size)]

    with ThreadPoolExecutor(max_workers=active_browsers) as executor:
        futures = []
        for i, chunk in enumerate(chunks):
            if i >= active_browsers: break
            futures.append(executor.submit(pto_task, chunk, i+1))
            if i < active_browsers - 1:
                print(f"{Fore.YELLOW}Waiting 45s before Browser {i+2} (2FA safety)...")
                time.sleep(45) 

        results = [f.result() for f in futures]

    final_df = pd.concat(results)
    final_df.to_excel("paychex_pto_FINAL.xlsx", index=False)

    elapsed = time.time() - start_main
    success = len(final_df[final_df[PROCESSING_RESULT_COLUMN] != "Error"])
    failed = row_count - success

    print(f"\n{Fore.CYAN}{Style.BRIGHT}" + "="*60)
    print(f"{Fore.YELLOW}   📊  FINAL REPORT")
    print(f"{Fore.CYAN}" + "="*60)
    print(f"⏱️  Total Time:   {str(timedelta(seconds=int(elapsed)))}")
    print(f"✅  Success:      {Fore.GREEN}{success}")
    print(f"❌  Failed:       {Fore.RED}{failed}")
    if failed > 0: print(f"📸  Screenshots:  {Fore.WHITE}Check '{ERROR_SCREENSHOT_DIR}'")
    print(f"{Fore.CYAN}" + "="*60)