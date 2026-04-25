import json, base64, os, time, sys, subprocess

def install_requirements():
    required = ["pandas", "openpyxl", "cryptography", "playwright"]
    for pkg in required:
        try:
            __import__(pkg)
        except ImportError:
            print(f"📦 Installing missing dependency: {pkg}...")
            subprocess.check_call([sys.executable, "-m", "pip", "install", pkg])
    
    # Ensure Playwright browser is installed
    try:
        from playwright.sync_api import sync_playwright
        with sync_playwright() as p:
            p.chromium.launch()
    except Exception:
        print("🌐 Installing Playwright Chromium browser...")
        subprocess.check_call([sys.executable, "-m", "playwright", "install", "chromium"])

# Auto-install before main imports
install_requirements()

import pandas as pd
import xml.etree.ElementTree as ET
from playwright.sync_api import sync_playwright
from cryptography import x509
from datetime import datetime, timezone
from openpyxl.utils import get_column_letter

CUSTOMERS_FILE = "customers.json"
EXCEL_FILE = "customer_certificates.xlsx"

def load_customers():
    if not os.path.exists(CUSTOMERS_FILE):
        return []
    with open(CUSTOMERS_FILE, 'r') as f:
        return json.load(f)

def extract_cert_dates(cert_file):
    try:
        with open(cert_file, "rb") as f:
            cert_data = f.read()
        cert = x509.load_pem_x509_certificate(cert_data)
        try:
            valid_from = cert.not_valid_before_utc
            valid_to = cert.not_valid_after_utc
            now = datetime.now(timezone.utc)
        except AttributeError:
            valid_from = cert.not_valid_before
            valid_to = cert.not_valid_after
            now = datetime.now() # Naive for older cryptography
            
        status = "Expired" if now > valid_to else "Active"
        return valid_from.strftime('%d/%m/%Y'), valid_to.strftime('%d/%m/%Y'), status
    except Exception as e:
        print(f"Error extracting dates: {e}")
        return "N/A", "N/A", "Unknown"

def log_to_excel(customer_name, from_date, to_date, status):
    data = {"Customer Name": [customer_name], "Valid From": [from_date], "Valid To": [to_date], "Status": [status]}
    df_new = pd.DataFrame(data)
    
    # Read existing data starting from row 4 (where headers are)
    if os.path.exists(EXCEL_FILE):
        try:
            df_old = pd.read_excel(EXCEL_FILE, skiprows=3) # Skip title rows
            df_final = pd.concat([df_old, df_new], ignore_index=True)
        except:
            df_final = df_new
    else:
        df_final = df_new

    with pd.ExcelWriter(EXCEL_FILE, engine='openpyxl') as writer:
        # Step 1: Write data starting from row 4
        df_final.to_excel(writer, index=False, startrow=3, sheet_name='Certificates')
        workbook = writer.book
        worksheet = writer.sheets['Certificates']
        
        from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
        
        # Define Styles
        title_font = Font(name='Calibri', size=24, bold=True, color="0070C0")
        header_font = Font(name='Calibri', bold=True, color="FFFFFF")
        header_fill = PatternFill(start_color="0070C0", end_color="0070C0", fill_type="solid")
        border_side = Side(style='thin', color="000000")
        full_border = Border(left=border_side, right=border_side, top=border_side, bottom=border_side)
        center_align = Alignment(horizontal="center", vertical="center")
        left_align = Alignment(horizontal="left", vertical="center")

        # Step 2: Add Main Heading (Row 1)
        worksheet.merge_cells('A1:D2')
        title_cell = worksheet['A1']
        title_cell.value = "OTDS Federation SSO Certificate Check"
        title_cell.font = title_font
        title_cell.alignment = center_align
        
        # Apply border to merged title area
        for row in range(1, 3):
            for col in range(1, 5):
                worksheet.cell(row=row, column=col).border = Border(
                    top=border_side if row==1 else None,
                    bottom=border_side if row==2 else None,
                    left=border_side if col==1 else None,
                    right=border_side if col==4 else None
                )

        # Step 3: Format Column Headers (Row 4)
        for col in range(1, 5):
            cell = worksheet.cell(row=4, column=col)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = center_align
            cell.border = full_border

        # Step 4: Format Data Cells (Row 5 onwards)
        for row in range(5, 5 + len(df_final)):
            for col in range(1, 5):
                cell = worksheet.cell(row=row, column=col)
                cell.border = full_border
                cell.alignment = left_align if col == 1 else center_align
                
                # Highlight "Expired" status in Red
                if col == 4 and cell.value == "Expired":
                    cell.font = Font(color="FF0000", bold=True)

        # Final Adjustments: Column Widths (Row 4 onwards to skip merged title)
        for col_idx in range(1, 5):
            max_length = 0
            column_letter = get_column_letter(col_idx)
            for row in range(4, 4 + len(df_final) + 1): # Scan headers + data
                cell_val = worksheet.cell(row=row, column=col_idx).value
                if cell_val:
                    if len(str(cell_val)) > max_length:
                        max_length = len(str(cell_val))
            worksheet.column_dimensions[column_letter].width = max_length + 5

    print(f"Logged {customer_name} to {EXCEL_FILE} with status: {status}")

def extract_certificate_from_xml(xml_data):
    try:
        root = ET.fromstring(xml_data)
        cert = root.find(".//{*}X509Certificate")
        if cert is not None: return cert.text.strip()
        namespaces = {'ds': 'http://www.w3.org/2000/09/xmldsig#'}
        cert = root.find(".//ds:X509Certificate", namespaces)
        if cert is not None: return cert.text.strip()
        raise Exception("X509Certificate tag not found in XML")
    except Exception as e:
        print(f"Error parsing XML: {e}")
        return None

def main():
    customers = load_customers()
    if not customers:
        print(f"No customers found in {CUSTOMERS_FILE}")
        return

    # Fresh Run: Clear previous report data
    if os.path.exists(EXCEL_FILE):
        try:
            os.remove(EXCEL_FILE)
            print(f"🧹 Cleared previous report: {EXCEL_FILE}")
        except PermissionError:
            print(f"❌ Error: Could not clear {EXCEL_FILE}. Please close the file if it's open in Excel.")
        except Exception as e:
            print(f"⚠️ Could not clear previous report: {e}")

    processed_customers = set()

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=False)
        context = browser.new_context()
        
        for cust in customers:
            customer_name = cust.get("customer_name")
            if not customer_name: continue
            
            if customer_name in processed_customers:
                print(f"⏭️ Skipping duplicate customer: {customer_name}")
                continue
                
            username = cust.get("username")
            password = cust.get("password")
            
            # Clean URL: handle leading spaces and redundant paths
            base_url = cust.get("base_url", "").strip()
            if base_url.endswith("/otds-admin"): base_url = base_url[:-11]
            if base_url.endswith("/"): base_url = base_url[:-1]
            
            login_url = f"{base_url}/otds-admin"
            status_url = f"{login_url}/#systemstatus"
            
            print(f"\n🚀 Processing Customer: {customer_name} ({base_url})")
            page = context.new_page()
            context.clear_cookies()
            
            try:
                print(f"Navigating to {login_url}...")
                page.goto(login_url, wait_until="domcontentloaded", timeout=60000)
                
                user_selectors = ['input#otds_username', 'input#userName', 'input[id*="username" i]', 'input[name*="username" i]', 'input[placeholder="User name"]', 'input[type="text"]']
                pass_selectors = ['input#otds_password', 'input#password', 'input[id*="password" i]', 'input[name*="password" i]', 'input[placeholder="Password"]', 'input[type="password"]']
                btn_selectors = ['button#otds_login_button', 'button#login-button', '#loginButton', 'button[type="submit"]', 'input[type="submit"]', 'button:has-text("Sign in")', 'button:has-text("Login")']

                start_time = time.time()
                login_frame, user_field = None, None
                while time.time() - start_time < 60:
                    for frame in page.frames:
                        for sel in user_selectors:
                            try:
                                el = frame.locator(sel).first
                                if el.is_visible(timeout=500):
                                    user_field, login_frame = el, frame
                                    break
                            except: continue
                        if user_field: break
                    if user_field: break
                    time.sleep(1)
                
                if not user_field: raise Exception("Timeout waiting for login fields")
                user_field.fill(username)
                
                pass_field = None
                for sel in pass_selectors:
                    try:
                        el = login_frame.locator(sel).first
                        if el.is_visible(timeout=1000):
                            pass_field = el
                            pass_field.fill(password)
                            break
                    except: continue
                
                btn_clicked = False
                for sel in btn_selectors:
                    try:
                        btn = login_frame.locator(sel).first
                        if btn.is_visible(timeout=1000):
                            btn.click()
                            btn_clicked = True
                            break
                    except: continue
                
                page.wait_for_load_state("load", timeout=30000)
                time.sleep(5)
                
                page.goto(status_url)
                page.wait_for_load_state("networkidle")
                
                with page.expect_download() as download_info:
                    dl_btn = page.get_by_role("button", name="Download").first
                    if not dl_btn.is_visible(): dl_btn = page.locator("button:has-text('Download')").first
                    dl_btn.click()
                
                download = download_info.value
                download_path = os.path.join(os.getcwd(), download.suggested_filename)
                download.save_as(download_path)
                
                with open(download_path, 'r', encoding='utf-8') as f:
                    content = f.read()

                metadata = None
                for line in content.splitlines():
                    if "provider_metadata->" in line:
                        parts = line.split("provider_metadata->", 1)
                        if len(parts) > 1:
                            data = parts[1].strip()
                            if data.endswith("]"): data = data[:-1]
                            metadata = data
                            break
                
                if not metadata:
                    for line in content.splitlines():
                        if "provider_metadata=" in line:
                            metadata = line.split("=", 1)[1].strip()
                            break
                
                if metadata:
                    xml_data = base64.b64decode(metadata).decode('utf-8')
                    cert_content = extract_certificate_from_xml(xml_data)

                    if cert_content:
                        cert_filename = f"{customer_name}_Certificate.cer"
                        with open(cert_filename, 'w') as f:
                            f.write(f"-----BEGIN CERTIFICATE-----\n{cert_content}\n-----END CERTIFICATE-----\n")
                        
                        from_date, to_date, status = extract_cert_dates(cert_filename)
                        log_to_excel(customer_name, from_date, to_date, status)
                        processed_customers.add(customer_name)
                        
                        # Cleanup success files
                        for f_to_del in [download_path, cert_filename, f"error_{customer_name}.png"]:
                            if os.path.exists(f_to_del): os.remove(f_to_del)
                    else:
                        raise Exception("Extracted metadata but could not find certificate in XML")
                else:
                    print(f"⚠️ Provider metadata missing for {customer_name}")
                    log_to_excel(customer_name, "-", "-", "Web Based Authentication Required")
                    processed_customers.add(customer_name)
                    if os.path.exists(download_path): os.remove(download_path)
                
            except Exception as e:
                print(f"Automation Error for {customer_name}: {e}")
                try: 
                    page.screenshot(path=f"error_{customer_name}.png")
                except: pass
            finally:
                page.close()
        
        browser.close()

if __name__ == "__main__":
    main()

