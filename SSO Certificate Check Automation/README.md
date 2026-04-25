# SSO Certificate Check Automation

A Python automation tool that uses **Playwright** (headless browser) to log into each customer's **OTDS (OpenText Directory Services)** admin portal, download the system status file, extract the SSO federation certificate (X.509), check its validity dates, and log the results into a formatted **Excel report**.

---

## 📁 Project Files

| File | Description |
|---|---|
| `otds_automation.py` | Main automation script |
| `customers.json` | List of customers with their login credentials and OTDS base URLs |
| `customer_certificates.xlsx` | Auto-generated output report (created/updated on each run) |

---

## ⚙️ Prerequisites

- **Python 3.9+**
- **Google Chrome or Chromium** (Playwright will auto-install it)
- Packages (auto-installed on first run):
  - `playwright`
  - `pandas`
  - `openpyxl`
  - `cryptography`

> The script calls `install_requirements()` on startup — it installs all missing packages automatically including the Playwright Chromium browser.

---

## 🚀 How to Run

### 1. Configure `customers.json`

Open `customers.json` and add your customer entries:

```json
[
  {
    "customer_name": "CUST01",
    "username": "admin@example.admin",
    "password": "YourPasswordHere",
    "base_url": "https://otds.cust01-test.example-cloud.com"
  },
  {
    "customer_name": "CUST02",
    "username": "admin@example.admin",
    "password": "YourPasswordHere",
    "base_url": "https://otds.cust02-test.example-cloud.com/otds-admin"
  }
]
```

**Fields explained:**

| Field | Description |
|---|---|
| `customer_name` | A short identifier for the customer — used in the report and as the certificate file name |
| `username` | OTDS admin login username (e.g., `admin@example.admin`) |
| `password` | OTDS admin login password |
| `base_url` | Base URL of the OTDS portal. Can include `/otds-admin` — the script will strip it automatically |

---

### 2. Run the Script

```bash
python otds_automation.py
```

The script will:
1. Auto-install missing Python packages and the Playwright Chromium browser
2. Open a visible **Chromium browser window**
3. Loop through each customer in `customers.json`
4. For each customer:
   - Navigate to the OTDS login page
   - Log in with the provided credentials
   - Navigate to `#systemstatus` page
   - Click **Download** to get the system status file
   - Extract the SSO provider metadata (Base64-encoded XML)
   - Parse the X.509 certificate from the XML
   - Extract **Valid From** and **Valid To** dates
   - Log results to `customer_certificates.xlsx`
5. Clean up intermediate files (`.cer`, downloaded status file)
6. Close the browser

---

## 📊 Output Report (`customer_certificates.xlsx`)

Each run **replaces the previous report** (the file is deleted and recreated fresh). The Excel file contains:

| Column | Description |
|---|---|
| **Customer Name** | The `customer_name` from `customers.json` |
| **Valid From** | Certificate start date (`DD/MM/YYYY`) |
| **Valid To** | Certificate expiry date (`DD/MM/YYYY`) |
| **Status** | `Active` or `Expired` |

### Report Formatting:
- Title header: **"OTDS Federation SSO Certificate Check"** (spanning all columns, styled in blue)
- Column headers styled with blue background and white bold text
- Expired certificates highlighted in **red bold** text
- All cells have thin borders
- Column widths auto-adjusted to content

---

## 🔄 Automation Flow

```
[Script starts → auto-installs dependencies]
        ↓
[Load customers from customers.json]
        ↓
[Delete previous customer_certificates.xlsx (fresh run)]
        ↓
[Launch Chromium browser (headless=False — visible window)]
        ↓
[For each customer:]
   ├── Navigate to OTDS login URL
   ├── Detect & fill username/password fields (smart selector fallback)
   ├── Click login button
   ├── Navigate to #systemstatus
   ├── Click "Download" button → saves system status file
   ├── Parse file → extract provider_metadata (Base64)
   ├── Decode Base64 → parse XML → extract X509Certificate
   ├── Save temp .cer file → extract dates via cryptography library
   ├── Log to Excel with status (Active / Expired)
   └── Cleanup temp files
        ↓
[Browser closed]
        ↓
[customer_certificates.xlsx ready]
```

---

## 🛠️ Configuration Tips

- **Add a new customer:** Append a new JSON object to the array in `customers.json` with `customer_name`, `username`, `password`, and `base_url`.
- **Duplicate customers:** If the same `customer_name` appears twice, the second occurrence is automatically **skipped** (deduplication by name).
- **`/otds-admin` in URL:** The script auto-strips `/otds-admin` from the base URL if present — so both formats work:
  - `https://otds.example.com` ✅
  - `https://otds.example.com/otds-admin` ✅
- **"Web Based Authentication Required":** If the system status file contains no provider metadata, the script logs this status instead of crashing.

---

## 🔐 Security Notes

> ⚠️ **NEVER commit `customers.json` with real passwords to version control.**

- `customers.json` contains plaintext credentials. Add it to `.gitignore` before pushing to any repository.
- Consider using environment variables or a secrets manager (e.g., Azure Key Vault, HashiCorp Vault) for production use.
- All intermediate certificate files (`.cer`) and downloaded status files are **automatically deleted** after processing.

---

## 🐛 Troubleshooting

| Issue | Fix |
|---|---|
| **"Timeout waiting for login fields"** | The OTDS login page took more than 60 seconds to load. Check network/VPN connectivity to `base_url`. |
| **"X509Certificate tag not found in XML"** | The system status XML doesn't contain a federation certificate. May indicate SSO is not configured for that customer. |
| **"Provider metadata missing"** | The downloaded status file doesn't contain `provider_metadata`. Logged as "Web Based Authentication Required". |
| **PermissionError on Excel file** | Close `customer_certificates.xlsx` in Excel before running the script. |
| **Playwright browser not launching** | Run `python -m playwright install chromium` manually to re-install the browser. |
| **Login fails silently** | An `error_CUSTNAME.png` screenshot is saved in the working directory — check it to diagnose the login issue. |

---

## 📝 Example `customers.json`

```json
[
  {
    "customer_name": "CUST01",
    "username": "admin@example.admin",
    "password": "YourSecurePasswordHere",
    "base_url": "https://otds.cust01-env.example-cloud.com"
  },
  {
    "customer_name": "CUST02",
    "username": "admin@example.admin",
    "password": "AnotherSecurePassword",
    "base_url": "https://otds.cust02-env.example-cloud.com/otds-admin"
  }
]
```

---

## 📦 Manual Dependency Installation (if auto-install fails)

```bash
pip install pandas openpyxl cryptography playwright
python -m playwright install chromium
```
