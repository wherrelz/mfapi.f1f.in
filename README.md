# Indian Mutual Fund NAV in Google Sheets & Microsoft Excel

Live and historical Indian Mutual Fund NAV formulas for **Google Sheets** (`IMPORTDATA`) and **MS Excel** (`WEBSERVICE`), powered by the free AMFI NAV API at **[mfapi.f1f.in](https://mfapi.f1f.in)**.

Unlike `=GOOGLEFINANCE()`, which frequently fails or lacks coverage for Indian Direct plans and newer NFOs, these plain-text endpoints work for **100% of AMFI mutual fund schemes** using either an **ISIN** (e.g., `INF179K01YV8`) or an **AMFI Scheme Code** (e.g., `119018`).

---

## Included Demo Workbook

* **[`mfapi.f1f.in demo sheet.xlsx`](./mfapi.f1f.in%20demo%20sheet.xlsx)** — Ready-to-use Excel workbook pre-configured with live NAV, scheme name, declaration date, and historical NAV formulas.
  * *Note for Windows Excel users:* Click **Enable Content** on the yellow security bar when opening the file so `=WEBSERVICE()` can fetch live AMFI data.
  * *Google Sheets users:* Upload `mfapi.f1f.in demo sheet.xlsx` to Google Drive or copy the Google Sheets formulas below.

* **[`Data import demo`](./data%20import%20demo.xlsx)** — Ready-to-use Excel workbook pre-configured with live NAV, scheme name, declaration date, and historical NAV formulas.
  * *Note for Windows Excel users:* Click **Enable Content** on the yellow security bar when opening the file so `=WEBSERVICE()` can fetch live AMFI data.
  * *Google Sheets users:* Upload `mfapi.f1f.in demo sheet.xlsx` to Google Drive or copy the Google Sheets formulas below.

---

## Quick Formula Reference

Assume cell **`A2`** contains an ISIN (like `INF179K01YV8`) or AMFI Scheme Code (like `119018`), and cell **`E2`** contains a date formatted as `YYYY-MM-DD` (like `2024-04-01`).

### 1. Google Sheets Formulas

| Data Field | Formula |
| :--- | :--- |
| **Latest NAV** | `=VALUE(IMPORTDATA("https://mfapi.f1f.in/v1/nav/" & A2))` |
| **Scheme Name** | `=IMPORTDATA("https://mfapi.f1f.in/v1/nav/" & A2 & "/name")` |
| **NAV Date** | `=IMPORTDATA("https://mfapi.f1f.in/v1/nav/" & A2 & "/date")` |
| **Historical NAV** | `=VALUE(IMPORTDATA("https://mfapi.f1f.in/v1/nav/" & A2 & "/history/" & TEXT(E2, "yyyy-mm-dd")))` |

### 2. Microsoft Excel Formulas (Windows 2013 / 2016 / 2019 / 2021 / 365)

| Data Field | Formula |
| :--- | :--- |
| **Latest NAV** | `=NUMBERVALUE(WEBSERVICE("https://mfapi.f1f.in/v1/nav/" & A2))` |
| **Scheme Name** | `=WEBSERVICE("https://mfapi.f1f.in/v1/nav/" & A2 & "/name")` |
| **NAV Date** | `=WEBSERVICE("https://mfapi.f1f.in/v1/nav/" & A2 & "/date")` |
| **Historical NAV** | `=NUMBERVALUE(WEBSERVICE("https://mfapi.f1f.in/v1/nav/" & A2 & "/history/" & TEXT(E2, "yyyy-mm-dd")))` |

### 3. Excel Power Query Bulk Feed (Windows & Mac)
To load all active AMFI schemes into an auto-refreshing Excel table:
1. Go to **Data → Get Data → From Other Sources → From Web**.
2. Enter: `https://mfapi.f1f.in/v1/sheet/feed.csv`
3. Click **Load**.
(The same demo is available in Excel sheet form at **[`Data import demo`](./data%20import%20demo.xlsx)**

---

## Helpful Query Parameters

* **Holiday / Weekend Fallback (`?fallback=prev`):** Append `?fallback=prev` to any historical date endpoint (e.g., `/v1/nav/INF179K01YV8/history/2018-01-31?fallback=prev`) to automatically return the nearest prior business day's NAV if your target date falls on a market holiday or weekend.
* **Include Matured / Closed Schemes (`?active=all`):** By default, the bulk CSV feed returns active schemes; append `?active=all` to include historical/discontinued schemes.

---

## Search Any Fund & Generate Formulas Online

Use the interactive scheme search and live endpoint playground at **[https://mfapi.f1f.in](https://mfapi.f1f.in)** to look up any mutual fund's ISIN or AMFI code and copy ready-to-paste formulas in one click.
