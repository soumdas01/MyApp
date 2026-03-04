---
name: monthly-expense-summarizer
description: >
  Use this skill whenever a user wants to process, summarize, or analyze their monthly
  financial statements (bank or credit card PDFs), consolidate expenses into a structured
  Excel file, or generate visual charts showing expense breakdowns by category and source.
  Trigger when the user mentions: monthly statements, bank statement PDF, credit card
  statement PDF, expense summary, expense categories, spending analysis, financial
  consolidation, or any combination of bank + credit card processing. Also trigger when
  the user uploads or references financial statement files and wants them processed,
  categorized, or visualized. Use this skill even if the user only has one type of
  statement (bank OR credit card) rather than both.
---

# Monthly Expense Summarizer

Processes monthly bank and credit card statement PDFs, consolidates all transactions
into a structured Excel workbook with smart categorization, and produces visual charts.

---

## Deliverables

1. **Excel file** with 4 tabs: `Bank`, `Credit`, `Consolidate`, `Summary`
2. **Charts** in Summary tab:
   - Monthly Expenses by Category (bar) — excludes large non-recurring items
   - Expenses by Source: Bank vs Credit (pie)
   - Monthly Spend Trend (bar)

---

## Step 1 — Gather Files

Ask the user to upload:
- Bank statement PDF
- Credit card statement PDF (one or more months)
- `Reference.xlsx` — keyword-to-category mapping (load dynamically on every run)

---

## Step 2 — Load Reference.xlsx Dynamically

**CRITICAL: Always load Reference.xlsx fresh at the start of every run.**
Never hardcode the reference map — the user updates this file regularly.

```python
def load_reference(path):
    # Returns ref list sorted longest-key first.
    rows = []
    try:
        wb = openpyxl.load_workbook(path)
        ws = wb.active
        for r in ws.iter_rows(min_row=2, values_only=True):
            if r[0] and r[1]:
                rows.append((str(r[0]).strip().upper(), normalize_category(str(r[1]).strip())))
    except Exception as e:
        print(f"Warning: could not load reference: {e}")
    return sorted(rows, key=lambda x: len(x[0]), reverse=True)  # longest match wins

ref_sorted = load_reference('Reference.xlsx')
```

### Category Normalization

Always normalize category labels on load to fix typos and inconsistencies:

```python
CATEGORY_NORMALIZE = {
    "Food & Dinning":      "Food & Dining",
    "Food and Dining":     "Food & Dining",
    "Dining Out":          "Food & Dining",
    "Medicine":            "Healthcare",
    "Rewards and Rebates": "Rewards & Rebates",
    "Travel":              "Travel & Transport",
}

def normalize_category(cat):
    return CATEGORY_NORMALIZE.get(cat.strip(), cat.strip())
```

### Current Reference.xlsx Entries (as of last update — 36 entries)

| Keyword / Pattern | Normalized Category |
|---|---|
| UPI-AUTOPE-AUTOPE.RZP@AXISBANK-UTIB0000100-223365770016-PAY VIA RAZORPAY | Travel & Transport |
| UPI-SUBHAM DIGITAL PHOTO-PAYTMQR6191HI@PTYS-YESB0PTMUPI-116877404618-UPI | UPI-P2P |
| UPI-TFS 90190012 BBSR ID-PAYTM.S1K3AHW@PTY-YESB0MCHUPI-117003758884-UPI | Food & Dining |
| UPI-GREEN CHILLYZ SAHID-Q487575824@YBL-YESB0YBLUPI-116929147298-UPI | Food & Dining |
| UPI-SNEHANSH DAS-SNEHANSHDAS11@OKICICI-ICIC0000047-602117266639-UPI | Family |
| UPI-SANJEEB KUANR-PAYTMQR6VOUBA@PTYS-YESB0PTMUPI-116491796314-UPI | UPI-P2P |
| UPI-PAAPI PET-7787864866@OKBIZAXIS-UTIB0000553-116605243472-UPI | Food & Dining |
| UPI-MR AJAYA PADHI-9348376130@AXL-CBIN0283530-636758335045-UPI | UPI-P2P |
| UPI-CRPF SQUARE-Q70842555@YBL-YESB0YBLUPI-116799996434-UPI | Food & Dining |
| ACH D- BD-MF UTILITIES LUMP-TXLV46815116 | Investment |
| NATIONAL INSTITUTE O-NITKARNATAKA4.BDPG | Education |
| CHDFO0Y17W9HLC/BILLDKNATIONALINSTIT | Education |
| INDIAN CLEARING CORPORATION LIMITED | Investment-Redeem |
| SMS BASED REDEMPTION/965285007 | Rewards & Rebates |
| AMAZON PAY INDIA PRIVA | Online Shopping |
| FORTIS HOSPITALS LIMIT | Healthcare |
| INTERNATIONAL HOSPITAL | Healthcare |
| AVENUE SUPERMARTS LTD | Groceries |
| ESHANYA HOTELS PRIVAT | Food & Dining |
| FUEL CASHBACK REBATES | Rewards & Rebates |
| UPI-WHITESLIPS GLOBAL | Professional Services |
| PRIDE REGALIA OWNERS | Flat Maintenance |
| RELIANCE RETAIL LTD | Groceries |
| SRI RAJA RAJESHWARI | Healthcare |
| UPI-JITENDRA MAHUNT | Car Cleaning |
| NEFT DR-UTIB0000400 | Credit Card Payment |
| PTM*FLIPKART TSP | Online Shopping |
| UPI-HALLI THOTA | Groceries |
| KANTI SWEETS | Food & Dining |
| UPI-ZOPNOTE | Newspaper Bill |
| AMBIKA R | Housemaid |
| BANGALO- | Bescom |
| SUBWAY | Food & Dining |
| AIRTEL | Telecommunication |
| KPN | Groceries |
| LIC | Life Insurance |

---

## Step 3 — Extract Bank Statement

Target columns: `Date | Narration | Withdrawal Amount | Deposit Amount`

Use `pdfplumber` to extract tables. If tables return empty (image-based PDF),
use `page.extract_words()` and group rows by Y-position.

### CRITICAL — Indian Number Format

Indian statements use **`#,##,##0.00`** lakh-crore notation, NOT Western thousands:
- `2,45,490.65` → **245,490.65** (NOT 2,454,090.65)
- `3,59,340.06` → **359,340.06** (NOT 3,593,400.00)

**Always strip ALL commas before parsing as float:**

```python
def parse_indian_number(val):
    if not val: return 0.0
    val = str(val).strip().replace(',', '')   # strip ALL commas first
    val = re.sub(r'[^\d.]', '', val)
    try: return round(float(val), 2)
    except: return 0.0
```

Apply `parse_indian_number()` to every numeric field from both statements.

---

## Step 4 — Extract Credit Card Statement

Target columns: `Date | Transaction Details | Amount | Type`

Split raw Amount like `"1,250.00 Dr"` or `"2,45,490.65 Cr"`:

```python
def split_amount(val):
    val = str(val).strip()
    m = re.match(r"([\d,]+\.?\d*)\s*(Dr|Cr)?", val, re.IGNORECASE)
    if m:
        return parse_indian_number(m.group(1)), (m.group(2).capitalize() if m.group(2) else "Dr")
    return 0.0, "Dr"
```

---

## Step 5 — Categorize Transactions

```python
def categorize(txn, ref_sorted):
    tu = txn.upper(); tl = txn.lower()

    # 1. Reference map — longest matching key wins
    for key, cat in ref_sorted:
        if key in tu:
            return cat

    # 2. UPI-P2P: personal name payments (not a known brand)
    known_brands = [
        "swiggy","zomato","amazon","flipkart","kfc","dominos","subway","netflix",
        "airtel","jio","neft","google","bhujabala","kisan","trupti","tataplay",
        "ibibo","ksrtc","ticketsimply","apollo","padma","refresho","bmtc",
        "galaxy","edelweiss","zopnote","krishna kuteera","kanti","fortis",
        "life insurance","lucky store","paakashala","pride regalia","myfortis",
        "whiteslips","kpn farm","life style","mehers","benison","anand sweets",
        "googleplay","mc donalds","innovative retail","star bazaar","reliance retail",
        "avenue super","sai foods","crpf","hassan road","mukharuchi","cakewala",
        "halli mane","halli thota","green chillyz","naukri","india digital",
    ]
    if "UPI" in tu and not any(b in tl for b in known_brands):
        m = re.search(r'UPI[-/]([A-Z][A-Z\s]+?)[-@]', txn, re.IGNORECASE)
        if m:
            name = m.group(1).strip()
            if re.match(r'^[A-Za-z\s]+$', name) and len(name) > 3:
                return "UPI-P2P"

    # 3. Fallback keyword rules
    rules = [
        ("Food & Dining",        ["swiggy","zomato","mcdonalds","mc donalds","kfc","dominos",
                                   "restaurant","cafe","dining","subway","padma veg","refresho mart",
                                   "sai foods","crpf square","green chillyz","hassan road cafe",
                                   "mukharuchi","cakewala","the chef","bhujabala","krishna kuteera",
                                   "paakashala","anand sweets","kanti sweets","eshanya"]),
        ("Groceries",            ["kpn ff","avenue super","reliance retail","halli thota",
                                   "lucky stores","galaxy mart","kpn farm","halli mane",
                                   "benison","rel retail","star bazaar","innovative retail"]),
        ("Online Shopping",      ["amazon","flipkart","myntra","ajio","nykaa"]),
        ("Travel & Transport",   ["uber","ola","irctc","flight","indigo","metro","toll",
                                   "ksrtc","ticketsimply","ibibo","bmtc","autope"]),
        ("Entertainment",        ["netflix","spotify","hotstar","primevideo","bookmyshow",
                                   "pvr","googleplay","tata play","tataplay"]),
        ("Telecommunication",    ["airtel","jio","bsnl","broadband"]),
        ("Utilities & Bills",    ["electricity","bescom","google india digital"]),
        ("Cash Withdrawal",      ["atm","cash withdrawal","atw-"]),
        ("Healthcare",           ["hospital","pharmacy","apollo","medplus","fortis",
                                   "myfortis","sri raja raj","diagnostic","health"]),
        ("Education",            ["billdknational","nitkarnataka","school","college","tuition"]),
        ("Life Insurance",       ["life insurance corpo","sbi life","hdfc life"]),
        ("Flat Maintenance",     ["pride regalia","maintenance","society"]),
        ("Fuel",                 ["petrol","diesel","fuel sta","ekadantha","trupti service"]),
        ("Investment",           ["bd-mf","mutual fund","fd through","fixed deposit","edelweiss"]),
        ("Investment-Redeem",    ["indian clearing corporation","prin and int"]),
        ("Income",               ["salary","neft cr","credited","neft payment received",
                                   "neft flipkart"]),
        ("Family",               ["snehansh","snehanshdas","suvendra","suven1969"]),
        ("Housemaid",            ["ambika r"]),
        ("Bescom",               ["bangalo-"]),
        ("Newspaper Bill",       ["zopnote"]),
        ("Car Cleaning",         ["jitendra mahunt"]),
        ("Rewards & Rebates",    ["cashback rebates","sms based redemption"]),
        ("Tax",                  ["kotakpay-kkbk"]),
        ("Bank Charges",         ["mc charges incl gst"]),
        ("Credit Card Payment",  ["neft dr-utib","for cc payment"]),
        ("Bank Transfer",        ["neft dr","imps","ach c-","ft-","clearing corporation"]),
        ("Professional Services",["naukri","whiteslips"]),
        ("Shopping",             ["life style","m s mehers","ramdev plastics"]),
    ]
    for cat, kws in rules:
        if any(k in tl for k in kws): return cat

    return "Miscellaneous"
```

---

## Step 6 — Excel Formatting Standards

- **Font**: Arial 10pt throughout
- **Headers**: Bold white text, blue fill `#4472C4`, centered, row height 20
- **Alternating rows**: Light blue fill `#EBF3FB` on even rows
- **Freeze top row** on all sheets
- **Number format**: `#,##0.00` on all amount columns
- **Column widths**: Date=13, Narration/Transaction=60, Amount cols=15-18

---

## Step 7 — Build Consolidate Tab

Columns: `Date | Transaction | Amount | Deposit Amount | Source | Type | Month | Expense Category`

**Bank rows:**
- If Deposit Amount > 0 → Amount = Deposit Amount, Type = "Cr"
- Else → Amount = Withdrawal Amount, Type = "Dr"
- Source = "Bank"

**Credit rows:** Amount and Type from `split_amount()`, Source = "Credit"

Sort all rows by Date ascending.

---

## Step 8 — Build Summary Tab + Charts

Only `Type == "Dr"` rows contribute to totals.

Three side-by-side tables:
1. **Cols A-B**: Expense Category | Total — sorted descending, TOTAL row using `=SUM()`
2. **Cols D-E**: Source (Bank/Credit) | Total
3. **Cols G-H**: Month | Total — **chronological order, not alphabetical**

### Chart Exclusions — MANDATORY

Exclude these categories from all charts (large periodic/non-recurring amounts):

```python
CHART_EXCLUDE = {
    "Education",
    "Investment",
    "Investment-Redeem",
    "Life Insurance",
    "Credit Card Payment",
    "Bank Transfer",
}
```

Write chart data to **cols J-K** (separate range, won't interfere with summary tables):

```python
chart_cats = [(cat, tot) for cat, tot in sorted_cats if cat not in CHART_EXCLUDE]
# Write to J-K, then reference J-K in chart data
```

**Chart 1** — Monthly Expenses by Category: horizontal bar, style 10, width=26, height=16
**Chart 2** — Expenses by Source: pie, style 10, width=14, height=10
**Chart 3** — Monthly Spend Trend: bar, style 10, width=14, height=10

---

## Step 9 — Save, Verify, Present

Run formula recalculation:
```bash
python scripts/recalc.py expenses.xlsx
```

Summarize for the user:
- Total rows processed (Bank + Credit)
- Top 5 expense categories shown in charts
- Any Miscellaneous transactions needing review

---

## Error Handling Reference

| Situation | Fix |
|---|---|
| Reference.xlsx not applied / stale data | Always call `load_reference()` dynamically — never hardcode the map |
| Indian number `2,45,490.65` parsed as 2454090.65 | Use `parse_indian_number()` — strip ALL commas |
| Reference.xlsx has `"Food & Dinning"` typo | Apply `normalize_category()` on every loaded entry |
| PDF tables return empty rows | Fall back to `extract_words()` with Y-position grouping |
| Image/scanned PDF | Inform user; OCR (Tesseract) needed |
| Multi-page statements | Loop ALL pages |
| Unparseable amount | Fill 0, flag as "Review Required" |
| New unmatched transaction | Falls to "Miscellaneous"; user should add to Reference.xlsx |

---

## Dependencies

```bash
pip install pdfplumber openpyxl pandas --break-system-packages
```
