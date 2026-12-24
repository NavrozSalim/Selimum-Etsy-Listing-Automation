# ⚡ Selenium Etsy Multi-Store Listing Automation Bot

A production-grade Etsy listing automation tool modeled directly after the **Reverb Listing Automation** architecture.

Built specifically for high-volume Etsy sellers managing multiple stores with dedicated IP/VPN connections, isolated Chrome profiles, strict anti-detection, and a built-in **20-Rule Etsy SEO Tag Engine**.

---

## 🌟 Key Features

1. **Dedicated Store IP & VPN Connection**:
   - Integrated with **SoftEther VPN Client** (`vpncmd.exe`) matching your existing Reverb workflow.
   - Connects the store's designated VPN, verifies the laptop's public IP, then waits for you to open the account in Chrome. Closes that Chrome and disconnects when done.
   - Also supports dedicated HTTP/SOCKS5 proxy per store.

2. **Persistent Chrome Profile Isolation**:
   - Uses your real Chrome browser profiles (`Profile 15`, `Profile 17`, etc.) via remote debugging (`--remote-debugging-port=9222`).
   - Keeps your Etsy cookies, login sessions, and 2FA permanently saved so you never get repeatedly challenged.
   - Persistent profiles keep session state; they do not guarantee Etsy access or remove an existing restriction.

3. **Complete 10-Step Etsy Listing Automation**:
   - **Step 1: Add a Listing** (Opens Shop Manager -> Listing Editor)
   - **Step 2: Item Details** (Uploads photos from URLs/local files, SEO Title, Description)
   - **Step 3: Attributes** (Category selection, attributes, and 13 SEO tags)
   - **Step 4: Price & Inventory** (Price, Quantity, SKU, Offers toggle)
   - **Step 5: Shipping, Processing, and Returns** (Shipping profile, weight, package dimensions L x W x H)
   - **Step 6: Returns & Exchanges** (30 days setting)
   - **Step 7: How It's Made** (Who made it: Another company / What is it: A supply or tool / When: 2020–2026)
   - **Step 8: Legal and Compliance** (Skips optional, completes required)
   - **Step 9: Settings** (Shop section, Feature listing, Renewal options)
   - **Step 10: Final Checklist Before Publishing** (Safe Draft mode or Publish mode)

4. **Strict 20-Rule Etsy SEO Tag Engine**:
   - Generates exactly **13 tags** in **ONE code block**, comma-separated.
   - Every tag is **20 characters or fewer** strictly enforced.
   - Prohibits all measurements (`inches`, `yard`, `cm`, `feet`, `size`, `dimensions`) and quantity keywords (`pcs`, `pack`, `counts`).
   - First 11 tags cover diverse SEO angles (colors, materials, uses, events, themes).
   - Last 2 tags are ALWAYS strictly:
     ```
     party decor, party supplies
     ```
   - Automatically populates missing tags in `Create.xlsx`, or can be run standalone from CLI / GUI.

5. **Safe Mode (Draft Review)**:
   - By default, listings are saved as **Drafts** so you can review them in Etsy Shop Manager before publishing and spending listing fees. Add `--publish` when you are ready to publish live.

---

## 📁 Project Structure

```
Selimum Etsy Listing Automation/
├── stores.json              # Store configuration (VPN account, assigned IP, Chrome profile)
├── create_listing/          # create_listing.py, run.bat, Create.xlsx (default input)
├── price_stock/             # update_price_stock.py, run.bat
├── sku_replace/             # sku_replace.py, run.bat
├── etsy_edit.py             # Shared edit session for price_stock and sku_replace
├── etsy_output.py           # Done / remaining Excel files written on every stop
├── gui.py                   # PyQt6 Desktop GUI with Store Manager & Tag Generator
├── requirements.txt         # Dependencies
├── core/
│   ├── tag_engine.py        # 20-Rule Etsy SEO Tag Engine & Validator
│   ├── browser_factory.py   # Stealth Chrome & Browser manager
│   ├── store_manager.py     # Multi-store profile manager
│   ├── proxy_helper.py      # Proxy authentication helper & tester
│   ├── data_manager.py      # Excel & template manager
│   └── etsy_bot.py          # 10-step listing automation engine
├── output/
│   ├── failures/            # Failure screenshots
│   ├── photos/              # Downloaded listing photos
│   └── results_*.xlsx       # Execution status reports
└── data/
    └── sample_images/       # Placeholder images for test listings
```

---

## ⚙️ Store Configuration (`stores.json`)

`stores.json` is pre-configured to match your existing Reverb stores and profiles:

```json
{
  "chrome_user_data_dir": "C:\\Users\\Navroz\\AppData\\Local\\Google\\Chrome\\User Data",
  "chrome_path": "C:\\Program Files\\Google\\Chrome\\Application\\chrome.exe",
  "vpncmd_path": "C:\\Program Files\\SoftEther VPN Client\\vpncmd.exe",
  "debug_port": 9222,
  "stores": {
    "AMH": {"ip": "192.3.183.107", "chrome_profile": "Profile 15", "vpn": "AMH"},
    "TSS": {"ip": "204.188.208.166", "chrome_profile": "Profile 17", "vpn": "TSS"},
    "MMS": {"ip": "198.23.208.141", "chrome_profile": "Profile 18", "vpn": "MMS"},
    "MZM": {"ip": "", "chrome_profile": "Profile 19", "vpn": "MZM"},
    "GGL": {"ip": "", "chrome_profile": "Profile 20", "vpn": "GGL"},
    "GG": {"ip": "", "chrome_profile": "Profile 21", "vpn": "GG"},
    "IQ": {"ip": "204.44.93.167", "chrome_profile": "Profile 29", "vpn": "IQ"},
    "IQR": {"ip": "204.44.93.167", "chrome_profile": "Profile 29", "vpn": "IQ"},
    "SSL": {"ip": "107.161.123.246", "chrome_profile": "Profile 36", "vpn": "SSL"}
  }
}
```

---

## 📊 Excel Columns (`create_listing/Create.xlsx`)

| Column Header | Description | Default / Example |
| :--- | :--- | :--- |
| `store_name` | Store identifier matching `stores.json` | `AMH`, `TSS`, `GG` |
| `title` | SEO Product Title (max 140 chars) | `Burgundy Velvet Ribbon 2.5 Inch Wired...` |
| `description` | Product Description | Full product description |
| `price` | Listing price in USD | `18.99` |
| `quantity` | Stock quantity | `100` |
| `sku` | Unique Product SKU | `RIB-BUR-001` |
| `photos` | Local paths or URLs (separated by `;` or `\|`) | `data/sample_images/ribbon1.jpg; data/...` |
| `category` | Etsy Category | `Ribbons`, `Balloons`, `Craft Supplies` |
| `tags` | 13 Etsy SEO Tags (*Leave empty for auto-generation*) | *Auto-generated with 20 rules if blank* |
| `shipping_profile` | Name of your Etsy Shipping Profile | `Standard Shipping` |
| `item_weight` | Package shipping weight (lbs) | `0.6` |
| `package_length` | Package length (inches) | `8` |
| `package_width` | Package width (inches) | `6` |
| `package_height` | Package height (inches) | `3` |
| `return_policy` | Return policy window | `30 days` |
| `who_made_it` | Etsy production question | `Another company` |
| `what_is_it` | Etsy item classification | `A supply or tool` |
| `when_made` | Production timeframe | `2020–2026` |
| `shop_section` | Optional section in your Etsy shop | `Holiday Ribbons` |
| `allow_offers` | Enable buyer offers | `no` |
| `featured` | Feature this listing | `yes` / `no` |
| `renewal` | Renewal options | `Automatic` |
| `publish` | `no` for Draft (recommended) or `yes` to publish | `no` |

---

## 🚀 How to Run

### 1. Generate 13 Etsy SEO Tags for Any Title
To instantly generate the 13 Etsy SEO tags complying strictly with all 20 rules:
```bash
python create_listing/create_listing.py --tags "Your Product Title Here"
```

### 2. Run Listings for All Stores
```bash
python create_listing/create_listing.py
```
Or double click `create_listing\run.bat`. With no Excel path it reads `create_listing\Create.xlsx`.

### 3. Run a Specific Store
```bash
python create_listing/create_listing.py --store AMH
```

### 4. Limit Number of Listings (Test Run)
```bash
python create_listing/create_listing.py --store TSS --limit 1
```

### 5. Run Without VPN or Skip IP Check (Local Testing)
```bash
python create_listing/create_listing.py --no-vpn --skip-ip-check
```

### 6. Publish Directly Live (Bypassing Draft Mode)
```bash
python create_listing/create_listing.py --publish
```

### 7. Launch Graphical User Interface (GUI)
```bash
python gui.py
```
Provides visual store configuration, live proxy latency testing, Excel importing, progress bar, and instant SEO tag generator.


## You open Chrome, the bot takes over

The three Excel bots (`create_listing`, `price_stock`, `sku_replace`) never open Chrome themselves:

1. Start the job. The bot connects the VPN, checks the IP and says **WAITING FOR YOU TO OPEN THE ACCOUNT**.
2. Open Chrome with `open_chrome.bat` (put a shortcut to it on the desktop). A normal Chrome cannot be used, because
   Chrome does not let tools control its normal User Data folder.
3. Pick the store's profile, check the IP and open the Etsy listings page.
4. The bot sees the page, checks that it is this store's profile and starts. If it does not, press Enter in its window.

Wait for the message before opening Chrome: a Chrome that is open on the wrong VPN or IP is closed first. The bot waits
up to 2 hours, also when Etsy asks for a sign-in or human check halfway. At the end of a store its Chrome is closed.

**One-click laptop** (set up from the app, see the Listing Runner README): there the bot opens its own Chrome on the
listings page and asks you only when that page is not open after 45 seconds. Its store settings come from the file in
`LISTING_BOT_STORES`, not from this folder's `stores.json`.

## Remembered listings

`price_stock` and `sku_replace` remember which listing has which SKU (`output/etsy_listing_ids.json`, or the laptop's
`data` folder), so the next job opens the listing directly instead of searching for it. The SKU on the listing is always
compared before anything is changed; when it does not match, the bot searches as before. Drafts are never remembered.

Exit codes: 0 done, 2 some rows failed, 3 nobody finished a sign-in or check in time, 4 Etsy restricted the shop.

## Excel bot traffic controls

The `create_listing`, `price_stock`, and `sku_replace` Excel jobs share pacing:
25–70 seconds between rows, plus a 120–300 second break every 12 rows.
Configure the existing `pacing` object in `stores.json`:

```json
"pacing": {"row_delay": [25, 70], "break_every": 12, "break_seconds": [120, 300]}
```

Explicit Etsy page loads and SKU search submissions are spaced 8–15 seconds
apart. An already open listing-manager URL is reused. Fully unsuccessful SKU
searches are cached for ten minutes in the current browser session only; a new
job searches again. Candidate SKU values are still checked in the editor.

An access restriction stops the job, keeps unfinished rows in the Remaining
Excel, and records a six-second local cooldown under `traffic_state/`, keyed by
Chrome data directory and profile. Another Excel job for that same profile stops
before changing the VPN or asking for Chrome while the cooldown is active.
Six seconds is only a local pause, not a promise of Etsy unblocking access.
The job still stops on restriction; this does not automatically retry a blocked listing.
After it expires, check Etsy manually in the same profile before resubmitting
remaining rows. Login/CAPTCHA screens still require manual completion.

The existing automation profile is reused. A missing configured profile now
produces an error instead of silently creating a fresh Chrome session. Relative
Chrome data paths are resolved from this bot folder. Keep the automation profile
and `traffic_state/` between jobs. VPN settings are unchanged.

These controls apply to the three Excel scripts used by Listing Runner. The
separate legacy GUI/CLI engine has not been migrated to these controls.

Offline regression checks: `python -m unittest discover -s tests -v`.
