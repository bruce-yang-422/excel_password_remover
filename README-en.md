<p align="center">
  <img src="assets/Excel_Password_Remover_logo.svg" alt="Excel Password Remover logo" width="120">
</p>

<h1 align="center">Excel Password Remover</h1>

<p align="center">
  <a href="LICENSE"><img src="https://img.shields.io/badge/license-MIT-blue.svg" alt="License: MIT"></a>
  <img src="https://img.shields.io/badge/version-v3.0.1-orange.svg" alt="Version v3.0.1">
  <img src="https://img.shields.io/badge/python-3.9%2B-green.svg" alt="Python 3.9+">
  <img src="https://img.shields.io/badge/PWA-offline%20ready-107C41.svg" alt="PWA">
  <a href="https://excel-unlock.stack-base.com/"><img src="https://img.shields.io/badge/web-excel--unlock.stack--base.com-107C41.svg" alt="Web app"></a>
</p>

<p align="center">
  <a href="README.md">繁體中文</a> ｜ <strong>English</strong>
</p>

Batch-remove open passwords from **your own** Excel reports. E-commerce seller dashboards often password-protect the order and settlement reports you download. This tool tries each password in a password book you maintain, unlocks the whole batch at once, and renames every file after the shop it belongs to.

**Web app: <https://excel-unlock.stack-base.com/>**

## What it does — and what it doesn't

- **Uses only the passwords you supply.** It works through your password book; it never brute-forces or guesses unknown passwords.
- **Runs entirely on your device.** The web app decrypts in the browser with no backend server, so reports and passwords are never uploaded. The password book lives only in that browser's IndexedDB.
- **No sign-in required.** It never asks for any marketplace or Google account.
- **Not affiliated with any marketplace.** This is an open-source personal project, not authorized or endorsed by any platform.

Only process files you are authorized to access.

## Editions

| Edition | Best for | Notes |
| --- | --- | --- |
| [Web / PWA](docs/README.md) | Most users | Runs in the browser and works offline after the initial cache is ready. Targets Chrome and Edge on macOS and Windows |
| [Python / Windows](python/README.md) | RAR archives or encrypted `.xls` files | Source code, a standalone Windows executable, and a release archive. See the [user guide (Chinese)](python/操作說明.md) |
| [Chrome / Edge extension](browser-extension/README.md) | In development | Currently contains only the [design spec (Chinese)](browser-extension/ARCHITECTURE.md) and icon assets |

## Supported marketplaces

The table lists the report files accepted by the web app. The JSON password book matches marketplace keys under `platform_index` case-insensitively.

| Marketplace | Password book key | Accepted input |
| --- | --- | --- |
| Shopee | `Shopee` | `.xlsx` files whose names contain `Order.all` |
| ETMall | `ETMall` | Password-protected `.zip`; the unprotected `.xls`/`.xlsx` inside is extracted |
| MOMO | `MOMO` | `.xlsx`, `.xls` without an open password, or `.zip` containing Excel reports. Output names keep the category code, such as `A1102_2` or `C1105` |
| PChome | `PChome` | `.xlsx`, `.xls` without an open password, or `.zip` containing Excel reports |
| Yahoo | `Yahoo` | `.xlsx`, `.xls` without an open password, or `.zip` containing Excel reports |
| MO Store Plus | `mo_store_plus` | `.xlsx`, `.xls` without an open password, or `.zip` containing Excel reports |
| Coupang | `coupang` | `.xlsx`, `.xls` without an open password, or `.zip` containing Excel reports |

## Supported encryption

| File | Encryption | Web | Python |
| --- | --- | :---: | :---: |
| `.xlsx` | ECMA-376 Agile / Standard Encryption (AES) | ✅ | ✅ |
| `.xls` | Legacy RC4 / XOR | Unprotected files only | ✅ |
| `.zip` | PKWARE ZipCrypto | ✅ | ✅ |
| `.zip` | WinZip AES-128 / 192 / 256 | ✅ | — |
| `.rar` | Encrypted RAR archives | — | ✅ |

`.xlsb`, `.ods`, and links to cloud spreadsheets are not supported.

## How it works

```mermaid
flowchart LR
    Book["Password book<br/>platform_index"] --> Try
    Input["Reports<br/>.xlsx / .xls / .zip / .rar"] --> Select["Route by marketplace"]
    Select --> Try["Try each password<br/>for that marketplace"]
    Try -->|"Unlocked"| Shop["Look up the shop<br/>for the matching password"]
    Try -->|"Not protected"| Match["Match shop account or name<br/>in the filename, or the only shop"]
    Try -->|"No match"| Fail["Mark as failed<br/>and log the reason"]
    Shop --> Name["Rename from shop details"]
    Match --> Name
    Name --> Out["Web: report list and downloads<br/>Python: output/ folder"]
```

- Each file is processed independently; one failure doesn't stop the rest of the batch.
- Source files are never modified or deleted.
- Files that would share a name get a sequence number `NN`, so nothing is overwritten.

## Getting started

### Web / PWA

1. Open <https://excel-unlock.stack-base.com/>. Choose a marketplace from the left sidebar on desktop or the dropdown at the top on a narrow screen.
2. If the marketplace has no saved passwords, choose **設定報表密碼** (Set report passwords). Add a shop or import a JSON, CSV, or XLSX password book, then choose **返回處理報表** (Back to reports).
3. Drop reports into the file area or use **選擇報表檔案** (Choose report files). Check the file list, then choose **開始處理** (Start processing). The status bar below the workspace shows progress.
4. Download individual reports from the results list, or use **下載全部報表** (Download all reports) when there are multiple results.

Use **操作說明** in the footer to open the in-page guide. To install the app, use the control in the header. Offline processing is available when the header shows **離線可用** (Available offline). [Web app guide (Chinese)](docs/README.md)

### Python / Windows (release build)

The release build runs on Windows 10/11 without Python or WinRAR.

1. Extract `Excel_Password_Remover_v3.0.1.rar`.
2. Place the password book at `mapping/shops_master.json`, next to the executable.
3. Put your reports in the matching `input/<platform>_files/` folder.
4. Double-click `Excel密碼移除工具_v3.0.1.exe`. Results go to `output/`; logs go to `log/`.

### Python (from source)

Requires Windows 10/11 and Python 3.9 or later. Run the following from the `python/` directory:

```powershell
python -m venv ..\.venv
..\.venv\Scripts\Activate.ps1
python -m pip install -r requirements.txt
python scripts\excel_password_remover.py
```

Alternatively, run `python/main.bat` or `python/menu.ps1`. Both prefer the `.venv/` at the repository root and install missing dependencies automatically.

## Password book format

The JSON password book groups entries by marketplace under `platform_index`. Each key is a report password, and each value holds the shop it belongs to:

```json
{
  "platform_index": {
    "Shopee": {
      "<report password>": {
        "shop_name": "<shop name>",
        "shop_id": "<shop ID>",
        "shop_account": "<shop account>"
      }
    }
  }
}
```

The web app also imports CSV (UTF-8 or Big5) and unprotected XLSX files (first worksheet only). Column headers can be in English or Traditional Chinese, and you can mix them:

| English | Traditional Chinese |
| --- | --- |
| `platform` | 平台 |
| `shop_name` | 店家名稱 |
| `shop_id` | 店家 ID |
| `shop_account` | 店家帳號 |
| `password` | 報表密碼 |

Blank templates are in [`docs/templates/`](docs/templates/) and can also be downloaded from the settings page.

## Output naming

| Edition | File | Pattern |
| --- | --- | --- |
| Web | Standard report | `{shop_name}_{shop_id}_{shop_account}_{NN}_{YYYYMMDD}_{HHMM}_{id}.{ext}` |
| Web | ETMall report | `{shop_name}_訂單明細_{NN}_{YYYYMMDD}_{HHMM}_{id}.{ext}` |
| Python | Standard report | `{shop_name}_{shop_id}_{shop_account}_{YYYYMMDD_HHMMSS}_{NN}.{ext}` |
| Python | MOMO report | `{shop_name}_{shop_id}_{shop_account}_{momo_category}_{YYYYMMDD_HHMMSS}_{NN}.{ext}` |

Reports downloaded from the web app share the local date and time the batch started plus a 7-character hex hash (`{id}`). MOMO reports include a category code before the sequence number. ETMall filenames include `訂單明細` ("order details").

The web app converts standalone `.xls` files without an open password to `.xlsx`. Reports extracted from a ZIP are listed separately for download and keep their `.xls` or `.xlsx` format.

## Project structure

```text
excel_password_remover/
├── assets/                        # Shared logo (SVG/ICO) and icon generator for all editions
│   ├── Excel_Password_Remover_logo.svg
│   ├── Excel_Password_Remover_logo.ico
│   └── build-icons.mjs
├── docs/                          # Web / PWA edition (GitHub Pages source)
│   ├── index.html
│   ├── manifest.webmanifest
│   ├── sw.js                      # Service worker for offline caching
│   ├── templates/                 # Password book templates (CSV/XLSX, English and Chinese)
│   └── src/
│       ├── core/                  # Platform rules, Excel processing, ZIP I/O, naming
│       ├── settings/              # Password book validation, import, and IndexedDB storage
│       ├── ui/                    # App UI, password book settings, PWA install
│       ├── vendor/                # SheetJS CE for offline legacy Excel conversion
│       └── report-worker.js       # Web Worker that runs each batch
├── python/                        # Python / Windows edition
│   ├── input/<platform>_files/    # Per-marketplace input folders
│   ├── scripts/
│   │   ├── excel_password_remover.py
│   │   └── password_remover/      # Batch flow, password book, archives, decryption, output
│   ├── Excel密碼移除工具_v3.0.1.spec
│   ├── main.bat
│   ├── menu.ps1
│   └── requirements.txt
├── browser-extension/             # Chrome / Edge extension (spec and icons)
└── LICENSE
```

## Development

**Preview the web app locally.** Service workers only run on `localhost` or over `https://`.

```bash
python -m http.server 8080 --directory docs
```

Then open `http://localhost:8080/`.

**Regenerate browser icons** after updating the logo in `assets/`:

```sh
cd assets
npm ci
npm run build:icons
```

**Build the Windows executable.** Run this from `python/`; PyInstaller bundles `UnRAR.exe` and the shared ICO.

```powershell
..\.venv\Scripts\python.exe -m PyInstaller --noconfirm --clean --distpath dist --workpath build "Excel密碼移除工具_v3.0.1.spec"
```

See the [web / PWA architecture](docs/ARCHITECTURE.md) and the [extension spec](browser-extension/ARCHITECTURE.md) for architecture and acceptance criteria (both in Chinese).

## Security

Password books (`shops_master.json` or imported CSV/XLSX files) and decrypted reports are sensitive. Never upload them anywhere public or commit them to Git. The `.gitignore` already excludes password books under `python/mapping/` and runtime data such as `input/`, `output/`, and `log/`.

## License

Released under the [MIT License](LICENSE).
