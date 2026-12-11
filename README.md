# ai_Altium_ActiveBOM

A Claude Skill and Python tool that costs an **Altium ActiveBOM** (`.BomDoc`) against **Digi-Key** and/or **Mouser**. It writes a costed Excel BOM with stock, price breaks, lead times, trusted-manufacturer flags, the best option for each line, and in-stock alternatives.

Your original `.BomDoc` is never modified.

**Contents**
- [What it does](#what-it-does)
- [Setup tutorial](#setup-tutorial)
- [Running it](#running-it)
- [Command templates](#command-templates)
- [Command-line options](#command-line-options)
- [Settings reference](#settings-reference)
- [Output workbook](#output-workbook)
- [Using it as a Claude Skill](#using-it-as-a-claude-skill)
- [Troubleshooting](#troubleshooting)

## What it does

| Feature | What happens |
|---|---|
| **Reads the BomDoc** | Reads each BOM line and its part choices (manufacturer, MPN, supplier part numbers). Graphical, mechanical and "no BOM" items are skipped. |
| **Works out quantities** | Counts unique designators per component from the project's `.SchDoc`s, found through the `.PrjPcb`. You can instead supply an Altium quantity export with `--quantities`. You need the export for multi-channel designs and assembly variants. |
| **Lets you choose distributors** | Query Digi-Key, Mouser or both with `--distributor`. If you don't specify one, the tool uses `default_distributor` from `settings.json`, which is "both" unless you change it. |
| **Saves where you want** | Saves a new timestamped workbook next to the BomDoc, or in any folder you choose with `--out-dir` or the `output_dir` setting. The folder is created if it doesn't exist. |
| **Prices every line** | Looks parts up with the official Digi-Key Product Information API v4 and the Mouser Search API v1. Each order quantity is raised to the minimum order quantity, rounded to the order multiple, and priced at the matching price break. |
| **Picks the best option** | Offers that can ship the full quantity from stock come first. Among those, trusted manufacturers rank first, then the lowest total cost, then the shortest lead time. |
| **Suggests alternatives** | Looks for alternatives when stock is short or a part is obsolete, end-of-life or not recommended for new designs. Sources are other part choices in the BomDoc, Digi-Key substitutions, Mouser suggested replacements, and a keyword search limited to trusted, in-stock parts. |
| **Matches generic passives** | Resistors, ceramic capacitors and inductors with no MPN are matched by value and package. Each match is checked against the part description for value, package, tolerance, voltage and dielectric. |
| **Flags missing data** | Lines with missing data go on a *Needs Data* sheet with the fix to make in Altium. Lines with no MPN or no manufacturer get a suggested in-stock part and an alternative from a different manufacturer. |
| **Strict mode** | `--strict` doesn't guess. Suggested parts are shown for review but are not included in the totals. |
| **Caches results** | Distributor answers are cached for 12 hours, so re-running with a different build quantity is fast. |

> Suggested alternatives and generic passive matches always need an engineering check (footprint, ratings, pinout) before use.

## Setup tutorial

You only need to do this once.

### 1. Install Python

You need Python 3.9 or newer. On Windows, install it from [python.org](https://www.python.org/downloads/) or the Microsoft Store, then check it works:

```powershell
py --version
```

On macOS or Linux, use `python3 --version`.

### 2. Get the code

```powershell
git clone https://github.com/shekharsingh07/ai_Altium_ActiveBOM.git
cd ai_Altium_ActiveBOM
```

### 3. Install the dependencies

```powershell
py -m pip install -r requirements.txt
```

This installs `requests`, `openpyxl` (Excel output) and `olefile` (reads binary `.SchDoc` files).

### 4. Get API keys

You only need keys for the distributor(s) you plan to use.

- **Digi-Key:**
  1. Go to [developer.digikey.com](https://developer.digikey.com) and sign in.
  2. Create an organisation.
  3. Create a *production* app with the *Product Information V4* API.
  4. Copy the Client ID and the Client Secret.
- **Mouser:**
  1. Sign in at mouser.co.za.
  2. Go to My Account → APIs.
  3. Request a *Search API* key. It arrives by email.

### 5. Create your settings file

```powershell
copy config\settings.example.json config\settings.json
```

On macOS or Linux, use `cp config/settings.example.json config/settings.json`.

Open `config/settings.json` and fill in the keys:

```json
{
  "currency": "USD",
  "default_distributor": "both",
  "output_dir": "",
  "digikey": { "client_id": "YOUR_ID", "client_secret": "YOUR_SECRET" },
  "mouser":  { "api_key": "YOUR_KEY" },
  "fx_rates_to_target": { "ZAR": 0.059 }
}
```

You can set the keys as environment variables instead. These take priority over `settings.json`:

```powershell
$env:DIGIKEY_CLIENT_ID = "..."
$env:DIGIKEY_CLIENT_SECRET = "..."
$env:MOUSER_API_KEY = "..."
```

`config/settings.json` and the API cache are git-ignored. Never commit your keys.

### 6. Check it works

Run a dry run on one of your BomDocs. A dry run makes no API calls and works offline:

```powershell
py bom_costing.py "C:\path\to\Project.BomDoc" --build-qty 1 --dry-run
```

Check that the number of BOM lines and the quantities look right. Warnings are listed on the *Run Notes* sheet of the output workbook.

## Running it

1. **Save the BomDoc in Altium.** Keep the `.PrjPcb` and `.SchDoc`s in the project folder. The tool finds the `.PrjPcb` next to the BomDoc automatically.
2. **Open a terminal** in the tool folder:
   ```powershell
   cd "C:\path\to\ai_Altium_ActiveBOM"
   ```
3. **Run the tool** with the BomDoc path and the number of boards:
   ```powershell
   py bom_costing.py "C:\path\to\Project.BomDoc" --build-qty 100
   ```
4. **Watch progress.** Each line prints its stock status and chosen distributor:
   ```
   Distributor(s): Digi-Key + Mouser
   Parsed 84 BOM lines from Project.BomDoc
     [1/84] RC0603FR-0710KL ... OK - in stock -> Digi-Key
     [2/84] GRM188R71H104KA93D ... OK - in stock -> Mouser
   ```
5. **Open the workbook.** It is saved next to the BomDoc, or in the folder given by `--out-dir` or `output_dir`, as:
   - `Project_costed_20261209_101530.xlsx` when both distributors are queried
   - `Project_costed_DigiKey_20261209_101530.xlsx` for Digi-Key only
   - `Project_costed_Mouser_20261209_101530.xlsx` for Mouser only

   Each run gets its own timestamp, so earlier results are never overwritten.
6. **Review it.** Start with *BOM Summary*. Yellow rows are where the tool's choice differs from the BomDoc. Red rows have nothing suitable in stock or were not costed. Then check *Needs Data* and *Run Notes*.

Mouser allows about 30 lookups a minute and 1,000 a day, so a 100-line BOM takes a few minutes the first time. Results are cached for 12 hours in `.bom_api_cache.json`, so re-runs are quick.

## Command templates

Copy one of these templates and replace the parts in `<angle brackets>`. Use `python3` instead of `py` on macOS or Linux.

**General form:**
```
py bom_costing.py "<path\to\Project.BomDoc>" --build-qty <boards>
   [--attrition <percent>]
   [--distributor digikey|mouser|both]
   [--strict]
   [--quantities "<export.csv|.xlsx>"]
   [--prjpcb "<path\to\Project.PrjPcb>"]
   [--out "<output.xlsx>"] [--out-dir "<folder>"]
   [--config "<settings.json>"] [--trusted "<trusted_manufacturers.json>"]
   [--no-cache] [--dry-run]
```

**Common tasks:**

```powershell
# Check parsing and quantities without calling the distributors
py bom_costing.py "<BomDoc>" --build-qty 1 --dry-run

# Quick quote from both distributors
py bom_costing.py "<BomDoc>" --build-qty <boards>

# Production run: 3% extra parts, no guessing
py bom_costing.py "<BomDoc>" --build-qty <boards> --attrition 3 --strict

# One distributor only
py bom_costing.py "<BomDoc>" --build-qty <boards> --distributor digikey
py bom_costing.py "<BomDoc>" --build-qty <boards> --distributor mouser

# Multi-channel design or assembly variant: take quantities from an Altium BOM export
py bom_costing.py "<BomDoc>" --build-qty <boards> --quantities "<Altium BOM export.csv>"

# Project file is not next to the BomDoc
py bom_costing.py "<BomDoc>" --build-qty <boards> --prjpcb "<Project.PrjPcb>"

# Save the workbook in a specific folder (created if missing), keeping the automatic name
py bom_costing.py "<BomDoc>" --build-qty <boards> --out-dir "<C:\Quotes\Project>"

# Choose the output file name
py bom_costing.py "<BomDoc>" --build-qty <boards> --out "<C:\Quotes\Project_100pcs.xlsx>"

# Choose the file name and put it in the output folder
py bom_costing.py "<BomDoc>" --build-qty <boards> --out-dir "<C:\Quotes\Project>" --out "<Project_100pcs.xlsx>"

# Fetch fresh prices instead of using the 12-hour cache
py bom_costing.py "<BomDoc>" --build-qty <boards> --no-cache

# Compare quantity breaks (the second and third runs use the cache)
py bom_costing.py "<BomDoc>" --build-qty 10
py bom_costing.py "<BomDoc>" --build-qty 100
py bom_costing.py "<BomDoc>" --build-qty 1000
```

## Command-line options

| Option | Required | Default | Description |
|---|---|---|---|
| `bomdoc` | Yes | | Path to the `.BomDoc` file. |
| `--build-qty N` | Yes | | Number of boards to build. |
| `--attrition P` | No | `0` | Extra % to order on every line, e.g. `2` for 2 %. |
| `--distributor D` | No | `default_distributor`, else `both` | `digikey`, `mouser` or `both`. Also accepts `Digi-Key` and `dk`. |
| `--only-digikey` | No | | Shortcut for `--distributor digikey`. |
| `--only-mouser` | No | | Shortcut for `--distributor mouser`. |
| `--strict` | No | off | Don't guess. Lines with no MPN or no manufacturer are not costed. A suggested part is shown on *Needs Data* for review. Generic passives are only searched when the value and package are given; capacitors also need a voltage. |
| `--quantities FILE` | No | from schematics | Altium BOM / Report Manager export (`.csv` or `.xlsx`) with a `Quantity` column. Lines are matched by MPN, or by Design Item ID and Comment. |
| `--prjpcb FILE` | No | auto-detect | The `.PrjPcb` to read schematics from. |
| `--out FILE` | No | auto-named | Output `.xlsx` name. A bare file name is saved in the output folder; a path with its own folder is used exactly as given. |
| `--out-dir DIR` | No | `output_dir`, else the BomDoc's folder | Folder to save the workbook in. Created if it doesn't exist. |
| `--config FILE` | No | `config/settings.json` | Alternative settings file. |
| `--trusted FILE` | No | `config/trusted_manufacturers.json` | Alternative trusted-manufacturer list. |
| `--no-cache` | No | off | Don't read or write `.bom_api_cache.json`. |
| `--dry-run` | No | off | Read the BomDoc and quantities only, with no API calls. |
| `-h`, `--help` | | | Show all options. |

## Settings reference

`config/settings.json` (start from [config/settings.example.json](config/settings.example.json)):

| Key | Default | Description |
|---|---|---|
| `currency` | `"USD"` | Currency used for all prices in the workbook. |
| `default_distributor` | `"both"` | Distributor(s) used when `--distributor` is not given: `"both"`, `"digikey"` or `"mouser"`. |
| `output_dir` | `""` | Folder for the costed workbook when `--out-dir` is not given, e.g. `"C:\\Quotes"` (backslashes doubled in JSON). Empty means next to the BomDoc. Environment variables such as `%USERPROFILE%` are expanded. |
| `digikey.client_id`, `digikey.client_secret` | | Digi-Key API credentials. |
| `digikey.locale_site` | `"ZA"` | Digi-Key site to price from. |
| `digikey.locale_currency` | `"USD"` | Currency Digi-Key returns prices in. |
| `digikey.locale_language` | `"en"` | Language for Digi-Key responses. |
| `digikey.skip_digireel` | `true` | Ignore Digi-Reel packaging, which has a reeling fee. |
| `mouser.api_key` | | Mouser Search API key. Mouser prices come back in your account's currency, often ZAR. |
| `fx_rates_to_target` | `{}` | Conversion rates into `currency`, e.g. `{"ZAR": 0.059}` means 1 ZAR = 0.059 USD. Keep these current. |
| `cache_hours` | `12` | How long API results are cached. |
| `max_alternatives_checked` | `6` | How many alternative candidates are priced per line. |
| `prefer_trusted_for_best` | `true` | Rank trusted manufacturers ahead of cheaper parts from other manufacturers. |

[config/trusted_manufacturers.json](config/trusted_manufacturers.json) lists trusted manufacturers and their aliases. Add an alias if a trusted brand shows as "No".

## Output workbook

| Sheet | Contents |
|---|---|
| **BOM Summary** | First sheet, in the Sportable BOM layout. One row per line with designators, description, quantities, Manufacturer/MPN 1 from the BomDoc, Manufacturer/MPN 2 as the tool's best choice, distributor, price and notes. Totals and cost per board are at the bottom. |
| **Costed BOM** | Column groups for the BOM, Digi-Key, Mouser, the best option and the alternative, plus notes. |
| **Needs Data** | Lines with a missing MPN, manufacturer, value or package. Each has a suggested part, an alternative and the fix to make in Altium. |
| **Summary** | Distributor(s) queried, then live formulas for line counts by status, planned total, cost per board and spend by distributor. |
| **Run Notes** | Parsing and quantity warnings, missing credentials and missing FX rates. |

Prices exclude shipping, duties/VAT and reeling fees.

## Repository layout

| File | Purpose |
|---|---|
| `bom_costing.py` | The tool (single file, Python 3.9+) |
| `SKILL.md` | Claude Skill definition (`altium-activebom-costing`) |
| `requirements.txt` | Python dependencies |
| `config/settings.example.json` | Settings template |
| `config/trusted_manufacturers.json` | Trusted-manufacturer list with aliases |

## Using it as a Claude Skill

Add this folder to your Claude skills, or install it from a plugin marketplace. Then ask Claude in plain language, for example:

- "Cost `C:\Projects\Board\Board.BomDoc` for 100 boards"
- "Cost this BomDoc for 250 boards from Mouser only, with 2% attrition, in strict mode"

Claude gathers the inputs, checks that the APIs are reachable, runs the tool and summarises the results. If you don't name a distributor, it uses your `default_distributor`. [SKILL.md](SKILL.md) describes the full workflow.

## Troubleshooting

| Problem | Fix |
|---|---|
| *0 BOM lines* | The file isn't an ActiveBOM BomDoc, or it was saved by a very old Altium version. Check that it starts with `\|RECORD=BOM`. |
| *Most quantities "assumed"* | The `.PrjPcb` isn't next to the BomDoc (use `--prjpcb`), `olefile` isn't installed, or the libraries use different Design Item IDs. Use `--quantities` with an Altium export instead. |
| *No credentials for ...* | Fill in the keys for the chosen distributor in `settings.json`, set the environment variables, or choose the other distributor. |
| *Mouser "too many requests" or daily limit* | Run again later. Cached lines are not looked up again. |
| *Wrong manufacturer matched* | Offers are filtered to the BomDoc manufacturer when one is given. Add aliases in `trusted_manufacturers.json`. |
| *Prices look wrong by a constant factor* | Check `fx_rates_to_target`. Mouser returns your account's currency. |

## License

See [LICENSE](LICENSE).
