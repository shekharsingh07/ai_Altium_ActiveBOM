# ai_Altium_ActiveBOM

A Claude Skill and Python tool that costs an **Altium ActiveBOM** (`.BomDoc`) against **Digi-Key** and **Mouser**. It writes a costed Excel BOM with stock, price breaks, lead times, trusted-manufacturer flags, the best option for each line, and in-stock alternatives.

Your original `.BomDoc` is never modified.

## What it does

- **Parses the BomDoc.** It reads each BOM line and its part choices (manufacturer, MPN, supplier part numbers). Graphical, mechanical and "no BOM" items are skipped.
- **Works out quantities.** It counts unique designators per component from the project's `.SchDoc`s (found through the `.PrjPcb`). You can also supply an Altium quantity export with `--quantities`, which you'll need for multi-channel designs or assembly variants.
- **Prices every line.** Lookups use the official Digi-Key Product Information API v4 and the Mouser Search API v1. Each order quantity is raised to the MOQ, rounded to the order multiple, and priced at the matching price break.
- **Picks the best option.** Offers that can ship the full quantity from stock come first. Among those, trusted manufacturers rank first, then the lowest extended cost, then the shortest lead time.
- **Suggests alternatives** when stock is short or a part is obsolete, EOL or NRND. Sources are other BomDoc part choices, Digi-Key substitutions, Mouser suggested replacements, and a keyword search limited to trusted, in-stock parts.
- **Matches generic passives.** Resistors, ceramic capacitors and inductors that have no MPN are matched by value and package, and each match is checked against the part description.
- **Flags missing data and suggests parts.** Lines with missing data go on a *Needs Data* sheet with a suggested fix. Lines with no MPN or no manufacturer get a suggested in-stock part and an alternative from a different manufacturer, ready to paste into Altium. In `--strict` mode these suggestions are shown but not included in the totals.

## Output workbook

| Sheet | Contents |
|---|---|
| **BOM Summary** | First sheet, in the Sportable BOM layout: designators, description, quantities, Manufacturer/MPN 1 from the BomDoc, Manufacturer/MPN 2 = best choice, distributor, price and notes |
| **Costed BOM** | BOM, Digi-Key, Mouser, Best Option and Alternative column groups, plus notes |
| **Needs Data** | Lines with missing MPN, manufacturer, value or package, a suggested part and alternative for each, and how to fix them in Altium |
| **Summary** | Live formulas for line counts by status, planned total, cost per board and spend by distributor |
| **Run Notes** | Parsing and quantity warnings, missing credentials, missing FX rates |

Prices exclude shipping, duties/VAT and reeling fees.

## Repository layout

| File | Purpose |
|---|---|
| `SKILL.md` | Claude Skill definition (`altium-activebom-costing`) |
| `bom_costing.py` | The tool (single file, Python 3.9+) |
| `requirements.txt` | `requests`, `openpyxl`, `olefile` |
| `config/settings.example.json` | Template for API keys, currency, FX rates and options |
| `config/trusted_manufacturers.json` | Editable trusted-manufacturer list with aliases |

## Setup

```bash
pip install -r requirements.txt
cp config/settings.example.json config/settings.json   # then fill in your keys
```

You can also set the credentials as environment variables, which override `settings.json`:

```
DIGIKEY_CLIENT_ID, DIGIKEY_CLIENT_SECRET, MOUSER_API_KEY
```

`config/settings.json` and the API cache are git-ignored. Never commit your keys.

### Getting API keys

- **Digi-Key:** go to [developer.digikey.com](https://developer.digikey.com), create an organisation and a *production* app with the *Product Information V4* API, then copy the Client ID and Client Secret. Pricing defaults to USD from the ZA site (`locale_site: "ZA"`, `locale_currency: "USD"`). Set `fx_rates_to_target` (e.g. `{"ZAR": 0.059}`) so Mouser prices in rand are converted.
- **Mouser:** go to mouser.co.za, then My Account → APIs, and request a *Search API* key.

## Usage

```bash
python bom_costing.py "path/to/Project.BomDoc" --build-qty 100 [--attrition 2]
       [--quantities export.csv] [--prjpcb path.PrjPcb] [--out costed.xlsx]
       [--strict] [--distributor digikey|mouser|both] [--no-cache] [--dry-run]
```

- `--distributor` picks which distributor(s) to query. Without it, the tool uses `default_distributor` from `config/settings.json` (`"both"` if not set). `--only-digikey` and `--only-mouser` still work as shortcuts.

- `--dry-run` parses the BomDoc and quantities without making any API calls. It works offline.
- By default the output is written beside the BomDoc as `<BomDoc name>_costed_<YYYYMMDD_HHMMSS>.xlsx`, with `_DigiKey` or `_Mouser` after `costed` when only one distributor is used (e.g. `Project_costed_Mouser_20261208_143005.xlsx`). `--out` sets the name yourself.
- Mouser allows about 30 calls a minute and 1,000 a day. Results are cached for 12 hours in `.bom_api_cache.json`, so re-runs are fast.

## Using it as a Claude Skill

Add this folder to your Claude skills (or install it from a plugin marketplace), then ask Claude to cost a `.BomDoc`. `SKILL.md` describes the workflow Claude follows: gather the inputs, check that the APIs are reachable, run the tool, and summarise the results.

> Suggested alternatives and generic passive matches always need an engineering check (footprint, ratings, pinout) before use.

## License

See [LICENSE](LICENSE).
