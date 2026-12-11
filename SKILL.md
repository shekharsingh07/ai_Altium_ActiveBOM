---
name: altium-activebom-costing
description: Cost an Altium ActiveBOM (.BomDoc) against Digi-Key and Mouser - stock, price breaks, lead times, trusted manufacturers, best option per line and in-stock alternatives - and write a costed Excel BOM.
---

# Altium ActiveBOM costing (Digi-Key + Mouser)

Reads an Altium ActiveBOM document (`*.BomDoc`), works out per-board quantities from the
project's schematics, looks every part up through the **official Digi-Key Product Information
API v4** and **Mouser Search API v1**, and writes a new costed `.xlsx` next to the BomDoc.
The `.BomDoc` itself is never modified.

## Where the tool lives

All files sit beside this `SKILL.md` (repo root of
[ai_Altium_ActiveBOM](https://github.com/shekharsingh07/ai_Altium_ActiveBOM)).
Local install example: `C:\Users\ShekharSingh\Desktop\Projects\Tools\Claude Skills\ai_Altium_ActiveBOM\`

| File | Purpose |
|---|---|
| `bom_costing.py` | The tool (single file, Python 3.9+) |
| `requirements.txt` | `requests`, `openpyxl`, `olefile` |
| `config/settings.example.json` | Copy to `config/settings.json` and fill in API keys, currency, FX rates |
| `config/trusted_manufacturers.json` | Editable trusted-manufacturer list with aliases (TI, ADI, ST, Murata, Yageo, ...) |

Credentials may also come from env vars `DIGIKEY_CLIENT_ID`, `DIGIKEY_CLIENT_SECRET`, `MOUSER_API_KEY`
(these override settings.json). Never print, log or commit the keys; `settings.json` is git-ignored.

## Workflow

1. **Gather inputs** (ask with AskUserQuestion if not given):
   - Path to the `.BomDoc` (the project's `.PrjPcb` and `.SchDoc`s should sit beside it / be referenced by it).
   - Build quantity (number of boards) and optional attrition % (e.g. 2-5 % for passives).
   - Optional: an ActiveBOM / Report Manager export (csv/xlsx) to take quantities from instead of
     the schematics — use this for multi-channel designs or assembly variants.
   - Distributor: Digi-Key, Mouser or both. Use what the user says ("Mouser only", "just Digi-Key",
     "both") and pass `--distributor digikey|mouser|both`. If they don't say, don't ask: leave the flag
     off and the tool uses `default_distributor` from settings.json (`"both"` unless changed).
   - Normal or `--strict` mode (see *Missing BOM data*). Suggest strict for production / quote runs.
   - Output folder: only if the user names one ("save it in C:\Quotes") pass `--out-dir "<folder>"`
     (created if missing). Don't ask otherwise: the tool uses `output_dir` from settings.json, else the
     BomDoc's folder.
2. **Make sure the tool folder is reachable** (connected folder, or ask for access to
   `...\Claude Skills`). Install deps if needed: `pip install -r requirements.txt`.
3. **Check API reachability before running.** From the shell you'll run in:
   `curl -s -o /dev/null -w "%{http_code}" https://api.digikey.com/` and same for `https://api.mouser.com/`
   (only the distributor(s) being used).
   - `000` / proxy 403 means the session's network allowlist blocks them. Don't try to scrape the
     websites instead. Either ask the user to have `api.digikey.com` and `api.mouser.com` added to the
     allowed domains (Settings > Capabilities, or their org admin), or give them the exact command to
     run themselves on Windows (see below) and then read the resulting xlsx.
   - A quick `--dry-run` works offline and validates BomDoc parsing + quantities.
4. **Run:**
   ```
   python bom_costing.py "<path>\Project.BomDoc" --build-qty 100 [--attrition 2]
          [--quantities export.csv] [--prjpcb path.PrjPcb] [--out costed.xlsx]
          [--out-dir "<folder>"] [--strict] [--distributor digikey|mouser|both] [--no-cache] [--dry-run]
   ```
   `--distributor` also accepts `Digi-Key`, `dk`, etc.; `--only-digikey` / `--only-mouser` still work.
   With a single distributor, the other distributor's columns stay blank and best option, alternatives and
   suggestions come only from the chosen one. Only the chosen distributor needs credentials and API reachability.
   On the user's Windows machine: `py "C:\Users\ShekharSingh\Desktop\Projects\Tools\Claude Skills\ai_Altium_ActiveBOM\bom_costing.py" "<BomDoc>" --build-qty 100`.
   Output defaults to `<BomDoc name>_costed_<YYYYMMDD_HHMMSS>.xlsx` beside the BomDoc, with `_DigiKey` or
   `_Mouser` after `costed` when only one distributor is used (e.g. `Project_costed_Mouser_20261208_143005.xlsx`),
   so runs never overwrite each other. `--out-dir` (or `output_dir` in settings.json) saves it in another
   folder instead, created if missing; `--out-dir` wins over the setting. `--out` sets the file name: a bare
   name goes in the output folder, a path with its own folder is used as given. Tell the user where the file was written.
   Mouser allows ~30 calls/min and 1,000/day, so a 100-line BOM takes a few minutes; results are
   cached for 12 h in `.bom_api_cache.json` so re-runs (e.g. different build qty) are fast.
5. **Report back** in 3-6 lines: which distributor(s) were queried, planned total and cost per board, how many lines are in stock /
   partial / no stock / not found, which lines got alternatives, any non-trusted manufacturers, how many
   lines are on the *Needs Data* sheet (and not costed, in strict mode), how many generic passives were
   matched by value/package, which lines got a suggested part + alternative, and the key warnings from *Run Notes*. Point to the file; don't re-list the BOM.

## What the tool does

**BomDoc parsing** – plain-text, one `|RECORD=...|KEY=VALUE|` record per line. Each `CatalogItem`
is a BOM line; the `PartChoice` records that follow it carry manufacturer links
(`MANUFACTURER`, `MANUFACTURERPARTNO`, `SUPPLIER`, `SUPPLIERPARTNO`). MPN priority:
PartChoice → component parameters (`Manufacturer Part Number [n]`, `MPN`, `Manufacturer [n]`,
`Supplier [n]`/`Supplier Part Number [n]`) → Design Item ID (flagged). Extra part choices are kept
as candidate alternates. Graphical / mechanical / "no BOM" components are dropped.

**Quantities** – the BomDoc does not store quantities or designators, so the tool reads the
`.SchDoc`s listed in the `.PrjPcb` (binary via `olefile`, or ASCII), counts unique designators per
component (multi-part parts count once) and matches them to BOM lines by Design Item ID + Comment.
Unmatched designators and lines without a quantity (assumed 1) are listed in *Run Notes*.
Multi-channel sheets and variants are **not** expanded — use `--quantities` with an Altium export for those.

**Pricing & selection** – Required qty = qty/board × build qty × (1 + attrition). For every
distributor offer (each Digi-Key packaging variation, each Mouser listing) the order qty is raised to
MOQ and rounded to the order multiple, then priced at the matching price break. Prices are requested
in USD (`currency` / `X-DIGIKEY-Locale-Currency`; Mouser returns its account currency, often ZAR for a
South African account) and converted with `fx_rates_to_target` (e.g. `{"ZAR": 0.059}` = 1 ZAR -> 0.059 USD)
if a distributor answers in another currency. Keep that rate current. Best option per line:
1. offers that can ship the full order qty from stock,
2. trusted manufacturer first (configurable), then lowest extended cost, then shortest lead time.
If nobody has full stock: most stock (*Partial*), else shortest lead time (*No stock*).

**Alternatives** (only when the best option is not fully in stock, or lifecycle is
obsolete/EOL/NRND), tried in order and priced the same way: other BomDoc part choices → Digi-Key
`/substitutions` → Mouser `SuggestedReplacement` → description keyword search restricted to trusted
manufacturers and in-stock parts (flagged *VERIFY form/fit/function*). Always tell the user that
alternatives need an engineering check (footprint, ratings, pinout) before use.

## Missing BOM data

Every line is checked after quantities are known; anything missing is listed on the **Needs Data**
sheet with what the tool did and the parameter to add in Altium.

| Situation | Normal mode | `--strict` |
|---|---|---|
| Distributor part no. only (`Supplier n` / `Supplier Part Number n`) | Priced via that part no.; the MPN it resolves to is used at the other distributor | Same (exact part) |
| No MPN, generic R / ceramic C / L with value **and** package | Value/package search (below) | Searched only if complete (capacitors also need a voltage) |
| No MPN, anything else (ICs, ferrite beads, resistor arrays, electrolytic/tantalum caps...) | Searched by Design Item ID, then by description | Not costed; part suggested for review |
| MPN but no manufacturer | Searched by MPN at any manufacturer (trusted preferred) | Not costed; part suggested for review |
| Quantity not found in schematics | Assumed 1/board, flagged | Same |

**Suggested part + alternative** – every line with no MPN (and no distributor part no.) or no manufacturer
gets a *suggested part* and an *alternative from a different manufacturer*, both able to ship the full
quantity from stock, trusted manufacturers first, then cheapest. Sources, in order: the MPN at any
manufacturer → value/package match (generic passives) → Design Item ID hits → description keyword search
(trusted makers only; if the line names a package size, results must match it). Normal mode costs the
line with the suggested part (Recommendation "suggested ... - verify"); strict mode shows the suggestion
but leaves it out of the totals (status *Needs data - suggestion only*). Lines where nothing suitable is
found get *Needs data - skipped* / "manual sourcing". The Needs Data sheet lists suggested and alternative
manufacturer, MPN, distributor part no., unit price, stock and basis, plus the exact `Manufacturer 1` /
`Manufacturer Part Number 1` values to paste into Altium. Always tell the user these are proposals that
need an engineering check, especially description-based ones.

**Value/package search for generic passives** – kind is taken from the designator prefix (R/C/L) or
the description. Value comes from `Value`/Comment (`4k7`, `10K`, `100nF`, `0.1uF`, `4u7`, `10uH`, `0R`);
package from `Package`/`Case`/`Footprint` (`0603`, or IPC names like `RESC1608X55N` → 0603); also
tolerance, voltage and dielectric if present. Both distributors are searched for in-stock parts, and
each result is **checked against its description**: value exact (±0.5 %), same package, tolerance
equal or tighter, voltage equal or higher, dielectric same or better (e.g. X7R accepted for X5R).
Trusted manufacturers are preferred, then the lowest cost. Results are labelled "generic match, check
specs". The same search is also used to find alternatives for out-of-stock passives that do have an MPN.

## Output workbook

- **BOM Summary** (first sheet, Sportable BOM layout: Tahoma 10, grey header, one row per line sorted by
  designator) – Designator · Description · Quantity (per board) · `QTY <build> + <attrition>%` (formula) ·
  **Manufacturer 1 / Manufacturer Part Number 1 = the BomDoc's values** · **Manufacturer 2 / Manufacturer
  Part Number 2 = the tool's best choice** (BomDoc part if it is the best in-stock option, otherwise the
  alternative / suggested part) · Distributor · Distributor Part Number (link) · Order Qty · Unit Price ·
  Ext. Price (formula) · Stock · Lead (wks) · Note. Yellow = best choice differs from the BomDoc, red =
  nothing suitable in stock or not costed (strict-mode suggestions are shown but not priced). Total and
  per-board rows at the bottom.
- **Costed BOM** – column groups: *BOM* (line, designators, qty/board, required qty, description,
  manufacturer, MPN, trusted flag) · *Digi-Key* (part no., stock, unit, ext. cost, order qty, MOQ, lead
  weeks, lifecycle, link) · *Mouser* (same) · *Best Option* (distributor, part no., unit, ext. cost, stock
  status, saving vs the other distributor, recommendation, planned ext. cost) · *Alternative* (mfr, MPN,
  trusted, distributor, part no., stock, unit, ext. cost, lead, source, note, link) · *Notes*.
  The BOM group has a *Data Issues* flag, and each distributor block shows the *Mfr / MPN* it actually matched.
- **Needs Data** – one row per line with missing data: issues, what the tool did, result, suggested part and
  alternative (mfr, MPN, distributor part no., unit, stock, basis/caution), and the fix to make in Altium.
- **Summary** – distributor(s) queried, then live formulas: line counts by status (incl. needs-data / skipped / generic matches), planned total (best option or alternative where
  no stock), cost per board, spend split by distributor, all-Digi-Key / all-Mouser totals.
- **Run Notes** – parsing/quantity warnings, missing credentials, missing FX rates.

Prices exclude shipping, duties/VAT and reeling fees (Digi-Reel variations are skipped by default).

## Getting API access (one-off, tell the user if keys are missing)

- **Digi-Key**: developer.digikey.com → create an organisation and a *production* app with the
  *Product Information V4* API → copy Client ID / Client Secret. Uses the 2-legged client-credentials flow.
  Defaults: `locale_site` "ZA", `locale_currency` "USD" (set `currency` + `locale_currency` to change currency).
- **Mouser**: log in to mouser.co.za → My Account → APIs → request a *Search API* key (emailed).
  Prices come back in the account's currency.

## Troubleshooting

- *0 BOM lines*: file is not an ActiveBOM BomDoc (or a very old one) — check it starts with `|RECORD=BOM`.
- *Most quantities "assumed"*: `.PrjPcb` not next to the BomDoc (pass `--prjpcb`), `olefile` missing, or
  libraries use different Design Item IDs — fall back to `--quantities <export>`.
- *Mouser "too many requests" / daily limit*: rerun later; cached lines are not re-queried.
- *Wrong manufacturer matched*: offers are filtered to the BomDoc manufacturer when one is given; add
  aliases in `trusted_manufacturers.json` if a trusted brand is shown as "No".
