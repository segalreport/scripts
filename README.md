# flock_flag.py - Flock Safety Audit Log Scanner

A single-file Python script that scans [Flock Safety](https://www.flocksafety.com/) automated license plate reader (ALPR) audit log exports for **immigration-related searches** and **other potentially concerning uses** - protest surveillance, ethnic targeting, civil custody disputes, personal use, sensitive PII, and more.

It was built to analyze audit logs obtained through a public records request to a Minnesota police department, where it surfaced thousands of immigration-related searches (ICE, HSI, Border Patrol) and hundreds of other questionable entries run by outside agencies through the city's cameras. It is published here so anyone can run the same analysis against their own city's Flock data.

**The script never modifies your source data.** It reads the original CSV or Excel exports, copies flagged rows verbatim into a new file, and adds exactly two new columns: which file the row came from, and why it was flagged. By default the new file is a formatted Excel workbook (`.xlsx`) with the flagged rows in a filterable table, slicers for point-and-click filtering, and a **Run Summary** tab of statistics from the scan.

---

## Requirements

- Python 3.6+
- No dependencies - standard library only (`csv`, `re`, `os`, `sys`, `argparse`, `collections`, `datetime`, `time`, plus `zipfile`/`io`/`xml` for reading **and writing** `.xlsx` files). No `openpyxl` or `pandas` required - the Excel workbook, including its table and slicers, is written by hand as raw OOXML, exactly as the reader parses it.

## Usage

Put `flock_flag.py` in the folder with your Flock audit exports (`.csv` or `.xlsx`) and run:

```bash
python flock_flag.py
```

By default it scans the current directory and a `completed/` subdirectory (if present), and writes results to `FLAGGED_SEARCHES.xlsx`.

Options:

```bash
python flock_flag.py --input /path/to/exports /another/path # scan specific directories
python flock_flag.py --output my_results.xlsx              # custom output filename
python flock_flag.py --output my_results.csv              # plain CSV instead of xlsx
python flock_flag.py --no-slicers                         # xlsx table without slicers
python flock_flag.py --all-rows                           # include every row, flagged
                                                           # or not (Flag_Category left
                                                           # blank on unflagged rows)
```

**The output format follows the `--output` extension:** `.xlsx` (the default) writes the formatted workbook described below; `.csv` writes the legacy plain CSV (all original columns plus `Source_File` and `Flag_Category`, no table/slicers/summary).

When it finishes, it prints a run summary - files and worksheets scanned, rows reviewed, match rate, warnings, errors - followed by the category breakdown:

```
Scanning 32 file(s) ...
  ...

============================================================
RUN SUMMARY
============================================================
Files scanned:     32   |  Skipped: 0
Worksheets seen:   34
Rows reviewed:     1,801,234
Flagged rows:      5,926
Match rate:        0.33%
Runtime:           1m 12s  (25,017 rows/sec)
Warnings:          2
Errors:            0

Warnings:
  ! network_audit_q3.xlsx has 3 worksheets (Audit, Network Audit, Notes); only the first ("Audit") was scanned.
  ! 1 file(s) have a different column layout than the majority (14 columns vs 13); columns were merged by name into the output.

Category breakdown (rows can appear in multiple categories):
    1,331  Immigration - HSI
      856  No-Purpose / Open-Ended Search
      752  Immigration - ICE
      ...

Output:            FLAGGED_SEARCHES.xlsx
  Tabs:     Flagged Searches, Run Summary
  Slicers:  Flag_Category, Org Name
```

## Input format

The script expects Flock Safety audit exports - the files a department produces in response to a records request. Departments hand these back as either **`.csv`** or **`.xlsx`** (Excel) files, and the script reads both; it picks up every `.csv` and `.xlsx` in the scanned directories. A typical export has 13 columns:

```
ID, Name, Org Name, Total Networks Searched, Time Frame, License Plate,
Reason, Case #, Filters, Search Time, Search Type, Text Prompt, Moderation
```

The script locates the **Reason** column by header name (case-insensitive), not by position, so it tolerates exports with different column orders or extra columns. Files without a `Reason` header are skipped with a notice.

Excel files are read with a small built-in parser that uses only the standard library (an `.xlsx` is really a zip of XML), so no `openpyxl` or `pandas` install is needed. Only the **first worksheet** of a workbook is read. The legacy `.xls` binary format is *not* supported - re-save those as `.xlsx` or `.csv` first.

**The scan tells you when something looks off** rather than passing it silently:

- **Multiple worksheets.** If a workbook has more than one tab, only the first is scanned, and the run raises a warning naming every tab so you know there's data it didn't read. (If a later tab holds real audit rows, split it into its own file and re-run.)
- **Odd column layout.** If some files don't share the same columns as the majority, the run warns that a different layout was seen. Nothing is dropped - the output uses the union of all columns - but the warning flags files worth a manual look.

Warnings are printed to the terminal and collected on the **Run Summary** tab.

Two quirks of Flock exports the script handles for you:

- **Multi-line fields.** The `Time Frame` field contains a start date and end date on separate lines inside one cell. This breaks `grep`-based analysis and some spreadsheet imports. Both readers - the `csv` module (multi-line quoted field) and the `.xlsx` parser (embedded newline) - parse it correctly.
- **Encoding noise.** CSV files are read as UTF-8 with BOM tolerance (`utf-8-sig`) and undecodable bytes are replaced rather than crashing the run.

It also deduplicates by filename across input directories (so a file present in two scanned folders is only processed once - note this means two *different* files that share a name will not both be read). Its own previous output files are automatically detected by their `Flag_Category` column and skipped, even if renamed.

## Output format

The output is a **new file** - the source exports are never touched. What that file contains depends on the `--output` extension.

### Default: an Excel workbook (`.xlsx`) with two tabs

**Tab 1 - "Flagged Searches".** Every flagged row, with **every original column copied verbatim**, plus two columns prepended:

| Column | Contents |
|---|---|
| `Source_File` | Filename the row came from, so every row is traceable to its source |
| `Flag_Category` | One or more category labels, joined with ` \| ` |

The rows are written as a native Excel **Table** (not loose cells), so the header carries sort/filter buttons and the table keeps its formatting as you work. Above the table sit two **slicers** - clickable filter panels - for:

- **`Flag_Category`** - filter to one or more reasons a row was flagged (e.g. show only ICE-related, or only protest-related, rows), and
- **the agency `Org Name`** - filter to the agency that ran the search.

Click values in either slicer to filter the table instantly; the two combine (agency **and** category). If your export names the agency column something other than `Org Name` (e.g. `Agency`, `Organization`), that column is used instead; if there's no agency column, only the `Flag_Category` slicer is added. Pass `--no-slicers` to get the table without them.

**Tab 2 - "Run Summary".** Statistics from the scan (see below).

### Alternative: plain CSV

Pass `--output NAME.csv` to get the legacy format instead: one CSV with the same `Source_File` + `Flag_Category` + verbatim columns, and no table, slicers, or summary tab. Useful for piping into other tools.

### What gets kept

If your files don't all share the same columns, the output uses the union of every column seen across all files (cells a given file didn't have are left blank), so nothing is dropped.

Rows whose Reason field is empty or redacted (`***`) are normally skipped - there is nothing to match against. Two exceptions: a row with a vendor moderation note is always kept regardless of its Reason, and `--all-rows` keeps everything.

### The Run Summary tab

The **Run Summary** tab (and a condensed version in the terminal) reports statistics gathered while scanning - useful both as a sanity check on a multi-million-row run and as self-documentation of what the run actually covered:

- **Volume & coverage** - total rows reviewed, files and worksheets scanned, min/avg/max rows per file, and the largest file.
- **Results** - total flagged rows, the overall match rate (flagged ÷ reviewed), and the full category breakdown.
- **Warnings** - multi-worksheet workbooks (only the first tab is read) and files whose column layout differs from the majority.
- **Errors** - any file that couldn't be read, with the reason.
- **Per-file breakdown** - one row per file (rows reviewed, flagged, tab count, status, last-modified), since that's where problems localize.
- **Run metadata** - run date, start/finish time, runtime, and throughput (rows/sec).

### A note on the hand-written `.xlsx`

Because the script stays dependency-free, the workbook - table, slicers, styles, and all - is assembled as raw OOXML (an `.xlsx` is a zip of XML). The table and its data are robust. The slicers use a newer Excel feature; if a given Excel build ever objects to them, the table and all data still open normally, and you can regenerate without them using `--no-slicers`. If you hit that, please open an issue.

---

## What it flags (and why)

There are two groups of categories with deliberately different matching rules.

### Group 1: Immigration categories - mutually exclusive

Each row gets **at most one** immigration label. Patterns are checked in priority order and the first match wins, so a search is never double-counted across immigration categories. This matters when you want defensible totals ("X immigration-related searches") rather than overlapping ones.

| Category | Matches | Why it's included |
|---|---|---|
| **Immigration - ICE Hold / Detainer** | "ice hold", "ice detainer", "ice warrant", "ice pickup", "ice administrative…" | The most explicit immigration-enforcement phrasing. Checked before the bare ICE pattern so these rows get the more descriptive label. |
| **Immigration - ICE** | the word "ice" standing alone (word-boundary match), anywhere in the reason | Catches "ICE" as the entire reason and inside phrases like "assist ICE with locate". See the false-positive note below - in audit data this almost always means the agency, but verify against your data. |
| **Immigration - HSI** | "HSI", "Homeland Security Investigations" | HSI is ICE's investigative arm. In our dataset this was the single largest immigration category. |
| **Immigration - ERO** | "ERO", "enforcement and removal" | ICE's Enforcement and Removal Operations - the deportation arm. |
| **Immigration - CBP / Border Patrol / USBP** | "CBP", "USBP", "border patrol", "customs and border" | Customs and Border Protection searching an interior city's cameras is worth surfacing on its own. |
| **Immigration - Deportation / Removal** | "deportat…", "removal order", "order of removal" | Explicit deportation language. |
| **Immigration - DHS** | "DHS", "Department of Homeland Security" | Parent department references. |
| **Immigration - USCIS** | "USCIS" | Rare, but it appears. |
| **Immigration - Structured Dropdown** | "Immigration (" | In 2026 Flock replaced free-text reasons with dropdown menus. The immigration option produces reasons like `Immigration (civil/administrative)`. **This pattern must run before the General pattern** - those strings also contain "immigra" and would otherwise be mislabeled. The dropdown change matters for transparency: the detail field is usually blank, so you can no longer tell whether a search was ICE-directed. |
| **Immigration - General** | "immigra…" | The catch-all: "immigration violation", "immigration inv", "assist immigration", etc. Runs last so the more specific labels above take precedence. |

### Group 2: "Iffy" categories - multiple matches 

A single search can legitimately be several things at once (a protest search whose reason field also contains someone's date of birth), so these labels stack. All matched labels are joined with ` | ` in the `Flag_Category` column.

| Category | Matches | Why it's included |
|---|---|---|
| **Protest / Political Surveillance** | "protest(s/ers/ing)", "demonstration(s)", "demonstrators", "DxE", "political sign", "rally/rallies", "picket(ing)", "sit-in" (hyphenated or joined), "activist vehicle" | ALPR networks used to track vehicles at protests and political events. Real examples from our dataset: `"2025 PROTEST"`, `"political signs"`, `"DxE Protest Suspect Vehicle"` (DxE is an animal-rights group). First Amendment activity is not a crime. |
| **Civil Unrest / Riot Response** | "riot(s/ing/ers)", "unrest", "civil disturbance", "looting" | Kept separate from protest because riot response can be legitimate, but it deserves review, especially single-word `"Riot"` reasons with no case number. |
| **Political / Extremist Group Tracking** | "proud boys", "oath keeper", "boogaloo", "antifa", "sovereign citizen", "militia member", "extremist activity", etc. | Tracking people by political-group affiliation rather than by a specific crime. `"Extremist Activity"` with no elaboration appeared in our data as the entire justification for a multi-state camera search. |
| **Racial/Ethnic - Officer Noted No PC or Not Wanted** | "NOT PC", "no probable cause", "not wanted…suspect" | Searches where the officer *wrote in the reason field* that there was no probable cause and the vehicle was not wanted - then ran the search anyway. The agencies flagged themselves. |
| **Racial/Ethnic - Ethnicity as Primary Descriptor** | nationality/ethnicity + crime-group noun: "romanian crew", "asian burglary", "somali gang", "haitian crew", "locating chinese…", and a generic race-word + "gang/crew/crime ring" pattern | Reasons where ethnicity is the *primary* search descriptor instead of a named suspect or a specific crime. This list is fuzzy by design and will need tuning per dataset - see the "Please Improve the Script" section. |
| **Sensitive PII - Race/Gender Codes in Reason** | shorthand codes like `B/M`, `W/F`, `H/M`, `A/F` | Police shorthand (Black Male, White Female, …) entered into a free-text field stored indefinitely on a commercial vendor's servers, usually alongside names and DOBs. |
| **Civil Use - Child / Family Custody** | **any** mention of "custody" except common criminal-custody phrasings ("in custody", "into custody", "escaped custody", "chain of custody", "custody of the suspect/prisoner/fugitive…", "custody status"), plus explicit civil phrases ("custody dispute", "parental custody", "visitation dispute", "parental abduction") | Custody disputes are civil matters. Using a criminal surveillance network to locate vehicles in family-court fights (without a criminal warrant) is a misuse. This pattern is deliberately broad; some criminal-custody language will get through the exclusions. **Review this category's rows by hand before citing them.** |
| **Civil Use - Restraining Order / Civil Matter** | "restraining order", "civil matter", "civil case", order-of-protection acronyms (TPO, OFP, HRO, DVPO, NCPO) | Same logic: civil process is not criminal investigation. Order-of-protection *violations* are crimes, so violation/arrest/warrant phrasing is excluded on every alternative, but free-text is messy and some criminal rows will still land here (e.g. a dropdown assault category with "ofp" in the detail field); review them. |
| **Reproductive Healthcare - Abortion-Related Search** | "abortion(s)", "planned parenthood", "reproductive health/clinic/care", "miscarriage", "mifepristone", "misoprostol", "fetal remains" | In May 2025, a Texas sheriff's office searched ~83,000 Flock cameras nationwide for a woman who self-managed an abortion - the logged reason was literally *"had an abortion, search for female"* (reported by 404 Media; the search reached cameras in Illinois, prompting a state investigation). Post-Dobbs, agencies using ALPR networks to track people over reproductive healthcare is a documented abuse vector. Most datasets will have **zero** hits here - that's the good outcome, but check every time. Some matches may be legitimate (a crime at a clinic); review before citing. |
| **Religious Targeting - Faith-Based Search Descriptor** | "mosque", "muslim", "islamic", "synagogue", "jewish", "sikh", "hindu", "imam", "rabbi", "jewish/buddhist/hindu/sikh temple" | Religion used as a search descriptor, or surveillance of worshippers. The bare words "church" and "temple" are deliberately excluded: in our 1.8M-row test dataset, every "church" hit was the church as a *burglary or theft victim* (plus an officer surnamed Church), and "temple" collides with place names - including them buries the signal in noise. If you suspect faith-institution surveillance phrased via "church", review those rows manually. |
| **Press Freedom - Journalist / Media Targeting** | "journalist", "reporter", "news media", "newsroom", "press pass/credential/conference" | Surveillance of journalists is a canonical ALPR abuse scenario. Zero hits in our test dataset - that's the good outcome, but check every time. The bare word "press" is excluded ("press charges" appears constantly in police logs). |
| **Gender Identity - Trans / LGBTQ+ / Gender-Affirming Care** | "transgender", "trans woman/man/youth…", "gender-affirming", "gender clinic", "LGBTQ", "drag show/queen", "pride parade/event/fest" | Several states criminalize gender-affirming care for minors, and refuge-state camera networks are searchable by agencies from those states - the same interstate abuse vector as the abortion case. Zero hits across 1.8M test rows (the substring "gender" appeared in zero reason fields). Zero is the good outcome; check every time. Bare "trans", "drag", and "pride" are excluded ("transport", "drag racing"). |
| **Private Use - Bail Bond / Bounty Recovery** | "bounty", "bail bond(sman)", "bail recovery", "fugitive recovery agent" | Bounty hunters and bail bondsmen are private commercial actors - locating bail skips for a bond company is not a criminal investigation. "Bail jumping" is deliberately NOT matched: it is itself a crime, and police searching for a bail jumper with a warrant is legitimate. Zero hits in our test dataset. |
| **Personal Use of System** | "my vehicle", "my car", "test my car", "personal vehicle… training" | Officers looking up their own vehicles. Small in count, big in what it says about access controls. |
| **No-Purpose / Open-Ended Search** | "daytime search for best result" | A Flock UI artifact: this exact phrase appears hundreds of times across dozens of unrelated agencies, satisfying the mandatory "reason" field with what is actually a *camera image filter setting*, not an investigative purpose. No crime, no case, no suspect. It demonstrates the audit log's accountability mechanism accepting a button-press as a justification. |
| **Mission Creep - Non-Criminal Use** | "city planning", "traffic analysis", "traffic study", "parking study", "pedestrian count" | A criminal-investigation database used for municipal planning. Whatever you think of traffic studies, they are a different legal basis than criminal investigation, and using the system this way normalizes mass collection. |
| **Sensitive PII - DOB in Reason** | "DOB", "date of birth" | Full dates of birth typed into the reason field, usually alongside full names. |
| **Sensitive PII - ID / License Number in Reason** | "SSN", "social security", driver's-license numbers | Government ID numbers in a free-text field on a vendor's servers. |
| **CI / Controlled Buy Operation** | "buy walk", "controlled buy", "drug buy", "CI vehicle", "undercover buy" | Active undercover operations - sometimes with full case numbers - documented in plaintext in a third-party vendor's audit log. An operational-security problem as much as a privacy one. |
| **Highway Interdiction / Travel Profiling** | "interdiction check", "travel pattern", "suspicious traveler", "highway interdiction" | Interdiction policing stops vehicles based on travel-pattern profiling rather than specific criminal information. Our dataset included named individuals run through a multi-state camera network as `"interdiction check <name>"`. |
| **Juvenile Suppression Detail** | "juvenile suppression" | Targeted enforcement sweeps directed at minors, run through an ALPR network. Rare but worth surfacing. |
| **Vendor Moderation Note** | *any non-empty `Moderation` column* (not a keyword pattern - this is a special case checked on every row, even rows whose Reason is blank or redacted) | This column is almost always blank. When Flock itself writes something there, you want to see it. In our dataset, the only moderation notes were Flock disclosing a bug that let searches run against *"a larger set of cameras than intended by the user"*, attached to two ICE-detainer searches by an out-of-state task force that supposedly no longer had access. |

---

## Caveats & limitations

**This is keyword matching, not intelligence.** The script is deliberately a dumb, deterministic, auditable filter - the same input always produces the same output, and anyone can read the regexes and verify what it does. That's the right property for journalism and public-records work, but it means:

- **False positives are expected.** "Ice" can mean methamphetamine in narcotics contexts or a suspect's nickname. "Custody" patterns can catch criminal custodial language despite the lookaheads. Every flagged row should be reviewed by a human before being cited.
- **False negatives are guaranteed.** The script only knows the words it was taught. Misspellings (our dataset had `"whitwortth protest"`, caught only because "protest" was spelled right), novel phrasings, and categories of misuse we haven't seen yet will slip through. **This is the most important limitation - see below.**
- **The standalone-ICE judgment call:** most matches in the ICE category are the bare word "ice" as the entire reason. In our dataset we verified these were agency references by checking companion entries from the same agencies ("ICE pick up", "ICE+ERO", "ice administrative warrant"). You should run the same check on your data before citing the number.
- The output file contains the most sensitive rows from your dataset by design - names, DOBs, case details. Handle it accordingly, and redact before publishing.

## Please Improve the Script

This script gets better only if you run it and report back.

**1. False positives: help hone the patterns.**
If you run this against your data and a category is noisy, please open an issue with the category name and a few example reason strings (redact names/plates as needed). Pattern fixes are usually one-line changes and benefit everyone downstream.

**2. Most importantly - misses: tell me what the script didn't catch.**
If you review your data and find concerning searches this script did **not** flag - an abuse category we haven't thought of, agency-specific phrasing, regional slang, a new Flock UI artifact - please open an issue describing it (or a PR adding the pattern). Every category in this script exists because it showed up in one department's real data. Your dataset will contain things ours didn't. Reporting them is how the next person's Flock audit logs gets analyzed properly.

When reporting, the ideal issue includes: the verbatim reason string (redacted as needed), the agency type, and what you believe it indicates.

---

## Background

This script was developed while analyzing 16 months of Flock Safety audit logs (~1.8 million search records) from St. Louis Park, Minnesota, obtained through a public records request. Findings from that analysis included over 2,500 immigration-related searches by outside agencies through one city's cameras, protest and activist tracking by out-of-state departments, ethnicity-as-descriptor searches, civil custody locates, and Flock's own in-log disclosure of a bug that ran searches against more cameras than users intended.

You can request this same data from your own city. Flock audit logs are public records in most states - ask for the "Audit" and "Network Audit" CSV exports for your local police department, covering as long a date range as they'll give you.

## License

MIT - use it, fork it, improve it.
