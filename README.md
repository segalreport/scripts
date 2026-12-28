# flock_flag.py - Flock Safety Audit Log Scanner

A single-file Python script that scans [Flock Safety](https://www.flocksafety.com/) automated license plate reader (ALPR) audit log exports for **immigration-related searches** and **other potentially concerning uses** - protest surveillance, ethnic targeting, civil custody disputes, personal use, sensitive PII, and more.

It was built to analyze audit logs obtained through a public records request to a Minnesota police department, where it surfaced thousands of immigration-related searches (ICE, HSI, Border Patrol) and hundreds of other questionable entries run by outside agencies through the city's cameras. It is published here so anyone can run the same analysis against their own city's Flock data.

**The script never modifies your source data.** It reads the original CSV or Excel exports, copies flagged rows verbatim into a new file, and adds exactly two new columns: which file the row came from, and why it was flagged. By default the new file is a formatted Excel workbook (`.xlsx`) with the flagged rows in a filterable table (a frozen header with filter dropdowns on every column) and a **Run Summary** tab of statistics from the scan.

---

## Web version

`web/` is the same scanner as a web page, live at [fineprint.report/flockscan](https://fineprint.report/flockscan), for people who don't run Python. They drop in CSV, Excel or zip exports of any size (multi-gigabyte files and zips of zips work), watch the scan live, filter the flagged searches by category and agency, and download the same Excel workbook. Everything runs in their browser; files are never uploaded. People who want FinePrint to see their results email the CSV.

Nothing is installed: it runs in any current version of Chrome, Edge, Firefox or Safari (roughly anything updated since mid-2023), and older browsers get a plain message saying what won't work. Before a scan, people can turn off categories that are noisy for their data (all are on by default); afterward they can filter the flagged searches by category (with "only this one"), agency, file, date range and text, and sort by date, agency or networks searched.

The page uses the exact rules in `flock_flag.py`: `tools/export_rules.py` copies them into `web/engine/rules.js`, and the tests fail if the website and this script disagree on any of about 3,500 test strings or on the flagged rows of the test exports. It also reads every worksheet of a workbook (this script reads the first) and scans gzipped CSVs.

To run it locally or publish a change, see [docs/WEB_SETUP.md](docs/WEB_SETUP.md).

Tests:

```bash
python -m unittest discover -s tests   # category intent tests
node --test tests/*.mjs                 # website engine vs. this script
```

---

## Requirements

- Python 3.6+
- No dependencies - standard library only (`csv`, `re`, `os`, `sys`, `argparse`, `collections`, `datetime`, `time`, plus `zipfile`/`io`/`xml` for reading **and writing** `.xlsx` files). No `openpyxl` or `pandas` required - the Excel workbook, table and all, is written by hand as raw OOXML, exactly as the reader parses it.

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
python flock_flag.py --all-rows                           # include every row, flagged
                                                           # or not (Flag_Category left
                                                           # blank on unflagged rows)
```

**The output format follows the `--output` extension:** `.xlsx` (the default) writes the formatted workbook described below; `.csv` writes the legacy plain CSV (all original columns plus `Source_File` and `Flag_Category`, no table or summary tab).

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
  Filter:   use the droparrows on the table header (row 1)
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

The rows are written as a native Excel **Table** (not loose cells), starting in cell A1 with the header row **frozen** so it stays visible as you scroll. Every column header carries a **filter dropdown**, so you can:

- filter **`Flag_Category`** to one or more reasons a row was flagged (e.g. show only ICE-related, or only protest-related, rows),
- filter the agency column (**`Org Name`**) to the agency that ran the search, and
- combine them (agency **and** category) - the filters stack, and you can sort any column from the same dropdown.

Click the little arrow in a column's header cell to open its filter. This covers the same need as a slicer panel (filter by flag reason and by agency) using Excel's built-in, universally-supported table filters.

**Tab 2 - "Run Summary".** Statistics from the scan (see below).

### Alternative: plain CSV

Pass `--output NAME.csv` to get the legacy format instead: one CSV with the same `Source_File` + `Flag_Category` + verbatim columns, and no table or summary tab. Useful for piping into other tools.

### What gets kept

If your files don't all share the same columns, the output uses the union of every column seen across all files (cells a given file didn't have are left blank), so nothing is dropped.

Rows whose Reason field is empty or redacted (`***`) are normally skipped - there is nothing to match against. Exceptions: a row with a vendor moderation note is always kept regardless of its Reason, a row with a junk `Case #` entry (see below) is kept, and `--all-rows` keeps everything.

Most categories look only at the `Reason` column. Five also check the `Case #` column: **UAC Child Checks**, because a Florida agency typed `"UAC"` there, and the four junk-entry categories - **Because / Just Because**, **Keyboard Mashing / Gibberish**, **Joke / Mocking**, and **Insult / Profanity** - because EFF found a sheriff's office typing `"LOL"` as the case number. Placeholders are *not* checked there, since `TBD` or `N/A` is a normal pending case number.

### The Run Summary tab

The **Run Summary** tab (and a condensed version in the terminal) reports statistics gathered while scanning - useful both as a sanity check on a multi-million-row run and as self-documentation of what the run actually covered:

- **Volume & coverage** - total rows reviewed, files and worksheets scanned, min/avg/max rows per file, and the largest file.
- **Results** - total flagged rows, the overall match rate (flagged ÷ reviewed), and the full category breakdown.
- **Warnings** - multi-worksheet workbooks (only the first tab is read) and files whose column layout differs from the majority.
- **Errors** - any file that couldn't be read, with the reason.
- **Per-file breakdown** - one row per file (rows reviewed, flagged, tab count, status, last-modified), since that's where problems localize.
- **Run metadata** - run date, start/finish time, runtime, and throughput (rows/sec).

### A note on the hand-written `.xlsx`

Because the script stays dependency-free, the workbook - table, styles, and all - is assembled as raw OOXML (an `.xlsx` is a zip of XML). It deliberately sticks to standard, widely-supported features (a table with filter dropdowns, a frozen header) so the file opens cleanly in Excel, LibreOffice, and Google Sheets. If any file ever fails to open, `--output NAME.csv` gives you a plain CSV with the same data - please also open an issue.

---

## What it flags (and why)

There are two groups of categories with deliberately different matching rules.

### Group 1: Immigration categories - mutually exclusive

Each row gets **at most one** immigration label. Patterns are checked in priority order and the first match wins, so a search is never double-counted across immigration categories. This matters when you want defensible totals ("X immigration-related searches") rather than overlapping ones.

| Category | Matches | Why it's included |
|---|---|---|
| **Immigration - UAC Child Checks (UAC SVI)** | "UAC" (as a whole word), "UAC SVI", "unaccompanied (alien) child/children/minor", "safety verification"; also checks the `Case #` column | ICE's Unaccompanied Alien Children (UAC) Safety Verification Initiative, launched with its 287(g) partners in November 2025, pays local police to find and interview immigrant children who crossed the border without a parent and now live with a sponsor, usually a relative. An ICE program manager told the Eagle Lake, Texas council in December 2026 that ICE pays $2,500 for every address an officer visits and $22,500 for every child interviewed. FinePrint found Robstown, Texas police logging Flock searches as `"UAC SVI"`, and Florida's wildlife agency typing `"UAC"` as the case number with `"ICE"` as the reason ([FinePrint, Dec 2026](https://fineprint.report/feed/robstown-police-flock-searches-ice-uac-svi)). Checked first, so those searches get this label instead of the generic ICE one. Bare "SVI" is not matched; it also stands for Special Victims units. |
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
| **Protest / Political Surveillance** | "protest(s/ers/ing)", "demonstration(s)", "demonstrators", "DxE", "No Kings" / "no king", "political sign", "rally/rallies", "picket(ing)", "sit-in" (hyphenated or joined), "activist vehicle" | ALPR networks used to track vehicles at protests and political events. Real examples from our dataset: `"2025 PROTEST"`, `"political signs"`, `"DxE Protest Suspect Vehicle"` (DxE is an animal-rights group). EFF found agencies logging just `"no kings"` or `"no king"` during the 2025 No Kings protests, with no other protest word, so that phrase is matched on its own. First Amendment activity is not a crime. |
| **Civil Unrest / Riot Response** | "riot(s/ing/ers)", "unrest", "civil disturbance", "looting" | Kept separate from protest because riot response can be legitimate, but it deserves review, especially single-word `"Riot"` reasons with no case number. EFF found U.S. Border Patrol searching for `"Portland Riots"` days after the No Kings protests. |
| **Political / Extremist Group Tracking** | "proud boys", "oath keeper", "boogaloo", "antifa", "sovereign citizen", "militia member", "extremist activity", etc. | Tracking people by political-group affiliation rather than by a specific crime. `"Extremist Activity"` with no elaboration appeared in our data as the entire justification for a multi-state camera search. |
| **Racial/Ethnic - Officer Noted No PC or Not Wanted** | "NOT PC", "no probable cause", "not wanted…suspect" | Searches where the officer *wrote in the reason field* that there was no probable cause and the vehicle was not wanted - then ran the search anyway. The agencies flagged themselves. |
| **Racial/Ethnic - Ethnicity as Primary Descriptor** | nationality/ethnicity + crime-group noun: "romanian crew", "asian burglary", "somali gang", "haitian crew", "locating chinese…", and a generic race-word + "gang/crew/crime ring" pattern | Reasons where ethnicity is the *primary* search descriptor instead of a named suspect or a specific crime. This list is fuzzy by design and will need tuning per dataset - see the "Please Improve the Script" section. |
| **Racial/Ethnic - Roma / Traveller Targeting** | "gypsy" / "g\*psy" / "gypsies", "gyppo", "roma", "romani", "Irish/Roma traveller(s)", "traveler crew/gang/scam/community/family/camp", "pavee" | EFF found 80+ agencies running hundreds of searches with reasons like `"g*psy"`, `"G*PSY Scam."`, `"g*psy concrete vehicle"`, `"roma traveler"`, and `"roma crew burglaries"`, often with no crime named at all, plus about 400 more aimed at Irish Travellers ([EFF, Nov 2025](https://www.eff.org/deeplinks/2025/11/license-plate-surveillance-logs-reveal-racist-policing-against-romani-people)). EFF censors the slur with an asterisk, but the raw logs spell it out, so both forms match. Bare "traveler" is *not* matched (EFF excluded it too), and "Romanian" stays in the category above. "Roma St/Ave/…" and "Roma, TX" are excluded, but "Roma" can still be a person's name, so review hits. |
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
| **No-Purpose - Because / Just Because** | a reason that is **only** "because" or a variant: "Because", "BECAUSE.", "just because", "because i want to", "because+", "becasue"; "because I said so" / "because I felt like it" anywhere | EFF found at least 33 agencies that answered the mandatory "why?" with "because" - including a San Joaquin County deputy (34 searches as `"BECAUSE"` / `"becasue"`) and `"BECAUSE I SAID SO"` from a Missouri sheriff's office ([EFF, Dec 2026](https://www.eff.org/deeplinks/2026/12/why-did-cop-search-flock-alpr-data-because)). Most ALPR policies, and several state laws, require a real reason such as a crime type or case number. Matched only as the whole reason, so "stopped because of a warrant" is not caught. |
| **No-Purpose - Placeholder / Don't Know (TBD, idk, blah)** | a reason made up **only** of filler: "TBD", "idk", "N/A", "none", "unknown", "no idea", "pending", "blah", "whatever", a single character, or nothing but punctuation ("?", ".", "-"); "idk" and "leave me alone" anywhere | EFF's "Don't Know, Don't Care" findings: more than 6,300 searches by 30+ agencies logged as `"TBD"` (one Alabama department alone logged 1,954), `"idk"`, `"idk lol"`, `"blah"`, and `"robbery i don't remember the case number leave me alone"` ([EFF, Sept 2026](https://www.eff.org/deeplinks/2026/09/high-crime-lmao-how-cops-are-treating-mass-surveillance-joke)). Whole-reason matching means "burglary - case # TBD" is **not** flagged. A reason made only of asterisks is treated as redaction and skipped. |
| **No-Purpose - Keyboard Mashing / Gibberish** | rule-based, not a word list: 4 keys in a row on one keyboard row (asdf, hjkl, lkjh, nbvc…); 6+ consonants in a row; 6+ letter strings typed with only the right hand (e.g. "uiokjk", "loiuiou"); one key held down (5+ repeats); "investigata…" | EFF documented officers mashing keys to get past the reason field: `"asdfga"`, `";'lkjh"`, `"HJHJKLHLKHJK"`, `"nbvcxcvbn"`, `"gyghkkghghjkghjk"`, and one officer's run of `"Investigatafy"`, `"investigatafyfdlhji"`… The rules catch all 53 of EFF's published examples; against a 255,000-word English dictionary they trip only on about 20 obscure words (e.g. "latchstring"). "XXXX" redactions are ignored. Plates or vanity strings in the reason field can trip it - review. |
| **Unprofessional - Joke / Mocking (LOL, LMAO, Haha)** | "lol", "lmao", "lmfao", "rofl", "haha", "hehe", "lulz", laughing/shrugging emoji | EFF's "Surveillance as a Joke": searches logged as `"LOL"`, `"LMAO"`, `"Hehe"`, `"Haha"` - and one sheriff's office that typed `"LOL"` as the *case number*. |
| **Unprofessional - Insult / Profanity / Sexualized** | "dickhead", "shithead", profanity, "idiot", "moron", "sexy", "weird" (both spelled-out and asterisk-censored forms) | EFF's "Insults and Inappropriate Searches": `"d*ckhead"`, `"sh*thead"`, `"Sexy."`, `"WEIRD KID"`, `"driving around being weird"`, `"idiot."`, `"f*ck this new search engine."` A reason that quotes a suspect's threat can also land here - review before citing. |
| **Mission Creep - Non-Criminal Use** | "city planning", "traffic analysis", "traffic study", "parking study", "pedestrian count" | A criminal-investigation database used for municipal planning. Whatever you think of traffic studies, they are a different legal basis than criminal investigation, and using the system this way normalizes mass collection. |
| **Mission Creep - School Residency Verification** | "residency verification/investigation/check/fraud", "school residency", "enrollment verification", "proof of residency"; "RV" or "residency" only when it is the **entire** reason | A school police department (Buford City Schools, GA) ran 375+ searches - more than half its total - checking whether students really live in the district, often logged as just `"RV"` ([EFF, May 2026](https://www.eff.org/deeplinks/2026/05/more-license-plate-reader-mission-creep-school-residency-verification-background)). "Stolen RV" is a real crime, so bare "RV" is matched only as the whole reason; still review. |
| **Mission Creep - Employment / Background Check** | "employment" (whole reason), "pre-employment", "employee/employment background", "background check/inv" | EFF found agencies logging `"employment"`, `"employment background inv"`, `"pre employment background"`, `"Employee Background"` - hiring checks run across thousands of other agencies' cameras. "Background check" can also mean a weapons-permit check, which is likewise not a criminal investigation. "Employee theft" is not matched. |
| **Mission Creep - Noise Complaint** | "noise complaint/violation/ordinance", "loud music/exhaust/stereo/bass", "subwoofer", "music" (whole reason) | EFF found 26 agencies using the national network for noise complaints - house parties, loud exhausts, subwoofers - some logged as just `"music"`. |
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

The non-reason, joke/insult, Roma/Traveller, No Kings, and school/employment/noise mission-creep categories were added from the Electronic Frontier Foundation's nationwide audit-log investigations, which quote the verbatim reason strings these patterns are tested against: ["Why Did the Cop Search the Flock ALPR Data? 'Because.'"](https://www.eff.org/deeplinks/2026/12/why-did-cop-search-flock-alpr-data-because) (Dec 2026), ["The High Crime of 'LMAO'"](https://www.eff.org/deeplinks/2026/09/high-crime-lmao-how-cops-are-treating-mass-surveillance-joke) (Sept 2026), ["More License Plate Reader Mission Creep"](https://www.eff.org/deeplinks/2026/05/more-license-plate-reader-mission-creep-school-residency-verification-background) (May 2026), ["How Cops Are Using Flock Safety's ALPR Network to Surveil Protesters and Activists"](https://www.eff.org/deeplinks/2025/11/how-cops-are-using-flock-safetys-alpr-network-surveil-protesters-and-activists) (Nov 2025), and ["License Plate Surveillance Logs Reveal Racist Policing Against Romani People"](https://www.eff.org/deeplinks/2025/11/license-plate-surveillance-logs-reveal-racist-policing-against-romani-people) (Nov 2025).

You can request this same data from your own city. Flock audit logs are public records in most states - ask for the "Audit" and "Network Audit" CSV exports for your local police department, covering as long a date range as they'll give you.

## License

MIT - use it, fork it, improve it.
