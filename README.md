# College contact recovery

Windows PowerShell, Python 3.9+. Recovery candidates are saved in the existing `India colleges state-wise.xlsx` master workbook, matched by AISHE code, and tracked in `recovery/recovery.sqlite3`. Before changing the master, the recovery workflow saves a copy in `backup`. Data collected by this add-on are **candidates for institutional contacts**, not independently verified current contacts.

## Install / start (free, offline)

1. Extract the ZIP into `D:\College contacts` (the script should be next to the existing Excel workbooks).
2. Close the master workbook in Excel before running recovery or collection updates.
3. Run:

```powershell
cd "D:\College contacts"
python -m pip install -r recovery_requirements.txt
python recover_contacts.py
```

The master workbook is updated in place. If your master has a different filename, pass it with `--india`. The optional `--combined` workbook is read only as an offline candidate source:

```powershell
python recover_contacts.py --india "India colleges state-wise.xlsx" --combined "All colleges with contacts.xlsx"
```

The offline pass matches the original missing-contact rows to the combined workbook and other sheets using AISHE codes. It keeps likely official role-based inboxes and explicitly institutional office/admissions contact numbers. It skips unrelated/unlabelled contacts, personal-name labels, and fax/WhatsApp-labelled phones. Review all candidates before treating them as current or accurate.

## Import official university/government directories (free)

Download published directory tables through permitted routes. Prepare CSVs using `directory_template.csv`. Use official institutional contact fields and an actual source URL for each row. Do not include personal contact details. Match AISHE codes only after confirming college, district and state.

```powershell
python recover_contacts.py --directories "university_directory.csv" --directories "state_directory.csv"
```

Optional: populate `source_urls_template.csv` with the AISHE code and reviewed public official college or individual institutional record URL. This mode fetches public HTML/PDF without a search API.

```powershell
python recover_contacts.py --online --source-urls "source_urls_template.csv" --limit 100
```

By design the directory CSV or reviewed URLs must be provided; the script does not ship a pre-populated national directory list. It also checks eligible official-domain URLs from the original file, excluding known dead, spam, or restricted ones. Public pages must be crawlable under robots.txt; TLS verification is not disabled. Individual PDF sources are inspected for text only; scanned PDFs need a separate manual OCR step. The crawler is conservative and may miss sites on other domains; reviewed URLs can be added explicitly. Check that extracted contacts belong to the college, not its parent university or another campus.

## Optional web search discovery (API usage may incur charges)

Use only if you already have authorized Brave Search API access and have checked its usage limits, cost, and storage terms. No key is needed for the offline or directory stages. No search requests are made unless explicitly enabled. The key stays in your environment, not in the output files. The script searches by college name, district and state, requests up to 5 results per query and inspects up to 3 official-domain sources. Results from other domains are not automatically crawled. It does not scrape search-engine result pages.

```powershell
$env:BRAVE_SEARCH_API_KEY = Read-Host "Enter your existing Brave API key"
python recover_contacts.py --online --search --limit 100 --max-searches 100
Remove-Item Env:BRAVE_SEARCH_API_KEY
```

One search request maximum per processed college, with an explicit per-run budget. The actual number may be lower. Run a small pilot and inspect contact quality before increasing limits. API errors stop that stage rather than repeatedly submitting requests. Official provider documentation: https://api-dashboard.search.brave.com/documentation/services/web-search

## Resume / retry

Run the same command to resume. SQLite saves results and completed online attempts by AISHE code and stage; repeat attempts are skipped by default. The master is updated after the offline pass, after each 20 online colleges, and at the end. Run with `--retry` only when you deliberately want to reconsider attempted entries. To stop cleanly, create `recovery\STOP` (the program finishes an active fetch); delete that file before continuing. Use a new `--out` directory if the inputs or scope change significantly. Do not run two instances against one SQLite database.

## Output

- `India colleges state-wise.xlsx`, `All colleges` sheet: candidate phones/emails, status, and source pages are appended without replacing existing cell contents. Candidate cells are labelled unverified and include their source, stage, and review note.
- `recovery/recovery.sqlite3`: resumable state.

The five legacy recovery CSV exports are removed only after the master workbook has been saved and reopened successfully. The collection updater also overlays the SQLite candidates and preserves existing contact, result, and page text when rebuilding the workbook. Review all candidates before treating them as current or accurate.

## Tests / observed offline pilot

```powershell
python -m unittest -v test_recover_contacts
```

Seven tests cover candidate filtering, matching, duplicate prevention, SQLite resume, mocked HTML extraction, restricted original hosts, robots.txt failure, and directory import. The supplied India and combined workbooks were tested offline. From 30,195 missing records, 526 unique AISHE codes already had entries in the combined file (the other two tabs' 6 overlaps were also in the combined file). The institutional-role and office-contact filter retained candidate contacts for 260 colleges: 105 both; 74 email only; 81 phone only. These are existing workbook matches, not fresh internet discoveries. The sample output contains those filtered candidates. The online code path has mocked tests only; actual public data recovery depends on accessible sources, API credentials when using search, and source quality. Continue recovery from the project folder with `python recover_contacts.py`; add `--online` or the directory/source options as needed. The SQLite database is reused rather than recreated.
