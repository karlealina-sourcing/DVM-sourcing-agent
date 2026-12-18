---
name: vet-roster-scraper
description: Find veterinarians and other staff (technicians, practice managers, receptionists, assistants) on veterinary hospital websites and build a contact roster spreadsheet with Name, Position, Location, Hospital Name, Email, Phone and Source URL. Bundles a table of ~3,500 vet hospital sites (NVA, VetCor, Southern & Mission, PetVet Care, Alliance, Amerivet, AVG, Ethos, Banfield, MedVet and more) plus a crawler. Use this whenever the user wants to find, source, list, scrape or recruit veterinarians, vet techs, or hospital staff, build a vet/candidate/lead list, search vet hospital "meet our team" pages, or narrow that search by state, city, hospital, parent company, or job title, even if they don't say "scrape" or mention a spreadsheet.
compatibility: Needs Python 3 with httpx, beautifulsoup4, lxml, openpyxl, and outbound internet access to arbitrary websites (available in Claude Code / Cowork or on the user's own machine; the claude.ai sandbox blocks most sites). Optional ANTHROPIC_API_KEY for the --llm page-reading fallback.
---

# Vet Roster Scraper

Rebuilds the user's old Google Custom Search Engine ("Veterinary Sites Search Engine") as a crawler. It visits veterinary hospital websites, finds the team/staff pages, extracts people, and writes a roster spreadsheet.

## What's bundled

- `scripts/vet_scraper.py` — the crawler (async, resumable, respects robots.txt, 1 second politeness delay per site).
- `assets/sites.csv` — 3,534 seed sites exported from the user's CSE. Columns: `group` (parent company), `domain`, `seed_url`, `kind` (`site` = whole site, `page` = a known team page), `original_pattern`. Largest groups: NVA 757, VetCor 736, Southern & Mission 619, PetVet Care 393, Alliance Animal Health 188, Amerivet 168.

## Output

`roster.xlsx` and `roster.csv` with these columns, in this order:
Name, Position, Location, Hospital Name, Email Address, Phone Number, Source URL, Contact Type.

`Contact Type` exists because most clinics publish only a general email/phone. It says whether the email/phone is personal ("Individual"), partly personal ("Mixed"), or the hospital's general contact ("Hospital general"). Keep that column so the user doesn't mistake a front-desk line for a direct line.

The workbook also has a "Filters used" sheet and a "Crawl issues" sheet (sites that failed to load).

## Workflow

### 1. Turn the user's request into filters

You are the prompt parser: read what the user asked for and map it to flags. Don't pass the raw sentence to `--prompt` when you can set flags yourself, because `--prompt` needs an API key and flags don't.

| User says | Flag |
|---|---|
| a state ("in Texas", "OH and MI") | `--state TX` / `--state OH,MI` |
| a city ("around Tucson") | `--city Tucson` (combine with `--state`) |
| a hospital or clinic name ("All Pets", "Banfield") | `--hospital "all pets"` (fragment match on name or domain) |
| a parent company ("NVA", "VetCor") | `--group NVA` — use the exact labels from the table above |
| "vets", "doctors", "DVMs" | `--position veterinarian` (this is the default) |
| "techs", "nurses" | `--position technician` |
| "managers" / "front desk" / "assistants" | `--position manager` / `receptionist` / `assistant` |
| a specific title ("associate", "surgeon", "medical director") | `--title associate` |
| "don't include personal emails/phones", privacy mode | `--hospital-contact-only` |

Positions can be comma-combined (`--position veterinarian,technician`). If the user gave no filters, confirm that they really want the full 3,500-site crawl before starting it, because it takes a long time and hits thousands of websites. Suggest narrowing by parent company or state first.

### 2. Check that the environment can reach the web

```bash
pip install httpx beautifulsoup4 lxml openpyxl --break-system-packages -q
python3 -c "import httpx; print(httpx.get('https://www.banfield.com', timeout=15, follow_redirects=True).status_code)"
```

If this fails with a proxy or network error, the environment can't crawl arbitrary hospital sites (the claude.ai sandbox restricts outbound access). Don't keep retrying. Tell the user plainly, then either:
- give them the exact command to run on their own machine (copy `scripts/vet_scraper.py` and `assets/sites.csv`, `pip install httpx beautifulsoup4 lxml openpyxl`, then run the command you built from their filters), or
- for a handful of specific hospitals, use `web_fetch` / `web_search` on their staff pages and compile a small table by hand in the same columns.

### 3. Run a small test first

Work in a dedicated output folder so the resume file and results stay together:

```bash
mkdir -p /mnt/user-data/outputs/vet_roster && cd /mnt/user-data/outputs/vet_roster
python3 /path/to/skill/scripts/vet_scraper.py --group VetCor --state OH --limit 20
```

Look at the first rows of `roster.csv` and the "Crawl issues" sheet before scaling up. If names, titles or locations look wrong, adjust and re-test rather than running the whole crawl and cleaning up afterwards.

### 4. Run the full crawl

The crawler saves progress after every site (`crawl_state.jsonl`) and skips finished sites on re-run, so it is safe to interrupt. A single bash call is cut off after 300 seconds, so in environments with that limit run it in slices: use `timeout 280 python3 ... ` and re-run the same command until it reports nothing left to crawl. Where long-running commands are allowed, run it once in the foreground.

Useful options: `--concurrency 20` (parallel sites), `--delay 1.0` (seconds between hits to the same site; don't lower it much, these are small businesses), `--max-pages 5` (team pages per site).

Changing filters between runs is fine: results already crawled are reused, and the roster files always reflect the current filters.

### 5. Review and deliver

- Report counts: people found, sites crawled, sites with problems, sites skipped for unknown location (only relevant when a location filter is on).
- Spot-check 5–10 rows against their source URLs, and say how reliable the extraction looks.
- Many sites will come back "no_staff_found" because their team page is rendered by JavaScript or uses an unusual layout. If that's a large share and `ANTHROPIC_API_KEY` is set, re-run with `--llm` (an AI page-reading fallback for pages the pattern parser misses). Otherwise report the gap honestly rather than implying the roster is complete.
- Present `roster.xlsx` to the user.

## Things to be straight with the user about

- The roster is only as complete as what hospitals publish. Individual emails are rare; the script falls back to the hospital's general email/phone and labels it as such.
- Location is read from each site's address, so sites where no address can be found are left out of location-filtered results (the run summary says how many).
- The crawler respects robots.txt by default. Don't pass `--ignore-robots` for real runs; it exists only for testing against local servers.
- The contact data is business-published information, but the user is responsible for how they use it (for example, recruiting outreach rules such as CAN-SPAM).
- LinkedIn is in the table but is skipped, since it blocks crawlers.

## Extending

To add or remove sites, edit `assets/sites.csv` (keep the same columns). `kind=site` rows get team pages auto-discovered from the homepage; `kind=page` rows are treated as the team page itself. To support a new parent company, give its rows a new `group` label.
