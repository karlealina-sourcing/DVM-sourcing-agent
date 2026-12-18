# Vet Roster Scraper

Find veterinarians (and technicians, managers, receptionists, assistants) on veterinary hospital websites and export a clean roster spreadsheet. It started as a Google Custom Search Engine over ~3,500 hospital sites and is now a crawler you run yourself, free and open source.

**Output columns:** Name · Position · Location · Hospital Name · Email Address · Phone Number · Source URL · Contact Type

`Contact Type` says whether the email/phone belongs to the person (`Individual`, `Mixed`) or is the hospital's general contact (`Hospital general`). Most clinics only publish a general contact, so expect lots of the latter.

> Read [docs/RESPONSIBLE_USE.md](docs/RESPONSIBLE_USE.md) before running a large crawl.

## Quick start

```bash
git clone <https://github.com/karlealina-sourcing/DVM-sourcing-agent> && cd vet-roster-scraper
python3 -m venv .venv && source .venv/bin/activate     # optional
pip install -r requirements.txt

python vet_scraper.py --group VetCor --state OH --limit 20     # small test first
python vet_scraper.py --state TX --position veterinarian        # real run
```

Results land in `roster.xlsx` and `roster.csv` in the folder you run it from. The crawl is **resumable**: stop it any time and run the same command again, finished sites are skipped.

## Filtering

| Want | Flag |
|---|---|
| State(s) / city | `--state OH,MI` · `--city Tucson` |
| Hospital name fragment | `--hospital "all pets"` |
| Parent company | `--group NVA` (see `data/sites.csv` for labels: NVA, VetCor, Southern & Mission Vet Partners, PetVet Care, Alliance Animal Health, Amerivet, AVG, Ethos, …) |
| Position | `--position veterinarian,technician,assistant,receptionist,manager,other` (default: veterinarian) |
| Required words in the job title | `--title associate,surgeon` |
| Only hospital-level contact info | `--hospital-contact-only` |

Plain-English filtering also works if you set an Anthropic API key:

```bash
export ANTHROPIC_API_KEY=...
python vet_scraper.py --prompt "associate vets or surgeons at NVA hospitals in Florida"
```

`--llm` adds an AI page-reading fallback for team pages the pattern parser can't read (needs the same key; you pay your own usage).

Other options: `--concurrency 20`, `--delay 1.0`, `--max-pages 5`, `--sites path/to/your.csv`.

## How it works

1. Reads `data/sites.csv` (group, domain, seed URL, and whether the row is a whole site or a known team page).
2. Opens each homepage, reads the hospital name and address (for the location), and follows links that look like team/staff/doctor pages.
3. Extracts people from structured data and from "Name, DVM" / "Dr. Name" patterns, attaches the role, and picks up `mailto:`/`tel:` links in the same profile card.
4. Applies your filters and writes the spreadsheet.

## Limitations

- Team pages built entirely with JavaScript show nothing to a plain fetch (use `--llm` or add a headless-browser step).
- Individual emails are rare; the output falls back to the hospital's general contact and labels it.
- Location comes from each site's address; sites without a findable address are dropped when you filter by location.
- Extraction is heuristic. Always spot-check against the Source URL.
- `data/sites.csv` is a snapshot: some sites will have moved, closed, or changed owners.

## Use it inside Claude

`claude-skill/vet-roster-scraper/` is the same tool packaged as a Claude skill, so you can just ask Claude "find associate vets in Ohio at VetCor hospitals." Add it from the Plugins page with **Add → Upload plugin** (zip that folder). Claude's sandbox may block most websites, so run it in an environment with open internet access (Claude Code, or your own machine).

## Development

```bash
pip install -r requirements-dev.txt
python -m pytest
```

Contributions that add sites, improve extraction for common website builders, or add a headless-browser fallback are welcome.

## License

MIT, see [LICENSE](LICENSE).
