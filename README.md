# VLR.GG Stats Scraper

A Python scraper that pulls player match statistics from [vlr.gg](https://www.vlr.gg), the leading stats/news site for competitive VALORANT, and exports them to a clean `.xlsx` (or `.csv`) file.

> **Updated July 20, 2026** — reworked to match VLR.GG's current div-based match page structure (the site no longer uses classic HTML `<table>` layouts for the overview stats, so the scraper now parses `ovw-row` / `ovw-cell` divs directly).

## Features

- Accepts either a single match URL (`.../vs/...`) or an event/stats page and will auto-discover all match links on it
- Scrapes the "All Maps" overview tab for every match (forces `?game=all`)
- Extracts per-player stats: Rating, ACS, K/D/A, KD Diff, KAST, ADR, HS%, First Kills, First Deaths, and agents played
- Handles VLR's grouped KDA markup and "mod-both" (all-maps) stat spans
- Uses `curl_cffi` with Chrome impersonation to avoid basic bot blocking
- Exports to Excel (`.xlsx`) if `openpyxl` is installed, otherwise falls back to `.csv`
- 1-second delay between match requests to stay polite to the server

## Requirements

- Python 3.8+
- Dependencies:
  ```bash
  pip install curl_cffi beautifulsoup4 openpyxl
  ```
  (`openpyxl` is optional — omit it and the script will export CSV instead of XLSX)

## Usage

Run the script:

```bash
python vlr_scraper.py
```

You'll be prompted to paste a URL. Two input types are supported:

1. **A single match URL**, e.g.
   ```
   https://www.vlr.gg/123456/team-a-vs-team-b-event-name
   ```
2. **An event or stats listing page**, e.g.
   ```
   https://www.vlr.gg/event/matches/2000/some-event/?series_id=...
   ```
   The scraper will crawl the page for all match links and scrape each one.

Output is saved to:

```
~/Documents/VLR_Scraped_Stats/VLR_Export_<timestamp>.xlsx
```

(or `.csv` if `openpyxl` isn't installed)

## Output Columns

| Column | Description |
|---|---|
| `match_id` | VLR match ID extracted from the URL |
| `event` | Event/tournament name |
| `map_name` | Currently always "Overview" (all-maps aggregate) |
| `team` | Player's team name |
| `player` | Player name/handle |
| `rating` | VLR Rating 2.0 |
| `acs` | Average Combat Score |
| `kills` / `deaths` / `assists` | Raw KDA counts |
| `kd_diff` | Kill/Death differential |
| `kast` | KAST % (survived, assisted, killed, or traded) |
| `adr` | Average Damage per Round |
| `hs_pct` | Headshot % |
| `fk` / `fd` | First Kills / First Deaths |
| `agents` | Agent(s) played, comma-separated |
| `match_url` | Source match URL |

## Notes & Disclaimer

- This tool scrapes publicly viewable pages on vlr.gg. Site structure changes periodically, which may break parsing — check for updates if extraction returns 0 rows.
- Be respectful of VLR.GG's servers: avoid running large batch scrapes in tight loops or removing the built-in request delay.
- Not affiliated with or endorsed by VLR.GG. For personal/research use only — review VLR.GG's terms of service before large-scale or commercial use.

## Troubleshooting

- **"Missing dependencies!" error** — install the required packages listed above.
- **0 matches found on an event page** — VLR may have changed its link structure; open an issue with the URL you tried.
- **0 players found on a match page** — the match may not have completed, or VLR's overview markup changed since this update; open an issue with the match URL.
