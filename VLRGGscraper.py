import sys
import re
import csv
import time
from datetime import datetime
from pathlib import Path

try:
    from curl_cffi import requests as c_requests
    from bs4 import BeautifulSoup
except ImportError:
    print("Missing dependencies! Please run: pip install curl_cffi beautifulsoup4 openpyxl")
    sys.exit(1)

try:
    import openpyxl

    HAS_EXCEL = True
except ImportError:
    HAS_EXCEL = False

CSV_COLUMNS = [
    "match_id", "event", "map_name", "team", "player",
    "rating", "acs", "kills", "deaths", "assists", "kd_diff",
    "kast", "adr", "hs_pct", "fk", "fd", "agents", "match_url"
]


def get_match_id(url):
    m = re.search(r"vlr\.gg/(\d+)/", url)
    return m.group(1) if m else "unknown"


def get_cell_val(row, data_col):
    """Helper to find the value inside specific data-col cells."""
    cell = row.find("div", attrs={"data-col": data_col})
    if cell:
        # Prioritize the 'both' side (All Maps)
        val_span = cell.find("span", class_="mod-both")
        if val_span:
            return val_span.get_text(strip=True)
        return cell.get_text(strip=True)
    return "0"


def parse_div_row(row, team_name):
    """Parses a row structured with ovw-cell divs."""
    # 1. Player Name
    player_name_div = row.find("div", class_="ovw-player-name")
    if not player_name_div:
        return None
    player_name = player_name_div.get_text(strip=True)

    # 2. Agents
    agent_imgs = row.find_all("img")
    agents = ", ".join([img.get("title", img.get("alt", "")) for img in agent_imgs if img.get("title")])

    # 3. KDA (Special handling because they are grouped)
    kda_cell = row.find("span", class_="mod-kda")
    kills, deaths, assists = "0", "0", "0"
    if kda_cell:
        k_span = kda_cell.find("span", attrs={"data-col": "kills"})
        d_span = kda_cell.find("span", attrs={"data-col": "deaths"})
        a_span = kda_cell.find("span", attrs={"data-col": "assists"})

        if k_span: kills = k_span.find("span", class_="mod-both").get_text(strip=True) if k_span.find("span",
                                                                                                      class_="mod-both") else "0"
        if d_span: deaths = d_span.find("span", class_="mod-both").get_text(strip=True) if d_span.find("span",
                                                                                                       class_="mod-both") else "0"
        if a_span: assists = a_span.find("span", class_="mod-both").get_text(strip=True) if a_span.find("span",
                                                                                                        class_="mod-both") else "0"

    try:
        return {
            "player": player_name,
            "team": team_name,
            "agents": agents,
            "rating": get_cell_val(row, "rating2"),
            "acs": get_cell_val(row, "acs"),
            "kills": kills,
            "deaths": deaths,
            "assists": assists,
            "kd_diff": get_cell_val(row, "kd-diff"),
            "kast": get_cell_val(row, "kast").replace("%", ""),
            "adr": get_cell_val(row, "adr"),
            "hs_pct": get_cell_val(row, "hsp").replace("%", ""),
            "fk": get_cell_val(row, "fb"),
            "fd": get_cell_val(row, "fd")
        }
    except Exception:
        return None


def scrape_match_page(url):
    try:
        # Force Overview/All Maps
        target_url = url.split('?')[0] + "?game=all"
        resp = c_requests.get(target_url, impersonate="chrome", timeout=20)
        if resp.status_code != 200: return []

        soup = BeautifulSoup(resp.text, "html.parser")

        # Meta info
        event_el = soup.find("a", class_="match-header-event")
        event = re.sub(r'\s+', ' ', event_el.get_text(strip=True)) if event_el else ""

        # Identify Team Names (from the top header)
        team_divs = soup.find_all("div", class_="team-name")
        team_names = [t.get_text(strip=True) for t in team_divs]
        # De-duplicate names (VLR repeats them in round history)
        final_team_names = []
        for tn in team_names:
            if tn not in final_team_names: final_team_names.append(tn)

        # Target the 'all' game container
        container = soup.find("div", attrs={"data-game-id": "all"})
        if not container:
            container = soup.find("div", class_="vm-stats-game")

        if not container: return []

        data_rows = []
        # Find all 'ovw-table' inside the container
        tables = container.find_all("div", class_="ovw-table")

        for i, table in enumerate(tables):
            # The HTML has one table per team
            current_team = final_team_names[i] if i < len(final_team_names) else "Team"

            rows = table.find_all("div", class_="ovw-row")
            for row in rows:
                # Skip header row
                if "mod-head" in row.get("class", []):
                    continue

                stats = parse_div_row(row, current_team)
                if stats:
                    stats.update({
                        "match_id": get_match_id(url),
                        "event": event,
                        "map_name": "Overview",
                        "match_url": url
                    })
                    data_rows.append(stats)

        return data_rows
    except Exception as e:
        print(f"      [!] Error: {e}")
        return []


def main():
    print("=== VLR.GG DIV-STRUCTURE SCRAPER ===")
    stats_url = input("\n1. Paste URL: ").strip()

    final_dir = Path.home() / "Documents" / "VLR_Scraped_Stats"
    final_dir.mkdir(parents=True, exist_ok=True)

    match_links = []

    # 1. Collect Match Links
    if "/vs/" in stats_url:
        match_links.append(stats_url)
    else:
        print("[Phase 1] Scanning for match links...")
        try:
            resp = c_requests.get(stats_url, impersonate="chrome")
            soup = BeautifulSoup(resp.text, "html.parser")
            for a in soup.find_all("a", href=True):
                href = a['href']
                if re.search(r"^/\d+/", href):  # Validates start with ID
                    full = "https://www.vlr.gg" + href
                    if full not in match_links and "/player/" not in href and "/team/" not in href:
                        match_links.append(full)
        except Exception as e:
            print(f"Error: {e}")
            return

    if not match_links:
        print("[!] No matches found.")
        return

    print(f"Found {len(match_links)} matches. Starting extraction...")

    # 2. Extract Data
    all_data = []
    for i, link in enumerate(match_links, 1):
        print(f"[{i}/{len(match_links)}] Scraping: {link}")
        res = scrape_match_page(link)
        if res:
            all_data.extend(res)
            print(f"      -> Success: {len(res)} players found.")
        time.sleep(1)

    if not all_data:
        print("\n[!] No data extracted. Layout might be different.")
        return

    # 3. Save
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    path = final_dir / f"VLR_Export_{timestamp}"

    if HAS_EXCEL:
        path = path.with_suffix(".xlsx")
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(CSV_COLUMNS)
        for d in all_data:
            ws.append([d.get(c, "") for c in CSV_COLUMNS])
        wb.save(path)
    else:
        path = path.with_suffix(".csv")
        with open(path, 'w', newline='', encoding='utf-8') as f:
            writer = csv.DictWriter(f, fieldnames=CSV_COLUMNS)
            writer.writeheader()
            writer.writerows(all_data)

    print(f"\n>> DONE! Saved {len(all_data)} rows to:\n{path}")
    input("\nPress Enter to close...")


if __name__ == "__main__":
    main()
