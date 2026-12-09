# JAO-OSM Substation Matcher

This tool matches substations from the [JAO Static Grid Model](https://www.jao.eu/static-grid-model) with OpenStreetMap (OSM) substations and adds their coordinates and OSM ids to the JAO lines.

## Method

- Reads the `Lines` and `Tielines` sheets of the JAO Core Static Grid Model. The header row is found by its `NE_name` cell, so any release works, including the 6th release (September 2024) and v9 (March 2026).
- Fetches OSM `power=substation` ways and relations from the Overpass API and caches them in a CSV.
- Matches a JAO station to an OSM substation only when their station keys are equal. The key folds accents and case, and drops yard words (Umspannwerk, Poste électrique de, Stacja elektroenergetyczna, RTP, TS, ...), operator names, voltages ("Bergum 220", "220/110 kV") and French articles. JAO direction suffixes become words ("Wilster/W" = "Wilster West") and "St." becomes "Sankt". There is no substring matching, so "Ens" no longer matches "Saint-Orens".
- Keeps only candidates inside the country of the line's TSO, and with an OSM voltage tag that is empty or contains the JAO voltage (380 kV also accepts 400 kV, 220 kV also accepts 225 kV). The voltage always comes from the `Voltage_level(kV)` column, never from the station name.
- If several candidates remain, picks the one that keeps most of the station's JAO lines possible given the matched neighbours, then the one with a voltage tag. Candidates within 2 km of each other count as one site. A station that is still tied stays unmatched and is listed as `ambiguous`.
- Checks every line with both ends matched: a line of length L cannot join two substations more than 1.2 L + 5 km apart. Lines that fail are written to `impossible_lines.csv`. A tie line uses the summed length of both TSO segments.

![Plausible and impossible lines per country, original matcher vs keyed matching](docs/matching_comparison_v9.png)

## Required input

Download the Core Static Grid Model workbook (xlsx) from [JAO](https://www.jao.eu/static-grid-model) yourself. The file is not part of this repository.

## Usage

```bash
python JAO_OSM_substations_matcher.py --jao "20240916_Core Static Grid Model_for publication.xlsx"
```

| Option | Default | Meaning |
|---|---|---|
| `--jao` | `20240916_Core Static Grid Model_for publication.xlsx` | JAO workbook |
| `--osm-csv` | `osm_europe_substations.csv` | OSM cache; fetched from Overpass when missing |
| `--refresh` | off | Fetch the OSM substations again |
| `--out` | `.` | Output directory |

## Outputs

- `jao_lines_with_coords.csv`: all JAO lines and tie lines with latitude, longitude, OSM type and OSM id for both ends.
- `matched_substations_osm.csv`: matched JAO stations with the OSM name, type, id, voltage tag, coordinates and how the match was made (`unique`, `same_site`, `line_lengths`, `voltage_tag`).
- `unmatched_substations.csv`: JAO stations without a match, with the reason (`no_candidate` or `ambiguous`) and the candidates of ambiguous stations.
- `impossible_lines.csv`: lines whose matched ends lie further apart than 1.2 x JAO length + 5 km. Most remaining entries are lines whose JAO length covers only a section of the route.
- `overpass_matched_substations.txt`: an Overpass Turbo query that shows the matched substations.

Paste `overpass_matched_substations.txt` into [Overpass Turbo](https://overpass-turbo.eu/) to see the results on the map.

## Requirements

- Python 3.9+
- pandas
- numpy
- requests
- openpyxl
