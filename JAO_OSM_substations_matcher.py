"""Match the substations of the JAO Core Static Grid Model to OpenStreetMap substations.

Usage:
    python JAO_OSM_substations_matcher.py --jao "<JAO workbook>.xlsx" [--osm-csv FILE] [--refresh] [--out DIR]

A JAO station name and an OSM substation name match when their station keys are equal
(see station_key). Candidates must lie in the country of the JAO TSO and carry a compatible
voltage tag. When several remain, the JAO line lengths pick the one that keeps the lines possible,
then an explicit voltage tag; a tie between distant sites leaves the station unmatched.
"""
import argparse
import os
import re
import unicodedata

import numpy as np
import pandas as pd
import requests

# A JAO line of length L cannot join two substations more than DETOUR_FACTOR * L + DETOUR_SLACK_KM apart.
DETOUR_FACTOR = 1.2
DETOUR_SLACK_KM = 5.0
# Candidates closer than this are one site (a yard mapped twice, a way and a relation).
SAME_SITE_KM = 2.0
RESOLVE_ROUNDS = 3
SIDES = ("Substation_1", "Substation_2")

OVERPASS_URL = "https://overpass-api.de/api/interpreter"
USER_AGENT = "jao-osm-matcher/1.0"

TSO_COUNTRY = {
    "50HERTZ": "DE", "AMPRION GMBH": "DE", "TENNETGMBH": "DE", "TRANSNETBW": "DE", "TENNET NL": "NL",
    "ELIA": "BE", "RTE": "FR", "CREOS": "LU", "APG": "AT", "CEPS": "CZ", "ELES": "SI", "HOPS": "HR",
    "MAVIR": "HU", "PSE": "PL", "SEPS": "SK", "TEL": "RO",
}
# (lat_min, lat_max, lon_min, lon_max), generous so that a station near a border stays in.
COUNTRY_BOX = {
    "DE": (47.2, 55.1, 5.8, 15.1), "NL": (50.7, 53.6, 3.3, 7.3), "BE": (49.4, 51.6, 2.5, 6.5),
    "FR": (42.3, 51.2, -5.0, 8.3), "LU": (49.4, 50.2, 5.7, 6.6), "AT": (46.3, 49.1, 9.5, 17.2),
    "CZ": (48.5, 51.1, 12.0, 18.9), "SI": (45.4, 46.9, 13.3, 16.6), "HR": (42.3, 46.6, 13.4, 19.5),
    "HU": (45.7, 48.6, 16.1, 22.9), "PL": (49.0, 54.9, 14.1, 24.2), "SK": (47.7, 49.6, 16.8, 22.6),
    "RO": (43.6, 48.3, 20.2, 29.7),
}
# Overpass box (south, west, north, east): the union of the country boxes.
OSM_BBOX = (min(b[0] for b in COUNTRY_BOX.values()), min(b[2] for b in COUNTRY_BOX.values()),
            max(b[1] for b in COUNTRY_BOX.values()), max(b[3] for b in COUNTRY_BOX.values()))
# OSM voltage tags (V) that also mean a JAO voltage level (kV): the French 400 kV and 225 kV grids.
VOLTAGE_ALIASES = {380: {"400000"}, 220: {"225000"}}

# Words that name the kind of yard, never the station, in the Core languages (accent-folded).
YARD_WORDS = frozenset({
    "umspannwerk", "umspannanlage", "uw", "schaltwerk", "schaltanlage", "unterwerk", "station", "substation",
    "kabelubergabestation", "kabeluebergabestation", "stromrichterstation", "konverterstation",
    "onderstation", "hoogspanningsstation", "schakelstation", "transformatorstation",
    "poste", "electrique", "sous-station", "rtp", "ts", "tr", "alallomas", "stacja", "elektroenergetyczna",
    "rozvodna", "transformovna", "trafostanica", "statia", "electrica", "se", "gpz",
})
# Operators name no station: dropped when in brackets or when the name is nothing else.
OPERATOR_WORDS = frozenset({
    "tennet", "tso", "gmbh", "amprion", "transnetbw", "50hertz", "50", "hertz", "rwe", "elia", "rte", "db",
    "energie", "apg", "ceps", "pse", "mavir", "seps", "eles", "hops", "creos", "transelectrica",
})
FRENCH_ARTICLE = re.compile(r"^(de|du|des)$|^d['’]")  # "Poste électrique de Lonny", "d'Avelin"
# Name no station when they lead the name: "Elia Lillo", "ESt Levice" (SK), "TS HE Senj" (HR, hydro plant).
LEADING_WORDS = YARD_WORDS | OPERATOR_WORDS | {"est", "he", "te", "pve", "rp"}
ARTICLES = frozenset({"la", "le", "les"})  # dropped first and in brackets: "BOISSE (LA)" = "de la Boisse"
DIRECTION = {"n": "nord", "s": "sued", "w": "west", "o": "ost"}  # JAO "Wilster/W", "Dresden/S"
LETTERS = str.maketrans({"ø": "o", "æ": "ae", "ł": "l", "đ": "d", "ð": "d", "þ": "th", "œ": "oe", "ı": "i"})
LETTER_PAIRS = (("ae", "a"), ("oe", "o"), ("ue", "u"), ("aa", "a"))  # Kruemmel = Krümmel = Krummel


def is_noise(words):
    return bool(words) and all(w in YARD_WORDS | OPERATOR_WORDS | ARTICLES for w in words)


def station_key(name):
    """One key for every spelling of a station name; '' when no word names a station."""
    if not isinstance(name, str):
        return ""
    s = unicodedata.normalize("NFKD", name.casefold().translate(LETTERS))
    s = "".join(c for c in s if not unicodedata.combining(c))
    s = re.sub(r"\d+(\s*/\s*\d+)*\s*kv\b|[\"„“”«»]", " ", s)  # "220/110/20kV", "220 kV", quotes
    s = re.sub(r"\(([^)]*)\)", lambda m: " " if is_noise(m.group(1).split()) else f" {m.group(1)} ", s)
    words = s.split()
    if is_noise(words):
        return ""
    lead = next((i for i, w in enumerate(words) if w not in LEADING_WORDS), 0)
    if lead and words[lead - 1] in YARD_WORDS:  # not after "Rte" (route) in "Rte de Niort"
        words[lead] = FRENCH_ARTICLE.sub("", words[lead])
    words = [w for w in words[lead:] if w and w not in YARD_WORDS]
    if words:  # leading French article: "La Boisse", "l'Arbresle"
        words[0] = re.sub(r"^(la|le|les)$|^l['’]", "", words[0])
    s = " ".join(w for w in words if w)
    s = re.sub(r"\s*\d+$", "", s)  # trailing voltage or circuit number: "Bergum 220"
    s = re.sub(r"/([nswo])$", lambda m: " " + DIRECTION[m.group(1)], s)
    s = re.sub(r"\b(st|saint|sankt)\b\.?", "sankt", s)  # "St. Peter" = "Sankt Peter", "ST-JULIEN"
    s = re.sub(r"\b(ste|sainte)\b\.?", "sainte", s)
    s = re.sub(r"[^a-z0-9]", "", s)
    for pair, letter in LETTER_PAIRS:
        s = s.replace(pair, letter)
    return s if re.search("[a-z]", s) else ""


def haversine_km(lat1, lon1, lat2, lon2):
    lat1, lon1, lat2, lon2 = map(np.radians, (lat1, lon1, lat2, lon2))
    a = np.sin((lat2 - lat1) / 2) ** 2 + np.cos(lat1) * np.cos(lat2) * np.sin((lon2 - lon1) / 2) ** 2
    return 2 * 6371.0 * np.arcsin(np.sqrt(a))


# ---------------------- Data loading ----------------------

def load_jao(path):
    """Lines and Tielines of a JAO Core Static Grid Model workbook, located by header, any release.

    line_length_km is the length of the whole line: a tie line is listed once per TSO with the length
    of its own segment, so the segments sharing an EIC code are summed; a tie line with one TSO only
    (partner outside the Core) has no known length.
    """
    frames = []
    for sheet in ("Lines", "Tielines"):
        raw = pd.read_excel(path, sheet_name=sheet, header=None, usecols=[0])
        header_row = int(raw.index[raw[0].astype(str).str.strip().eq("NE_name")][0])
        df = pd.read_excel(path, sheet_name=sheet, header=header_row).dropna(subset=["NE_name"])
        df = df.rename(columns={"Full_name": "Substation_1", "Full_name.1": "Substation_2"})
        for side in SIDES:
            df[side] = df[side].where(df[side].isna(), df[side].astype(str).str.strip())
        df["voltage_kv"] = pd.to_numeric(df[next(c for c in df if str(c).startswith("Voltage_level"))], errors="coerce")
        df["line_length_km"] = pd.to_numeric(df[next(c for c in df if str(c).startswith("Length"))], errors="coerce")
        df.insert(0, "Sheet", sheet)
        frames.append(df)
    jao = pd.concat(frames, ignore_index=True)
    jao["country"] = jao["TSO"].astype(str).str.strip().str.upper().map(TSO_COUNTRY).fillna("")
    tie = jao["Sheet"].eq("Tielines")
    segments = jao[tie].groupby(["EIC_Code", "TSO"])["line_length_km"].max().groupby("EIC_Code")
    jao.loc[tie, "line_length_km"] = jao.loc[tie, "EIC_Code"].map(segments.sum().where(segments.size() > 1))
    print(f"JAO: {len(jao)} lines ({', '.join(f'{s} {n}' for s, n in jao['Sheet'].value_counts().items())})")
    return jao


def jao_stations(jao):
    """Give every line end a station id (columns station_1, station_2); one row per station.

    A tie line end lies in the country of either TSO of the tie, the two ends in different countries;
    a name that ends internal lines (sheet Lines) of one of those countries lies there. The id is the
    JAO name, with the country added when the name ends internal lines in two countries ("St. Peter (AT)").
    """
    tie = jao["Sheet"].eq("Tielines")
    tie_countries = jao[tie].groupby("EIC_Code")["country"].agg(set)
    internal = {}
    for side in SIDES:
        for name, c in zip(jao.loc[~tie, side], jao.loc[~tie, "country"]):
            internal.setdefault(name, set()).add(c)
    ids, ends = [], []
    for names, eic, country, is_tie, kv in zip(zip(*(jao[s] for s in SIDES)), jao["EIC_Code"], jao["country"], tie,
                                               jao["voltage_kv"]):
        possible = tie_countries[eic] if is_tie else {country}
        cs = [(possible & internal.get(name, set())) or possible for name in names]
        for i in (0, 1):  # a tie end pinned to one country puts the other end in the other country
            if is_tie and len(cs[i]) > 1 and len(cs[1 - i]) == 1 and cs[i] - cs[1 - i]:
                cs[i] = cs[i] - cs[1 - i]
        row = [name if len(internal.get(name, ())) < 2 else f"{name} ({'/'.join(sorted(c))})"
               for name, c in zip(names, cs)]
        ids.append([r if isinstance(name, str) else None for r, name in zip(row, names)])
        ends += [(r, name, c, kv) for r, name, c in zip(row, names, cs) if isinstance(name, str)]
    jao[["station_1", "station_2"]] = pd.DataFrame(ids, index=jao.index)
    ends = pd.DataFrame(ends, columns=["station", "name", "countries", "kv"]).groupby("station")
    stations = pd.DataFrame({"key": ends["name"].first().map(station_key),
                             "countries": ends["countries"].agg(lambda s: set().union(*s) - {""}),
                             "kv": ends["kv"].agg(lambda s: set(s.dropna().astype(int)))})
    print(f"JAO: {len(stations)} unique substations")
    return stations


def fetch_osm(csv_path):
    """Named power=substation ways and relations in OSM_BBOX from Overpass, saved to csv_path."""
    print("Querying Overpass API for substation ways and relations...")
    bbox = ",".join(map(str, OSM_BBOX))
    query = (f'[out:json][timeout:900];\n(way["power"="substation"]({bbox});\n'
             f'relation["power"="substation"]({bbox}););\nout tags center;')
    response = requests.post(OVERPASS_URL, data=query.encode("utf-8"), headers={"User-Agent": USER_AGENT}, timeout=900)
    response.raise_for_status()
    osm = pd.DataFrame([
        {"osm_type": el["type"], "osm_id": el["id"], "osm_name": el["tags"]["name"].strip(),
         "voltage": el["tags"].get("voltage", ""), "latitude": el["center"]["lat"], "longitude": el["center"]["lon"]}
        for el in response.json()["elements"] if el.get("tags", {}).get("name") and "center" in el])
    osm.to_csv(csv_path, index=False, encoding="utf-8-sig")
    print(f"Saved {len(osm)} named substations to '{csv_path}'")
    return osm


def load_osm(csv_path, refresh):
    if refresh or not os.path.exists(csv_path):
        osm = fetch_osm(csv_path)
    else:
        osm = pd.read_csv(csv_path, dtype={"voltage": str})
    osm["voltage"] = osm["voltage"].fillna("").astype(str)
    osm["key"] = osm["osm_name"].map(station_key)
    types = ", ".join(f"{t} {n}" for t, n in osm["osm_type"].value_counts().items())
    print(f"OSM: {len(osm)} named substations ({types})")
    return osm


# ---------------------- Matching ----------------------

def candidates(station, osm, by_key):
    """OSM rows with the station's key, in one of its countries, with a compatible voltage tag."""
    sub = osm.loc[by_key.get(station.key, [])] if station.key else osm.iloc[:0]
    in_box = np.zeros(len(sub), dtype=bool)
    for c in station.countries:
        lat0, lat1, lon0, lon1 = COUNTRY_BOX[c]
        in_box |= (sub["latitude"].between(lat0, lat1) & sub["longitude"].between(lon0, lon1)).to_numpy()
    wanted = {str(kv * 1000) for kv in station.kv}.union(*(VOLTAGE_ALIASES.get(kv, set()) for kv in station.kv))
    tags = sub["voltage"].str.split(";").map(set)
    voltage_ok = tags.map(lambda t: t == {""} or bool(t & wanted)).to_numpy(dtype=bool)
    sub = sub[in_box & voltage_ok]
    return list(sub.sort_values("voltage", key=lambda v: v.eq(""), kind="stable").index)  # tagged first


def same_site(osm, idx):
    p = osm.loc[idx]
    d = haversine_km(p["latitude"].iloc[0], p["longitude"].iloc[0], p["latitude"], p["longitude"])
    return bool((d <= SAME_SITE_KM).all())


def match_stations(stations, osm, jao):
    """JAO station -> (OSM row, method); unmatched stations -> (reason, candidate rows)."""
    by_key = osm.groupby("key").groups
    cands = {st.Index: candidates(st, osm, by_key) for st in stations.itertuples()}
    chosen = {n: (c[0], "unique" if len(c) == 1 else "same_site") for n, c in cands.items() if c and same_site(osm, c)}
    legs = {}  # station -> [(other station, JAO length)] for lines of known length
    known = jao[jao["line_length_km"].gt(0)]
    for a, b, length in zip(known["station_1"], known["station_2"], known["line_length_km"]):
        legs.setdefault(a, []).append((b, length))
        legs.setdefault(b, []).append((a, length))
    open_ = [n for n, c in cands.items() if n not in chosen and c]
    for _ in range(RESOLVE_ROUNDS):
        for name in open_:
            scores = []
            for c in cands[name]:
                lat, lon = osm.at[c, "latitude"], osm.at[c, "longitude"]
                scores.append(sum(
                    haversine_km(lat, lon, osm.at[chosen[o][0], "latitude"], osm.at[chosen[o][0], "longitude"])
                    <= DETOUR_FACTOR * length + DETOUR_SLACK_KM
                    for o, length in legs.get(name, []) if o in chosen and o != name))
            best = [c for c, s in zip(cands[name], scores) if s == max(scores)]
            best = [c for c in best if osm.at[c, "voltage"]] or best  # a tag with the JAO voltage beats no tag
            if same_site(osm, best):
                chosen[name] = (best[0], "line_lengths" if max(scores) else "voltage_tag")
            else:
                chosen.pop(name, None)
    unmatched = {n: ("ambiguous" if c else "no_candidate", c) for n, c in cands.items() if n not in chosen}
    return chosen, unmatched


# ---------------------- Outputs ----------------------

def plausibility(jao):
    """Lines with both ends matched and a known length, with the distance between the ends."""
    both = jao.dropna(subset=["Substation_1_lat", "Substation_2_lat"])
    both = both[both["line_length_km"].gt(0)].copy()
    both["ends_km"] = haversine_km(both["Substation_1_lat"], both["Substation_1_lon"],
                                   both["Substation_2_lat"], both["Substation_2_lon"]).round(1)
    both["limit_km"] = (DETOUR_FACTOR * both["line_length_km"] + DETOUR_SLACK_KM).round(1)
    return both, both[both["ends_km"] > both["limit_km"]]


def build_overpass_query(matched_df):
    """Overpass Turbo query that shows the matched substations by type and id."""
    objects = matched_df[["osm_type", "osm_id"]].drop_duplicates()
    body = "".join(f"  {t}({int(i)});\n" for t, i in objects.itertuples(index=False))
    return f"[out:json][timeout:120];\n(\n{body});\nout body center;"


def main():
    parser = argparse.ArgumentParser(description=__doc__.split("\n")[0])
    parser.add_argument("--jao", default="20240916_Core Static Grid Model_for publication.xlsx",
                        help="JAO Core Static Grid Model workbook (xlsx)")
    parser.add_argument("--osm-csv", default="osm_europe_substations.csv", help="cache of OSM substations")
    parser.add_argument("--refresh", action="store_true", help="fetch the OSM substations again from Overpass")
    parser.add_argument("--out", default=".", help="output directory")
    args = parser.parse_args()
    os.makedirs(args.out, exist_ok=True)

    def out(name):
        return os.path.join(args.out, name)

    jao = load_jao(args.jao)
    stations = jao_stations(jao)
    osm = load_osm(args.osm_csv, args.refresh)
    chosen, unmatched = match_stations(stations, osm, jao)

    matched_df = pd.DataFrame([
        {"jao_substation": n, "matched_osm_name": osm.at[i, "osm_name"], "osm_type": osm.at[i, "osm_type"],
         "osm_id": osm.at[i, "osm_id"], "osm_voltage": osm.at[i, "voltage"], "latitude": osm.at[i, "latitude"],
         "longitude": osm.at[i, "longitude"], "method": method} for n, (i, method) in sorted(chosen.items())])
    unmatched_df = pd.DataFrame([
        {"jao_substation": n, "reason": reason, "countries": ";".join(sorted(stations.at[n, "countries"])),
         "key": stations.at[n, "key"],
         "candidates": ";".join(f"{osm.at[c, 'osm_type']}/{osm.at[c, 'osm_id']} {osm.at[c, 'osm_name']}" for c in cand)}
        for n, (reason, cand) in sorted(unmatched.items())],
        columns=["jao_substation", "reason", "countries", "key", "candidates"])

    coords = matched_df.set_index("jao_substation")
    for side in SIDES:
        for col, src in (("lat", "latitude"), ("lon", "longitude"), ("type", "osm_type"), ("id", "osm_id")):
            jao[f"{side}_{col}"] = jao[f"station_{side[-1]}"].map(coords[src])
    checked, impossible = plausibility(jao)

    matched_df.to_csv(out("matched_substations_osm.csv"), index=False, encoding="utf-8-sig")
    unmatched_df.to_csv(out("unmatched_substations.csv"), index=False, encoding="utf-8-sig")
    jao.to_csv(out("jao_lines_with_coords.csv"), index=False, encoding="utf-8-sig")
    impossible[["Sheet", "NE_name", "TSO", "Substation_1", "Substation_2", "voltage_kv", "line_length_km", "ends_km",
                "limit_km", "Substation_1_type", "Substation_1_id", "Substation_2_type", "Substation_2_id"]].to_csv(
        out("impossible_lines.csv"), index=False, encoding="utf-8-sig")
    with open(out("overpass_matched_substations.txt"), "w", encoding="utf-8") as f:
        f.write(build_overpass_query(matched_df))

    reasons = unmatched_df["reason"].value_counts()
    print("\nSummary")
    print(f"- JAO substations: {len(stations)}, matched {len(matched_df)} "
          f"({', '.join(f'{m} {n}' for m, n in matched_df['method'].value_counts().items())})")
    print(f"- Unmatched: no_candidate {reasons.get('no_candidate', 0)}, ambiguous {reasons.get('ambiguous', 0)}")
    print(f"- JAO lines: {len(jao)}, both ends matched with known length {len(checked)}, "
          f"impossible {len(impossible)}, plausible {len(checked) - len(impossible)}")
    print(f"\nFiles written to '{args.out}': jao_lines_with_coords.csv, matched_substations_osm.csv, "
          "unmatched_substations.csv, impossible_lines.csv, overpass_matched_substations.txt")


if __name__ == "__main__":
    main()
