#!/usr/bin/env python3
"""Preprocess raw remittance, GDP and boundary data into compact JSON for the web visualisation.

Inputs  (data/):
  cgd_matrix/remittance_matrix_2024_cgd.xlsx         modelled bilateral corridors (CGD, 2024)
  wb_flows/Outward_remittance_flows_(September_2025).xlsx   observed outflows (World Bank/KNOMAD)
  wb_gdp/API_NY.GDP.MKTP.CD_DS2_en_csv_v2_257049.csv GDP, current US$
  wb_gdp/Metadata_Country_...csv                     World Bank region of each economy
  natural_earth/ne_50m_admin_0_countries.geojson     country boundaries
Outputs:
  site/data/remittances_2024.js, site/data/world_50m.js, scripts/build_log.txt
"""

import csv
import json
import math
import re
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import defaultdict
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
DATA = ROOT / "data"
OUT = ROOT / "site" / "data"
YEAR = "2024"
MIN_SHARE = 0.02  # partners with >= 2 % of the side total are shown individually
SMALL_AREA_KM2 = 12_000  # countries smaller than this also get a circle marker

M = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
log_lines = []


def log(*a):
    s = " ".join(str(x) for x in a)
    log_lines.append(s)
    print(s)


# ---------------------------------------------------------------- xlsx reader
def read_xlsx(path, sheet_index):
    """Yield rows as {column_letter: value} for the 1-based sheet index."""
    z = zipfile.ZipFile(path)
    strings = []
    if "xl/sharedStrings.xml" in z.namelist():
        for si in ET.fromstring(z.read("xl/sharedStrings.xml")).iter(M + "si"):
            strings.append("".join(t.text or "" for t in si.iter(M + "t")))
    for _, el in ET.iterparse(z.open(f"xl/worksheets/sheet{sheet_index}.xml")):
        if el.tag == M + "row":
            row = {}
            for c in el.findall(M + "c"):
                v = c.find(M + "v")
                x = v.text if v is not None else None
                if c.get("t") == "s" and x is not None:
                    x = strings[int(x)]
                row[re.sub(r"\d", "", c.get("r"))] = x
            yield row
            el.clear()


def num(x):
    try:
        return float(x)
    except (TypeError, ValueError):
        return None


def norm_name(s):
    return re.sub(r"[^a-z0-9]", "", (s or "").lower())


# ---------------------------------------------------------------- 1. corridors
cgd_path = DATA / "cgd_matrix" / "remittance_matrix_2024_cgd.xlsx"
corridors = []  # (src, dst, usd)
names = {}
recipient_total_h = {}
status_counts = defaultdict(int)
for i, r in enumerate(read_xlsx(cgd_path, 2)):
    if i == 0 or r.get("A") != YEAR:
        continue
    dst, src = r["B"], r["D"]
    names.setdefault(dst, r.get("C"))
    names.setdefault(src, r.get("E"))
    status_counts[r.get("M")] += 1
    h = num(r.get("H"))
    if h is not None:
        recipient_total_h[dst] = h
    v = num(r.get("F")) or 0.0
    if v > 0:
        corridors.append((src, dst, v))

inflow = defaultdict(float)
outflow = defaultdict(float)
for s, d, v in corridors:
    outflow[s] += v
    inflow[d] += v

log(f"== CGD matrix {YEAR}")
log("corridors with positive flow:", len(corridors))
log("recipients with inflow:", len(inflow), "| sources with outflow:", len(outflow))
log(f"total modelled flow: ${sum(inflow.values())/1e9:.1f} bn")
for k, v in sorted(status_counts.items(), key=lambda x: -x[1]):
    log(f"  status {k}: {v}")
mismatch = [c for c in inflow if abs(inflow[c] - recipient_total_h.get(c, 0)) > 1e-6 * max(1, inflow[c])]
log("recipients whose corridor sum != CGD total column (tol 1e-6):", len(mismatch), mismatch[:10])
unalloc = [c for c, h in recipient_total_h.items() if h and h > 0 and inflow.get(c, 0) == 0]
log("recipients with a WB total but no allocated corridors:", unalloc)

# ---------------------------------------------------------------- 2. GDP + regions
gdp_csv = DATA / "wb_gdp" / "API_NY.GDP.MKTP.CD_DS2_en_csv_v2_257049.csv"
meta_csv = DATA / "wb_gdp" / "Metadata_Country_API_NY.GDP.MKTP.CD_DS2_en_csv_v2_257049.csv"
with open(gdp_csv, encoding="utf-8-sig") as fh:
    rows = list(csv.reader(fh))
hdr = rows[4]
iy, iy1 = hdr.index(YEAR), hdr.index(str(int(YEAR) - 1))
gdp, gdp_year, wb_names = {}, {}, {}
for r in rows[5:]:
    if len(r) <= iy:
        continue
    code = r[1]
    wb_names[code] = r[0]
    if r[iy]:
        gdp[code], gdp_year[code] = float(r[iy]), int(YEAR)
    elif r[iy1]:
        gdp[code], gdp_year[code] = float(r[iy1]), int(YEAR) - 1

region = {}
with open(meta_csv, encoding="utf-8-sig") as fh:
    for r in csv.DictReader(fh):
        if r["Region"]:
            region[r["Country Code"]] = r["Region"]
# Economies in the CGD matrix that the WB metadata file does not classify
REGION_FALLBACK = {"TWN": "East Asia & Pacific", "VEN": "Latin America & Caribbean",
                   "ETH": "Sub-Saharan Africa"}
for c, reg in REGION_FALLBACK.items():
    region.setdefault(c, reg)

# ---------------------------------------------------------------- 3. observed outflows (names only)
name_to_code = {}
for code, nm in list(wb_names.items()) + list(names.items()):
    if nm:
        name_to_code.setdefault(norm_name(nm), code)
ALIASES = {
    "curacao": "CUW", "sotomeandprincipe": "STP", "turkiye": "TUR", "turkey": "TUR",
    "cotedivoire": "CIV", "kosovo": "XKX", "westbankandgaza": "PSE", "czechia": "CZE",
    "czechrepublic": "CZE", "korearep": "KOR", "egyptarabrep": "EGY", "taiwanchina": "TWN",
    "venezuelarb": "VEN", "iranislamicrep": "IRN", "yemenrep": "YEM", "gambiathe": "GMB",
    "bahamasthe": "BHS", "micronesiafedsts": "FSM", "laopdr": "LAO", "kyrgyzrepublic": "KGZ",
    "slovakrepublic": "SVK", "stkittsandnevis": "KNA", "stlucia": "LCA",
    "stvincentandthegrenadines": "VCT", "macaosarchina": "MAC", "hongkongsarchina": "HKG",
    "congodemrep": "COD", "congorep": "COG", "eswatini": "SWZ", "northmacedonia": "MKD",
    "virginislandsus": "VIR", "sintmaartendutchpart": "SXM", "stmartinfrenchpart": "MAF",
    "somalia": "SOM", "somaliafedrep": "SOM", "faeroeislands": "FRO", "koreademrep": "PRK", "turkiyerepof": "TUR", "trkiyerepof": "TUR", "viet nam": "VNM", "vietnam": "VNM",
}
obs_out, obs_unmatched = {}, []
out_path = DATA / "wb_flows" / "Outward_remittance_flows_(September_2025).xlsx"
for i, r in enumerate(read_xlsx(out_path, 1)):
    if i == 0:
        continue
    nm = (r.get("A") or "").strip()
    v = num(r.get("Z"))
    if not nm or len(nm) > 60 or nm.startswith(("Note", "*", "For ", "Date")):
        continue
    code = ALIASES.get(norm_name(nm)) or name_to_code.get(norm_name(nm))
    if not code:
        obs_unmatched.append(nm)
        continue
    if v:  # file is in US$ million; non-reporters are coded 0, so 0 = missing
        obs_out[code] = v * 1e6

obs_in = {}
in_path = DATA / "wb_flows" / "Inward_remittance_flows_(September_2025).xlsx"
for i, r in enumerate(read_xlsx(in_path, 1)):
    if i == 0:
        continue
    nm = (r.get("A") or "").strip()
    v = num(r.get("Z"))
    if not nm or len(nm) > 60 or nm.startswith(("Note", "*", "For ", "Date")):
        continue
    code = ALIASES.get(norm_name(nm)) or name_to_code.get(norm_name(nm))
    if code and v:
        obs_in[code] = v * 1e6

log("\n== Observed outflows (World Bank, BoP)")
log("economies matched with a value:", len(obs_out), "| unmatched names:", obs_unmatched)
log(f"sum of observed outflows: ${sum(obs_out.values())/1e9:.1f} bn "
    f"(vs modelled ${sum(outflow.values())/1e9:.1f} bn allocated by CGD)")

# ---------------------------------------------------------------- 4. per-country records
codes = sorted(set(inflow) | set(outflow) | set(recipient_total_h))
by_dst = defaultdict(list)
by_src = defaultdict(list)
for s, d, v in corridors:
    by_dst[d].append((s, v))
    by_src[s].append((d, v))


def top(lst):
    lst = sorted(lst, key=lambda x: -x[1])
    tot = sum(v for _, v in lst)
    keep = [x for x in lst if tot and x[1] / tot >= MIN_SHARE]
    head = [{"c": c, "v": round(v)} for c, v in keep]
    rest = lst[len(keep):]
    other = {"n": len(rest), "v": round(sum(v for _, v in rest)),
             "next": [{"c": c, "v": round(v)} for c, v in rest[:2]]} if rest else None  # shown in the tooltip
    return head, other, len(lst)


countries = {}
no_gdp = []
for c in codes:
    o_ = outflow.get(c, 0.0)
    # Inflow: the CGD recipient total (== corridor sum). If the CGD has no total, use the
    # WB reported inflow (senders then unknown). If neither exists the inflow is UNKNOWN,
    # not zero: WB codes non-reporting economies as 0, and treating that as $0 would make
    # e.g. Central African Republic look like a pure sender.
    if recipient_total_h.get(c):
        i_ = recipient_total_h[c]
    elif c in obs_in:
        i_ = obs_in[c]
    else:
        i_ = None
    g = gdp.get(c)
    if g is None:
        no_gdp.append(c)
    rec = {
        "name": wb_names.get(c) or names.get(c) or c,
        "region": region.get(c),
        "in": round(i_) if i_ is not None else None, "out": round(o_),
        "inAlloc": bool(by_dst[c]),
        "gdp": round(g) if g else None,
        "gdpYear": gdp_year.get(c),
        "net": round((i_ - o_) / g * 100, 3) if g and i_ is not None else None,
        "inPct": round(i_ / g * 100, 3) if g and i_ is not None else None,
        "outPct": round(o_ / g * 100, 3) if g else None,
        "obsOut": round(obs_out[c]) if c in obs_out else None,
    }
    rec["senders"], rec["sendersOther"], rec["nSenders"] = top(by_dst[c])
    rec["recipients"], rec["recipientsOther"], rec["nRecipients"] = top(by_src[c])
    countries[c] = rec

no_region = [c for c in codes if not region.get(c)]
in_unknown = [c for c in codes if countries[c]["in"] is None]
in_unalloc = [c for c in codes if countries[c]["in"] and not countries[c]["inAlloc"]]
log("\n== Joined country table")
log("economies in matrix:", len(codes))
log("without GDP (net/GDP undefined -> grey):", len(no_gdp), no_gdp)
log("GDP falls back to", int(YEAR) - 1, ":", [c for c in codes if gdp_year.get(c) == int(YEAR) - 1])
log("without WB region:", no_region)
log("inflow not reported anywhere (net/GDP -> grey, NOT treated as $0):", len(in_unknown), in_unknown)
log("inflow total known but senders not allocated:", in_unalloc,
    {c: round(countries[c]["in"] / 1e6, 1) for c in in_unalloc})
ranked = sorted([(v["net"], c) for c, v in countries.items() if v["net"] is not None])
log("most negative net/GDP (net senders):", [(c, v) for v, c in ranked[:6]])
log("most positive net/GDP (net receivers):", [(c, v) for v, c in ranked[::-1][:8]])
log("top recipients ($bn):", [(c, round(inflow[c] / 1e9, 1)) for c in sorted(inflow, key=lambda k: -inflow[k])[:6]])
log("top senders ($bn):", [(c, round(outflow[c] / 1e9, 1)) for c in sorted(outflow, key=lambda k: -outflow[k])[:6]])

# ---------------------------------------------------------------- 5. geometry
NE_FIX = {"SDS": "SSD", "SOL": "SOM", "KOS": "XKX", "PSX": "PSE", "CYN": "CYP",
          "KAS": "IND", "ALD": "FIN", "SAH": "ESH"}


def ring_area(ring):  # signed planar area in degree^2
    a = 0.0
    for (x1, y1), (x2, y2) in zip(ring, ring[1:]):
        a += x1 * y2 - x2 * y1
    return a / 2


def ring_centroid(ring):
    a = ring_area(ring)
    if a == 0:
        xs, ys = zip(*ring)
        return sum(xs) / len(xs), sum(ys) / len(ys)
    cx = cy = 0.0
    for (x1, y1), (x2, y2) in zip(ring, ring[1:]):
        f = x1 * y2 - x2 * y1
        cx += (x1 + x2) * f
        cy += (y1 + y2) * f
    return cx / (6 * a), cy / (6 * a)


def km2(ring):
    lat = sum(p[1] for p in ring) / len(ring)
    return abs(ring_area(ring)) * 111.32 ** 2 * math.cos(math.radians(lat))


def round_ring(ring):
    r = []
    for x, y in ring:
        p = [round(x, 2), round(y, 2)]
        if not r or p != r[-1]:
            r.append(p)
    if r[0] != r[-1]:
        r.append(r[0])
    # keep only if still a ring with the same orientation (d3 relies on winding order)
    if len(r) < 4 or ring_area(r) == 0 or (ring_area(r) > 0) != (ring_area(ring) > 0):
        return None
    return r


ne = json.load(open(DATA / "natural_earth" / "ne_50m_admin_0_countries.geojson", encoding="utf-8"))
polys = defaultdict(list)  # code -> list of polygons (list of rings)
for f in ne["features"]:
    p = f["properties"]
    code = NE_FIX.get(p["ADM0_A3"]) or (p["ISO_A3_EH"] if p["ISO_A3_EH"] != "-99" else p["ADM0_A3"])
    g = f["geometry"]
    plist = g["coordinates"] if g["type"] == "MultiPolygon" else [g["coordinates"]]
    polys[code].extend(plist)

features, markers = [], {}
for code, plist in polys.items():
    if code == "ATA":  # Antarctica: no data, wastes space
        continue
    total = sum(km2(pl[0]) for pl in plist)
    biggest = max(plist, key=lambda pl: abs(ring_area(pl[0])))
    if total < SMALL_AREA_KM2:
        lon, lat = ring_centroid(biggest[0])
        markers[code] = [round(lon, 2), round(lat, 2)]
    out_polys = []
    for pl in plist:
        rings = [round_ring(r) for r in pl]
        if rings[0] is None:
            continue
        out_polys.append([r for r in rings if r is not None])
    if not out_polys:
        continue
    features.append({"type": "Feature", "id": code, "properties": {},
                     "geometry": {"type": "MultiPolygon", "coordinates": out_polys}})

# Countries in the data but absent from Natural Earth 1:50m: hand-placed markers (lon, lat)
EXTRA_POINTS = {"TUV": [179.2, -8.5], "GIB": [-5.35, 36.14], "MAC": [113.55, 22.17],
                "SXM": [-63.05, 18.04], "MAF": [-63.08, 18.07], "BES": [-68.26, 12.18],
                "XKX": [20.9, 42.6], "MDV": [73.5, 4.2], "BHR": [50.55, 26.05],
                "TKL": [-171.8, -9.2], "GLP": [-61.55, 16.25], "MTQ": [-61.0, 14.65]}
missing_geo = [c for c in codes if c not in polys and c not in EXTRA_POINTS]
for c, pt in EXTRA_POINTS.items():
    if c in countries:
        markers.setdefault(c, pt)
log("\n== Geometry")
log("map features:", len(features), "| circle markers:", len(markers))
log("economies with data but no geometry or marker (not drawn):",
    [(c, countries[c]["name"], round(countries[c]["in"] / 1e6), round(countries[c]["out"] / 1e6)) for c in missing_geo])

# ---------------------------------------------------------------- 6. write
OUT.mkdir(parents=True, exist_ok=True)
payload = {
    "year": int(YEAR), "minShare": MIN_SHARE,
    "totalFlow": round(sum(inflow.values())),
    "countries": countries, "markers": markers,
    "sources": {
        "corridors": "Huckstep & Clemens (2025), CGD updated bilateral remittances matrix, 2024 (modelled)",
        "observedOutflows": "World Bank/KNOMAD outward remittance flows, Sept 2025",
        "gdp": "World Bank WDI NY.GDP.MKTP.CD",
    },
}

def write_js(name, var, obj):
    path = OUT / name
    with open(path, "w", encoding="utf-8") as fh:
        fh.write(f"window.{var}=")
        json.dump(obj, fh, separators=(",", ":"), ensure_ascii=False)
        fh.write(";\n")
    log("wrote", path, f"{path.stat().st_size/1e3:.0f} kB")

log("")
write_js("remittances_2024.js", "REMIT_DATA", payload)
write_js("world_50m.js", "WORLD_GEO", {"type": "FeatureCollection", "features": features})
(ROOT / "scripts" / "build_log.txt").write_text("\n".join(log_lines) + "\n", encoding="utf-8")
