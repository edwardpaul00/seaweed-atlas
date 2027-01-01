# PULL_TOURISM.ps1 — First Gen tourism atlas -> pressure on the 309 shelf cells (no login)
#   Source: https://firstgen-tourism-atlas.surge.sh/ (one HTML page, inline const DB — 37 areas, 92 places, 554 stays)
#   Run:  powershell -ExecutionPolicy Bypass -File .\PULL_TOURISM.ps1
param([string]$Out = "pull_v3")
$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $MyInvocation.MyCommand.Path
Set-Location $root
$outDir = Join-Path $root $Out
New-Item -ItemType Directory -Force -Path $outDir | Out-Null
Write-Host "== 1/2  Writing pull_tourism.py" -ForegroundColor Cyan
$py = Join-Path $outDir "pull_tourism.py"
@'
#!/usr/bin/env python3
"""pull_tourism.py - pull the First Gen tourism atlas DB and turn it into a tourism-pressure surface.

The site has no JSON endpoints: it is one HTML page with an inline 'const DB = {...}'
(37 areas, 92 places, 554 stays, 269 photos). This script extracts that DB, computes a
0-100 pressure per atlas shelf cell (same 309 cells as the atlas), and writes:

  tourism_areas.csv, tourism_places.csv, tourism_stays.csv
  tourism_cells.csv, tourism_hotspots.geojson, tourism_pressure.json, tourism_summary.json

Usage: python pull_tourism.py --out pull_v3 [--url https://firstgen-tourism-atlas.surge.sh/]
"""
import argparse, csv, json, math, os, time, urllib.request

CELLS = [[-6.525,39.4],[-6.5,39.35],[-6.5,39.375],[-6.5,39.4],[-6.5,39.5],[-6.475,39.325],[-6.475,39.35],[-6.475,39.375],[-6.475,39.4],[-6.475,39.425],[-6.475,39.45],[-6.475,39.475],[-6.475,39.525],[-6.475,39.55],[-6.45,39.2],[-6.45,39.225],[-6.45,39.275],[-6.45,39.3],[-6.45,39.325],[-6.45,39.35],[-6.45,39.375],[-6.45,39.4],[-6.45,39.425],[-6.45,39.45],[-6.425,39.15],[-6.425,39.175],[-6.425,39.2],[-6.425,39.225],[-6.425,39.25],[-6.425,39.275],[-6.425,39.3],[-6.425,39.325],[-6.425,39.35],[-6.425,39.375],[-6.425,39.4],[-6.425,39.425],[-6.425,39.575],[-6.4,39.125],[-6.4,39.15],[-6.4,39.175],[-6.4,39.2],[-6.4,39.225],[-6.4,39.25],[-6.4,39.275],[-6.4,39.3],[-6.4,39.325],[-6.4,39.35],[-6.4,39.375],[-6.4,39.4],[-6.4,39.425],[-6.375,39.1],[-6.375,39.125],[-6.375,39.15],[-6.375,39.175],[-6.375,39.2],[-6.375,39.225],[-6.375,39.25],[-6.375,39.275],[-6.375,39.3],[-6.375,39.325],[-6.375,39.35],[-6.375,39.375],[-6.375,39.425],[-6.35,39.075],[-6.35,39.1],[-6.35,39.125],[-6.35,39.15],[-6.35,39.175],[-6.35,39.2],[-6.35,39.225],[-6.35,39.25],[-6.35,39.275],[-6.35,39.3],[-6.35,39.325],[-6.35,39.35],[-6.35,39.375],[-6.35,39.425],[-6.35,39.575],[-6.325,39.05],[-6.325,39.075],[-6.325,39.1],[-6.325,39.125],[-6.325,39.15],[-6.325,39.175],[-6.325,39.2],[-6.325,39.225],[-6.325,39.25],[-6.325,39.275],[-6.325,39.3],[-6.325,39.325],[-6.325,39.35],[-6.325,39.575],[-6.3,39.05],[-6.3,39.075],[-6.3,39.1],[-6.3,39.125],[-6.3,39.15],[-6.3,39.175],[-6.3,39.2],[-6.3,39.225],[-6.3,39.25],[-6.3,39.3],[-6.3,39.325],[-6.3,39.55],[-6.3,39.575],[-6.275,39.05],[-6.275,39.075],[-6.275,39.1],[-6.275,39.125],[-6.275,39.15],[-6.275,39.175],[-6.275,39.2],[-6.275,39.225],[-6.275,39.3],[-6.275,39.325],[-6.275,39.55],[-6.275,39.575],[-6.25,39.025],[-6.25,39.05],[-6.25,39.075],[-6.25,39.1],[-6.25,39.125],[-6.25,39.15],[-6.25,39.175],[-6.25,39.2],[-6.25,39.3],[-6.25,39.55],[-6.225,39.025],[-6.225,39.05],[-6.225,39.075],[-6.225,39.1],[-6.225,39.125],[-6.225,39.15],[-6.225,39.175],[-6.225,39.55],[-6.2,39.025],[-6.2,39.05],[-6.2,39.075],[-6.2,39.1],[-6.2,39.125],[-6.2,39.15],[-6.2,39.175],[-6.2,39.2],[-6.2,39.55],[-6.175,39.025],[-6.175,39.05],[-6.175,39.075],[-6.175,39.1],[-6.175,39.125],[-6.175,39.15],[-6.175,39.175],[-6.175,39.45],[-6.175,39.475],[-6.175,39.5],[-6.175,39.55],[-6.15,39.025],[-6.15,39.05],[-6.15,39.075],[-6.15,39.1],[-6.15,39.125],[-6.15,39.15],[-6.15,39.175],[-6.15,39.2],[-6.15,39.45],[-6.15,39.475],[-6.15,39.525],[-6.15,39.55],[-6.125,39.05],[-6.125,39.075],[-6.125,39.1],[-6.125,39.125],[-6.125,39.15],[-6.125,39.175],[-6.125,39.2],[-6.125,39.45],[-6.125,39.475],[-6.125,39.525],[-6.1,39.05],[-6.1,39.075],[-6.1,39.1],[-6.1,39.125],[-6.1,39.15],[-6.1,39.175],[-6.1,39.2],[-6.1,39.45],[-6.1,39.475],[-6.1,39.5],[-6.075,39.05],[-6.075,39.075],[-6.075,39.1],[-6.075,39.125],[-6.075,39.15],[-6.075,39.175],[-6.075,39.2],[-6.075,39.45],[-6.075,39.475],[-6.05,39.025],[-6.05,39.05],[-6.05,39.075],[-6.05,39.1],[-6.05,39.125],[-6.05,39.15],[-6.05,39.175],[-6.05,39.2],[-6.05,39.425],[-6.05,39.45],[-6.025,39.025],[-6.025,39.05],[-6.025,39.075],[-6.025,39.1],[-6.025,39.125],[-6.025,39.15],[-6.025,39.175],[-6.025,39.425],[-6,39.025],[-6,39.05],[-6,39.075],[-6,39.1],[-6,39.125],[-6,39.15],[-6,39.175],[-6,39.4],[-5.975,39.025],[-5.975,39.05],[-5.975,39.075],[-5.975,39.1],[-5.975,39.125],[-5.975,39.15],[-5.975,39.175],[-5.975,39.4],[-5.95,39.025],[-5.95,39.05],[-5.95,39.075],[-5.95,39.1],[-5.95,39.125],[-5.95,39.15],[-5.95,39.175],[-5.925,39.025],[-5.925,39.05],[-5.925,39.075],[-5.925,39.1],[-5.925,39.125],[-5.925,39.15],[-5.925,39.175],[-5.925,39.375],[-5.9,39.025],[-5.9,39.05],[-5.9,39.1],[-5.9,39.15],[-5.9,39.175],[-5.9,39.375],[-5.875,39.05],[-5.875,39.1],[-5.875,39.125],[-5.875,39.15],[-5.875,39.175],[-5.875,39.2],[-5.875,39.225],[-5.85,39.1],[-5.85,39.125],[-5.85,39.15],[-5.85,39.175],[-5.85,39.2],[-5.85,39.25],[-5.85,39.275],[-5.85,39.375],[-5.85,39.425],[-5.825,39.1],[-5.825,39.125],[-5.825,39.15],[-5.825,39.2],[-5.825,39.25],[-5.825,39.275],[-5.825,39.375],[-5.825,39.4],[-5.825,39.425],[-5.8,39.1],[-5.8,39.125],[-5.8,39.15],[-5.8,39.175],[-5.8,39.2],[-5.8,39.25],[-5.8,39.275],[-5.8,39.375],[-5.8,39.4],[-5.8,39.425],[-5.775,39.1],[-5.775,39.15],[-5.775,39.25],[-5.775,39.275],[-5.775,39.35],[-5.775,39.375],[-5.775,39.4],[-5.775,39.425],[-5.75,39.15],[-5.75,39.225],[-5.75,39.25],[-5.75,39.275],[-5.75,39.35],[-5.725,39.125],[-5.725,39.225],[-5.725,39.25],[-5.725,39.275],[-5.725,39.325],[-5.7,39.15],[-5.7,39.175],[-5.7,39.275],[-5.7,39.3],[-5.625,39.3]]
SITES = [["Nungwi",-5.721,39.302],["Kendwa",-5.732,39.29],["Matemwe",-5.853,39.356],["Kiwengwa",-5.92,39.37],["Pongwe",-5.972,39.381],["Uroa",-6.115,39.438],["Marumbi",-6.135,39.408],["Chwaka",-6.171,39.452],["Michamvi",-6.161,39.497],["Paje",-6.268,39.548],["Jambiani",-6.325,39.56],["Makunduchi",-6.427,39.574],["Kizimkazi",-6.461,39.469],["Fumba",-6.335,39.281],["Bweleo",-6.317,39.269],["Stone Town",-6.153,39.194],["Chumbe",-6.28,39.181],["Bububu",-6.093,39.212],["Mkokotoni",-5.875,39.242],["Banda Kuu",-5.895,39.258]]

def km(la1, lo1, la2, lo2):
    R = 6371.0; p1 = math.radians(la1); p2 = math.radians(la2)
    dp = p2 - p1; dl = math.radians(lo2 - lo1)
    a = math.sin(dp/2)**2 + math.cos(p1)*math.cos(p2)*math.sin(dl/2)**2
    return 2*R*math.asin(math.sqrt(a))

def fetch_db(url):
    req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0 mwani-atlas"})
    html = urllib.request.urlopen(req, timeout=60).read().decode("utf-8", "replace")
    i = html.find("const DB"); i = html.find("{", i)
    depth = 0; instr = False; esc = False; j = i
    while j < len(html):
        c = html[j]
        if instr:
            if esc: esc = False
            elif c == "\\": esc = True
            elif c == '"': instr = False
        else:
            if c == '"': instr = True
            elif c == "{": depth += 1
            elif c == "}":
                depth -= 1
                if depth == 0: j += 1; break
        j += 1
    return json.loads(html[i:j]), len(html)

def area_name(a): return a["name"].split(" (")[0]
def stay_w(s):
    t = s.get("tier") or 0
    return 4.0 if t >= 7 else 3.0 if t >= 5 else 2.0 if t >= 3 else 1.0

def run(args):
    out = args.out; os.makedirs(out, exist_ok=True)
    DB, hlen = fetch_db(args.url)
    areas = DB["areas"]; places = DB["places"]; stays = DB["stays"]["list"]
    print("page", hlen, "bytes | areas", len(areas), "places", len(places), "stays", len(stays))

    with open(os.path.join(out, "tourism_areas.csv"), "w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh); w.writerow(["id","name","island","area_type","lat","lon","crowd_level","popularity_rank","osm_lodging","commons_photos"])
        for a in areas: w.writerow([a.get("id"),a.get("name"),a.get("island"),a.get("area_type"),a.get("lat"),a.get("lon"),a.get("crowd_level"),a.get("popularity_rank"),a.get("osm_lodging"),a.get("commons_photos")])
    with open(os.path.join(out, "tourism_places.csv"), "w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh); w.writerow(["id","name","area_id","category","lat","lon","price_band","hidden_gem"])
        for p in places: w.writerow([p.get("id"),p.get("name"),p.get("area_id"),p.get("category_name"),p.get("lat"),p.get("lon"),p.get("price_band"),p.get("hidden_gem")])
    with open(os.path.join(out, "tourism_stays.csv"), "w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh); w.writerow(["id","name","tourism","kind","tier","price_low_usd","price_high_usd","area_id","lat","lon","rooms"])
        for s in stays: w.writerow([s.get("id"),s.get("name"),s.get("tourism"),s.get("kind"),s.get("tier"),s.get("plo"),s.get("phi"),s.get("area"),s.get("lat"),s.get("lon"),s.get("rooms")])

    stay_xy = [(float(s["lat"]), float(s["lon"]), s) for s in stays if s.get("lat") is not None and s.get("lon") is not None]
    def pressure(lat, lon):
        raw = 0.0
        for la, lo, s in stay_xy:
            d = km(lat, lon, la, lo)
            if d < 6: raw += stay_w(s) * math.exp(-d/1.2)
        for p in places:
            d = km(lat, lon, p["lat"], p["lon"])
            if d < 5: raw += (1.2 if p.get("hidden_gem") else 2.0) * math.exp(-d/1.0)
        for a in areas:
            d = km(lat, lon, a["lat"], a["lon"])
            if d < 6: raw += (a.get("crowd_level") or 2) * 1.5 * math.exp(-d/1.4)
        return raw
    cell_raw = [pressure(la, lo) for la, lo in CELLS]
    ref = max(cell_raw) or 1.0
    press = [int(round(100*math.log1p(r)/math.log1p(ref))) for r in cell_raw]

    rows = []
    for k, (la, lo) in enumerate(CELLS):
        n3 = sum(1 for a,b,s in stay_xy if km(la, lo, a, b) < 3)
        hi3 = sum(1 for a,b,s in stay_xy if km(la, lo, a, b) < 3 and (s.get("tier") or 0) >= 5)
        npl = sum(1 for p in places if km(la, lo, p["lat"], p["lon"]) < 2)
        nh = min(areas, key=lambda a: km(la, lo, a["lat"], a["lon"]))
        rows.append(dict(k=k, lat=round(la,4), lon=round(lo,4), pressure=press[k], stays_3km=n3, high_stays_3km=hi3,
                         places_2km=npl, nearest_hotspot=area_name(nh), nearest_hotspot_km=round(km(la, lo, nh["lat"], nh["lon"]),2)))
    with open(os.path.join(out, "tourism_cells.csv"), "w", newline="", encoding="utf-8") as fh:
        w = csv.DictWriter(fh, fieldnames=list(rows[0].keys())); w.writeheader(); w.writerows(rows)

    hot = []
    for a in areas:
        if a.get("island") != "Unguja": continue
        la, lo = a["lat"], a["lon"]
        nst = sum(1 for x,y,s in stay_xy if km(la, lo, x, y) < 2.5)
        npl = sum(1 for p in places if km(la, lo, p["lat"], p["lon"]) < 2)
        hot.append(dict(id=a.get("id"), name=area_name(a), swahili=a.get("swahili"), area_type=a.get("area_type"), lat=la, lon=lo,
                        crowd=a.get("crowd_level"), rank=a.get("popularity_rank"), osm_lodging=a.get("osm_lodging") or 0,
                        stays_2_5km=nst, places_2km=npl, commons_photos=a.get("commons_photos") or 0))
    hot.sort(key=lambda h: (-(h["crowd"] or 0), -(h["stays_2_5km"] or 0)))
    for i, h in enumerate(hot): h["hot_rank"] = i+1
    feats = [{"type":"Feature","properties":{k:v for k,v in h.items() if k not in ("lat","lon")},
              "geometry":{"type":"Point","coordinates":[h["lon"],h["lat"]]}} for h in hot]
    json.dump({"type":"FeatureCollection","features":feats}, open(os.path.join(out, "tourism_hotspots.geojson"), "w"))

    bysite = []
    for nm, la, lo in SITES:
        r = min(rows, key=lambda r: km(la, lo, r["lat"], r["lon"]))
        n3 = sum(1 for x,y,s in stay_xy if km(la, lo, x, y) < 3)
        hi3 = sum(1 for x,y,s in stay_xy if km(la, lo, x, y) < 3 and (s.get("tier") or 0) >= 5)
        npl = sum(1 for p in places if km(la, lo, p["lat"], p["lon"]) < 2)
        nh = min(areas, key=lambda a: km(la, lo, a["lat"], a["lon"]))
        bysite.append(dict(site=nm, pressure=r["pressure"], stays_3km=n3, high_stays_3km=hi3, places_2km=npl,
                           nearest_area=area_name(nh), nearest_area_km=round(km(la, lo, nh["lat"], nh["lon"]),2), nearest_crowd=nh.get("crowd_level")))
    summary = dict(meta=DB.get("meta"), url=args.url, page_chars=hlen, n_areas=len(areas), n_places=len(places),
                   n_stays=len(stay_xy), n_photos=len(DB.get("photos", {}).get("assets", [])), n_events=len(DB.get("events", [])),
                   formula="stays tier w x exp(-d/1.2km) + places (2.0/1.2 hidden) exp(-d/1.0km) + areas crowd*1.5 exp(-d/1.4km), 6 km cut, log-scaled 0-100 to busiest cell",
                   by_site=bysite, made=time.strftime("%Y-%m-%d %H:%M UTC", time.gmtime()))
    json.dump(summary, open(os.path.join(out, "tourism_summary.json"), "w"), indent=1)
    json.dump({"hotspots": hot, "cells": rows, "bysite": bysite}, open(os.path.join(out, "tourism_pressure.json"), "w"))
    print("DONE", len(hot), "hotspots |", len(rows), "cells ->", out)

if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--out", default="pull_v3")
    ap.add_argument("--url", default="https://firstgen-tourism-atlas.surge.sh/")
    run(ap.parse_args())
'@ | Set-Content -Path $py -Encoding UTF8
Write-Host "== 2/2  Pulling the DB and computing pressure" -ForegroundColor Cyan
& python $py --out $outDir
if ($LASTEXITCODE -ne 0) { throw "pull_tourism.py failed (exit $LASTEXITCODE)" }
Write-Host ""
Write-Host "DONE -> $outDir\tourism_areas.csv tourism_places.csv tourism_stays.csv tourism_cells.csv tourism_hotspots.geojson tourism_pressure.json tourism_summary.json" -ForegroundColor Green
