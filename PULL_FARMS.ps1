# PULL_FARMS.ps1 — Sentinel-2 seaweed farm blocks for the Mwani Atlas (NO login, NO Google Earth Engine account)
#   Data: Earth Search STAC https://earth-search.aws.element84.com/v1 (Element 84 / AWS open data) -> Sentinel-2 L2A COGs
#   Run:  powershell -ExecutionPolicy Bypass -File .\PULL_FARMS.ps1
#   Your 77 farm GPS points: put ref_farms_77.csv (lat,lon) into pull_v3\ then run:
#         powershell -ExecutionPolicy Bypass -File .\PULL_FARMS.ps1 -Ref .\pull_v3\ref_farms_77.csv
param([string]$Out = "pull_v3", [string]$Bbox = "39.15,-6.50,39.62,-5.70", [string]$Start = "2026-10-01", [string]$End = "2026-12-31", [string]$Ref = "")
$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $MyInvocation.MyCommand.Path
Set-Location $root
$outDir = Join-Path $root $Out
New-Item -ItemType Directory -Force -Path $outDir | Out-Null
Write-Host "== 1/3  Checking Python packages (rasterio numpy scipy pyproj matplotlib requests)" -ForegroundColor Cyan
python -c "import rasterio, numpy, scipy, pyproj, matplotlib, requests" 2>$null
if ($LASTEXITCODE -ne 0) {
  Write-Host "   installing missing packages with pip (one-off)..." -ForegroundColor Yellow
  python -m pip install --quiet rasterio numpy scipy pyproj matplotlib requests
}
Write-Host "== 2/3  Writing pull_farms.py" -ForegroundColor Cyan
$py = Join-Path $outDir "pull_farms.py"
@'
#!/usr/bin/env python3
"""pull_farms.py — Sentinel-2 seaweed farm block detector for the Mwani Atlas.

No login, no Google Earth Engine account: reads Sentinel-2 L2A COGs straight from the
public Earth Search STAC (https://earth-search.aws.element84.com/v1, Element 84 / AWS open data).

Writes into the output folder (default pull_v3):
  farms_detect.csv        one row per detected farm block
  farms_detect.geojson    block bounding polygons (lon/lat) + properties
  farms_scene.json        scene, params, counts, validation summary
  farms_validation.csv    independent presence points vs detections

Usage:
  python pull_farms.py --out pull_v3 --bbox 39.15,-6.50,39.62,-5.70
  python pull_farms.py --ref pull_v3\ref_farms_77.csv     (your 77 GPS points: lat,lon[,name])
"""
import argparse, csv, json, math, os, sys, time
import numpy as np
from scipy import ndimage as ndi

STAC = "https://earth-search.aws.element84.com/v1/search"
SITES = [("Nungwi",-5.721,39.302),("Kendwa",-5.732,39.29),("Matemwe",-5.853,39.356),("Kiwengwa",-5.92,39.37),
 ("Pongwe",-5.972,39.381),("Uroa",-6.115,39.438),("Marumbi",-6.135,39.408),("Chwaka",-6.171,39.452),
 ("Michamvi",-6.161,39.497),("Paje",-6.268,39.548),("Jambiani",-6.325,39.56),("Makunduchi",-6.427,39.574),
 ("Kizimkazi",-6.461,39.469),("Fumba",-6.335,39.281),("Bweleo",-6.317,39.269),("Stone Town",-6.153,39.194),
 ("Chumbe",-6.28,39.181),("Bububu",-6.093,39.212),("Mkokotoni",-5.875,39.242),("Banda Kuu",-5.895,39.258)]
UNG_JSON = r'''[[39.1817, -5.9557], [39.1846, -5.9674], [39.1844, -5.994], [39.189, -6.0009], [39.1955, -6.0245], [39.2037, -6.0316], [39.2049, -6.0434], [39.2028, -6.0475], [39.2027, -6.0551], [39.2117, -6.0746], [39.215, -6.089], [39.2142, -6.1086], [39.2109, -6.1182], [39.2144, -6.125], [39.2137, -6.1332], [39.2081, -6.1359], [39.212, -6.1366], [39.208, -6.1446], [39.2053, -6.1439], [39.2003, -6.1511], [39.2002, -6.1526], [39.2038, -6.1536], [39.2042, -6.1568], [39.1922, -6.1545], [39.1913, -6.1588], [39.1854, -6.163], [39.2008, -6.18], [39.207, -6.1904], [39.2075, -6.1986], [39.2051, -6.2033], [39.2019, -6.204], [39.1999, -6.2199], [39.2101, -6.2271], [39.2094, -6.2334], [39.2141, -6.2401], [39.2129, -6.2492], [39.2163, -6.2529], [39.2264, -6.254], [39.2328, -6.2634], [39.2462, -6.2697], [39.2497, -6.2737], [39.2517, -6.2824], [39.26, -6.2994], [39.2658, -6.3058], [39.2659, -6.3085], [39.2728, -6.3142], [39.2727, -6.3163], [39.2822, -6.3205], [39.2904, -6.3181], [39.2966, -6.3216], [39.2999, -6.3187], [39.2968, -6.3083], [39.2987, -6.3049], [39.2953, -6.3003], [39.2964, -6.2961], [39.2903, -6.2893], [39.2845, -6.2781], [39.2794, -6.257], [39.2893, -6.2501], [39.2945, -6.2535], [39.3016, -6.2625], [39.3053, -6.2723], [39.3037, -6.2614], [39.2963, -6.2482], [39.2944, -6.2383], [39.2987, -6.2397], [39.3099, -6.2371], [39.3137, -6.2395], [39.3179, -6.2483], [39.3278, -6.2529], [39.3339, -6.2623], [39.3379, -6.2716], [39.3404, -6.2863], [39.3476, -6.3029], [39.3535, -6.3088], [39.3526, -6.3017], [39.3544, -6.3001], [39.3639, -6.3084], [39.3696, -6.317], [39.3743, -6.319], [39.3756, -6.3208], [39.3739, -6.3238], [39.3754, -6.3326], [39.3791, -6.3261], [39.3774, -6.318], [39.3808, -6.321], [39.3831, -6.3279], [39.3826, -6.3366], [39.3892, -6.348], [39.3858, -6.3572], [39.3873, -6.3649], [39.3893, -6.3684], [39.3908, -6.3684], [39.3917, -6.3641], [39.3998, -6.3672], [39.4031, -6.3771], [39.4029, -6.3841], [39.4081, -6.3913], [39.413, -6.3911], [39.4145, -6.3933], [39.413, -6.3951], [39.4131, -6.4046], [39.415, -6.4105], [39.4182, -6.4125], [39.4186, -6.3994], [39.416, -6.3928], [39.4125, -6.39], [39.4099, -6.3906], [39.4091, -6.3876], [39.4109, -6.3803], [39.4099, -6.3751], [39.4128, -6.3742], [39.4123, -6.3726], [39.4146, -6.3721], [39.414, -6.3699], [39.4161, -6.3676], [39.4157, -6.3475], [39.4102, -6.3385], [39.4061, -6.3353], [39.4042, -6.3284], [39.4012, -6.3282], [39.3991, -6.3234], [39.3884, -6.3138], [39.3865, -6.3068], [39.3947, -6.3023], [39.3982, -6.3022], [39.3995, -6.3048], [39.401, -6.3029], [39.4034, -6.3073], [39.4019, -6.31], [39.3983, -6.3093], [39.3982, -6.3127], [39.403, -6.3147], [39.4016, -6.3133], [39.4032, -6.3116], [39.4045, -6.3127], [39.4046, -6.3065], [39.4111, -6.2998], [39.42, -6.2995], [39.4283, -6.2876], [39.4309, -6.2903], [39.4358, -6.2898], [39.4357, -6.2938], [39.4331, -6.2934], [39.4324, -6.2961], [39.43, -6.2953], [39.4287, -6.299], [39.4171, -6.3071], [39.4117, -6.3191], [39.4138, -6.3232], [39.4231, -6.3286], [39.4308, -6.3431], [39.4334, -6.3521], [39.4342, -6.3762], [39.4419, -6.4014], [39.4445, -6.4064], [39.4546, -6.4164], [39.4571, -6.4234], [39.4565, -6.4293], [39.4622, -6.4376], [39.4615, -6.44], [39.4658, -6.4493], [39.48, -6.4629], [39.4838, -6.4679], [39.4833, -6.4697], [39.4953, -6.4771], [39.4979, -6.4752], [39.5072, -6.4781], [39.5148, -6.4768], [39.5326, -6.4679], [39.5553, -6.4477], [39.5653, -6.4355], [39.5683, -6.43], [39.5708, -6.4168], [39.5751, -6.4088], [39.5804, -6.3864], [39.5796, -6.3814], [39.5751, -6.3765], [39.5738, -6.3694], [39.5699, -6.3682], [39.5658, -6.3562], [39.5546, -6.3362], [39.5379, -6.2862], [39.5334, -6.224], [39.5361, -6.196], [39.5352, -6.1877], [39.5247, -6.1612], [39.5188, -6.1514], [39.5107, -6.1274], [39.4959, -6.1223], [39.4911, -6.1263], [39.492, -6.1362], [39.489, -6.1469], [39.4912, -6.1501], [39.4966, -6.1474], [39.5036, -6.1622], [39.5036, -6.1713], [39.5118, -6.1834], [39.51, -6.1832], [39.5102, -6.1846], [39.5058, -6.1821], [39.5064, -6.1932], [39.4948, -6.1836], [39.4927, -6.1889], [39.4895, -6.1901], [39.4919, -6.1927], [39.4901, -6.1952], [39.4852, -6.1927], [39.4819, -6.1957], [39.4811, -6.1875], [39.476, -6.1876], [39.4797, -6.1816], [39.4749, -6.1711], [39.473, -6.1738], [39.4738, -6.18], [39.4685, -6.1827], [39.465, -6.182], [39.4607, -6.1906], [39.4647, -6.1928], [39.4563, -6.1936], [39.4554, -6.199], [39.4443, -6.1792], [39.4365, -6.1819], [39.4339, -6.1874], [39.4321, -6.1842], [39.4283, -6.1859], [39.4236, -6.189], [39.4209, -6.1941], [39.4189, -6.1883], [39.414, -6.1918], [39.4195, -6.1814], [39.4274, -6.1748], [39.4321, -6.1748], [39.438, -6.1711], [39.4371, -6.1554], [39.4339, -6.1485], [39.4279, -6.1433], [39.4255, -6.1338], [39.4257, -6.1178], [39.4287, -6.1129], [39.4261, -6.0863], [39.4313, -6.0718], [39.4316, -6.0648], [39.429, -6.0625], [39.4267, -6.0637], [39.4259, -6.0588], [39.4239, -6.0573], [39.416, -6.0579], [39.412, -6.0547], [39.4072, -6.046], [39.4071, -6.0427], [39.4099, -6.0396], [39.4039, -6.0251], [39.3832, -6.0006], [39.357, -5.9179], [39.3536, -5.8772], [39.3607, -5.8272], [39.3591, -5.8242], [39.3581, -5.8032], [39.3459, -5.7762], [39.3227, -5.7427], [39.3065, -5.7229], [39.3027, -5.7218], [39.2939, -5.7241], [39.2912, -5.7286], [39.289, -5.748], [39.2863, -5.7555], [39.2882, -5.7608], [39.2897, -5.76], [39.2913, -5.771], [39.2903, -5.7755], [39.296, -5.7909], [39.2922, -5.8006], [39.2924, -5.8129], [39.2884, -5.8237], [39.2893, -5.8294], [39.2835, -5.8318], [39.2845, -5.8341], [39.2748, -5.8641], [39.2479, -5.879], [39.235, -5.8799], [39.2326, -5.8815], [39.2227, -5.8925], [39.2245, -5.8953], [39.224, -5.8991], [39.2203, -5.9084], [39.216, -5.9113], [39.2118, -5.9188], [39.2076, -5.9185], [39.207, -5.9274], [39.21, -5.9269], [39.2074, -5.929], [39.2074, -5.9354], [39.2058, -5.9352], [39.2032, -5.9225], [39.1988, -5.9159], [39.2014, -5.9071], [39.1999, -5.9001], [39.1965, -5.8988], [39.195, -5.8959], [39.1933, -5.8968], [39.1837, -5.9092], [39.1873, -5.935], [39.1823, -5.9464], [39.1817, -5.9557]]'''

def haversine_km(lat1, lon1, lat2, lon2):
    R = 6371.0
    p1, p2 = math.radians(lat1), math.radians(lat2)
    dp = p2 - p1; dl = math.radians(lon2 - lon1)
    a = math.sin(dp/2)**2 + math.cos(p1)*math.cos(p2)*math.sin(dl/2)**2
    return 2*R*math.asin(math.sqrt(a))

def stac_search(bbox, start, end, maxcloud):
    import requests
    body = {"collections":["sentinel-2-l2a"], "bbox":list(bbox),
            "datetime":start+"T00:00:00Z/"+end+"T23:59:59Z",
            "query":{"eo:cloud_cover":{"lt":maxcloud}}, "limit":200,
            "sortby":[{"field":"properties.datetime","direction":"desc"}]}
    r = requests.post(STAC, json=body, timeout=90); r.raise_for_status()
    return r.json().get("features", [])

def pick_scenes(feats, bbox):
    # group by MGRS tile id (e.g. 37MEP) from the STAC item id, keep lowest-cloud scene per tile
    best = {}
    for f in feats:
        fb = f.get("bbox") or [0,0,0,0]
        if fb[2] < bbox[0] or fb[0] > bbox[2] or fb[3] < bbox[1] or fb[1] > bbox[3]: continue
        tile = f["id"].split("_")[1] if "_" in f["id"] else f["id"]
        cc = f["properties"].get("eo:cloud_cover", 99)
        cur = best.get(tile)
        if cur is None or cc < cur["properties"].get("eo:cloud_cover", 99):
            best[tile] = f
    return sorted(best.values(), key=lambda f: f["id"])

def lonlat_to_utm(tr, lon, lat):
    return tr.transform(lon, lat)

def run(args):
    import rasterio
    from rasterio.windows import from_bounds, Window
    from pyproj import Transformer
    from matplotlib.path import Path as MPath

    out = args.out; os.makedirs(out, exist_ok=True)
    bbox = [float(x) for x in args.bbox.split(",")]  # lon0,lat0,lon1,lat1
    tr = Transformer.from_crs("EPSG:4326", "EPSG:32737", always_xy=True)
    trb = Transformer.from_crs("EPSG:32737", "EPSG:4326", always_xy=True)
    poly = np.array(json.loads(UNG_JSON), dtype=float)
    path = MPath(poly)

    feats = stac_search(bbox, args.start, args.end, args.cloud)
    scenes = pick_scenes(feats, bbox)
    if not scenes:
        print("No Sentinel-2 scenes found in that window. Widen --start/--end or --cloud."); sys.exit(2)
    print("Scenes:", ", ".join(s["id"] for s in scenes), flush=True)

    # coarse 0.002 deg (~220 m) distance-to-land grid for the whole bbox
    clon = np.arange(bbox[0]-0.05, bbox[2]+0.051, 0.002)
    clat = np.arange(bbox[1]-0.05, bbox[3]+0.051, 0.002)
    LON, LAT = np.meshgrid(clon, clat)
    land = path.contains_points(np.c_[LON.ravel(), LAT.ravel()]).reshape(LON.shape)
    dist = ndi.distance_transform_edt(~land) * 0.002 * 111.32  # km (approx, lat degrees)

    def read_win(href, x0, y0, x1, y1, pad_to=None):
        from rasterio.errors import WindowError
        with rasterio.open(href) as ds:
            w = from_bounds(x0, y0, x1, y1, ds.transform)
            try:
                w = w.intersection(Window(0, 0, ds.width, ds.height))
            except WindowError:
                return None, None
            if w.width < 1 or w.height < 1: return None, None
            a = ds.read(1, window=w)
            tf = ds.window_transform(w)
            return a, tf

    def process_scene(f, blocks, scene_tag):
        hrefs = {k: f["assets"][k]["href"] for k in ("green", "nir", "scl")}
        d = f["properties"]["datetime"][:10]
        lat0, lat1 = bbox[1], bbox[3]
        strip = max(0.05, args.strip)
        nstrips = int(math.ceil((lat1 - lat0) / strip))
        for si in range(nstrips):
            s0 = lat0 + si*strip; s1 = min(lat1, s0 + strip)
            m = 0.03  # overlap margin so blocks at strip borders stay whole
            a0 = max(lat0-0.02, s0 - m); a1 = min(lat1+0.02, s1 + m)
            x0, y0 = lonlat_to_utm(tr, bbox[0], a0); x1, y1 = lonlat_to_utm(tr, bbox[2], a1)
            g, tg = read_win(hrefs["green"], x0, y0, x1, y1)
            if g is None or g.size == 0: continue
            n, _ = read_win(hrefs["nir"], x0, y0, x1, y1)
            scl, _ = read_win(hrefs["scl"], x0, y0, x1, y1)
            if n is None or scl is None: continue
            H, W = g.shape
            scl2 = np.repeat(np.repeat(scl, 2, axis=0), 2, axis=1)[:H, :W]
            if scl2.shape != (H, W):
                pad = np.zeros((H, W), dtype=scl2.dtype); pad[:scl2.shape[0], :scl2.shape[1]] = scl2; scl2 = pad
            gf = g.astype("float32") * 1e-4 - 0.1
            nf = n.astype("float32") * 1e-4 - 0.1
            valid = ~np.isin(scl2, [0, 1, 3, 8, 9, 10])
            ndwi = (gf - nf) / (gf + nf + 1e-6)
            water = valid & (ndwi > 0.02) & (nf < 0.12)
            # pixel lon/lat
            cols = np.arange(W, dtype="float64") + 0.5; rows = np.arange(H, dtype="float64") + 0.5
            ux = tg.c + cols * tg.a; uy = tg.f + rows * tg.e
            lons = trb.transform(np.repeat(ux, H), np.tile(uy, W))[0].reshape(W, H).T
            lats = trb.transform(np.repeat(ux, H), np.tile(uy, W))[1].reshape(W, H).T
            ci = np.clip(((lons - clon[0]) / 0.002).round().astype("int32"), 0, len(clon)-1)
            cj = np.clip(((lats - clat[0]) / 0.002).round().astype("int32"), 0, len(clat)-1)
            dkm = dist[cj, ci]
            band = water & (dkm <= 1.8)
            # black top-hat (5x5) -> thin dark lines
            bg = ndi.grey_closing(gf, footprint=np.ones((5, 5), bool))
            line = np.where(water, (bg - gf) / np.maximum(bg, 0.02), 0)
            gsm = np.where(water, gf, 0).astype("float32"); cnt = water.astype("float32")
            lmean = ndi.uniform_filter(gsm, size=31) / np.maximum(ndi.uniform_filter(cnt, size=31), 1e-3)
            gx = ndi.sobel(gf, axis=1); gy = ndi.sobel(gf, axis=0)
            Jxx = ndi.uniform_filter(gx*gx, 9); Jyy = ndi.uniform_filter(gy*gy, 9); Jxy = ndi.uniform_filter(gx*gy, 9)
            coh = np.sqrt((Jxx-Jyy)**2 + 4*Jxy*Jxy) / np.maximum(Jxx+Jyy, 1e-6)
            core = band & (line > args.line) & (coh > args.coh) & (lmean > 0.02)
            core = ndi.binary_opening(core, iterations=1)
            lab, nlab = ndi.label(ndi.binary_dilation(core, iterations=2))
            core_y0, core_y1 = s0, s1
            for i, sl in enumerate(ndi.find_objects(lab)):
                if sl is None: continue
                msk = lab[sl] == (i+1); cm = msk & core[sl]
                npx = int(cm.sum())
                if npx < 12: continue
                ys, xs = np.nonzero(cm)
                gy_ = ys + sl[0].start; gx_ = xs + sl[1].start
                clatc = float(lats[ys[0] + sl[0].start, xs[0] + sl[1].start])  # placeholder
                # centroid in pixel coords
                cy = gy_.mean() + 0.5; cx = gx_.mean() + 0.5
                if not (core_y0 <= lats[int(min(H-1, cy)), int(min(W-1, cx))] < core_y1): continue
                uxx = tg.c + cx * tg.a; uyy = tg.f + cy * tg.e
                lon_c, lat_c = trb.transform(uxx, uyy)
                h = sl[0].stop - sl[0].start; w = sl[1].stop - sl[1].start
                dens = npx / max(1, h*w)
                if dens < 0.04: continue
                area = npx * 100.0
                if area < args.minarea or area > 120000: continue
                X = np.c_[xs - xs.mean(), ys - ys.mean()]
                ev = np.clip(np.linalg.eigvalsh(X.T @ X / npx), 1e-6, None)
                elong = float(np.sqrt(ev[1] / ev[0]))
                dmean = float(line[sl][cm].mean()); cmean = float(coh[sl][cm].mean())
                conf = 100.0 * min(1.0, max(0.0, 0.12 + 0.30*min(1, dens/0.18) + 0.26*min(1, max(0, dmean-0.06)/0.12)
                                       + 0.22*min(1, (cmean-0.35)/0.35) + 0.10*min(1, math.log10(max(area, 1000)/1000)/1.3)))
                # bbox corners in lon/lat
                rx0, ry0 = tg.c + sl[1].start*tg.a, tg.f + sl[0].start*tg.e
                rx1, ry1 = tg.c + sl[1].stop*tg.a, tg.f + sl[0].stop*tg.e
                lo1, la1 = trb.transform(rx0, ry0); lo2, la2 = trb.transform(rx1, ry1)
                # nearest site
                bests = min(SITES, key=lambda s: haversine_km(lat_c, lon_c, s[1], s[2]))
                blocks.append(dict(lat=round(float(lat_c), 5), lon=round(float(lon_c), 5),
                    area_m2=int(area), conf=int(round(conf)), dens=round(dens, 3), dark=round(dmean, 3),
                    coh=round(cmean, 2), elong=round(elong, 1), shore_km=round(float(dkm[int(min(H-1, cy)), int(min(W-1, cx))]), 2),
                    site=bests[0], site_km=round(haversine_km(lat_c, lon_c, bests[1], bests[2]), 2),
                    date=d, scene=f["id"],
                    bbox=[round(min(lo1, lo2), 5), round(min(la1, la2), 5), round(max(lo1, lo2), 5), round(max(la1, la2), 5)]))
            print("  strip %d/%d  lat %.2f..%.2f  blocks so far %d" % (si+1, nstrips, s0, s1, len(blocks)), flush=True)

    blocks = []
    for f in scenes:
        process_scene(f, blocks, f["id"])

    # merge near-duplicates (overlapping tiles / strip seams): greedy by confidence
    blocks.sort(key=lambda b: -b["conf"])
    kept = []
    for b in blocks:
        dup = False
        for k in kept:
            if abs(b["lat"]-k["lat"]) < 0.001 and abs(b["lon"]-k["lon"]) < 0.001 and haversine_km(b["lat"], b["lon"], k["lat"], k["lon"]) < 0.07:
                dup = True; break
        if not dup: kept.append(b)
    # limit to the strongest --max blocks
    kept.sort(key=lambda b: -b["conf"])
    kept = kept[:args.max]
    kept.sort(key=lambda b: (b["site"], -b["conf"]))
    for i, b in enumerate(kept): b["id"] = "FB%04d" % (i+1)

    # --- write CSV ---
    cols = ["id","lat","lon","area_m2","conf","dens","dark","coh","elong","shore_km","site","site_km","date","scene"]
    with open(os.path.join(out, "farms_detect.csv"), "w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh); w.writerow(cols + ["bbox_w","bbox_s","bbox_e","bbox_n"])
        for b in kept:
            w.writerow([b.get(c) for c in cols] + b["bbox"])
    # --- write GeoJSON ---
    feats_gj = []
    for b in kept:
        x0, y0, x1, y1 = b["bbox"]
        feats_gj.append({"type": "Feature", "properties": {k: b[k] for k in cols},
            "geometry": {"type": "Polygon", "coordinates": [[[x0,y0],[x1,y0],[x1,y1],[x0,y1],[x0,y0]]]}})
    with open(os.path.join(out, "farms_detect.geojson"), "w", encoding="utf-8") as fh:
        json.dump({"type": "FeatureCollection", "features": feats_gj}, fh)

    # --- validation: GBIF presence points for the two species + optional 77 GPS refs ---
    val = {"gbif": None, "ref77": None, "note": "Recall = share of reference points with a detected block inside the distance. GBIF points are old specimen/observation records (1967-2008) - a weak but independent check."}
    def nearest_m(lat, lon):
        best = 9e9
        for b in kept:
            d = haversine_km(lat, lon, b["lat"], b["lon"]) * 1000.0
            if d < best: best = d
        return best
    try:
        import requests
        gb = []
        for sp in ("Kappaphycus alvarezii", "Eucheuma denticulatum"):
            m = requests.get("https://api.gbif.org/v1/species/match", params={"name": sp}, timeout=30).json()
            o = requests.get("https://api.gbif.org/v1/occurrence/search", params={"taxonKey": m.get("usageKey"), "country": "TZ", "hasCoordinate": "true", "limit": 300}, timeout=60).json()
            for res in o.get("results", []):
                la = res.get("decimalLatitude"); lo = res.get("decimalLongitude")
                if la is None or lo is None: continue
                if not (bbox[1] <= la <= bbox[3] and bbox[0] <= lo <= bbox[2]): continue
                gb.append(dict(species=sp, lat=la, lon=lo, year=res.get("year"), locality=res.get("locality") or "", basis=res.get("basisOfRecord") or ""))
        rows = []
        for g in gb:
            d = nearest_m(g["lat"], g["lon"])
            g["nearest_m"] = int(round(d))
            rows.append(g)
        def recall(points, dists):
            if not points: return None
            return {str(d): round(sum(1 for x in points if x["nearest_m"] <= d) / len(points), 3) for d in dists}
        val["gbif"] = {"n": len(rows), "recall": recall(rows, [100, 250, 500, 1000]), "points": rows}
        with open(os.path.join(out, "farms_validation.csv"), "w", newline="", encoding="utf-8") as fh:
            w = csv.writer(fh); w.writerow(["species","lat","lon","year","locality","basis","nearest_detection_m"])
            for g in rows: w.writerow([g["species"], g["lat"], g["lon"], g["year"], g["locality"], g["basis"], g["nearest_m"]])
    except Exception as e:
        print("GBIF validation skipped:", e)

    refp = args.ref or os.path.join(out, "ref_farms_77.csv")
    if os.path.exists(refp):
        refs = []
        with open(refp, newline="", encoding="utf-8-sig") as fh:
            rd = csv.reader(fh); hdr = next(rd, None)
            for row in rd:
                if len(row) < 2: continue
                try: la, lo = float(row[0]), float(row[1])
                except Exception:
                    try: la, lo = float(row[1]), float(row[0])
                    except Exception: continue
                refs.append({"lat": la, "lon": lo, "nearest_m": int(round(nearest_m(la, lo)))})
        hit100 = sum(1 for r in refs if r["nearest_m"] <= 100)
        hit250 = sum(1 for r in refs if r["nearest_m"] <= 250)
        near_blocks = 0
        for b in kept:
            if any(haversine_km(b["lat"], b["lon"], r["lat"], r["lon"])*1000 <= 100 for r in refs): near_blocks += 1
        val["ref77"] = {"file": os.path.basename(refp), "n": len(refs), "recall_100m": round(hit100/len(refs), 3) if refs else None,
                        "recall_250m": round(hit250/len(refs), 3) if refs else None,
                        "blocks_within_100m": near_blocks, "precision_block": round(near_blocks/len(kept), 3) if kept else None}
    else:
        val["ref77"] = {"note": "ref_farms_77.csv not found - drop your 77 GPS points (lat,lon[,name]) into the output folder and rerun to get precision/recall."}

    summary = {"scenes": [{"id": f["id"], "date": f["properties"]["datetime"][:10], "cloud": f["properties"].get("eo:cloud_cover")} for f in scenes],
               "bbox": bbox, "params": {"line": args.line, "coh": args.coh, "minarea": args.minarea, "max_blocks": args.max},
               "n_blocks": len(kept), "area_ha": round(sum(b["area_m2"] for b in kept)/10000.0, 1),
               "mean_conf": round(sum(b["conf"] for b in kept)/max(1,len(kept)), 1),
               "by_site": {}, "validation": val, "made": time.strftime("%Y-%m-%d %H:%M UTC", time.gmtime())}
    for b in kept:
        s = summary["by_site"].setdefault(b["site"], {"n": 0, "area_ha": 0.0, "max_conf": 0})
        s["n"] += 1; s["area_ha"] = round(s["area_ha"] + b["area_m2"]/10000.0, 1); s["max_conf"] = max(s["max_conf"], b["conf"])
    with open(os.path.join(out, "farms_scene.json"), "w", encoding="utf-8") as fh:
        json.dump(summary, fh, indent=1)
    print("DONE", len(kept), "blocks,", summary["area_ha"], "ha ->", os.path.join(out, "farms_detect.csv"), flush=True)

if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--out", default="pull_v3")
    ap.add_argument("--bbox", default="39.15,-6.50,39.62,-5.70")
    ap.add_argument("--start", default="2026-10-01"); ap.add_argument("--end", default="2026-12-31")
    ap.add_argument("--cloud", type=float, default=25.0)
    ap.add_argument("--line", type=float, default=0.045); ap.add_argument("--coh", type=float, default=0.35)
    ap.add_argument("--minarea", type=float, default=1200.0); ap.add_argument("--max", type=int, default=1600)
    ap.add_argument("--strip", type=float, default=0.065); ap.add_argument("--ref", default="")
    run(ap.parse_args())
'@ | Set-Content -Path $py -Encoding UTF8
Write-Host "== 3/3  Running Sentinel-2 detection (2 MGRS tiles, ~2-4 min)" -ForegroundColor Cyan
$pargs = @($py, "--out", $outDir, "--bbox", $Bbox, "--start", $Start, "--end", $End)
if ($Ref -ne "") { $pargs += @("--ref", $Ref) }
& python @pargs
if ($LASTEXITCODE -ne 0) { throw "pull_farms.py failed (exit $LASTEXITCODE)" }
Write-Host ""
Write-Host "DONE -> $outDir\farms_detect.csv  farms_detect.geojson  farms_scene.json  farms_validation.csv" -ForegroundColor Green
Write-Host "Validation summary: $outDir\farms_scene.json  (or the Farms tab in the atlas)" -ForegroundColor Green
