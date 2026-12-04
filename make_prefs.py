#!/usr/bin/env python3
"""japan.geojson を投影・間引きして prefs.json を作る"""
import json, urllib.request

URL = "https://raw.githubusercontent.com/dataofjapan/land/master/japan.geojson"
TOL = 0.15      # 間引きの強さ(SVG座標単位)。大きいほど軽く、粗くなる
MIN_SPAN = 1.0 # これより小さい島は捨てる(SVG座標単位)

def pj(lon, lat):  return ((lon - 129.2) * 28.75 + 14, (45.8 - lat) * 36 + 14)
def pjo(lon, lat): return ((lon - 122.6) * 23.4 + 345, (27.1 - lat) * 26 + 472)

def dp(pts, tol):  # Douglas-Peucker(再帰なし)
    if len(pts) < 3: return pts
    keep = [False] * len(pts); keep[0] = keep[-1] = True
    stack = [(0, len(pts) - 1)]
    while stack:
        a, b = stack.pop()
        (x1, y1), (x2, y2) = pts[a], pts[b]
        dx, dy = x2 - x1, y2 - y1
        n = (dx * dx + dy * dy) ** 0.5 or 1e-9
        best, idx = 0, -1
        for i in range(a + 1, b):
            d = abs(dy * pts[i][0] - dx * pts[i][1] + x2 * y1 - y2 * x1) / n
            if d > best: best, idx = d, i
        if best > tol:
            keep[idx] = True
            stack += [(a, idx), (idx, b)]
    return [p for p, k in zip(pts, keep) if k]

def dp_ring(pts, tol):
    # 閉じたリングは、始点から一番遠い点で2分割して間引く
    if len(pts) < 4: return pts
    x0, y0 = pts[0]
    m = max(range(len(pts)), key=lambda i: (pts[i][0] - x0) ** 2 + (pts[i][1] - y0) ** 2)
    if m == 0: return pts
    return dp(pts[:m + 1], tol) + dp(pts[m:], tol)[1:]

gj = json.load(urllib.request.urlopen(URL))
out = []
for ft in gj["features"]:
    name = ft["properties"]["nam_ja"]
    g = ft["geometry"]
    polys = g["coordinates"] if g["type"] == "MultiPolygon" else [g["coordinates"]]
    okinawa = name.startswith("沖縄")
    d = ""
    for poly in polys:
        for ring in poly:
            if not okinawa and all(lat < 28 for _, lat in ring):
                continue                      # 鹿児島の南の島などは捨てる
            f = pjo if okinawa else pj
            pts = dp_ring([f(lon, lat) for lon, lat in ring], TOL)
            xs = [p[0] for p in pts]; ys = [p[1] for p in pts]
            if len(pts) < 4 or max(max(xs) - min(xs), max(ys) - min(ys)) < MIN_SPAN:
                continue
            d += "M" + "L".join(f"{x:.2f} {y:.2f}" for x, y in pts) + "Z"
    out.append({"name": name, "d": d})

with open("prefs.json", "w", encoding="utf-8") as fh:
    json.dump(out, fh, ensure_ascii=False, separators=(",", ":"))
print(len(out), "prefs,", sum(len(o["d"]) for o in out) // 1024, "KB")