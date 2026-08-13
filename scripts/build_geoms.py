#!/usr/bin/env python3
"""Dissolve IBGE municipality polygons into comarca polygons, project and snap
to a global integer grid. Output: comarca_shapes.json (grid units)."""
import json
import math
from collections import defaultdict

from shapely.geometry import shape, MultiPolygon, Polygon
from shapely.geometry.polygon import orient
from shapely.ops import unary_union, polylabel

from fontes import DADOS, URL_IBGE_MALHA, baixar

# Map canvas: 1000 px wide; grid unit = 1/25 px => EMU per grid unit = 9525/25 = 381 (integer)
MAP_W_PX = 1400
GRID_PER_PX = 25
EMU_PER_GRID = 9525 // GRID_PER_PX
assert 9525 % GRID_PER_PX == 0

mesh = json.loads(baixar(URL_IBGE_MALHA, "sc_malha_municipios.json").read_bytes())
cross = json.loads((DADOS / "crosswalk.json").read_text(encoding="utf-8"))
com_by_code = {r["codigo_ibge"]: r["comarca"] for r in cross}

groups = defaultdict(list)
for feat in mesh["features"]:
    code = feat["properties"]["codarea"]
    com = com_by_code.get(code)
    if com is None:
        raise SystemExit(f"municipality {code} missing from crosswalk")
    groups[com].append(shape(feat["geometry"]))

print(f"comarcas: {len(groups)}")

dissolved = {}
for com, geoms in groups.items():
    u = unary_union(geoms)
    if not u.is_valid:
        u = u.buffer(0)
    dissolved[com] = u

# Projection: equirectangular with cos(mid-lat) correction, y flipped (north up)
minx = min(g.bounds[0] for g in dissolved.values())
maxx = max(g.bounds[2] for g in dissolved.values())
miny = min(g.bounds[1] for g in dissolved.values())
maxy = max(g.bounds[3] for g in dissolved.values())
lat_mid = (miny + maxy) / 2
k = math.cos(math.radians(lat_mid))
span_x = (maxx - minx) * k
span_y = maxy - miny
GRID_W = MAP_W_PX * GRID_PER_PX
scale = GRID_W / span_x
GRID_H = round(span_y * scale)
print(f"canvas: {GRID_W} x {GRID_H} grid units = {MAP_W_PX} x {GRID_H/GRID_PER_PX:.0f} px, aspect {span_x/span_y:.3f}")


def project(lon, lat):
    x = (lon - minx) * k * scale
    y = (maxy - lat) * scale
    return (round(x), round(y))


def ring_to_grid(coords):
    pts = []
    for lon, lat in coords:
        p = project(lon, lat)
        if not pts or p != pts[-1]:
            pts.append(p)
    if len(pts) > 1 and pts[0] == pts[-1]:
        pts.pop()
    return pts if len(pts) >= 3 else None


out = []
total_pts = 0
for com in sorted(dissolved):
    geom = dissolved[com]
    polys = list(geom.geoms) if isinstance(geom, MultiPolygon) else [geom]
    rings = []  # list of point lists; exterior CCW-in-grid, holes opposite
    n_holes = 0
    for poly in polys:
        # shapely orient: sign=1.0 -> exterior CCW, holes CW (in lon/lat space;
        # y-flip in grid space inverts both consistently, so they stay opposite)
        poly = orient(poly, 1.0)
        ext = ring_to_grid(poly.exterior.coords)
        if ext is None:
            continue
        rings.append(ext)
        for hole in poly.interiors:
            h = ring_to_grid(hole.coords)
            if h is not None:
                rings.append(h)
                n_holes += 1
    npts = sum(len(r) for r in rings)
    total_pts += npts
    if n_holes:
        print(f"  note: {com} has {n_holes} hole(s)")
    xs = [x for r in rings for x, _ in r]
    ys = [y for r in rings for _, y in r]
    # label anchor: pole of inaccessibility of the largest polygon (guaranteed inside)
    big = max(polys, key=lambda p: p.area)
    lp = polylabel(big, tolerance=0.002)
    out.append(
        {
            "comarca": com,
            "bbox": [min(xs), min(ys), max(xs), max(ys)],
            "label": list(project(lp.x, lp.y)),
            "rings": rings,
            "n_polys": len(polys),
            "n_points": npts,
        }
    )

print(f"total points: {total_pts}, max/shape: {max(o['n_points'] for o in out)}, "
      f"mean: {total_pts // len(out)}")

# --- label collision pass: vertical nudge keeping first letter inside polygon ---
from shapely.geometry import Point
from shapely.geometry import Polygon as GPoly

geoms_grid = []
for o in out:
    ps = []
    for r in o["rings"]:
        p = GPoly(r)
        if not p.is_valid:
            p = p.buffer(0)
        ps.append(p)
    geoms_grid.append(unary_union(ps))

LBL_H = 13 * GRID_PER_PX
accepted = []
moved = unresolved = 0
order = sorted(range(len(out)), key=lambda i: out[i]["label"][0])
for i in order:
    o = out[i]
    lx, ly = o["label"]
    lw = (len(o["comarca"]) * 5.6 + 8) * GRID_PER_PX

    def bbox(y):
        return (lx - lw // 2, y - LBL_H // 2, lx + lw // 2, y + LBL_H // 2)

    def collides(y):
        x0, y0, x1, y1 = bbox(y)
        return any(x0 < b[2] and b[0] < x1 and y0 < b[3] and b[1] < y1 for b in accepted)

    chosen = None
    for dy_px in (0, -8, 8, -14, 14, -20, 20):
        y = ly + dy_px * GRID_PER_PX
        if collides(y):
            continue
        if dy_px == 0 or geoms_grid[i].contains(Point(lx, y)):
            chosen = y
            if dy_px:
                moved += 1
            break
    if chosen is None:
        chosen = ly
        unresolved += 1
    o["label"] = [lx, chosen]
    accepted.append(bbox(chosen))
print(f"labels: {moved} nudged, {unresolved} still overlapping")

meta = {"grid_w": GRID_W, "grid_h": GRID_H, "grid_per_px": GRID_PER_PX, "emu_per_grid": EMU_PER_GRID}
(DADOS / "comarca_shapes.json").write_text(
    json.dumps({"meta": meta, "shapes": out}, ensure_ascii=False), encoding="utf-8"
)
print("wrote comarca_shapes.json")
