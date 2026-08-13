#!/usr/bin/env python3
"""Render comarca polygons + name labels to PNG for visual validation."""
import json

from PIL import Image, ImageDraw, ImageFont

from fontes import BASE, DADOS

data = json.loads((DADOS / "comarca_shapes.json").read_text(encoding="utf-8"))
meta, shapes = data["meta"], data["shapes"]
gpp = meta["grid_per_px"]
SS = 2
W, H = meta["grid_w"] // gpp * SS, meta["grid_h"] // gpp * SS

PAD_R = 170 * SS  # room for labels spilling right (Excel does not clip them)
img = Image.new("RGB", (W + 4 + PAD_R, H + 4), "white")
draw = ImageDraw.Draw(img)
for s in shapes:
    for ring in s["rings"]:
        pts = [(x / gpp * SS + 2, y / gpp * SS + 2) for x, y in ring]
        draw.polygon(pts, fill=(217, 217, 217), outline=(255, 255, 255))

img = img.resize(((W + 4 + PAD_R) // SS, (H + 4) // SS), Image.LANCZOS)
try:
    font = ImageFont.truetype("/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf", 11)
except OSError:
    font = ImageFont.load_default()
draw = ImageDraw.Draw(img)
for s in shapes:
    lx, ly = s["label"][0] / gpp + 1, s["label"][1] / gpp + 1
    draw.text((lx, ly), s["comarca"], fill=(38, 38, 38), font=font, anchor="mm")

saida = BASE / "mapa-comarcas-sc-preview.png"
img.save(saida)
print("wrote", saida.name, img.size)
