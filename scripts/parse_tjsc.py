#!/usr/bin/env python3
"""Parse TJSC comarca composition table and match municipalities to IBGE codes."""
import csv
import json
import re
import unicodedata
from html.parser import HTMLParser

from fontes import BASE, DADOS, URL_IBGE_MUNICIPIOS, URL_TJSC, baixar


class TableParser(HTMLParser):
    def __init__(self):
        super().__init__()
        self.rows = []
        self.row = None
        self.cell = None

    def handle_starttag(self, tag, attrs):
        if tag == "tr":
            self.row = []
        elif tag == "td" and self.row is not None:
            self.cell = []
        elif tag == "br" and self.cell is not None:
            self.cell.append("\n")

    def handle_endtag(self, tag):
        if tag == "td" and self.cell is not None:
            text = "".join(self.cell)
            lines = [" ".join(ln.split()) for ln in text.split("\n")]
            self.row.append("\n".join(ln for ln in lines if ln))
            self.cell = None
        elif tag == "tr" and self.row is not None:
            if self.row:
                self.rows.append(self.row)
            self.row = None

    def handle_data(self, data):
        if self.cell is not None:
            self.cell.append(data)


def norm(name: str) -> str:
    s = unicodedata.normalize("NFD", name)
    s = "".join(c for c in s if unicodedata.category(c) != "Mn")
    s = s.upper().replace("'", " ").replace("-", " ")
    s = re.sub(r"\bD \b", "D", s)  # D'OESTE -> DOESTE
    return " ".join(s.split())


# Known spelling differences TJSC -> IBGE (applied on normalized names)
ALIASES = {
    "BALNEARIO DE PICARRAS": "BALNEARIO PICARRAS",
    "PRESIDENTE CASTELO BRANCO": "PRESIDENTE CASTELLO BRANCO",
    "SAO MIGUEL DOESTE": "SAO MIGUEL DO OESTE",
    "LUIS ALVES": "LUIZ ALVES",
    "SAO LOURENCO DOESTE": "SAO LOURENCO DO OESTE",
    "CHAPADAO DO LAJEADO": "CHAPADAO DO LAGEADO",
}


def main():
    html = baixar(URL_TJSC, "tjsc_composicao.html").read_text(encoding="utf-8", errors="replace")
    p = TableParser()
    p.feed(html)

    # Expect rows of 4 cells: Circ | Entr | Comarca | Municipio(s)
    data_rows = [r for r in p.rows if len(r) == 4 and r[2] not in ("Comarca", "")]
    print(f"table rows parsed: {len(p.rows)}, data rows: {len(data_rows)}")

    pairs = []  # (comarca, municipio_raw)
    for circ, entr, comarca, mun in data_rows:
        comarca = comarca.strip()
        if comarca.startswith("CAPITAL"):
            comarca = "CAPITAL"
        # Collapse extra foros into the seat comarca: "X (SEDE)" / "X - FORO ..." -> "X"
        comarca = re.sub(r"\s*\(SEDE\)\s*$", "", comarca)
        comarca = re.sub(r"\s*-\s*FORO .*$", "", comarca)
        for m in mun.split("\n"):
            m = re.sub(r"\s*\(.*?\)\s*", " ", m).strip()  # drop "(ANTIGA PALMARES)" etc.
            if m:
                pairs.append((comarca, m))

    comarcas = sorted({c for c, _ in pairs})
    print(f"distinct comarcas (Capital collapsed): {len(comarcas)}")

    # IBGE municipality names
    ibge = json.loads(baixar(URL_IBGE_MUNICIPIOS, "ibge_municipios.json").read_bytes())
    print(f"IBGE municipalities: {len(ibge)}")
    by_norm = {norm(m["nome"]): (str(m["id"]), m["nome"]) for m in ibge}

    assigned = {}  # ibge_code -> (municipio_ibge, comarca)
    unmatched = []
    conflicts = []
    for comarca, mun_raw in pairs:
        key = norm(mun_raw)
        key = ALIASES.get(key, key)
        hit = by_norm.get(key)
        if not hit:
            unmatched.append((comarca, mun_raw, key))
            continue
        code, nome = hit
        if code in assigned and assigned[code][1] != comarca:
            conflicts.append((nome, assigned[code][1], comarca))
        assigned[code] = (nome, comarca)

    print(f"assigned municipalities: {len(assigned)} / 295")
    if unmatched:
        print("UNMATCHED:")
        for c, m, k in unmatched:
            print(f"  comarca={c!r} municipio={m!r} norm={k!r}")
    if conflicts:
        print("CONFLICTS (municipality in 2 comarcas):")
        for n, a, b in conflicts:
            print(f"  {n}: {a} vs {b}")
    missing = [m["nome"] for m in ibge if str(m["id"]) not in assigned]
    if missing:
        print(f"IBGE municipalities NOT assigned ({len(missing)}): {missing}")

    # Display name for each comarca: proper-cased IBGE name of the seat municipality
    display = {}
    for com in comarcas:
        if com == "CAPITAL":
            display[com] = "Capital (Florianópolis)"
            continue
        hit = by_norm.get(ALIASES.get(norm(com), norm(com)))
        if hit:
            display[com] = hit[1]
        else:
            display[com] = com.title()
            print(f"WARNING: comarca name has no IBGE municipality match, using title-case: {com!r}")

    out = [
        {"codigo_ibge": code, "municipio": nome, "comarca": display[com]}
        for code, (nome, com) in sorted(assigned.items(), key=lambda kv: (display[kv[1][1]], kv[1][0]))
    ]
    (DADOS / "crosswalk.json").write_text(json.dumps(out, ensure_ascii=False, indent=1), encoding="utf-8")
    with open(BASE / "comarcas.csv", "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["codigo_ibge", "municipio", "comarca"])
        for row in out:
            w.writerow([row["codigo_ibge"], row["municipio"], row["comarca"]])
    print("wrote crosswalk.json / comarcas.csv")
    print("comarca list:", comarcas)


if __name__ == "__main__":
    main()
