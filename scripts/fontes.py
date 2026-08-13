#!/usr/bin/env python3
"""Caminhos do projeto e download dos dados de origem (TJSC e IBGE)."""
import gzip
import urllib.request
from pathlib import Path

BASE = Path(__file__).resolve().parent.parent
DADOS = BASE / "dados"

# Tabela oficial de composição das comarcas (Corregedoria-Geral da Justiça de SC).
# Este host não tem a proteção anti-bot de www.tjsc.jus.br.
URL_TJSC = "http://webcache.tjsc.jus.br/csp/wl/weblink.csp?MGWLPN=TJADM&SISTEMA=CGJ&VARIAVEL=PESQCOP"

# Malha municipal de SC (UF 42) em GeoJSON e nomes/códigos dos municípios.
URL_IBGE_MALHA = (
    "https://servicodados.ibge.gov.br/api/v3/malhas/estados/42"
    "?formato=application/vnd.geo%2Bjson&intrarregiao=municipio&qualidade=intermediaria"
)
URL_IBGE_MUNICIPIOS = "https://servicodados.ibge.gov.br/api/v1/localidades/estados/42/municipios"


def baixar(url: str, nome: str) -> Path:
    """Baixa `url` para dados/`nome`, se ainda não existir. Devolve o caminho."""
    DADOS.mkdir(exist_ok=True)
    destino = DADOS / nome
    if not destino.exists():
        print(f"baixando {nome} ...")
        req = urllib.request.Request(url, headers={"User-Agent": "mapa-comarcas-sc"})
        with urllib.request.urlopen(req, timeout=120) as r:
            raw = r.read()
        if raw[:2] == b"\x1f\x8b":  # a API do IBGE às vezes responde gzip
            raw = gzip.decompress(raw)
        destino.write_bytes(raw)
    return destino
