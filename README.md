# Mapa das comarcas de Santa Catarina em Excel

Planilha Excel com o mapa das **113 comarcas instaladas** do Tribunal de Justiça de Santa Catarina desenhado em **polígonos de verdade** — uma forma vetorial por comarca, com o limite geográfico real. Escolha uma situação na lista suspensa e a comarca é pintada no mapa automaticamente.

![Mapa das comarcas de SC](mapa-comarcas-sc-preview.png)

Não é imagem, nem mapa 3D do Excel, nem coroplético do Bing: cada comarca é um objeto do desenho (Freeform/`custGeom`), clicável, selecionável e colorível individualmente. O arquivo é único e não depende de internet, complemento ou serviço externo.

## Como usar

1. Baixe o [`mapa-comarcas-sc.xlsm`](mapa-comarcas-sc.xlsm).
2. Abra no Excel e clique em **Habilitar Conteúdo** na barra amarela (a macro é o que pinta o mapa).
   - Se o Windows tiver marcado o arquivo como vindo da internet: botão direito no arquivo → **Propriedades** → marque **Desbloquear** → OK.
3. Na aba **Comarcas**, escolha a **Situação** de cada comarca na lista suspensa. O mapa repinta na hora.

Para trocar as situações ou as cores, edite a tabela da aba **Listas** — a lista suspensa e o mapa acompanham. Acrescentar linhas novas também funciona.

### Abas do arquivo

| Aba | Conteúdo |
|---|---|
| **Mapa** | Os 113 polígonos + rótulo com o nome de cada comarca (caixas de texto, podem ser arrastadas) |
| **Comarcas** | Nº, comarca, situação (lista suspensa), cor resultante e municípios abrangidos |
| **Listas** | Tabela editável Situação → Cor (hex) que alimenta a lista suspensa e a pintura |

Preferindo colorir na mão, sem macro: clique na comarca → **Preenchimento**. Os nomes das formas são os nomes das comarcas, então o Painel de Seleção (Página Inicial → Localizar e Selecionar) lista as 113 por nome.

## Dados

- **Limites geográficos**: [malha municipal do IBGE](https://servicodados.ibge.gov.br/api/docs/malhas) (UF 42, qualidade intermediária). Os polígonos das comarcas são a união dos municípios que cada uma abrange, então as fronteiras internas de SC são as oficiais do IBGE.
- **Composição das comarcas**: [tabela de composição das comarcas](http://webcache.tjsc.jus.br/csp/wl/weblink.csp?MGWLPN=TJADM&SISTEMA=CGJ&VARIAVEL=PESQCOP) da Corregedoria-Geral da Justiça (TJSC).
- [`comarcas.csv`](comarcas.csv) traz o cruzamento pronto: código IBGE, município e comarca, para os 295 municípios de SC.

São **113 comarcas**, não 112: é o número de comarcas instaladas segundo o TJSC. Os seis foros da Capital e os foros extras de Blumenau e Joinville foram consolidados nas respectivas comarcas-sede, e os municípios de comarcas não instaladas ficam na comarca que os jurisdiciona.

## Regerando o arquivo

```bash
pip install -r requirements.txt

python scripts/parse_tjsc.py     # baixa TJSC + IBGE e monta o cruzamento município→comarca
python scripts/build_geoms.py    # une os municípios por comarca e projeta o mapa
python scripts/build_xlsx.py     # gera o mapa-comarcas-sc.xlsm
python scripts/preview.py        # PNG de conferência (opcional)
python scripts/verify_xlsx.py    # valida a estrutura do arquivo gerado (opcional)
```

Os downloads e arquivos intermediários vão para `dados/` (fora do controle de versão). O `parse_tjsc.py` valida que os 295 municípios foram atribuídos a exatamente uma comarca e falha alto se a composição do TJSC mudar de forma que não case com os nomes do IBGE — atualizar o mapa depois de uma mudança na divisão judiciária é só rodar o pipeline de novo.

### Como o arquivo é montado

Nenhuma biblioteca de Excel gera formas livres, então o pacote OOXML é escrito na mão:

- `build_geoms.py` dissolve os municípios por comarca (`shapely`), projeta em equiretangular com correção de cosseno e arredonda tudo numa grade inteira comum — vizinhas compartilham exatamente os mesmos vértices, sem frestas. Os rótulos são posicionados no *polo de inacessibilidade* de cada polígono (`shapely.ops.polylabel`), com desvio automático quando dois nomes colidem.
- `build_xlsx.py` escreve `xl/drawings/drawing1.xml` com um `<xdr:sp>` por comarca (`a:custGeom` com um sub-caminho por anel, ilhas incluídas), as três planilhas, a validação de dados e a formatação condicional.
- `ovba.py` constrói o `vbaProject.bin` do zero — Compound File Binary (OLE) + streams MS-OVBA com a compressão do formato — sem Excel e sem Windows. É a parte reaproveitável para quem precisa gerar XLSM com macro a partir de Python puro.

## Ressalvas

- A pintura automática depende de macro: em XLSX puro uma célula não consegue repintar uma forma. Quem não puder usar macro tem o hex da cor na coluna **Cor** e pinta manualmente.
- Testado no Excel para Windows. Em LibreOffice as formas e os dados aparecem, mas a macro VBA não roda.
- Rótulos de comarcas pequenas do litoral podem transbordar sobre a vizinha; são caixas de texto e podem ser arrastadas.

Correções na composição das comarcas, melhorias nos rótulos e relatos de problemas são bem-vindos via issue ou pull request.

## Licença

Código sob [licença MIT](LICENSE). Os dados de origem são públicos, do IBGE e do TJSC, e mantêm as condições de uso dessas instituições.

---

*English: Excel spreadsheet with a real polygon map of the 113 judicial districts (comarcas) of Santa Catarina, Brazil. Each district is an individual vector shape; picking a status from a dropdown recolors it automatically. Includes the Python pipeline that builds the file from IBGE municipal boundaries and the state court's district composition table — including a from-scratch `vbaProject.bin` writer (OLE Compound File + MS-OVBA).*
