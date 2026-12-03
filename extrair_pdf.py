"""Extrai os produtos do PDF de Resumo Técnico (Avant) para produtos.json + imagens/.

Uso:  py extrair_pdf.py "arquivo.pdf"
"""
import json
import re
import sys
from pathlib import Path

import pymupdf

PASTA = Path(__file__).parent
PASTA_IMG = PASTA / "imagens"

# Dados gerais da ATA (capa / cabeçalho do PDF)
ATA = {
    "orgao": "EXÉRCITO - COMANDO MILITAR DO OESTE (MS) – PE 60/2026",
    "validade": "18/11/2027",
    "integrador": "AVANT",
    "link_ata": "https://pncp.gov.br/app/editais/00394452000103/2026/015998",
}

BULLET = re.compile(r"^\s*(»|-)\s*")


def limpa(txt):
    return re.sub(r"\s+", " ", txt or "").strip()


def dentro(rect_a, rect_b, folga=2):
    """True se o centro de rect_a está dentro de rect_b."""
    cx = (rect_a[0] + rect_a[2]) / 2
    cy = (rect_a[1] + rect_a[3]) / 2
    return rect_b[0] - folga <= cx <= rect_b[2] + folga and rect_b[1] - folga <= cy <= rect_b[3] + folga


def parse_produto(txt):
    """'INTELBRAS\\nVIP 3230 D SC IA\\nPágina do Produto...' -> ('INTELBRAS', 'VIP 3230 D SC IA')"""
    linhas = []
    for l in txt.split("\n"):
        if l.strip().startswith("Página do Produto"):
            break
        linhas.append(l.strip())
    nome = limpa(" ".join(linhas))
    m = re.match(r"^(INTELBRAS)\s*-?\s*(.*)$", nome)
    if m:
        return "Intelbras", m.group(2).strip()
    return nome.split()[0].title(), nome


def parse_descricao(txt):
    titulo, bullets, inclusos = [], [], []
    modo = "titulo"
    for l in txt.split("\n"):
        l = l.strip()
        if not l:
            continue
        if re.match(r"^Acessórios?( Integrados)?:?$", l, re.I):
            modo = "inclusos"
            continue
        if modo == "inclusos":
            inclusos.append(l.lstrip(". ").strip())
        elif BULLET.match(l):
            modo = "bullets"
            bullets.append(BULLET.sub("", l))
        elif modo == "titulo":
            titulo.append(l)
        else:  # continuação do bullet anterior
            bullets[-1] += " " + l
    # junta palavras hifenizadas pela quebra de linha ("Hot- Swap" -> "Hot-Swap")
    bullets = [re.sub(r"(\w)- (\w)", r"\1-\2", limpa(b)) for b in bullets]
    return limpa(" ".join(titulo)), bullets, [limpa(i) for i in inclusos]


def salva_imagem(doc, page, xref, destino):
    smask = next((img[1] for img in page.get_images(full=True) if img[0] == xref), 0)
    pix = pymupdf.Pixmap(doc, xref)
    if smask:
        pix = pymupdf.Pixmap(pix, pymupdf.Pixmap(doc, smask))
    if pix.n - pix.alpha >= 4:  # CMYK -> RGB
        pix = pymupdf.Pixmap(pymupdf.csRGB, pix)
    pix.save(destino)


def main(pdf_path):
    doc = pymupdf.open(pdf_path)
    PASTA_IMG.mkdir(exist_ok=True)
    produtos, pulados = [], []

    for page in doc:
        tabs = page.find_tables().tables
        if not tabs:
            continue
        links = [l for l in page.get_links() if l.get("uri") and l["from"].width > 0]
        imagens = page.get_image_info(xrefs=True)
        tab = tabs[0]
        for row, dados in zip(tab.rows, tab.extract()):
            item = limpa(dados[0])
            if not item.isdigit():
                continue  # cabeçalho
            cel_prod = row.cells[1]
            marca, modelo = parse_produto(dados[1])
            titulo, bullets, inclusos = parse_descricao(dados[2])
            # valores: colunas não vazias após QNT
            valores = [limpa(v) for v in dados[4:] if limpa(v)]
            p = {
                "item": int(item),
                "marca": marca,
                "modelo": modelo,
                "titulo": titulo,
                "especificacoes": bullets,
                "inclusos": inclusos,
                "quantidade": limpa(dados[3]),
                "valor_unitario": valores[0],
                "valor_total": valores[-1],
            }
            # 1º link "Página do Produto" dentro da célula PRODUTO
            p_links = [l["uri"] for l in links if dentro(tuple(l["from"]), cel_prod)]
            p["url_produto"] = next((u for u in p_links if "backend." not in u and not u.lower().endswith(".pdf")), None)
            p["url_datasheet"] = next((u for u in p_links if u.lower().endswith(".pdf")), None)
            # foto do produto dentro da célula
            img = next((i for i in imagens if dentro(i["bbox"], cel_prod)), None)
            if img:
                destino = PASTA_IMG / f"item_{p['item']:02d}.png"
                salva_imagem(doc, page, img["xref"], str(destino))
                p["imagem"] = str(destino.relative_to(PASTA))
            if marca != "Intelbras":
                pulados.append(f"{item} ({marca} {modelo})")
                continue
            produtos.append(p)

    produtos.sort(key=lambda p: p["item"])
    saida = PASTA / "produtos.json"
    saida.write_text(json.dumps({"ata": ATA, "produtos": produtos}, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"{len(produtos)} produtos Intelbras salvos em {saida.name}")
    if pulados:
        print("Pulados (outra marca):", ", ".join(pulados))
    sem = [p["item"] for p in produtos if not p.get("imagem") or not p.get("url_produto")]
    if sem:
        print("ATENÇÃO - itens sem imagem ou link:", sem)


if __name__ == "__main__":
    main(sys.argv[1])
