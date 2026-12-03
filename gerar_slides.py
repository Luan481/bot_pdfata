"""Gera os slides dos produtos (produtos.json) dentro do 'modelo catalogo.pptm'.

Uso:  py gerar_slides.py [--preview PASTA]

- Faz backup do .pptm antes de alterar.
- Base visual: slide federal (slide 4, SC 3570) + QR/"Visualizar ATA" no padrão do slide 44.
- Insere os slides no fim da seção ATAS FEDERAIS (antes do divisor ATAS ESTADUAIS).
O arquivo .pptm precisa estar FECHADO no PowerPoint.
"""
import json
import shutil
import sys
import time
from datetime import date
from pathlib import Path

import qrcode
import win32com.client

PASTA = Path(__file__).parent.resolve()
PPTM = PASTA / "modelo catalogo.pptm"
PASTA_QR = PASTA / "qrcodes"

SLIDE_BASE_FEDERAL = 4    # slide federal usado como modelo visual
SLIDE_BASE_LINKS = 44     # slide com o grupo "Visualizar ATA"

VERDE = 0x06 + 0xCB * 256 + 0x3F * 65536   # RGB(06,CB,3F) no formato BGR do Office
FONTE = "Aptos"

# área segura para o texto (pontos) e caixa da foto
LIMITE_TEXTO = 505
FOTO_MAX_DIREITA = 690     # moldura do QR começa em ~697
QR_POS = (717.0, 264.0, 77.0, 77.0)  # mesma posição do QR sobreposto no slide 44


def achar_slide(pres, texto):
    for i in range(1, pres.Slides.Count + 1):
        for sh in pres.Slides(i).Shapes:
            if sh.HasTextFrame and sh.TextFrame.HasText and sh.TextFrame.TextRange.Text.strip() == texto:
                return i
    raise RuntimeError(f"Slide com o texto '{texto}' não encontrado")


def colar(slide, tentativas=5):
    for _ in range(tentativas):
        try:
            return slide.Shapes.Paste()(1)
        except Exception:
            time.sleep(0.5)
    raise RuntimeError("Falha ao colar forma da área de transferência")


def montar_base(pres):
    """Slide federal limpo + grupo 'Visualizar ATA' copiado do slide 44."""
    base = pres.Slides(SLIDE_BASE_FEDERAL).Duplicate()(1)
    base.MoveTo(pres.Slides.Count)
    pres.Slides(SLIDE_BASE_LINKS).Shapes("Group 19").Copy()
    grp = colar(base)
    grp.Name = "Visualizar ATA"
    grp.Left, grp.Top = 59.0, 469.0
    # limpa anotações herdadas
    try:
        base.NotesPage.Shapes.Placeholders(2).TextFrame.TextRange.Text = ""
    except Exception:
        pass
    return base


def linhas_texto(p, ata):
    """Lista de (texto, estilo). estilo: 'kv' (rótulo normal + valor negrito), 'titulo', 'normal', 'vazio'."""
    L = [
        ("Marca: |" + p["marca"], "kv"),
        ("Modelo: |" + p["modelo"], "kv"),
        ("Valor Unitário: |" + p["valor_unitario"], "kv"),
        ("Valor Total |" + p["valor_total"], "kv"),
        ("Item: |" + str(p["item"]), "kv"),
        ("Quantidade: |" + p["quantidade"], "kv"),
        ("", "vazio"),
        ("Integrador: |" + ata["integrador"], "kv"),
        ("Validade ATA: |" + ata["validade"], "kv"),
        ("", "vazio"),
        ("Especificações técnicas", "titulo"),
    ]
    for s in p["especificacoes"]:
        if ":" in s:
            rot, val = s.split(":", 1)
            L.append((f"{rot}: |{val.strip()}", "kv"))
        else:
            L.append((s, "normal"))
    if p["inclusos"]:
        L.append(("Itens inclusos", "titulo2"))
        L += [(i, "normal") for i in p["inclusos"]]
    return L


def preencher_texto(shape, linhas):
    tr = shape.TextFrame.TextRange
    tr.Text = "\r".join(t.replace("|", "") for t, _ in linhas)
    tr.Font.Name = FONTE
    tr.Font.Bold = 0
    tr.ParagraphFormat.SpaceAfter = 0
    tr.ParagraphFormat.SpaceBefore = 0
    for i, (t, estilo) in enumerate(linhas, start=1):
        par = tr.Paragraphs(i)
        if estilo == "kv":
            n_rot = len(t.split("|", 1)[0])
            if len(t) - 1 > n_rot:
                par.Characters(n_rot + 1, len(t) - 1 - n_rot).Font.Bold = -1
        elif estilo in ("titulo", "titulo2"):
            par.Font.Bold = -1
            par.Font.Color.RGB = VERDE
            par.ParagraphFormat.LineRuleAfter = 0
            par.ParagraphFormat.SpaceAfter = 6
            if estilo == "titulo2":
                par.ParagraphFormat.LineRuleBefore = 0
                par.ParagraphFormat.SpaceBefore = 12


def base_texto(shape):
    tr = shape.TextFrame.TextRange
    return tr.BoundTop + tr.BoundHeight


def ajustar_fonte(shape):
    for tam in (14, 13, 12, 11, 10):
        shape.TextFrame.TextRange.Font.Size = tam
        if base_texto(shape) <= LIMITE_TEXTO:
            break
    return tam


def colocar_foto(slide, img_path, caixa, shape_texto):
    """Insere a foto na caixa original, afastando para a direita se o texto invadir."""
    left, top, w, h = caixa
    tr = shape_texto.TextFrame.TextRange
    direita_texto = 0
    for i in range(1, tr.Lines().Count + 1):
        ln = tr.Lines(i)
        if ln.Text.strip() and ln.BoundTop < top + h and ln.BoundTop + ln.BoundHeight > top:
            direita_texto = max(direita_texto, ln.BoundLeft + ln.BoundWidth)
    if direita_texto + 10 > left:
        left = direita_texto + 10
        w = h = min(h, FOTO_MAX_DIREITA - left)
        top = top + (caixa[3] - h) / 2
    pic = slide.Shapes.AddPicture(str(img_path), 0, -1, left, top)
    pic.LockAspectRatio = -1
    escala = min(w / pic.Width, h / pic.Height)
    pic.Width = pic.Width * escala
    pic.Left = left + (w - pic.Width) / 2
    pic.Top = top + (h - pic.Height) / 2
    pic.Name = "Foto Produto"
    return pic


def gerar_qr(url, destino):
    qr = qrcode.QRCode(border=1, box_size=10, error_correction=qrcode.constants.ERROR_CORRECT_M)
    qr.add_data(url)
    qr.make(fit=True)
    qr.make_image(fill_color="black", back_color="white").save(destino)


def set_link(shape, url):
    shape.ActionSettings(1).Hyperlink.Address = url


def preencher_slide(slide, p, ata):
    sh = {s.Name: s for s in slide.Shapes}
    sh["TextBox 2"].TextFrame.TextRange.Text = ata["orgao"]
    sh["Rectangle 17"].TextFrame.TextRange.Text = p["titulo"]

    txt = sh["TextBox 20"]
    preencher_texto(txt, linhas_texto(p, ata))
    ajustar_fonte(txt)

    # foto: substitui a "Picture 2" do modelo
    foto_antiga = sh["Picture 2"]
    caixa = (foto_antiga.Left, foto_antiga.Top, foto_antiga.Width, foto_antiga.Height)
    foto_antiga.Delete()
    if p.get("imagem"):
        colocar_foto(slide, PASTA / p["imagem"], caixa, txt)

    # QR da página do produto, sobre a moldura (Picture 4)
    if p.get("url_produto"):
        set_link(sh["Picture 4"], p["url_produto"])
        qr_png = PASTA_QR / f"item_{p['item']:02d}.png"
        gerar_qr(p["url_produto"], qr_png)
        qr = slide.Shapes.AddPicture(str(qr_png), 0, -1, *QR_POS)
        qr.Name = "QR Produto"
        set_link(qr, p["url_produto"])

    # Visualizar ATA: link + posição logo abaixo do texto
    grp = sh["Visualizar ATA"]
    for g in grp.GroupItems:
        set_link(g, ata["link_ata"])
    grp.Top = min(max(base_texto(txt) + 6, 469.0), 512.0)


def main():
    preview = None
    if "--preview" in sys.argv:
        preview = Path(sys.argv[sys.argv.index("--preview") + 1]).resolve()
        preview.mkdir(parents=True, exist_ok=True)

    global PPTM
    if "--arquivo" in sys.argv:  # para testar numa cópia
        PPTM = Path(sys.argv[sys.argv.index("--arquivo") + 1]).resolve()

    dados = json.loads((PASTA / "produtos.json").read_text(encoding="utf-8"))
    ata, produtos = dados["ata"], dados["produtos"]
    PASTA_QR.mkdir(exist_ok=True)

    backup = PPTM.with_name(f"{PPTM.stem} - backup {date.today():%Y-%m-%d}.pptm")
    if not backup.exists():
        shutil.copy2(PPTM, backup)
        print("Backup:", backup.name)

    app = win32com.client.Dispatch("PowerPoint.Application")
    for pr in app.Presentations:
        if Path(pr.FullName).resolve() == PPTM:
            raise SystemExit("Feche o 'modelo catalogo.pptm' no PowerPoint e rode de novo.")
    pres = app.Presentations.Open(str(PPTM), False, False, False)
    try:
        # proteção contra rodar duas vezes
        for s in pres.Slides:
            for shp in s.Shapes:
                if shp.HasTextFrame and shp.TextFrame.HasText and shp.TextFrame.TextRange.Text.strip() == ata["orgao"]:
                    raise SystemExit("Os slides desta ATA já existem no catálogo. Nada foi alterado.")

        total_antes = pres.Slides.Count
        base = montar_base(pres)
        destino = achar_slide(pres, "ATAS ESTADUAIS")
        novos = []
        for k, p in enumerate(produtos):
            s = base.Duplicate()(1)
            preencher_slide(s, p, ata)
            s.MoveTo(destino + k)
            novos.append(s.SlideID)
            print(f"  slide {destino + k}: item {p['item']} - {p['modelo']}")
        base.Delete()
        pres.Save()
        print(f"OK: {len(produtos)} slides inseridos ({total_antes} -> {pres.Slides.Count}).")

        if preview:
            for sid in novos:
                s = pres.Slides.FindBySlideID(sid)
                s.Export(str(preview / f"slide_{s.SlideIndex:03d}.png"), "PNG", 1600, 900)
            print("Prévias em", preview)
    finally:
        pres.Close()


if __name__ == "__main__":
    main()
