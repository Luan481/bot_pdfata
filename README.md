# Bot PDF → Catálogo de ATAs (Intelbras)

Lê um PDF de **Resumo Técnico de ATA de Registro de Preços** (formato Avant Tecnologia) e cria **um slide por produto Intelbras** dentro do `modelo catalogo.pptm`, no mesmo padrão dos slides já cadastrados.

Cada slide gerado contém:
- órgão / pregão e o título do produto;
- Marca, Modelo, Valor Unitário, Valor Total, Item, Quantidade, Integrador e Validade da ATA;
- Especificações técnicas e, quando houver, os **Itens inclusos** (acessórios);
- foto do produto (extraída do PDF);
- QR code clicável para a página do produto;
- link **"Visualizar ATA"** (PNCP).

---

## Arquivos da pasta

| Arquivo / pasta | O que é |
|---|---|
| `extrair_pdf.py` | **Passo 1**: lê o PDF e gera `produtos.json` + fotos em `imagens/` |
| `gerar_slides.py` | **Passo 2**: cria os slides no `modelo catalogo.pptm` |
| `produtos.json` | Dados extraídos do PDF (dá para conferir e corrigir à mão) |
| `imagens/` | Fotos dos produtos (`item_01.png`, `item_02.png`, …) |
| `qrcodes/` | QR codes gerados para cada produto |
| `modelo catalogo.pptm` | O catálogo que recebe os novos slides |
| `modelo catalogo - backup AAAA-MM-DD.pptm` | Backup automático, feito antes de qualquer alteração |

---

## Pré-requisitos (só na primeira vez)

1. **Windows com PowerPoint instalado** (o bot controla o PowerPoint para manter a formatação do modelo).
2. **Python 3** instalado. Para conferir, abra o PowerShell e digite:
   ```powershell
   py --version
   ```
   Se aparecer `Python 3.x.x`, está ok.
3. **Bibliotecas** do bot:
   ```powershell
   py -m pip install pymupdf pywin32 "qrcode[pil]"
   ```

---

## Passo a passo

### 1. Coloque os arquivos na pasta
Copie para a pasta `botpdfata`:
- o PDF da ATA (ex.: `Resumo Tecnico_ARP_....pdf`);
- o `modelo catalogo.pptm` (se ainda não estiver lá).

### 2. Abra o PowerShell na pasta
No Explorador de Arquivos, abra a pasta `botpdfata`, clique na barra de endereço, digite `powershell` e aperte **Enter**.

### 3. Ajuste os dados da ATA (somente para um PDF novo)
Abra `extrair_pdf.py` num editor (Bloco de Notas ou VS Code) e edite o bloco `ATA` no topo do arquivo com os dados da capa e do cabeçalho do PDF:

```python
ATA = {
    "orgao": "EXÉRCITO - COMANDO MILITAR DO OESTE (MS) – PE 60/2026",  # faixa verde do slide
    "validade": "18/11/2027",                                          # Validade ATA
    "integrador": "AVANT",                                             # Integrador
    "link_ata": "https://pncp.gov.br/app/editais/00394452000103/2026/015998",  # "Visualizar ATA"
}
```

### 4. Extraia os produtos do PDF
```powershell
py -X utf8 extrair_pdf.py "Resumo Tecnico_ARP_Exercito CMO MS_Validade_2027_v26112026 1.pdf"
```
Use o nome do seu PDF, **entre aspas**. Saída esperada:
```
43 produtos Intelbras salvos em produtos.json
Pulados (outra marca): 44 (Grandstream GRANDSTREAM + TP-LINK GSC3518HS + POE380S)
```
- Produtos de outras marcas são **pulados** automaticamente.
- Se aparecer `ATENÇÃO - itens sem imagem ou link`, confira esses itens no PDF.

### 5. Confira o `produtos.json` (recomendado)
Abra o `produtos.json` e confira modelo, valores e quantidades. Se algo estiver errado, **corrija direto no arquivo** e salve. O passo 6 usa o que estiver nele. Exemplo de um item:
```json
{
  "item": 7,
  "marca": "Intelbras",
  "modelo": "VIP 3230 D SC IA",
  "titulo": "CÂMERA IP DOME SÉRIE 3000 SUPER COLOR COM IA",
  "especificacoes": ["Resolução 2MP", "Tecnologia Super Color", "...", "Garantia: 12 meses"],
  "inclusos": [],
  "quantidade": "24",
  "valor_unitario": "R$ 1.130,00",
  "valor_total": "R$ 27.120,00",
  "url_produto": "https://www.intelbras.com/pt-br/...",
  "imagem": "imagens\\item_07.png"
}
```
> Dica: nas especificações, o que vem depois de `:` fica em **negrito** no slide (ex.: `Garantia: **12 meses**`).

Também dá para trocar uma foto: substitua o arquivo em `imagens/` (mesmo nome) por uma imagem melhor.

### 6. Feche o catálogo no PowerPoint
O `modelo catalogo.pptm` **precisa estar fechado**. Se estiver aberto, o bot avisa e não faz nada.

### 7. Gere os slides
```powershell
py -X utf8 gerar_slides.py
```
Saída esperada:
```
Backup: modelo catalogo - backup 2026-12-03.pptm
  slide 26: item 1 - DEFENSE IA 4.0
  ...
OK: 43 slides inseridos (91 -> 134).
```
Os slides entram no **final da seção ATAS FEDERAIS**, logo antes do divisor **"ATAS ESTADUAIS"**, na ordem dos itens.

### 8. Revise no PowerPoint
Abra o `modelo catalogo.pptm` e confira os novos slides. Teste um QR code com o celular e clique em "Visualizar ATA".

---

## Opções extras

**Testar numa cópia antes** (não mexe no catálogo original):
```powershell
Copy-Item "modelo catalogo.pptm" "teste.pptm"
py -X utf8 gerar_slides.py --arquivo "teste.pptm"
```

**Gerar imagens (PNG) dos slides criados** para revisar rapidamente:
```powershell
py -X utf8 gerar_slides.py --preview "previas"
```
As imagens ficam na pasta `previas/` (`slide_026.png`, `slide_027.png`, …).

As duas opções podem ser usadas juntas.

---

## Como desfazer
1. Feche o PowerPoint.
2. Apague (ou renomeie) o `modelo catalogo.pptm`.
3. Renomeie `modelo catalogo - backup AAAA-MM-DD.pptm` para `modelo catalogo.pptm`.

> O backup é criado **uma vez por dia**. Se rodar o bot mais de uma vez no mesmo dia, o backup continua sendo o da primeira execução.

---

## Problemas comuns

| Mensagem / sintoma | Solução |
|---|---|
| `Feche o 'modelo catalogo.pptm' no PowerPoint e rode de novo.` | Feche o arquivo no PowerPoint (veja também se não ficou aberto em segundo plano) |
| `Os slides desta ATA já existem no catálogo. Nada foi alterado.` | Proteção contra duplicar: já existe slide com o mesmo texto de `orgao`. Para refazer, restaure o backup primeiro |
| `Slide com o texto 'ATAS ESTADUAIS' não encontrado` | O divisor da seção estadual foi renomeado ou removido do catálogo |
| `KeyError: 'TextBox 20'` (ou outro nome de forma) | O slide-modelo mudou. Veja "Limitações" abaixo |
| `py` não é reconhecido | Instale o Python em python.org marcando a opção **"Add python.exe to PATH"** |
| Acentos estranhos no terminal | Rode sempre com `py -X utf8 ...` |
| Texto muito longo no slide | O bot reduz a fonte sozinho (até 10 pt). Se preferir, encurte as especificações no `produtos.json` e gere de novo (restaurando o backup antes) |

---

## Limitações (leia antes de usar com outro PDF)

- Feito para PDFs no **formato Avant** "Resumo Técnico", com a tabela `ITEM | PRODUTO | DESCRIÇÃO DO PRODUTO | QNT | VALOR UNITÁRIO | VALOR TOTAL`. Outros layouts podem não ser lidos corretamente: confira sempre o `produtos.json`.
- Os slides sempre entram na seção **ATAS FEDERAIS**. Para estaduais ou municipais, é preciso mudar no `gerar_slides.py` o texto do divisor procurado (`"ATAS ESTADUAIS"`) e o slide-modelo.
- O visual vem de dois slides do catálogo, configurados no topo do `gerar_slides.py`:
  - `SLIDE_BASE_FEDERAL = 4`: slide federal usado como modelo (switch SC 3570);
  - `SLIDE_BASE_LINKS = 44`: slide de onde é copiado o "Visualizar ATA".

  Se esses slides mudarem de posição no catálogo, atualize esses números.
- A qualidade das fotos depende do PDF (normalmente são imagens pequenas).
