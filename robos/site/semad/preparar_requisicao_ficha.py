# -*- coding: utf-8 -*-
"""
Prepara as requisições para a API de IA (fichas sem padronização) - DFAD/SEMAD

Uso:  python preparar_requisicao.py "C:\\caminho\\arquivo.pdf" "C:\\Automacoes\\temp" "nome-do-modelo"
- Converte as páginas do PDF em imagens e grava 1 arquivo JSON (corpo da requisição) por lote.
- NÃO chama a API: quem faz a requisição HTTP é o Power Automate Desktop.
Saída (stdout, 1 linha JSON):
  {"ok": true, "paginas": N, "lotes": ["C:\\...\\lote_1.json", ...]}
  {"ok": false, "erro": "mensagem"}
"""
import sys, os, io, json, base64, glob

MAX_PAGINAS = 300        # trava de custo

# Modelo usado quando o lote tem página ESCANEADA/FOTO (letra de mão). As páginas digitais usam o
# modelo que vem do PAD (variável Modelo, normalmente o gpt-6-luna, mais barato).
# Deixe "" para usar sempre o modelo do PAD.
MODELO_ESCANEADO = "gpt-6-sol"
PAGINAS_POR_LOTE = 6     # páginas "principais" por requisição
PAGINAS_CONTEXTO = 2     # páginas extras depois do lote, só para completar fichas que continuam

CAMPOS = ["organizacao", "termo_fomento", "num_sequencial", "responsavel", "cpf", "data_nasc",
          "endereco", "bairro", "cep", "ddd", "celular", "observacao", "nota", "microchip",
          "data_cirurgia", "nome_animal", "especie", "idade", "exame_risco", "veterinario", "crmv",
          "foto", "assinatura_tutor", "assinatura_veterinario"]

# Schema estrito: obriga a IA a devolver TODAS as chaves em toda ficha (sem isso o PAD quebra
# quando falta uma propriedade).
FORMATO_RESPOSTA = {
    "type": "json_schema",
    "json_schema": {
        "name": "fichas",
        "strict": True,
        "schema": {
            "type": "object",
            "additionalProperties": False,
            "required": ["fichas"],
            "properties": {
                "fichas": {
                    "type": "array",
                    "items": {
                        "type": "object",
                        "additionalProperties": False,
                        "required": CAMPOS,
                        "properties": {c: {"type": "string"} for c in CAMPOS},
                    },
                }
            },
        },
    },
}
DPI = 110                # páginas digitais
DPI_ESCANEADA = 150      # páginas escaneadas (sem texto) - mais nitidez para letra de mão
DPI_RECORTES = 180      # renderizacao de detalhes em documentos escaneados
MAX_LADO_FOTO = 2000     # limite do maior lado quando a página é uma foto (controla custo)

PROMPT = """Você extrai dados de fichas de castração de animais (cães e gatos) enviadas por ONGs.
As imagens são páginas de um PDF. Cada página pode ter zero, uma ou várias fichas; ignore capas,
resumos e páginas sem ficha de animal.

Responda APENAS com JSON válido no formato:
{"fichas": [ { ...uma ficha... }, ... ]}

Cada ficha deve ter EXATAMENTE estas chaves, todas com texto:
organizacao, termo_fomento, num_sequencial, responsavel, cpf, data_nasc, endereco, bairro, cep, ddd,
celular, observacao, nota, microchip, data_cirurgia, nome_animal, especie, idade, exame_risco,
veterinario, crmv, foto, assinatura_tutor, assinatura_veterinario

Regras sobre páginas:
- Uma ficha pode ocupar MAIS DE UMA página (ex.: cadastro + declaração/termo assinado do mesmo
  animal). Junte numa ficha só tudo o que for do mesmo animal/tutor.
- Gere fichas APENAS para animais cuja primeira página (o cadastro) está entre as páginas
  PRINCIPAIS. Páginas de CONTEXTO servem só para completar fichas que começaram nas principais
  (ex.: assinaturas e microchip da declaração). Não gere ficha nova a partir de página de contexto.
- Se a primeira página principal for a continuação (declaração) de um animal cujo cadastro está
  antes deste lote, ignore essa página.
- Ignore páginas em branco, capas e resumos.
- IMPORTANTE: algumas ONGs não têm "cadastro" separado. Um "Termo de autorização", "Termo de
  responsabilidade" ou "Declaração" que traga os DADOS DO TUTOR e/ou DO ANIMAL (nome, CPF,
  endereço, espécie etc.) É a ficha daquele animal: gere a ficha a partir dele. Só trate um termo
  como "continuação" quando a página anterior for o cadastro do MESMO animal/tutor.
- Páginas podem ser FOTOS de celular da folha (com fundo, prancheta, sombra, inclinação). Leia a
  folha que aparece na foto normalmente. Quando vierem duas versões giradas da mesma folha,
  extraia a ficha UMA vez só, usando a versão legível.

Regras sobre os campos:
- Quando a página tiver "Texto digital", use esse texto para a grafia EXATA de nomes, números,
  datas e acentos (ex.: "KAUÃ", não "KAÜ"). Use a imagem para foto, assinaturas e para páginas
  escaneadas (sem texto digital).
- Copie os valores como estão escritos; não invente nem complete dados.
- Quando a informação não estiver na ficha (campo em branco ou inexistente), escreva
  "Não informado". Nunca deixe vazio. (Exceção: foto e assinaturas, que seguem as regras próprias abaixo.)
- Antes de responder, releia cada campo numérico (CPF/RG, telefone, microchip e CRMV) na imagem de
  detalhe mais nítida, comparando com a página inteira. Não deduza dígitos pelo contexto.
  Compare as leituras do mesmo campo quando houver várias imagens. Se não forem concordantes,
  ou se um dígito puder ser dois diferentes (por exemplo 3/8 ou 1/7), use "(?)" no trecho incerto.
  Nunca corrija um CPF para fazê-lo passar no cálculo dos dígitos verificadores; copie o documento.
  Não confunda o telefone, CNPJ ou endereço impresso da clínica com os dados do tutor.
- Recortes ampliados, faixas sobrepostas e rotações são vistas da MESMA página; use a relação com
  a visão geral para associar cada campo à ficha correta, sem criar uma ficha por imagem.
- Letra de mão: leia com calma, letra por letra. Se uma palavra ou número estiver ilegível,
  escreva o que conseguir ler e marque o trecho duvidoso com "(?)". Ex.: "Fátima L(?)cia de Oliveira".
- organizacao: nome COMPLETO da ONG/entidade que emitiu a ficha (como no logotipo ou cabeçalho,
  por extenso, sem siglas). Use o mesmo nome em todas as fichas do mesmo documento.
- termo_fomento: número do termo/convênio (ex.: "1371000016/2025").
- num_sequencial: o número da ficha/cadastro, qualquer que seja o nome do campo ("Nº Sequencial",
  "Nº ficha", "Ficha nº", "Nº atendimento", "Nº"), mesmo que preenchido à mão. Se a ficha de
  cadastro não tiver campo com rótulo, mas tiver um número de contagem escrito em destaque NA
  PRÓPRIA FICHA (ex.: um "91" grande num quadro), use esse número. Não use números soltos de
  páginas de declaração/termo separadas, nem o "Nº" do endereço.
- responsavel: tutor ou responsável pelo animal (não confundir com o veterinário ou a clínica).
- cpf: CPF do responsável no formato 000.000.000-00. Se não houver CPF mas houver RG, coloque o RG
  com o prefixo "RG " (ex.: "RG MG-8.981.353"). Não use CPF/RG de veterinário, clínica ou ONG.
- endereco: rua, número e complemento, com a cidade se aparecer; o bairro vai só em "bairro".
  Nomes de rua, bairro e cidade escritos à mão: copie o que está escrito, sem trocar por um nome
  "parecido" mais conhecido. Se não tiver certeza, marque com "(?)".
- cep: só os 8 dígitos. ddd: só os 2 dígitos. celular: só os dígitos, sem o DDD.
- observacao: texto do campo de observações, se houver.
- nota: nota de avaliação do atendimento (0 a 10), só o número.
- microchip: só os dígitos do microchip. Ele costuma estar numa ETIQUETA/ADESIVO com código de
  barras, que pode ficar em QUALQUER lugar da página (inclusive no canto superior, longe dos
  campos). O número tem 15 dígitos e fica impresso logo abaixo das barras. Procure em toda a página.
- exame_risco: resposta sobre exame de risco cirúrgico / pré-operatório ("Sim" ou "Não").
- especie: "Cão" ou "Gato" (inclusive para fêmeas).
- Datas (data_nasc, data_cirurgia) no formato dd/mm/aaaa.
- data_cirurgia: data da cirurgia; se a ficha não tiver esse campo, use a data do
  atendimento/termo assinado (ex.: "17 de junho de 2025" vira "17/06/2025").
- Nomes de pessoas (responsavel, veterinario): troque "_" por espaço e remova hífens ou pontuação
  soltos no fim. Ex.: "Adriano_Pedreira_Luciano-" vira "Adriano Pedreira Luciano".
- crmv: número do CRMV; se a UF aparecer, use o formato "MG-12345", senão só o número.
- foto: "Sim" se houver uma foto do animal na ficha; "Não" se o espaço da foto estiver vazio ou
  não houver foto.
- assinatura_tutor e assinatura_veterinario: "Sim" se houver assinatura (traço, rubrica ou
  imagem) no lugar correspondente; "Não" se o espaço estiver vazio ou só com a linha impressa.
  Para assinatura_veterinario, a regra é diferente: o documento precisa ter ASSINATURA (traço ou
  rubrica feito à mão, mesmo pequeno e por cima do carimbo) E CARIMBO (nome e CRMV). Responda:
  "Sim" = assinatura e carimbo; "Só carimbo" = carimbo sem nenhum traço de assinatura;
  "Só assinatura" = assinatura sem carimbo; "Não" = nenhum dos dois. Olhe com atenção: a rubrica
  costuma ser um traço discreto cruzando ou contornando o carimbo.
  foto e assinatura_tutor são SEMPRE "Sim" ou "Não"; assinatura_veterinario usa os 4 valores acima.
  Nunca deixe esses campos vazios.
- Se não houver nenhuma ficha nas páginas, responda {"fichas": []}."""


def saida(obj):
    print(json.dumps(obj, ensure_ascii=True))
    sys.exit(0)


def _b64(pil_img, qualidade=86, subamostragem=0):
    buf = io.BytesIO()
    pil_img.convert("RGB").save(buf, "JPEG", quality=qualidade, subsampling=subamostragem)
    return base64.b64encode(buf.getvalue()).decode()


def _tipo_imagem(doc, xref):
    """'papel' = folha/ficha (fundo branco, quase sem cor); 'foto' = fotografia colorida; '' = indefinido."""
    from PIL import Image, ImageStat
    im = Image.open(io.BytesIO(doc.extract_image(xref)["image"])).convert("RGB")
    im.thumbnail((200, 200))
    cinza = im.convert("L").histogram()
    branco = sum(cinza[201:]) / max(1, sum(cinza))
    saturacao = ImageStat.Stat(im.convert("HSV")).mean[1]
    if branco >= 0.75 and saturacao < 25:
        return "papel"
    if branco < 0.5 and saturacao > 30:
        return "foto"
    return ""


def pagina_com_foto_oculta(doc, page):
    """Página com a FICHA (papel) e uma FOTO do animal/tutor lado a lado: devolve a página com a foto
    coberta por um bloco cinza. A foto não tem dados para extrair, pode ser barrada pelo filtro de
    conteúdo da IA (animal sedado parece morto) e mostra o rosto do tutor (LGPD)."""
    from PIL import Image, ImageDraw
    try:
        infos = [i for i in page.get_image_info(xrefs=True) if i.get("xref")]
        area = page.rect.width * page.rect.height
        grandes = [i for i in infos if (i["bbox"][2] - i["bbox"][0]) * (i["bbox"][3] - i["bbox"][1]) / area >= 0.05]
        tipos = [_tipo_imagem(doc, i["xref"]) for i in grandes]
        if "papel" not in tipos or "foto" not in tipos:
            return None
        pix = page.get_pixmap(dpi=DPI_ESCANEADA)
        img = Image.open(io.BytesIO(pix.tobytes("png"))).convert("RGB")
        esc = DPI_ESCANEADA / 72
        desenho = ImageDraw.Draw(img)
        for inf, t in zip(grandes, tipos):
            if t == "foto":
                x0, y0, x1, y1 = (v * esc for v in inf["bbox"])
                desenho.rectangle([x0, y0, x1, y1], fill=(200, 200, 200))
        return [(_b64(img), "página inteira (FOTO DO ANIMAL OCULTADA)")]
    except Exception:
        return None


def _imagens_base(doc, page, tem_texto):
    """Devolve a lista de (base64, descricao) que representam a página.
    - Página digital: renderiza a página normalmente.
    - Página escaneada/foto:
      * se a página for basicamente UMA foto: manda a foto original (resolução cheia, sem margens);
        se estiver deitada, manda as duas versões giradas.
      * se a página tiver VÁRIAS imagens (ex.: slide com foto do tutor + foto da ficha): manda a
        visão geral da página E cada imagem em resolução original, para a letra de mão ficar legível.
    """
    from PIL import Image
    pagina = [(base64.b64encode(page.get_pixmap(dpi=DPI if tem_texto else DPI_ESCANEADA)
                                .tobytes("jpeg", jpg_quality=75)).decode(), "página inteira")]
    if tem_texto:
        return pagina
    oculta = pagina_com_foto_oculta(doc, page)
    if oculta:
        return oculta
    area_pag = page.rect.width * page.rect.height
    conteudo = []
    for inf in page.get_image_info(xrefs=True):
        if not inf.get("xref"):
            continue
        x0, y0, x1, y1 = inf["bbox"]
        frac = (x1 - x0) * (y1 - y0) / area_pag
        if 0.08 <= frac <= 0.95 and min(inf["width"], inf["height"]) >= 500:
            conteudo.append(inf)
    try:
        fotos = []
        for inf in conteudo:
            foto = Image.open(io.BytesIO(doc.extract_image(inf["xref"])["image"]))
            foto.thumbnail((MAX_LADO_FOTO, MAX_LADO_FOTO))
            fotos.append(foto)
        if len(fotos) == 1 and len(conteudo) == 1:
            foto = fotos[0]
            if foto.width > foto.height * 1.15:   # foto claramente deitada
                return [(_b64(foto.rotate(-90, expand=True)), "foto da folha girada para a direita"),
                        (_b64(foto.rotate(90, expand=True)), "foto da folha girada para a esquerda")]
            return [(_b64(foto), "foto da folha em resolução original")]
        if fotos:
            return pagina + [(_b64(f), f"imagem {k + 1} da página em resolução original (ampliada)")
                             for k, f in enumerate(fotos)]
    except Exception:
        pass  # se não der para extrair, fica só a renderização normal
    return pagina


def mascarar_fotos(img, protegidas=(), conservador=False):
    """Procura FOTOS coloridas dentro de uma página escaneada (ex.: foto do animal no meio da ficha)
    e cobre cada uma com um bloco cinza. Devolve (imagem, quantidade de fotos cobertas).
    Fotos não têm dados para extrair e podem ser barradas pelo filtro de conteúdo da IA."""
    from PIL import Image, ImageDraw
    img = img.convert("RGB")
    W, H = img.size
    gw = 120
    gh = max(1, round(H * gw / W))
    peq = img.resize((gw, gh), Image.BOX)
    lum = peq.convert("L").load()
    sat = peq.convert("HSV").split()[1].load()
    escuro = [[lum[x, y] < 170 for x in range(gw)] for y in range(gh)]
    visto = [[False] * gw for _ in range(gh)]
    caixas = []
    for y0 in range(gh):
        for x0 in range(gw):
            if not escuro[y0][x0] or visto[y0][x0]:
                continue
            pilha = [(x0, y0)]
            visto[y0][x0] = True
            cel = []
            while pilha:
                x, y = pilha.pop()
                cel.append((x, y))
                for dx, dy in ((1, 0), (-1, 0), (0, 1), (0, -1)):
                    nx, ny = x + dx, y + dy
                    if 0 <= nx < gw and 0 <= ny < gh and escuro[ny][nx] and not visto[ny][nx]:
                        visto[ny][nx] = True
                        pilha.append((nx, ny))
            xs = [c[0] for c in cel]
            ys = [c[1] for c in cel]
            bw, bh = max(xs) - min(xs) + 1, max(ys) - min(ys) + 1
            if bw < gw * 0.12 or bh < gh * 0.07:          # pequeno demais (texto, código de barras)
                continue
            if len(cel) < 0.45 * bw * bh:                  # espalhado demais (letra de mão, tabela)
                continue
            if sum(sat[x, y] for x, y in cel) / len(cel) < 25:   # sem cor: provavelmente não é foto
                continue
            caixas.append((min(xs), min(ys), max(xs) + 1, max(ys) + 1))
    if not caixas:
        return img, 0
    sx, sy = W / gw, H / gh
    desenho = ImageDraw.Draw(img)
    cobertas = 0
    for x0, y0, x1, y1 in caixas:
        rect = (max(0, x0 * sx - 4), max(0, y0 * sy - 4),
                min(W, x1 * sx + 4), min(H, y1 * sy + 4))
        # Em paginas compostas, nao cubra uma faixa inteira nem uma regiao candidata a documento.
        if conservador:
            if (rect[2]-rect[0])*(rect[3]-rect[1]) > .22*W*H:
                continue
            if any(rect[0] < r[2] and rect[2] > r[0] and rect[1] < r[3] and rect[3] > r[1]
                   for r in protegidas):
                continue
        desenho.rectangle(rect, fill=(200, 200, 200))
        cobertas += 1
    return img, cobertas


def _pagina_em_faixas(page):
    """Alguns PDFs fatiam uma unica foto em varias bandas horizontais contiguas."""
    W, H = page.rect.width, page.rect.height
    infos = page.get_image_info(xrefs=True)
    faixas = []
    for inf in infos:
        x0, y0, x1, y1 = inf["bbox"]
        if x1-x0 >= .90*W and .04*H <= y1-y0 <= .80*H:
            faixas.append((max(0, y0-page.rect.y0), min(H, y1-page.rect.y0)))
    if len(faixas) < 2:
        return False
    faixas.sort()
    if faixas[0][0] > .06*H or faixas[-1][1] < .94*H:
        return False
    return all(abs(b[0]-a[1]) <= .035*H for a, b in zip(faixas, faixas[1:]))


def _regioes_papel(img):
    """Candidatos geometricos a folhas claras; so servem para sugerir recortes.
    Nao substituem a pagina inteira: fundo branco, sombra etc. podem enganar o detector.
    """
    from PIL import Image, ImageFilter
    W, H = img.size
    gw = 220
    gh = max(1, round(H*gw/W))
    peq = img.resize((gw, gh), Image.Resampling.BOX).convert("RGB")
    lum = peq.convert("L")
    sat = peq.convert("HSV").getchannel("S")
    mascara = Image.new("L", (gw, gh))
    mascara.putdata([255 if l >= 187 and c <= 65 else 0
                     for l, c in zip(lum.getdata(), sat.getdata())])
    mascara = mascara.filter(ImageFilter.MaxFilter(5)).filter(ImageFilter.MinFilter(5))
    px = mascara.load()
    vistos = set()
    candidatos = []
    for y in range(gh):
        for x in range(gw):
            if not px[x, y] or (x, y) in vistos:
                continue
            vistos.add((x, y))
            pilha = [(x, y)]
            l = r = x
            t = b = y
            n = 0
            while pilha:
                a, c = pilha.pop()
                n += 1
                l, r, t, b = min(l,a), max(r,a), min(t,c), max(b,c)
                for aa, cc in ((a-1,c),(a+1,c),(a,c-1),(a,c+1)):
                    if 0 <= aa < gw and 0 <= cc < gh and px[aa,cc] and (aa,cc) not in vistos:
                        vistos.add((aa,cc))
                        pilha.append((aa,cc))
            bw, bh = r-l+1, b-t+1
            frac = bw*bh/(gw*gh)
            if not .035 <= frac <= .75 or bw < .18*gw or bh < .10*gh:
                continue
            if n/(bw*bh) < .60 or not .30 <= bw/bh <= 5:
                continue
            pad = 4
            caixa = (max(0,int((l-pad)*W/gw)), max(0,int((t-pad)*H/gh)),
                     min(W,int((r+pad+1)*W/gw)), min(H,int((b+pad+1)*H/gh)))
            candidatos.append((n,caixa))
    return [caixa for _,caixa in sorted(candidatos, reverse=True)[:2]]


def _vistas_detalhadas(img, caixas):
    """Uma vista de dados e uma de assinaturas; se nao localizar papel, duas faixas
    sobrepostas cobrindo a pagina inteira. As vistas nao criam novas fichas.
    """
    W, H = img.size
    if caixas:
        vistas = []
        for k, caixa in enumerate(caixas, 1):
            vistas.append((_b64(img.crop(caixa)), f"recorte {k} ampliado de possivel documento (dados e assinaturas)"))
        # Um recorte de rodape complementa quando o papel detectado nao cobre esta zona.
        if len(vistas) == 1 and caixas[0][3] < .8*H:
            vistas.append((_b64(img.crop((0,int(.52*H),W,H))), "detalhe inferior da pagina (dados e assinaturas)"))
        # A folha estreita pode ser um certificado deitado; mantem original e oferece 90 graus.
        if len(vistas) == 1:
            x0,y0,x1,y1 = caixas[0]
            if (y1-y0) > 1.25*(x1-x0):
                vistas.append((_b64(img.crop(caixas[0]).rotate(90,expand=True)), "mesmo recorte girado 90 graus (se o texto estiver deitado)"))
        return vistas[:3]
    vistas = [(_b64(img.crop((0,0,W,int(.64*H)))), "metade superior ampliada (dados cadastrais)"),
              (_b64(img.crop((0,int(.36*H),W,H))), "metade inferior ampliada (dados e assinaturas)")]
    # Uma folha inteira clara em formato retrato pode ser um certificado horizontal girado.
    # Envia a rotacao como alternativa, nunca troca nem descarta a original.
    hist = img.resize((120,120)).convert("L").histogram()
    if H > 1.15*W and sum(hist[185:])/max(1,sum(hist)) > .58:
        vistas.append((_b64(img.rotate(90,expand=True)), "mesma pagina girada 90 graus (se o texto estiver deitado)"))
    return vistas


def _imagens_faixas(page):
    """Recompoe a pagina antes de recortar para nao confundir as bandas com fotos independentes."""
    from PIL import Image
    pix = page.get_pixmap(dpi=DPI_RECORTES, alpha=False)
    img = Image.frombytes("RGB", (pix.width,pix.height), pix.samples)
    caixas = _regioes_papel(img)
    # So mascara componentes de fotografia relativamente pequenos e fora das possiveis folhas.
    # Se nao localizou papel, preserva a pagina; mascarar por tentativa pode apagar dados.
    n_fotos = 0
    if caixas:
        img, n_fotos = mascarar_fotos(img, protegidas=caixas, conservador=True)
    rotulo = "pagina inteira recomposta (faixas do PDF unidas)"
    if n_fotos:
        rotulo += " (REGIAO VISUAL OCULTADA)"
    # Evita enviar as bandas originais soltas, que cortam numeros e assinaturas.
    geral = img.copy()
    geral.thumbnail((1600,1600))
    return [(_b64(geral, qualidade=77, subamostragem=2), rotulo)] + _vistas_detalhadas(img, caixas)


def imagens_da_pagina(doc, page, tem_texto):
    """Mantem digitais e adiciona vistas de leitura a paginas escaneadas."""
    from PIL import Image
    if not tem_texto and _pagina_em_faixas(page):
        return _imagens_faixas(page)
    res = _imagens_base(doc, page, tem_texto)
    if tem_texto or not res:
        return res
    try:
        if "girada" in res[0][1]:
            # As duas orientacoes originais permanecem; cada uma pode ser a correta.
            return res
        img = Image.open(io.BytesIO(base64.b64decode(res[0][0]))).convert("RGB")
        caixas = _regioes_papel(img)
        # Nao use imagens brutas para refazer um recorte que ja teve foto coberta.
        if "OCULTADA" not in res[0][1]:
            img, n_fotos = mascarar_fotos(img, protegidas=caixas, conservador=True)
            if n_fotos:
                res = [(_b64(img), res[0][1] + " (REGIAO VISUAL OCULTADA)")] + res[1:]
        return res + _vistas_detalhadas(img, caixas)
    except Exception:
        return res


def main():
    if len(sys.argv) < 3:
        saida({"ok": False, "erro": "uso: preparar_requisicao.py <pdf> <pasta_temp> [modelo]"})
    pdf, pasta = sys.argv[1], sys.argv[2]
    modelo = sys.argv[3].strip() if len(sys.argv) > 3 else ""
    try:
        import pymupdf as fitz
        if not os.path.isfile(pdf):
            raise FileNotFoundError(f"arquivo não encontrado: {pdf}")
        os.makedirs(pasta, exist_ok=True)
        for antigo in glob.glob(os.path.join(pasta, "lote_*.json")):  # inclui as reservas lote_N_pXX
            os.remove(antigo)

        doc = fitz.open(pdf)
        if len(doc) > MAX_PAGINAS:
            raise ValueError(f"PDF com {len(doc)} páginas excede o limite de {MAX_PAGINAS}")
        # texto digital da página (vazio em PDF escaneado) - garante a grafia exata de nomes e números
        textos = [p.get_text().strip() for p in doc]
        # Mantem em memoria somente as imagens do lote atual e as paginas de contexto.
        imgs = {}
        n = len(doc)

        aviso_fotos = ("Observação: as fotos são de cães e gatos ANESTESIADOS (sedados) em mesa de "
                       "cirurgia veterinária de castração, um procedimento de saúde pública. Não são "
                       "animais mortos nem feridos. ")

        def montar(i, fim, fim_ctx):
            """Monta o corpo da requisição para as páginas principais [i, fim) + contexto até fim_ctx."""
            conteudo = [{"type": "text", "text":
                         aviso_fotos
                         + f"Páginas PRINCIPAIS: {i + 1} a {fim}. "
                         + (f"Páginas de CONTEXTO: {fim + 1} a {fim_ctx}. " if fim_ctx > fim else "")
                         + "Extraia as fichas seguindo as regras."}]
            for j in range(i, fim_ctx):
                papel = "PRINCIPAL" if j < fim else "CONTEXTO"
                if textos[j]:
                    rotulo = f"--- Página {j + 1} ({papel}) - texto digital ---\n{textos[j]}"
                else:
                    rotulo = f"--- Página {j + 1} ({papel}) - escaneada, leia pela imagem ---"
                if any("FOTO DO ANIMAL OCULTADA" in d for _, d in imgs[j]):
                    rotulo += ("\n(O sistema detectou uma foto separada do documento e a ocultou. "
                               "Considere foto = \"Sim\" quando a foto corresponder a ficha.)")
                elif any("OCULTADA" in d for _, d in imgs[j]):
                    rotulo += ("\n(Uma região visual foi coberta por um "
                               "bloco cinza pelo sistema. Considere as evidências restantes; não deduza dados do tutor da região coberta.)")
                if len(imgs[j]) > 1:
                    rotulo += ("\n(Seguem várias imagens da MESMA página: " +
                               "; ".join(d for _, d in imgs[j]) +
                               ". São a mesma informação; não duplique fichas. Use a versão mais "
                               "legível para ler letra de mão.)")
                conteudo.append({"type": "text", "text": rotulo})
                for b, _ in imgs[j]:
                    conteudo.append({"type": "image_url",
                                     "image_url": {"url": f"data:image/jpeg;base64,{b}", "detail": "high"}})
            corpo = {"messages": [{"role": "system", "content": PROMPT},
                                  {"role": "user", "content": conteudo}],
                     "response_format": FORMATO_RESPOSTA}
            # obs.: sem "temperature" de propósito - modelos mais novos só aceitam o valor padrão
            # usa o modelo forte se pelo menos metade das páginas principais for escaneada
            n_esc = sum(1 for k in range(i, fim) if not textos[k])
            modelo_lote = MODELO_ESCANEADO if (n_esc * 2 >= (fim - i) and MODELO_ESCANEADO) else modelo
            if modelo_lote:
                corpo["model"] = modelo_lote
            return corpo, modelo_lote

        def gravar(nome, corpo):
            caminho = os.path.join(pasta, nome)
            with open(caminho, "w", encoding="utf-8") as f:
                json.dump(corpo, f, ensure_ascii=True)
            return caminho

        lotes = []
        modelos_usados = []
        for i in range(0, n, PAGINAS_POR_LOTE):
            fim = min(i + PAGINAS_POR_LOTE, n)
            fim_ctx = min(fim + PAGINAS_CONTEXTO, n)
            for j in range(i, fim_ctx):
                if j not in imgs:
                    imgs[j] = imagens_da_pagina(doc, doc[j], bool(textos[j]))
            num = len(lotes) + 1
            corpo, modelo_lote = montar(i, fim, fim_ctx)
            lotes.append(gravar(f"lote_{num}.json", corpo))
            modelos_usados.append(modelo_lote)
            # reserva: o mesmo lote quebrado em páginas avulsas (lote_N_p01.json, ...).
            # O PAD só usa se o lote inteiro for bloqueado pelo filtro de conteúdo da IA.
            for k, j in enumerate(range(i, fim), start=1):
                gravar(f"lote_{num}_p{k:02d}.json", montar(j, j + 1, j + 1)[0])
            for j in range(i, fim):
                imgs.pop(j, None)
        doc.close()
        saida({"ok": True, "paginas": n, "lotes": lotes, "modelos": modelos_usados})
    except Exception as e:
        saida({"ok": False, "erro": f"{type(e).__name__}: {e}"})


if __name__ == "__main__":
    main()
