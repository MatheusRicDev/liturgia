#!/usr/bin/env python3
"""
Gera a liturgia do culto a partir de um modelo (.pptx) e de um arquivo de dados (.json).
O layout do modelo é copiado como está; só os textos mudam.

Uso:
    python gerar_liturgia.py modelo_liturgia.pptx liturgia.json saida.pptx

Requer: pip install python-pptx pillow
"""
import copy
import json
import os
import sys

from pptx import Presentation
from pptx.util import Emu

A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"

# Índices dos slides-base no modelo atualizado (padrão).
INDICES_MODELO = {
    "introducao": 0,
    "capa": 1,
    "leitura": 2,
    "versiculo": 3,
    "convocacao": 11,
    "titulo_louvor": 12,
    "estrofe": 13,
    "consagracao": 41,
    "consagracao_dizimos": 42,
    "intercessao": 56,
    "resposta": 57,
    "bencao": 69,
    "avisos": 70,
    "agenda": 71,
}


def _caminho_indices(modelo=None):
    base = os.path.dirname(os.path.abspath(modelo)) if modelo else os.path.dirname(os.path.abspath(__file__))
    return os.path.join(base, "modelo_indices.json")


def carregar_indices_modelo(modelo=None):
    """Carrega índices customizados de modelo_indices.json, com fallback para INDICES_MODELO."""
    indices = dict(INDICES_MODELO)
    caminho = _caminho_indices(modelo)
    if os.path.isfile(caminho):
        try:
            with open(caminho, encoding="utf-8") as f:
                salvos = json.load(f)
            if isinstance(salvos, dict):
                for k in INDICES_MODELO:
                    if k in salvos and isinstance(salvos[k], int) and salvos[k] >= 0:
                        indices[k] = salvos[k]
        except (OSError, ValueError):
            pass
    return indices


def salvar_indices_modelo(indices, modelo=None):
    """Persiste o mapeamento de índices do modelo em modelo_indices.json."""
    limpos = {}
    for k, padrao in INDICES_MODELO.items():
        val = indices.get(k, padrao)
        limpos[k] = int(val)
    caminho = _caminho_indices(modelo)
    with open(caminho, "w", encoding="utf-8") as f:
        json.dump(limpos, f, ensure_ascii=False, indent=2)
    return limpos


def inspecionar_modelo(modelo):
    """Retorna a lista de slides do modelo com número, índice e prévia de texto."""
    prs = Presentation(modelo)
    lista = []
    for i, s in enumerate(prs.slides):
        txts = []
        for sh in s.shapes:
            if sh.has_text_frame:
                t = " ".join(sh.text.split())
                if t:
                    txts.append(t)
        resumo = " | ".join(txts[:2])
        if len(resumo) > 75:
            resumo = resumo[:72] + "..."
        lista.append({
            "indice": i,
            "numero": i + 1,
            "resumo": resumo or "(sem texto / imagem)",
        })
    return lista

SLIDE_W = 9144000  # largura do slide (16:9 do Google Slides)
SLIDE_H = 5143500  # altura do slide (16:9 do Google Slides)
EMU_POR_PT = 12700


# ----------------------------------------------------------------------------
# Utilidades de slide
# ----------------------------------------------------------------------------
def clonar_slide(prs, proto):
    """Duplica um slide (formas, imagens, fundo) no fim da apresentação."""
    novo = prs.slides.add_slide(proto.slide_layout)
    for sh in list(novo.shapes):
        sh._element.getparent().remove(sh._element)

    mapa = {}
    for rel in proto.part.rels.values():
        if rel.reltype.endswith("/image"):
            mapa[rel.rId] = novo.part.relate_to(rel.target_part, rel.reltype)

    sp_tree = novo.shapes._spTree
    for el in proto.shapes._spTree:
        if el.tag in (P + "nvGrpSpPr", P + "grpSpPr"):
            continue
        cp = copy.deepcopy(el)
        for no in cp.iter():
            for attr in (R + "embed", R + "link"):
                if no.get(attr) in mapa:
                    no.set(attr, mapa[no.get(attr)])
        sp_tree.append(cp)

    bg = proto._element.cSld.find(P + "bg")
    if bg is not None:
        novo._element.cSld.insert(0, copy.deepcopy(bg))
    return novo


def forma(slide, i):
    return list(slide.shapes)[i]


def _paragrafos(sh):
    return sh.text_frame._txBody.findall(A + "p")


def _definir_texto_par(p, texto):
    """Põe o texto no 1º trecho do parágrafo (herda a formatação) e remove o resto."""
    runs = p.findall(A + "r")
    if not runs:
        r = p.makeelement(A + "r", {})
        end = p.find(A + "endParaRPr")
        if end is not None:
            rpr = copy.deepcopy(end)
            rpr.tag = A + "rPr"
            r.append(rpr)
        t = p.makeelement(A + "t", {})
        r.append(t)
        if end is not None:
            end.addprevious(r)
        else:
            p.append(r)
        runs = [r]
    runs[0].find(A + "t").text = texto
    for extra in runs[1:]:
        p.remove(extra)
    for br in p.findall(A + "br"):
        p.remove(br)


def texto_simples(sh, texto):
    """Troca o texto da forma inteira, mantendo a formatação do 1º trecho."""
    ps = _paragrafos(sh)
    _definir_texto_par(ps[0], texto)
    for extra in ps[1:]:
        extra.getparent().remove(extra)


def varias_linhas(sh, linhas, indice_molde=0):
    """Um parágrafo por linha, todos com a formatação do parágrafo-molde."""
    tx = sh.text_frame._txBody
    ps = tx.findall(A + "p")
    molde = copy.deepcopy(ps[indice_molde])
    for p in ps:
        tx.remove(p)
    for linha in linhas:
        np_ = copy.deepcopy(molde)
        _definir_texto_par(np_, linha)
        tx.append(np_)


def _definir_alinhamento(sh, algn):
    """Define o alinhamento horizontal de todos os parágrafos da forma."""
    for p in _paragrafos(sh):
        pPr = p.find(A + "pPr")
        if pPr is None:
            pPr = p.makeelement(A + "pPr", {})
            p.insert(0, pPr)
        pPr.set("algn", algn)


def _definir_ancora(sh, anchor):
    """Define o alinhamento vertical (t, ctr, b) da caixa de texto."""
    bp = sh.text_frame._txBody.find(A + "bodyPr")
    if bp is not None:
        bp.set("anchor", anchor)


def _definir_tamanho_fonte(sh, pt):
    """Aplica tamanho de fonte (em pt) em todos os trechos da forma."""
    sz = str(int(round(pt * 100)))
    tx = sh.text_frame._txBody
    for rPr in tx.iter(A + "rPr"):
        rPr.set("sz", sz)
    for defRPr in tx.iter(A + "defRPr"):
        defRPr.set("sz", sz)


def _estimar_linhas(linhas, largura_emu, pt, fator_largura=0.58):
    """Estima quantas linhas visuais o texto ocupará após quebra automática."""
    largura_char = max(1.0, pt * EMU_POR_PT * fator_largura)
    cpl = max(1, int(largura_emu / largura_char))
    total = 0
    for linha in linhas:
        txt = linha.strip()
        if not txt:
            total += 1
            continue
        atual = 0
        linhas_par = 1
        for palavra in txt.split():
            tam = len(palavra)
            if atual == 0:
                while tam > cpl:
                    linhas_par += 1
                    tam -= cpl
                atual = tam
            elif atual + 1 + tam <= cpl:
                atual += 1 + tam
            else:
                linhas_par += 1
                while tam > cpl:
                    linhas_par += 1
                    tam -= cpl
                atual = tam
        total += linhas_par
    return total


def _ajustar_fonte_para_caber(sh, linhas, tamanhos_pt, fator_largura=0.58, fator_altura=1.22):
    """Escolhe o maior tamanho em tamanhos_pt que cabe na caixa sem transbordar."""
    bp = sh.text_frame._txBody.find(A + "bodyPr")
    l_ins = int(bp.get("lIns", 91425)) if bp is not None else 91425
    r_ins = int(bp.get("rIns", 91425)) if bp is not None else 91425
    t_ins = int(bp.get("tIns", 91425)) if bp is not None else 91425
    b_ins = int(bp.get("bIns", 91425)) if bp is not None else 91425
    largura_util = max(1, int(sh.width) - l_ins - r_ins)
    altura_util = max(1, int(sh.height) - t_ins - b_ins)

    escolhido = tamanhos_pt[-1]
    for pt in tamanhos_pt:
        n_linhas = _estimar_linhas(linhas, largura_util, pt, fator_largura=fator_largura)
        altura_nec = n_linhas * pt * EMU_POR_PT * fator_altura
        if altura_nec <= altura_util:
            escolhido = pt
            break
    _definir_tamanho_fonte(sh, escolhido)


def titulo_partes(sh, *partes, espaco_apos_titulo=False):
    """Substitui linhas de um título preservando a formatação do modelo."""
    p = _paragrafos(sh)[0]
    runs = p.findall(A + "r")
    formatos = [copy.deepcopy(runs[0])]
    if len(runs) > 1:
        formatos.append(copy.deepcopy(runs[-1]))

    for no in runs + p.findall(A + "br"):
        p.remove(no)

    linhas = [str(parte) for parte in partes if parte is not None and str(parte)]
    for i, linha in enumerate(linhas):
        modelo = formatos[0] if i == 0 else formatos[-1]
        run = copy.deepcopy(modelo)
        run.find(A + "t").text = linha
        end = p.find(A + "endParaRPr")
        if end is not None:
            end.addprevious(run)
        else:
            p.append(run)
        if i < len(linhas) - 1:
            qtd_br = 2 if (espaco_apos_titulo and i == 0) else 1
            ultimo = run
            for _ in range(qtd_br):
                br = p.makeelement(A + "br", {})
                ultimo.addnext(br)
                ultimo = br


# ----------------------------------------------------------------------------
# Tipos de slide
# ----------------------------------------------------------------------------
def slide_introducao(prs, protos):
    clonar_slide(prs, protos["introducao"])


def slide_ceia_imagem(prs, protos):
    if "ceia_imagem" not in protos:
        raise ValueError("Este modelo não possui o slide padrão de Ceia do Senhor (ceia_imagem).")
    clonar_slide(prs, protos["ceia_imagem"])


def slides_pacto(prs, slides_modelo, inicio, fim):
    if inicio is None or fim is None or not (0 <= inicio <= fim < len(slides_modelo)):
        raise ValueError("Este modelo não possui os slides do Pacto da Igreja (pacto_inicio/pacto_fim).")
    for idx in range(inicio, fim + 1):
        clonar_slide(prs, slides_modelo[idx])


def slide_capa(prs, protos, d):
    s = clonar_slide(prs, protos["capa"])
    texto_simples(forma(s, 2), d["titulo"])
    texto_simples(forma(s, 3), d.get("igreja", ""))

    sh_frase = forma(s, 8)
    # Limita a caixa à coluna esquerda (sem invadir as formas/imagem à direita, que começam em ~5.54M EMU)
    sh_frase.left = Emu(706901)
    sh_frase.width = Emu(4750000)
    sh_frase.top = Emu(3140000)
    sh_frase.height = Emu(1750000)
    _definir_ancora(sh_frase, "t")

    frase = (d.get("frase") or "").strip().upper()
    linhas = [l.strip() for l in frase.splitlines()] if frase else [""]
    varias_linhas(sh_frase, linhas)
    _definir_alinhamento(sh_frase, "l")
    _ajustar_fonte_para_caber(sh_frase, linhas, [24, 22, 20, 18, 16, 14, 12], fator_largura=0.64)


def slide_leitura(prs, protos, d):
    s = clonar_slide(prs, protos["leitura"])
    texto_simples(forma(s, 0), d.get("rotulo", "CONVOCAÇÃO SOLENE"))
    titulo_partes(
        forma(s, 1),
        d.get("titulo", "LEITURA CONGREGACIONAL"),
        d.get("referencia", ""),
        d.get("subtitulo", ""),
        espaco_apos_titulo=True,
    )


def slide_versiculo(prs, protos, referencia, texto):
    s = clonar_slide(prs, protos["versiculo"])
    texto_simples(forma(s, 0), referencia)
    sh = forma(s, 1)
    linhas = [l.strip() for l in (texto or "").splitlines()] or [""]
    varias_linhas(sh, linhas)

    # Centraliza horizontal e verticalmente na área útil abaixo do cabeçalho
    altura = 4000000
    sh.left = Emu(216460)
    sh.width = Emu(SLIDE_W - 2 * 216460)
    sh.top = Emu((SLIDE_H - altura) // 2)
    sh.height = Emu(altura)
    _definir_ancora(sh, "ctr")
    _definir_alinhamento(sh, "ctr")
    _ajustar_fonte_para_caber(sh, linhas, [40, 36, 32, 28, 24, 20], fator_largura=0.58)


def slides_leitura_biblica(prs, protos, d):
    """Um slide por versículo: 'Hebreus 1:1 - ARA'."""
    for v in d["versiculos"]:
        ref = f'{d["livro_cap"]}:{v["n"]}'
        if d.get("versao"):
            ref += f' - {d["versao"]}'
        slide_versiculo(prs, protos, ref, v["texto"])


def slide_titulo_louvor(prs, protos, titulo, autor):
    s = clonar_slide(prs, protos["titulo_louvor"])
    titulo_partes(forma(s, 1), titulo, autor or None)


def slide_estrofe(prs, protos, linhas):
    s = clonar_slide(prs, protos["estrofe"])
    sh = forma(s, 0)
    varias_linhas(sh, linhas)

    # tamanho da fonte: 40pt padrão; menor se houver muitas linhas/linhas longas
    maior = max(len(l) for l in linhas)
    sz = "4000"
    if len(linhas) >= 6 or maior > 40:
        sz = "3400"
    elif maior > 34:
        sz = "3700"
    for r in sh.text_frame._txBody.iter(A + "rPr"):
        r.set("sz", sz)

    # caixa centralizada na vertical (o PowerPoint original faz isso à mão)
    altura = 3200000
    sh.top = Emu((SLIDE_H - altura) // 2)
    sh.height = Emu(altura)
    sh.text_frame._txBody.find(A + "bodyPr").set("anchor", "ctr")


def ler_louvor(caminho):
    """
    Formato do .txt:
        titulo: Nome do louvor
        autor: Cantor / Fonte        (opcional)
        ---
        linhas da estrofe 1
        (linha em branco)
        linhas da estrofe 2
    """
    with open(caminho, encoding="utf-8") as f:
        conteudo = f.read().replace("\r\n", "\n")
    cab, _, corpo = conteudo.partition("\n---\n")
    meta = {}
    for linha in cab.splitlines():
        if ":" in linha:
            k, v = linha.split(":", 1)
            meta[k.strip().lower()] = v.strip()
    estrofes = [
        [l.strip() for l in bloco.split("\n") if l.strip()]
        for bloco in corpo.strip().split("\n\n")
        if bloco.strip()
    ]
    return meta, estrofes


def slides_louvor(prs, protos, d, pasta_base):
    caminho = d["arquivo"]
    if not os.path.isabs(caminho):
        caminho = os.path.join(pasta_base, caminho)
    meta, estrofes = ler_louvor(caminho)
    titulo = d.get("titulo", meta.get("titulo", os.path.splitext(os.path.basename(caminho))[0]))
    autor = d.get("autor", meta.get("autor", ""))
    slide_titulo_louvor(prs, protos, titulo, autor)

    ordem = d.get("ordem") or list(range(1, len(estrofes) + 1))
    for n in ordem:
        if not 1 <= n <= len(estrofes):
            raise ValueError(f"{caminho}: estrofe {n} não existe (o louvor tem {len(estrofes)}).")
        slide_estrofe(prs, protos, estrofes[n - 1])


def slide_consagracao(prs, protos, d):
    """Oração de confissão, dízimos e ofertas, intercessão..."""
    titulo = d["titulo"].strip().upper()
    tipo_slide = {
        "DEDICAÇÃO DOS DÍZIMOS E OFERTAS": "consagracao_dizimos",
        "INTERCESSÃO": "intercessao",
    }.get(titulo, "consagracao")
    s = clonar_slide(prs, protos[tipo_slide])
    texto_simples(forma(s, 1), d["rotulo"])
    texto_simples(forma(s, 0), d["titulo"])
    caixa = forma(s, 2)
    titulo_sh = forma(s, 0)
    top_min = int(titulo_sh.top) + int(titulo_sh.height) + 120000
    bottom_max = SLIDE_H
    caixa.top = Emu(top_min)
    caixa.height = Emu(max(300000, bottom_max - top_min))
    _definir_ancora(caixa, "b")

    linhas = d["texto"] if isinstance(d["texto"], list) else [d["texto"]]
    if any(l.strip() for l in linhas) or d.get("referencia"):
        ps = _paragrafos(caixa)
        molde_txt, molde_vazio, molde_ref = (copy.deepcopy(ps[0]), copy.deepcopy(ps[1]), copy.deepcopy(ps[2]))
        tx = caixa.text_frame._txBody
        for p in ps:
            tx.remove(p)
        linhas_visuais = list(linhas)
        for l in linhas:
            p = copy.deepcopy(molde_txt)
            _definir_texto_par(p, l)
            tx.append(p)
        if d.get("referencia"):
            tx.append(copy.deepcopy(molde_vazio))
            p = copy.deepcopy(molde_ref)
            _definir_texto_par(p, d["referencia"])
            tx.append(p)
            linhas_visuais.extend(["", d["referencia"]])
        _ajustar_fonte_para_caber(caixa, linhas_visuais, [16, 15, 14, 13, 12, 11, 10], fator_largura=0.56)
    else:
        # Remove parágrafos vazios no final do modelo para o texto ficar colado ao rodapé
        tx = caixa.text_frame._txBody
        ps = tx.findall(A + "p")
        while len(ps) > 1 and not "".join(t.text or "" for t in ps[-1].iter(A + "t")).strip():
            tx.remove(ps.pop())
        linhas_modelo = ["".join(t.text or "" for t in p.iter(A + "t")).strip() for p in ps]
        _ajustar_fonte_para_caber(caixa, linhas_modelo, [16, 15, 14, 13, 12, 11, 10], fator_largura=0.56)


def slide_resposta(prs, protos, d):
    s = clonar_slide(prs, protos["resposta"])
    texto_simples(forma(s, 0), d.get("rotulo", "RESPOSTA DE DEUS"))
    texto_simples(forma(s, 1), d.get("passagem", ""))
    texto_simples(forma(s, 2), d.get("pregador", ""))
    texto_simples(forma(s, 3), d.get("titulo", ""))


def slide_convocacao(prs, protos):
    clonar_slide(prs, protos["convocacao"])


def slide_avisos(prs, protos):
    clonar_slide(prs, protos["avisos"])


def slides_agenda(prs, protos, d, pasta_base):
    """Um slide por imagem da agenda semanal (a imagem é ajustada à área útil)."""
    import base64
    from io import BytesIO
    from PIL import Image

    caixa_x, caixa_y, caixa_w, caixa_h = 400000, 560000, 8344000, 4400000
    for img in d["imagens"]:
        if isinstance(img, str) and img.startswith("data:image/"):
            _, _, b64 = img.partition(",")
            raw = base64.b64decode(b64)
            fonte_img = BytesIO(raw)
            w, h = Image.open(BytesIO(raw)).size
        else:
            if not os.path.isabs(img):
                img = os.path.join(pasta_base, img)
            fonte_img = img
            w, h = Image.open(img).size
        s = clonar_slide(prs, protos["agenda"])
        pic = [sh for sh in s.shapes if sh.shape_type == 13][0]
        pic._element.getparent().remove(pic._element)
        esc = min(caixa_w / w, caixa_h / h)
        pw, ph = int(w * esc), int(h * esc)
        s.shapes.add_picture(fonte_img, Emu(caixa_x + (caixa_w - pw) // 2), Emu(caixa_y + (caixa_h - ph) // 2), Emu(pw), Emu(ph))


def slide_bencao(prs, protos, d):
    s = clonar_slide(prs, protos["bencao"])
    titulo_partes(forma(s, 4), d["texto"], d.get("referencia") or None)
    texto_simples(forma(s, 5), d.get("rotulo", "BENÇÃO"))


# ----------------------------------------------------------------------------
# Montagem da liturgia
# ----------------------------------------------------------------------------
def gerar(modelo, dados_json, saida):
    pasta_base = os.path.dirname(os.path.abspath(dados_json))
    with open(dados_json, encoding="utf-8") as f:
        dados = json.load(f)

    gerar_de_dados(modelo, dados, saida, pasta_base)


def gerar_de_dados(modelo, dados, saida, pasta_base, indices=None):

    prs = Presentation(modelo)
    if indices is None:
        indices = carregar_indices_modelo(modelo)
    quantidade_slides_modelo = len(prs.slides)
    obrigatorios = [indices[k] for k in INDICES_MODELO if k in indices]
    if quantidade_slides_modelo <= max(obrigatorios):
        raise ValueError(
            "O modelo não contém todos os slides-base necessários para o mapeamento atual. "
            "Abra “Modelo” no painel e ajuste os índices."
        )
    protos = {nome: prs.slides[i] for nome, i in indices.items() if isinstance(i, int) and 0 <= i < quantidade_slides_modelo}
    itens = list(dados["itens"])
    if not any(item["tipo"] == "introducao" for item in itens):
        itens.insert(0, {"tipo": "introducao"})
    if not any(item["tipo"] == "convocacao" for item in itens):
        primeiro_louvor = next((i for i, item in enumerate(itens) if item["tipo"] == "louvor"), len(itens))
        ultima_leitura = max(
            (i for i, item in enumerate(itens[:primeiro_louvor]) if item["tipo"] == "leitura_biblica"),
            default=-1,
        )
        itens.insert(ultima_leitura + 1 if ultima_leitura >= 0 else primeiro_louvor, {"tipo": "convocacao"})

    for item in itens:
        tipo = item["tipo"]
        if tipo == "introducao":
            slide_introducao(prs, protos)
        elif tipo == "capa":
            slide_capa(prs, protos, item)
        elif tipo == "leitura":
            slide_leitura(prs, protos, item)
        elif tipo == "leitura_biblica":
            slides_leitura_biblica(prs, protos, item)
        elif tipo == "convocacao":
            slide_convocacao(prs, protos)
        elif tipo == "louvor":
            slides_louvor(prs, protos, item, pasta_base)
        elif tipo == "consagracao":
            slide_consagracao(prs, protos, item)
        elif tipo == "resposta":
            slide_resposta(prs, protos, item)
        elif tipo == "avisos":
            slide_avisos(prs, protos)
        elif tipo == "ceia_imagem":
            slide_ceia_imagem(prs, protos)
        elif tipo == "pacto":
            slides_pacto(prs, prs.slides, indices.get("pacto_inicio"), indices.get("pacto_fim"))
        elif tipo == "agenda":
            slides_agenda(prs, protos, item, pasta_base)
        elif tipo == "bencao":
            slide_bencao(prs, protos, item)
        else:
            raise ValueError(f"Tipo de item desconhecido: {tipo!r}")

    # remove todos os slides de exemplo do modelo
    lst = prs.slides._sldIdLst
    for sld_id in list(lst)[:quantidade_slides_modelo]:
        prs.part.drop_rel(sld_id.rId)
        lst.remove(sld_id)

    prs.save(saida)
    print(f"Liturgia gerada: {saida}  ({len(prs.slides)} slides)")
    return len(prs.slides)


if __name__ == "__main__":
    if len(sys.argv) != 4:
        print(__doc__)
        sys.exit(1)
    gerar(*sys.argv[1:])
