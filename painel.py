#!/usr/bin/env python3
"""
Painel web para montar a liturgia e gerar apresentações PowerPoint (.pptx).

Como usar:
    python painel.py

Variáveis de ambiente opcionais:
    HOST    endereço de escuta (padrão: 0.0.0.0)
    PORT    porta HTTP (padrão: 8765)

Arquivos usados pelo servidor (na mesma pasta deste arquivo):
    modelo_liturgia.pptx   o modelo de slides
    gerar_liturgia.py      o gerador
    painel.html            a página do painel
    biblia_ara.json        Bíblia ARA offline
    louvores/              letras dos louvores (.txt)
    agenda_imagens/        imagens da agenda enviadas pelo painel
    liturgias/             JSONs salvos e liturgias geradas (.pptx)
"""
import base64
import json
import os
import re
import sys
import tempfile
import unicodedata
from functools import lru_cache
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from io import BytesIO
from urllib.parse import parse_qs, quote, unquote, urlparse

APP_DIR = os.path.dirname(os.path.abspath(__file__))
if APP_DIR not in sys.path:
    sys.path.insert(0, APP_DIR)
import gerar_liturgia as gl  # noqa: E402

EM_VERCEL = bool(os.environ.get("VERCEL"))
DATA_DIR = os.path.join(tempfile.gettempdir(), "liturgia_data") if EM_VERCEL else APP_DIR

PASTA_LOUVORES = os.path.join(APP_DIR, "louvores")
PASTA_LITURGIAS = os.path.join(APP_DIR, "liturgias")
PASTA_IMAGENS = os.path.join(APP_DIR, "agenda_imagens")

PASTA_LOUVORES_ESCRITA = os.path.join(DATA_DIR, "louvores")
PASTA_LITURGIAS_ESCRITA = os.path.join(DATA_DIR, "liturgias")
PASTA_IMAGENS_ESCRITA = os.path.join(DATA_DIR, "agenda_imagens")

MODELOS_DEF = {
    "padrao": {
        "nome": "Culto Padrão",
        "arquivo": "modelo_liturgia.pptx",
        "indices": "modelo_indices.json",
    },
    "ceia": {
        "nome": "Culto de Ceia",
        "arquivo": "modelo_ceia.pptx",
        "indices": "modelo_ceia_indices.json",
    },
}

MODELO = os.path.join(APP_DIR, "modelo_liturgia.pptx")
MODELO_ESCRITA = os.path.join(DATA_DIR, "modelo_liturgia.pptx")
INDICES_ESCRITA = os.path.join(DATA_DIR, "modelo_indices.json")
HTML = os.path.join(APP_DIR, "painel.html")
RASCUNHO = os.path.join(PASTA_LITURGIAS_ESCRITA, "_rascunho.json")
ARQUIVO_BIBLIA = os.path.join(APP_DIR, "biblia_ara.json")
NOMES_BIBLICOS = (
    "Gênesis", "Êxodo", "Levítico", "Números", "Deuteronômio", "Josué", "Juízes", "Rute",
    "1 Samuel", "2 Samuel", "1 Reis", "2 Reis", "1 Crônicas", "2 Crônicas", "Esdras", "Neemias",
    "Ester", "Jó", "Salmos", "Provérbios", "Eclesiastes", "Cântico dos Cânticos", "Isaías",
    "Jeremias", "Lamentações", "Ezequiel", "Daniel", "Oséias", "Joel", "Amós", "Obadias",
    "Jonas", "Miquéias", "Naum", "Habacuque", "Sofonias", "Ageu", "Zacarias", "Malaquias",
    "Mateus", "Marcos", "Lucas", "João", "Atos", "Romanos", "1 Coríntios", "2 Coríntios",
    "Gálatas", "Efésios", "Filipenses", "Colossenses", "1 Tessalonicenses", "2 Tessalonicenses",
    "1 Timóteo", "2 Timóteo", "Tito", "Filemom", "Hebreus", "Tiago", "1 Pedro", "2 Pedro",
    "1 João", "2 João", "3 João", "Judas", "Apocalipse",
)

for _p in (PASTA_LOUVORES_ESCRITA, PASTA_LITURGIAS_ESCRITA, PASTA_IMAGENS_ESCRITA):
    os.makedirs(_p, exist_ok=True)


def _tipo_modelo(tipo):
    return tipo if tipo in MODELOS_DEF else "padrao"


def modelo_atual(tipo="padrao"):
    info = MODELOS_DEF[_tipo_modelo(tipo)]
    escrita = os.path.join(DATA_DIR, info["arquivo"])
    if os.path.isfile(escrita):
        return escrita
    return os.path.join(APP_DIR, info["arquivo"])


def indices_atuais(tipo="padrao"):
    info = MODELOS_DEF[_tipo_modelo(tipo)]
    m = modelo_atual(tipo)
    for caminho in (os.path.join(DATA_DIR, info["indices"]), os.path.join(APP_DIR, info["indices"])):
        if os.path.isfile(caminho):
            salvos = ler_json(caminho)
            if isinstance(salvos, dict):
                base = dict(gl.INDICES_MODELO)
                for k in base:
                    if k in salvos and isinstance(salvos[k], int) and salvos[k] >= 0:
                        base[k] = salvos[k]
                return base
    return gl.carregar_indices_modelo(m)


def status_modelos():
    return [
        {"id": k, "nome": v["nome"], "arquivo": v["arquivo"], "ok": os.path.isfile(modelo_atual(k))}
        for k, v in MODELOS_DEF.items()
    ]


# ----------------------------------------------------------------------------
# Utilidades
# ----------------------------------------------------------------------------
def slug(texto):
    s = unicodedata.normalize("NFD", texto).encode("ascii", "ignore").decode().lower()
    return re.sub(r"[^a-z0-9]+", "_", s).strip("_") or "louvor"


def nome_seguro(nome):
    """Tira caracteres que o Windows não aceita em nome de arquivo."""
    nome = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "", nome or "").strip().strip(".")
    if nome.lower().endswith(".pptx"):
        nome = nome[:-5].strip()
    return nome or "Liturgia"


def so_basename(nome):
    return os.path.basename(nome.replace("\\", "/"))


def ler_json(caminho):
    try:
        with open(caminho, encoding="utf-8-sig") as f:
            return json.load(f)
    except (OSError, ValueError):
        return None


@lru_cache(maxsize=1)
def carregar_dados_biblia():
    if not os.path.isfile(ARQUIVO_BIBLIA):
        raise RuntimeError("Arquivo biblia_ara.json não encontrado na pasta do painel.")
    with open(ARQUIVO_BIBLIA, encoding="utf-8") as f:
        return json.load(f)


def livros_ara():
    dados = carregar_dados_biblia()
    return [
        {
            "id": i + 1,
            "nome": NOMES_BIBLICOS[i] if i < len(NOMES_BIBLICOS) else livro.get("name", f"Livro {i+1}"),
            "capitulos": len(livro["chapters"]),
        }
        for i, livro in enumerate(dados)
    ]


def capitulo_ara(livro_id, capitulo):
    dados = carregar_dados_biblia()
    if not (1 <= livro_id <= len(dados)):
        raise ValueError("Livro inválido.")
    livro = dados[livro_id - 1]
    caps = livro["chapters"]
    if not (1 <= capitulo <= len(caps)):
        raise ValueError("Capítulo inválido.")
    versiculos = caps[capitulo - 1]
    return [
        {"numero": i + 1, "texto": v.strip()}
        for i, v in enumerate(versiculos)
    ]


# ----------------------------------------------------------------------------
# Louvores
# ----------------------------------------------------------------------------
def listar_louvores():
    por_arquivo = {}
    pastas = [PASTA_LOUVORES]
    if PASTA_LOUVORES_ESCRITA != PASTA_LOUVORES and os.path.isdir(PASTA_LOUVORES_ESCRITA):
        pastas.append(PASTA_LOUVORES_ESCRITA)
    for pasta in pastas:
        if not os.path.isdir(pasta):
            continue
        for f in sorted(os.listdir(pasta)):
            if not f.lower().endswith(".txt"):
                continue
            try:
                meta, estrofes = gl.ler_louvor(os.path.join(pasta, f))
            except Exception:
                continue
            chave = "louvores/" + f
            por_arquivo[chave] = {
                "arquivo": chave,
                "titulo": meta.get("titulo", f[:-4]),
                "autor": meta.get("autor", ""),
                "estrofes": estrofes,
            }
    itens = list(por_arquivo.values())
    itens.sort(key=lambda x: x["titulo"].lower())
    return itens


def salvar_louvor(d):
    titulo = (d.get("titulo") or "").strip()
    if not titulo:
        raise ValueError("Informe o título do louvor.")
    autor = (d.get("autor") or "").strip()
    letra = (d.get("letra") or "").replace("\r\n", "\n").strip()
    estrofes = [
        [l.strip() for l in bloco.split("\n") if l.strip()]
        for bloco in re.split(r"\n[ \t]*\n+", letra)
        if bloco.strip()
    ]
    if not estrofes:
        raise ValueError("Cole a letra do louvor (separe as estrofes com uma linha em branco).")

    arquivo = d.get("arquivo") or ""
    destino = None
    if arquivo.startswith("louvores/"):
        nome_arq = so_basename(arquivo)
        if os.path.exists(os.path.join(PASTA_LOUVORES_ESCRITA, nome_arq)) or os.path.exists(os.path.join(PASTA_LOUVORES, nome_arq)):
            destino = os.path.join(PASTA_LOUVORES_ESCRITA, nome_arq)
    if destino is None:
        base = slug(titulo)
        destino = os.path.join(PASTA_LOUVORES_ESCRITA, base + ".txt")
        n = 2
        while os.path.exists(destino) or os.path.exists(os.path.join(PASTA_LOUVORES, os.path.basename(destino))):
            destino = os.path.join(PASTA_LOUVORES_ESCRITA, f"{base}_{n}.txt")
            n += 1

    cab = f"titulo: {titulo}\n" + (f"autor: {autor}\n" if autor else "")
    corpo = "\n\n".join("\n".join(e) for e in estrofes)
    with open(destino, "w", encoding="utf-8") as f:
        f.write(f"{cab}---\n{corpo}\n")
    return "louvores/" + os.path.basename(destino)


# ----------------------------------------------------------------------------
# Liturgias
# ----------------------------------------------------------------------------
def listar_jsons():
    mapa = {}
    pastas = [PASTA_LITURGIAS]
    if PASTA_LITURGIAS_ESCRITA != PASTA_LITURGIAS and os.path.isdir(PASTA_LITURGIAS_ESCRITA):
        pastas.append(PASTA_LITURGIAS_ESCRITA)
    for pasta in pastas:
        if not os.path.isdir(pasta):
            continue
        for f in os.listdir(pasta):
            if f.lower().endswith(".json") and not f.startswith("_"):
                mapa[f[:-5]] = os.path.getmtime(os.path.join(pasta, f))
    return sorted(mapa.keys(), key=lambda k: mapa[k], reverse=True)


def gravar_json(nome, dados):
    caminho = os.path.join(PASTA_LITURGIAS_ESCRITA, nome + ".json")
    with open(caminho, "w", encoding="utf-8") as f:
        json.dump(dados, f, ensure_ascii=False, indent=2)
    return caminho


def _resolver_louvores_dados(dados):
    """Garante que caminhos relativos de louvores apontem para DATA_DIR se editados lá."""
    copia = json.loads(json.dumps(dados))
    for item in copia.get("itens", []):
        if item.get("tipo") == "louvor" and item.get("arquivo", "").startswith("louvores/"):
            nome_arq = so_basename(item["arquivo"])
            cand_escrita = os.path.join(PASTA_LOUVORES_ESCRITA, nome_arq)
            if os.path.isfile(cand_escrita):
                item["arquivo"] = cand_escrita
    return copia


def gerar_liturgia(d):
    nome = nome_seguro(d.get("nome"))
    tipo_modelo = _tipo_modelo(d.get("modelo") or (d.get("dados") or {}).get("modelo"))
    dados = _resolver_louvores_dados(d.get("dados") or {})
    saida = os.path.join(PASTA_LITURGIAS_ESCRITA, nome + ".pptx")
    modelo = modelo_atual(tipo_modelo)

    if not EM_VERCEL and os.path.exists(saida) and not d.get("sobrescrever"):
        return {"ok": False, "existe": True, "nome": nome}
    if not os.path.exists(modelo):
        arq_esp = MODELOS_DEF[tipo_modelo]["arquivo"]
        return {"ok": False, "erro": f"Não encontrei o arquivo {arq_esp} no servidor. Adicione-o ou envie em “Modelo”."}

    gravar_json(nome, d.get("dados") or {})
    buf = BytesIO()
    try:
        total = gl.gerar_de_dados(modelo, dados, buf, APP_DIR, indices=indices_atuais(tipo_modelo))
        conteudo_pptx = buf.getvalue()
        with open(saida, "wb") as f:
            f.write(conteudo_pptx)
    except PermissionError:
        return {"ok": False, "erro": f"Não consegui gravar “{nome}.pptx”. Se ele estiver aberto no PowerPoint, feche e tente de novo."}
    except FileNotFoundError as e:
        return {"ok": False, "erro": f"Arquivo não encontrado: {e.filename}"}
    except KeyError as e:
        return {"ok": False, "erro": f"Faltou preencher um campo: {e}"}
    except Exception as e:
        return {"ok": False, "erro": str(e)}
    return {
        "ok": True,
        "nome": nome,
        "arquivo": nome + ".pptx",
        "slides": total,
        "pptx_base64": base64.b64encode(conteudo_pptx).decode("ascii"),
    }


def salvar_modelo_pptx(conteudo, tipo="padrao"):
    from pptx import Presentation

    tipo = _tipo_modelo(tipo)
    if not conteudo:
        raise ValueError("Envie um arquivo .pptx válido.")
    try:
        prs = Presentation(BytesIO(conteudo))
    except Exception:
        raise ValueError("O arquivo enviado não é um PowerPoint (.pptx) válido.")
    if len(prs.slides) < 1:
        raise ValueError("O modelo precisa ter pelo menos 1 slide.")
    destino = os.path.join(DATA_DIR, MODELOS_DEF[tipo]["arquivo"])
    with open(destino, "wb") as f:
        f.write(conteudo)
    return {
        "ok": True,
        "tipo": tipo,
        "total_slides": len(prs.slides),
        "slides": gl.inspecionar_modelo(destino),
        "indices": indices_atuais(tipo),
    }


def salvar_imagem(nome_original, conteudo):
    from PIL import Image

    im = Image.open(BytesIO(conteudo))
    formato = (im.format or "PNG").upper()
    if formato in ("JPEG", "PNG", "GIF", "BMP"):
        ext = {"JPEG": ".jpg", "PNG": ".png", "GIF": ".gif", "BMP": ".bmp"}[formato]
        mime = {"JPEG": "image/jpeg", "PNG": "image/png", "GIF": "image/gif", "BMP": "image/bmp"}[formato]
        dados = conteudo
    else:
        ext = ".png"
        mime = "image/png"
        buf = BytesIO()
        im.convert("RGBA").save(buf, "PNG")
        dados = buf.getvalue()

    if EM_VERCEL:
        return f"data:{mime};base64," + base64.b64encode(dados).decode("ascii")

    base, _ = os.path.splitext(so_basename(nome_original))
    base = slug(base) or "imagem"
    destino = os.path.join(PASTA_IMAGENS_ESCRITA, base + ext)
    n = 2
    while os.path.exists(destino):
        destino = os.path.join(PASTA_IMAGENS_ESCRITA, f"{base}_{n}{ext}")
        n += 1
    with open(destino, "wb") as f:
        f.write(dados)
    return "agenda_imagens/" + os.path.basename(destino)


# ----------------------------------------------------------------------------
# Servidor
# ----------------------------------------------------------------------------
class Handler(BaseHTTPRequestHandler):
    def log_message(self, *args):  # silencia o log no terminal
        pass

    # --- respostas ---
    def _json(self, obj, status=200):
        corpo = json.dumps(obj, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(corpo)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(corpo)

    def _arquivo(self, caminho, tipo, baixar_como=None):
        if not os.path.isfile(caminho):
            self._json({"erro": "Arquivo não encontrado."}, 404)
            return
        with open(caminho, "rb") as f:
            corpo = f.read()
        self.send_response(200)
        self.send_header("Content-Type", tipo)
        self.send_header("Content-Length", str(len(corpo)))
        self.send_header("Cache-Control", "no-store")
        if baixar_como:
            self.send_header("Content-Disposition", "attachment; filename*=UTF-8''" + quote(baixar_como))
        self.end_headers()
        self.wfile.write(corpo)

    def _corpo(self):
        n = int(self.headers.get("Content-Length") or 0)
        return self.rfile.read(n) if n else b""

    def _rota_e_query(self):
        url = urlparse(self.path)
        rota, q = url.path, parse_qs(url.query)
        if rota in ("/api/index.py", "/api/index"):
            rota = (q.get("__rota") or ["/"])[0]
            if not rota.startswith("/"):
                rota = "/" + rota
        return rota, q

    # --- rotas GET ---
    def do_GET(self):
        rota, q = self._rota_e_query()

        if rota in ("/", "/index.html"):
            self._arquivo(HTML, "text/html; charset=utf-8")
        elif rota == "/favicon.ico":
            self._arquivo(os.path.join(APP_DIR, "icone.ico"), "image/x-icon")
        elif rota == "/api/estado":
            self._json({
                "louvores": listar_louvores(),
                "modelo_ok": os.path.exists(modelo_atual("padrao")),
                "modelos": status_modelos(),
                "jsons": listar_jsons(),
            })
        elif rota == "/api/modelo":
            tipo = _tipo_modelo((q.get("tipo") or ["padrao"])[0])
            m = modelo_atual(tipo)
            modelo_ok = os.path.exists(m)
            self._json({
                "tipo": tipo,
                "nome": MODELOS_DEF[tipo]["nome"],
                "arquivo": MODELOS_DEF[tipo]["arquivo"],
                "modelo_ok": modelo_ok,
                "modelos": status_modelos(),
                "indices": indices_atuais(tipo),
                "padrao": gl.INDICES_MODELO,
                "slides": gl.inspecionar_modelo(m) if modelo_ok else [],
            })
        elif rota == "/api/louvores":
            self._json(listar_louvores())
        elif rota == "/api/biblia/livros":
            try:
                self._json({"livros": livros_ara()})
            except Exception as e:
                self._json({"erro": str(e)}, 500)
        elif rota == "/api/biblia/capitulo":
            try:
                livro_id = int((q.get("livro") or [""])[0])
                capitulo = int((q.get("capitulo") or [""])[0])
            except ValueError:
                self._json({"erro": "Selecione um livro e um capítulo válidos."}, 400)
                return
            try:
                livro = next((l for l in livros_ara() if l["id"] == livro_id), None)
                if not livro:
                    self._json({"erro": "Esse livro não existe na versão ARA."}, 404)
                    return
                if not 1 <= capitulo <= livro["capitulos"]:
                    self._json({"erro": "Esse capítulo não existe nesse livro."}, 400)
                    return
                self._json({
                    "livro": livro,
                    "capitulo": capitulo,
                    "versiculos": capitulo_ara(livro_id, capitulo),
                })
            except Exception as e:
                self._json({"erro": str(e)}, 500)
        elif rota == "/api/json":
            nome = nome_seguro((q.get("nome") or [""])[0])
            dados = ler_json(os.path.join(PASTA_LITURGIAS_ESCRITA, nome + ".json")) or ler_json(os.path.join(PASTA_LITURGIAS, nome + ".json"))
            self._json({"nome": nome, "dados": dados} if dados else {"erro": "Não encontrei esse JSON."}, 200 if dados else 404)
        elif rota.startswith("/agenda_imagens/"):
            arq = so_basename(unquote(rota[len("/agenda_imagens/"):]))
            ext = os.path.splitext(arq)[1].lower()
            tipo = {".png": "image/png", ".jpg": "image/jpeg", ".gif": "image/gif", ".bmp": "image/bmp"}.get(ext, "application/octet-stream")
            caminho = os.path.join(PASTA_IMAGENS_ESCRITA, arq)
            if not os.path.isfile(caminho):
                caminho = os.path.join(PASTA_IMAGENS, arq)
            self._arquivo(caminho, tipo)
        elif rota == "/download":
            arq = so_basename((q.get("f") or [""])[0])
            if not arq.lower().endswith(".pptx"):
                self._json({"erro": "Arquivo inválido."}, 400)
            else:
                caminho = os.path.join(PASTA_LITURGIAS_ESCRITA, arq)
                if not os.path.isfile(caminho):
                    caminho = os.path.join(PASTA_LITURGIAS, arq)
                self._arquivo(
                    caminho,
                    "application/vnd.openxmlformats-officedocument.presentationml.presentation",
                    baixar_como=arq,
                )
        else:
            self._json({"erro": "Rota não encontrada."}, 404)

    # --- rotas POST ---
    def do_POST(self):
        rota, q = self._rota_e_query()
        try:
            if rota == "/api/imagem":
                nome = unquote((q.get("nome") or ["imagem"])[0])
                self._json({"arquivo": salvar_imagem(nome, self._corpo())})
                return
            if rota == "/api/modelo/arquivo":
                tipo = _tipo_modelo((q.get("tipo") or ["padrao"])[0])
                self._json(salvar_modelo_pptx(self._corpo(), tipo))
                return

            d = json.loads(self._corpo().decode("utf-8") or "{}")
            if rota == "/api/modelo/indices":
                tipo = _tipo_modelo(d.get("tipo"))
                m = modelo_atual(tipo)
                if not os.path.exists(m):
                    raise ValueError(f"Envie o arquivo {MODELOS_DEF[tipo]['arquivo']} primeiro.")
                slides = gl.inspecionar_modelo(m)
                max_idx = len(slides) - 1
                novos = d.get("indices") or {}
                validados = {}
                for k in gl.INDICES_MODELO:
                    try:
                        val = int(novos.get(k))
                    except (TypeError, ValueError):
                        raise ValueError(f"Índice inválido para {k}.")
                    if not (0 <= val <= max_idx):
                        raise ValueError(f"O slide selecionado para {k} não existe no modelo (1–{len(slides)}).")
                    validados[k] = val
                destino_ind = os.path.join(DATA_DIR, MODELOS_DEF[tipo]["indices"])
                with open(destino_ind, "w", encoding="utf-8") as f:
                    json.dump(validados, f, ensure_ascii=False, indent=2)
                self._json({"ok": True, "tipo": tipo, "indices": validados})
            elif rota == "/api/salvar_json":
                nome = nome_seguro(d.get("nome"))
                gravar_json(nome, d.get("dados") or {})
                self._json({"ok": True, "nome": nome})
            elif rota == "/api/gerar":
                self._json(gerar_liturgia(d))
            elif rota == "/api/rascunho":
                with open(RASCUNHO, "w", encoding="utf-8") as f:
                    json.dump(d, f, ensure_ascii=False)
                self._json({"ok": True})
            else:
                self._json({"erro": "Rota não encontrada."}, 404)
        except ValueError as e:
            self._json({"erro": str(e)}, 400)
        except Exception as e:
            self._json({"erro": f"Erro inesperado: {e}"}, 500)


def main():
    host = os.environ.get("HOST", "0.0.0.0")
    porta = int(os.environ.get("PORT", "8765"))
    servidor = ThreadingHTTPServer((host, porta), Handler)

    print("=" * 56)
    print(f" Painel da Liturgia rodando em http://{host}:{porta}")
    print(" Para encerrar: aperte Ctrl+C.")
    print("=" * 56)
    if not os.path.exists(MODELO):
        print(" AVISO: modelo_liturgia.pptx não está nesta pasta.")
    try:
        servidor.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        servidor.server_close()


if __name__ == "__main__":
    main()
