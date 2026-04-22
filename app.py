"""
Gran Cursos — Formatador Automático de Apresentações
API Flask que recebe um PPTX e devolve o mesmo PPTX no padrão Gran.

Uso:
  POST /formatar
  Body: multipart/form-data com campo "arquivo" contendo o .pptx
  Retorna: o arquivo .pptx formatado para download
"""

import io
import os
import logging
from flask import Flask, request, send_file, jsonify
from pptx import Presentation
from pptx.util import Pt, Emu

# ── Configuração ──────────────────────────────────────────────────────────────

logging.basicConfig(level=logging.INFO)
log = logging.getLogger(__name__)

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 100 * 1024 * 1024  # 100 MB

# Caminho do background Gran (image1.jpg que está na mesma pasta)
BG_PATH = os.path.join(os.path.dirname(__file__), "gran_background.jpg")

# Fontes que serão substituídas pelas fontes Gran
FONTES_SUBSTITUIR = {
    "Calibri", "Arial", "Helvetica", "Helvetica Neue",
    "Times New Roman", "Times", "Open Sans", "Roboto",
    "Lato", "Nunito", "Poppins", "Montserrat", "Raleway",
    "Trebuchet MS", "Georgia", "Verdana", "Tahoma",
    "Century Gothic", "Gill Sans", "Futura", "Garamond",
}

FONTE_TITULO = "Margem Medium"
FONTE_CORPO  = "Source Sans Pro"

# Tamanho mínimo (pt) para considerar um run como título
TAMANHO_TITULO_PT = 24


# ── Funções principais ────────────────────────────────────────────────────────

def aplicar_fundo_gran(slide, prs):
    """
    Insere o background Gran (barra navy + logo) como camada
    mais abaixo de todos os elementos do slide.
    """
    slide_w = prs.slide_width
    slide_h = prs.slide_height

    # Adiciona a imagem Gran como fundo
    pic = slide.shapes.add_picture(BG_PATH, Emu(0), Emu(0), slide_w, slide_h)

    # Move para o fundo (posição 2 no spTree — depois dos dois elementos fixos)
    spTree = slide.shapes._spTree
    pic_elem = pic._element
    spTree.remove(pic_elem)
    spTree.insert(2, pic_elem)


def substituir_fontes(prs):
    """
    Percorre todos os slides e substitui fontes genéricas
    pelas fontes padrão Gran (Margem Medium para títulos,
    Source Sans Pro para corpo).
    """
    for slide in prs.slides:
        for shape in slide.shapes:
            if not shape.has_text_frame:
                continue
            for para in shape.text_frame.paragraphs:
                for run in para.runs:
                    nome_fonte = run.font.name
                    if not nome_fonte:
                        continue
                    # Verifica se a fonte está na lista de substituição
                    # (comparação case-insensitive)
                    nome_normalizado = nome_fonte.strip()
                    deve_substituir = any(
                        nome_normalizado.lower() == f.lower()
                        for f in FONTES_SUBSTITUIR
                    )
                    if not deve_substituir:
                        continue

                    # Decide qual fonte Gran usar:
                    # bold OU tamanho grande → Margem Medium (título)
                    # senão → Source Sans Pro (corpo)
                    tamanho = run.font.size
                    tamanho_pt = (tamanho / 12700) if tamanho else 0
                    is_titulo = (
                        run.font.bold is True or
                        tamanho_pt >= TAMANHO_TITULO_PT
                    )
                    run.font.name = FONTE_TITULO if is_titulo else FONTE_CORPO


def formatar_apresentacao(arquivo_bytes: bytes) -> bytes:
    """
    Recebe o conteúdo binário de um .pptx,
    aplica o padrão Gran e devolve o binário formatado.
    """
    # Carrega a apresentação do professor
    prs = Presentation(io.BytesIO(arquivo_bytes))
    log.info(f"Apresentação carregada: {len(prs.slides)} slides")

    # 1. Aplica o background Gran em todos os slides
    for i, slide in enumerate(prs.slides):
        try:
            aplicar_fundo_gran(slide, prs)
        except Exception as e:
            log.warning(f"Slide {i+1}: erro ao aplicar fundo — {e}")

    # 2. Substitui as fontes
    try:
        substituir_fontes(prs)
    except Exception as e:
        log.warning(f"Erro na substituição de fontes — {e}")

    # 3. Salva e retorna como bytes
    output = io.BytesIO()
    prs.save(output)
    output.seek(0)
    log.info("Formatação concluída com sucesso")
    return output.read()


# ── Rotas da API ──────────────────────────────────────────────────────────────

@app.route("/", methods=["GET"])
def home():
    """Rota de verificação — confirma que a API está online."""
    return jsonify({
        "status": "online",
        "servico": "Gran Formatter API",
        "uso": "POST /formatar com campo 'arquivo' contendo o .pptx"
    })


@app.route("/formatar", methods=["POST"])
def formatar():
    """
    Recebe um .pptx via multipart/form-data,
    formata no padrão Gran e devolve para download.
    """
    # Valida se o arquivo foi enviado
    if "arquivo" not in request.files:
        return jsonify({"erro": "Nenhum arquivo enviado. Use o campo 'arquivo'."}), 400

    arquivo = request.files["arquivo"]

    if arquivo.filename == "":
        return jsonify({"erro": "Nome de arquivo vazio."}), 400

    if not arquivo.filename.lower().endswith(".pptx"):
        return jsonify({"erro": "Apenas arquivos .pptx são aceitos."}), 400

    # Lê o conteúdo
    conteudo = arquivo.read()
    if len(conteudo) == 0:
        return jsonify({"erro": "Arquivo vazio."}), 400

    log.info(f"Recebido: {arquivo.filename} ({len(conteudo)/1024:.0f} KB)")

    # Formata
    try:
        resultado = formatar_apresentacao(conteudo)
    except Exception as e:
        log.error(f"Erro ao formatar: {e}")
        return jsonify({"erro": f"Erro ao processar o arquivo: {str(e)}"}), 500

    # Prepara o nome do arquivo de saída
    nome_original = os.path.splitext(arquivo.filename)[0]
    nome_saida = f"{nome_original}_Gran.pptx"

    # Retorna o arquivo formatado
    return send_file(
        io.BytesIO(resultado),
        mimetype="application/vnd.openxmlformats-officedocument.presentationml.presentation",
        as_attachment=True,
        download_name=nome_saida
    )


# ── Inicialização ─────────────────────────────────────────────────────────────

if __name__ == "__main__":
    # Verifica se o background Gran existe
    if not os.path.exists(BG_PATH):
        log.error(f"ERRO: arquivo gran_background.jpg não encontrado em {BG_PATH}")
        exit(1)

    log.info("Gran Formatter API iniciando...")
    port = int(os.environ.get("PORT", 8080))
    app.run(host="0.0.0.0", port=port, debug=False)
