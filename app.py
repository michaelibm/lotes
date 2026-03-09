import io
import os
import re

from docx import Document
from docx.oxml.ns import qn
from flask import Flask, render_template, request, send_file
from pypdf import PdfReader

app = Flask(__name__)

# ── Configuração dos projetos ──────────────────────────────────────────────────

PROJETOS = {
    "santa_etelvina": {
        "nome": "Parque Santa Etelvina",
        "pdf": "entrada/Memoriais Descritivos- Parque Santa Etelvina assinado.pdf",
        "modelo": "modelos/MODELO MAT INDIVIDUAL SE.docx",
        "endereco_regex": r"\s*-\s*PQ\.\s*SANTA ETELVINA",
        "endereco_sufixo": " - Comunidade Parque Santa Etelvina, bairro Lago Azul, Manaus/AM",
        "boilerplate": (
            ", tudo em conformidade com planta e memorial descritivo assinado digitalmente "
            "pelo Responsável Técnico Diemison Monteiro - CREA: 13588. De  Imóvel este que "
            "faz parte de um todo maior, objeto de regularização fundiária requerido pelo "
            "Município de Manaus, através da Secretaria Municipal de Habitação e Assuntos "
            "Fundiários \u2013 SEMHAF, nos termos do art. 14, I e §1º da Lei nº 13.465/2017, "
            "consoante Certidão de Regularização Fundiária n.º 009/2025, datada de 14/08/2025, "
            "na modalidade Urbana de Interesse Social (REURB-S), destacado do todo maior "
            "devidamente registrado neste Cartório, no Livro 02 - Registro Geral, sob o nº "
            "XXXXX, em XX/XX/2026."
        ),
    },
    "rio_piorini": {
        "nome": "Rio Piorini",
        "pdf": "entrada/Memorial Descritivo - Rio Piorini 02 QD 118 120 123.pdf",
        "modelo": "modelos/TEXTO MODELO Rio Piorini.docx",
        "endereco_regex": r"\s*[\u2013\-]\s*RIO PIORINI",
        "endereco_sufixo": ", do LOTEAMENTO RIO PIORINI, Manaus/AM",
        "boilerplate": (
            " Imóvel este que faz parte de um todo maior, objeto de regularização fundiária "
            "requerido pelo Município de Manaus, através da Secretaria Municipal de Habitação "
            "e Assuntos Fundiários \u2013 SEMHAF, nos termos do art. 14, I e §1º da Lei nº 13.465/2017, "
            "consoante Certidão de Regularização Fundiária n.º 003/2025, datada de 15/04/2025, "
            "na modalidade Urbana de Interesse Social (REURB-S), destacado do todo maior "
            "devidamente registrado neste Cartório, no Livro 02 - Registro Geral, sob o nº "
            "110.427, em 04/06/2025."
        ),
    },
}

# Índice: { projeto_id: { "LOTE_QUADRA": dados } }
_indice: dict[str, dict] = {}


# ── Parsing ────────────────────────────────────────────────────────────────────

def normalizar(texto):
    return " ".join(texto.split())


def parse_memorial(texto, cfg):
    m = re.search(r"Im.vel:\s*LOTE\s+(\S+)\s+Quadra:\s*(\S+)", texto)
    if not m:
        return None
    lote = m.group(1).strip()
    quadra = m.group(2).strip()

    m = re.search(r"Endere.o:\s*(.+)", texto)
    endereco_raw = m.group(1).strip() if m else ""
    endereco = re.sub(cfg["endereco_regex"], cfg["endereco_sufixo"], endereco_raw)

    m_area = re.search(r".rea\s*\(m.\):\s*([\d,.]+)", texto)
    m_peri = re.search(r"Per.metro\s*\(m\):\s*([\d,.]+)", texto)
    area = m_area.group(1) if m_area else ""
    perimetro = m_peri.group(1) if m_peri else ""

    m = re.search(r"NORTE:\s*(.+?)(?=LESTE:|$)", texto, re.DOTALL)
    norte = normalizar(m.group(1)) if m else ""
    m = re.search(r"LESTE:\s*(.+?)(?=SUL:|$)", texto, re.DOTALL)
    leste = normalizar(m.group(1)) if m else ""
    m = re.search(r"SUL:\s*(.+?)(?=OESTE:|$)", texto, re.DOTALL)
    sul = normalizar(m.group(1)) if m else ""
    m = re.search(r"OESTE:\s*(.+?)(?=DESCRI|$)", texto, re.DOTALL)
    oeste = normalizar(m.group(1)) if m else ""

    m = re.search(r"DESCRI..O DO PER.METRO\s*(.+?)(?=_{3,}|$)", texto, re.DOTALL)
    if m:
        desc = normalizar(m.group(1))
        desc = re.sub(r",?\s*tudo em conformidade.*", "", desc, flags=re.DOTALL).strip()
        desc = re.sub(r"\s*Im.vel este que faz parte.*", "", desc, flags=re.DOTALL).strip()
    else:
        desc = ""

    return {
        "lote": lote,
        "quadra": quadra,
        "endereco": endereco,
        "area": area,
        "perimetro": perimetro,
        "norte": norte,
        "leste": leste,
        "sul": sul,
        "oeste": oeste,
        "descricao": desc,
    }


def carregar_projeto(projeto_id):
    cfg = PROJETOS[projeto_id]
    print(f"Carregando PDF: {cfg['nome']}...")
    reader = PdfReader(cfg["pdf"])
    text = "".join(
        p.extract_text() + "\n" for p in reader.pages if p.extract_text()
    )
    partes = re.split(r"M E M O R I A L\s+D E S C R I T I V O", text)
    indice = {}
    for parte in partes[1:]:
        dados = parse_memorial(parte, cfg)
        if dados:
            chave = f"{dados['lote'].upper()}_{dados['quadra']}"
            indice[chave] = dados
    print(f"  ok: {len(indice)} memoriais indexados.")
    return indice


def carregar_todos():
    for pid in PROJETOS:
        _indice[pid] = carregar_projeto(pid)


# ── Geração do DOCX ────────────────────────────────────────────────────────────

def montar_texto_p0(dados, cfg):
    return (
        f"IMOVEL: LOTE {dados['lote']}, da QUADRA {dados['quadra']}, situado na "
        f"{dados['endereco']}, com área de {dados['area']}m² e perímetro de {dados['perimetro']}m, "
        f"com os seguintes limites e confrontações: "
        f"NORTE: {dados['norte']} "
        f"LESTE: {dados['leste']} "
        f"SUL: {dados['sul']} "
        f"OESTE: {dados['oeste']} "
        f"DESCRIÇÃO DO PERÍMETRO: {dados['descricao']}"
        f"{cfg['boilerplate']}"
    )


def substituir_paragrafo(paragrafo, novo_texto):
    p_elem = paragrafo._p
    primeiro_run = paragrafo.runs[0] if paragrafo.runs else None

    for r in p_elem.findall(qn("w:r")):
        p_elem.remove(r)

    def add_run(texto, bold=False):
        run = paragrafo.add_run(texto)
        run.bold = bold
        if primeiro_run and primeiro_run.font.name:
            run.font.name = primeiro_run.font.name
        if primeiro_run and primeiro_run.font.size:
            run.font.size = primeiro_run.font.size

    tokens = re.split(
        r"(IMOVEL:|LOTE \S+, da QUADRA \S+|NORTE:|LESTE:|SUL:|OESTE:|DESCRIÇÃO DO PERÍMETRO:)",
        novo_texto,
    )
    palavras_bold = {"IMOVEL:", "NORTE:", "LESTE:", "SUL:", "OESTE:", "DESCRIÇÃO DO PERÍMETRO:"}

    for token in tokens:
        if not token:
            continue
        if token in palavras_bold:
            add_run(token, bold=True)
        elif re.match(r"LOTE \S+, da QUADRA \S+", token):
            add_run(token, bold=True)
        else:
            add_run(token, bold=False)


def gerar_docx_em_memoria(dados, projeto_id) -> io.BytesIO:
    cfg = PROJETOS[projeto_id]
    doc = Document(cfg["modelo"])
    substituir_paragrafo(doc.paragraphs[0], montar_texto_p0(dados, cfg))
    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf


# ── Rotas ──────────────────────────────────────────────────────────────────────

@app.route("/")
def index():
    projetos_info = {
        pid: {
            "nome": cfg["nome"],
            "total": len(_indice.get(pid, {})),
            "lotes": sorted(_indice.get(pid, {}).keys()),
        }
        for pid, cfg in PROJETOS.items()
    }
    return render_template("index.html", projetos=projetos_info)


@app.route("/gerar", methods=["POST"])
def gerar():
    projeto_id = request.form.get("projeto", "").strip()
    lote = request.form.get("lote", "").strip().upper()
    quadra = request.form.get("quadra", "").strip()

    projetos_info = {
        pid: {
            "nome": cfg["nome"],
            "total": len(_indice.get(pid, {})),
            "lotes": sorted(_indice.get(pid, {}).keys()),
        }
        for pid, cfg in PROJETOS.items()
    }

    if projeto_id not in PROJETOS:
        return render_template("index.html", projetos=projetos_info,
                               erro="Projeto inválido.", projeto_ativo=projeto_id)

    chave = f"{lote}_{quadra}"
    dados = _indice.get(projeto_id, {}).get(chave)

    if not dados:
        return render_template("index.html", projetos=projetos_info,
                               erro=f"Lote {lote} da Quadra {quadra} não encontrado.",
                               projeto_ativo=projeto_id)

    buf = gerar_docx_em_memoria(dados, projeto_id)
    nome_arquivo = f"LOTE_{lote}_QUADRA_{quadra}.docx"
    return send_file(
        buf,
        as_attachment=True,
        download_name=nome_arquivo,
        mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    )


# ── Init ───────────────────────────────────────────────────────────────────────

carregar_todos()

if __name__ == "__main__":
    port = int(os.environ.get("PORT", 8742))
    app.run(host="0.0.0.0", port=port, debug=False)
