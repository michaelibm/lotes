import os
import re
from docx import Document
from docx.oxml.ns import qn
from pypdf import PdfReader

PDF_PATH = "entrada/Memoriais Descritivos- Parque Santa Etelvina assinado.pdf"
MODELO_DOCX = "modelos/MODELO MAT INDIVIDUAL SE.docx"
OUT_DIR = "output"

# Texto fixo que aparece no final de todo memorial (após a descrição do perímetro)
BOILERPLATE_FIM = (
    ", tudo em conformidade com planta e memorial descritivo assinado digitalmente "
    "pelo Responsável Técnico Diemison Monteiro - CREA: 13588. De  Imóvel este que "
    "faz parte de um todo maior, objeto de regularização fundiária requerido pelo "
    "Município de Manaus, através da Secretaria Municipal de Habitação e Assuntos "
    "Fundiários \u2013 SEMHAF, nos termos do art. 14, I e §1º da Lei nº 13.465/2017, "
    "consoante Certidão de Regularização Fundiária n.º 009/2025, datada de 14/08/2025, "
    "na modalidade Urbana de Interesse Social (REURB-S), destacado do todo maior "
    "devidamente registrado neste Cartório, no Livro 02 - Registro Geral, sob o nº "
    "XXXXX, em XX/XX/2026."
)


def extract_pdf_text(pdf_path):
    reader = PdfReader(pdf_path)
    text = ""
    for page in reader.pages:
        page_text = page.extract_text()
        if page_text:
            text += page_text + "\n"
    return text


def split_memoriais(text):
    """Divide o PDF pelos separadores 'M E M O R I A L   D E S C R I T I V O'."""
    parts = re.split(r"M E M O R I A L\s+D E S C R I T I V O", text)
    return parts[1:]  # ignora a parte do índice inicial


def normalizar(texto):
    """Remove quebras de linha e espaços extras."""
    return " ".join(texto.split())


def parse_memorial(texto):
    """Extrai os campos estruturados de um memorial descritivo."""

    # Lote e Quadra
    m = re.search(r"Im.vel:\s*LOTE\s+(\S+)\s+Quadra:\s*(\S+)", texto)
    if not m:
        return None
    lote = m.group(1).strip()
    quadra = m.group(2).strip()

    # Endereço
    m = re.search(r"Endere.o:\s*(.+)", texto)
    endereco_raw = m.group(1).strip() if m else ""
    # Remove trecho "- PQ. SANTA ETELVINA" e substitui pela descrição completa
    endereco = re.sub(
        r"\s*-\s*PQ\.\s*SANTA ETELVINA",
        " - Comunidade Parque Santa Etelvina, bairro Lago Azul, Manaus/AM",
        endereco_raw,
    )

    # Área e Perímetro
    m_area = re.search(r".rea\s*\(m.\):\s*([\d,.]+)", texto)
    m_peri = re.search(r"Per.metro\s*\(m\):\s*([\d,.]+)", texto)
    area = m_area.group(1) if m_area else ""
    perimetro = m_peri.group(1) if m_peri else ""

    # Confrontações individuais
    m = re.search(r"NORTE:\s*(.+?)(?=LESTE:|$)", texto, re.DOTALL)
    norte = normalizar(m.group(1)) if m else ""

    m = re.search(r"LESTE:\s*(.+?)(?=SUL:|$)", texto, re.DOTALL)
    leste = normalizar(m.group(1)) if m else ""

    m = re.search(r"SUL:\s*(.+?)(?=OESTE:|$)", texto, re.DOTALL)
    sul = normalizar(m.group(1)) if m else ""

    m = re.search(r"OESTE:\s*(.+?)(?=DESCRI|$)", texto, re.DOTALL)
    oeste = normalizar(m.group(1)) if m else ""

    # Descrição do perímetro (até a assinatura)
    m = re.search(r"DESCRI..O DO PER.METRO\s*(.+?)(?=_{3,}|$)", texto, re.DOTALL)
    if m:
        desc = normalizar(m.group(1))
        # Remove a frase final "tudo em conformidade..." caso já exista no PDF
        desc = re.sub(r",?\s*tudo em conformidade.*", "", desc, flags=re.DOTALL).strip()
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


def montar_texto_paragrafo0(d):
    """Monta o texto narrativo completo do parágrafo 0."""
    return (
        f"IMOVEL: LOTE {d['lote']}, da QUADRA {d['quadra']}, situado na "
        f"{d['endereco']}, com área de {d['area']}m² e perímetro de {d['perimetro']}m, "
        f"com os seguintes limites e confrontações: "
        f"NORTE: {d['norte']} "
        f"LESTE: {d['leste']} "
        f"SUL: {d['sul']} "
        f"OESTE: {d['oeste']} "
        f"DESCRIÇÃO DO PERÍMETRO: {d['descricao']}"
        f"{BOILERPLATE_FIM}"
    )


def substituir_texto_paragrafo(paragrafo, novo_texto):
    """
    Substitui o conteúdo de um parágrafo preservando o estilo do parágrafo.
    Mantém a formatação do primeiro run (fonte, tamanho) e usa bold/normal
    com base nas seções semânticas do texto.
    """
    p_elem = paragrafo._p

    # Salva referência ao primeiro run para copiar propriedades de fonte
    primeiro_run = paragrafo.runs[0] if paragrafo.runs else None

    # Remove todos os runs existentes (elementos 'r' dentro do parágrafo)
    for r in p_elem.findall(qn("w:r")):
        p_elem.remove(r)

    def add_run(texto, bold=False):
        """Adiciona um run ao parágrafo com formatação escolhida."""
        run = paragrafo.add_run(texto)
        run.bold = bold
        # Copia fonte e tamanho do run original
        if primeiro_run and primeiro_run.font.name:
            run.font.name = primeiro_run.font.name
        if primeiro_run and primeiro_run.font.size:
            run.font.size = primeiro_run.font.size

    # Monta o parágrafo com formatação semântica:
    # Palavras-chave em negrito, restante em normal
    # Faz o parsing básico do texto para aplicar bold nas seções corretas
    # Padrão: palavras-chave em maiúsculas ficam em bold
    tokens = re.split(
        r"(IMOVEL:|LOTE \S+, da QUADRA \S+|NORTE:|LESTE:|SUL:|OESTE:|DESCRIÇÃO DO PERÍMETRO:)",
        novo_texto,
    )

    palavras_bold = {
        "IMOVEL:",
        "NORTE:",
        "LESTE:",
        "SUL:",
        "OESTE:",
        "DESCRIÇÃO DO PERÍMETRO:",
    }

    for token in tokens:
        if not token:
            continue
        # Verifica se é uma palavra-chave bold
        if token in palavras_bold:
            add_run(token, bold=True)
        elif re.match(r"LOTE \S+, da QUADRA \S+", token):
            add_run(token, bold=True)
        else:
            add_run(token, bold=False)


def gerar_doc(dados):
    """Gera um arquivo .docx para cada memorial."""
    doc = Document(MODELO_DOCX)

    texto_p0 = montar_texto_paragrafo0(dados)
    substituir_texto_paragrafo(doc.paragraphs[0], texto_p0)

    nome = f"LOTE_{dados['lote']}_QUADRA_{dados['quadra']}.docx"
    caminho = os.path.join(OUT_DIR, nome)
    doc.save(caminho)
    print(f"Gerado: {nome}")


def main(limite=None):
    os.makedirs(OUT_DIR, exist_ok=True)

    print("Lendo PDF...")
    texto = extract_pdf_text(PDF_PATH)

    print("Separando memoriais...")
    memoriais = split_memoriais(texto)
    print(f"Total de memoriais encontrados: {len(memoriais)}")

    gerados = 0
    erros = 0

    for i, memorial in enumerate(memoriais):
        if limite and gerados >= limite:
            break

        dados = parse_memorial(memorial)

        if dados is None:
            print(f"  [AVISO] Memorial {i+1}: não foi possível extrair lote/quadra")
            erros += 1
            continue

        try:
            gerar_doc(dados)
            gerados += 1
        except Exception as e:
            print(f"  [ERRO] LOTE {dados['lote']} QUADRA {dados['quadra']}: {e}")
            erros += 1

    print(f"\nConcluído: {gerados} gerados, {erros} erros.")


if __name__ == "__main__":
    # Para testar apenas os primeiros N, use: main(limite=5)
    # Para gerar todos: main()
    main()
