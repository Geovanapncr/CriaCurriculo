"""Geração do currículo em Word (.docx).

A formatação é aplicada em cada trecho de texto (run), e não no estilo do parágrafo.
Na versão anterior, `p.style.font.bold = True` alterava o estilo "Normal" do documento
inteiro e deixava todo o currículo em negrito.
"""
from io import BytesIO

from docx import Document
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT
from docx.shared import Inches, Pt, RGBColor

FONTE = "Arial"
PRETO = RGBColor(0, 0, 0)


def _texto(paragrafo, texto, tamanho=11, negrito=False, cor=PRETO):
    run = paragrafo.add_run(texto)
    run.bold = negrito
    run.font.name = FONTE
    run.font.size = Pt(tamanho)
    run.font.color.rgb = cor
    return run


def _linhas(texto: str) -> list[str]:
    """Divide uma descrição em tópicos: cada linha vira um bullet (sem '-' ou '•' no início)."""
    linhas = [linha.strip().lstrip("-•*").strip() for linha in (texto or "").splitlines()]
    return [linha for linha in linhas if linha]


def criar_curriculo(form: dict) -> BytesIO:
    doc = Document()

    estilo = doc.styles["Normal"]
    estilo.font.name = FONTE
    estilo.font.size = Pt(11)

    secao = doc.sections[0]
    secao.left_margin = secao.right_margin = Inches(0.75)
    secao.top_margin = secao.bottom_margin = Inches(0.5)

    def titulo_secao(nome):
        linha = doc.add_paragraph()
        _texto(linha, "_" * 85, tamanho=10)
        linha.paragraph_format.space_after = Pt(0)
        p = doc.add_paragraph()
        _texto(p, nome, tamanho=13, negrito=True)
        p.paragraph_format.space_after = Pt(6)

    def bullet(texto):
        p = doc.add_paragraph(style="List Bullet")
        _texto(p, texto)
        p.paragraph_format.left_indent = Inches(0.25)
        p.paragraph_format.space_after = Pt(2)

    def item(titulo, descricao):
        p = doc.add_paragraph()
        _texto(p, titulo, negrito=True)
        p.paragraph_format.space_before = Pt(6)
        p.paragraph_format.space_after = Pt(2)
        for linha in _linhas(descricao):
            bullet(linha)

    # Nome e contatos
    p = doc.add_paragraph()
    _texto(p, (form.get("nome_completo") or "").upper(), tamanho=16, negrito=True)
    p.paragraph_format.space_after = Pt(2)

    contatos = [form.get(c, "").strip() for c in ("telefone", "email", "endereco", "linkedin")]
    p = doc.add_paragraph()
    _texto(p, " | ".join(c for c in contatos if c))
    p.paragraph_format.space_after = Pt(10)

    if form.get("objetivo", "").strip():
        titulo_secao("OBJETIVO")
        p = doc.add_paragraph()
        _texto(p, form["objetivo"].strip())

    if form.get("formacoes"):
        titulo_secao("FORMAÇÃO ACADÊMICA")
        for f in form["formacoes"]:
            item(f"{f['curso']} - {f['instituicao']} ({f['data_inicio']} - {f['data_fim']})", f.get("descricao", ""))

    if form.get("experiencias"):
        titulo_secao("EXPERIÊNCIA PROFISSIONAL")
        for e in form["experiencias"]:
            item(
                f"{e['empresa']} - {e['cargo']} ({e['data_inicio_emprego']} - {e['data_fim_emprego']})",
                e.get("descricao", ""),
            )

    if form.get("qualificacoes"):
        titulo_secao("QUALIFICAÇÕES")
        for q in form["qualificacoes"]:
            bullet(q)

    if form.get("habilidades"):
        titulo_secao("HABILIDADES")
        for h in form["habilidades"]:
            bullet(h)

    rodape = doc.sections[0].footer.paragraphs[0]
    rodape.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    _texto(rodape, "Gerado por Geovana Panciera", tamanho=9)

    buffer = BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return buffer
