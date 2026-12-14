"""Testes sem custo: usam um cliente falso no lugar da OpenAI.

    pytest -q
"""
import json
from types import SimpleNamespace

import pytest
from docx import Document

from curriculo_docx import criar_curriculo
from ia import CurriculoIA, curriculo_em_texto

CV = {
    "nome_completo": "Maria Silva",
    "telefone": "(11) 99999-0000",
    "email": "maria@email.com",
    "endereco": "Santo André, SP",
    "linkedin": "",
    "objetivo": "Quero trabalhar com dados.",
    "formacoes": [{"curso": "Ciência da Computação", "instituicao": "UFABC", "data_inicio": "2022",
                   "data_fim": "2026", "descricao": "Projetos de IA\n- Monitoria de cálculo"}],
    "experiencias": [{"empresa": "Loja X", "cargo": "Assistente", "data_inicio_emprego": "2023",
                      "data_fim_emprego": "Atualmente", "descricao": "Fazia planilhas de vendas no Excel"}],
    "qualificacoes": ["Inglês avançado"],
    "habilidades": ["Python"],
}


class ClienteFalso:
    """Imita client.chat.completions.create e guarda as mensagens enviadas."""

    def __init__(self, resposta: dict | str):
        self.resposta = resposta if isinstance(resposta, str) else json.dumps(resposta)
        self.enviado = []
        self.chat = SimpleNamespace(completions=SimpleNamespace(create=self._create))

    def _create(self, **kwargs):
        self.enviado.append(kwargs)
        return SimpleNamespace(choices=[SimpleNamespace(message=SimpleNamespace(content=self.resposta))])


# ------------------------------------------------------------------ Word
def test_docx_contem_secoes_e_nao_fica_todo_em_negrito():
    doc = Document(criar_curriculo(CV))
    textos = [p.text for p in doc.paragraphs]
    for secao in ("OBJETIVO", "FORMAÇÃO ACADÊMICA", "EXPERIÊNCIA PROFISSIONAL", "QUALIFICAÇÕES", "HABILIDADES"):
        assert secao in textos
    # o estilo Normal não pode ficar em negrito (bug da versão anterior)
    assert not doc.styles["Normal"].font.bold
    # cada linha da descrição vira um tópico, sem o "-" do início
    assert "Monitoria de cálculo" in textos and "Projetos de IA" in textos
    # contato vazio (LinkedIn) não deixa um " | " sobrando no fim
    assert "(11) 99999-0000 | maria@email.com | Santo André, SP" in textos


def test_docx_sem_experiencias_omite_secao():
    cv = {**CV, "experiencias": []}
    textos = [p.text for p in Document(criar_curriculo(cv)).paragraphs]
    assert "EXPERIÊNCIA PROFISSIONAL" not in textos


# ------------------------------------------------------------------ IA
def test_curriculo_em_texto_inclui_tudo():
    texto = curriculo_em_texto(CV)
    assert "UFABC" in texto and "Loja X" in texto and "Python" in texto


def test_melhorar_descricao_vira_topicos_e_envia_a_vaga():
    cliente = ClienteFalso({"topicos": ["Elaborei planilhas de vendas no Excel", "Apoiei a gestão da loja"]})
    ia = CurriculoIA(client=cliente, model="teste")
    resultado = ia.melhorar_descricao("Loja X - Assistente", "Fazia planilhas", vaga="Analista de dados")
    assert resultado == "Elaborei planilhas de vendas no Excel\nApoiei a gestão da loja"
    enviado = cliente.enviado[0]
    assert enviado["response_format"] == {"type": "json_object"}
    assert "Analista de dados" in enviado["messages"][1]["content"]
    assert "Nunca invente" in enviado["messages"][0]["content"]


def test_melhorar_descricao_vazia_da_erro_sem_chamar_api():
    cliente = ClienteFalso({"topicos": []})
    with pytest.raises(ValueError):
        CurriculoIA(client=cliente).melhorar_descricao("x", "   ")
    assert cliente.enviado == []


def test_analisar_vaga_normaliza_resposta():
    cliente = ClienteFalso({
        "compatibilidade": 140,                       # fora da faixa -> vira 100
        "resumo": "Bom perfil",
        "pontos_fortes": ["Python", ""],
        "lacunas": ["SQL"],
        "palavras_chave_ausentes": ["Power BI"],
        "habilidades_sugeridas": ["python", "Excel"],  # "python" já está na lista -> removida
        "objetivo_sugerido": "Atuar como analista de dados júnior.",
        "dicas": ["a", "b", "c", "d", "e", "f"],      # no máximo 5
    })
    r = CurriculoIA(client=cliente).analisar_vaga(CV, "Vaga de analista de dados com SQL e Power BI")
    assert r["compatibilidade"] == 100
    assert r["pontos_fortes"] == ["Python"]
    assert r["habilidades_sugeridas"] == ["Excel"]
    assert len(r["dicas"]) == 5


def test_resposta_invalida_vira_erro_amigavel():
    with pytest.raises(ValueError, match="inválida"):
        CurriculoIA(client=ClienteFalso("isso não é json")).melhorar_objetivo(CV)


# ------------------------------------------------------------------ interface
def test_app_abre_e_gera_curriculo(monkeypatch):
    from streamlit.testing.v1 import AppTest

    monkeypatch.delenv("OPENAI_API_KEY", raising=False)
    monkeypatch.setattr("dotenv.load_dotenv", lambda *a, **k: None)
    at = AppTest.from_file("../bot_curriculo.py", default_timeout=30).run()
    assert not at.exception

    at.text_input(key="nome_completo").input("Maria Silva")
    at.session_state["experiencias"] = [{**CV["experiencias"][0], "id": "abc"}]
    at.run()
    assert not at.exception
    assert any("Tudo pronto" in s.value for s in at.success)


def test_app_fluxo_ia_sugerir_e_aceitar_objetivo(monkeypatch):
    from streamlit.testing.v1 import AppTest

    import ia

    class IAFalsa:
        def __init__(self, *a, **k):
            pass

        def melhorar_objetivo(self, cv, vaga=""):
            return "Atuar como analista de dados júnior."

    monkeypatch.setenv("OPENAI_API_KEY", "sk-teste")
    monkeypatch.setattr(ia, "CurriculoIA", IAFalsa)
    at = AppTest.from_file("../bot_curriculo.py", default_timeout=30).run()

    botao = next(b for b in at.button if "Melhorar objetivo" in b.label)
    botao.click().run()
    assert at.session_state["sugestoes"]["objetivo"] == "Atuar como analista de dados júnior."

    next(b for b in at.button if b.label == "✅ Aceitar").click().run()
    assert not at.exception
    assert at.session_state["objetivo"] == "Atuar como analista de dados júnior."
    assert "objetivo" not in at.session_state["sugestoes"]
