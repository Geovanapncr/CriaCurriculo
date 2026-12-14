"""Gerador de Currículo com IA (Streamlit).

Rode com:  streamlit run bot_curriculo.py
"""
import os
import uuid

import streamlit as st
from dotenv import load_dotenv

from curriculo_docx import criar_curriculo
from ia import CurriculoIA

load_dotenv()
st.set_page_config(page_title="Gerador de Currículo com IA", page_icon="📄", layout="centered")

# ------------------------------------------------------------------ estado
for lista in ("formacoes", "experiencias", "qualificacoes", "habilidades"):
    st.session_state.setdefault(lista, [])
st.session_state.setdefault("sugestoes", {})   # id do campo -> texto sugerido pela IA
st.session_state.setdefault("analise", None)   # resultado da análise da vaga
st.session_state.setdefault("objetivo", "")
st.session_state.setdefault("vaga", "")


def _chave_secrets() -> str:
    try:
        return st.secrets.get("OPENAI_API_KEY", "")
    except Exception:  # não existe secrets.toml
        return ""


# ------------------------------------------------------------------ barra lateral
with st.sidebar:
    st.header("✨ Inteligência Artificial")
    chave = os.getenv("OPENAI_API_KEY") or _chave_secrets()
    if chave:
        st.success("IA ativada")
    else:
        chave = st.text_input("Chave da OpenAI", type="password",
                              help="Ou coloque OPENAI_API_KEY no arquivo .env")
        if not chave:
            st.info("Sem a chave, o gerador funciona normalmente, só que sem as funções de IA.")
    st.markdown(
        "**O que a IA faz:**\n"
        "- melhora o objetivo e as descrições\n"
        "- adapta o currículo a uma vaga\n"
        "- mede a compatibilidade com a vaga\n\n"
        "A IA **não inventa** experiências. Toda sugestão precisa ser aceita por você."
    )

IA_ATIVA = bool(chave)
SEM_IA = "Informe a chave da OpenAI na barra lateral para usar a IA."


def dados_curriculo() -> dict:
    s = st.session_state
    return {
        "nome_completo": s.get("nome_completo", ""),
        "telefone": s.get("telefone", ""),
        "email": s.get("email", ""),
        "endereco": s.get("endereco", ""),
        "linkedin": s.get("linkedin", ""),
        "objetivo": s.objetivo,
        "formacoes": s.formacoes,
        "experiencias": s.experiencias,
        "qualificacoes": s.qualificacoes,
        "habilidades": s.habilidades,
    }


def chamar_ia(metodo: str, *args):
    """Chama a IA mostrando um spinner e tratando erros sem derrubar a página."""
    try:
        with st.spinner("A IA está trabalhando..."):
            return getattr(CurriculoIA(api_key=chave), metodo)(*args)
    except Exception as exc:
        st.error(f"Não foi possível usar a IA: {exc}")
        return None


# ------------------------------------------------------------------ callbacks
def aceitar_objetivo(texto: str):
    st.session_state.objetivo = texto
    st.session_state.sugestoes.pop("objetivo", None)


def aceitar_descricao(lista: str, item_id: str):
    for item in st.session_state[lista]:
        if item["id"] == item_id:
            item["descricao"] = st.session_state.sugestoes.pop(item_id)


def descartar(chave_sugestao: str):
    st.session_state.sugestoes.pop(chave_sugestao, None)


def remover(lista: str, valor):
    if lista in ("formacoes", "experiencias"):
        st.session_state[lista] = [i for i in st.session_state[lista] if i["id"] != valor]
        st.session_state.sugestoes.pop(valor, None)
    else:
        st.session_state[lista].remove(valor)


def adicionar_habilidades_sugeridas():
    analise = st.session_state.analise
    for i, hab in enumerate(analise["habilidades_sugeridas"]):
        if st.session_state.get(f"hab_sug_{i}") and hab not in st.session_state.habilidades:
            st.session_state.habilidades.append(hab)


def mostrar_sugestao(chave_sugestao: str, ao_aceitar, args: tuple):
    sugestao = st.session_state.sugestoes.get(chave_sugestao)
    if not sugestao:
        return
    with st.container(border=True):
        st.markdown("**✨ Sugestão da IA**")
        linhas = sugestao.splitlines()
        st.markdown("\n".join(f"- {linha}" for linha in linhas) if len(linhas) > 1 else sugestao)
        c1, c2 = st.columns(2)
        c1.button("✅ Aceitar", key=f"ok_{chave_sugestao}", on_click=ao_aceitar, args=args)
        c2.button("Descartar", key=f"no_{chave_sugestao}", on_click=descartar, args=(chave_sugestao,))


def lista_de_itens(lista: str, titulo_do_item):
    """Mostra formações/experiências adicionadas, com IA e botão de remover."""
    for item in st.session_state[lista]:
        with st.expander(titulo_do_item(item), expanded=True):
            st.text(item["descricao"])
            c1, c2 = st.columns([2, 1])
            if c1.button("✨ Melhorar descrição com IA", key=f"ia_{item['id']}", disabled=not IA_ATIVA,
                         help=None if IA_ATIVA else SEM_IA):
                novo = chamar_ia("melhorar_descricao", titulo_do_item(item), item["descricao"],
                                 st.session_state.vaga)
                if novo:
                    st.session_state.sugestoes[item["id"]] = novo
            c2.button("🗑️ Remover", key=f"rm_{item['id']}", on_click=remover, args=(lista, item["id"]))
            mostrar_sugestao(item["id"], aceitar_descricao, (lista, item["id"]))


# ------------------------------------------------------------------ página
st.title("📄 Gerador de Currículo com IA")
st.write("Preencha seus dados, use a IA para melhorar os textos e baixe o currículo em Word.")
if st.session_state.vaga.strip():
    st.caption("🎯 Uma vaga foi informada: as sugestões da IA serão adaptadas para ela.")

aba_dados, aba_form, aba_exp, aba_hab, aba_vaga, aba_gerar = st.tabs(
    ["Dados", "Formação", "Experiência", "Habilidades", "🎯 Vaga", "📥 Gerar"]
)

# ---- Dados pessoais e objetivo
with aba_dados:
    st.text_input("Nome completo", key="nome_completo")
    c1, c2 = st.columns(2)
    c1.text_input("Telefone", key="telefone")
    c2.text_input("E-mail", key="email")
    c1.text_input("Endereço (Cidade, Estado)", key="endereco")
    c2.text_input("LinkedIn", key="linkedin")

    st.text_area("Objetivo", key="objetivo", placeholder="Ex.: Atuar como jovem aprendiz na área administrativa.")
    if st.button("✨ Melhorar objetivo com IA", disabled=not IA_ATIVA, help=None if IA_ATIVA else SEM_IA):
        novo = chamar_ia("melhorar_objetivo", dados_curriculo(), st.session_state.vaga)
        if novo:
            st.session_state.sugestoes["objetivo"] = novo
    if "objetivo" in st.session_state.sugestoes:
        mostrar_sugestao("objetivo", aceitar_objetivo, (st.session_state.sugestoes["objetivo"],))

# ---- Formação
with aba_form:
    with st.form("nova_formacao", clear_on_submit=True):
        st.subheader("Adicionar formação")
        curso = st.text_input("Curso")
        instituicao = st.text_input("Instituição")
        c1, c2 = st.columns(2)
        inicio = c1.text_input("Início")
        fim = c2.text_input("Fim ou previsão", placeholder="Atualmente")
        descricao = st.text_area("Descrição", help="Uma linha por tópico. Pode escrever do seu jeito e depois usar a IA.")
        if st.form_submit_button("Adicionar formação"):
            if curso and instituicao and inicio:
                st.session_state.formacoes.append({
                    "id": uuid.uuid4().hex, "curso": curso, "instituicao": instituicao,
                    "data_inicio": inicio, "data_fim": fim or "Atualmente", "descricao": descricao,
                })
                st.success("Formação adicionada!")
            else:
                st.error("Preencha curso, instituição e início.")
    lista_de_itens("formacoes", lambda f: f"{f['curso']} - {f['instituicao']} ({f['data_inicio']} - {f['data_fim']})")

# ---- Experiência
with aba_exp:
    with st.form("nova_experiencia", clear_on_submit=True):
        st.subheader("Adicionar experiência")
        empresa = st.text_input("Empresa")
        cargo = st.text_input("Cargo")
        c1, c2 = st.columns(2)
        inicio = c1.text_input("Início")
        fim = c2.text_input("Fim", placeholder="Atualmente")
        descricao = st.text_area("O que você fazia?",
                                 help="Escreva do seu jeito. A IA transforma em tópicos profissionais.")
        if st.form_submit_button("Adicionar experiência"):
            if empresa and cargo and inicio and descricao:
                st.session_state.experiencias.append({
                    "id": uuid.uuid4().hex, "empresa": empresa, "cargo": cargo,
                    "data_inicio_emprego": inicio, "data_fim_emprego": fim or "Atualmente",
                    "descricao": descricao,
                })
                st.success("Experiência adicionada!")
            else:
                st.error("Preencha empresa, cargo, início e descrição.")
    lista_de_itens(
        "experiencias",
        lambda e: f"{e['empresa']} - {e['cargo']} ({e['data_inicio_emprego']} - {e['data_fim_emprego']})",
    )

# ---- Qualificações e habilidades
with aba_hab:
    for lista, rotulo in (("qualificacoes", "Qualificação (curso, certificado, idioma...)"),
                          ("habilidades", "Habilidade")):
        with st.form(f"nova_{lista}", clear_on_submit=True):
            valor = st.text_input(rotulo)
            if st.form_submit_button("Adicionar") and valor.strip():
                if valor.strip() not in st.session_state[lista]:
                    st.session_state[lista].append(valor.strip())
        for v in st.session_state[lista]:
            c1, c2 = st.columns([5, 1])
            c1.write(f"• {v}")
            c2.button("🗑️", key=f"rm_{lista}_{v}", on_click=remover, args=(lista, v))
        st.divider()
    st.caption("💡 Na aba 🎯 Vaga, a IA sugere habilidades que você já demonstra e ainda não listou.")

# ---- Vaga: análise de compatibilidade
with aba_vaga:
    st.subheader("Adaptar o currículo para uma vaga")
    st.text_area("Cole aqui a descrição da vaga", key="vaga", height=220)
    st.caption("Depois de colar a vaga, os botões ✨ das outras abas passam a adaptar os textos para ela.")

    if st.button("🎯 Analisar compatibilidade", type="primary", disabled=not IA_ATIVA,
                 help=None if IA_ATIVA else SEM_IA):
        resultado = chamar_ia("analisar_vaga", dados_curriculo(), st.session_state.vaga)
        if resultado:
            st.session_state.analise = resultado

    a = st.session_state.analise
    if a:
        st.metric("Compatibilidade com a vaga", f"{a['compatibilidade']}%")
        st.progress(a["compatibilidade"] / 100)
        if a["resumo"]:
            st.write(a["resumo"])

        c1, c2 = st.columns(2)
        with c1:
            st.markdown("**✅ Pontos fortes**")
            for p in a["pontos_fortes"]:
                st.write(f"• {p}")
        with c2:
            st.markdown("**⚠️ Lacunas**")
            for p in a["lacunas"]:
                st.write(f"• {p}")

        if a["palavras_chave_ausentes"]:
            st.markdown("**🔑 Palavras-chave da vaga que não estão no currículo**")
            st.write(", ".join(a["palavras_chave_ausentes"]))
            st.caption("Inclua apenas as que correspondem a experiências que você realmente tem.")

        if a["habilidades_sugeridas"]:
            st.markdown("**🧩 Habilidades que você já demonstra e não listou**")
            for i, hab in enumerate(a["habilidades_sugeridas"]):
                st.checkbox(hab, key=f"hab_sug_{i}", value=True)
            st.button("Adicionar selecionadas às habilidades", on_click=adicionar_habilidades_sugeridas)

        if a["objetivo_sugerido"]:
            st.markdown("**🎯 Objetivo sugerido para esta vaga**")
            st.info(a["objetivo_sugerido"])
            st.button("Usar este objetivo", on_click=aceitar_objetivo, args=(a["objetivo_sugerido"],))

        if a["dicas"]:
            st.markdown("**💡 Dicas**")
            for d in a["dicas"]:
                st.write(f"• {d}")

# ---- Gerar
with aba_gerar:
    dados = dados_curriculo()
    faltando = [n for n, ok in (("nome", dados["nome_completo"].strip()),
                                ("pelo menos uma formação ou experiência",
                                 dados["formacoes"] or dados["experiencias"])) if not ok]
    if faltando:
        st.warning("Para gerar o currículo, preencha: " + " e ".join(faltando) + ".")
    else:
        st.success("Tudo pronto! Revise as abas e baixe o arquivo.")
        st.download_button(
            label="📄 Baixar currículo em Word",
            data=criar_curriculo(dados),
            file_name=f"curriculo_{dados['nome_completo'].strip().split()[0].lower()}.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            type="primary",
        )
