# 📄 CriaCurriculo — Gerador de Currículo com IA

Aplicação em Streamlit que gera um currículo profissional em Word (.docx) e usa IA
(OpenAI) para **melhorar os textos** e **adaptar o currículo a uma vaga**.

## Funcionalidades

**Gerador**
- Dados pessoais, objetivo, formações, experiências, qualificações e habilidades
- Itens adicionados aparecem na tela e podem ser removidos
- Currículo em Word com layout limpo: cada linha da descrição vira um tópico

**IA**
- ✨ **Melhorar objetivo:** reescreve o objetivo de forma clara e específica
- ✨ **Melhorar descrição:** transforma "fazia planilhas no Excel" em tópicos com verbos de ação
- 🎯 **Análise de vaga:** cole a descrição de uma vaga e receba:
  - nota de compatibilidade (0–100%)
  - pontos fortes e lacunas
  - palavras-chave da vaga que faltam no currículo
  - habilidades que você **já demonstra** mas não listou (adicionadas com um clique)
  - objetivo adaptado para a vaga e dicas práticas
- Quando uma vaga é informada, todas as melhorias passam a ser direcionadas para ela

## IA responsável

| Decisão | Por quê |
|---|---|
| A IA **nunca inventa** experiências, números, cursos ou ferramentas (regra em todos os prompts) | Currículo com informação falsa prejudica o candidato |
| Toda sugestão aparece para **aceitar ou descartar** | A pessoa sempre tem a palavra final (*human-in-the-loop*) |
| Habilidades sugeridas só vêm do que **já está no currículo**; o que falta vira "lacuna" | Separa o que a pessoa tem do que a vaga pede |
| Respostas em JSON, validadas e normalizadas (nota de 0 a 100, listas limpas, sem duplicatas) | A interface não quebra se o modelo responder fora do formato |
| Sem chave da OpenAI, o app funciona normalmente, só sem IA | A IA é um recurso extra, e não um ponto único de falha |

## Como rodar

```bash
python -m venv .venv
# Windows: .venv\Scripts\activate   |   Linux/Mac: source .venv/bin/activate
pip install -r requirements.txt

copy .env.example .env        # Linux/Mac: cp .env.example .env
# coloque sua OPENAI_API_KEY no .env

streamlit run bot_curriculo.py
```

No **Streamlit Cloud**, coloque `OPENAI_API_KEY` em *Settings → Secrets*.
Também dá para digitar a chave na barra lateral do app.

## Testes

```bash
pytest -q
```

Os testes usam um cliente falso no lugar da OpenAI (sem custo e sem chave) e cobrem:
a geração do Word, o tratamento das respostas da IA e o fluxo da interface
(sugerir → aceitar), com o `AppTest` do Streamlit.

## Estrutura

```
├── bot_curriculo.py     # interface Streamlit
├── curriculo_docx.py    # geração do .docx
├── ia.py                # prompts e chamadas à OpenAI
└── tests/               # testes automatizados
```
