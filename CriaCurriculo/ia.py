"""Funções de IA do gerador de currículo (OpenAI).

Regra principal em todos os prompts: a IA reescreve e organiza, mas NUNCA inventa
experiências, números, cursos ou habilidades que a pessoa não informou. Toda
sugestão aparece na tela para a pessoa aceitar ou descartar antes de entrar no currículo.
"""
from __future__ import annotations

import json
import os

REGRAS = """Regras obrigatórias:
- Escreva em português do Brasil, com tom profissional e direto.
- Use APENAS as informações fornecidas. Nunca invente empresas, cargos, datas, números,
  resultados, ferramentas, cursos ou habilidades.
- Se faltar uma informação importante, não a crie: deixe de fora.
- Responda SOMENTE com JSON válido, no formato pedido."""

PROMPT_OBJETIVO = f"""Você é especialista em recrutamento e escreve objetivos de currículo.
Reescreva o objetivo profissional em 1 ou 2 frases claras e específicas (no máximo 45 palavras),
alinhado ao perfil da pessoa e, se houver, à vaga desejada.
{REGRAS}
Formato: {{"objetivo": "..."}}"""

PROMPT_DESCRICAO = f"""Você é especialista em recrutamento e revisa currículos.
Reescreva a descrição de uma experiência ou formação em 2 a 5 tópicos curtos.
Comece cada tópico com um verbo de ação no passado ou presente (ex.: "Desenvolvi", "Atendo").
Se a descrição original citar números ou resultados, mantenha-os; se não citar, NÃO crie números.
Se houver uma vaga, destaque o que for relevante para ela, sem acrescentar nada novo.
{REGRAS}
Formato: {{"topicos": ["...", "..."]}}"""

PROMPT_VAGA = f"""Você é um recrutador experiente e analisa a aderência de um currículo a uma vaga.
Compare o currículo com a descrição da vaga e avalie de 0 a 100 a compatibilidade.

- "pontos_fortes": o que o currículo já tem e a vaga pede.
- "lacunas": requisitos da vaga que não aparecem no currículo.
- "palavras_chave_ausentes": termos importantes da vaga que não estão no currículo
  (a pessoa só deve incluí-los se realmente tiver essa experiência).
- "habilidades_sugeridas": habilidades que JÁ estão demonstradas no currículo (nas experiências,
  formações ou qualificações) mas não aparecem na lista de habilidades. Não inclua nada que não
  esteja no currículo.
- "objetivo_sugerido": novo objetivo voltado para essa vaga (máximo de 45 palavras).
- "dicas": até 5 dicas práticas para melhorar o currículo para essa vaga.
{REGRAS}
Formato: {{"compatibilidade": 0, "resumo": "...", "pontos_fortes": [], "lacunas": [],
"palavras_chave_ausentes": [], "habilidades_sugeridas": [], "objetivo_sugerido": "...", "dicas": []}}"""


def curriculo_em_texto(cv: dict) -> str:
    """Transforma os dados do formulário em texto para enviar à IA."""
    partes = [f"Objetivo: {cv.get('objetivo', '')}"]
    for f in cv.get("formacoes", []):
        partes.append(f"Formação: {f['curso']} - {f['instituicao']} ({f['data_inicio']} - {f['data_fim']})\n{f.get('descricao', '')}")
    for e in cv.get("experiencias", []):
        partes.append(f"Experiência: {e['cargo']} na {e['empresa']} ({e['data_inicio_emprego']} - {e['data_fim_emprego']})\n{e.get('descricao', '')}")
    if cv.get("qualificacoes"):
        partes.append("Qualificações: " + "; ".join(cv["qualificacoes"]))
    if cv.get("habilidades"):
        partes.append("Habilidades: " + "; ".join(cv["habilidades"]))
    return "\n\n".join(partes)


def _lista(valor) -> list[str]:
    if not isinstance(valor, list):
        return []
    return [str(v).strip() for v in valor if str(v).strip()]


class CurriculoIA:
    def __init__(self, api_key: str | None = None, model: str | None = None, client=None):
        if client is None:
            from openai import OpenAI

            client = OpenAI(api_key=api_key or os.getenv("OPENAI_API_KEY"))
        self.client = client
        self.model = model or os.getenv("OPENAI_MODEL", "gpt-4.1-mini")

    def _json(self, system: str, user: str, temperature: float = 0.4) -> dict:
        resp = self.client.chat.completions.create(
            model=self.model,
            temperature=temperature,
            response_format={"type": "json_object"},
            messages=[{"role": "system", "content": system}, {"role": "user", "content": user}],
        )
        try:
            return json.loads(resp.choices[0].message.content)
        except (json.JSONDecodeError, TypeError) as exc:
            raise ValueError("A IA devolveu uma resposta inválida. Tente novamente.") from exc

    # ------------------------------------------------------------------ objetivo
    def melhorar_objetivo(self, cv: dict, vaga: str = "") -> str:
        user = f"Currículo:\n{curriculo_em_texto(cv)}"
        if vaga.strip():
            user += f"\n\nVaga desejada:\n{vaga.strip()}"
        objetivo = str(self._json(PROMPT_OBJETIVO, user).get("objetivo", "")).strip()
        if not objetivo:
            raise ValueError("A IA não conseguiu sugerir um objetivo.")
        return objetivo

    # ---------------------------------------------------------------- descrições
    def melhorar_descricao(self, titulo: str, descricao: str, vaga: str = "") -> str:
        if not descricao.strip():
            raise ValueError("Escreva uma descrição antes de pedir a melhoria.")
        user = f"Item do currículo: {titulo}\nDescrição original:\n{descricao.strip()}"
        if vaga.strip():
            user += f"\n\nVaga desejada:\n{vaga.strip()}"
        topicos = _lista(self._json(PROMPT_DESCRICAO, user).get("topicos"))
        if not topicos:
            raise ValueError("A IA não conseguiu reescrever a descrição.")
        return "\n".join(topicos)

    # --------------------------------------------------------------------- vaga
    def analisar_vaga(self, cv: dict, vaga: str) -> dict:
        if not vaga.strip():
            raise ValueError("Cole a descrição da vaga.")
        dados = self._json(
            PROMPT_VAGA,
            f"Currículo:\n{curriculo_em_texto(cv)}\n\nDescrição da vaga:\n{vaga.strip()}",
            temperature=0.2,
        )
        try:
            nota = int(dados.get("compatibilidade", 0))
        except (TypeError, ValueError):
            nota = 0

        # Não sugere habilidades que a pessoa já listou
        ja_tem = {h.lower() for h in cv.get("habilidades", [])}
        sugeridas = [h for h in _lista(dados.get("habilidades_sugeridas")) if h.lower() not in ja_tem]

        return {
            "compatibilidade": max(0, min(100, nota)),
            "resumo": str(dados.get("resumo", "")).strip(),
            "pontos_fortes": _lista(dados.get("pontos_fortes")),
            "lacunas": _lista(dados.get("lacunas")),
            "palavras_chave_ausentes": _lista(dados.get("palavras_chave_ausentes")),
            "habilidades_sugeridas": sugeridas,
            "objetivo_sugerido": str(dados.get("objetivo_sugerido", "")).strip(),
            "dicas": _lista(dados.get("dicas"))[:5],
        }
