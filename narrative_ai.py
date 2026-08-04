"""
narrative_ai.py
Gera o texto do Resumo Executivo com recurso ao Claude Haiku, usando a
chave de API guardada em st.secrets["ANTHROPIC_API_KEY"].

Se a chave não estiver configurada, ou a chamada à API falhar por
qualquer razão, devolve None — a app usa nesse caso o resumo
determinístico gerado a partir dos dados (ver report_docx.py).
"""

from __future__ import annotations

MODEL = "claude-haiku-4-5-20251001"


def _fmt(d):
    if not d:
        return "—"
    y, m, day = str(d).split("-")
    return f"{day}-{m}-{y}"


def build_prompt(data, identificacao: dict) -> str:
    caps = data.capitulos
    atrasados = [c for c in caps if c.estado == "ATRASADO"]
    atrasados_desc = "; ".join(
        f"{c.name} ({c.pct:.0f}%, {c.n_atrasadas} tarefas atrasadas)" for c in atrasados
    ) or "nenhum"

    return f"""Escreve o "Resumo Executivo" de um relatório de balizamento de obra, em português de Portugal,
com tom direto e factual (sem otimismo desnecessário, sem floreados). Dois parágrafos curtos, separados
por uma linha em branco. Não uses markdown, não uses títulos, não inventes números que não estejam aqui.

Dados da obra "{identificacao.get('designacao') or data.project_title or ''}":
- Consignação: {_fmt(data.consignacao.isoformat())}
- Prazo contratual: {data.prazo_dias} dias corridos (fim previsto {_fmt(data.prazo_fim.isoformat())})
- Data de referência deste relatório: {_fmt(data.data_referencia.isoformat())}
- Dias decorridos desde a consignação: {data.dias_decorridos}
- Atraso face ao prazo contratual: {data.dias_atraso_prazo} dias
- % do prazo consumido: {data.pct_prazo_consumido}%
- Avanço físico global (ponderação nativa do MS Project): {data.avanco_global_pct:.0f}%
- Capítulos em atraso: {data.n_capitulos_atrasados} de {len(caps)} — {atrasados_desc}
- Tarefas em caminho crítico: {data.n_criticas}
- Tarefas atrasadas: {data.n_atrasadas} de {data.total_tarefas}
- Tarefas por iniciar: {data.n_nao_iniciadas} de {data.total_tarefas}

Primeiro parágrafo: situação de prazo (decorrido vs. contratual, atraso se existir).
Segundo parágrafo: o que o avanço físico global esconde — que capítulo(s) concentram o atraso e porque é
que isso é relevante para o dono de obra."""


def generate_executive_summary(data, identificacao: dict, api_key: str | None) -> str | None:
    if not api_key:
        return None
    try:
        import anthropic
        client = anthropic.Anthropic(api_key=api_key)
        prompt = build_prompt(data, identificacao)
        resp = client.messages.create(
            model=MODEL,
            max_tokens=500,
            messages=[{"role": "user", "content": prompt}],
        )
        text = "".join(block.text for block in resp.content if getattr(block, "type", "") == "text")
        text = text.strip()
        return text or None
    except Exception:
        # falha silenciosa e propositada — a app usa o resumo determinístico
        return None
