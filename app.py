"""
app.py — Balizamento de Obra a partir de planeamento MS Project
Streamlit app: carrega um ficheiro .mpp, calcula o balizamento
(prazo, avanço físico, tarefas críticas, atrasos) e gera dois
ficheiros para download: o relatório narrativo (Word) e o quadro de
acompanhamento detalhado (Excel).
"""

import io
from datetime import datetime

import streamlit as st

from mpp_parser import parse_mpp_bytes, start_jvm
from report_docx import generate_docx
from report_xlsx import generate_xlsx
from narrative_ai import generate_executive_summary

st.set_page_config(
    page_title="Balizamento de Obra",
    page_icon="📐",
    layout="centered",
)


@st.cache_resource(show_spinner=False)
def _ensure_jvm():
    start_jvm()
    return True


@st.cache_data(show_spinner="A processar o ficheiro de planeamento…")
def _parse(file_bytes: bytes, filename: str):
    return parse_mpp_bytes(file_bytes, filename)


def _fmt(d):
    if not d:
        return "—"
    return d.strftime("%d-%m-%Y")


def main():
    st.title("📐 Relatório de Balizamento de Obra")
    st.caption("A partir de um planeamento em Microsoft Project (.mpp)")

    st.warning(
        "⚠️ O ficheiro para análise tem de ser obrigatoriamente em **Microsoft Project (.mpp)**. "
        "Outros formatos (Excel, PDF, imagens, etc.) não são processados por esta app.",
        icon="⚠️",
    )

    uploaded = st.file_uploader("Carregar ficheiro de planeamento", type=["mpp"])

    if uploaded is None:
        st.info("Carrega um ficheiro .mpp para começar.")
        return

    if not uploaded.name.lower().endswith(".mpp"):
        st.error("O ficheiro tem de ter extensão **.mpp** (Microsoft Project). Exporta/guarda o planeamento nesse formato e volta a carregar.")
        return

    _ensure_jvm()

    file_bytes = uploaded.getvalue()
    try:
        data = _parse(file_bytes, uploaded.name)
    except Exception as exc:
        st.error(
            "Não foi possível ler este ficheiro como um planeamento Microsoft Project válido. "
            "Confirma que não está corrompido e que foi exportado em formato .mpp."
        )
        with st.expander("Detalhe técnico do erro"):
            st.code(str(exc))
        return

    st.success(f"Ficheiro lido com sucesso — {data.total_tarefas} tarefas em {len(data.capitulos)} capítulos.")

    # --------- resumo rápido ---------
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Avanço físico global", f"{data.avanco_global_pct:.0f}%")
    c2.metric("Dias de atraso", f"{data.dias_atraso_prazo} d" if data.dias_atraso_prazo else "0 d")
    c3.metric("Capítulos em atraso", f"{data.n_capitulos_atrasados} / {len(data.capitulos)}")
    c4.metric("Tarefas críticas", data.n_criticas)

    with st.expander("Datas consideradas (calendário interno do ficheiro)"):
        st.write(f"**Data de Consignação:** {_fmt(data.consignacao)}")
        st.write(f"**Data Limite (prazo):** {_fmt(data.prazo_fim)}  —  {data.prazo_dias} dias corridos")
        st.write(f"**Data de Referência dos dados:** {_fmt(data.data_referencia)}")
        st.caption(
            "Estas datas são lidas diretamente do calendário do ficheiro de planeamento "
            "(Project Start / Project Finish / Status Date) e não podem ser alteradas aqui."
        )
        if not data.tem_quantidades:
            st.caption("Não foram encontrados campos de quantidade (qtd/un/artigo) neste ficheiro — o relatório usará apenas % de execução e datas.")

    st.divider()

    # --------- identificação da obra ---------
    st.subheader("Identificação da Obra")
    st.caption("Empreiteiro e Fiscalização não são detetados automaticamente — preenche-os aqui.")

    designacao = st.text_input("Designação da Obra", value=data.project_title or "")
    concurso = st.text_input("Concurso (opcional)", value="")
    col_a, col_b = st.columns(2)
    dono_obra = col_a.text_input("Dono de Obra", value="")
    empreiteiro = col_b.text_input("Empreiteiro", value="")
    fiscalizacao = st.text_input("Fiscalização", value="")

    identificacao = {
        "designacao": designacao.strip(),
        "concurso": concurso.strip(),
        "dono_obra": dono_obra.strip(),
        "empreiteiro": empreiteiro.strip(),
        "fiscalizacao": fiscalizacao.strip(),
    }

    st.divider()

    # --------- resumo executivo com IA (opcional) ---------
    api_key = st.secrets.get("ANTHROPIC_API_KEY") if hasattr(st, "secrets") else None
    usar_ia = False
    if api_key:
        usar_ia = st.checkbox("Gerar Resumo Executivo com IA (Claude Haiku)", value=True)
    else:
        st.caption("ℹ️ Resumo Executivo gerado automaticamente a partir dos dados (sem IA configurada).")

    st.divider()

    if st.button("Gerar Relatório", type="primary", use_container_width=True):
        resumo_ia = None
        if usar_ia:
            with st.spinner("A gerar o resumo executivo…"):
                resumo_ia = generate_executive_summary(data, identificacao, api_key)
            if resumo_ia is None:
                st.info("Não foi possível gerar o resumo com IA — a usar o resumo automático.")

        with st.spinner("A gerar os ficheiros…"):
            docx_buf = generate_docx(data, identificacao, resumo_ia=resumo_ia)
            xlsx_buf = generate_xlsx(data, identificacao)

        st.success("Relatório gerado.")

        safe_name = "".join(c if c.isalnum() else "_" for c in (designacao or "Obra"))[:40].strip("_") or "Obra"
        stamp = datetime.now().strftime("%Y%m%d")

        col1, col2 = st.columns(2)
        col1.download_button(
            "⬇️ Descarregar Relatório (Word)",
            data=docx_buf,
            file_name=f"Relatorio_Balizamento_{safe_name}_{stamp}.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            use_container_width=True,
        )
        col2.download_button(
            "⬇️ Descarregar Quadro (Excel)",
            data=xlsx_buf,
            file_name=f"Balizamento_{safe_name}_{stamp}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )


if __name__ == "__main__":
    main()
