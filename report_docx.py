"""
report_docx.py
Gera o relatório narrativo de balizamento de obra (.docx) a partir de um
ProjectData (ver mpp_parser.py), dos dados de identificação introduzidos
pelo utilizador, e opcionalmente de um resumo executivo gerado por IA
(ver narrative_ai.py).
"""

from __future__ import annotations

import io
import re

from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.enum.section import WD_SECTION
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

NAVY = RGBColor(0x1F, 0x38, 0x64)
RED = RGBColor(0xC0, 0x00, 0x00)
RED_DARK_TEXT = RGBColor(0x7A, 0x00, 0x00)
GREY = RGBColor(0x59, 0x59, 0x59)
RED_FILL = "FCE4E4"
YELLOW_FILL = "FFF2CC"
GREEN_FILL = "E2F0D9"
NAVY_FILL = "1F3864"
LIGHT_GREY_FILL = "F2F2F2"


# ---------------------------------------------------------------- helpers --

# Ordem exigida pelo esquema OOXML (CT_PPr) para os filhos de <w:pPr>.
# Inserir pBdr/shd fora de ordem produz um .docx que o Word considera
# corrompido (embora o LibreOffice seja tolerante).
_PPR_CHILD_ORDER = [
    "pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr", "widowControl", "numPr",
    "suppressLineNumbers", "pBdr", "shd", "tabs", "suppressAutoHyphens", "kinsoku", "wordWrap",
    "overflowPunct", "topLinePunct", "autoSpaceDE", "autoSpaceDN", "bidi", "adjustRightInd",
    "snapToGrid", "spacing", "ind", "contextualSpacing", "mirrorIndents", "suppressOverlap", "jc",
    "textDirection", "textAlignment", "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr",
    "sectPr", "pPrChange",
]


def _insert_pPr_child_in_order(pPr, new_elem, tag_local_name):
    target_idx = _PPR_CHILD_ORDER.index(tag_local_name)
    for child in pPr:
        child_tag = child.tag.split("}")[-1]
        if child_tag in _PPR_CHILD_ORDER and _PPR_CHILD_ORDER.index(child_tag) > target_idx:
            child.addprevious(new_elem)
            return
    pPr.append(new_elem)


_TCPR_CHILD_ORDER = [
    "cnfStyle", "tcW", "gridSpan", "hMerge", "vMerge", "tcBorders", "shd", "noWrap",
    "tcMar", "textDirection", "tcFitText", "vAlign", "hideMark", "headers",
]


def _insert_tcPr_child_in_order(tcPr, new_elem, tag_local_name):
    target_idx = _TCPR_CHILD_ORDER.index(tag_local_name)
    for child in tcPr:
        child_tag = child.tag.split("}")[-1]
        if child_tag in _TCPR_CHILD_ORDER and _TCPR_CHILD_ORDER.index(child_tag) > target_idx:
            child.addprevious(new_elem)
            return
    tcPr.append(new_elem)


def _shade_cell(cell, color_hex):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), color_hex)
    _insert_tcPr_child_in_order(tcPr, shd, "shd")


def _set_cell_text(cell, text, bold=False, color=None, size=9, align=None):
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    p = cell.paragraphs[0]
    p.text = ""
    if align is not None:
        p.alignment = align
    run = p.add_run(str(text))
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.name = "Arial"
    if color is not None:
        run.font.color.rgb = color


def _add_para_border(paragraph, color_hex, size=24, space=8):
    pPr = paragraph._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    left = OxmlElement("w:left")
    left.set(qn("w:val"), "single")
    left.set(qn("w:sz"), str(size))
    left.set(qn("w:space"), str(space))
    left.set(qn("w:color"), color_hex)
    pBdr.append(left)
    _insert_pPr_child_in_order(pPr, pBdr, "pBdr")


def _shade_paragraph(paragraph, color_hex):
    pPr = paragraph._p.get_or_add_pPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), color_hex)
    _insert_pPr_child_in_order(pPr, shd, "shd")


def _add_field(paragraph, field_code):
    run = paragraph.add_run()
    fld_char1 = OxmlElement("w:fldChar")
    fld_char1.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = field_code
    fld_char2 = OxmlElement("w:fldChar")
    fld_char2.set(qn("w:fldCharType"), "end")
    run._r.append(fld_char1)
    run._r.append(instr)
    run._r.append(fld_char2)


def _heading(doc, text, level=1):
    if level == 1:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(18)
        p.paragraph_format.space_after = Pt(8)
        pPr = p._p.get_or_add_pPr()
        pBdr = OxmlElement("w:pBdr")
        bottom = OxmlElement("w:bottom")
        bottom.set(qn("w:val"), "single")
        bottom.set(qn("w:sz"), "6")
        bottom.set(qn("w:space"), "4")
        bottom.set(qn("w:color"), "1F3864")
        pBdr.append(bottom)
        _insert_pPr_child_in_order(pPr, pBdr, "pBdr")
        run = p.add_run(text)
        run.font.size = Pt(15)
        run.font.bold = True
        run.font.color.rgb = NAVY
        run.font.name = "Arial"
    else:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(14)
        p.paragraph_format.space_after = Pt(6)
        run = p.add_run(text)
        run.font.size = Pt(12.5)
        run.font.bold = True
        run.font.color.rgb = NAVY
        run.font.name = "Arial"
    return p


def _para(doc, text, size=10, italic=False, color=None, space_after=8):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.15
    run = p.add_run(text)
    run.font.size = Pt(size)
    run.font.italic = italic
    run.font.name = "Arial"
    if color is not None:
        run.font.color.rgb = color
    return p


def _bullet(doc, text, color=None, size=10):
    p = doc.add_paragraph(style="List Bullet")
    p.paragraph_format.space_after = Pt(5)
    run = p.add_run(text)
    run.font.size = Pt(size)
    run.font.name = "Arial"
    if color is not None:
        run.font.color.rgb = color
    return p


def _alert(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.left_indent = Cm(0.3)
    _add_para_border(p, "C00000", size=24, space=8)
    _shade_paragraph(p, RED_FILL)
    run = p.add_run(text)
    run.font.bold = True
    run.font.size = Pt(10)
    run.font.name = "Arial"
    run.font.color.rgb = RED_DARK_TEXT
    return p


def _set_col_widths(table, widths_cm):
    table.autofit = False
    for row in table.rows:
        for cell, w in zip(row.cells, widths_cm):
            cell.width = Cm(w)
    for i, w in enumerate(widths_cm):
        table.columns[i].width = Cm(w)


def _label_value_table(doc, rows, widths_cm=(6.0, 10.5)):
    table = doc.add_table(rows=0, cols=2)
    table.style = "Table Grid"
    for label, value in rows:
        row = table.add_row()
        _set_cell_text(row.cells[0], label, bold=True, size=9.5)
        _shade_cell(row.cells[0], LIGHT_GREY_FILL)
        _set_cell_text(row.cells[1], value, size=9.5)
    _set_col_widths(table, widths_cm)
    return table


def _fmt(iso_date):
    if not iso_date:
        return "—"
    s = str(iso_date)
    y, m, d = s.split("-")
    return f"{d}-{m}-{y}"


def _clean_chapter_name(name):
    return re.sub(r"^CAPÍTULO\s*\d+\s*:\s*", "", name or "", flags=re.IGNORECASE)


# --------------------------------------------------------------- document --

def generate_docx(data, identificacao: dict, resumo_ia: str | None = None) -> io.BytesIO:
    """
    identificacao: dict com designacao, concurso, dono_obra, empreiteiro,
    fiscalizacao.
    resumo_ia: texto opcional (2 parágrafos) gerado por IA para o Resumo
    Executivo; se None, usa um resumo determinístico gerado a partir dos
    dados.
    """
    caps = data.capitulos
    crit_tasks = [r for r in data.records if r.critica]
    atrasadas_por_capitulo = [c for c in caps if c.n_atrasadas > 0]

    designacao = identificacao.get("designacao") or (data.project_title or "Obra")
    concurso = identificacao.get("concurso") or ""
    dono_obra = identificacao.get("dono_obra") or "A preencher"
    empreiteiro = identificacao.get("empreiteiro") or "A preencher"
    fiscalizacao = identificacao.get("fiscalizacao") or "A preencher"

    doc = Document()

    # Página A4, margens
    section = doc.sections[0]
    section.page_height = Cm(29.7)
    section.page_width = Cm(21.0)
    section.top_margin = Cm(1.8)
    section.bottom_margin = Cm(1.8)
    section.left_margin = Cm(2.0)
    section.right_margin = Cm(2.0)

    # estilo normal
    normal = doc.styles["Normal"]
    normal.font.name = "Arial"
    normal.font.size = Pt(10)

    # Cabeçalho
    header = section.header
    hp = header.paragraphs[0]
    hp.text = ""
    hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    hrun = hp.add_run(f"Relatório de Balizamento de Obra — {designacao}")
    hrun.font.size = Pt(7.5)
    hrun.font.color.rgb = GREY
    hrun.font.name = "Arial"
    _add_para_border(hp, "BFBFBF", size=4, space=4)  # note: draws left border only via helper; acceptable subtle line

    # Rodapé com nº de página
    footer = section.footer
    fp = footer.paragraphs[0]
    fp.text = ""
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r1 = fp.add_run("Página ")
    r1.font.size = Pt(8)
    r1.font.color.rgb = GREY
    r1.font.name = "Arial"
    _add_field(fp, "PAGE")
    r2 = fp.add_run(" de ")
    r2.font.size = Pt(8)
    r2.font.color.rgb = GREY
    r2.font.name = "Arial"
    _add_field(fp, "NUMPAGES")

    # Título
    t1 = doc.add_paragraph()
    t1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = t1.add_run("RELATÓRIO DE BALIZAMENTO DE OBRA")
    r.font.size = Pt(20)
    r.font.bold = True
    r.font.color.rgb = NAVY
    r.font.name = "Arial"

    t2 = doc.add_paragraph()
    t2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = t2.add_run(designacao)
    r.font.size = Pt(12.5)
    r.font.color.rgb = NAVY
    r.font.name = "Arial"

    if concurso:
        t3 = doc.add_paragraph()
        t3.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = t3.add_run(concurso)
        r.font.size = Pt(10)
        r.italic = True
        r.font.color.rgb = GREY
        r.font.name = "Arial"

    t4 = doc.add_paragraph()
    t4.alignment = WD_ALIGN_PARAGRAPH.CENTER
    t4.paragraph_format.space_after = Pt(16)
    r = t4.add_run(f"Data de referência: {_fmt(data.data_referencia.isoformat())}")
    r.font.size = Pt(9.5)
    r.font.color.rgb = GREY
    r.font.name = "Arial"

    # Identificação
    _heading(doc, "Identificação da Obra", level=2)
    _label_value_table(doc, [
        ("Designação da Obra", designacao),
        ("Concurso", concurso or "—"),
        ("Dono de Obra", dono_obra),
        ("Empreiteiro", empreiteiro),
        ("Fiscalização", fiscalizacao),
        ("Data de Consignação", _fmt(data.consignacao.isoformat())),
        ("Prazo de Execução", f"{data.prazo_dias} dias corridos"),
        ("Data Limite", _fmt(data.prazo_fim.isoformat())),
        ("Data de Referência dos Dados de Planeamento", _fmt(data.data_referencia.isoformat())),
    ])

    # Resumo executivo
    _heading(doc, "Resumo Executivo", level=1)
    if resumo_ia:
        for paragrafo in resumo_ia.split("\n\n"):
            paragrafo = paragrafo.strip()
            if paragrafo:
                _para(doc, paragrafo)
    else:
        pct_prazo_str = f"{data.pct_prazo_consumido}".replace(".", ",")
        atraso_txt = (
            f"O prazo contratual de {data.prazo_dias} dias ({_fmt(data.consignacao.isoformat())} a "
            f"{_fmt(data.prazo_fim.isoformat())}) {'foi ultrapassado' if data.dias_atraso_prazo > 0 else 'está em curso'}. "
            f"À data de referência ({_fmt(data.data_referencia.isoformat())}), tinham decorrido "
            f"{data.dias_decorridos} dias desde a consignação"
            + (f" — {data.dias_atraso_prazo} dias além do prazo contratual ({pct_prazo_str}% do prazo consumido)."
               if data.dias_atraso_prazo > 0 else f" ({pct_prazo_str}% do prazo consumido).")
        )
        _para(doc, atraso_txt)
        pior_cap = min(caps, key=lambda c: c.pct) if caps else None
        if pior_cap and data.n_capitulos_atrasados > 0:
            _para(doc, (
                f"O avanço físico global situa-se nos {data.avanco_global_pct:.0f}%, mas "
                f"{data.n_capitulos_atrasados} dos {len(caps)} capítulos do planeamento estão em atraso. "
                f"O capítulo mais atrasado é \u201c{_clean_chapter_name(pior_cap.name)}\u201d, com "
                f"{pior_cap.pct:.0f}% de execução."
            ))

    metric_rows = [
        ("Dias decorridos desde a consignação", f"{data.dias_decorridos} dias"),
        ("Prazo contratual", f"{data.prazo_dias} dias"),
        ("Atraso face ao prazo contratual", f"{data.dias_atraso_prazo} dias" if data.dias_atraso_prazo > 0 else "sem atraso"),
        ("Avanço físico global", f"≈ {data.avanco_global_pct:.0f}%"),
        ("Capítulos em atraso", f"{data.n_capitulos_atrasados} de {len(caps)}"),
        ("Tarefas em caminho crítico", str(data.n_criticas)),
        ("Tarefas atrasadas (fim previsto já ultrapassado)", f"{data.n_atrasadas} de {data.total_tarefas}"),
        ("Tarefas por iniciar (0%)", f"{data.n_nao_iniciadas} de {data.total_tarefas}"),
    ]
    _label_value_table(doc, metric_rows)

    if data.dias_atraso_prazo > 0:
        doc.add_paragraph()
        _alert(doc, (
            f"SITUAÇÃO DE RELEVO — O prazo contratual está esgotado há {data.dias_atraso_prazo} dias "
            f"e a obra, à data de referência, ainda não está concluída."
        ))

    # Avanço físico por capítulo
    _heading(doc, "Avanço Físico por Capítulo", level=1)
    _para(doc, (
        "A tabela seguinte apresenta o estado de execução de cada capítulo do mapa de trabalhos. "
        "Os capítulos assinalados a vermelho têm a data de fim prevista já ultrapassada sem estarem concluídos."
    ))
    _para(doc, (
        "Nota: as datas de consignação e prazo usadas neste relatório são as do calendário interno "
        "do ficheiro de planeamento (Project Start / Project Finish)."
    ), size=8.5, italic=True, color=GREY, space_after=10)

    table = doc.add_table(rows=1, cols=5)
    table.style = "Table Grid"
    headers = ["Capítulo", "Fim Previsto", "% Execução", "Atrasadas", "Estado"]
    for i, h in enumerate(headers):
        _set_cell_text(table.rows[0].cells[i], h, bold=True, color=RGBColor(0xFF, 0xFF, 0xFF), size=9, align=WD_ALIGN_PARAGRAPH.CENTER)
        _shade_cell(table.rows[0].cells[i], NAVY_FILL)
    for c in caps:
        row = table.add_row()
        fill = RED_FILL if c.estado == "ATRASADO" else (GREEN_FILL if c.estado == "Concluído" else None)
        color = RED_DARK_TEXT if c.estado == "ATRASADO" else None
        vals = [c.name, _fmt(c.finish), f"{c.pct:.0f}%", str(c.n_atrasadas), c.estado]
        aligns = [None, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.CENTER]
        for i, v in enumerate(vals):
            _set_cell_text(row.cells[i], v, bold=(i == 4 and c.estado == "ATRASADO"), color=color, size=8.5, align=aligns[i])
            if fill:
                _shade_cell(row.cells[i], fill)
    _set_col_widths(table, [7.4, 2.9, 2.6, 2.4, 2.4])

    # Tarefas críticas
    doc.add_section(WD_SECTION.NEW_PAGE)
    _heading(doc, "Tarefas Críticas (Caminho Crítico)", level=1)
    if crit_tasks:
        _para(doc, (
            "As tarefas seguintes têm folga zero: qualquer atraso na sua execução atrasa diretamente a "
            "data de conclusão da obra."
        ))
        table = doc.add_table(rows=1, cols=5)
        table.style = "Table Grid"
        headers = ["ART.º", "Designação", "Capítulo", "Fim Previsto", "% Exec."]
        for i, h in enumerate(headers):
            _set_cell_text(table.rows[0].cells[i], h, bold=True, color=RGBColor(0xFF, 0xFF, 0xFF), size=9, align=WD_ALIGN_PARAGRAPH.CENTER)
            _shade_cell(table.rows[0].cells[i], NAVY_FILL)
        for t in crit_tasks:
            row = table.add_row()
            vals = [t.art or t.wbs, t.designacao, _clean_chapter_name(t.capitulo or ""), _fmt(t.data_fim), f"{t.pct_exec:.0f}%"]
            aligns = [WD_ALIGN_PARAGRAPH.CENTER, None, None, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.CENTER]
            for i, v in enumerate(vals):
                _set_cell_text(row.cells[i], v, bold=(i == 4), size=8.5, align=aligns[i])
                _shade_cell(row.cells[i], YELLOW_FILL)
        _set_col_widths(table, [1.9, 6.9, 4.0, 2.4, 2.3])
    else:
        _para(doc, "Não foram identificadas tarefas em caminho crítico no planeamento fornecido.")

    # Situações de relevo
    doc.add_paragraph()
    _heading(doc, "Situações de Relevo", level=1)
    if data.dias_atraso_prazo > 0:
        _bullet(doc, (
            f"Prazo contratual ultrapassado — {data.dias_atraso_prazo} dias "
            f"({data.pct_prazo_consumido}% do prazo consumido), sem conclusão da obra à data de referência."
        ), color=RED_DARK_TEXT)
    if caps:
        pior_cap = min(caps, key=lambda c: c.pct)
        if pior_cap.estado == "ATRASADO":
            _bullet(doc, (
                f"\u201c{_clean_chapter_name(pior_cap.name)}\u201d é o capítulo mais atrasado — "
                f"{pior_cap.pct:.0f}% de execução, {pior_cap.n_atrasadas} tarefas atrasadas e "
                f"{pior_cap.n_nao_iniciadas} por iniciar."
            ), color=RED_DARK_TEXT)
    if data.n_atrasadas > 0:
        maiores = sorted(atrasadas_por_capitulo, key=lambda c: -c.n_atrasadas)[:2]
        desc = "; ".join(f"{_clean_chapter_name(c.name)} ({c.n_atrasadas} atrasadas)" for c in maiores)
        _bullet(doc, (
            f"{data.n_atrasadas} tarefas atrasadas distribuídas por {len(atrasadas_por_capitulo)} capítulos"
            + (f", com destaque para {desc}." if desc else ".")
        ))
    _bullet(doc, (
        f"O avanço global de {data.avanco_global_pct:.0f}% é calculado com a ponderação nativa do MS Project "
        f"({data.avanco_global_metodo}) — capítulos já concluídos a 100% podem mascarar atrasos concentrados "
        f"nos capítulos finais."
    ))
    if not data.tem_quantidades:
        _bullet(doc, "O ficheiro de planeamento não tinha campos de quantidade reconhecíveis — este relatório baseia-se apenas em % de execução e datas.")
    _bullet(doc, (
        "O ficheiro de planeamento não inclui preços/valores — o presente balizamento é físico e de prazo. "
        "Para um balizamento financeiro (faturação vs. trabalho executado), é necessário cruzar este "
        "planeamento com o mapa de quantidades e preços contratuais."
    ))

    if atrasadas_por_capitulo:
        doc.add_paragraph()
        _heading(doc, "Atrasos por Capítulo — Resumo", level=2)
        table = doc.add_table(rows=1, cols=4)
        table.style = "Table Grid"
        headers = ["Capítulo", "Nº Atrasadas", "Nº Não Iniciadas", "% Exec."]
        for i, h in enumerate(headers):
            _set_cell_text(table.rows[0].cells[i], h, bold=True, color=RGBColor(0xFF, 0xFF, 0xFF), size=9, align=WD_ALIGN_PARAGRAPH.CENTER)
            _shade_cell(table.rows[0].cells[i], NAVY_FILL)
        for c in atrasadas_por_capitulo:
            row = table.add_row()
            vals = [c.name, str(c.n_atrasadas), str(c.n_nao_iniciadas), f"{c.pct:.0f}%"]
            aligns = [None, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.CENTER]
            for i, v in enumerate(vals):
                _set_cell_text(row.cells[i], v, bold=(i == 3), color=RED_DARK_TEXT, size=8.5, align=aligns[i])
                _shade_cell(row.cells[i], RED_FILL)
        _set_col_widths(table, [8.8, 3.0, 3.0, 2.9])

    # Recomendações
    doc.add_section(WD_SECTION.NEW_PAGE)
    _heading(doc, "Recomendações", level=1)
    if caps:
        pior_cap = min(caps, key=lambda c: c.pct)
        if pior_cap.estado == "ATRASADO":
            _bullet(doc, (
                f"Priorizar a conclusão de \u201c{_clean_chapter_name(pior_cap.name)}\u201d — é o capítulo "
                f"mais atrasado do planeamento e condiciona a data de fecho da obra."
            ))
    if data.dias_atraso_prazo > 0:
        _bullet(doc, (
            f"Solicitar ao empreiteiro um plano de recuperação de prazo (ou fundamentar um pedido de "
            f"prorrogação), dado o prazo contratual de {data.prazo_dias} dias já se encontrar esgotado há "
            f"{data.dias_atraso_prazo} dias."
        ))
    if len(atrasadas_por_capitulo) > 1:
        maiores = sorted(atrasadas_por_capitulo, key=lambda c: -c.n_atrasadas)[:2]
        desc = " e ".join(_clean_chapter_name(c.name) for c in maiores)
        _bullet(doc, f"Reforçar o acompanhamento dos capítulos {desc}, que concentram o maior número de tarefas atrasadas.")
    _bullet(doc, "Confirmar formalmente junto do processo do concurso os dados de identificação da obra (Empreiteiro, Fiscalização) para fecho deste relatório.")
    _bullet(doc, "Para complementar o acompanhamento financeiro, disponibilizar o mapa de quantidades com preços unitários, permitindo cruzar este balizamento físico com o valor faturável executado.")

    doc.add_paragraph()
    p = doc.add_paragraph()
    r = p.add_run("Anexo: ")
    r.bold = True
    r.font.size = Pt(10)
    r.font.name = "Arial"
    r2 = p.add_run(
        f"quadro completo de execução ({data.total_tarefas} artigos), tarefas críticas e tarefas "
        f"atrasadas em detalhe — ficheiro Excel gerado em conjunto com este relatório."
    )
    r2.italic = True
    r2.font.size = Pt(10)
    r2.font.name = "Arial"

    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf
