"""
report_xlsx.py
Gera o quadro de acompanhamento em Excel (5 folhas) a partir de um
ProjectData (ver mpp_parser.py) e dos dados de identificação da obra
introduzidos pelo utilizador na app.
"""

from __future__ import annotations

import io

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

FONT = "Arial"
HEADER_FILL = PatternFill(start_color="1F3864", end_color="1F3864", fill_type="solid")
HEADER_FONT = Font(name=FONT, size=10, bold=True, color="FFFFFF")
TITLE_FONT = Font(name=FONT, size=14, bold=True, color="1F3864")
SUBTITLE_FONT = Font(name=FONT, size=10, italic=True, color="595959")
LABEL_FONT = Font(name=FONT, size=10, bold=True)
NORMAL_FONT = Font(name=FONT, size=10)
RED_FILL = PatternFill(start_color="FCE4E4", end_color="FCE4E4", fill_type="solid")
GREEN_FILL = PatternFill(start_color="E2F0D9", end_color="E2F0D9", fill_type="solid")
YELLOW_FILL = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
THIN = Side(style="thin", color="D9D9D9")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def _style_header_row(ws, row, ncols):
    for c in range(1, ncols + 1):
        cell = ws.cell(row=row, column=c)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(vertical="center", wrap_text=True)
        cell.border = BORDER


def _autosize(ws, widths):
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w


def _fmt(d):
    if not d:
        return None
    y, m, day = str(d).split("-")
    return f"{day}-{m}-{y}"


def generate_xlsx(data, identificacao: dict) -> io.BytesIO:
    """
    identificacao: dict com chaves designacao, concurso, dono_obra,
    empreiteiro, fiscalizacao (strings; podem vir vazias / "A preencher").
    """
    records = data.records
    caps = data.capitulos

    wb = Workbook()

    # ---------- Sheet 1: Resumo ----------
    ws = wb.active
    ws.title = "Resumo"
    ws["B2"] = "RELATÓRIO DE BALIZAMENTO DE OBRA — QUADRO DE ACOMPANHAMENTO"
    ws["B2"].font = TITLE_FONT
    ws["B3"] = identificacao.get("designacao") or (data.project_title or "")
    ws["B3"].font = SUBTITLE_FONT

    rows = [
        ("Designação da Obra", identificacao.get("designacao") or (data.project_title or "—")),
        ("Concurso", identificacao.get("concurso") or "—"),
        ("Dono de Obra", identificacao.get("dono_obra") or "A preencher"),
        ("Empreiteiro", identificacao.get("empreiteiro") or "A preencher"),
        ("Fiscalização", identificacao.get("fiscalizacao") or "A preencher"),
        ("Data de Consignação (calendário do planeamento)", _fmt(data.consignacao)),
        ("Prazo de Execução (calendário do planeamento)", f"{data.prazo_dias} dias corridos"),
        ("Data Limite (calendário do planeamento)", _fmt(data.prazo_fim)),
        ("Data de Referência do Planeamento (dados-fonte)", _fmt(data.data_referencia)),
        ("", ""),
        ("Dias decorridos desde a consignação", data.dias_decorridos),
        ("Dias de atraso face ao prazo", data.dias_atraso_prazo),
        ("% do prazo consumido", f"{data.pct_prazo_consumido}%".replace(".", ",")),
        ("Avanço físico global", f"{data.avanco_global_pct:.0f}%"),
        ("Nº total de artigos/tarefas de execução", "=COUNTA('Quadro Completo'!A5:A{})".format(4 + len(records))),
        ("Nº de capítulos", "=COUNTA(Capítulos!A5:A{})".format(4 + len(caps))),
        ("Nº de capítulos em atraso", "=COUNTIF(Capítulos!I5:I{},\"ATRASADO\")".format(4 + len(caps))),
        ("Nº de tarefas atrasadas", "=COUNTIF('Quadro Completo'!M5:M{},TRUE)".format(4 + len(records))),
        ("Nº de tarefas não iniciadas (0%)", "=COUNTIF('Quadro Completo'!H5:H{},0)".format(4 + len(records))),
        ("Nº de tarefas em caminho crítico", "=COUNTIF('Quadro Completo'!L5:L{},TRUE)".format(4 + len(records))),
    ]
    r = 5
    for label, val in rows:
        ws.cell(row=r, column=2, value=label).font = LABEL_FONT
        c = ws.cell(row=r, column=4, value=val)
        c.font = NORMAL_FONT
        r += 1

    note = "Nota: balizamento físico e de prazo — sem dados de custo/preço no ficheiro-fonte (MS Project)."
    if not data.tem_quantidades:
        note += " Este ficheiro não tinha campos de quantidade reconhecíveis; a coluna 'Qtd Contratada' fica vazia."
    ws.cell(row=r + 1, column=2, value=note).font = SUBTITLE_FONT
    _autosize(ws, [2, 45, 2, 30])

    # ---------- Sheet 2: Capítulos ----------
    ws2 = wb.create_sheet("Capítulos")
    ws2["B2"] = "AVANÇO FÍSICO POR CAPÍTULO"
    ws2["B2"].font = TITLE_FONT
    headers = ["WBS", "Capítulo", "Início", "Fim Previsto", "% Execução", "Nº Tarefas", "Atrasadas", "Não Iniciadas", "Estado", "Nº Críticas"]
    for i, h in enumerate(headers, start=1):
        ws2.cell(row=4, column=i, value=h)
    _style_header_row(ws2, 4, len(headers))
    r = 5
    for c in caps:
        vals = [c.wbs, c.name, c.start, c.finish, c.pct / 100, c.n_tasks, c.n_atrasadas, c.n_nao_iniciadas, c.estado, c.n_criticas]
        for i, v in enumerate(vals, start=1):
            cell = ws2.cell(row=r, column=i, value=v)
            cell.font = NORMAL_FONT
            cell.border = BORDER
            if i == 5:
                cell.number_format = "0%"
        fill = RED_FILL if c.estado == "ATRASADO" else (GREEN_FILL if c.estado == "Concluído" else None)
        if fill:
            for i in range(1, len(headers) + 1):
                ws2.cell(row=r, column=i).fill = fill
        r += 1
    _autosize(ws2, [8, 48, 12, 13, 11, 10, 10, 12, 11, 10])
    ws2.freeze_panes = "A5"

    # ---------- Sheet 3: Tarefas Críticas ----------
    ws3 = wb.create_sheet("Tarefas Críticas")
    ws3["B2"] = "TAREFAS EM CAMINHO CRÍTICO (folga zero)"
    ws3["B2"].font = TITLE_FONT
    ws3["B3"] = "Qualquer atraso nestas tarefas atrasa diretamente a conclusão da obra."
    ws3["B3"].font = SUBTITLE_FONT
    headers = ["WBS", "ART.º", "Capítulo", "Designação", "Data Fim Prevista", "% Execução", "Situação"]
    for i, h in enumerate(headers, start=1):
        ws3.cell(row=4, column=i, value=h)
    _style_header_row(ws3, 4, len(headers))
    crit = [rec for rec in records if rec.critica]
    r = 5
    for rec in crit:
        vals = [rec.wbs, rec.art, rec.capitulo, rec.designacao, rec.data_fim, rec.pct_exec / 100, rec.situacao]
        for i, v in enumerate(vals, start=1):
            cell = ws3.cell(row=r, column=i, value=v)
            cell.font = NORMAL_FONT
            cell.border = BORDER
            if i == 6:
                cell.number_format = "0%"
        for i in range(1, len(headers) + 1):
            ws3.cell(row=r, column=i).fill = YELLOW_FILL
        r += 1
    _autosize(ws3, [10, 10, 42, 55, 16, 11, 20])
    ws3.freeze_panes = "A5"

    # ---------- Sheet 4: Tarefas Atrasadas ----------
    ws4 = wb.create_sheet("Tarefas Atrasadas")
    ws4["B2"] = "TAREFAS ATRASADAS (data fim prevista já ultrapassada, % execução < 100%)"
    ws4["B2"].font = TITLE_FONT
    headers = ["WBS", "ART.º", "Capítulo", "Designação", "Un.", "Qtd Contratada", "% Execução", "Data Fim Prevista", "Dias de Atraso"]
    for i, h in enumerate(headers, start=1):
        ws4.cell(row=4, column=i, value=h)
    _style_header_row(ws4, 4, len(headers))
    atrasadas = sorted([rec for rec in records if rec.atrasada], key=lambda x: -x.dias_atraso)
    r = 5
    for rec in atrasadas:
        vals = [rec.wbs, rec.art, rec.capitulo, rec.designacao, rec.un, rec.qtd_contratada, rec.pct_exec / 100, rec.data_fim, rec.dias_atraso]
        for i, v in enumerate(vals, start=1):
            cell = ws4.cell(row=r, column=i, value=v)
            cell.font = NORMAL_FONT
            cell.border = BORDER
            if i == 7:
                cell.number_format = "0%"
        for i in range(1, len(headers) + 1):
            ws4.cell(row=r, column=i).fill = RED_FILL
        r += 1
    _autosize(ws4, [10, 10, 42, 50, 7, 15, 11, 16, 14])
    ws4.freeze_panes = "A5"

    # ---------- Sheet 5: Quadro Completo ----------
    ws5 = wb.create_sheet("Quadro Completo")
    ws5["B2"] = "QUADRO COMPLETO DE EXECUÇÃO — TODOS OS ARTIGOS"
    ws5["B2"].font = TITLE_FONT
    headers = ["WBS", "ART.º", "ID MQT", "Capítulo", "Designação", "Un.", "Qtd Contratada", "% Execução", "Qtd Executada", "Data Início", "Data Fim Prevista", "Crítica", "Atrasada", "Dias Atraso", "Situação"]
    for i, h in enumerate(headers, start=1):
        ws5.cell(row=4, column=i, value=h)
    _style_header_row(ws5, 4, len(headers))
    r = 5
    for rec in records:
        vals = [rec.wbs, rec.art, rec.id_mqt, rec.capitulo, rec.designacao, rec.un,
                rec.qtd_contratada, rec.pct_exec / 100, rec.qtd_executada, rec.data_inicio, rec.data_fim,
                rec.critica, rec.atrasada, rec.dias_atraso, rec.situacao]
        for i, v in enumerate(vals, start=1):
            cell = ws5.cell(row=r, column=i, value=v)
            cell.font = NORMAL_FONT
            cell.border = BORDER
            if i == 8:
                cell.number_format = "0%"
        if rec.atrasada:
            for i in range(1, len(headers) + 1):
                ws5.cell(row=r, column=i).fill = RED_FILL
        elif rec.critica:
            for i in range(1, len(headers) + 1):
                ws5.cell(row=r, column=i).fill = YELLOW_FILL
        r += 1
    _autosize(ws5, [10, 10, 9, 42, 50, 6, 13, 11, 13, 12, 16, 8, 9, 11, 20])
    ws5.freeze_panes = "A5"

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf
