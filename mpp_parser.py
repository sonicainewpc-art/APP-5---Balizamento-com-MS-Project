"""
mpp_parser.py
Lê um ficheiro Microsoft Project (.mpp) e extrai a informação necessária
para o relatório de balizamento de obra: capítulos, tarefas, quantidades
(quando existentes como campos personalizados), % de execução, datas,
tarefas críticas e tarefas atrasadas.

Usa a biblioteca MPXJ (Java) através do JPype — por isso é necessário
um JRE instalado no ambiente (ver packages.txt) e os pacotes Python
`mpxj` e `JPype1` (ver requirements.txt).
"""

from __future__ import annotations

import os
import re
import tempfile
from dataclasses import dataclass, field
from datetime import date, datetime
from typing import Optional

import jpype
import mpxj

# Palavras-chave usadas para detetar automaticamente os campos
# personalizados de quantidade/unidade/artigo, seja qual for o slot
# (Text1, Text2, ...) onde o autor do planeamento os tenha colocado.
ALIAS_KEYWORDS = {
    "qtd": ["qtd", "quantidade", "quant."],
    "un": ["un", "unid", "unidade"],
    "art": ["art.º", "art", "artigo"],
    "id_mqt": ["id mqt", "id", "mqt"],
}

_JVM_STARTED = False


def start_jvm() -> None:
    """Arranca a JVM com o classpath do MPXJ. Idempotente."""
    global _JVM_STARTED
    if jpype.isJVMStarted():
        _JVM_STARTED = True
        return
    jpype.startJVM(classpath=[mpxj.mpxj_dir + "/*"])
    _JVM_STARTED = True


def _jdate_to_py(jd) -> Optional[date]:
    if jd is None:
        return None
    return date(jd.getYear(), jd.getMonthValue(), jd.getDayOfMonth())


def _field_index(fieldtype_str: str) -> Optional[int]:
    """'Text7' -> 7"""
    m = re.search(r"(\d+)$", fieldtype_str or "")
    return int(m.group(1)) if m else None


def _pct(value) -> float:
    """Converte %Complete para float, tratando None como 0 (não iniciada/
    sem valor calculado) — algumas tarefas-resumo não têm o rollup
    preenchido consoante a origem do ficheiro."""
    if value is None:
        return 0.0
    return float(value)


def _detect_aliases(project) -> dict:
    """
    Devolve um dicionário {'qtd': 3, 'un': 5, 'art': 7, 'id_mqt': 2}
    com o índice do campo Text<N> correspondente a cada conceito,
    detetado por correspondência ao alias definido no ficheiro.
    Campos não encontrados ficam a None.
    """
    raw_aliases = {}
    for cf in project.getCustomFields():
        ft = cf.getFieldType()
        alias = cf.getAlias()
        if alias and str(ft).startswith("Text"):
            raw_aliases[str(alias).strip().lower()] = _field_index(str(ft))

    resolved = {}
    for concept, keywords in ALIAS_KEYWORDS.items():
        best = None
        # 1ª prioridade: correspondência exata, respeitando a ordem das
        # keywords (mais específica primeiro) — não a ordem dos campos
        # no ficheiro, que é arbitrária.
        for kw in keywords:
            for alias_lc, idx in raw_aliases.items():
                if alias_lc == kw:
                    best = idx
                    break
            if best is not None:
                break
        # 2ª prioridade: correspondência parcial (substring)
        if best is None:
            for kw in keywords:
                for alias_lc, idx in raw_aliases.items():
                    if kw in alias_lc:
                        best = idx
                        break
                if best is not None:
                    break
        resolved[concept] = best
    return resolved


@dataclass
class TaskRecord:
    wbs: str
    art: str
    id_mqt: str
    capitulo_wbs: Optional[str]
    capitulo: Optional[str]
    designacao: str
    un: str
    qtd_contratada: Optional[float]
    pct_exec: float
    qtd_executada: Optional[float]
    data_inicio: Optional[str]
    data_fim: Optional[str]
    critica: bool
    atrasada: bool
    dias_atraso: int
    situacao: str


@dataclass
class ChapterSummary:
    wbs: str
    name: str
    start: Optional[str]
    finish: Optional[str]
    pct: float
    n_tasks: int
    n_atrasadas: int
    n_nao_iniciadas: int
    n_criticas: int
    estado: str


@dataclass
class ProjectData:
    project_title: Optional[str]
    consignacao: date
    prazo_fim: date
    prazo_dias: int
    data_referencia: date
    dias_decorridos: int
    dias_atraso_prazo: int
    pct_prazo_consumido: float
    avanco_global_pct: float
    avanco_global_metodo: str
    records: list = field(default_factory=list)
    capitulos: list = field(default_factory=list)
    total_tarefas: int = 0
    n_atrasadas: int = 0
    n_nao_iniciadas: int = 0
    n_criticas: int = 0
    n_capitulos_atrasados: int = 0
    tem_quantidades: bool = False


def parse_mpp(file_path: str) -> ProjectData:
    """Lê o ficheiro .mpp indicado e devolve um objeto ProjectData."""
    start_jvm()
    from org.mpxj.reader import UniversalProjectReader  # noqa: import after JVM start

    reader = UniversalProjectReader()
    project = reader.read(file_path)

    props = project.getProjectProperties()
    tasks = list(project.getTasks())

    aliases = _detect_aliases(project)
    tem_quantidades = aliases.get("qtd") is not None

    # --- datas âncora: sempre do calendário interno do ficheiro ---
    consignacao = _jdate_to_py(props.getStartDate())
    prazo_fim = _jdate_to_py(props.getFinishDate())
    data_referencia = _jdate_to_py(props.getStatusDate()) or _jdate_to_py(props.getCurrentDate()) or date.today()

    if consignacao is None or prazo_fim is None:
        # fallback: usar min/max das datas das tarefas
        starts = [_jdate_to_py(t.getStart()) for t in tasks if t.getStart() is not None]
        finishes = [_jdate_to_py(t.getFinish()) for t in tasks if t.getFinish() is not None]
        consignacao = consignacao or (min(starts) if starts else data_referencia)
        prazo_fim = prazo_fim or (max(finishes) if finishes else data_referencia)

    prazo_dias = (prazo_fim - consignacao).days + 1
    dias_decorridos = (data_referencia - consignacao).days + 1
    dias_atraso_prazo = max(0, (data_referencia - prazo_fim).days)
    pct_prazo_consumido = round(dias_decorridos / prazo_dias * 100, 1) if prazo_dias else 0.0

    # --- capítulos (outline level 1) ---
    capitulo_tasks = [t for t in tasks if t.getName() is not None and int(t.getOutlineLevel()) == 1]

    def get_chapter(t):
        cur = t
        while cur is not None and int(cur.getOutlineLevel()) > 1:
            parent = cur.getParentTask()
            if parent is None:
                break
            cur = parent
        return cur

    # --- tarefas-folha ---
    records: list[TaskRecord] = []
    for t in tasks:
        if t.getName() is None or t.getSummary():
            continue
        chapter = get_chapter(t)
        chapter_name = str(chapter.getName()) if chapter is not None else None
        chapter_wbs = str(chapter.getWBS()) if chapter is not None else None

        start = _jdate_to_py(t.getStart())
        finish = _jdate_to_py(t.getFinish())
        pct = _pct(t.getPercentageComplete())

        qtd_val = None
        un = ""
        art = ""
        id_mqt = ""
        if aliases.get("qtd"):
            raw = t.getText(aliases["qtd"])
            if raw:
                try:
                    qtd_val = float(str(raw).replace(" ", "").replace(",", "."))
                except ValueError:
                    qtd_val = None
        if aliases.get("un"):
            raw = t.getText(aliases["un"])
            un = str(raw) if raw else ""
        if aliases.get("art"):
            raw = t.getText(aliases["art"])
            art = str(raw) if raw else ""
        if aliases.get("id_mqt"):
            raw = t.getText(aliases["id_mqt"])
            id_mqt = str(raw) if raw else ""

        qtd_exec = round(qtd_val * pct / 100, 3) if qtd_val is not None else None

        atrasada = bool(finish is not None and finish < data_referencia and pct < 100)
        dias_atraso = (data_referencia - finish).days if atrasada else 0

        if pct >= 100:
            situacao = "Concluído"
        elif pct <= 0:
            situacao = "Não iniciado" + (" (ATRASADO)" if atrasada else "")
        else:
            situacao = "Em curso" + (" (ATRASADO)" if atrasada else "")

        records.append(TaskRecord(
            wbs=str(t.getWBS()), art=art, id_mqt=id_mqt,
            capitulo_wbs=chapter_wbs, capitulo=chapter_name,
            designacao=str(t.getName()), un=un,
            qtd_contratada=qtd_val, pct_exec=pct, qtd_executada=qtd_exec,
            data_inicio=start.isoformat() if start else None,
            data_fim=finish.isoformat() if finish else None,
            critica=bool(t.getCritical()), atrasada=atrasada, dias_atraso=dias_atraso,
            situacao=situacao,
        ))

    # --- resumo por capítulo ---
    capitulos: list[ChapterSummary] = []
    for c in capitulo_tasks:
        wbs = str(c.getWBS())
        name = str(c.getName())
        start = _jdate_to_py(c.getStart())
        finish = _jdate_to_py(c.getFinish())
        raw_pct = c.getPercentageComplete()
        recs_in_cap = [r for r in records if r.capitulo_wbs == wbs]
        if raw_pct is not None:
            pct = float(raw_pct)
        elif recs_in_cap:
            # rollup nativo ausente (comum em ficheiros não gerados pelo
            # MS Project) — calcula a partir das tarefas do capítulo
            pct = round(sum(r.pct_exec for r in recs_in_cap) / len(recs_in_cap), 1)
        else:
            pct = 0.0
        n_tasks = len(recs_in_cap)
        n_atrasadas = sum(1 for r in recs_in_cap if r.atrasada)
        n_nao_iniciadas = sum(1 for r in recs_in_cap if r.pct_exec <= 0)
        n_criticas = sum(1 for r in recs_in_cap if r.critica)
        if pct >= 100:
            estado = "Concluído"
        elif finish is not None and finish < data_referencia:
            estado = "ATRASADO"
        else:
            estado = "Em curso"
        capitulos.append(ChapterSummary(
            wbs=wbs, name=name,
            start=start.isoformat() if start else None,
            finish=finish.isoformat() if finish else None,
            pct=pct, n_tasks=n_tasks, n_atrasadas=n_atrasadas,
            n_nao_iniciadas=n_nao_iniciadas, n_criticas=n_criticas, estado=estado,
        ))

    # --- avanço físico global: ponderação do próprio MS Project ---
    # Preferência: tarefa de nível 0 (resumo geral do projeto), tal como o
    # MS Project a calcula e apresenta nativamente.
    root_tasks = [t for t in tasks if t.getName() is not None and int(t.getOutlineLevel()) == 0]
    if root_tasks:
        avanco_global_pct = _pct(root_tasks[0].getPercentageComplete())
        avanco_global_metodo = "% de conclusão da tarefa-resumo do projeto (MS Project)"
    else:
        # fallback 1: média ponderada pela duração das tarefas-folha
        leaf = [t for t in tasks if t.getName() is not None and not t.getSummary()]
        total_dur = sum(float(t.getDuration().getDuration()) for t in leaf if t.getDuration() is not None)
        weighted = sum(float(t.getDuration().getDuration()) * _pct(t.getPercentageComplete())
                        for t in leaf if t.getDuration() is not None)
        if total_dur:
            avanco_global_pct = round(weighted / total_dur, 1)
            avanco_global_metodo = "média ponderada pela duração das tarefas (fallback — sem tarefa-resumo no ficheiro)"
        elif leaf:
            # fallback 2: média simples (sem durações utilizáveis)
            avanco_global_pct = round(sum(_pct(t.getPercentageComplete()) for t in leaf) / len(leaf), 1)
            avanco_global_metodo = "média simples das tarefas (fallback — sem tarefa-resumo nem durações no ficheiro)"
        else:
            avanco_global_pct = 0.0
            avanco_global_metodo = "sem tarefas no ficheiro"

    data = ProjectData(
        project_title=str(props.getProjectTitle()) if props.getProjectTitle() else None,
        consignacao=consignacao, prazo_fim=prazo_fim, prazo_dias=prazo_dias,
        data_referencia=data_referencia, dias_decorridos=dias_decorridos,
        dias_atraso_prazo=dias_atraso_prazo, pct_prazo_consumido=pct_prazo_consumido,
        avanco_global_pct=avanco_global_pct, avanco_global_metodo=avanco_global_metodo,
        records=records, capitulos=capitulos,
        total_tarefas=len(records),
        n_atrasadas=sum(1 for r in records if r.atrasada),
        n_nao_iniciadas=sum(1 for r in records if r.pct_exec <= 0),
        n_criticas=sum(1 for r in records if r.critica),
        n_capitulos_atrasados=sum(1 for c in capitulos if c.estado == "ATRASADO"),
        tem_quantidades=tem_quantidades,
    )
    return data


def parse_mpp_bytes(file_bytes: bytes, filename: str = "planeamento.mpp") -> ProjectData:
    """Escreve os bytes recebidos (upload do Streamlit) para um ficheiro
    temporário e processa-o. Necessário porque o leitor MPXJ é mais
    fiável a ler de um caminho de ficheiro do que de um stream em memória
    vindo do Python via JPype."""
    suffix = os.path.splitext(filename)[1] or ".mpp"
    with tempfile.NamedTemporaryFile(suffix=suffix, delete=False) as tmp:
        tmp.write(file_bytes)
        tmp_path = tmp.name
    try:
        return parse_mpp(tmp_path)
    finally:
        try:
            os.unlink(tmp_path)
        except OSError:
            pass
