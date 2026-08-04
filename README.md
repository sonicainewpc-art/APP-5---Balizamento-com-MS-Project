# Balizamento de Obra (MS Project → Relatório)

App em Streamlit que lê um planeamento de obra em **Microsoft Project (.mpp)**
e gera automaticamente:

1. **Relatório de Balizamento de Obra** (Word) — resumo executivo, balizamento
   de prazo, avanço físico por capítulo, tarefas críticas (caminho crítico),
   situações de relevo e recomendações.
2. **Quadro de Acompanhamento** (Excel, 5 folhas) — Resumo, Capítulos, Tarefas
   Críticas, Tarefas Atrasadas e o Quadro Completo com todos os artigos.

O balizamento é **físico e de prazo** (% de execução, datas, caminho
crítico) — não financeiro, porque um ficheiro MS Project não tem preços
associados.

## Como funciona

- **Datas** (Data de Consignação e Data Limite): lidas diretamente do
  calendário interno do ficheiro `.mpp` (Project Start / Project Finish).
  Não são pedidas ao utilizador.
- **Avanço físico global**: usa a percentagem de conclusão da tarefa-resumo
  do projeto, tal como o próprio MS Project a calcula.
- **Quantidades por artigo**: se o ficheiro tiver campos personalizados de
  quantidade/unidade/artigo (ex.: "qtd", "un", "ART.º"), são detetados
  automaticamente pelo nome do campo (alias), seja qual for o slot
  `TextN` onde estejam guardados. Se não existirem, o relatório usa apenas
  % de execução e datas.
- **Empreiteiro / Fiscalização**: não vêm no ficheiro — são preenchidos
  manualmente na app antes de gerar o relatório.

## Estrutura do projeto

```
app.py              — interface Streamlit (upload, formulário, downloads)
mpp_parser.py        — leitura do .mpp via MPXJ/JPype e cálculo das métricas
report_docx.py       — geração do relatório Word (python-docx)
report_xlsx.py        — geração do quadro Excel (openpyxl)
narrative_ai.py       — resumo executivo opcional via Claude Haiku
requirements.txt      — dependências Python
packages.txt           — dependências de sistema (Java, para o MPXJ)
.streamlit/config.toml — tema visual
```

## Correr localmente

Requer Python 3.10+ e um JRE instalado (o MPXJ corre em Java através do
JPype).

```bash
# Instalar um JRE (Debian/Ubuntu)
sudo apt-get install default-jre-headless

# Instalar dependências Python
pip install -r requirements.txt

# (Opcional) chave da Anthropic para o resumo executivo com IA
cp .streamlit/secrets.toml.example .streamlit/secrets.toml
# editar .streamlit/secrets.toml e colocar a tua chave

# Correr a app
streamlit run app.py
```

## Publicar no GitHub

```bash
git init
git add .
git commit -m "Balizamento de Obra — app inicial"
git branch -M main
git remote add origin https://github.com/<o-teu-utilizador>/balizamento-obra-app.git
git push -u origin main
```

O `.gitignore` já exclui `.streamlit/secrets.toml` — a tua chave de API
nunca é enviada para o GitHub.

## Publicar no Streamlit Community Cloud

1. Em [share.streamlit.io](https://share.streamlit.io), escolher **New app**
   e apontar para o repositório acima, ficheiro principal `app.py`.
2. O Streamlit Cloud lê automaticamente o `requirements.txt` (pacotes
   Python) e o `packages.txt` (pacotes de sistema — instala o Java
   necessário para o MPXJ).
3. Em **Settings → Secrets**, colar o conteúdo de
   `.streamlit/secrets.toml.example` com a tua chave real (passo opcional
   — sem chave, a app funciona à mesma, só sem o resumo gerado por IA).
4. Guardar e aguardar o deploy (o primeiro arranque demora um pouco mais
   por causa da instalação do Java).

## Limitações conhecidas

- Só processa ficheiros `.mpp`. Outros formatos (Excel, PDF, XML) não são
  aceites — a app mostra um erro claro nesse caso.
- Não faz balizamento financeiro (sem preços/valores no ficheiro-fonte).
- A deteção de campos de quantidade assume nomes de alias comuns em
  português ("qtd", "un", "ART.º", "ID MQT"); ficheiros com nomenclatura
  muito diferente podem não ser reconhecidos automaticamente.
