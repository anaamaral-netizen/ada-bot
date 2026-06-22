"""
relatorio.py — Lógica de query BigQuery e geração de XLSX para a Ada.

Responsável por:
- Calcular o intervalo de datas a partir do período solicitado
- Executar a query no BigQuery mês a mês
- Montar o arquivo XLSX com os dados consolidados
"""

import os
import re
import logging
import shutil
import tempfile
import calendar
from datetime import date, datetime
from dateutil.relativedelta import relativedelta

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from google.cloud import bigquery

logger = logging.getLogger(__name__)


# ── Colunas do relatório (ordem fixa) ──────────────────────────────────────
COLUNAS = [
    "user_profile_id", "email", "Agregacao_Periodo", "Periodo",
    "pageview_total", "pageview_lawsuit", "pageview_jurisprudence", "pageview_general",
    "pageview_jusIA", "pageview_modelo", "pageview_article", "pageview_journal",
    "pageview_topic", "pageview_motion", "Pesquisa_Juridica", "Consulta_Processual",
    "Background_Check", "Jurisprudencia", "JusIA", "Modelos", "Oportunidades",
    "Pecas", "Doutrina", "Diarios"
]


# ── Cliente BigQuery ────────────────────────────────────────────────────────
def get_bq_client():
    """
    Retorna cliente BigQuery via ADC (Application Default Credentials).
    - No GKE: resolve automaticamente via Workload Identity (sem JSON).
    - Local: usa 'gcloud auth application-default login'.
    """
    return bigquery.Client(project="jusbrasil-155317")


# ── Cálculo de períodos ─────────────────────────────────────────────────────
def calcular_meses(periodo: str) -> list[tuple[str, str, str]]:
    """
    Retorna lista de (data_inicio, data_fim, nome_curto) para o período pedido.

    Exemplos de período aceito:
      - "mensal" → mês anterior
      - "trimestral" → últimos 3 meses
      - "semestral" → últimos 6 meses
      - "anual" → jan até mês anterior do ano corrente
      - "maio 2026", "maio/2026" → mês específico
      - "março a maio 2026", "mar-mai/2026" → intervalo específico
    """
    hoje = date.today()
    ultimo_mes = hoje.replace(day=1) - relativedelta(days=1)  # último dia do mês anterior
    fim_ultimo_mes = ultimo_mes
    inicio_ultimo_mes = ultimo_mes.replace(day=1)

    periodo = periodo.lower().strip()

    MESES_PT = {
        "janeiro": 1, "jan": 1,
        "fevereiro": 2, "fev": 2,
        "março": 3, "mar": 3,
        "abril": 4, "abr": 4,
        "maio": 5, "mai": 5,
        "junho": 6, "jun": 6,
        "julho": 7, "jul": 7,
        "agosto": 8, "ago": 8,
        "setembro": 9, "set": 9,
        "outubro": 10, "out": 10,
        "novembro": 11, "nov": 11,
        "dezembro": 12, "dez": 12,
    }

    def mes_range(ano, mes):
        ultimo_dia = calendar.monthrange(ano, mes)[1]
        inicio = date(ano, mes, 1)
        fim = date(ano, mes, ultimo_dia)
        nome = inicio.strftime("%b").capitalize()
        return (inicio.isoformat(), fim.isoformat(), nome)

    def gerar_lista(inicio_date, fim_date):
        """Gera lista de meses entre duas datas (inclusive)."""
        resultado = []
        cur = inicio_date.replace(day=1)
        while cur <= fim_date.replace(day=1):
            resultado.append(mes_range(cur.year, cur.month))
            cur += relativedelta(months=1)
        return resultado

    # ── Períodos relativos ──
    if periodo in ("mensal", "ultimo mes", "último mês", "mes passado", "mês passado", "ultimo mês"):
        return [mes_range(inicio_ultimo_mes.year, inicio_ultimo_mes.month)]

    if periodo in ("trimestral", "ultimo trimestre", "último trimestre"):
        inicio = (inicio_ultimo_mes - relativedelta(months=2))
        return gerar_lista(inicio, fim_ultimo_mes)

    if periodo in ("semestral", "ultimo semestre", "último semestre"):
        inicio = (inicio_ultimo_mes - relativedelta(months=5))
        return gerar_lista(inicio, fim_ultimo_mes)

    if periodo in ("anual", "ano atual", "ano corrente", "ytd", "este ano", "esse ano"):
        inicio = date(hoje.year, 1, 1)
        return gerar_lista(inicio, fim_ultimo_mes)

    # ── N meses genérico: "últimos 2 meses", "2 meses", "últimos 10 meses" ──
    n_match = re.search(r"(\d+)\s*m[eê]ses?", periodo)
    if n_match:
        n = int(n_match.group(1))
        if not 1 <= n <= 24:
            raise ValueError(f"Período inválido: {n} meses. Informe entre 1 e 24 meses.")
        inicio = inicio_ultimo_mes - relativedelta(months=n - 1)
        return gerar_lista(inicio, fim_ultimo_mes)

    # ── Mês específico: "maio 2026", "maio/2026" ──
    for nome_mes, num_mes in MESES_PT.items():
        pattern = rf"\b{nome_mes}\s*[/\-]?\s*(\d{{4}})\b"
        m = re.search(pattern, periodo)
        if m:
            ano = int(m.group(1))
            return [mes_range(ano, num_mes)]

    # ── Intervalo: "março a maio 2026", "mar-mai 2026" ──
    intervalo = re.search(
        r"(\w+)\s*(?:a|ao|-|até)\s*(\w+)\s+(\d{4})", periodo
    )
    if intervalo:
        mes_ini_str, mes_fim_str, ano_str = intervalo.groups()
        ano = int(ano_str)
        mes_ini = MESES_PT.get(mes_ini_str.lower())
        mes_fim = MESES_PT.get(mes_fim_str.lower())
        if mes_ini and mes_fim:
            return gerar_lista(date(ano, mes_ini, 1), date(ano, mes_fim, 1))

    # Fallback: mês anterior
    return [mes_range(inicio_ultimo_mes.year, inicio_ultimo_mes.month)]


def nome_arquivo(cliente: str, meses: list) -> str:
    """
    Gera o nome do arquivo no padrão:
      Relatório - Maio/2026 - AGU.xlsx
      Relatório - Mar-Mai/2026 - MPAP.xlsx
    """
    if len(meses) == 1:
        inicio_date = datetime.strptime(meses[0][0], "%Y-%m-%d")
        periodo_str = inicio_date.strftime("%B/%Y").capitalize()
        # Capitalizar mês em português
        MESES_NOME = {
            "January": "Janeiro", "February": "Fevereiro", "March": "Março",
            "April": "Abril", "May": "Maio", "June": "Junho",
            "July": "Julho", "August": "Agosto", "September": "Setembro",
            "October": "Outubro", "November": "Novembro", "December": "Dezembro"
        }
        for en, pt in MESES_NOME.items():
            periodo_str = periodo_str.replace(en, pt)
    else:
        ano = meses[0][0][:4]
        nomes = [m[2] for m in meses]
        periodo_str = f"{nomes[0]}-{nomes[-1]}/{ano}"

    nome = f"Relatório - {periodo_str} - {cliente}.xlsx"
    # Remove separadores de path e caracteres inválidos em nomes de arquivo
    return re.sub(r'[/\\:*?"<>|]', "-", nome)


# ── SQL template ────────────────────────────────────────────────────────────
SQL_TEMPLATE = """
WITH
todos_usuarios AS (
  SELECT DISTINCT
    CAST(LINK.parent_user AS STRING) AS org_profile_id,
    CAST(LINK.user AS STRING) AS user_profile_id
  FROM `jusbrasil-155317.data_production_box_db.box_account_link` AS LINK
  WHERE LINK.parent_user = @pid
  UNION ALL
  SELECT CAST(@pid AS STRING) AS org_profile_id, CAST(@pid AS STRING) AS user_profile_id
),
usuarios_info AS (
  SELECT USERS.user_profile_id, USUARIO.email
  FROM todos_usuarios AS USERS
    JOIN `jusbrasil-155317.data_production_network.jusbrasil_perfil` AS PERFIL
      ON USERS.user_profile_id = CAST(PERFIL.id AS STRING)
    JOIN `jusbrasil-155317.data_production_network.jusbrasil_usuario` AS USUARIO
      ON CAST(USUARIO.id AS STRING) = CAST(PERFIL.id_usuario AS STRING)
  WHERE USUARIO.email NOT LIKE '%@jusbrasil.com%'
    AND USUARIO.email NOT LIKE '%@jusbr.com%'
),
events_GA4 AS (
  SELECT
    CAST(profile_id AS STRING) AS user_profile_id,
    '{agregacao}' AS Agregacao_Periodo,
    DATE(DATE_TRUNC(event_local_time, {trunc})) AS Periodo,
    COUNT(page_location) AS pageview_total,
    COUNT(CASE WHEN section = 'lawsuit' THEN page_location END) AS lawsuit,
    COUNT(CASE WHEN section = 'jurisprudence' THEN page_location END) AS jurisprudence,
    COUNT(CASE WHEN section = 'general' THEN page_location END) AS general,
    COUNT(CASE WHEN section = 'jus-ia' THEN page_location END) AS jusIA,
    COUNT(CASE WHEN section = 'model' THEN page_location END) AS modelo,
    COUNT(CASE WHEN section = 'article' THEN page_location END) AS article,
    COUNT(CASE WHEN section = 'journal' THEN page_location END) AS journal,
    COUNT(CASE WHEN section = 'topic' THEN page_location END) AS topic,
    COUNT(CASE WHEN section = 'motion' THEN page_location END) AS motion
  FROM `jusbrasil-155317.data_analytics_dataform.ga4_events`
  WHERE DATE(event_local_time) BETWEEN DATE('{data_inicio}') AND DATE('{data_fim}')
    AND event_name = 'page_view'
    AND section IN ('lawsuit','jurisprudence','general','jus-ia','model','article','journal','topic','motion')
  GROUP BY 1, 2, 3
),
uso_recursos AS (
  SELECT
    CAST(consumed_by AS STRING) AS user_profile_id,
    '{agregacao}' AS Agregacao_Periodo,
    DATE(DATE_TRUNC(RES.when, {trunc})) AS Periodo,
    COUNT(DISTINCT CASE WHEN feature_code IN ('view_lr_content_1000','view_lr_content','organization_documents') THEN resource_id END) AS Pesquisa_Juridica,
    COUNT(DISTINCT CASE WHEN feature_code IN ('view_ls_content_1000','view_ls_entity_content_upper_bound','monitor_lawsuit','lawsuit_query') THEN resource_id END) AS Consulta_Processual,
    COUNT(DISTINCT CASE WHEN feature_code IN ('third_party_background_check') THEN resource_id END) AS Background_Check,
    COUNT(DISTINCT CASE WHEN feature_code IN ('legal_quote','copy_juris_content','download_juris_content','view_lr_plain_facts','view_thesis_and_facts','view_related_summary') THEN resource_id END) AS Jurisprudencia,
    COUNT(DISTINCT CASE WHEN feature_code IN ('ai_response') THEN resource_id END) AS JusIA,
    COUNT(DISTINCT CASE WHEN feature_code IN ('copy_modelos_content','download_modelos_content') THEN resource_id END) AS Modelos,
    COUNT(DISTINCT CASE WHEN feature_code IN ('eo_leads_answer') THEN resource_id END) AS Oportunidades,
    COUNT(DISTINCT CASE WHEN feature_code IN ('copy_pecas_content','download_pecas_content') THEN resource_id END) AS Pecas,
    COUNT(DISTINCT CASE WHEN feature_code IN ('view_doctrine_content','copy_doctrine_content','abnt_quote_doctrine') THEN resource_id END) AS Doutrina,
    COUNT(DISTINCT CASE WHEN feature_code IN ('download_diarios_content','monitor_publications') THEN resource_id END) AS Diarios
  FROM `jusbrasil-155317.data_production_box_db.box_resource_use` AS RES
  WHERE DATE(RES.when) BETWEEN DATE('{data_inicio}') AND DATE('{data_fim}')
    AND consumed_by IN (SELECT user_profile_id FROM todos_usuarios)
  GROUP BY 1, 2, 3
),
atividades AS (
  SELECT
    COALESCE(G.user_profile_id, R.user_profile_id) AS user_profile_id,
    COALESCE(G.Agregacao_Periodo, R.Agregacao_Periodo) AS Agregacao_Periodo,
    COALESCE(G.Periodo, R.Periodo) AS Periodo,
    COALESCE(G.pageview_total, 0) AS pageview_total,
    COALESCE(G.lawsuit, 0) AS pageview_lawsuit,
    COALESCE(G.jurisprudence, 0) AS pageview_jurisprudence,
    COALESCE(G.general, 0) AS pageview_general,
    COALESCE(G.jusIA, 0) AS pageview_jusIA,
    COALESCE(G.modelo, 0) AS pageview_modelo,
    COALESCE(G.article, 0) AS pageview_article,
    COALESCE(G.journal, 0) AS pageview_journal,
    COALESCE(G.topic, 0) AS pageview_topic,
    COALESCE(G.motion, 0) AS pageview_motion,
    COALESCE(R.Pesquisa_Juridica, 0) AS Pesquisa_Juridica,
    COALESCE(R.Consulta_Processual, 0) AS Consulta_Processual,
    COALESCE(R.Background_Check, 0) AS Background_Check,
    COALESCE(R.Jurisprudencia, 0) AS Jurisprudencia,
    COALESCE(R.JusIA, 0) AS JusIA,
    COALESCE(R.Modelos, 0) AS Modelos,
    COALESCE(R.Oportunidades, 0) AS Oportunidades,
    COALESCE(R.Pecas, 0) AS Pecas,
    COALESCE(R.Doutrina, 0) AS Doutrina,
    COALESCE(R.Diarios, 0) AS Diarios
  FROM events_GA4 G
    FULL OUTER JOIN uso_recursos R
      ON G.user_profile_id = R.user_profile_id
      AND G.Periodo = R.Periodo
)
SELECT
  I.user_profile_id, I.email,
  A.Agregacao_Periodo, A.Periodo,
  A.pageview_total, A.pageview_lawsuit, A.pageview_jurisprudence, A.pageview_general,
  A.pageview_jusIA, A.pageview_modelo, A.pageview_article, A.pageview_journal,
  A.pageview_topic, A.pageview_motion,
  A.Pesquisa_Juridica, A.Consulta_Processual, A.Background_Check, A.Jurisprudencia,
  A.JusIA, A.Modelos, A.Oportunidades, A.Pecas, A.Doutrina, A.Diarios
FROM usuarios_info I
  LEFT JOIN atividades A ON I.user_profile_id = A.user_profile_id
ORDER BY I.email, A.Periodo
"""


def executar_query(pid: str, data_inicio: str, data_fim: str, is_mprs: bool = False) -> list:
    """Executa a query no BigQuery e retorna lista de rows."""
    agregacao = "DIARIA" if is_mprs else "MENSAL"
    trunc = "DAY" if is_mprs else "MONTH"

    if not pid or not pid.isdigit():
        raise ValueError(f"PID inválido: {pid!r}")

    sql = SQL_TEMPLATE.format(
        agregacao=agregacao,
        trunc=trunc,
        data_inicio=data_inicio,
        data_fim=data_fim,
    )

    client = get_bq_client()
    job_config = bigquery.QueryJobConfig(
        # INT64 para evitar cast implícito em toda a tabela no WHERE (melhora performance do scan)
        query_parameters=[bigquery.ScalarQueryParameter("pid", "INT64", int(pid))]
    )
    query_job = client.query(sql, job_config=job_config)
    rows = []
    for row in query_job.result():
        periodo = row.Periodo.isoformat() if row.Periodo else None
        rows.append([
            row.user_profile_id, row.email, row.Agregacao_Periodo, periodo,
            row.pageview_total, row.pageview_lawsuit, row.pageview_jurisprudence, row.pageview_general,
            row.pageview_jusIA, row.pageview_modelo, row.pageview_article, row.pageview_journal,
            row.pageview_topic, row.pageview_motion,
            row.Pesquisa_Juridica, row.Consulta_Processual, row.Background_Check, row.Jurisprudencia,
            row.JusIA, row.Modelos, row.Oportunidades, row.Pecas, row.Doutrina, row.Diarios
        ])
    return rows


def gerar_xlsx(rows: list, caminho: str) -> str:
    """Cria o arquivo XLSX e retorna o caminho."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Dados"

    header_fill = PatternFill(start_color="1F3864", end_color="1F3864", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True, size=10)

    for col_idx, col_name in enumerate(COLUNAS, start=1):
        cell = ws.cell(row=1, column=col_idx, value=col_name)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")

    for row_idx, row in enumerate(rows, start=2):
        for col_idx, value in enumerate(row, start=1):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            if row_idx % 2 == 0:
                cell.fill = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")

    col_widths = {1: 18, 2: 35, 3: 14, 4: 12}
    for col_idx in range(1, len(COLUNAS) + 1):
        ws.column_dimensions[get_column_letter(col_idx)].width = col_widths.get(col_idx, 14)

    ws.freeze_panes = "A2"
    wb.save(caminho)
    return caminho


def gerar_relatorio(cliente: str, pid: str, periodo: str) -> dict:
    """
    Ponto de entrada principal.
    Retorna dict com: caminho_arquivo, nome_arquivo, n_usuarios, meses_cobertos, erro
    """
    if not pid or not pid.isdigit():
        return {"erro": "PID inválido. Informe um PID numérico, ex.: `PID 12345678`."}

    pid_mprs = os.environ.get("PID_MPRS", "")
    is_mprs = bool(pid_mprs) and pid == pid_mprs  # PID especial para agregação diária

    try:
        meses = calcular_meses(periodo)
    except ValueError as e:
        return {"erro": str(e)}
    except Exception:
        logger.exception("Erro ao calcular meses para período '%s'", periodo)
        return {"erro": f"Não consegui interpretar o período '{periodo}'."}

    todas_rows = []
    for data_inicio, data_fim, _ in meses:
        try:
            rows = executar_query(pid, data_inicio, data_fim, is_mprs=is_mprs)
            todas_rows.extend(rows)
        except Exception:
            logger.exception("Erro ao consultar BigQuery para %s (pid=%s)", data_inicio, pid)
            return {"erro": "Erro ao consultar os dados. A equipe foi notificada."}

    if not todas_rows:
        return {"erro": f"Nenhum usuário encontrado para o PID {pid}. Verifique se o PID está correto."}

    nome = nome_arquivo(cliente, meses)
    tmp_dir = tempfile.mkdtemp(prefix="ada_")
    caminho = os.path.join(tmp_dir, nome)
    gerar_xlsx(todas_rows, caminho)

    usuarios_unicos = len(set(r[0] for r in todas_rows if r[0]))

    return {
        "caminho_arquivo": caminho,
        "nome_arquivo": nome,
        "n_usuarios": usuarios_unicos,
        "meses_cobertos": len(meses),
        "erro": None,
    }
