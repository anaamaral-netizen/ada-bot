"""
app.py — Ada: Slack Bot de Relatórios de Uso B2G/B2B
Jus Soluções · Customer Success

Uso no Slack:
  @ada relatório mensal AGU, PID 12345678
  @ada trimestral MPAP, PID 51327089
  @ada relatório de março a maio 2026, TRT 16, PID 99887766
"""

import os
import re
import shutil
import logging
from concurrent.futures import ThreadPoolExecutor
from slack_bolt import App
from slack_bolt.adapter.socket_mode import SocketModeHandler
from relatorio import gerar_relatorio

logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)

app = App(token=os.environ["SLACK_BOT_TOKEN"])

# Pool de threads com limite para evitar sobrecarga em picos de requisições
_executor = ThreadPoolExecutor(max_workers=10, thread_name_prefix="ada_")


# ── Parser de intenção ──────────────────────────────────────────────────────
def parsear_pedido(texto: str) -> dict | None:
    """
    Extrai cliente, PID e período de uma mensagem em linguagem natural.

    Exemplos aceitos:
      "relatório mensal AGU, PID 12345678"
      "trimestral MPAP pid 51327089"
      "relatório de março a maio 2026, TRT 16, PID 99887766"
      "ultimo mes cliente xyz pid=99001122"
    """
    texto = texto.strip()

    # Extrai PID — exige o marcador "pid" para evitar capturar números do nome do cliente
    pid_match = re.search(r"pid\s*[=:\s]\s*(\d{6,12})", texto, re.IGNORECASE)
    if not pid_match:
        return None

    pid = pid_match.group(1)
    if not pid.isdigit():
        return None
    texto_sem_pid = re.sub(r"pid\s*[=:\s]?\s*\d{6,12}", "", texto, flags=re.IGNORECASE).strip()

    # Extrai período — tenta capturar frases de período conhecidas
    # IMPORTANTE: palavras exatas antes de prefixos parciais, e trimestre/semestre ancorados com \b
    PERIODOS_FIXOS = [
        # Palavras-chave exatas (primeiro, para não ser engolido por padrões genéricos)
        r"trimestral", r"semestral", r"anual", r"mensal",
        r"(?:último\s*)?trimestre\b", r"(?:último\s*)?semestre\b",
        r"último\s*m[eê]s", r"m[eê]s\s*passado", r"ultimo\s*mes",
        r"este\s*ano", r"esse\s*ano", r"ytd", r"ano\s*(?:atual|corrente)",
        # N meses genérico — captura "últimos 2 meses", "2 meses", "últimos 10 meses", etc.
        r"(?:últimos?\s*)?\d+\s*m[eê]ses?",
        # Intervalo de meses com ano: "março a maio 2026", "mar-mai 2026"
        r"(?:jan|fev|mar|abr|mai|jun|jul|ago|set|out|nov|dez)\w*\s*(?:a|ao|-|até)\s*(?:jan|fev|mar|abr|mai|jun|jul|ago|set|out|nov|dez)\w*\s*\d{4}",
        r"(?:janeiro|fevereiro|março|abril|maio|junho|julho|agosto|setembro|outubro|novembro|dezembro)\s*(?:a|ao|-|até)\s*\w+\s*\d{4}",
        # Mês específico com ano: "maio 2026", "maio/2026"
        r"(?:jan|fev|mar|abr|mai|jun|jul|ago|set|out|nov|dez)\w*\s*[/\-]?\s*\d{4}",
        r"(?:janeiro|fevereiro|março|abril|maio|junho|julho|agosto|setembro|outubro|novembro|dezembro)\s*[/\-]?\s*\d{4}",
    ]

    periodo = "mensal"  # padrão
    for pat in PERIODOS_FIXOS:
        m = re.search(pat, texto_sem_pid, re.IGNORECASE)
        if m:
            periodo = m.group(0).strip()
            texto_sem_pid = texto_sem_pid[:m.start()] + texto_sem_pid[m.end():]
            break

    # O que sobra (após remover ruído) é o nome do cliente
    ruido = r"\b(relat[oó]rio|de|do|da|para|emite?|gera?|busca?|traz?|me|um|o|a)\b"
    cliente = re.sub(ruido, " ", texto_sem_pid, flags=re.IGNORECASE)
    cliente = re.sub(r"[,\s]+", " ", cliente).strip(" ,.-")

    if not cliente:
        cliente = "Cliente"

    return {"cliente": cliente, "pid": pid, "periodo": periodo}


# ── Processamento assíncrono (evita timeout do Slack de 3s) ────────────────
def _executar_pedido(say, client, user, channel, pedido):
    resultado = gerar_relatorio(
        cliente=pedido["cliente"],
        pid=pedido["pid"],
        periodo=pedido["periodo"],
    )

    if resultado.get("erro"):
        say(f"<@{user}> ❌ {resultado['erro']}")
        return

    try:
        client.files_upload_v2(
            channels=channel,
            file=resultado["caminho_arquivo"],
            filename=resultado["nome_arquivo"],
            initial_comment=(
                f"<@{user}> ✅ *{pedido['cliente']}* | {resultado['meses_cobertos']} "
                f"{'mês' if resultado['meses_cobertos'] == 1 else 'meses'} | "
                f"{resultado['n_usuarios']} usuários"
            ),
        )
    finally:
        shutil.rmtree(os.path.dirname(resultado.get("caminho_arquivo", "")), ignore_errors=True)


def _processar_pedido(event, say, client, user, channel, pedido):
    try:
        _executar_pedido(say, client, user, channel, pedido)
    except Exception:
        logger.exception("Falha ao processar pedido (pid=%s)", pedido.get("pid"))
        say(f"<@{user}> ❌ Erro inesperado ao gerar o relatório. A equipe foi notificada.")


def _executar_pedido_dm(say, client, channel, pedido):
    resultado = gerar_relatorio(
        cliente=pedido["cliente"],
        pid=pedido["pid"],
        periodo=pedido["periodo"],
    )

    if resultado.get("erro"):
        say(f"❌ {resultado['erro']}")
        return

    try:
        client.files_upload_v2(
            channels=channel,
            file=resultado["caminho_arquivo"],
            filename=resultado["nome_arquivo"],
            initial_comment=(
                f"✅ *{pedido['cliente']}* | {resultado['meses_cobertos']} "
                f"{'mês' if resultado['meses_cobertos'] == 1 else 'meses'} | "
                f"{resultado['n_usuarios']} usuários"
            ),
        )
    finally:
        shutil.rmtree(os.path.dirname(resultado.get("caminho_arquivo", "")), ignore_errors=True)


def _processar_pedido_dm(event, say, client, pedido):
    channel = event.get("channel")
    try:
        _executar_pedido_dm(say, client, channel, pedido)
    except Exception:
        logger.exception("Falha ao processar pedido DM (pid=%s)", pedido.get("pid"))
        say("❌ Erro inesperado ao gerar o relatório. A equipe foi notificada.")


# ── Handler de menção ───────────────────────────────────────────────────────
@app.event("app_mention")
def handle_mention(ack, event, say, client):
    ack()  # responde ao Slack em <3s para evitar reenvio do evento

    texto = event.get("text", "")
    user = event.get("user")
    channel = event.get("channel")

    texto_limpo = re.sub(r"<@[A-Z0-9]+>", "", texto).strip()

    if re.search(r"\b(ajuda|help|como usar|o que você faz)\b", texto_limpo, re.IGNORECASE):
        say(
            f"Oi <@{user}>! Sou a Ada, seu bot de relatórios de uso B2G/B2B. 📊\n\n"
            "*Como usar:*\n"
            "> `@ada relatório mensal AGU, PID 12345678`\n"
            "> `@ada trimestral MPAP, PID 51327089`\n"
            "> `@ada março a maio 2026, TRT 16, PID 99887766`\n\n"
            "Períodos aceitos: _mensal, trimestral, semestral, anual, ou um mês específico como \"maio 2026\"_"
        )
        return

    pedido = parsear_pedido(texto_limpo)

    if not pedido:
        say(
            f"<@{user}> não consegui identificar o PID na sua mensagem. "
            "Exemplo: `@ada relatório mensal AGU, PID 12345678`"
        )
        return

    say(f"<@{user}> gerando relatório de *{pedido['periodo']}* para *{pedido['cliente']}* (PID {pedido['pid']})... ⏳")
    _executor.submit(_processar_pedido, event, say, client, user, channel, pedido)


# ── Handler de DM ───────────────────────────────────────────────────────────
@app.event("message")
def handle_dm(ack, event, say, client):
    """Aceita pedidos também via DM direta com o bot."""
    ack()  # responde ao Slack em <3s para evitar reenvio do evento

    if event.get("channel_type") != "im":
        return
    if event.get("bot_id") or event.get("subtype"):
        return  # ignora mensagens do próprio bot e edições/exclusões

    texto = event.get("text", "").strip()

    if re.search(r"\b(ajuda|help|oi|olá|ola)\b", texto, re.IGNORECASE):
        say(
            "Oi! Sou a Ada 👋\n\n"
            "Me diga o cliente, PID e período. Exemplos:\n"
            "> `relatório mensal AGU, PID 12345678`\n"
            "> `trimestral MPAP PID 51327089`\n"
            "> `março a maio 2026, TRT 16, PID 99887766`"
        )
        return

    pedido = parsear_pedido(texto)

    if not pedido:
        say("Não encontrei o PID na mensagem. Exemplo: `relatório mensal AGU, PID 12345678`")
        return

    say(f"Gerando *{pedido['periodo']}* para *{pedido['cliente']}* (PID {pedido['pid']})... ⏳")
    _executor.submit(_processar_pedido_dm, event, say, client, pedido)


# ── Inicialização ───────────────────────────────────────────────────────────
if __name__ == "__main__":
    handler = SocketModeHandler(app, os.environ["SLACK_APP_TOKEN"])
    logger.info("Ada iniciando... 🚀")
    handler.start()
