"""Stand-in for the BW layer's ``$HERMES_HOME/scripts/bw_plano.py`` (MercadoBIM360/bw-agente#133).

The Teams adapter's BW glue (MercadoBIM360/bw-agente#144) loads that module at use and calls three
names on it. This stand-in implements the same contract, standard library only, so
``tests/gateway/test_teams_bw_plano.py`` drives the real adapter and SDK through it; point
``BW_PLANO_PY`` at the real module to run the same tests against it.

- ``await clique(adapter, ctx, sdk=None)`` answers the "Aprovar plano" click: one JSON line
  ``{repo, numero, planoId, aprovador: {aadId, nome}}`` to the factory's Unix socket, one line
  back, ``{"ok": true}`` or ``{"ok": false, "motivo": ...}``.
- ``await entregar_cron(adapter, chat_id, texto, metadata, enviar_texto, hermes_home)`` delivers the
  ``avisos-prs`` cron text: an aviso whose last line is ``BW-CARD {json}`` goes out as a card.
- ``so_texto(texto)`` drops the marker lines, for the text-only standalone send.
"""

import asyncio
import json
import os
import re
import socket

MARCADOR = "BW-CARD "
_GUID = re.compile(r"^[0-9a-fA-F]{8}(-[0-9a-fA-F]{4}){3}-[0-9a-fA-F]{12}$")


def _socket_path():
    return os.environ.get("BW_FABRICA_APROVACAO_SOCK", "/run/bw-fabrica/aprovacao.sock")


def aprovar(repo, numero, plano_id, aad_id, nome, prazo=12):
    pedido = {"repo": repo, "numero": numero, "planoId": plano_id, "aprovador": {"aadId": aad_id, "nome": nome}}
    try:
        with socket.socket(socket.AF_UNIX, socket.SOCK_STREAM) as s:
            s.settimeout(prazo)
            s.connect(_socket_path())
            s.sendall((json.dumps(pedido) + "\n").encode())
            buf = b""
            while not buf.endswith(b"\n"):
                parte = s.recv(4096)
                if not parte:
                    break
                buf += parte
        resposta = json.loads(buf)
    except (OSError, ValueError) as e:
        return "fora", (f"O serviço de aprovação da fábrica não respondeu ({type(e).__name__}). "
                        "Tente de novo ou aprove pelo GitHub com o rótulo plano:aprovado.")
    if resposta.get("ok") is True:
        return "aprovado", None
    return "recusado", str(resposta.get("motivo") or "A fábrica recusou a aprovação.")


def _cards(sdk):
    if sdk is not None:
        return sdk
    from microsoft_teams import cards
    return cards


async def clique(adapter, ctx, sdk=None):
    cards = _cards(sdk)
    quem = ctx.activity.from_
    negado = adapter._card_action_denied(quem)
    if negado:
        return adapter._invoke_message(negado)
    aad_id = getattr(quem, "aad_object_id", None) or ""
    if not _GUID.match(aad_id):
        return adapter._invoke_message("Não deu para saber quem clicou (sem aadObjectId). "
                                       "Aprove pelo GitHub com o rótulo plano:aprovado.")
    data = ctx.activity.value.action.data or {}
    nome = getattr(quem, "name", None) or aad_id
    estado, motivo = await asyncio.to_thread(
        aprovar, data.get("repo"), data.get("numero"), data.get("planoId"), aad_id, nome)
    if estado != "aprovado":
        return adapter._invoke_message(motivo)
    return adapter._invoke_card([
        cards.TextBlock(text=f"Aprovado por {nome}", wrap=True, weight="Bolder"),
        cards.TextBlock(text=f"{data.get('repo')}#{data.get('numero')}", wrap=True)])


def so_texto(texto):
    return "\n".join(linha for linha in texto.split("\n") if not linha.startswith(MARCADOR))


def _job_avisos_prs(hermes_home, job_id):
    try:
        with open(os.path.join(str(hermes_home), "cron", "jobs.json"), encoding="utf-8") as f:
            jobs = json.load(f).get("jobs", [])
    except (OSError, ValueError):
        return False
    return any(j.get("id") == job_id and j.get("name") == "avisos-prs" for j in jobs)


def card_do_plano(dados, cards):
    url = dados["planoUrl"]
    plano_id = int(url.rsplit("#issuecomment-", 1)[1])
    return cards.AdaptiveCard().with_version("1.4").with_body([
        cards.TextBlock(text=f"Plano para aprovar: {dados['repo']}#{dados['numero']}", wrap=True, weight="Bolder"),
    ]).with_actions([
        cards.OpenUrlAction(title="Ver o plano", url=url),
        cards.ExecuteAction(title="Aprovar plano", verb="bw_plano_aprovar", data={
            "hermes_action": "bw_plano_aprovar", "repo": dados["repo"], "numero": dados["numero"],
            "planoId": plano_id}),
    ])


async def entregar_cron(adapter, chat_id, texto, metadata, enviar_texto, hermes_home):
    if not _job_avisos_prs(hermes_home, (metadata or {}).get("job_id")):
        return await enviar_texto(so_texto(texto))
    cards = _cards(None)
    resultado = None
    for aviso in texto.split("\n\n"):
        linhas = aviso.split("\n")
        if linhas and linhas[-1].startswith(MARCADOR):
            reserva = "\n".join(linhas[:-1])
            try:
                card = card_do_plano(json.loads(linhas[-1][len(MARCADOR):]), cards)
                resultado = await adapter._send_card(chat_id, card)
                continue
            except Exception:
                aviso = reserva
        resultado = await enviar_texto(aviso)
    return resultado
