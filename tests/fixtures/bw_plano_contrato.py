"""Stand-in for the BW layer's ``$HERMES_HOME/scripts/bw_plano.py`` (MercadoBIM360/bw-agente#133).

The Teams adapter's BW glue (MercadoBIM360/bw-agente#144) loads that module at use and calls three
names on it, and calls back the adapter's ``_send_card`` and ``_bw_editar_card``. This stand-in implements the same contract, standard library only, so
``tests/gateway/test_teams_bw_plano.py`` drives the real adapter and SDK through it; point
``BW_PLANO_PY`` at the real module to run the same tests against it.

- ``await clique(adapter, ctx, sdk=None)`` answers the "Aprovar plano" click: one JSON line
  ``{repo, numero, planoId, aprovador: {aadId, nome}}`` to the factory's Unix socket, one line
  back, ``{"ok": true}`` or ``{"ok": false, "motivo": ...}``.
- ``await entregar_cron(adapter, chat_id, texto, metadata, enviar_texto, hermes_home)`` delivers the
  ``avisos-prs`` cron text: an aviso whose last line is ``BW-CARD {json}`` with ``planoUrl`` goes out as
  a card (its activity id kept in ``$HERMES_HOME``); one with ``{"atualizacao": {...}}`` and no ``planoUrl``
  edits that card in place through ``adapter._bw_editar_card(chat_id, activity_id, card)``.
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


def _arquivo_cards(hermes_home):
    return os.path.join(str(hermes_home), "bw_plano_cards.json")


def _chave(repo, numero, plano_id):
    return f"{repo}#{numero}#{plano_id}"


def _ler_cards(hermes_home):
    try:
        with open(_arquivo_cards(hermes_home), encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError):
        return {}


def _guardar_card(hermes_home, dados, activity_id):
    plano_id = int(dados["planoUrl"].rsplit("#issuecomment-", 1)[1])
    guardados = _ler_cards(hermes_home)
    guardados[_chave(dados["repo"], dados["numero"], plano_id)] = activity_id
    with open(_arquivo_cards(hermes_home), "w", encoding="utf-8") as f:
        json.dump(guardados, f)


def card_do_estado(atualizacao, cards):
    repo, numero, plano_id = atualizacao["repo"], atualizacao["numero"], atualizacao["planoId"]
    return cards.AdaptiveCard().with_version("1.4").with_body([
        cards.TextBlock(text=f"Plano {atualizacao['estado']}: {repo}#{numero}", wrap=True, weight="Bolder"),
    ]).with_actions([
        cards.OpenUrlAction(title="Plano detalhado",
                            url=f"https://github.com/{repo}/issues/{numero}#issuecomment-{plano_id}"),
    ])


async def _editar(adapter, chat_id, atualizacao, cards, hermes_home):
    activity_id = _ler_cards(hermes_home).get(
        _chave(atualizacao["repo"], atualizacao["numero"], atualizacao["planoId"]))
    if activity_id:
        return await adapter._bw_editar_card(chat_id, activity_id, card_do_estado(atualizacao, cards))
    return None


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
                dados = json.loads(linhas[-1][len(MARCADOR):])
                if "planoUrl" not in dados:
                    resultado = await _editar(adapter, chat_id, dados["atualizacao"], cards, hermes_home) or resultado
                    continue
                resultado = await adapter._send_card(chat_id, card_do_plano(dados, cards))
                _guardar_card(hermes_home, dados, resultado.id)
                continue
            except Exception:
                aviso = reserva
        if aviso.strip():
            resultado = await enviar_texto(aviso)
    return resultado
