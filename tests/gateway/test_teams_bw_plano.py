"""BW glue in the Teams adapter (MercadoBIM360/bw-agente#144): the "Aprovar plano" click and the
``avisos-prs`` cron card go to ``$HERMES_HOME/scripts/bw_plano.py``, loaded at use.

Runs the real adapter and the real microsoft-teams-apps SDK (the ``teams`` extra), a fake factory
socket in a temp dir and ``tests/fixtures/bw_plano_contrato.py`` as the BW module; set
``BW_PLANO_PY`` to run the same cases against the real bw_plano.py.
"""

import importlib.util
import json
import os
import shutil
import socket
import tempfile
import threading
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import AsyncMock, patch

import pytest


def _sdk_installed() -> bool:
    try:
        return importlib.util.find_spec("microsoft_teams.apps") is not None
    except (ImportError, ValueError):
        return False


pytestmark = [pytest.mark.skipif(not _sdk_installed(), reason="needs the teams extra (microsoft-teams-apps)"),
              pytest.mark.anyio]

if _sdk_installed():
    from gateway.config import PlatformConfig
    from tests.gateway._plugin_adapter_loader import load_plugin_adapter

    _teams = load_plugin_adapter("teams")
    with patch("pm.extras.ensure_and_bind", lambda _f, importer, g, **_kw: g.update(importer()) or True):
        assert _teams.check_teams_requirements() is True
    with _teams._suppress_third_party_dotenv():
        from microsoft_teams.api.activities.invoke.adaptive_card import AdaptiveCardInvokeActivity
        from microsoft_teams.api.models.adaptive_card import (
            AdaptiveCardActionCardResponse, AdaptiveCardActionMessageResponse)

_STUB = Path(__file__).resolve().parents[1] / "fixtures" / "bw_plano_contrato.py"
_GUID = "6f1c2a9e-0b3d-4e5f-8a7b-9c0d1e2f3a4b"
_OUTRO_GUID = "00000000-1111-2222-3333-444444444444"
_REPO, _NUMERO, _PLANO_ID = "MercadoBIM360/bw-fabrica-teste", 7, 7281889703
_PLANO_URL = f"https://github.com/{_REPO}/issues/{_NUMERO}#issuecomment-{_PLANO_ID}"
_CHAT = "19:prs-bw@thread.v2"
_AVISO = f"Plano para aprovar: {_REPO}#{_NUMERO} {_PLANO_URL}"
_MARCADOR = "BW-CARD " + json.dumps({"repo": _REPO, "numero": _NUMERO, "planoUrl": _PLANO_URL})
_CRON_TEXT = f"PR #12 mesclado em MercadoBIM360/bw-agente\n\n{_AVISO}\n{_MARCADOR}"
_ATUALIZACAO = "BW-CARD " + json.dumps({"atualizacao": {
    "repo": _REPO, "numero": _NUMERO, "planoId": _PLANO_ID, "estado": "fechada", "em": "2026-12-01T12:00:00Z"}})
_CRON_ATUALIZACAO = f"PR #12 mesclado em MercadoBIM360/bw-agente\n\n{_ATUALIZACAO}"


def _hermes_home() -> Path:
    from hermes_constants import get_hermes_home
    return get_hermes_home()


@pytest.fixture
def bw_home(monkeypatch):
    """A Hermes home with bw_plano.py in scripts/, the avisos-prs job and a short factory socket path."""
    home = _hermes_home()
    (home / "scripts").mkdir(parents=True, exist_ok=True)
    shutil.copyfile(os.environ.get("BW_PLANO_PY") or _STUB, home / "scripts" / "bw_plano.py")
    (home / "cron").mkdir(parents=True, exist_ok=True)
    (home / "cron" / "jobs.json").write_text(json.dumps({"jobs": [{"id": "job-avisos", "name": "avisos-prs"}]}))
    sock_dir = tempfile.mkdtemp(prefix="bwp")  # AF_UNIX paths are capped near 104 bytes on macOS
    monkeypatch.setenv("BW_FABRICA_APROVACAO_SOCK", os.path.join(sock_dir, "aprovacao.sock"))
    monkeypatch.setenv("TEAMS_ALLOWED_USERS", _GUID)
    monkeypatch.delenv("TEAMS_ALLOW_ALL_USERS", raising=False)
    yield home
    shutil.rmtree(sock_dir, ignore_errors=True)


class _Fabrica:
    """The factory's approval socket: records each request line and answers with ``resposta``."""

    def __init__(self, resposta: dict):
        self.pedidos: list = []
        self._srv = socket.socket(socket.AF_UNIX, socket.SOCK_STREAM)
        self._srv.bind(os.environ["BW_FABRICA_APROVACAO_SOCK"])
        self._srv.listen(1)
        self._resposta = (json.dumps(resposta) + "\n").encode()
        self._thread = threading.Thread(target=self._serve, daemon=True)
        self._thread.start()

    def _serve(self):
        try:
            conn, _ = self._srv.accept()
        except OSError:
            return
        with conn:
            buf = b""
            while not buf.endswith(b"\n"):
                parte = conn.recv(4096)
                if not parte:
                    break
                buf += parte
            self.pedidos.append(json.loads(buf))
            conn.sendall(self._resposta)

    def close(self):
        self._srv.close()


@pytest.fixture
def fabrica(bw_home):
    abertas = []

    def abrir(resposta):
        abertas.append(_Fabrica(resposta))
        return abertas[-1]
    yield abrir
    for f in abertas:
        f.close()


def _adapter():
    return _teams.TeamsAdapter(PlatformConfig(enabled=True, extra={
        "client_id": "bot-id", "client_secret": "secret", "tenant_id": "tenant"}))


def _ctx(aad_id=_GUID, name="Fulano", from_id="29:fulano", data=None):
    sender = {"id": from_id, "name": name}
    if aad_id is not None:
        sender["aadObjectId"] = aad_id
    activity = AdaptiveCardInvokeActivity.model_validate({
        "type": "invoke", "name": "adaptiveCard/action", "id": "act-1", "channelId": "msteams",
        "serviceUrl": "https://smba.trafficmanager.net/teams/", "from": sender,
        "conversation": {"id": _CHAT, "conversationType": "groupChat"}, "recipient": {"id": "28:bot", "name": "BW"},
        "value": {"action": {"type": "Action.Execute", "verb": "bw_plano_aprovar", "data": data or {
            "hermes_action": "bw_plano_aprovar", "repo": _REPO, "numero": _NUMERO, "planoId": _PLANO_ID}}}})
    return SimpleNamespace(activity=activity)


def _message(response) -> str:
    assert isinstance(response.body, AdaptiveCardActionMessageResponse)
    return response.body.value


def _card_texts(response) -> str:
    assert isinstance(response.body, AdaptiveCardActionCardResponse)
    return " ".join(block.text for block in response.body.value.body)


# ── the click ─────────────────────────────────────────────────────────────────────────────────

async def test_approved_click_turns_the_card_into_approved_by(fabrica):
    servidor = fabrica({"ok": True})
    response = await _adapter()._on_card_action(_ctx())
    assert response.status == 200
    assert "Aprovado por Fulano" in _card_texts(response)
    assert servidor.pedidos == [{"repo": _REPO, "numero": _NUMERO, "planoId": _PLANO_ID,
                                 "aprovador": {"aadId": _GUID, "nome": "Fulano"}}]


async def test_refused_click_shows_the_factorys_reason(fabrica):
    fabrica({"ok": False, "motivo": "o plano do card não é o atual"})
    response = await _adapter()._on_card_action(_ctx())
    assert _message(response) == "o plano do card não é o atual"


async def test_click_with_the_socket_down_says_so_and_points_to_github(bw_home):
    response = await _adapter()._on_card_action(_ctx())  # nobody listens on the socket path
    text = _message(response)
    assert "não respondeu" in text and "plano:aprovado" in text


async def test_click_without_an_aad_guid_never_opens_the_socket(fabrica, monkeypatch):
    monkeypatch.setenv("TEAMS_ALLOWED_USERS", "29:fulano")  # allowed by id, but no aadObjectId to send
    servidor = fabrica({"ok": True})
    text = _message(await _adapter()._on_card_action(_ctx(aad_id=None)))
    assert "plano:aprovado" in text
    assert servidor.pedidos == []


async def test_click_denied_by_the_allowlist_never_opens_the_socket(fabrica):
    from agent.i18n import t
    servidor = fabrica({"ok": True})
    response = await _adapter()._on_card_action(_ctx(aad_id=_OUTRO_GUID))
    assert _message(response) == t("platform.shared.not_authorized")
    assert servidor.pedidos == []


@pytest.mark.parametrize("modulo", ["", "raise RuntimeError('quebrado')\n",
                                    "async def clique(adapter, ctx, sdk=None):\n    raise RuntimeError('x')\n"],
                         ids=["missing", "import-error", "clique-raises"])
async def test_click_without_a_working_bw_plano_answers_a_clear_message(bw_home, modulo):
    _bw_plano_como(bw_home, modulo)
    text = _message(await _adapter()._on_card_action(_ctx()))
    assert "bw_plano" in text and "plano:aprovado" in text


async def test_other_clicks_without_a_session_still_answer_unknown_action(bw_home):
    from agent.i18n import t
    response = await _adapter()._on_card_action(_ctx(data={"hermes_action": "approve_once"}))
    assert _message(response) == t("platform.teams.approval.unknown_action")


# ── the cron delivery ──────────────────────────────────────────────────────────────────────────

def _sending_adapter():
    adapter = _adapter()
    send = AsyncMock(return_value=SimpleNamespace(id="sent-1"))
    adapter._app = SimpleNamespace(send=send)
    return adapter, send


def _sent(send) -> list:
    """What went out, in order: ("card", card) or ("text", text)."""
    out = []
    for call in send.await_args_list:
        activity = call.args[1]
        attachments = getattr(activity, "attachments", None) or []
        if attachments:
            out.append(("card", attachments[0].content))
        else:
            out.append(("text", activity if isinstance(activity, str) else activity.text))
    return out


async def test_cron_send_with_the_marker_delivers_the_plan_card(bw_home):
    adapter, send = _sending_adapter()
    result = await adapter.send(_CHAT, _CRON_TEXT, metadata={"job_id": "job-avisos"})
    assert result.success
    sent = _sent(send)
    assert sent[0] == ("text", "PR #12 mesclado em MercadoBIM360/bw-agente")
    kind, card = sent[1]
    assert kind == "card"
    wire = card.model_dump(by_alias=True, exclude_none=True)  # what Teams receives, and echoes back on click
    execute = [a for a in wire["actions"] if a.get("verb") == "bw_plano_aprovar"]
    assert execute and execute[0]["type"] == "Action.Execute"
    assert execute[0]["data"] == {"hermes_action": "bw_plano_aprovar", "repo": _REPO,
                                  "numero": _NUMERO, "planoId": _PLANO_ID}
    assert not any("BW-CARD" in str(item) for kind, item in sent if kind == "text")


async def test_update_marker_edits_the_card_the_cron_sent_in_place(bw_home):
    adapter, send = _sending_adapter()
    send.side_effect = [SimpleNamespace(id="card-1"),  # the card, then the text aviso, then the edit
                        SimpleNamespace(id="text-1"), SimpleNamespace(id="card-1")]
    assert (await adapter.send(_CHAT, f"{_AVISO}\n{_MARCADOR}", metadata={"job_id": "job-avisos"})).success
    result = await adapter.send(_CHAT, _CRON_ATUALIZACAO, metadata={"job_id": "job-avisos"})
    assert result.success
    sent = _sent(send)
    assert [kind for kind, _ in sent] == ["card", "text", "card"]
    assert send.await_args_list[0].args[1].id is None
    edicao = send.await_args_list[2].args[1]
    assert edicao.id == "card-1"  # the SDK turns a send with the id into an update of that activity
    wire = sent[2][1].model_dump(by_alias=True, exclude_none=True)
    assert "fechada" in json.dumps(wire, ensure_ascii=False)
    assert not any(a.get("verb") == "bw_plano_aprovar" for a in wire.get("actions", []))
    assert sent[1] == ("text", "PR #12 mesclado em MercadoBIM360/bw-agente")
    assert not any("BW-CARD" in item or "atualizacao" in item for kind, item in sent if kind == "text")


async def test_editar_card_uses_the_conversations_service_url_else_the_apps(bw_home):
    from microsoft_teams.cards import AdaptiveCard
    adapter, send = _sending_adapter()
    atividade = await adapter._bw_editar_card(_CHAT, "card-1", AdaptiveCard())
    assert atividade.id == "sent-1"
    assert send.await_args.args[1].id == "card-1" and send.await_args.kwargs["service_url"] is None
    adapter._conv_refs[_CHAT] = SimpleNamespace(service_url="https://smba.trafficmanager.net/amer/")
    await adapter._bw_editar_card(_CHAT, "card-1", AdaptiveCard())
    assert send.await_args.kwargs["service_url"] == "https://smba.trafficmanager.net/amer/"


def _resposta_no_grupo(reply_to_id: str):
    """An unaddressed group message (no @mention) replying to ``reply_to_id``."""
    from unittest.mock import MagicMock
    activity = MagicMock(text="ok", id=f"act-resposta-{reply_to_id}", reply_to_id=reply_to_id, entities=[], attachments=[])
    activity.from_ = MagicMock(aad_object_id=_GUID, name="Fulano")
    activity.from_.id = "29:fulano"
    activity.recipient = MagicMock()
    activity.recipient.id = "28:bot-id"
    activity.conversation = MagicMock(conversation_type="groupChat", tenant_id="t")
    activity.conversation.id = _CHAT
    activity.conversation.name = "PRs BW"
    return MagicMock(activity=activity)


async def test_an_edited_card_is_no_new_message_a_reply_to_it_still_needs_the_mention(bw_home):
    from microsoft_teams.cards import AdaptiveCard
    adapter = _teams.TeamsAdapter(PlatformConfig(enabled=True, extra={
        "client_id": "bot-id", "client_secret": "secret", "tenant_id": "tenant", "require_mention": True}))
    adapter._app = SimpleNamespace(id="bot-id", send=AsyncMock(return_value=SimpleNamespace(id="sent-1")))
    adapter.handle_message = AsyncMock()
    adapter.set_authorization_check(lambda *args, **kwargs: True)
    await adapter._bw_editar_card(_CHAT, "card-1", AdaptiveCard())
    await adapter._on_message(_resposta_no_grupo("card-1"))
    adapter.handle_message.assert_not_awaited()
    # Positive control: a reply to a message the bot did send is exempt from the mention.
    await adapter._send_card(_CHAT, AdaptiveCard())
    await adapter._on_message(_resposta_no_grupo("sent-1"))
    adapter.handle_message.assert_awaited_once()


async def test_a_failed_edit_raises_and_leaves_a_warning_without_secrets(bw_home, caplog):
    from microsoft_teams.cards import AdaptiveCard
    adapter, send = _sending_adapter()
    send.side_effect = RuntimeError(f"401 Unauthorized: Bearer eyJsegredo.do.token for {_GUID}")
    with caplog.at_level("WARNING"), pytest.raises(RuntimeError):
        await adapter._bw_editar_card(_CHAT, "card-1", AdaptiveCard())
    avisos = [r for r in caplog.records if r.levelname == "WARNING"]
    assert avisos and any("_bw_editar_card" in r.getMessage() for r in avisos)
    texto = caplog.text
    assert "eyJsegredo" not in texto and _GUID not in texto and "secret" not in texto


async def test_agent_reply_with_the_marker_never_reaches_bw_plano(bw_home):
    adapter, send = _sending_adapter()
    with patch.object(_teams, "_bw_plano", side_effect=AssertionError("loaded without job_id")):
        assert (await adapter.send(_CHAT, _CRON_TEXT)).success
    assert [kind for kind, _ in _sent(send)] == ["text"]


async def test_cron_send_without_the_marker_never_loads_bw_plano(bw_home):
    adapter, send = _sending_adapter()
    with patch.object(_teams, "_bw_plano", side_effect=AssertionError("loaded without a marker")):
        assert (await adapter.send(_CHAT, "PR #12 mesclado", metadata={"job_id": "job-avisos"})).success
    assert _sent(send) == [("text", "PR #12 mesclado")]


_SEM_BW_PLANO = pytest.mark.parametrize("modulo", [
    "", "raise RuntimeError('quebrado')\n", "async def entregar_cron(*a, **k):\n    raise RuntimeError('x')\n"],
    ids=["missing", "import-error", "entregar-raises"])
_TEXTOS = pytest.mark.parametrize("texto, esperado", [
    (_CRON_TEXT, f"PR #12 mesclado em MercadoBIM360/bw-agente\n\n{_AVISO}"),
    (_CRON_ATUALIZACAO, "PR #12 mesclado em MercadoBIM360/bw-agente\n"),
], ids=["card", "atualizacao"])


def _bw_plano_como(bw_home, modulo: str) -> None:
    """The installed bw_plano.py: "stub" keeps the contract stand-in, "" removes the file, anything else
    replaces it with that source."""
    path = bw_home / "scripts" / "bw_plano.py"
    {"stub": lambda: None, "": path.unlink}.get(modulo, lambda: path.write_text(modulo))()


@_SEM_BW_PLANO
@_TEXTOS
async def test_cron_send_without_a_working_bw_plano_goes_out_as_text(bw_home, modulo, texto, esperado):
    _bw_plano_como(bw_home, modulo)
    adapter, send = _sending_adapter()
    assert (await adapter.send(_CHAT, texto, metadata={"job_id": "job-avisos"})).success
    assert _sent(send) == [("text", esperado)]


@pytest.mark.parametrize("modulo", ["stub", "", "raise RuntimeError('quebrado')\n",
                                    "async def entregar_cron(*a, **k):\n    raise RuntimeError('x')\n"],
                         ids=["bw_plano", "missing", "import-error", "entregar-raises"])
@pytest.mark.parametrize("texto", [_ATUALIZACAO, f"{_ATUALIZACAO}\n\n{_ATUALIZACAO}"], ids=["um", "dois"])
async def test_cron_text_with_only_update_markers_sends_nothing_to_the_group(bw_home, modulo, texto):
    _bw_plano_como(bw_home, modulo)
    adapter, send = _sending_adapter()
    assert (await adapter.send(_CHAT, texto, metadata={"job_id": "job-avisos"})).success
    send.assert_not_awaited()


# ── the standalone (text-only) send ────────────────────────────────────────────────────────────

class _Resp:
    def __init__(self, payload):
        self.status, self._payload = 200, payload

    async def __aenter__(self):
        return self

    async def __aexit__(self, *exc):
        return False

    async def json(self):
        return self._payload


class _Session:
    def __init__(self):
        self.posted = []

    async def __aenter__(self):
        return self

    async def __aexit__(self, *exc):
        return False

    def post(self, url, **kwargs):
        self.posted.append(kwargs)
        return _Resp({"access_token": "tok"} if len(self.posted) == 1 else {"id": "m-1"})


@pytest.mark.parametrize("modulo", ["stub", "", "raise RuntimeError('quebrado')\n"],
                         ids=["bw_plano", "missing", "import-error"])
@pytest.mark.parametrize("texto, esperado", [(_CRON_TEXT, _AVISO), (_CRON_ATUALIZACAO, "PR #12 mesclado")],
                         ids=["card", "atualizacao"])
async def test_standalone_send_drops_the_marker(bw_home, monkeypatch, modulo, texto, esperado):
    _bw_plano_como(bw_home, modulo)
    for name, value in (("TEAMS_CLIENT_ID", "c"), ("TEAMS_CLIENT_SECRET", "s"), ("TEAMS_TENANT_ID", "t")):
        monkeypatch.setenv(name, value)
    monkeypatch.delenv("TEAMS_SERVICE_URL", raising=False)
    session = _Session()
    import sys
    monkeypatch.setitem(sys.modules, "aiohttp", SimpleNamespace(
        ClientSession=lambda **_kw: session, ClientTimeout=lambda total=None: None))
    result = await _teams._standalone_send(PlatformConfig(enabled=True, extra={}), _CHAT, texto)
    assert result["success"]
    text = session.posted[1]["json"]["text"]
    assert "PR #12 mesclado" in text and esperado in text and "BW-CARD" not in text and "atualizacao" not in text
