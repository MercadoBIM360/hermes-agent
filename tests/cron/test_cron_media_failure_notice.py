"""Cron live lane: an attachment that did not arrive gets the same chat notice as a gateway reply.

The MEDIA tag is stripped from the cron text, so a refused or missing image left the chat with text
announcing an image that never came; only the run status knew. The gateway's own reply path sends
"Couldn't deliver the attachment" (``_notify_media_delivery_failure``); cron now does the same.
"""

import asyncio
import threading
from types import SimpleNamespace

import pytest

from cron.scheduler_delivery_media import _notify_media_failures, _send_media_via_adapter


class _Adapter:
    platform = None

    def __init__(self, ok=True, notice_sent=False):
        self.ok, self.notice_sent = ok, notice_sent
        self.images, self.notices = [], []

    async def send_image_file(self, chat_id, image_path, metadata=None, **kw):
        self.images.append((chat_id, image_path))
        raw = {"failure_notice_sent": True} if self.notice_sent else None
        return SimpleNamespace(success=self.ok, error=None if self.ok else "upload rejected", raw_response=raw)

    async def _notify_media_delivery_failure(self, chat_id, media_path, *, is_voice=False, metadata=None):
        self.notices.append((chat_id, media_path, metadata))


@pytest.fixture()
def loop():
    lp = asyncio.new_event_loop()
    t = threading.Thread(target=lp.run_forever, daemon=True)
    t.start()
    yield lp
    lp.call_soon_threadsafe(lp.stop)
    t.join(timeout=5)
    lp.close()


@pytest.fixture()
def png(tmp_path):
    p = tmp_path / "render-iso.png"
    p.write_bytes(b"\x89PNG\r\n\x1a\n")
    return str(p)


def test_failed_image_gets_chat_notice(loop, png):
    a = _Adapter(ok=False)
    errors = _send_media_via_adapter(a, "C1;messageid=9", [(png, False)], {"m": 1}, loop, {"id": "j"})
    assert errors and any("upload rejected" in e for e in errors)
    assert a.notices == [("C1;messageid=9", png, {"m": 1})]


def test_delivered_image_has_no_notice(loop, png):
    a = _Adapter(ok=True)
    assert _send_media_via_adapter(a, "C1", [(png, False)], None, loop, {"id": "j"}) == []
    assert a.images == [("C1", png)] and a.notices == []


def test_adapter_own_notice_is_not_repeated(loop, png):
    a = _Adapter(ok=False, notice_sent=True)
    _send_media_via_adapter(a, "C1", [(png, False)], None, loop, {"id": "j"})
    assert a.notices == []


def test_policy_dropped_path_gets_chat_notice(loop):
    a = _Adapter()
    errors = _send_media_via_adapter(a, "C1", [("/nao/existe/render-iso.png", False)], None, loop, {"id": "j"})
    assert errors and a.images == []
    assert a.notices == [("C1", "/nao/existe/render-iso.png", None)]


def test_notify_helper_tolerates_adapter_without_notice(loop):
    errors = []
    _notify_media_failures(SimpleNamespace(), "C1", ["/x.png"], None, loop, errors)
    assert errors == []


def test_deliver_result_hands_policy_dropped_paths_to_the_live_lane(monkeypatch):
    """_deliver_result filters MEDIA paths before the live lane sees them; the drop still reaches the chat."""
    from cron import scheduler_delivery as sd
    import gateway.config

    seen = {}

    def fake_live(t, cleaned_text, media_files, *, target_errors, delivery_errors, unverified_targets,
                  dropped_media=()):
        seen.update(text=cleaned_text, media=list(media_files), dropped=list(dropped_media))
        return True

    monkeypatch.setattr(sd, "_resolve_delivery_targets", lambda job, **kw: [{"platform": "teams", "chat_id": "C1"}])
    monkeypatch.setattr(gateway.config, "load_gateway_config", lambda: SimpleNamespace())
    monkeypatch.setattr(sd, "_prepare_target_delivery",
                        lambda job, target, **kw: SimpleNamespace(live_adapter_ready=True, force_document=False))
    monkeypatch.setattr(sd, "_deliver_via_live_adapter", fake_live)
    job = {"id": "j", "name": "previa-37", "wrap_response": False}
    err = sd._deliver_result(job, "Pedido #37 terminou\nMEDIA:/nao/existe/render-iso.png", adapters={}, loop=object())
    assert seen["text"].strip() == "Pedido #37 terminou"
    assert seen["media"] == [] and seen["dropped"] == ["/nao/existe/render-iso.png"]
    assert err and "dropped by media path" in err
