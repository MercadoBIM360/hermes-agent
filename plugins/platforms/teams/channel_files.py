"""BW (MercadoBIM360/bw-agente#175, never upstream): a document sent to a Teams channel thread goes up to the
channel's files folder (SharePoint) through Microsoft Graph and reaches the thread as a file card, instead of a
``data:`` URL inside the bot message (~28 KB cap, so a .rfa never fit).

The token is the bot app's own (client credentials with TEAMS_CLIENT_ID / TEAMS_CLIENT_SECRET, scope Graph). The app
needs a Graph application permission that writes files in the team's site (Sites.ReadWrite.All or wider); no new
secret. The team of a channel comes from, in order: the map kept in ``$HERMES_HOME/teams-canais.json`` (filled by
inbound channel messages and by earlier lookups), the Bot Framework team details of the team thread an inbound
message named, and a scan of the tenant's group sites (``/sites/getAllSites`` → the drive's owner group → the
``filesFolder`` of the channel in that team). Nothing here ever logs or returns the token or the secret.
"""

from __future__ import annotations

import asyncio
import json
import logging
import re
import time
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Callable, Optional
from urllib.parse import quote

import httpx

logger = logging.getLogger(__name__)

GRAPH = "https://graph.microsoft.com/v1.0"
GRAPH_SCOPE = "https://graph.microsoft.com/.default"
FILE_CARD = "application/vnd.microsoft.teams.card.file.info"
SIMPLE_UPLOAD_MAX = 4 * 1024 * 1024  # PUT .../content takes up to 4 MB; above it, an upload session
CHUNK = 10 * 320 * 1024  # upload-session fragments must be multiples of 320 KiB
DEFAULT_FOLDER = "Agente BW"
_CHANNEL_RE = re.compile(r"^19:[A-Za-z0-9_\-.]+@thread\.(tacv2|skype)$")
_GUID_RE = re.compile(r"[0-9A-Fa-f]{8}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{12}")
_SCAN_PARALLEL = 8


class GraphError(RuntimeError):
    """A Graph call that failed; the message carries the status and the start of Graph's answer, never a token."""


def channel_of(chat_id: str) -> Optional[str]:
    """The channel id of a channel conversation or thread (``19:…@thread.tacv2[;messageid=…]``), else None:
    personal and group chats (``a:…``, ``19:…@thread.v2``) have no channel files folder."""
    base = (chat_id or "").partition(";messageid=")[0]
    return base if _CHANNEL_RE.match(base) else None


def _safe_component(name: str) -> str:
    """A file or folder name SharePoint accepts: no path separators or reserved characters, not empty."""
    cleaned = re.sub(r'[\\/:*?"<>|#%]+', "-", name or "").strip(" .")
    return cleaned or "arquivo"


@dataclass(frozen=True)
class UploadedFile:
    name: str
    web_url: str
    unique_id: str
    file_type: str
    drive_id: str
    item_id: str

    def card_content(self) -> dict:
        return {"uniqueId": self.unique_id, "fileType": self.file_type}


class ChannelFiles:
    """Upload a local file to a channel's files folder. One instance per adapter; the Graph token is cached."""

    def __init__(self, tenant_id: str, client_id: str, client_secret: str, *, state_path: Path,
                 folder: str = DEFAULT_FOLDER, transport: Optional[httpx.AsyncBaseTransport] = None,
                 team_details: Optional[Callable[[str], Any]] = None):
        self._tenant_id, self._client_id, self._client_secret = tenant_id, client_id, client_secret
        self._state_path = Path(state_path)
        self._folder = "/".join(_safe_component(p) for p in (folder or DEFAULT_FOLDER).split("/") if p.strip())
        self._transport = transport
        # async (team thread id) -> aadGroupId, the Bot Framework team details; None when not wired
        self._team_details = team_details
        self._token: Optional[tuple[str, float]] = None
        self._lock: Optional[asyncio.Lock] = None
        self._team_threads: dict[str, str] = {}  # channel -> team thread id, from inbound activities

    # -- state -------------------------------------------------------------------------------------------------
    def _load(self) -> dict:
        try:
            data = json.loads(self._state_path.read_text())
            return data if isinstance(data, dict) else {}
        except (OSError, ValueError):
            return {}

    def _save(self, channel: str, team_id: str) -> None:
        data = self._load()
        if data.get(channel) == team_id:
            return
        data[channel] = team_id
        try:
            self._state_path.parent.mkdir(parents=True, exist_ok=True)
            tmp = self._state_path.with_suffix(".tmp")
            tmp.write_text(json.dumps(data, indent=1, sort_keys=True))
            tmp.replace(self._state_path)
        except OSError as e:
            logger.warning("[teams] channel files: could not save the channel's team (%s)", e)

    def remember(self, chat_id: str, *, team_id: Optional[str] = None, team_thread: Optional[str] = None) -> None:
        """What an inbound channel message tells about its team: the AAD group id, or the team thread id."""
        channel = channel_of(chat_id)
        if not channel:
            return
        if team_id and _GUID_RE.fullmatch(team_id):
            self._save(channel, team_id)
        elif team_thread:
            self._team_threads[channel] = team_thread

    # -- HTTP ----------------------------------------------------------------------------------------------------
    def _client(self, timeout: float = 60.0) -> httpx.AsyncClient:
        return httpx.AsyncClient(timeout=timeout, transport=self._transport)

    async def _graph_token(self, client: httpx.AsyncClient) -> str:
        if self._lock is None:
            self._lock = asyncio.Lock()
        async with self._lock:
            if self._token and self._token[1] > time.monotonic() + 300:
                return self._token[0]
            resp = await client.post(
                f"https://login.microsoftonline.com/{self._tenant_id}/oauth2/v2.0/token",
                data={"grant_type": "client_credentials", "client_id": self._client_id,
                      "client_secret": self._client_secret, "scope": GRAPH_SCOPE})
            if resp.status_code >= 400:
                raise GraphError(f"token {resp.status_code}")  # the answer may echo the request: never shown
            payload = resp.json()
            self._token = (payload["access_token"], time.monotonic() + float(payload.get("expires_in", 3600) or 3600))
            return self._token[0]

    async def _graph(self, client: httpx.AsyncClient, method: str, url: str, **kw) -> httpx.Response:
        token = await self._graph_token(client)
        headers = {**kw.pop("headers", {}), "Authorization": f"Bearer {token}"}
        return await client.request(method, url if url.startswith("https://") else GRAPH + url, headers=headers, **kw)

    @staticmethod
    def _ok(resp: httpx.Response, what: str) -> dict:
        if resp.status_code >= 400:
            raise GraphError(f"{what}: {resp.status_code} {resp.text[:300]}")
        return resp.json() if resp.content else {}

    # -- the channel's folder ------------------------------------------------------------------------------------
    async def _files_folder(self, client: httpx.AsyncClient, team_id: str, channel: str) -> Optional[dict]:
        resp = await self._graph(client, "GET", f"/teams/{team_id}/channels/{quote(channel, safe='')}/filesFolder")
        if resp.status_code in (400, 403, 404):
            return None
        return self._ok(resp, "filesFolder")

    async def _scan(self, client: httpx.AsyncClient, channel: str) -> Optional[tuple[str, dict]]:
        """The team whose filesFolder answers for this channel, among the tenant's group sites."""
        groups: list[str] = []
        url: Optional[str] = "/sites/getAllSites?$select=id,webUrl&$top=200"
        sites: list[dict] = []
        while url:
            page = self._ok(await self._graph(client, "GET", url), "getAllSites")
            sites += [s for s in page.get("value", []) if "-my.sharepoint.com" not in (s.get("webUrl") or "")]
            url = page.get("@odata.nextLink")
        sem = asyncio.Semaphore(_SCAN_PARALLEL)

        async def owner(site: dict) -> Optional[str]:
            async with sem:
                resp = await self._graph(client, "GET", f"/sites/{site['id']}/drive?$select=id,owner")
            if resp.status_code >= 400:
                return None
            return ((resp.json().get("owner") or {}).get("group") or {}).get("id")

        for gid in await asyncio.gather(*(owner(s) for s in sites)):
            if gid and gid not in groups:
                groups.append(gid)
        for gid in groups:
            folder = await self._files_folder(client, gid, channel)
            if folder:
                return gid, folder
        return None

    async def folder_of(self, client: httpx.AsyncClient, channel: str) -> dict:
        """The channel's filesFolder driveItem, finding (and remembering) its team on the way."""
        team_id = self._load().get(channel)
        if team_id:
            folder = await self._files_folder(client, team_id, channel)
            if folder:
                return folder
        thread = self._team_threads.get(channel)
        if thread and self._team_details is not None:
            try:
                team_id = await self._team_details(thread)
            except Exception as e:
                logger.info("[teams] channel files: team details of %s failed (%s)", thread, e)
                team_id = None
            if team_id:
                folder = await self._files_folder(client, team_id, channel)
                if folder:
                    self._save(channel, team_id)
                    return folder
        found = await self._scan(client, channel)
        if not found:
            raise GraphError(f"no team with a files folder for channel {channel}")
        self._save(channel, found[0])
        return found[1]

    # -- upload --------------------------------------------------------------------------------------------------
    async def upload(self, chat_id: str, path: str, file_name: Optional[str] = None,
                     *, folder: Optional[str] = None) -> UploadedFile:
        """Upload ``path`` to ``<channel folder>/<folder>/<name>`` (a clash gets a new name, never overwrites)."""
        channel = channel_of(chat_id)
        if not channel:
            raise GraphError("not a channel conversation")
        src = Path(path)
        name = _safe_component(file_name or src.name)
        sub = "/".join(_safe_component(p) for p in folder.split("/") if p.strip()) if folder else self._folder
        size = src.stat().st_size
        async with self._client() as client:
            parent = await self.folder_of(client, channel)
            drive_id = parent["parentReference"]["driveId"]
            target = f"/drives/{drive_id}/items/{parent['id']}:/{quote(sub + '/' + name)}:"
            if size <= SIMPLE_UPLOAD_MAX:
                data = await asyncio.to_thread(src.read_bytes)
                item = self._ok(await self._graph(
                    client, "PUT", f"{target}/content?@microsoft.graph.conflictBehavior=rename", content=data,
                    headers={"Content-Type": "application/octet-stream"}), "upload")
            else:
                item = await self._upload_session(client, target, src, size)
        etag = item.get("eTag") or item.get("cTag") or ""
        unique = _GUID_RE.search(etag)
        return UploadedFile(
            name=item.get("name") or name, web_url=item["webUrl"], unique_id=unique.group(0) if unique else item["id"],
            file_type=Path(item.get("name") or name).suffix.lstrip(".").lower(), drive_id=drive_id, item_id=item["id"])

    async def _upload_session(self, client: httpx.AsyncClient, target: str, src: Path, size: int) -> dict:
        session = self._ok(await self._graph(
            client, "POST", f"{target}/createUploadSession",
            json={"item": {"@microsoft.graph.conflictBehavior": "rename"}}), "createUploadSession")
        upload_url = session["uploadUrl"]  # pre-authenticated: it must NOT get the bearer token
        try:
            with src.open("rb") as fh:
                start = 0
                while start < size:
                    chunk = await asyncio.to_thread(fh.read, CHUNK)
                    if not chunk:
                        raise GraphError("file shrank during upload")
                    end = start + len(chunk) - 1
                    resp = await client.put(upload_url, content=chunk, headers={
                        "Content-Length": str(len(chunk)), "Content-Range": f"bytes {start}-{end}/{size}"})
                    if resp.status_code >= 400:
                        raise GraphError(f"upload fragment: {resp.status_code} {resp.text[:300]}")
                    start = end + 1
                    if resp.status_code in (200, 201):
                        return resp.json()
            raise GraphError("upload session ended without the item")
        except BaseException:
            try:
                await client.delete(upload_url)
            except Exception:
                pass
            raise

    async def delete(self, drive_id: str, item_id: str) -> None:
        async with self._client() as client:
            resp = await self._graph(client, "DELETE", f"/drives/{drive_id}/items/{item_id}")
            if resp.status_code not in (204, 404):
                self._ok(resp, "delete")
