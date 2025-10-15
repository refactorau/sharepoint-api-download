from __future__ import annotations

import asyncio
from dataclasses import dataclass
from typing import AsyncIterator, Dict, List, Optional

import anyio
import httpx
from tenacity import retry, stop_after_attempt, wait_exponential, retry_if_exception_type


GRAPH_BASE = "https://graph.microsoft.com/v1.0"


class GraphError(Exception):
    pass


def _is_retryable(status: int) -> bool:
    return status in (429, 503, 504)


@dataclass
class GraphClient:
    access_token: str
    timeout_seconds: float = 60.0

    def _json_headers(self) -> Dict[str, str]:
        return {
            "Authorization": f"Bearer {self.access_token}",
            "Accept": "application/json",
        }

    def _binary_headers(self) -> Dict[str, str]:
        # Do not set Accept to application/json for file content endpoints
        return {
            "Authorization": f"Bearer {self.access_token}",
        }

    async def _json_client(self) -> httpx.AsyncClient:
        return httpx.AsyncClient(timeout=self.timeout_seconds, headers=self._json_headers(), follow_redirects=True)

    async def _binary_client(self) -> httpx.AsyncClient:
        return httpx.AsyncClient(timeout=self.timeout_seconds, headers=self._binary_headers(), follow_redirects=True)

    @retry(
        reraise=True,
        stop=stop_after_attempt(6),
        wait=wait_exponential(multiplier=1, min=1, max=20),
        retry=retry_if_exception_type(GraphError),
    )
    async def _get_json(self, url: str, params: Optional[Dict[str, str]] = None) -> Dict:
        async with await self._json_client() as client:
            resp = await client.get(url, params=params)
            if resp.status_code >= 400:
                if _is_retryable(resp.status_code):
                    raise GraphError(f"Retryable error {resp.status_code}: {resp.text}")
                raise GraphError(f"Graph error {resp.status_code}: {resp.text}")
            return resp.json()

    async def resolve_site_id(self, site_url: str) -> str:
        # Expect https://{host}/sites/{path}
        # Graph: /sites/{host}:/sites/{path}
        from urllib.parse import urlparse

        p = urlparse(site_url)
        host = p.hostname
        path = p.path
        if not host or not path.startswith("/sites/"):
            raise ValueError("Expected site URL like https://<host>/sites/<name>")
        encoded_path = path
        data = await self._get_json(f"{GRAPH_BASE}/sites/{host}:{encoded_path}")
        return data["id"]

    async def list_drives(self, site_id: str) -> List[Dict]:
        data = await self._get_json(f"{GRAPH_BASE}/sites/{site_id}/drives")
        return data.get("value", [])

    async def get_list_drive_by_name(self, site_id: str, list_name: str) -> Optional[Dict]:
        # Try to resolve a list by name (e.g., "Site Pages") and fetch its backing drive
        # /sites/{site-id}/lists/{list-name}/drive
        # The list-name must be URL-encoded as provided
        import urllib.parse

        encoded = urllib.parse.quote(list_name, safe="")
        try:
            data = await self._get_json(f"{GRAPH_BASE}/sites/{site_id}/lists/{encoded}/drive")
            return data
        except GraphError:
            return None

    async def list_children(self, drive_id: str, item_id: str) -> List[Dict]:
        data = await self._get_json(f"{GRAPH_BASE}/drives/{drive_id}/items/{item_id}/children")
        return data.get("value", [])

    async def get_root_item(self, drive_id: str) -> Dict:
        return await self._get_json(f"{GRAPH_BASE}/drives/{drive_id}/root")

    async def download_file(self, drive_id: str, item_id: str) -> bytes:
        url = f"{GRAPH_BASE}/drives/{drive_id}/items/{item_id}/content"
        async with await self._binary_client() as client:
            resp = await client.get(url)
            if resp.status_code >= 400:
                if _is_retryable(resp.status_code):
                    raise GraphError(f"Retryable error {resp.status_code}")
                raise GraphError(f"Graph error {resp.status_code}: {resp.text}")
            return resp.content


