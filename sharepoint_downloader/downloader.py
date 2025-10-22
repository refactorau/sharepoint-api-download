from __future__ import annotations

import asyncio
from pathlib import Path
from typing import Iterable, List, Optional

import anyio
from anyio import Semaphore

from .graph import GraphClient
from .utils import ensure_directory


class SharePointDownloader:
    def __init__(self, graph: GraphClient, output_dir: Path, concurrency: int = 4, skip_existing: bool = True) -> None:
        self.graph = graph
        self.output_dir = output_dir
        self.concurrency = max(1, concurrency)
        self.skip_existing = skip_existing

    async def download_site(self, site_url: str, library_filters: Optional[List[str]] = None) -> None:
        site_id = await self.graph.resolve_site_id(site_url)
        drives = await self.graph.list_drives(site_id)

        # Augment with special libraries not always returned in /drives
        special_libraries = ["Site Pages", "Site Assets", "Style Library", "Master Page Gallery"]
        for lib_name in special_libraries:
            lib_drive = await self.graph.get_list_drive_by_name(site_id, lib_name)
            if lib_drive:
                drives.append(lib_drive)

        if library_filters:
            filter_lower = {name.lower() for name in library_filters}
            drives = [d for d in drives if d.get("name", "").lower() in filter_lower]
        async with anyio.create_task_group() as tg:
            for drive in drives:
                tg.start_soon(self._download_drive, drive)

    async def _download_drive(self, drive: dict) -> None:
        drive_id = drive["id"]
        drive_name = drive.get("name", drive_id)
        root = await self.graph.get_root_item(drive_id)
        await self._walk_and_download(drive_id, root, base_path=Path(drive_name))

    async def _walk_and_download(self, drive_id: str, item: dict, base_path: Path) -> None:
        # item can be folder or file
        if "folder" in item:
            path = self.output_dir / base_path / item.get("name", "")
            ensure_directory(path)
            children = await self.graph.list_children(drive_id, item["id"])
            for child in children:
                await self._walk_and_download(drive_id, child, base_path / item.get("name", ""))
        elif "file" in item:
            await self._download_file(drive_id, item, base_path)
        else:
            # Unknown type (e.g. shortcut) → skip
            return

    async def _download_file(self, drive_id: str, item: dict, base_path: Path) -> None:
        filename = item.get("name", item["id"])  # fallback to id
        target_path = self.output_dir / base_path / filename
        ensure_directory(target_path.parent)
        if self.skip_existing and target_path.exists():
            size = item.get("size")
            if size is not None and target_path.stat().st_size == int(size):
                return
        content = await self.graph.download_file(drive_id, item["id"])
        target_path.write_bytes(content)


