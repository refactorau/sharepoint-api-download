from __future__ import annotations

import os
from pathlib import Path
from typing import Optional, List

import typer
from rich import print
from dotenv import load_dotenv

from .auth import AuthConfig, TokenProvider
from .graph import GraphClient
from .downloader import SharePointDownloader
from .static_generator import SharePointStaticGenerator
from .utils import normalize_site_url


def main(
    site_url: str = typer.Option(..., "--site-url", help="Full SharePoint site URL"),
    output: Path = typer.Option(Path("./downloads"), "--output", help="Directory to store files"),
    library: Optional[List[str]] = typer.Option(None, "--library", help="Filter libraries by name; repeatable"),
    auth: str = typer.Option("device", "--auth", help="Auth flow: device | application"),
    tenant_id: Optional[str] = typer.Option(None, "--tenant-id", help="Tenant ID (GUID)"),
    client_id: Optional[str] = typer.Option(None, "--client-id", help="Client ID"),
    client_secret: Optional[str] = typer.Option(None, "--client-secret", help="Client secret (application flow)"),
    concurrency: int = typer.Option(4, "--concurrency", help="Parallel downloads"),
    skip_existing: bool = typer.Option(True, "--skip-existing", help="Skip files that match size"),
    generate_static: bool = typer.Option(False, "--generate-static", help="Generate standalone HTML site"),
):
    """Download an entire SharePoint site via Microsoft Graph."""
    load_dotenv()

    tenant = tenant_id or os.environ.get("TENANT_ID")
    client = client_id or os.environ.get("CLIENT_ID")
    secret = client_secret or os.environ.get("CLIENT_SECRET")

    if not tenant or not client:
        raise typer.BadParameter("TENANT_ID and CLIENT_ID must be provided via args or env")

    site = normalize_site_url(site_url or os.environ.get("SITE_URL", ""))
    if not site:
        raise typer.BadParameter("--site-url is required")

    config = AuthConfig(
        tenant_id=tenant,
        client_id=client,
        client_secret=secret,
        flow=auth,
    )
    token = TokenProvider(config).acquire_token()
    access_token = token["access_token"]

    graph = GraphClient(access_token=access_token)
    downloader = SharePointDownloader(graph=graph, output_dir=output, concurrency=concurrency, skip_existing=skip_existing)

    print(f"[bold green]Resolving and downloading site:[/bold green] {site}")
    import anyio

    anyio.run(downloader.download_site, site, library)
    
    if generate_static:
        print(f"[bold green]Generating static site...[/bold green]")
        static_output = output / "static_site"
        generator = SharePointStaticGenerator(output, static_output)
        generator.generate_static_site()


if __name__ == "__main__":
    typer.run(main)


