from __future__ import annotations

import time
from dataclasses import dataclass
from typing import Any, Dict, Optional

import msal


GRAPH_SCOPE_DELEGATED = [
    "https://graph.microsoft.com/.default",  # used by app flow
]

GRAPH_SCOPES_DEVICE = [
    "Files.Read.All",
    "Sites.Read.All",
]


@dataclass
class AuthConfig:
    tenant_id: str
    client_id: str
    client_secret: Optional[str] = None
    flow: str = "device"  # "device" or "application"


class TokenProvider:
    def __init__(self, config: AuthConfig) -> None:
        self.config = config
        self._app = None
        self._token_cache = msal.SerializableTokenCache()

    def _create_app(self) -> msal.ClientApplication:
        authority = f"https://login.microsoftonline.com/{self.config.tenant_id}"
        if self.config.flow == "application":
            assert self.config.client_secret, "CLIENT_SECRET required for application flow"
            self._app = msal.ConfidentialClientApplication(
                client_id=self.config.client_id,
                client_credential=self.config.client_secret,
                authority=authority,
                token_cache=self._token_cache,
            )
        else:
            self._app = msal.PublicClientApplication(
                client_id=self.config.client_id,
                authority=authority,
                token_cache=self._token_cache,
            )
        return self._app

    def acquire_token(self) -> Dict[str, Any]:
        app = self._app or self._create_app()
        if self.config.flow == "application":
            result = app.acquire_token_for_client(scopes=GRAPH_SCOPE_DELEGATED)
            if "access_token" not in result:
                raise RuntimeError(f"Failed to acquire app token: {result}")
            return result
        # device code flow
        # try silent first
        accounts = app.get_accounts()
        if accounts:
            result = app.acquire_token_silent(GRAPH_SCOPES_DEVICE, account=accounts[0])
            if result and "access_token" in result:
                return result
        flow = app.initiate_device_flow(scopes=GRAPH_SCOPES_DEVICE)
        if "user_code" not in flow:
            raise RuntimeError(f"Failed to start device flow: {flow}")
        print(flow["message"])  # prompts user
        while True:
            result = app.acquire_token_by_device_flow(flow)
            # msal blocks until completion, but keep the loop for clarity
            if result and "access_token" in result:
                return result
            time.sleep(1)


