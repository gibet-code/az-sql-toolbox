"""Select existing Azure sign-ins without changing their default contexts."""

from __future__ import annotations

import json
import argparse
import math
import os
import shutil
import subprocess
from dataclasses import dataclass
from threading import Lock
from time import time
from typing import Any, Literal
from uuid import UUID

from azure.core.credentials import (
    AccessToken, AccessTokenInfo, SupportsTokenInfo, TokenCredential, TokenRequestOptions,
)
from azure.identity import AzureCliCredential, AzurePowerShellCredential, CredentialUnavailableError

CredentialSource = Literal["azure-cli", "azure-powershell"]
CREDENTIAL_SOURCES = ("azure-cli", "azure-powershell")
PROCESS_TIMEOUT = 30

_POWERSHELL_TENANT = """
$ErrorActionPreference = 'Stop'
Import-Module Az.Accounts -MinimumVersion 2.2.0 -ErrorAction Stop
$context = Get-AzContext -ErrorAction Stop
if ($null -eq $context -or $null -eq $context.Tenant) {
    throw 'No default Azure PowerShell context. Sign in with Connect-AzAccount.'
}
ConvertTo-Json -Compress -InputObject ([string]$context.Tenant.Id)
"""


def validate_tenant_id(value: str) -> str:
    try:
        return str(UUID(value))
    except ValueError as exc:
        raise ValueError("Tenant ID must be a UUID.") from exc


def add_auth_arguments(
    parser: argparse.ArgumentParser | argparse._ArgumentGroup,
) -> None:
    parser.add_argument(
        "--credential-source", choices=CREDENTIAL_SOURCES, default="azure-cli",
        help="Existing Azure sign-in to use (default: azure-cli); no source fallback.",
    )
    parser.add_argument(
        "--tenant-id", type=validate_tenant_id, metavar="TENANT",
        help="Tenant UUID; otherwise resolve and pin the selected source's current default tenant.",
    )


def _default_tenant(source: CredentialSource, process_timeout: int = PROCESS_TIMEOUT) -> str:
    if source == "azure-cli":
        executable = shutil.which("az")
        if executable is None:
            raise CredentialUnavailableError("Azure CLI is not installed or is not on PATH.")
        command = [executable, "account", "show", "--query", "tenantId", "--output", "json", "--only-show-errors"]
        if os.name == "nt" and executable.lower().endswith((".cmd", ".bat")):
            command = [
                os.environ.get("COMSPEC", "cmd.exe"), "/d", "/c",
                "az account show --query tenantId --output json --only-show-errors",
            ]
    else:
        executable = shutil.which("pwsh")
        if executable is None and os.name == "nt":
            executable = shutil.which("powershell")
        if executable is None:
            raise CredentialUnavailableError("PowerShell is not installed or is not on PATH.")
        command = [
            executable, "-NoProfile", "-NonInteractive", "-Command", _POWERSHELL_TENANT,
        ]
    guidance = (
        "Sign in with az login or provide --tenant-id."
        if source == "azure-cli" else
        "Ensure Connect-AzAccount has a saved context visible to a new PowerShell process, or provide --tenant-id."
    )
    try:
        completed = subprocess.run(
            command, check=True, capture_output=True, text=True,
            encoding="utf-8-sig", errors="replace",
            stdin=subprocess.DEVNULL, timeout=process_timeout,
        )
    except (OSError, subprocess.SubprocessError) as exc:
        raise CredentialUnavailableError(
            f"Cannot resolve the default tenant from {source}. {guidance}"
        ) from exc
    try:
        resolved = json.loads(completed.stdout)
        if not isinstance(resolved, str):
            raise ValueError("Default tenant is not a string.")
        return validate_tenant_id(resolved)
    except ValueError as exc:
        raise CredentialUnavailableError(
            f"No valid default tenant was returned by {source}. {guidance}"
        ) from exc


class CachedCredential:
    """Share tokens across SDK clients, isolating all supported request options."""

    def __init__(self, credential: TokenCredential) -> None:
        self._credential = credential
        self._tokens: dict[
            tuple[tuple[str, ...], str | None, str | None, bool], AccessTokenInfo
        ] = {}
        self._lock = Lock()

    def _acquire(self, scopes: tuple[str, ...], options: TokenRequestOptions) -> AccessTokenInfo:
        if isinstance(self._credential, SupportsTokenInfo):
            return self._credential.get_token_info(*scopes, options=options)
        token = self._credential.get_token(*scopes, **options)
        return AccessTokenInfo(token.token, token.expires_on)

    def get_token_info(
        self, *scopes: str, options: TokenRequestOptions | None = None,
    ) -> AccessTokenInfo:
        options = options.copy() if options is not None else {}
        key = (
            scopes, options.get("tenant_id"), options.get("claims"),
            options.get("enable_cae", False),
        )
        with self._lock:
            if set(options).difference({"tenant_id", "claims", "enable_cae"}):
                return self._acquire(scopes, options)
            token = self._tokens.get(key)
            now = time()
            if (
                token is not None and token.expires_on > now + 300
                and (token.refresh_on is None or token.refresh_on > now)
            ):
                return token
            token = self._acquire(scopes, options)
            self._tokens[key] = token
            return token

    def get_token(
        self, *scopes: str, claims: str | None = None,
        tenant_id: str | None = None, enable_cae: bool = False, **kwargs: Any,
    ) -> AccessToken:
        if kwargs:
            with self._lock:
                return self._credential.get_token(
                    *scopes, claims=claims, tenant_id=tenant_id,
                    enable_cae=enable_cae, **kwargs,
                )
        options: TokenRequestOptions = {}
        if claims is not None:
            options["claims"] = claims
        if tenant_id is not None:
            options["tenant_id"] = tenant_id
        if enable_cae:
            options["enable_cae"] = enable_cae
        token = self.get_token_info(*scopes, options=options)
        return AccessToken(token.token, token.expires_on)

    def close(self) -> None:
        with self._lock:
            self._tokens.clear()
            close = getattr(self._credential, "close", None)
            if close is not None:
                close()

    def __enter__(self) -> CachedCredential:
        return self

    def __exit__(self, *_args: Any) -> None:
        self.close()


@dataclass(frozen=True)
class AuthContext:
    credential: TokenCredential
    source: CredentialSource
    tenant_id: str

    @property
    def description(self) -> str:
        return f"source: {self.source}; tenant: {self.tenant_id}"

    def close(self) -> None:
        close = getattr(self.credential, "close", None)
        if close is not None:
            close()

    def __enter__(self) -> AuthContext:
        return self

    def __exit__(self, *_args: Any) -> None:
        self.close()


def create_auth_context(
    *,
    source: CredentialSource = "azure-cli",
    tenant_id: str | None = None,
    cache_tokens: bool = False,
    process_timeout: int = PROCESS_TIMEOUT,
) -> AuthContext:
    if source not in CREDENTIAL_SOURCES:
        raise ValueError(f"Unknown Azure credential source: {source!r}.")
    if not math.isfinite(process_timeout) or process_timeout <= 0:
        raise ValueError("Authentication process timeout must be finite and greater than zero.")
    resolved = (
        validate_tenant_id(tenant_id) if tenant_id is not None
        else _default_tenant(source, process_timeout)
    )
    credential: TokenCredential = (
        AzurePowerShellCredential(tenant_id=resolved, process_timeout=process_timeout)
        if source == "azure-powershell" else
        AzureCliCredential(tenant_id=resolved, process_timeout=process_timeout)
    )
    if cache_tokens:
        credential = CachedCredential(credential)
    return AuthContext(credential=credential, source=source, tenant_id=resolved)
