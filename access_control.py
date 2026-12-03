"""Windows network access policy for the desktop client."""

from __future__ import annotations

import ipaddress
import json
import os
import subprocess
from collections.abc import Iterable

POLICY_REGISTRY_KEY = r"SOFTWARE\Kverneland\AutoYouTubeUploader"
POLICY_REGISTRY_VALUE = "AllowedIPv4"
_POWERSHELL_IP_COMMAND = (
    "$ErrorActionPreference = 'Stop'; "
    "$addresses = @(Get-NetIPAddress -AddressFamily IPv4 -ErrorAction Stop | "
    "Select-Object -ExpandProperty IPAddress); "
    "ConvertTo-Json -InputObject $addresses -Compress"
)


class AccessPolicyError(RuntimeError):
    """Raised when the device does not satisfy its locally provisioned policy."""


def _validated_ipv4(
    values: Iterable[object],
    *,
    allow_empty: bool = False,
) -> frozenset[str]:
    addresses: set[str] = set()
    try:
        for value in values:
            if not isinstance(value, str):
                raise ValueError
            address = ipaddress.ip_address(value.strip())
            if address.version != 4:
                raise ValueError
            addresses.add(str(address))
    except (TypeError, ValueError) as exc:
        raise AccessPolicyError(
            "The local access policy is invalid. Contact your administrator."
        ) from exc
    if not addresses and not allow_empty:
        raise AccessPolicyError(
            "The local access policy is missing or empty. Contact your administrator."
        )
    return frozenset(addresses)


def _read_allowed_ipv4_addresses() -> frozenset[str]:
    if os.name != "nt":
        raise AccessPolicyError(
            "The network access policy is available only in the Windows client."
        )
    try:
        import winreg

        access = winreg.KEY_READ | getattr(winreg, "KEY_WOW64_64KEY", 0)
        with winreg.OpenKey(
            winreg.HKEY_LOCAL_MACHINE,
            POLICY_REGISTRY_KEY,
            0,
            access,
        ) as key:
            values, value_type = winreg.QueryValueEx(key, POLICY_REGISTRY_VALUE)
    except (OSError, ImportError) as exc:
        raise AccessPolicyError(
            "The local access policy is missing or unreadable. Contact your administrator."
        ) from exc
    if value_type != winreg.REG_MULTI_SZ or not isinstance(values, list):
        raise AccessPolicyError(
            "The local access policy is invalid. Contact your administrator."
        )
    return _validated_ipv4(values)


def _read_local_ipv4_addresses() -> frozenset[str]:
    if os.name != "nt":
        raise AccessPolicyError(
            "The network access policy is available only in the Windows client."
        )
    try:
        result = subprocess.run(
            [
                "powershell.exe",
                "-NoProfile",
                "-NonInteractive",
                "-Command",
                _POWERSHELL_IP_COMMAND,
            ],
            check=True,
            capture_output=True,
            text=True,
            timeout=15,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        )
        values = json.loads(result.stdout)
    except (OSError, subprocess.SubprocessError, json.JSONDecodeError) as exc:
        raise AccessPolicyError(
            "Could not verify this device's network access. Contact your administrator."
        ) from exc
    if isinstance(values, str):
        values = [values]
    if not isinstance(values, list):
        raise AccessPolicyError(
            "Could not verify this device's network access. Contact your administrator."
        )
    return _validated_ipv4(values) if values else frozenset()


def verify_access(
    allowed_addresses: Iterable[object] | None = None,
    local_addresses: Iterable[object] | None = None,
) -> None:
    """Require an exact local IPv4 address match without disclosing address values."""
    allowed = (
        _validated_ipv4(allowed_addresses)
        if allowed_addresses is not None
        else _read_allowed_ipv4_addresses()
    )
    local = (
        _validated_ipv4(local_addresses, allow_empty=True)
        if local_addresses is not None
        else _read_local_ipv4_addresses()
    )
    if not allowed.intersection(local):
        raise AccessPolicyError(
            "This device is not connected to an authorized network. "
            "Connect to the approved VPN or contact your administrator."
        )
