from __future__ import annotations

import logging
import re
import socket
from collections.abc import Iterator
from pathlib import Path

import httpx2 as httpx
import pytest
from fastapi.testclient import TestClient

from backend.app.main import create_app
from backend.app.security.csp import CONTENT_SECURITY_POLICY
from backend.app.security.egress_guard import EGRESS_GUARD, EgressBlockedError
from backend.app.security.egress_policy import EgressPolicy, is_ip_literal, parse_egress_policy

REPO_ROOT = Path(__file__).resolve().parents[2]
# RFC 5737 TEST-NET-3: never routed, and the guard refuses before any packet is sent.
EXTERNAL_IP = "203.0.113.7"


@pytest.fixture
def guard() -> Iterator[None]:
    previous = EGRESS_GUARD.policy
    EGRESS_GUARD.apply(None)  # start every test from a known, unhooked state
    assert "connect" not in vars(socket.socket)
    yield
    EGRESS_GUARD.apply(previous)


def _enable(*allowlist: str) -> None:
    EGRESS_GUARD.apply(parse_egress_policy({"WRANGLER_EGRESS_ALLOWLIST": ",".join(allowlist)}))


# --- Policy parsing -------------------------------------------------------


def test_policy_defaults_to_enabled_with_empty_allowlist() -> None:
    policy = parse_egress_policy({})
    assert policy.enabled is True
    assert policy.allowed_hosts == frozenset()


def test_policy_exact_off_disables() -> None:
    assert parse_egress_policy({"WRANGLER_EGRESS_GUARD": "off"}).enabled is False


@pytest.mark.parametrize("value", ["OFF", "of", "false", "0", " off", "no", ""])
def test_policy_invalid_values_fail_closed_with_warning(
    value: str, caplog: pytest.LogCaptureFixture
) -> None:
    with caplog.at_level(logging.WARNING, logger="wrangler.egress"):
        policy = parse_egress_policy({"WRANGLER_EGRESS_GUARD": value})
    assert policy.enabled is True
    assert "WRANGLER_EGRESS_GUARD" in caplog.text


def test_policy_on_is_silent(caplog: pytest.LogCaptureFixture) -> None:
    with caplog.at_level(logging.WARNING, logger="wrangler.egress"):
        assert parse_egress_policy({"WRANGLER_EGRESS_GUARD": "on"}).enabled is True
    assert caplog.text == ""


def test_policy_allowlist_normalizes_and_rejects_wildcards(
    caplog: pytest.LogCaptureFixture,
) -> None:
    with caplog.at_level(logging.WARNING, logger="wrangler.egress"):
        policy = parse_egress_policy(
            {"WRANGLER_EGRESS_ALLOWLIST": " API.Example.com. , 10.0.0.5,,*.evil.com, [2001:DB8::1]"}
        )
    assert policy.allowed_hosts == frozenset({"api.example.com", "10.0.0.5", "2001:db8::1"})
    assert "*.evil.com" in caplog.text


def test_policy_permits_loopback_and_listed_hosts_only() -> None:
    policy = EgressPolicy(enabled=True, allowed_hosts=frozenset({"api.example.com", "10.0.0.5"}))
    for host in ("127.0.0.1", "127.0.0.11", "::1", "localhost", "::ffff:127.0.0.1", "api.example.com", "10.0.0.5"):
        assert policy.permits(host), host
    for host in (EXTERNAL_IP, "8.8.8.8", "host.docker.internal", "example.com", "10.0.0.6"):
        assert not policy.permits(host), host


# --- Socket hooks ---------------------------------------------------------


def test_blocked_error_is_connection_refused() -> None:
    assert issubclass(EgressBlockedError, ConnectionRefusedError)


def test_connect_to_external_ip_is_blocked_and_logged(
    guard: None, caplog: pytest.LogCaptureFixture
) -> None:
    _enable()
    with caplog.at_level(logging.WARNING, logger="wrangler.egress"):
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as sock:
            with pytest.raises(EgressBlockedError):
                sock.connect((EXTERNAL_IP, 443))
    assert EXTERNAL_IP in caplog.text and ":443" in caplog.text


def test_connect_ex_and_sendto_are_blocked(guard: None) -> None:
    _enable()
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as sock:
        with pytest.raises(EgressBlockedError):
            sock.connect_ex((EXTERNAL_IP, 80))
    with socket.socket(socket.AF_INET, socket.SOCK_DGRAM) as sock:
        with pytest.raises(EgressBlockedError):
            sock.sendto(b"x", (EXTERNAL_IP, 53))
        with pytest.raises(EgressBlockedError):
            sock.sendto(b"x", 0, (EXTERNAL_IP, 53))


def test_name_resolution_of_unlisted_host_is_blocked(guard: None) -> None:
    _enable()
    with pytest.raises(EgressBlockedError):
        socket.getaddrinfo("example.com", 443)
    with pytest.raises(EgressBlockedError):
        socket.gethostbyname("example.com")
    with pytest.raises(EgressBlockedError):
        socket.create_connection(("example.com", 443), timeout=1)


def test_loopback_connections_are_allowed(guard: None) -> None:
    _enable()
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as server:
        server.bind(("127.0.0.1", 0))
        server.listen(1)
        port = server.getsockname()[1]
        with socket.create_connection(("localhost", port), timeout=2):
            pass
        with socket.create_connection(("127.0.0.1", port), timeout=2):
            pass


def _caused_by_guard(exc: BaseException) -> bool:
    seen: BaseException | None = exc
    while seen is not None:
        if isinstance(seen, EgressBlockedError):
            return True
        seen = seen.__cause__ or seen.__context__
    return False


@pytest.mark.parametrize("url", [f"http://{EXTERNAL_IP}/", "http://example.com/"])
def test_http_libraries_are_covered(guard: None, url: str) -> None:
    _enable()
    with pytest.raises(httpx.ConnectError) as exc_info:
        httpx.get(url, timeout=2)
    assert _caused_by_guard(exc_info.value)


def test_allowlisted_hostname_resolves_and_its_addresses_become_reachable(
    guard: None, monkeypatch: pytest.MonkeyPatch
) -> None:
    fake = [(socket.AF_INET, socket.SOCK_STREAM, 6, "", (EXTERNAL_IP, 443))]
    _enable("api.example.com")
    monkeypatch.setattr(EGRESS_GUARD, "_resolve", lambda *args, **kwargs: fake)
    assert not EGRESS_GUARD.permits(EXTERNAL_IP)
    assert socket.getaddrinfo("API.example.com", 443) == fake
    assert EGRESS_GUARD.permits(EXTERNAL_IP)


def test_disabled_policy_removes_hooks(guard: None) -> None:
    _enable()
    assert "connect" in vars(socket.socket)
    EGRESS_GUARD.apply(parse_egress_policy({"WRANGLER_EGRESS_GUARD": "off"}))
    assert "connect" not in vars(socket.socket)
    assert socket.getaddrinfo is EGRESS_GUARD._resolve


def test_apply_is_idempotent(guard: None) -> None:
    _enable()
    hooked = socket.socket.connect
    _enable("api.example.com")
    assert socket.socket.connect is hooked


@pytest.mark.parametrize(
    "host",
    [
        "127.0.0.1%.exfil.attacker.example",  # not an IP to C: resolved as a name
        "[127.0.0.1]",
        "localhost.",
        " 127.0.0.1",
        "<broadcast>",
        "",
        "::1%.x.attacker.example",  # DNS-looking IPv6 zone id
        "::1%",
        "127.0.0.1%eth0",  # zone ids are IPv6-only
    ],
)
def test_lookalike_loopback_hosts_are_refused(guard: None, host: str) -> None:
    _enable()
    with socket.socket() as sock, pytest.raises(EgressBlockedError):
        sock.connect((host, 80))
    if host:
        with pytest.raises(EgressBlockedError):
            socket.getaddrinfo(host, 80)


@pytest.mark.parametrize("host", ["fe80::1%eth0", "::1%lo0", "::1%1"])
def test_genuine_ipv6_zone_ids_still_parse(host: str) -> None:
    assert is_ip_literal(host)


def test_lookalike_of_allowlisted_ip_is_refused(guard: None) -> None:
    _enable("10.0.0.5")
    assert EGRESS_GUARD.permits("10.0.0.5")
    assert not EGRESS_GUARD.permits("10.0.0.5%.attacker.example")


@pytest.mark.parametrize(
    "host", [bytearray(EXTERNAL_IP.encode()), memoryview(EXTERNAL_IP.encode()), 12345]
)
def test_non_str_hosts_fail_closed(guard: None, host: object) -> None:
    _enable()
    with socket.socket() as sock, pytest.raises(EgressBlockedError):
        sock.connect((host, 443))


def test_bytearray_loopback_still_allowed(guard: None) -> None:
    _enable()
    with socket.socket() as server:
        server.bind(("127.0.0.1", 0))
        server.listen(1)
        with socket.socket() as client:
            client.connect((bytearray(b"127.0.0.1"), server.getsockname()[1]))


def test_raw_and_non_inet_sockets_cannot_be_created(guard: None) -> None:
    _enable()
    # The OS may refuse first (PermissionError without CAP_NET_RAW); either way no socket exists.
    with pytest.raises(OSError):
        socket.socket(socket.AF_INET, socket.SOCK_RAW, socket.IPPROTO_ICMP)
    with pytest.raises(EgressBlockedError):
        EGRESS_GUARD.check_socket(socket.AF_INET, socket.SOCK_RAW)
    with pytest.raises(EgressBlockedError):
        EGRESS_GUARD.check_socket(getattr(socket, "AF_PACKET", 17), socket.SOCK_DGRAM)
    if hasattr(socket, "SOCK_PACKET"):  # Linux-only legacy packet-socket type
        with pytest.raises(EgressBlockedError):
            EGRESS_GUARD.check_socket(socket.AF_INET, socket.SOCK_PACKET)  # type: ignore[attr-defined]
    # End-to-end through the __init__ hook: a family the OS allows unprivileged
    # (AF_ROUTE on macOS/BSD, the AF_NETLINK alias on Linux) must still be refused.
    route_family = getattr(socket, "AF_ROUTE", None) or getattr(socket, "AF_NETLINK", None)
    if route_family is not None:
        with pytest.raises(EgressBlockedError):
            socket.socket(route_family, socket.SOCK_RAW)
    left, right = socket.socketpair()  # AF_UNIX stays permitted
    left.close()
    right.close()


def test_unknown_family_addresses_fail_closed(guard: None) -> None:
    _enable()
    with pytest.raises(EgressBlockedError):
        EGRESS_GUARD.check_address(-1, ("anything", 0))


def test_reverse_and_fqdn_lookups_are_guarded(
    guard: None, caplog: pytest.LogCaptureFixture
) -> None:
    _enable()
    with caplog.at_level(logging.WARNING, logger="wrangler.egress"):
        # getfqdn swallows OSError and echoes the name back; the block shows in the log.
        assert socket.getfqdn("secret.attacker.example") == "secret.attacker.example"
    assert "secret.attacker.example" in caplog.text
    with pytest.raises(EgressBlockedError):
        socket.gethostbyaddr("secret.attacker.example")
    with pytest.raises(EgressBlockedError):
        socket.gethostbyaddr(EXTERNAL_IP)
    with pytest.raises(EgressBlockedError):
        socket.getnameinfo((EXTERNAL_IP, 80), 0)
    with pytest.raises(EgressBlockedError):
        socket.getnameinfo(("secret.attacker.example", 80), socket.NI_NUMERICSERV)
    assert socket.getnameinfo((EXTERNAL_IP, 80), socket.NI_NUMERICHOST | socket.NI_NUMERICSERV) == (
        EXTERNAL_IP,
        "80",
    )


# --- App wiring -----------------------------------------------------------


def test_create_app_installs_guard_from_env_and_logs_state(
    guard: None, tmp_path: Path, monkeypatch: pytest.MonkeyPatch, caplog: pytest.LogCaptureFixture
) -> None:
    monkeypatch.setenv("WRANGLER_EGRESS_GUARD", "on")
    monkeypatch.setenv("WRANGLER_EGRESS_ALLOWLIST", "api.example.com")
    with caplog.at_level(logging.INFO, logger="wrangler.egress"):
        create_app(db_path=str(tmp_path / "w.db"), upload_dir=str(tmp_path / "u"), static_dir="")
    assert EGRESS_GUARD.policy is not None and EGRESS_GUARD.policy.enabled
    assert "api.example.com" in caplog.text
    with socket.socket() as sock, pytest.raises(EgressBlockedError):
        sock.connect((EXTERNAL_IP, 443))


def test_responses_carry_fixed_self_only_csp(
    guard: None, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.setenv("WRANGLER_EGRESS_GUARD", "off")
    monkeypatch.setenv("WRANGLER_EGRESS_ALLOWLIST", "api.example.com")
    client = TestClient(
        create_app(db_path=str(tmp_path / "w.db"), upload_dir=str(tmp_path / "u"), static_dir="")
    )
    csp = client.get("/api/health").headers["content-security-policy"]
    assert csp == CONTENT_SECURITY_POLICY
    assert "api.example.com" not in csp
    assert "http" not in csp and "*" not in csp
    assert "default-src 'self'" in csp and "connect-src 'self'" in csp


# --- Deployment config ----------------------------------------------------


def test_frontend_index_loads_no_external_resources() -> None:
    html = (REPO_ROOT / "frontend" / "index.html").read_text(encoding="utf-8")
    assert not re.search(r"(?:https?:)?//[A-Za-z0-9]", html)


def test_compose_publishes_port_on_loopback_by_default() -> None:
    compose = (REPO_ROOT / "docker-compose.yml").read_text(encoding="utf-8")
    port_lines = re.findall(r'^\s*-\s*"([^"]*:8000)"\s*$', compose, flags=re.MULTILINE)
    assert port_lines == ["${WRANGLER_BIND_ADDR:-127.0.0.1}:8000:8000"]
    assert "WRANGLER_EGRESS_GUARD=${WRANGLER_EGRESS_GUARD:-on}" in compose
    assert re.search(r"cap_drop:\s*\n\s*-\s*ALL", compose)
    assert "no-new-privileges:true" in compose


def test_container_runs_plain_asyncio_loop() -> None:
    dockerfile = (REPO_ROOT / "Dockerfile").read_text(encoding="utf-8")
    assert '"--loop", "asyncio"' in dockerfile
