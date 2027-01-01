"""The public listing: server.json (the MCP Registry) agrees with the release it names."""

from __future__ import annotations

import base64
import json
import os
import re
import tomllib
from pathlib import Path

from m365_mcp.config import Settings

ROOT = Path(__file__).resolve().parents[2]
SERVER = json.loads((ROOT / "server.json").read_text())
PACKAGE = SERVER["packages"][0]


def test_the_listing_names_this_version_and_its_image():
    version = tomllib.loads((ROOT / "pyproject.toml").read_text())["project"]["version"]
    assert SERVER["version"] == version
    assert PACKAGE["identifier"] == f"ghcr.io/wide-moat/microsoft-365-mcp:{version}"


def test_the_image_carries_the_listed_name():
    # The registry reads this label from the pushed image and refuses a listing whose name differs.
    label = re.search(
        r'^LABEL io\.modelcontextprotocol\.server\.name="([^"]+)"$', (ROOT / "Dockerfile").read_text(), re.M
    )
    assert label and label.group(1) == SERVER["name"]


def test_the_listing_fits_the_registry_and_says_where_the_server_runs():
    assert len(SERVER["description"]) <= 100
    assert "self-hosted" in SERVER["description"].lower()
    assert "remotes" not in SERVER  # nobody hosts it for the reader


def test_the_listed_required_settings_start_the_server(monkeypatch, tmp_path):
    key = tmp_path / "key"
    key.write_text("k1:" + base64.urlsafe_b64encode(bytes(range(32))).decode().rstrip("=") + "\n")
    key.chmod(0o400)
    given = {
        "M365_KEY_FILE": str(key),  # the listed default is the path inside the container
        "M365_LINKS_BASE_URL": "https://m365-files.example.com",
        "M365_EXPECTED_CLIENT_IDS": "00000000-0000-0000-0000-000000000000",
    }
    required = [v["name"] for v in PACKAGE["environmentVariables"] if v.get("isRequired")]
    assert sorted(required) == sorted(given)
    for name in [n for n in os.environ if n.startswith("M365_")]:
        monkeypatch.delenv(name)
    for name in required:
        monkeypatch.setenv(name, given[name])
    assert Settings.from_env().links_ready


def test_every_listed_setting_is_read_by_the_server():
    source = (ROOT / "src/m365_mcp/config.py").read_text()
    names = [v["name"] for v in PACKAGE["environmentVariables"]]
    assert names
    assert [n for n in names if f'"{n}"' not in source] == []


def test_the_port_that_must_not_be_public_is_published_to_this_machine_only():
    published = [a["value"] for a in PACKAGE["runtimeArguments"] if a["name"] == "--publish"]
    assert [p for p in published if p.endswith(":8000")] == ["127.0.0.1:8000:8000"]
    assert not [p for p in published if p.endswith(":9090")]
