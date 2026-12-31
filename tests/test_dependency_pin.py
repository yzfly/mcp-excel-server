"""Regression test: the server imports mcp.server.fastmcp, which exists only in mcp 1.x."""

import pathlib
import tomllib

from packaging.requirements import Requirement
from packaging.version import Version

PYPROJECT = pathlib.Path(__file__).resolve().parents[1] / "pyproject.toml"


def _mcp_requirements():
    data = tomllib.loads(PYPROJECT.read_text(encoding="utf-8"))
    reqs = [Requirement(dep) for dep in data["project"]["dependencies"]]
    return [req for req in reqs if req.name.lower() == "mcp"]


def test_mcp_dependency_rejects_mcp_2():
    reqs = _mcp_requirements()
    assert reqs, "pyproject.toml must declare an mcp dependency"
    for req in reqs:
        assert not req.specifier.contains(Version("2.0.0"), prereleases=True), (
            f"{req} allows mcp 2.x, but mcp.server.fastmcp was removed in mcp 2"
        )


def test_mcp_dependency_still_allows_mcp_1():
    reqs = _mcp_requirements()
    assert reqs, "pyproject.toml must declare an mcp dependency"
    assert any(req.specifier.contains(Version("1.6.0")) for req in reqs)
