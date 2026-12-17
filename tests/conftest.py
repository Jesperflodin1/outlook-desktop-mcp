import pytest


@pytest.fixture(autouse=True)
def no_outlook_database(monkeypatch):
    """Tests never read the real Outlook database of the machine they run on;
    the database tests point OUTLOOK_MCP_DB at a fixture file."""
    monkeypatch.setenv("OUTLOOK_MCP_DB", "off")
