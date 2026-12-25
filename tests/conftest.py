import pytest

from officeduo.engines import ENGINES


@pytest.fixture(autouse=True)
def no_microsoft_office(request, monkeypatch):
    """No test may start Word, Excel or PowerPoint, except those that are marked for it."""
    if request.node.get_closest_marker("msoffice") is None and "msoffice" in list(ENGINES):
        engine = type(ENGINES["msoffice"])
        monkeypatch.setattr(engine, "missing", lambda self: "tests do not start it")
        monkeypatch.setattr(engine, "start", None)


@pytest.fixture(autouse=True)
def no_settings(monkeypatch, tmp_path):
    """The settings of this project and of the person who runs the tests do not count."""
    monkeypatch.chdir(tmp_path)
    for name in ("ENGINE", "AUTHOR", "TIMEOUT", "MAX_UNPACKED_MB"):
        monkeypatch.delenv(f"OFFICEDUO_{name}", raising=False)
