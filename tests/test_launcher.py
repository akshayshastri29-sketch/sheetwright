from sheetwright import launcher


def test_launcher_opens_desktop_app_without_arguments(monkeypatch):
    opened = []
    monkeypatch.setattr("sheetwright.app.run_app", lambda: opened.append("app") or 0)

    assert launcher.main([]) == 0
    assert opened == ["app"]


def test_launcher_delegates_arguments_to_cli(monkeypatch):
    received = []
    monkeypatch.setattr(
        "sheetwright.cli.main",
        lambda argv=None: received.append(argv) or 0,
    )

    assert launcher.main(["--version"]) == 0
    assert received == [["--version"]]


def test_launcher_without_arguments_uses_process_arguments(monkeypatch):
    opened = []
    monkeypatch.setattr("sheetwright.app.run_app", lambda: opened.append("app") or 0)
    monkeypatch.setattr(launcher.sys, "argv", ["Sheetwright.exe"])

    assert launcher.main() == 0
    assert opened == ["app"]
