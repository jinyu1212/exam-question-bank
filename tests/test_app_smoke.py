from question_bank.app import build_application


def test_build_application_returns_window(qtbot, tmp_path):
    app, window = build_application([], tmp_path / "app-data")
    qtbot.addWidget(window)
    assert app.applicationName() == "试题分类库"
    assert window.windowTitle() == "试题分类库"
    assert (tmp_path / "app-data" / "question_bank.sqlite3").exists()


def test_build_application_honors_data_root_environment(qtbot, tmp_path, monkeypatch):
    data_root = tmp_path / "environment-data"
    monkeypatch.setenv("QUESTION_BANK_DATA_ROOT", str(data_root))

    _, window = build_application([])
    qtbot.addWidget(window)

    assert window.service.paths.root == data_root
    assert (data_root / "question_bank.sqlite3").exists()
