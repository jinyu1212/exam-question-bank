from question_bank.app import build_application


def test_build_application_returns_window(qtbot):
    app, window = build_application([])
    qtbot.addWidget(window)
    assert app.applicationName() == "试题分类库"
    assert window.windowTitle() == "试题分类库"
