from question_bank.paths import AppPaths


def test_app_paths_create_expected_directories(tmp_path):
    paths = AppPaths.create(tmp_path)
    assert paths.database == tmp_path / "question_bank.sqlite3"
    assert paths.originals.is_dir()
    assert paths.derived.is_dir()
    assert paths.exports.is_dir()
