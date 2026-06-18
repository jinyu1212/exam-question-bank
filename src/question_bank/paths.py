from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path

from platformdirs import user_data_path


@dataclass(frozen=True)
class AppPaths:
    root: Path
    database: Path
    originals: Path
    derived: Path
    exports: Path

    @classmethod
    def create(cls, root: Path | None = None) -> "AppPaths":
        base = root or user_data_path("QuestionBankDesktop", "Codex", roaming=False)
        base.mkdir(parents=True, exist_ok=True)
        originals = base / "originals"
        derived = base / "derived"
        exports = base / "exports"
        for directory in (originals, derived, exports):
            directory.mkdir(parents=True, exist_ok=True)
        return cls(base, base / "question_bank.sqlite3", originals, derived, exports)
