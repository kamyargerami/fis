"""Create the persistent workspace on a fresh installation, preserving user data."""
import json
import logging

from . import config

log = logging.getLogger(__name__)


def initialize():
    for path in (config.WORK_DIR, config.OUTPUT_DIR, config.DATA_DIR / "cache"):
        path.mkdir(parents=True, exist_ok=True)
    symbols = config.WORK_DIR / "symbols.json"
    try:
        with symbols.open("x", encoding="utf-8") as stream:
            json.dump([], stream)
        log.info("created empty symbols.json; new reports and backfill will populate it")
    except FileExistsError:
        pass
    values = json.loads(symbols.read_text(encoding="utf-8"))
    if not isinstance(values, list) or any(
        not isinstance(s, str) or not s.strip() or "/" in s or "\\" in s or s in (".", "..")
        for s in values
    ):
        raise ValueError("symbols.json must be a JSON array of non-empty symbol names")


if __name__ == "__main__":
    initialize()
