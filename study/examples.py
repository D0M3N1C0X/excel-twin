"""
The demo's example workbooks: the study's eleven files, downloaded at their pinned commits and recalculated by
LibreOffice, so the page can open them with saved values. Run by the Pages workflow; not committed.

    python study/examples.py site/tool/examples
"""
import sys
from pathlib import Path

from run import HERE, books, fetch

from excel_twin.recalc import recalc_many


def main(argv: list[str]) -> int:
    out = Path(argv[0]) if argv else HERE / ".cache" / "examples"
    sources = [fetch(b, HERE / ".cache", None) for b in books()]
    done = recalc_many(sources, out)
    for p in done:
        print(f"{p.name}: {p.stat().st_size:,} bytes")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
