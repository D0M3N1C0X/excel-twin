"""The study's report, the demo's data and the README say what study/results/ says (offline)."""
import io
import json
import sys
import urllib.error
from email.message import Message
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "study"))
import report  # noqa: E402
import run  # noqa: E402

D = report.load()
N = report.numbers(D)


def test_report_and_page_data_are_rebuilt_identically():
    assert (ROOT / "study" / "REPORT.md").read_text(encoding="utf-8") == report.report(D, N)
    assert json.loads((ROOT / "web" / "study.json").read_text(encoding="utf-8")) == report.page_data(D, N)
    article = (ROOT / "landing" / "study" / "index.html").read_text(encoding="utf-8")
    assert article == report.article.page(D, N)


def test_the_study_is_complete_and_its_baselines_reconcile():
    assert len(D["books"]) == 11
    assert N["checks"] == 11_020                          # the portfolio total the README states
    assert D["run"]["seed"] == 20261217
    assert {m["kind"] for m in D["mutants"]} == set(report.KINDS)
    assert N["totals"]["caught_unchanged"] == 0         # the check never fails on a copy whose values did not change


def test_readme_field_numbers_come_from_the_results():
    readme = " ".join((ROOT / "README.md").read_text(encoding="utf-8").split())
    f = D["field"]
    files, formulas, flagged = (sum(s[k] for s in f["sets"]) for k in ("files", "with_formulas", "books_flagged"))
    assert f"On {files:,} workbooks other people made, {formulas} of them with formulas, it points at {f['cells']} " \
           f"cells in {flagged} workbooks" in readme
    assert f"{f['plugs']} formulas nudged" in readme


def test_readme_numbers_come_from_the_results():
    readme = (ROOT / "README.md").read_text(encoding="utf-8")
    t, r, u = N["totals"], N["reached"], N["unreached"]
    for fragment in (f"[{t['planted']} known errors]", f"| {r['changed']} | **{r['caught']} (",
                     f"| {u['changed']} | **{u['caught']} (", f"| {t['changed']} | {t['caught']} (",
                     f"The other {t['none']} changed nothing", f"{N['missed_unreached']} of the {t['missed']} errors",
                     f"{N['missed_display']} of them on a cover", "11,020 figures"):
        assert fragment in readme, fragment
    x = N["diff"]
    assert x["pasted_flagged"] == x["pasted"] and x["rest_flagged"] == 0 and x["located"] == x["planted"]
    for fragment in (f"**all {x['pasted']} pasted values**", f"none of the {x['rest']} edited formulas",
                     f"including the {x['missed_by_check_located']} errors"):
        assert fragment in readme, fragment


def test_download_asks_again_when_the_server_is_busy(monkeypatch: pytest.MonkeyPatch) -> None:
    answers: list[object] = [urllib.error.HTTPError("u", 503, "busy", Message(), None), io.BytesIO(b"book")]

    def urlopen(url: str, timeout: int) -> io.BytesIO:
        a = answers.pop(0)
        if isinstance(a, Exception):
            raise a
        assert isinstance(a, io.BytesIO)
        return a
    monkeypatch.setattr(run.urllib.request, "urlopen", urlopen)
    monkeypatch.setattr(run.time, "sleep", lambda s: None)
    assert run.download("https://example.org/b.xlsx") == b"book"
    answers[:] = [urllib.error.HTTPError("u", 404, "gone", Message(), None)]
    with pytest.raises(urllib.error.HTTPError):
        run.download("https://example.org/b.xlsx")
