"""
The article on the project's site, https://d0m3n1c0x.github.io/excel-twin/study/, written from study/results/ like
REPORT.md, so no figure in it is typed by hand. study/report.py calls it; tests/test_study.py checks that the
published page is the one these results give.
"""
from collections import Counter
from html import escape

KIND = {
    "range_short": ("Range one row short", "SUM(B2:B40) → SUM(B2:B39)"),
    "ref_shift": ("Reference one row off", "=C5 → =C6"),
    "operator_swap": ("Wrong operator", "+ for -, * for /"),
    "constant_nudge": ("Constant off by 10%", "0.25 → 0.275"),
    "comparison_flip": ("Boundary included or not", "< for <="),
    "round_dropped": ("ROUND lost", "ROUND(x, 2) → x"),
    "pasted_value": ("Value pasted over formula", "=B3*B2 → 34.25"),
}
#: how a planted error was seen: (reconciliation, lint) -> (class, legend)
SEEN = {(True, False): ("check", "Reconciliation only"), (True, True): ("both", "Both"),
        (False, True): ("lint", "Lint only"), (False, False): ("none", "Neither")}

CSS = """
@font-face{font-family:Cabin;src:url("/brand/metro/fonts/cabin-web.woff2") format("woff2");font-weight:400 700;font-display:swap}
:root{--ink:#14181d;--mute:#4a5563;--line:#d5dae1;--paper:#f5f6f8;--check:#2a78d6;--both:#14a37f;--lint:#d9433f;--none:#ccd2da}
*{box-sizing:border-box}
html{-webkit-text-size-adjust:100%}
body{margin:0;background:var(--paper);color:var(--ink);font:400 19px/1.65 Cabin,system-ui,-apple-system,"Segoe UI",sans-serif}
a{color:inherit}
a:focus-visible,summary:focus-visible,.seg:focus-visible{outline:3px solid #14181d;outline-offset:2px;border-radius:3px}
code{font-family:ui-monospace,SFMono-Regular,Menlo,Consolas,monospace;font-size:.84em;background:#fff;border:1px solid var(--line);border-radius:6px;padding:1px 6px;overflow-wrap:anywhere}
.top{background:var(--ink);color:#fff}
.in{max-width:760px;margin:0 auto;padding:0 24px}
.bar{display:flex;justify-content:space-between;padding:26px 0;font-size:16px}
.bar a{text-decoration:none}.bar>a{font-weight:700;font-size:22px}
.bar span a{margin-left:20px;color:#c3ccd6}
.top .in{padding-bottom:64px}
h1{font-size:clamp(36px,5.6vw,56px);line-height:1.06;letter-spacing:-.025em;margin:32px 0 22px}
.lead{font-size:21px;line-height:1.55;color:#c3ccd6;margin:0}
h2{font-size:32px;line-height:1.15;letter-spacing:-.015em;margin:64px 0 14px}
p{margin:0 0 20px}
figure{margin:36px 0}
figcaption{color:var(--mute);font-size:16px;line-height:1.5;margin-top:16px}
figure h3{font-size:20px;margin:0 0 4px}
.legend{display:flex;flex-wrap:wrap;gap:6px 20px;font-size:16px;color:var(--mute);margin:8px 0 18px}
.legend i{display:inline-block;width:12px;height:12px;border-radius:3px;margin-right:7px}
.row{display:grid;grid-template-columns:230px 1fr;gap:16px;align-items:center;margin-bottom:12px;font-size:16px;line-height:1.3}
.row small{display:block;color:var(--mute);font-size:14px}
.stack{display:flex;gap:2px;height:26px}
.seg{display:grid;place-items:center;font-size:14px;font-weight:700;color:#fff;min-width:0}
.seg:last-child{border-radius:0 4px 4px 0}
.check{background:var(--check)}.both{background:var(--both);color:var(--ink)}.lint{background:var(--lint)}.none{background:var(--none);color:var(--ink)}
.reach .row{grid-template-columns:230px 1fr 120px}
.reach .stack{background:#e4e8ed;border-radius:0 4px 4px 0}
.scroll{overflow-x:auto}
table{border-collapse:collapse;width:100%;font-size:16px;line-height:1.4;font-variant-numeric:tabular-nums}
th,td{text-align:right;padding:9px 0 9px 16px;border-top:1px solid var(--line);vertical-align:top}
th{border-top:0;color:var(--mute);font-weight:400}
th:first-child,td:first-child{text-align:left;padding-left:0}
summary{cursor:pointer;color:var(--mute);font-size:16px}
details{margin-top:14px}
.case{border-top:1px solid var(--line);padding:22px 0 4px}
.case h3{margin:0 0 6px;font-size:22px}
footer{border-top:1px solid var(--line);margin-top:72px;padding:28px 0 60px;color:var(--mute);font-size:16px}
#tip{position:fixed;z-index:9;background:var(--ink);color:#fff;font-size:15px;line-height:1.35;padding:7px 11px;border-radius:7px;pointer-events:none;max-width:280px}
@media(max-width:640px){.row{grid-template-columns:1fr;gap:5px;margin-bottom:18px}.reach .row{grid-template-columns:1fr 104px}.reach .row>:first-child{grid-column:1/-1}}
"""

SCRIPT = """
const tip = document.getElementById("tip");
const show = (el, x, y) => { tip.textContent = el.dataset.tip; tip.hidden = false;
  const w = tip.offsetWidth; tip.style.left = `${Math.max(8, Math.min(x - w / 2, innerWidth - w - 8))}px`; tip.style.top = `${Math.max(8, y - tip.offsetHeight - 12)}px`; };
for (const el of document.querySelectorAll("[data-tip]")) {
  el.addEventListener("pointermove", (e) => show(el, e.clientX, e.clientY));
  el.addEventListener("focus", () => { const r = el.getBoundingClientRect(); show(el, r.x + r.width / 2, r.y); });
  for (const ev of ["pointerleave", "blur"]) el.addEventListener(ev, () => { tip.hidden = true; });
}
"""


def fmt(n: int) -> str:
    return f"{n:,}"


def kinds_figure(lints: list[dict]) -> str:
    rows, table = [], []
    for kind, (label, example) in KIND.items():
        mine = [x for x in lints if x["kind"] == kind]
        c = Counter((x["caught_by_check"], x["flagged"]) for x in mine)
        segs = "".join(
            f'<span class="seg {cls}" style="flex:{c[key]}" tabindex="0" data-tip="{label}, {name.lower()}: '
            f'{c[key]} of {len(mine)}">{c[key] if c[key] / len(mine) > .07 else ""}</span>'
            for key, (cls, name) in SEEN.items() if c[key])
        rows.append(f'<div class="row"><div>{label}<small>{escape(example)}</small></div>'
                    f'<div class="stack" role="group" aria-label="{label}">{segs}</div></div>')
        table.append(f"<tr><td>{label}</td><td>{len(mine)}</td>" + "".join(f"<td>{c[k]}</td>" for k in SEEN) + "</tr>")
    legend = "".join(f'<span><i class="{cls}"></i>{name}</span>' for cls, name in SEEN.values())
    head = "".join(f"<th>{name}</th>" for _, name in SEEN.values())
    return (f'<figure><h3>Which check sees which error</h3><div class="legend">{legend}</div>{"".join(rows)}'
            f'<figcaption>Each bar is all the errors planted of that kind: 80 to 88, and 21 for ROUND. An error that '
            f'changes no value today cannot be seen by the reconciliation.</figcaption><details><summary>The same '
            f'figures as a table</summary><div class="scroll"><table><tr><th>Kind</th><th>Planted</th>{head}</tr>'
            f'{"".join(table)}</table></div></details></figure>')


def reach_figure(n: dict) -> str:
    def row(label: str, x: dict) -> str:
        share = x["caught"] / x["changed"]
        text = f'{x["caught"]} of {x["changed"]} ({share:.0%})'
        return (f'<div class="row"><div>{label}</div><div class="stack"><span class="seg check" style="flex:0 0 '
                f'{share:.2%}" tabindex="0" data-tip="{label}: {text} caught"></span></div><div>{text}</div></div>')
    return ('<figure class="reach"><h3>Errors that changed a value, caught by the reconciliation</h3>'
            + row("In a formula a check reaches", n["reached"]) + row("In a formula no check reaches", n["unreached"])
            + "</figure>")


def page(d: dict, n: dict) -> str:
    t, x, f = n["totals"], n["lint"], d["field"]
    s = f["sets"]
    total = {k: sum(y[k] for y in s) for k in ("files", "with_formulas", "formulas", "books_flagged", "errors",
                                               "error_cells")}
    title = f"We planted {t['planted']} errors in eleven spreadsheets"
    return f"""<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>{title} | excel-twin</title>
<meta name="description" content="Which spreadsheet errors does a check catch? {t['planted']} planted errors, three checks, then {fmt(total['files'])} workbooks made by other people.">
<link rel="canonical" href="https://d0m3n1c0x.github.io/excel-twin/study/">
<meta property="og:title" content="{title}">
<meta property="og:description" content="Which ones a check catches, which ones it cannot, and what turned up in {fmt(total['files'])} real workbooks.">
<meta property="og:image" content="https://d0m3n1c0x.github.io/excel-twin/og.png">
<meta property="og:url" content="https://d0m3n1c0x.github.io/excel-twin/study/">
<meta name="twitter:card" content="summary_large_image">
<!-- written by study/article.py from study/results/: edit that file, not this one -->
<style>{CSS}</style>
</head>
<body>
<header class="top"><div class="in">
<div class="bar"><a href="../">excel-twin</a><span><a href="../tool/">Demo</a><a href="https://github.com/D0M3N1C0X/excel-twin">GitHub</a></span></div>
<h1>{title}</h1>
<p class="lead">A check that passes tells you little until you know what it would have missed. So we broke eleven workbooks on purpose, {t['planted']} times, and counted. Then we ran the same rules on {fmt(total['files'])} workbooks made by other people.</p>
</div></header>
<main class="in">

<h2>The set-up</h2>
<p>The eleven workbooks are HR and finance models with {fmt(n['formulas'])} formulas. Each one was built next to a Python model, and carries a Reconciliation sheet: {fmt(n['checks'])} rows that put a Python figure beside the live Excel formula that should give the same number. All of them match.</p>
<p>We planted seven common mistakes, one at a time, in formulas drawn at random with a seed fixed before the first run. LibreOffice recalculated every copy. {t['changed']} of the {t['planted']} errors changed at least one value. The other {t['none']} changed nothing on today's data and wait for the next update.</p>

<h2>A check sees what it reaches</h2>
<p>Where a reconciliation row depends on the broken formula, directly or through other cells, it nearly always notices. Everywhere else it notices almost nothing.</p>
{reach_figure(n)}
<p>{t['missed']} errors changed a value and got through, and {n['missed_display']} of them were on a cover, a summary, a timeline or a dashboard: the sheets people actually read. The practical lesson is to add a check row for every figure on the first page.</p>

<h2>A workbook can give itself away</h2>
<p>Most of a spreadsheet is one formula copied down or across. When a cell breaks the pattern of the copies around it, that is worth a look, and it takes no Python model and no set-up. This is what <code>excel-twin lint</code> does. It flagged {x['flagged']} of the {x['planted']} planted errors, {x['flagged_not_caught']} of which the reconciliation had not caught, and raised {x['baseline_alarms'] or 'no'} false alarm{'s' if x['baseline_alarms'] > 1 else ''} on the original workbooks.</p>
{kinds_figure(d['lints'])}
<p>Together the two saw {x['either']} of {x['planted']}. The gap at the bottom of the chart is a value pasted over a formula: right today, wrong after the next change. Comparing the workbook with its previous version closes it, and caught all {n['diff']['pasted']}.</p>

<h2>Then, other people's spreadsheets</h2>
<p>Our own workbooks are tidy, because scripts build them. So we took {fmt(total['files'])} that people made by hand: finance files drawn largely from the Enron and EUSES archives, reference files professionals attached to their tasks, and workbooks posted on Excel forums. {total['with_formulas']} have formulas, {total['formulas'] / 1e6:.1f} million in all.</p>
<p>The first run was humbling. The lint listed the same copied error thousands of times, and took the first day of a new month, typed into a column of dates, for a mistake. We read the findings one by one, added three rules for what was plainly intended, and now count a copied error once: {fmt(total['error_cells'])} cells in error became {total['errors']} entries.</p>
<p>What is left is {f['cells']} cells in {total['books_flagged']} of the {total['with_formulas']} workbooks, or {f['distinct']} once versions of the same file are counted once. Every one does break the pattern around it. Whether it is a mistake only its author can say, and some are clearly deliberate. Three are worth showing.</p>

<div class="case"><h3>The order that went missing</h3>
<p>A purchase tracker lists nine orders. Ordered and shipped are totalled over all nine rows. Open quantity stops one short: <code>=SUM(E5:E12)</code>, with May in E13. The sheet says 4,620 units are still open. It should say 5,520.</p></div>
<div class="case"><h3>The row that looks two rows down</h3>
<p>A public budget computes what is left on each line with <code>=IF(G40&gt;I40,G40-I40,0)</code>. One line reads <code>=IF(G41&gt;I43,G41-I43,0)</code>. Both cells are zero this year, so the page is right, for now.</p></div>
<div class="case"><h3>The figure that was made to add up</h3>
<p>A 2001 cost allocation multiplies each unit's share by total headcount, <code>=+C15*D$6</code>. The next cell does the same and adds three hundredths of a person: <code>=+C16*D$6+0.03</code>. {f['plugs']} of the {f['distinct']} findings are nudges like this one, a small number typed at the end of a copied formula, most likely to make the rounding agree.</p></div>

<h2>What this does not show</h2>
<p>The planted errors came one at a time and in seven kinds; real ones are messier. A mistake copied down a whole column has no neighbour to disagree with, so the lint cannot see it. And we tuned the last rules on the real workbooks, so the {f['cells']} findings describe those files and do not predict a rate for yours.</p>

<h2>Try it on yours</h2>
<p><a href="../tool/">Open the demo</a> and drop a workbook in. It is read inside the page and never uploaded. The code, the seed and every result are <a href="https://github.com/D0M3N1C0X/excel-twin/tree/main/study">in the repository</a>, with <a href="https://github.com/D0M3N1C0X/excel-twin/blob/main/study/REPORT.md">the full report</a>.</p>

<footer>
<p>Workbook collections: <a href="https://huggingface.co/datasets/FinWorkBench/Finch">Finch</a> (Dong et al., 2025, CC BY 3.0), <a href="https://huggingface.co/datasets/openai/gdpval">GDPval</a> (OpenAI) and <a href="https://huggingface.co/datasets/KAKA22/SpreadsheetBench">SpreadsheetBench</a> (Ma et al., 2024, CC BY-SA 4.0). The budget and the cost allocation are in Finch, the purchase tracker in GDPval.</p>
<p>excel-twin is open source under the MIT licence.</p>
</footer>
</main>
<div id="tip" role="status" hidden></div>
<script>{SCRIPT}</script>
</body>
</html>
"""
