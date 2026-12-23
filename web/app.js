import { createI18n } from "./design/i18n.js";
import { writeXlsx } from "./design/xlsx.js";
import { download } from "./design/table.js";
import { readBook } from "./book.js";
import { check, coverage, detectLayout, DEFAULT_LAYOUT, diffBooks, excelRound, LOST, naiveRound, split } from "./engine.js";

const dict = {
  en: {
    eyebrow: "Python model · Excel workbook · one answer",
    title: "Does your workbook agree with your model?",
    lead: "Open an Excel model that carries a Reconciliation sheet. Every figure is checked against the value Python computed, every cell is scanned for formula errors, and you see which formulas no check ever reaches.",
    privacy: "The workbook is read in this page and never uploaded. Nothing is kept after you close it except the language.",
    tabCheck: "Check a workbook", tabStudy: "What a check catches", tabRound: "Excel's rounding",
    tabCompare: "Compare two versions",
    cmpTitle: "Open the earlier and the current version",
    cmpSub: "A value pasted over its formula is right today and wrong at the next refresh, and no check run on one file can see it. Comparing two versions can: every formula that became a fixed value, was overwritten or was deleted is listed.",
    cmpOld: "Earlier version", cmpNew: "Current version", cmpExample: "Open the example: a total pasted as a value",
    cmpWaiting: "Now open the other version.", cmpLostTitle: "Formulas lost", cmpOtherTitle: "Other changes",
    cmpOtherSub: "Edited formulas, new formulas and changed inputs are listed, not judged: most are intended.",
    cmpNote: "The same comparison runs from the command line (excel-twin diff old.xlsx new.xlsx, or --git against the last commit) and as a pre-commit hook. On the 540 errors of the study it caught all 88 pasted values.",
    cmpOkTitle: "No formula lost", cmpOkSub: "Formulas edited: {c}. Added: {a}. Inputs changed: {i}.",
    cmpBadTitle: "{n} formulas lost", cmpBadTitle1: "One formula lost", cmpBadSub: "A formula became a fixed value, was typed over or was deleted: these cells will not follow the next refresh.",
    cmpSame: "The two versions hold the same formulas and values.", cmpSheets: "Sheets added: {a}. Sheets removed: {r}.",
    d_pasted: "Pasted as a value", d_overwritten: "Typed over", d_cleared: "Deleted", d_changed: "Formula edited",
    d_added: "Formula added", d_inputs: "Input changed", hCell: "Cell", hWhat: "What happened", hBefore: "Before", hAfter: "After",
    openTitle: "Open a workbook",
    openSub: "An .xlsx with a Reconciliation sheet: one row per figure, the Python value in column D, a live formula in E, a match column in G.",
    dropTitle: "Choose a workbook or drop it here", dropSub: ".xlsx saved by Excel, LibreOffice or Google Sheets",
    openExample: "Open the example", examplePick: "{repo} · {checks} checks",
    exBroken: "A small payroll with one formula typed wrong", exGood: "The same payroll, correct",
    exampleNote: "The payroll is the one “excel-twin example” writes; the others are the eleven workbooks of this portfolio. All were recalculated by LibreOffice when this page was published.",
    advanced: "The sheet has another layout", oSheet: "Sheet", oSheetHint: "Found by name when left empty", oFirst: "First row",
    oItem: "Item column", oWb: "Formula column", oMatch: "Match column", oYes: "Word for a match", oYesHint: "Read from the sheet when left empty",
    reading: "Reading {name}…", loaded: "{name}: {sheets}, {formulas}.", nSheets: "{n} sheets", nSheets1: "1 sheet", nFormulas: "{n} formulas", nFormulas1: "1 formula",
    noSheet: "No Reconciliation sheet found. Name it in “The sheet has another layout”.",
    scanTitle: "No Reconciliation sheet: {n} formulas scanned, no formula errors",
    scanTitle1: "No Reconciliation sheet: 1 formula scanned, no formula error",
    scanBadTitle: "No Reconciliation sheet: {e} of {n} formulas end in an error",
    scanSub: "Formula errors were looked for in every cell. To compare the figures with a model, add a Reconciliation sheet (below), or name it in “The sheet has another layout”.",
    kFormulas: "Formulas", kSheets: "Sheets",
    startTitle: "Add a Reconciliation sheet in five lines",
    startSub: "Without one, only formula errors can be found. With one, every figure your Python model computed is compared with the cell that should show it, inside the workbook itself.",
    startLink: "The full guide on GitHub",
    noValues: "This file has formulas but no saved results: it was written by a script and never calculated. Open and save it once in Excel or LibreOffice, or run excel-twin recalc, then open it here.",
    notXlsx: "This file could not be read: {err}.", exampleMissing: "The example could not be loaded ({err}).",
    okTitle: "All {n} checks match, and no cell holds a formula error",
    okTitle1: "The one check matches, and no cell holds a formula error",
    okSub: "Python and the workbook agree on every reconciled figure. That proves they are consistent, not that either is right.",
    badTitle: "{bad} of {n} checks do not match", badTitle1: "1 of {n} checks does not match",
    badErrTitle: "{e} cells hold a formula error", badErrTitle1: "One cell holds a formula error",
    badSub: "The workbook and the model disagree. Rows that do not match and the cells in error are listed below.",
    noRows: "The Reconciliation sheet has no labelled rows from row {row}: nothing was checked, which is not a pass.",
    kChecks: "Checks", kBad: "Do not match", kErr: "Formula errors", kReach: "Formulas reached",
    covTitle: "Which formulas the checks reach",
    covSub: "{c} of {n} formulas outside the Reconciliation sheet feed at least one checked figure.",
    covNote: "A formula is reached when at least one checked figure depends on it, directly or through other formulas. A range counts every formula inside it, so the share is an upper bound. Named ranges are followed; INDIRECT and OFFSET are not.",
    sheetOf: "{c} of {n}", sheetNone: "none of {n}",
    rowsTitle: "The reconciliation, row by row", fBad: "Not matching", fAll: "All rows", more: "Show more",
    hRow: "Row", hArea: "Area", hItem: "Item", hPython: "Python", hWorkbook: "Workbook", hMatch: "Match",
    yes: "Yes", no: "No", allMatch: "Every row matches.",
    errTitle: "Formula errors", hSheet: "Sheet", hCell: "Cell", hValue: "Value", hFormula: "Formula",
    unTitle: "Formulas no check reaches",
    unSub: "An error here changes what a reader sees and still passes the reconciliation. Add a row for the figures that matter, or accept the risk knowingly.",
    unNone: "Every formula feeds a checked figure.", download: "Download the list (Excel)",
    stTitle: "Known errors, planted on purpose",
    stSub: "A reconciliation proves that two engines agree, not that either is right. To measure what it does see, errors of seven common kinds were planted one at a time in the portfolio's eleven workbooks, each copy was recalculated by LibreOffice, and the check was run. The truth is known for every copy: whether the error changed any value at all.",
    stLoadErr: "The study's results could not be loaded ({err}).",
    sPlanted: "Errors planted", sChanged: "Changed a value", sCaught: "Of those, caught", sMissed: "Got through",
    finding: "Of the {m} errors that changed a value and got through, {u} sat in formulas no check reaches. Where a check reaches, {cc} of {cn} errors that changed a value were caught ({cs}).",
    findingNone: "No error that changed a value got through.",
    stKinds: "By kind of error", lgCaught: "changed a value, caught", lgMissed: "changed a value, missed", lgNone: "changed nothing today",
    kindLine: "{caught} of {changed} caught · {none} no effect", kindNoneOnly: "all {none} with no effect today",
    k_range_short: "Range one row short", k_ref_shift: "Reference one row off", k_operator_swap: "Wrong operator",
    k_constant_nudge: "Constant off by 10%", k_comparison_flip: "Boundary included or not", k_round_dropped: "ROUND lost",
    k_pasted_value: "Value pasted over formula",
    kh_range_short: "SUM(B2:B40) → SUM(B2:B39)", kh_ref_shift: "=C5 → =C6", kh_operator_swap: "+ ↔ −, × ↔ ÷",
    kh_constant_nudge: "0.25 → 0.275", kh_comparison_flip: "< ↔ <=", kh_round_dropped: "ROUND(x, 2) → x", kh_pasted_value: "=B3*B2 → 34.25",
    stBooks: "By workbook", hBook: "Workbook", hChecks: "Checks", hFormulas: "Formulas", hReached: "Reached",
    hPlanted: "Planted", hChanged: "Changed a value", hCaught: "Caught", hMissed: "Got through",
    stMisses: "What got through", stMissesSub: "Every planted error that changed a value and still passed, with the formula before and after.",
    missLine: "{kind} · {cells} cells changed · {reach}", reached: "reached by a check", unreached: "no check reaches it",
    stLimitsTitle: "What no reconciliation can see",
    stLimits1: "A pasted value shows the right number today and the wrong one after the next refresh: no check run today can tell. And when Python and Excel share a mistake, the same wrong input or the same misread rule, they agree with each other and the reconciliation passes. It proves consistency, not correctness: correctness needs tests against known answers, which each repository carries separately.",
    method: "Seed {seed}, fixed before the first run; up to {k} errors of each kind per workbook, on a sheet drawn at random and a formula on it; a value counts as changed beyond one part in a billion, the reconciliation's own tolerance. {lo}.",
    rTitle: "Half-cent ties: why a Python check can disagree with Excel",
    rSub: "34.245 is stored in binary as 34.24499999…, so rounding the binary number gives 34.24. Excel and LibreOffice first cut to 15 significant digits and then round half away from zero: 34.25. The formulas package rounds in binary; excel-twin replaces its ROUND with Excel's.",
    rX: "Number", rD: "Digits", rExcel: "Excel and LibreOffice", rNaive: "Rounding the binary number",
    rSame: "Both agree here.", rDiff: "They differ by {d}: on a payroll total, that is a reconciliation that fails for no visible reason.",
    rFound: "Found in a payroll model, where it moved three totals by one cent.", rBad: "Type a number.",
    footBy: "Made by Domenico Perroni with an AI coding assistant.", footRepo: "Code and method",
    footReport: "The full study", footMap: "Where it runs in the portfolio",
  },
  it: {
    eyebrow: "Modello Python · workbook Excel · una sola risposta",
    title: "Il tuo workbook è d'accordo col modello?",
    lead: "Apri un modello Excel che ha un foglio di riconciliazione. Ogni cifra viene confrontata col valore calcolato da Python, ogni cella viene controllata per errori di formula, e vedi quali formule nessun controllo raggiunge mai.",
    privacy: "Il workbook viene letto in questa pagina e non viene mai caricato. Alla chiusura non resta nulla, tranne la lingua.",
    tabCheck: "Controlla un workbook", tabStudy: "Cosa vede un controllo", tabRound: "L'arrotondamento di Excel",
    tabCompare: "Confronta due versioni",
    cmpTitle: "Apri la versione precedente e quella attuale",
    cmpSub: "Un valore incollato sopra la sua formula è giusto oggi e sbagliato al prossimo aggiornamento, e nessun controllo su un solo file lo vede. Il confronto tra due versioni sì: elenca ogni formula diventata un valore fisso, sovrascritta o cancellata.",
    cmpOld: "Versione precedente", cmpNew: "Versione attuale", cmpExample: "Apri l'esempio: un totale incollato come valore",
    cmpWaiting: "Ora apri l'altra versione.", cmpLostTitle: "Formule perse", cmpOtherTitle: "Altre modifiche",
    cmpOtherSub: "Formule modificate, formule nuove e dati di input cambiati sono elencati, non giudicati: di solito sono voluti.",
    cmpNote: "Lo stesso confronto si fa da riga di comando (excel-twin diff vecchio.xlsx nuovo.xlsx, oppure --git rispetto all'ultimo commit) e come hook di pre-commit. Sui 540 errori dello studio ha preso tutti gli 88 valori incollati.",
    cmpOkTitle: "Nessuna formula persa", cmpOkSub: "Formule modificate: {c}. Aggiunte: {a}. Input cambiati: {i}.",
    cmpBadTitle: "{n} formule perse", cmpBadTitle1: "Una formula persa", cmpBadSub: "Una formula è diventata un valore fisso, è stata sovrascritta o cancellata: queste celle non seguiranno il prossimo aggiornamento.",
    cmpSame: "Le due versioni hanno le stesse formule e gli stessi valori.", cmpSheets: "Fogli aggiunti: {a}. Fogli tolti: {r}.",
    d_pasted: "Incollata come valore", d_overwritten: "Sovrascritta", d_cleared: "Cancellata", d_changed: "Formula modificata",
    d_added: "Formula aggiunta", d_inputs: "Input cambiato", hCell: "Cella", hWhat: "Cosa è successo", hBefore: "Prima", hAfter: "Dopo",
    openTitle: "Apri un workbook",
    openSub: "Un .xlsx con un foglio di riconciliazione: una riga per cifra, il valore Python in colonna D, una formula viva in E, una colonna di confronto in G.",
    dropTitle: "Scegli un workbook o trascinalo qui", dropSub: ".xlsx salvato da Excel, LibreOffice o Google Fogli",
    openExample: "Apri l'esempio", examplePick: "{repo} · {checks} controlli",
    exBroken: "Un piccolo cedolino con una formula sbagliata", exGood: "Lo stesso cedolino, corretto",
    exampleNote: "Il cedolino è quello che scrive “excel-twin example”; gli altri sono gli undici workbook di questo portfolio. Tutti ricalcolati da LibreOffice quando la pagina è stata pubblicata.",
    advanced: "Il foglio ha un'altra struttura", oSheet: "Foglio", oSheetHint: "Se vuoto, cercato per nome", oFirst: "Prima riga",
    oItem: "Colonna della voce", oWb: "Colonna della formula", oMatch: "Colonna del confronto", oYes: "Parola per «uguale»", oYesHint: "Se vuota, letta dal foglio",
    reading: "Leggo {name}…", loaded: "{name}: {sheets}, {formulas}.", nSheets: "{n} fogli", nSheets1: "1 foglio", nFormulas: "{n} formule", nFormulas1: "1 formula",
    noSheet: "Nessun foglio di riconciliazione trovato. Indicalo in «Il foglio ha un'altra struttura».",
    scanTitle: "Nessun foglio di riconciliazione: {n} formule controllate, nessun errore di formula",
    scanTitle1: "Nessun foglio di riconciliazione: 1 formula controllata, nessun errore di formula",
    scanBadTitle: "Nessun foglio di riconciliazione: {e} formule su {n} finiscono in errore",
    scanSub: "Gli errori di formula sono stati cercati in ogni cella. Per confrontare le cifre con un modello, aggiungi un foglio di riconciliazione (qui sotto), o indicalo in «Il foglio ha un'altra struttura».",
    kFormulas: "Formule", kSheets: "Fogli",
    startTitle: "Aggiungi un foglio di riconciliazione in cinque righe",
    startSub: "Senza, si trovano solo gli errori di formula. Con il foglio, ogni cifra calcolata dal modello Python viene confrontata con la cella che dovrebbe mostrarla, dentro il workbook stesso.",
    startLink: "La guida completa su GitHub",
    noValues: "Questo file ha formule ma nessun risultato salvato: è stato scritto da uno script e mai calcolato. Aprilo e salvalo una volta in Excel o LibreOffice, oppure esegui excel-twin recalc, poi aprilo qui.",
    notXlsx: "Non riesco a leggere questo file: {err}.", exampleMissing: "Non riesco a caricare l'esempio ({err}).",
    okTitle: "Tutti i {n} controlli tornano, e nessuna cella ha un errore di formula",
    okTitle1: "L'unico controllo torna, e nessuna cella ha un errore di formula",
    okSub: "Python e il workbook concordano su ogni cifra riconciliata. Questo prova che sono coerenti, non che uno dei due sia giusto.",
    badTitle: "{bad} controlli su {n} non tornano", badTitle1: "1 controllo su {n} non torna",
    badErrTitle: "{e} celle hanno un errore di formula", badErrTitle1: "Una cella ha un errore di formula",
    badSub: "Workbook e modello non concordano. Sotto trovi le righe che non tornano e le celle in errore.",
    noRows: "Il foglio di riconciliazione non ha righe con una voce dalla riga {row}: non è stato controllato nulla, e questo non è un esito positivo.",
    kChecks: "Controlli", kBad: "Non tornano", kErr: "Errori di formula", kReach: "Formule raggiunte",
    covTitle: "Quali formule raggiungono i controlli",
    covSub: "{c} formule su {n} fuori dal foglio di riconciliazione alimentano almeno una cifra controllata.",
    covNote: "Una formula è raggiunta quando almeno una cifra controllata dipende da lei, direttamente o attraverso altre formule. Un intervallo conta tutte le formule che contiene, quindi la quota è un limite superiore. I nomi definiti vengono seguiti; INDIRETTO e SCARTO no.",
    sheetOf: "{c} su {n}", sheetNone: "nessuna su {n}",
    rowsTitle: "La riconciliazione, riga per riga", fBad: "Che non tornano", fAll: "Tutte le righe", more: "Mostra altre",
    hRow: "Riga", hArea: "Area", hItem: "Voce", hPython: "Python", hWorkbook: "Workbook", hMatch: "Uguale",
    yes: "Sì", no: "No", allMatch: "Tutte le righe tornano.",
    errTitle: "Errori di formula", hSheet: "Foglio", hCell: "Cella", hValue: "Valore", hFormula: "Formula",
    unTitle: "Formule che nessun controllo raggiunge",
    unSub: "Un errore qui cambia quello che legge chi apre il file e passa comunque la riconciliazione. Aggiungi una riga per le cifre che contano, o accetta il rischio sapendolo.",
    unNone: "Ogni formula alimenta una cifra controllata.", download: "Scarica l'elenco (Excel)",
    stTitle: "Errori noti, piantati apposta",
    stSub: "Una riconciliazione prova che due motori concordano, non che uno dei due abbia ragione. Per misurare cosa vede davvero, sono stati piantati uno alla volta errori di sette tipi comuni negli undici workbook del portfolio; ogni copia è stata ricalcolata da LibreOffice e controllata. Per ogni copia la verità è nota: se l'errore ha cambiato almeno un valore.",
    stLoadErr: "Non riesco a caricare i risultati dello studio ({err}).",
    sPlanted: "Errori piantati", sChanged: "Hanno cambiato un valore", sCaught: "Di questi, presi", sMissed: "Passati",
    finding: "Dei {m} errori che hanno cambiato un valore e sono passati, {u} stavano in formule che nessun controllo raggiunge. Dove un controllo arriva, sono stati presi {cc} errori su {cn} che cambiavano un valore ({cs}).",
    findingNone: "Nessun errore che cambiava un valore è passato.",
    stKinds: "Per tipo di errore", lgCaught: "ha cambiato un valore, preso", lgMissed: "ha cambiato un valore, passato", lgNone: "oggi non cambia nulla",
    kindLine: "{caught} presi su {changed} · {none} senza effetto", kindNoneOnly: "tutti i {none} senza effetto oggi",
    k_range_short: "Intervallo corto di una riga", k_ref_shift: "Riferimento spostato di una riga", k_operator_swap: "Operatore sbagliato",
    k_constant_nudge: "Costante sbagliata del 10%", k_comparison_flip: "Estremo incluso o escluso", k_round_dropped: "ARROTONDA perso",
    k_pasted_value: "Valore incollato sulla formula",
    kh_range_short: "SOMMA(B2:B40) → SOMMA(B2:B39)", kh_ref_shift: "=C5 → =C6", kh_operator_swap: "+ ↔ −, × ↔ ÷",
    kh_constant_nudge: "0,25 → 0,275", kh_comparison_flip: "< ↔ <=", kh_round_dropped: "ARROTONDA(x; 2) → x", kh_pasted_value: "=B3*B2 → 34,25",
    stBooks: "Per workbook", hBook: "Workbook", hChecks: "Controlli", hFormulas: "Formule", hReached: "Raggiunte",
    hPlanted: "Piantati", hChanged: "Cambiano un valore", hCaught: "Presi", hMissed: "Passati",
    stMisses: "Cosa è passato", stMissesSub: "Ogni errore piantato che ha cambiato un valore ed è passato lo stesso, con la formula prima e dopo.",
    missLine: "{kind} · {cells} celle cambiate · {reach}", reached: "raggiunta da un controllo", unreached: "nessun controllo la raggiunge",
    stLimitsTitle: "Cosa nessuna riconciliazione può vedere",
    stLimits1: "Un valore incollato mostra il numero giusto oggi e quello sbagliato al prossimo aggiornamento: nessun controllo eseguito oggi se ne accorge. E quando Python ed Excel condividono un errore, lo stesso dato sbagliato o la stessa regola letta male, concordano tra loro e la riconciliazione passa. Prova la coerenza, non la correttezza: per la correttezza servono test contro risposte note, che ogni repository ha a parte.",
    method: "Seme {seed}, fissato prima della prima esecuzione; fino a {k} errori per tipo in ogni workbook, su un foglio estratto a caso e una sua formula; un valore conta come cambiato oltre una parte su un miliardo, la tolleranza della riconciliazione stessa. {lo}.",
    rTitle: "Mezzo centesimo: perché un controllo in Python può non concordare con Excel",
    rSub: "34,245 in binario vale 34,24499999…, quindi arrotondare il numero binario dà 34,24. Excel e LibreOffice prima tagliano a 15 cifre significative e poi arrotondano la metà lontano da zero: 34,25. Il pacchetto formulas arrotonda in binario; excel-twin sostituisce il suo ARROTONDA con quello di Excel.",
    rX: "Numero", rD: "Cifre", rExcel: "Excel e LibreOffice", rNaive: "Arrotondando il numero binario",
    rSame: "Qui concordano.", rDiff: "Differiscono di {d}: su un totale paghe, è una riconciliazione che fallisce senza un motivo visibile.",
    rFound: "Trovato in un modello paghe, dove spostava tre totali di un centesimo.", rBad: "Scrivi un numero.",
    footBy: "Realizzato da Domenico Perroni con un assistente di programmazione AI.", footRepo: "Codice e metodo",
    footReport: "Lo studio completo", footMap: "Dove gira nel portfolio",
  },
};

const i18n = createI18n(dict, "en");
const t = i18n.t;
// the singular form of a count string (key + "1") when there is one and the count is 1
const tn = (key, n, vars = {}) => t(n === 1 && t(`${key}1`) !== `${key}1` ? `${key}1` : key, { n: i18n.number(n), ...vars });
// web/book.js explains in English why a file cannot be read; the Italian page says the same in Italian
const READ_ERRORS_IT = [
  [/password-protected or in the old \.xls/, "il file è protetto da password o nel vecchio formato .xls: salvalo come .xlsx senza password"],
  [/password-protected/, "i file Excel protetti da password non sono supportati"],
  [/^not a zip file|^not an Excel workbook/, "non è un workbook Excel (.xlsx)"],
  [/damaged|incomplete/, "il file è danneggiato: aprilo in Excel o LibreOffice e salvalo di nuovo come .xlsx"],
  [/ZIP64|multi-disk|unsupported compression/, "il file è salvato in un formato zip che la pagina non legge: salvalo di nuovo come .xlsx"],
];
const readError = (err) => (i18n.lang === "it" ? READ_ERRORS_IT.find(([re]) => re.test(err.message))?.[1] : null) ?? err.message;
const $ = (id) => document.getElementById(id);
const esc = (s) => String(s ?? "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
const PAGE = 15;
let study = null, book = null, result = null, showRows = PAGE, showUn = PAGE, showMiss = 12, rowFilter = "bad";

// ---- tabs --------------------------------------------------------------------------------------------
function tab(name) {
  document.querySelectorAll("#tabs button").forEach((b) => b.setAttribute("aria-pressed", String(b.dataset.tab === name)));
  for (const p of ["check", "compare", "study", "round"]) $(`p-${p}`).hidden = p !== name;
  try { history.replaceState(null, "", name === "check" ? location.pathname + location.search : `#${name}`); } catch { /* file:// */ }
}
document.querySelectorAll("#tabs button").forEach((b) => b.addEventListener("click", () => tab(b.dataset.tab)));

// ---- messages and formatting ----------------------------------------------------------------------------
function message(text, kind = "info") { const m = $("msg"); m.textContent = text; m.className = `s-msg is-shown is-${kind}`; }
function quiet() { $("msg").className = "s-msg"; }
function fmt(v) {
  if (v === null || v === undefined || v === "") return "";
  if (typeof v === "number") {
    if (Number.isInteger(v)) return i18n.number(v);
    const a = Math.abs(v);
    return i18n.number(v, a >= 1000 ? 2 : a >= 1 ? 4 : 6);
  }
  if (typeof v === "boolean") return v ? "TRUE" : "FALSE";
  return String(v);
}

// ---- the check ---------------------------------------------------------------------------------------
function layoutFor(b) {
  const sheetAsk = $("o-sheet").value.trim();
  let layout = sheetAsk ? { ...DEFAULT_LAYOUT, sheet: b.sheetNames.find((n) => n.toUpperCase() === sheetAsk.toUpperCase()) ?? sheetAsk }
    : detectLayout(b.values, b.sheetNames);
  if (!layout) return null;
  if (sheetAsk) layout = { ...(detectLayout(b.values, [layout.sheet]) ?? layout) };
  const first = Number($("o-first").value);
  if (Number.isInteger(first) && first > 0 && first !== DEFAULT_LAYOUT.firstRow) layout.firstRow = first;
  const col = (id) => $(id).value.trim().toUpperCase();
  if (/^[A-Z]{1,3}$/.test(col("o-item"))) layout.itemCol = col("o-item");
  if (/^[A-Z]{1,3}$/.test(col("o-wb"))) layout.workbookCol = col("o-wb");
  if (/^[A-Z]{1,3}$/.test(col("o-match"))) layout.matchCol = col("o-match");
  if ($("o-yes").value.trim()) layout.yes = $("o-yes").value.trim();
  return layout;
}

function run() {
  if (!book) return;
  const layout = layoutFor(book.data);
  const calculated = [...book.data.formulas.keys()].some((k) => book.data.values.has(k));
  if (book.data.formulas.size && !calculated) { $("risultati").style.display = "none"; message(t("noValues"), "error"); return; }
  if (!layout || !book.data.sheetNames.some((n) => n.toUpperCase() === layout.sheet.toUpperCase())) {
    if ($("o-sheet").value.trim()) { $("risultati").style.display = "none"; message(t("noSheet"), "error"); return; }
    // any workbook: no figures to compare, but every cell can still be scanned for formula errors
    const r = check(book.data.values, { ...DEFAULT_LAYOUT, sheet: "\u0000" });
    result = { scan: true, r };
    message(t("loaded", { name: book.name, sheets: tn("nSheets", book.data.sheetNames.length), formulas: tn("nFormulas", book.data.formulas.size) }));
    render();
    return;
  }
  const rec = layout.sheet.toUpperCase();
  const r = check(book.data.values, layout);
  const c = coverage(book.data.formulas, layout, book.data.names);
  const uncovered = [...book.data.formulas.keys()].filter((k) => !k.startsWith(`${rec}\t`) && !c.covered.has(k));
  result = { layout, r, c, uncovered };
  showRows = PAGE; showUn = PAGE;
  rowFilter = r.mismatches.length ? "bad" : "all";
  message(t("loaded", { name: book.name, sheets: tn("nSheets", book.data.sheetNames.length), formulas: tn("nFormulas", book.data.formulas.size) }));
  render();
}

function render() {
  if (!result) return;
  const { layout, r, c, uncovered, scan } = result;
  $("risultati").style.display = "block";
  const bad = r.mismatches.length, errs = r.formulaErrors.length;
  for (const id of ["cov-card", "rows-card", "un-card"]) $(id).hidden = !!scan;
  $("start-card").hidden = !scan;
  const icon = r.ok ? '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.4" aria-hidden="true"><circle cx="12" cy="12" r="10"/><path d="m7.5 12.5 3 3 6-6.5"/></svg>'
    : '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.4" aria-hidden="true"><circle cx="12" cy="12" r="10"/><path d="M12 7v6M12 16.5v.5"/></svg>';
  let title, sub;
  if (scan) {
    const n = i18n.number(book.data.formulas.size);
    title = errs ? t("scanBadTitle", { e: i18n.number(errs), n }) : tn("scanTitle", book.data.formulas.size); sub = t("scanSub");
  } else if (!r.checks) { title = t("noRows", { row: layout.firstRow }); sub = ""; }
  else if (r.ok) { title = tn("okTitle", r.checks); sub = t("okSub"); }
  else { title = bad ? t(bad === 1 ? "badTitle1" : "badTitle", { bad: i18n.number(bad), n: i18n.number(r.checks) }) : tn("badErrTitle", errs, { e: i18n.number(errs) }); sub = t("badSub"); }
  $("verdict").className = `verdict ${(scan ? !errs : r.ok) ? "is-good" : "is-bad"}`;
  $("verdict").innerHTML = `${icon}<div><strong>${esc(title)}</strong><span>${esc(sub)}</span></div>`;
  const kpi = (k, v, cls = "") => `<div class="s-kpi ${cls}"><div class="k">${esc(t(k))}</div><div class="v">${esc(v)}</div></div>`;
  const names = new Map(book.data.sheetNames.map((n) => [n.toUpperCase(), n]));
  if (scan) {
    $("kpis").innerHTML = kpi("kSheets", i18n.number(book.data.sheetNames.length)) + kpi("kFormulas", i18n.number(book.data.formulas.size))
      + kpi("kErr", i18n.number(errs), errs ? "is-bad" : "is-good");
    renderErrors(r, names);
    return;
  }
  $("kpis").innerHTML = kpi("kChecks", i18n.number(r.checks)) + kpi("kBad", i18n.number(bad), bad ? "is-bad" : "is-good")
    + kpi("kErr", i18n.number(errs), errs ? "is-bad" : "is-good") + kpi("kReach", c.formulas ? i18n.percent(c.share, 1) : "–");

  $("cov-sub").textContent = t("covSub", { c: i18n.number(c.covered.size), n: i18n.number(c.formulas) });
  $("bars").innerHTML = c.bySheet.map(([s, cv, n]) => {
    const share = n ? cv / n : 0;
    const label = cv ? t("sheetOf", { c: i18n.number(cv), n: i18n.number(n) }) : t("sheetNone", { n: i18n.number(n) });
    return `<div class="bar${cv ? "" : " is-none"}" title="${esc(names.get(s) ?? s)}: ${esc(label)} (${esc(i18n.percent(share, 0))})">
      <span class="name">${esc(names.get(s) ?? s)}</span>
      <span class="track" role="img" aria-label="${esc(i18n.percent(share, 0))}"><span class="fill" style="width:${(share * 100).toFixed(2)}%"></span></span>
      <span class="num">${esc(label)}</span></div>`;
  }).join("");

  document.querySelectorAll("#row-filter button").forEach((b) => b.setAttribute("aria-pressed", String(b.dataset.f === rowFilter)));
  const lines = rowFilter === "bad" ? r.mismatches : r.lines;
  const head = `<thead><tr><th>${t("hRow")}</th><th class="l">${t("hArea")}</th><th class="l">${t("hItem")}</th><th>${t("hPython")}</th><th>${t("hWorkbook")}</th><th class="l">${t("hMatch")}</th></tr></thead>`;
  $("rows").innerHTML = lines.length ? head + "<tbody>" + lines.slice(0, showRows).map((l) => `<tr><td>${l.row}</td><td class="l">${esc(l.area)}</td><td class="l">${esc(l.item)}</td><td>${esc(fmt(l.python))}</td><td>${esc(fmt(l.workbook))}</td><td class="l"><span class="s-pill ${l.match ? "is-ok" : "is-high"}">${t(l.match ? "yes" : "no")}</span></td></tr>`).join("") + "</tbody>"
    : `<tbody><tr><td class="l">${esc(t("allMatch"))}</td></tr></tbody>`;
  $("more-rows").hidden = lines.length <= showRows;

  renderErrors(r, names);


  $("uncovered").innerHTML = uncovered.length ? `<thead><tr><th class="l">${t("hSheet")}</th><th class="l">${t("hCell")}</th><th class="l">${t("hFormula")}</th><th>${t("hValue")}</th></tr></thead><tbody>`
    + uncovered.slice(0, showUn).map((k) => { const [s, ref] = split(k); return `<tr><td class="l">${esc(names.get(s) ?? s)}</td><td class="l">${esc(ref)}</td><td class="f">${esc(book.data.formulas.get(k))}</td><td>${esc(fmt(book.data.values.get(k)))}</td></tr>`; }).join("") + "</tbody>"
    : `<tbody><tr><td class="l">${esc(t("unNone"))}</td></tr></tbody>`;
  $("more-un").hidden = uncovered.length <= showUn;
  $("dl-un").hidden = !uncovered.length;
}

function renderErrors(r, names) {
  $("errors-card").hidden = !r.formulaErrors.length;
  $("errors").innerHTML = `<thead><tr><th class="l">${t("hSheet")}</th><th class="l">${t("hCell")}</th><th class="l">${t("hValue")}</th><th class="l">${t("hFormula")}</th></tr></thead><tbody>`
    + r.formulaErrors.slice(0, 200).map((e) => `<tr><td class="l">${esc(names.get(e.sheet) ?? e.sheet)}</td><td class="l">${esc(e.ref)}</td><td class="l">${esc(e.value)}</td><td class="f">${esc(book.data.formulas.get(`${e.sheet}\t${e.ref}`) ?? "")}</td></tr>`).join("") + "</tbody>";
}

$("row-filter").addEventListener("click", (e) => { const f = e.target.closest("button")?.dataset.f; if (f) { rowFilter = f; showRows = PAGE; render(); } });
$("more-rows").addEventListener("click", () => { showRows += PAGE * 4; render(); });
$("more-un").addEventListener("click", () => { showUn += PAGE * 4; render(); });
$("dl-un").addEventListener("click", () => {
  const names = new Map(book.data.sheetNames.map((n) => [n.toUpperCase(), n]));
  const rows = [[t("hSheet"), t("hCell"), t("hFormula"), t("hValue")],
    ...result.uncovered.map((k) => { const [s, ref] = split(k); const v = book.data.values.get(k); return [names.get(s) ?? s, ref, book.data.formulas.get(k), v ?? ""]; })];
  download(writeXlsx([{ name: t("unTitle").slice(0, 31), rows, header: true, widths: [22, 10, 90, 16] }]), `unreached_${book.name.replace(/\.xlsx$/i, "")}.xlsx`,
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
});
["o-sheet", "o-first", "o-item", "o-wb", "o-match", "o-yes"].forEach((id) => $(id).addEventListener("change", run));

async function open(name, buffer) {
  message(t("reading", { name }));
  $("risultati").style.display = "none";
  await new Promise((r) => setTimeout(r, 30));          // let the message paint before a long parse
  try { book = { name, data: await readBook(buffer) }; }
  catch (err) { book = null; message(t("notXlsx", { err: readError(err) }), "error"); return; }
  run();
}

const drop = $("drop");
$("file").addEventListener("change", async (e) => {
  const f = e.target.files[0];
  if (!f) return;
  drop.classList.add("is-done");
  drop.querySelector("span").innerHTML = `<span class="file">${esc(f.name)}</span>`;
  await open(f.name, await f.arrayBuffer());
});
["dragenter", "dragover"].forEach((ev) => drop.addEventListener(ev, (e) => { e.preventDefault(); drop.classList.add("is-over"); }));
["dragleave", "drop"].forEach((ev) => drop.addEventListener(ev, () => drop.classList.remove("is-over")));
drop.addEventListener("drop", async (e) => {
  e.preventDefault();
  const f = e.dataTransfer.files[0];
  if (!f) return;
  drop.classList.add("is-done");
  drop.querySelector("span").innerHTML = `<span class="file">${esc(f.name)}</span>`;
  await open(f.name, await f.arrayBuffer());
});

function fillExamples() {
  const sel = $("example");
  const keep = sel.value;
  sel.innerHTML = [["payroll_broken.xlsx", t("exBroken")], ["payroll.xlsx", t("exGood")]]
    .map(([f, label]) => `<option value="${f}">${esc(label)}</option>`).join("") + (study?.books ?? []).map((b) => `<option value="${esc(b.file)}">${esc(t("examplePick", { repo: b.repo, checks: i18n.number(b.checks) }))}</option>`).join("");
  if (keep) sel.value = keep;
}
$("open-example").addEventListener("click", async () => {
  const file = $("example").value;
  if (!file) return;
  message(t("reading", { name: file }));
  try {
    const res = await fetch(`examples/${encodeURIComponent(file)}`);
    if (!res.ok) throw new Error(`HTTP ${res.status}`);
    await open(file, await res.arrayBuffer());
  } catch (err) { message(t("exampleMissing", { err: err.message }), "error"); }
});

// ---- two versions -------------------------------------------------------------------------------------
const versions = { old: null, new: null };
let showOther = 25;
function cmpMessage(text, kind = "info") { const m = $("cmp-msg"); m.textContent = text; m.className = `s-msg is-shown is-${kind}`; }
async function openVersion(which, name, buffer) {
  try { versions[which] = { name, data: await readBook(buffer) }; }
  catch (err) { versions[which] = null; cmpMessage(t("notXlsx", { err: readError(err) }), "error"); return; }
  const drop = $(`drop-${which}`);
  drop.classList.add("is-done");
  drop.querySelector("span").innerHTML = `<span class="file">${esc(name)}</span>`;
  showOther = 25;
  renderCompare();
}
function renderCompare() {
  if (!versions.old || !versions.new) { $("cmp-out").hidden = true; if (versions.old || versions.new) cmpMessage(t("cmpWaiting")); return; }
  $("cmp-msg").className = "s-msg";
  const d = diffBooks(versions.old.data, versions.new.data);
  const names = new Map([...versions.old.data.sheetNames, ...versions.new.data.sheetNames].map((n) => [n.toUpperCase(), n]));
  const where = (c) => `${names.get(c.sheet) ?? c.sheet}!${c.cell}`;
  $("cmp-out").hidden = false;
  const icon = d.ok ? '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.4" aria-hidden="true"><circle cx="12" cy="12" r="10"/><path d="m7.5 12.5 3 3 6-6.5"/></svg>'
    : '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.4" aria-hidden="true"><circle cx="12" cy="12" r="10"/><path d="M12 7v6M12 16.5v.5"/></svg>';
  let sub = d.ok ? (d.changes.length ? t("cmpOkSub", { c: i18n.number(d.counts.changed), a: i18n.number(d.counts.added), i: i18n.number(d.counts.inputs) })
    : d.sheetsAdded.length || d.sheetsRemoved.length ? "" : t("cmpSame"))
    : t("cmpBadSub");
  if (d.sheetsAdded.length || d.sheetsRemoved.length) {
    sub += (sub ? " " : "") + t("cmpSheets", { a: d.sheetsAdded.map((s) => names.get(s) ?? s).join(", ") || "–", r: d.sheetsRemoved.map((s) => names.get(s) ?? s).join(", ") || "–" });
  }
  $("cmp-verdict").className = `verdict ${d.ok ? "is-good" : "is-bad"}`;
  $("cmp-verdict").innerHTML = `${icon}<div><strong>${esc(d.ok ? t("cmpOkTitle") : d.lost.length === 1 ? t("cmpBadTitle1") : t("cmpBadTitle", { n: i18n.number(d.lost.length) }))}</strong><span>${esc(sub)}</span></div>`;
  $("cmp-kpis").innerHTML = ["pasted", "overwritten", "cleared", "changed", "added", "inputs"].map((k) =>
    `<div class="s-kpi ${LOST.includes(k) && d.counts[k] ? "is-bad" : ""}"><div class="k">${esc(t(`d_${k}`))}</div><div class="v">${esc(i18n.number(d.counts[k]))}</div></div>`).join("");
  const table = (rows) => `<thead><tr><th class="l">${t("hCell")}</th><th class="l">${t("hWhat")}</th><th class="l">${t("hBefore")}</th><th class="l">${t("hAfter")}</th></tr></thead><tbody>`
    + rows.map((c) => `<tr><td class="l mono">${esc(where(c))}</td><td class="l">${LOST.includes(c.kind) ? `<span class="s-pill is-high">${esc(t(`d_${c.kind}`))}</span>` : esc(t(`d_${c.kind}`))}</td>`
      + `<td class="l mono">${esc(c.before)}</td><td class="l mono">${esc(c.after)}</td></tr>`).join("") + "</tbody>";
  $("cmp-lost-card").hidden = d.ok;
  $("cmp-lost").innerHTML = table(d.lost);
  const other = d.changes.filter((c) => !LOST.includes(c.kind));
  $("cmp-other-card").hidden = !other.length;
  $("cmp-other").innerHTML = table(other.slice(0, showOther));
  $("cmp-more").hidden = other.length <= showOther;
}
$("cmp-more").addEventListener("click", () => { showOther += 100; renderCompare(); });
for (const which of ["old", "new"]) {
  const drop = $(`drop-${which}`);
  $(`file-${which}`).addEventListener("change", async (e) => { const f = e.target.files[0]; if (f) await openVersion(which, f.name, await f.arrayBuffer()); });
  ["dragenter", "dragover"].forEach((ev) => drop.addEventListener(ev, (e) => { e.preventDefault(); drop.classList.add("is-over"); }));
  ["dragleave", "drop"].forEach((ev) => drop.addEventListener(ev, () => drop.classList.remove("is-over")));
  drop.addEventListener("drop", async (e) => { e.preventDefault(); const f = e.dataTransfer.files[0]; if (f) await openVersion(which, f.name, await f.arrayBuffer()); });
}
$("cmp-example").addEventListener("click", async () => {
  try {
    for (const [which, file] of [["old", "payroll.xlsx"], ["new", "payroll_pasted.xlsx"]]) {
      const res = await fetch(`examples/${file}`);
      if (!res.ok) throw new Error(`HTTP ${res.status}`);
      await openVersion(which, file, await res.arrayBuffer());
    }
  } catch (err) { cmpMessage(t("exampleMissing", { err: err.message }), "error"); }
});

// ---- the study ---------------------------------------------------------------------------------------
function renderStudy() {
  if (!study) return;
  $("study-body").style.display = "block";
  const s = study.totals;
  const kpi = (k, v, cls = "") => `<div class="s-kpi ${cls}"><div class="k">${esc(t(k))}</div><div class="v">${esc(v)}</div></div>`;
  $("st-kpis").innerHTML = kpi("sPlanted", i18n.number(s.planted)) + kpi("sChanged", i18n.number(s.changed))
    + kpi("sCaught", i18n.percent(s.changed ? s.caught / s.changed : 0, 0), "is-good") + kpi("sMissed", i18n.number(s.missed), s.missed ? "is-bad" : "is-good");
  const f = study.finding;
  $("st-finding").className = `callout${s.missed ? " is-warn" : ""}`;
  $("st-finding").textContent = s.missed ? t("finding", { m: i18n.number(s.missed), u: i18n.number(f.missed_unreached),
    cc: i18n.number(f.reached_caught), cn: i18n.number(f.reached_changed), cs: i18n.percent(f.reached_changed ? f.reached_caught / f.reached_changed : 0, 0) })
    : t("findingNone");
  $("st-kinds").innerHTML = study.kinds.map((k) => {
    const w = (n) => (k.planted ? (n / k.planted) * 100 : 0).toFixed(2);
    const changed = k.caught + k.missed;
    return `<div class="kind" title="${esc(t(`k_${k.kind}`))}: ${esc(t("kindLine", { caught: k.caught, changed, none: k.none }))}">
      <span>${esc(t(`k_${k.kind}`))}<small class="mono">${esc(t(`kh_${k.kind}`))}</small></span>
      <span class="stack" role="img" aria-label="${esc(t("kindLine", { caught: k.caught, changed, none: k.none }))}">
        <i class="k-caught" style="width:${w(k.caught)}%"></i><i class="k-missed" style="width:${w(k.missed)}%"></i><i class="k-none" style="width:${w(k.none)}%"></i></span>
      <span class="num">${esc(changed ? t("kindLine", { caught: i18n.number(k.caught), changed: i18n.number(changed), none: i18n.number(k.none) }) : t("kindNoneOnly", { none: i18n.number(k.none) }))}</span></div>`;
  }).join("");
  $("st-books").innerHTML = `<thead><tr><th class="l">${t("hBook")}</th><th>${t("hChecks")}</th><th>${t("hFormulas")}</th><th>${t("hReached")}</th><th>${t("hPlanted")}</th><th>${t("hChanged")}</th><th>${t("hCaught")}</th><th>${t("hMissed")}</th></tr></thead><tbody>`
    + study.books.map((b) => `<tr><td class="l"><a href="https://github.com/D0M3N1C0X/${esc(b.repo)}">${esc(b.repo)}</a></td><td>${i18n.number(b.checks)}</td><td>${i18n.number(b.formulas)}</td><td>${i18n.percent(b.formulas ? b.covered / b.formulas : 0, 1)}</td><td>${i18n.number(b.planted)}</td><td>${i18n.number(b.changed)}</td><td>${i18n.number(b.caught)}</td><td>${b.missed ? `<span class="s-pill is-high">${i18n.number(b.missed)}</span>` : "0"}</td></tr>`).join("")
    + "</tbody>";
  const diff = (a, b) => {
    let i = 0; while (i < a.length && i < b.length && a[i] === b[i]) i++;
    let j = 0; while (j < a.length - i && j < b.length - i && a[a.length - 1 - j] === b[b.length - 1 - j]) j++;
    const cut = (s) => (s.length > 70 ? `…${s.slice(-70)}` : s), tail = (s) => (s.length > 70 ? `${s.slice(0, 70)}…` : s);
    return [cut(a.slice(0, i)), a.slice(i, a.length - j), b.slice(i, b.length - j), tail(a.slice(a.length - j))];
  };
  $("st-misses").innerHTML = study.misses.slice(0, showMiss).map((m) => {
    const [pre, del, ins, post] = diff(m.before, m.after);
    return `<div class="miss"><strong>${esc(m.repo)}</strong> · ${esc(m.sheet)}!${esc(m.cell)}
      <div class="note">${esc(t("missLine", { kind: t(`k_${m.kind}`), cells: i18n.number(m.cells_changed), reach: t(m.covered ? "reached" : "unreached") }))}</div>
      <div class="f">${esc(pre)}<del>${esc(del)}</del>${del && ins ? "→" : ""}<ins>${esc(ins)}</ins>${esc(post)}</div></div>`;
  }).join("");
  $("more-miss").hidden = study.misses.length <= showMiss;
  $("st-method").textContent = t("method", { seed: study.run.seed, k: study.run.per_kind, lo: study.run.libreoffice });
}
$("more-miss").addEventListener("click", () => { showMiss += 24; renderStudy(); });

// ---- rounding ----------------------------------------------------------------------------------------
const PRESETS = [[34.245, 2], [2.675, 2], [1.005, 2], [-1.005, 2], [0.125, 2], [1234.5, 0]];
$("presets").innerHTML = PRESETS.map(([x, d]) => `<button type="button" class="s-btn is-small" data-x="${x}" data-d="${d}">${x} · ${d}</button>`).join("");
$("presets").addEventListener("click", (e) => { const b = e.target.closest("button"); if (!b) return; $("r-x").value = b.dataset.x; $("r-d").value = b.dataset.d; renderRound(); });
function renderRound() {
  const x = Number(String($("r-x").value).replace(",", ".")), d = Math.trunc(Number($("r-d").value));
  if (!Number.isFinite(x) || !Number.isFinite(d)) { $("r-verdict").textContent = t("rBad"); $("r-excel").textContent = $("r-naive").textContent = "–"; return; }
  const a = excelRound(x, d), b = naiveRound(x, d), digits = Math.max(0, d);
  $("r-excel").textContent = i18n.number(a, digits);
  $("r-naive").textContent = i18n.number(b, digits);
  $("r-verdict").textContent = a === b ? t("rSame") : t("rDiff", { d: i18n.number(Math.abs(a - b), digits) });
}
["r-x", "r-d"].forEach((id) => $(id).addEventListener("input", renderRound));

// ---- start -------------------------------------------------------------------------------------------
i18n.apply();
i18n.onChange(() => { fillExamples(); render(); renderCompare(); renderStudy(); renderRound(); });
renderRound();
fetch("study.json").then((r) => { if (!r.ok) throw new Error(`HTTP ${r.status}`); return r.json(); })
  .then((d) => { study = d; fillExamples(); renderStudy(); })
  .catch((err) => { const m = $("st-msg"); m.textContent = t("stLoadErr", { err: err.message }); m.className = "s-msg is-shown is-error"; });
const start = location.hash.slice(1);
if (["compare", "study", "round"].includes(start)) tab(start);
