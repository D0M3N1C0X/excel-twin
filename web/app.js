import { createI18n } from "./design/i18n.js";
import { writeXlsx } from "./design/xlsx.js";
import { download } from "./design/table.js";
import { background } from "./background.js";
import { guideBody, guideDocument, guideHtml } from "./explain.js";
import { columnLetters, columnNumber, detectLayout, DEFAULT_LAYOUT, diffBooks, excelRound, LOST, MISTAKES, naiveRound, reportData, reportHtml, split } from "./engine.js";

const dict = {
  en: {
    eyebrow: "Python model · Excel workbook · one answer",
    title: "Find the mistakes hiding in a workbook",
    lead: "Open any Excel model. Every formula is read with its neighbours, so a cell that breaks the pattern shows up: a formula that differs from its column, a number typed over formulas, a total that leaves out a row. If the workbook carries a Reconciliation sheet, every figure is also checked against the value Python computed.",
    lintTitle: "Mistakes the workbook shows by itself",
    lintSub: "A model is mostly blocks of copied formulas. A cell that breaks the pattern of the cells around it is where errors hide: a formula that differs from its column, a number typed over formulas, a total that leaves out a row.",
    notesSub: "A number written inside a formula is invisible to whoever reads the sheet and easy to forget when it changes; a labelled cell is safer. These are notes, not mistakes.",
    mapSub: "One square per cell. Hover a square to see the cell; click a red one to find it in the list above.",
    lintNone: "No cell breaks the pattern of the cells around it.",
    lintBadTitle: "{n} likely mistakes in {formulas}", lintBadTitle1: "One likely mistake in {formulas}",
    lintOkTitle: "No likely mistake in {formulas}",
    lintScanSub: "No Reconciliation sheet, so no figure is compared with a model: these are the mistakes the workbook shows by itself. Add a Reconciliation sheet (below) to check every figure.",
    kMistakes: "Likely mistakes", kTyped: "Numbers in formulas",
    hProblem: "Problem", hHere: "This cell", hNext: "The cell next to it", hFix: "Probably",
    copy: "Copy", copied: "Copied", report: "Download the report (HTML)",
    reportNote: "One file with the mistakes, their likely fix and a map of each sheet, to send to whoever owns the workbook. It opens in any browser, offline.",
    p_inconsistent0: "Differs from the formula above", p_inconsistent1: "Differs from the formula to the left",
    p_pasted0: "A number among formulas", p_pasted1: "A number among formulas", p_short_total: "Total leaves out {left}",
    p_error: "Formula error",
    notesSum: "Numbers typed inside {n} formulas, in {g} places", notesSumG1: "Numbers typed inside {n} formulas, all in one place", notesSum1: "A number typed inside 1 formula",
    hNumbers: "Numbers", hCells: "Cells",
    mapTitle: "Map of the sheet", mapPng: "Download the map (PNG)", mapCells: "{rows} rows × {cols} columns",
    mFormula: "Formula", mChecked: "Formula a check reaches", mUnchecked: "Formula no check reaches", mNumber: "Number",
    mText: "Text", mMistake: "Likely mistake", mNote: "Number typed in a formula", mapExport: "excel-twin · {file} · {sheet}",
    mapFoot: "{m} likely mistakes · {k} numbers typed in formulas · d0m3n1c0x.github.io/excel-twin",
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
    openSub: "Any .xlsx. If it carries a Reconciliation sheet (one row per figure: the Python value in column D, a live formula in E, a match column in G), every figure is also checked.",
    dropTitle: "Choose a workbook or drop it here", dropSub: ".xlsx saved by Excel, LibreOffice or Google Sheets",
    openExample: "Open the example", examplePick: "{repo} · {checks} checks",
    exPlan: "A sales plan with three slips in it (no Reconciliation sheet)",
    exBroken: "A small payroll with one formula typed wrong", exGood: "The same payroll, correct",
    exampleNote: "The sales plan and the payroll are the ones “excel-twin example” writes; the others are the eleven workbooks of this portfolio. All were recalculated by LibreOffice when this page was published.",
    advanced: "The sheet has another layout", oSheet: "Sheet", oSheetHint: "Found by name when left empty", oFirst: "First row",
    oItem: "Item column", oWb: "Formula column", oMatch: "Match column", oYes: "Word for a match", oYesHint: "Read from the sheet when left empty",
    reading: "Reading {name}…", loaded: "{name}: {sheets}, {formulas}.", nSheets: "{n} sheets", nSheets1: "1 sheet", nFormulas: "{n} formulas", nFormulas1: "1 formula",
    noSheet: "No Reconciliation sheet found. Name it in “The sheet has another layout”.",
    scanTitle: "No Reconciliation sheet: {n} formulas scanned, no formula errors",
    scanTitle1: "No Reconciliation sheet: 1 formula scanned, no formula error",
    scanBadTitle: "No Reconciliation sheet: {e} of {n} formulas end in an error",
    scanSub: "Formula errors were looked for in every cell. To compare the figures with a model, add a Reconciliation sheet (below), or name it in “The sheet has another layout”.",
    kFormulas: "Formulas", kSheets: "Sheets",
    guideJump: "Is this file new to you? Read what it does, in plain words", guideTitle: "What this workbook does",
    guideSub: "A guide for whoever receives the file: the data it starts from, each calculation in plain words, the results, and how the sheets are linked. It is written by fixed rules from the formulas and the labels in the file, in this page.",
    guideMore: "Show the whole guide", guideLess: "Show less", guideSave: "Download the guide (HTML)", guideWait: "Writing the guide…", guideFailed: "The guide could not be written for this file.",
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
    covOpen: "{n} of them use OFFSET or INDIRECT in a way only a calculation can resolve, so what they read may be missing here.",
    covOpen1: "One of them uses OFFSET or INDIRECT in a way only a calculation can resolve, so what it reads may be missing here.",
    covNote: "A formula is reached when at least one checked figure depends on it, directly or through other formulas. A range counts every formula inside it, so the share is an upper bound. Named ranges are followed; INDIRECT and OFFSET are not.",
    sheetOf: "{c} of {n}", sheetNone: "none of {n}",
    rowsTitle: "The reconciliation, row by row", fBad: "Not matching", fAll: "All rows", more: "Show more",
    hRow: "Row", hArea: "Area", hItem: "Item", hPython: "Python", hWorkbook: "Workbook", hMatch: "Match",
    yes: "Yes", no: "No", allMatch: "Every row matches.",
    errTitle: "Formula errors", errGroups: "{n} cells in error. The same error from one copied formula counts as one likely mistake ({g} here); {i} cells are in error only because a cell they read is, and are not counted.", hSheet: "Sheet", hCell: "Cell", hValue: "Value", hFormula: "Formula",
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
    title: "Trova gli errori nascosti in un foglio Excel",
    lead: "Apri un qualsiasi modello Excel. Ogni formula viene letta insieme alle vicine, così salta fuori la cella che rompe lo schema: una formula diversa dalla sua colonna, un numero scritto sopra le formule, un totale che lascia fuori una riga. Se il workbook ha un foglio di riconciliazione, ogni cifra viene anche confrontata col valore calcolato da Python.",
    lintTitle: "Errori che il foglio mostra da solo",
    lintSub: "Un modello è fatto soprattutto di blocchi di formule copiate. Gli errori si nascondono nella cella che rompe lo schema delle vicine: una formula diversa dalla sua colonna, un numero scritto sopra le formule, un totale che lascia fuori una riga.",
    notesSub: "Un numero scritto dentro una formula non lo vede chi legge il foglio, ed è facile dimenticarlo quando cambia: meglio una cella con un'etichetta. Sono note, non errori.",
    mapSub: "Un quadrato per cella. Passa sopra un quadrato per vedere la cella; clicca su uno rosso per trovarlo nell'elenco qui sopra.",
    lintNone: "Nessuna cella rompe lo schema delle celle vicine.",
    lintBadTitle: "{n} probabili errori in {formulas}", lintBadTitle1: "Un probabile errore in {formulas}",
    lintOkTitle: "Nessun probabile errore in {formulas}",
    lintScanSub: "Non c'è un foglio di riconciliazione, quindi nessuna cifra viene confrontata con un modello: questi sono gli errori che il foglio mostra da solo. Aggiungi un foglio di riconciliazione (qui sotto) per controllare ogni cifra.",
    kMistakes: "Probabili errori", kTyped: "Numeri nelle formule",
    hProblem: "Problema", hHere: "Questa cella", hNext: "La cella accanto", hFix: "Probabilmente",
    copy: "Copia", copied: "Copiata", report: "Scarica il rapporto (HTML)",
    reportNote: "Un solo file con gli errori, la correzione probabile e la mappa di ogni foglio, da mandare a chi gestisce il foglio. Si apre in qualsiasi browser, anche offline.",
    p_inconsistent0: "Diversa dalla formula sopra", p_inconsistent1: "Diversa dalla formula a sinistra",
    p_pasted0: "Un numero tra le formule", p_pasted1: "Un numero tra le formule", p_short_total: "Il totale lascia fuori {left}",
    p_error: "Errore di formula",
    notesSum: "Numeri scritti dentro {n} formule, in {g} punti", notesSumG1: "Numeri scritti dentro {n} formule, tutti in un punto", notesSum1: "Un numero scritto dentro 1 formula",
    hNumbers: "Numeri", hCells: "Celle",
    mapTitle: "Mappa del foglio", mapPng: "Scarica la mappa (PNG)", mapCells: "{rows} righe × {cols} colonne",
    mFormula: "Formula", mChecked: "Formula raggiunta da un controllo", mUnchecked: "Formula che nessun controllo raggiunge", mNumber: "Numero",
    mText: "Testo", mMistake: "Probabile errore", mNote: "Numero scritto in una formula", mapExport: "excel-twin · {file} · {sheet}",
    mapFoot: "{m} probabili errori · {k} numeri scritti nelle formule · d0m3n1c0x.github.io/excel-twin",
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
    openSub: "Qualsiasi .xlsx. Se ha un foglio di riconciliazione (una riga per cifra: il valore Python in colonna D, una formula viva in E, una colonna di confronto in G), viene controllata anche ogni cifra.",
    dropTitle: "Scegli un workbook o trascinalo qui", dropSub: ".xlsx salvato da Excel, LibreOffice o Google Fogli",
    openExample: "Apri l'esempio", examplePick: "{repo} · {checks} controlli",
    exPlan: "Un piano vendite con tre sviste (senza foglio di riconciliazione)",
    exBroken: "Un piccolo cedolino con una formula sbagliata", exGood: "Lo stesso cedolino, corretto",
    exampleNote: "Il piano vendite e il cedolino sono quelli che scrive “excel-twin example”; gli altri sono gli undici workbook di questo portfolio. Tutti ricalcolati da LibreOffice quando la pagina è stata pubblicata.",
    advanced: "Il foglio ha un'altra struttura", oSheet: "Foglio", oSheetHint: "Se vuoto, cercato per nome", oFirst: "Prima riga",
    oItem: "Colonna della voce", oWb: "Colonna della formula", oMatch: "Colonna del confronto", oYes: "Parola per «uguale»", oYesHint: "Se vuota, letta dal foglio",
    reading: "Leggo {name}…", loaded: "{name}: {sheets}, {formulas}.", nSheets: "{n} fogli", nSheets1: "1 foglio", nFormulas: "{n} formule", nFormulas1: "1 formula",
    noSheet: "Nessun foglio di riconciliazione trovato. Indicalo in «Il foglio ha un'altra struttura».",
    scanTitle: "Nessun foglio di riconciliazione: {n} formule controllate, nessun errore di formula",
    scanTitle1: "Nessun foglio di riconciliazione: 1 formula controllata, nessun errore di formula",
    scanBadTitle: "Nessun foglio di riconciliazione: {e} formule su {n} finiscono in errore",
    scanSub: "Gli errori di formula sono stati cercati in ogni cella. Per confrontare le cifre con un modello, aggiungi un foglio di riconciliazione (qui sotto), o indicalo in «Il foglio ha un'altra struttura».",
    kFormulas: "Formule", kSheets: "Fogli",
    guideJump: "Non conosci questo file? Leggi che cosa fa, in parole semplici", guideTitle: "Che cosa fa questo file",
    guideSub: "Una guida per chi riceve il file: i dati da cui parte, ogni calcolo in parole semplici, i risultati e i collegamenti tra i fogli. È scritta con regole fisse, dalle formule e dalle etichette del file, dentro questa pagina.",
    guideMore: "Mostra tutta la guida", guideLess: "Mostra meno", guideSave: "Scarica la guida (HTML)", guideWait: "Scrivo la guida…", guideFailed: "Non riesco a scrivere la guida di questo file.",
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
    covOpen: "{n} di queste usano SCARTO o INDIRETTO in un modo che solo un calcolo può risolvere: ciò che leggono può mancare qui.",
    covOpen1: "Una di queste usa SCARTO o INDIRETTO in un modo che solo un calcolo può risolvere: ciò che legge può mancare qui.",
    covNote: "Una formula è raggiunta quando almeno una cifra controllata dipende da lei, direttamente o attraverso altre formule. Un intervallo conta tutte le formule che contiene, quindi la quota è un limite superiore. I nomi definiti vengono seguiti; INDIRETTO e SCARTO no.",
    sheetOf: "{c} su {n}", sheetNone: "nessuna su {n}",
    rowsTitle: "La riconciliazione, riga per riga", fBad: "Che non tornano", fAll: "Tutte le righe", more: "Mostra altre",
    hRow: "Riga", hArea: "Area", hItem: "Voce", hPython: "Python", hWorkbook: "Workbook", hMatch: "Uguale",
    yes: "Sì", no: "No", allMatch: "Tutte le righe tornano.",
    errTitle: "Errori di formula", errGroups: "{n} celle in errore. Lo stesso errore di una formula copiata conta come un solo probabile errore ({g} qui); {i} celle sono in errore solo perché lo è una cella che leggono, e non vengono contate.", hSheet: "Foglio", hCell: "Cella", hValue: "Valore", hFormula: "Formula",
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
let study = null, book = null, result = null, showRows = PAGE, showUn = PAGE, showMiss = 12, rowFilter = "bad", showLint = PAGE, mapSheet = null;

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

let turn = 0;                                    // a newer file or layout makes an answer still on its way useless
async function run() {
  if (!book) return;
  const mine = ++turn;
  const layout = layoutFor(book.data);
  const calculated = [...book.data.formulas.keys()].some((k) => book.data.values.has(k));
  if (book.data.formulas.size && !calculated) { $("risultati").style.display = "none"; message(t("noValues"), "error"); return; }
  if (!layout || !book.data.sheetNames.some((n) => n.toUpperCase() === layout.sheet.toUpperCase())) {
    if ($("o-sheet").value.trim()) { $("risultati").style.display = "none"; message(t("noSheet"), "error"); return; }
    // any workbook: no figures to compare, but every cell can still be scanned for formula errors
    const { r } = await background("check", { layout: { ...DEFAULT_LAYOUT, sheet: "\u0000" }, reach: false });
    if (mine !== turn) return;
    result = { scan: true, r, lint: book.lint };
    showLint = PAGE; mapSheet = null;
    message(t("loaded", { name: book.name, sheets: tn("nSheets", book.data.sheetNames.length), formulas: tn("nFormulas", book.data.formulas.size) }));
    render();
    return;
  }
  const rec = layout.sheet.toUpperCase();
  const { r, c } = await background("check", { layout, reach: true });
  if (mine !== turn) return;
  const uncovered = [...book.data.formulas.keys()].filter((k) => !k.startsWith(`${rec}\t`) && !c.covered.has(k));
  result = { layout, r, c, uncovered, lint: book.lint };
  showRows = PAGE; showUn = PAGE; showLint = PAGE; mapSheet = null;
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
  const icon = (scan ? result.lint.ok : r.ok) ? '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.4" aria-hidden="true"><circle cx="12" cy="12" r="10"/><path d="m7.5 12.5 3 3 6-6.5"/></svg>'
    : '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.4" aria-hidden="true"><circle cx="12" cy="12" r="10"/><path d="M12 7v6M12 16.5v.5"/></svg>';
  let title, sub;
  const L = result.lint, nm = L.mistakes.length, formulasText = tn("nFormulas", book.data.formulas.size);
  if (scan) {
    title = nm ? t(nm === 1 ? "lintBadTitle1" : "lintBadTitle", { n: i18n.number(nm), formulas: formulasText })
      : t("lintOkTitle", { formulas: formulasText });
    sub = t("lintScanSub");
  } else if (!r.checks) { title = t("noRows", { row: layout.firstRow }); sub = ""; }
  else if (r.ok) { title = tn("okTitle", r.checks); sub = t("okSub"); }
  else { title = bad ? t(bad === 1 ? "badTitle1" : "badTitle", { bad: i18n.number(bad), n: i18n.number(r.checks) }) : tn("badErrTitle", errs, { e: i18n.number(errs) }); sub = t("badSub"); }
  $("verdict").className = `verdict ${(scan ? L.ok : r.ok) ? "is-good" : "is-bad"}`;
  $("verdict").innerHTML = `${icon}<div><strong>${esc(title)}</strong><span>${esc(sub)}</span></div>`;
  const kpi = (k, v, cls = "") => `<div class="s-kpi ${cls}"><div class="k">${esc(t(k))}</div><div class="v">${esc(v)}</div></div>`;
  const names = new Map(book.data.sheetNames.map((n) => [n.toUpperCase(), n]));
  if (scan) {
    $("kpis").innerHTML = kpi("kSheets", i18n.number(book.data.sheetNames.length)) + kpi("kFormulas", i18n.number(book.data.formulas.size))
      + kpi("kMistakes", i18n.number(nm), nm ? "is-bad" : "is-good") + kpi("kTyped", i18n.number(L.notes.length));
    renderErrors(r, names);
    renderLint(names);
    renderMap(names);
    renderGuide();
    return;
  }
  $("kpis").innerHTML = kpi("kChecks", i18n.number(r.checks)) + kpi("kBad", i18n.number(bad), bad ? "is-bad" : "is-good")
    + kpi("kErr", i18n.number(errs), errs ? "is-bad" : "is-good") + kpi("kReach", c.formulas ? i18n.percent(c.share, 1) : "–");

  $("cov-sub").textContent = t("covSub", { c: i18n.number(c.covered.size), n: i18n.number(c.formulas) })
    + (c.unfollowed.length ? ` ${tn("covOpen", c.unfollowed.length)}` : "");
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
  renderLint(names);
  renderMap(names);
  renderGuide();

  $("uncovered").innerHTML = uncovered.length ? `<thead><tr><th class="l">${t("hSheet")}</th><th class="l">${t("hCell")}</th><th class="l">${t("hFormula")}</th><th>${t("hValue")}</th></tr></thead><tbody>`
    + uncovered.slice(0, showUn).map((k) => { const [s, ref] = split(k); return `<tr><td class="l">${esc(names.get(s) ?? s)}</td><td class="l">${esc(ref)}</td><td class="f">${esc(book.data.formulas.get(k))}</td><td>${esc(fmt(book.data.values.get(k)))}</td></tr>`; }).join("") + "</tbody>"
    : `<tbody><tr><td class="l">${esc(t("unNone"))}</td></tr></tbody>`;
  $("more-un").hidden = uncovered.length <= showUn;
  $("dl-un").hidden = !uncovered.length;
}

// ---- the workbook in plain words --------------------------------------------------------------------------
let guideWords = null, guideOpen = false;
async function explainBook() {                   // after the mistakes are on the page: a large file takes a moment
  const mine = book;
  try {
    guideWords ??= await fetch("words.json").then((r) => r.json());
    mine.guide = await background("explain", { name: mine.name });
  } catch { mine.guide = null; }
  if (book === mine) renderGuide();
}

function renderGuide() {
  const g = book?.guide, ready = !!(g && guideWords);
  $("guide-jump").hidden = !ready;
  $("guide-more").hidden = $("guide-save").hidden = !ready;
  $("guide").classList.toggle("is-short", ready && !guideOpen);
  $("guide-more").textContent = t(guideOpen ? "guideLess" : "guideMore"); $("guide-more").setAttribute("aria-expanded", String(guideOpen));
  if (!ready) { $("guide").innerHTML = `<p>${esc(t(g === null ? "guideFailed" : "guideWait"))}</p>`; return; }
  $("guide").innerHTML = guideBody(guideDocument(g, guideWords, i18n.lang).slice(1), { h: "h3", p: "p" });
}
$("guide-more").addEventListener("click", () => { guideOpen = !guideOpen; renderGuide(); if (!guideOpen) $("guide-card").scrollIntoView(); });
$("guide-save").addEventListener("click", () => {
  if (!book?.guide) return;
  const page = guideHtml(guideDocument(book.guide, guideWords, i18n.lang), guideWords, i18n.lang);
  download(new TextEncoder().encode(page), `${book.name.replace(/\.xls[xm]$/i, "")}-${i18n.lang === "it" ? "guida" : "guide"}.html`, "text/html");
});

// ---- mistakes the workbook shows by itself, and the map of a sheet ----------------------------------------
function problem(x) {
  if (x.kind === "short_total") return t("p_short_total", { left: x.left });
  if (x.kind === "error") return t("p_error");
  return t(`p_${x.kind}${x.axis ?? 0}`);
}

function renderLint(names) {
  const L = result.lint;
  const rows = L.mistakes.filter((x) => x.kind !== "error");      // formula errors have their own card
  const head = `<thead><tr><th class="l">${t("hSheet")}</th><th class="l">${t("hCell")}</th><th class="l">${t("hProblem")}</th><th class="l">${t("hHere")}</th><th class="l">${t("hNext")}</th><th class="l">${t("hFix")}</th></tr></thead>`;
  $("lint").innerHTML = rows.length ? head + "<tbody>" + rows.slice(0, showLint).map((x) => {
    const here = x.kind === "pasted" ? fmt(x.value) : x.formula;
    return `<tr data-cell="${esc(x.sheet)}\t${esc(x.cell)}"><td class="l">${esc(names.get(x.sheet) ?? x.sheet)}</td><td class="l">${esc(x.cell)}</td>`
      + `<td class="l"><span class="tag is-bad">${esc(problem(x))}</span></td><td class="f">${esc(here)}</td><td class="f">${esc(x.other ?? "")}</td>`
      + `<td class="l">${x.fix ? `<span class="fix"><code>${esc(x.fix)}</code><button type="button" class="s-btn is-small copy-fix" data-fix="${esc(x.fix)}">${esc(t("copy"))}</button></span>` : ""}</td></tr>`;
  }).join("") + "</tbody>" : `<tbody><tr><td class="l">${esc(t("lintNone"))}</td></tr></tbody>`;
  $("more-lint").hidden = rows.length <= showLint;
  const groups = groupNotes(L.notes);
  $("lint-notes-wrap").hidden = !L.notes.length;
  $("lint-notes-sum").textContent = L.notes.length === 1 ? t("notesSum1")
    : t(groups.length === 1 ? "notesSumG1" : "notesSum", { n: i18n.number(L.notes.length), g: i18n.number(groups.length) });
  $("lint-notes").innerHTML = `<thead><tr><th class="l">${t("hSheet")}</th><th class="l">${t("hCells")}</th><th class="l">${t("hNumbers")}</th><th class="l">${t("hFormula")}</th></tr></thead><tbody>`
    + groups.slice(0, 200).map((g) => `<tr><td class="l">${esc(names.get(g.sheet) ?? g.sheet)}</td><td class="l">${esc(g.cells)}</td><td class="l"><span class="tag is-warn">${esc(g.typed)}</span></td><td class="f">${esc(g.formula)}</td></tr>`).join("") + "</tbody>";
}

// The same grouping as Lint.grouped_notes in Python: one entry per run of cells in a column with the same numbers.
function groupNotes(notes) {
  const out = [], runs = new Map();
  const close = (k, run) => out.push({ sheet: run.sheet, cells: run.n === 1 ? run.first : `${run.first}:${columnLetters(run.col)}${run.last}`, typed: run.typed, formula: run.formula, n: run.n });
  for (const x of notes) {
    const m = /^([A-Z]+)(\d+)$/.exec(x.cell), col = columnNumber(m[1]), row = Number(m[2]);
    const typed = x.typed.join(", "), k = `${x.sheet}\t${col}\t${typed}`, run = runs.get(k);
    if (run && run.last === row - 1) { run.last = row; run.n += 1; continue; }
    if (run) close(k, run);
    runs.set(k, { sheet: x.sheet, col, first: x.cell, last: row, n: 1, typed, formula: x.formula });
  }
  for (const [k, run] of runs) close(k, run);
  return out;
}

const MAP_KINDS = ["mistake", "note", "checked", "unchecked", "formula", "number", "text"];
const css = (name) => getComputedStyle(document.documentElement).getPropertyValue(name).trim();
function mapColours() {
  return { mistake: css("--bad"), note: css("--warn"), checked: css("--good"), unchecked: css("--accent"), formula: css("--accent"),
    number: css("--muted"), text: css("--ink-2"), empty: css("--surface-2") };
}

function mapCells(sheet) {
  const L = result.lint, marks = new Map();
  for (const x of L.findings) if (x.sheet === sheet) {
    marks.set(x.cell, MISTAKES.includes(x.kind) ? "mistake" : marks.get(x.cell) ?? "note");
    for (const c of x.copies ?? []) marks.set(c, "mistake");
  }
  const cells = new Map();
  let rows = 0, cols = 0;
  const put = (k, kind) => {
    const [s, ref] = split(k);
    if (s !== sheet) return;
    const m = /^([A-Z]+)(\d+)$/.exec(ref), c = columnNumber(m[1]), r = Number(m[2]);
    rows = Math.max(rows, r); cols = Math.max(cols, c);
    cells.set(ref, { r, c, kind: marks.get(ref) ?? kind });
  };
  for (const [k, v] of book.data.values) if (!book.data.formulas.has(k) && v !== "" && v != null) put(k, typeof v === "number" ? "number" : "text");
  for (const k of book.data.formulas.keys()) put(k, result.scan ? "formula" : result.c.covered.has(k) ? "checked" : "unchecked");
  return { cells, rows, cols };
}

let mapState = null;
function renderMap(names) {
  const sheets = book.data.sheetNames.filter((n) => [...book.data.formulas.keys(), ...book.data.values.keys()].some((k) => k.startsWith(`${n.toUpperCase()}\t`)));
  $("map-card").hidden = !sheets.length;
  if (!sheets.length) return;
  // open on the sheet with the most mistakes, else the one with the most formulas
  if (!mapSheet || !sheets.some((n) => n.toUpperCase() === mapSheet)) {
    const score = (n) => { const u = n.toUpperCase(); return [result.lint.mistakes.filter((x) => x.sheet === u).length, [...book.data.formulas.keys()].filter((k) => k.startsWith(`${u}\t`)).length]; };
    mapSheet = sheets.map((n) => [n, score(n)]).sort((a, b) => b[1][0] - a[1][0] || b[1][1] - a[1][1])[0][0].toUpperCase();
  }
  $("map-sheet").innerHTML = sheets.map((n) => `<option value="${esc(n.toUpperCase())}"${n.toUpperCase() === mapSheet ? " selected" : ""}>${esc(n)}</option>`).join("");
  const { cells, rows, cols } = mapCells(mapSheet);
  const width = Math.min($("map-card").clientWidth - 48 || 800, 1100);
  const [w, h] = cellSize(rows, cols, width, 6000);
  const dpr = window.devicePixelRatio || 1;
  const canvas = $("map");
  canvas.width = Math.max(1, cols * w) * dpr; canvas.height = Math.max(1, rows * h) * dpr;
  canvas.style.width = `${cols * w}px`; canvas.style.height = `${rows * h}px`;
  const g = canvas.getContext("2d");
  g.scale(dpr, dpr);
  drawCells(g, cells, rows, cols, w, h, mapColours());
  canvas.setAttribute("aria-label", `${t("mapTitle")}: ${names.get(mapSheet) ?? mapSheet}, ${t("mapCells", { rows: i18n.number(rows), cols: i18n.number(cols) })}`);
  mapState = { cells, rows, cols, w, h, names };
  const present = new Set([...cells.values()].map((x) => x.kind));
  const label = { mistake: "mMistake", note: "mNote", checked: "mChecked", unchecked: "mUnchecked", formula: "mFormula", number: "mNumber", text: "mText" };
  const colours = mapColours();
  $("map-legend").innerHTML = MAP_KINDS.filter((k) => present.has(k)).map((k) => `<span style="--c:${colours[k]}">${esc(t(label[k]))}</span>`).join("");
}

// Cells are as wide as the columns allow and as tall as the rows allow, square when both fit: a long, narrow
// sheet becomes a band of thin rows rather than a one-pixel line.
function cellSize(rows, cols, width, height) {
  const w = Math.max(2, Math.min(28, Math.floor(width / Math.max(cols, 1))));
  return [w, Math.max(1, Math.min(w, Math.floor(height / Math.max(rows, 1))))];
}

const ALPHA = { unchecked: 0.55, formula: 0.55, text: 0.3 };
function drawCells(g, cells, rows, cols, w, h, colours, x0 = 0, y0 = 0) {
  const gx = w >= 6 ? 1 : 0, gy = h >= 6 ? 1 : 0;
  g.fillStyle = colours.empty;
  g.fillRect(x0, y0, cols * w, rows * h);
  for (const x of cells.values()) {
    g.fillStyle = colours[x.kind];
    g.globalAlpha = ALPHA[x.kind] ?? 1;
    g.fillRect(x0 + (x.c - 1) * w, y0 + (x.r - 1) * h, w - gx, h - gy);
  }
  g.globalAlpha = 1;
  // mistakes are drawn last and never less than four pixels tall, so one stays visible among thousands of rows
  g.fillStyle = colours.mistake;
  for (const x of cells.values()) if (x.kind === "mistake") {
    const t = Math.max(h, 4);
    g.fillRect(x0 + (x.c - 1) * w, y0 + (x.r - 1) * h - (t - h) / 2, w - gx, t - gy);
  }
}

function cellAt(ev) {
  if (!mapState) return null;
  const rect = $("map").getBoundingClientRect();
  const c = Math.floor((ev.clientX - rect.left) / mapState.w) + 1, r = Math.floor((ev.clientY - rect.top) / mapState.h) + 1;
  return `${columnLetters(c)}${r}`;
}

function exportMap() {
  const { cells, rows, cols } = mapState;
  const [cw, ch] = cellSize(rows, cols, 1000, 1400);
  const pad = 32, head = 64, foot = 72, w = Math.max(cols * cw, 640) + pad * 2, h = rows * ch + head + foot + pad;
  const scale = 2, c = document.createElement("canvas");
  c.width = w * scale; c.height = h * scale;
  const g = c.getContext("2d"), colours = mapColours();
  g.scale(scale, scale);
  g.fillStyle = css("--surface") || "#fff"; g.fillRect(0, 0, w, h);
  g.fillStyle = css("--ink") || "#111";
  g.font = `700 20px ${css("--font-display") || "sans-serif"}`;
  g.fillText(t("mapExport", { file: book.name, sheet: mapState.names.get(mapSheet) ?? mapSheet }), pad, pad + 14);
  g.font = `14px ${css("--font") || "sans-serif"}`; g.fillStyle = css("--ink-2") || "#555";
  g.fillText(t("mapCells", { rows: i18n.number(rows), cols: i18n.number(cols) }), pad, pad + 36);
  drawCells(g, cells, rows, cols, cw, ch, colours, pad, head + 8);
  // the legend, for the kinds this sheet has
  const label = { mistake: "mMistake", note: "mNote", checked: "mChecked", unchecked: "mUnchecked", formula: "mFormula", number: "mNumber", text: "mText" };
  const present = new Set([...cells.values()].map((x) => x.kind));
  let lx = pad;
  g.font = `13px ${css("--font") || "sans-serif"}`;
  for (const k of MAP_KINDS.filter((x) => present.has(x))) {
    g.fillStyle = colours[k]; g.globalAlpha = ALPHA[k] ?? 1; g.fillRect(lx, h - 52, 11, 11); g.globalAlpha = 1;
    g.fillStyle = css("--ink-2") || "#555"; g.fillText(t(label[k]), lx + 17, h - 42);
    lx += 17 + g.measureText(t(label[k])).width + 18;
  }
  const L = result.lint, sheet = mapSheet;
  g.font = `14px ${css("--font") || "sans-serif"}`;
  g.fillStyle = css("--ink-2") || "#555";
  g.fillText(t("mapFoot", { m: i18n.number(L.mistakes.filter((x) => x.sheet === sheet).length), k: i18n.number(L.notes.filter((x) => x.sheet === sheet).length) }), pad, h - 22);
  c.toBlob((blob) => { const a = document.createElement("a"); a.href = URL.createObjectURL(blob); a.download = `${book.name.replace(/\.xls[xm]$/i, "")}-${sheet.toLowerCase().replace(/[^a-z0-9]+/g, "-")}-map.png`; a.click(); setTimeout(() => URL.revokeObjectURL(a.href), 1000); }, "image/png");
}

function renderErrors(r, names) {
  $("errors-card").hidden = !r.formulaErrors.length;
  const g = result.lint.mistakes.filter((x) => x.kind === "error").length;
  $("err-groups").hidden = g === r.formulaErrors.length;
  $("err-groups").textContent = t("errGroups", { n: i18n.number(r.formulaErrors.length), g: i18n.number(g), i: i18n.number(result.lint.inherited) });
  $("errors").innerHTML = `<thead><tr><th class="l">${t("hSheet")}</th><th class="l">${t("hCell")}</th><th class="l">${t("hValue")}</th><th class="l">${t("hFormula")}</th></tr></thead><tbody>`
    + r.formulaErrors.slice(0, 200).map((e) => `<tr><td class="l">${esc(names.get(e.sheet) ?? e.sheet)}</td><td class="l">${esc(e.ref)}</td><td class="l">${esc(e.value)}</td><td class="f">${esc(book.data.formulas.get(`${e.sheet}\t${e.ref}`) ?? "")}</td></tr>`).join("") + "</tbody>";
}

$("row-filter").addEventListener("click", (e) => { const f = e.target.closest("button")?.dataset.f; if (f) { rowFilter = f; showRows = PAGE; render(); } });
$("more-rows").addEventListener("click", () => { showRows += PAGE * 4; render(); });
$("more-lint").addEventListener("click", () => { showLint += PAGE * 4; render(); });
$("map-sheet").addEventListener("change", (e) => { mapSheet = e.target.value; render(); });
$("map-png").addEventListener("click", () => { if (mapState) exportMap(); });
$("lint").addEventListener("click", async (ev) => {
  const b = ev.target.closest(".copy-fix");
  if (!b) return;
  ev.stopPropagation();
  try { await navigator.clipboard.writeText(b.dataset.fix); b.textContent = t("copied"); } catch { /* the formula stays selectable */ }
});
let reportTemplate = null;
$("lint-report").addEventListener("click", async () => {
  if (!book || !result?.lint) return;
  reportTemplate ??= await fetch("report.html").then((r) => r.text());
  const page = reportHtml(reportTemplate, reportData(book.data, result.lint, book.name, i18n.lang));
  download(new TextEncoder().encode(page), `${book.name.replace(/\.xls[xm]$/i, "")}-report.html`, "text/html");
});
$("map").addEventListener("mousemove", (ev) => {
  const ref = cellAt(ev), tip = $("map-tip"), x = ref && mapState.cells.get(ref);
  if (!x) { tip.hidden = true; return; }
  const k = `${mapSheet}\t${ref}`, f = book.data.formulas.get(k), v = book.data.values.get(k);
  const finding = result.lint.findings.find((y) => y.sheet === mapSheet && (y.cell === ref || y.copies?.includes(ref)));
  tip.textContent = `${ref}  ${f ?? fmt(v)}${finding ? `  · ${finding.kind === "hardcoded" ? t("mNote") : problem(finding)}` : ""}`;
  const wrap = $("map").parentElement.getBoundingClientRect();
  tip.style.left = `${Math.min(ev.clientX - wrap.left + 14, wrap.width - 200)}px`; tip.style.top = `${ev.clientY - wrap.top + 14}px`;
  tip.hidden = false;
});
$("map").addEventListener("mouseleave", () => { $("map-tip").hidden = true; });
$("map").addEventListener("click", (ev) => {
  const ref = cellAt(ev);
  if (!ref) return;
  const rows = result.lint.mistakes.filter((x) => x.kind !== "error"), i = rows.findIndex((x) => x.sheet === mapSheet && x.cell === ref);
  if (i < 0) return;
  if (i >= showLint) { showLint = i + 1; render(); }
  const tr = document.querySelector(`#lint tr[data-cell="${CSS.escape(`${mapSheet}\t${ref}`)}"]`);
  document.querySelectorAll("#lint tr.is-hit").forEach((x) => x.classList.remove("is-hit"));
  if (tr) { tr.classList.add("is-hit"); tr.scrollIntoView({ block: "center", behavior: "smooth" }); }
});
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
  const mine = ++turn;
  book = null; result = null;
  try {
    const opened = await background("open", { buffer });
    if (mine !== turn) return;
    book = { name, ...opened }; guideOpen = false;
  } catch (err) { if (mine === turn) message(t("notXlsx", { err: readError(err) }), "error"); return; }
  const current = book;
  await run();
  if (book === current) await explainBook();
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
  sel.innerHTML = [["sales_plan.xlsx", t("exPlan")], ["payroll_broken.xlsx", t("exBroken")], ["payroll.xlsx", t("exGood")]]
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
  try { versions[which] = { name, data: await background("read", { buffer }) }; }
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
