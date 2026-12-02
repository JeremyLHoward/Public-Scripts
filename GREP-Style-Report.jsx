#target 'indesign'

/*
    GREP Style Report
    Generates an interactive HTML report of the GREP styles applied within selected paragraph styles,
    then opens it in the default browser.

    Author:   Jeremy Howard
    Email:    howarddesigns@live.com
    LinkedIn: https://www.linkedin.com/in/howarddesigns/
 */

(function () {

    var OPEN_WHEN_DONE = true;   //-- open the report in the default browser when finished

    if (app.documents.length === 0) {
        alert('Please open a document before running this script.');
        return;
    }

    var doc     = app.activeDocument;
    var docName = doc.name.replace(/\.indd$/i, '');

    //-- Skip [No Paragraph Style] and [Basic Paragraph Style].
    //-- They're always the first two root styles; matching by id (not name) works in every language.
    var skipIds = {};
    skipIds[doc.paragraphStyles[0].id] = true;
    skipIds[doc.paragraphStyles[1].id] = true;

    var allStyles  = doc.allParagraphStyles;
    var styles     = [];   //-- style objects, same order as the list
    var styleNames = [];   //-- display names, with group path

    for (var i = 0; i < allStyles.length; i++) {
        if (skipIds[allStyles[i].id]) { continue; }
        styles.push(allStyles[i]);
        styleNames.push(displayName(allStyles[i]));
    }

    if (styles.length === 0) {
        alert('This document has no paragraph styles other than the defaults.');
        return;
    }

    var chosenStyles = promptForStyles(styleNames);
    if (chosenStyles === null) { return; }

    //=============  COLLECT THE DATA  =============//
    var reportStyles = [];

    for (var s = 0; s < chosenStyles.length; s++) {
        var idx        = chosenStyles[s];
        var style      = styles[idx];
        var grepStyles = style.nestedGrepStyles;
        var base       = style.basedOn;
        var greps      = [];

        for (var g = 0; g < grepStyles.length; g++) {
            greps.push({
                charStyle:  safeName(grepStyles[g].appliedCharacterStyle, '[None]'),
                expression: String(grepStyles[g].grepExpression)
            });
        }

        reportStyles.push({
            name:      styleNames[idx],
            basedOn:   (base && base.isValid) ? base.name : '[None]',
            font:      fontLabel(style),
            greps:     greps
        });
    }

    var reportData = {
        document:  docName,
        generated: readableDate(new Date()),
        styles:    reportStyles
    };

    //=============  WRITE TO THE DESKTOP  =============//
    var reportName = safeFileName(docName) + ' GREP Style Report.html';
    var reportFile = File('~/Desktop/' + reportName);

    //-- split/join instead of replace(): GREP expressions contain "$", which replace() treats as special
    var html = getTemplate().split('/*__REPORT_DATA__*/null').join(toJSON(reportData));

    reportFile.encoding = 'UTF-8';
    reportFile.lineFeed = 'Unix';
    if (!reportFile.open('w')) {
        alert('Could not open the report file for writing.\r\r' + reportFile.fsName);
        return;
    }
    reportFile.write(html);
    reportFile.close();

    if (OPEN_WHEN_DONE && reportFile.execute()) { return; }
    alert('GREP Report exported.\r\rLook for it on your desktop:\r' + reportName);


    //=============  HELPERS  =============//

    //-- "Group / Subgroup / Style" for styles inside style groups
    function displayName(style) {
        var parts = [style.name];
        var p = style.parent;
        while (p && p.constructor.name === 'ParagraphStyleGroup') {
            parts.unshift(p.name);
            p = p.parent;
        }
        return parts.join(' / ');
    }

    //-- "Family Style", e.g. "Minion Pro Regular", with "(missing)" when the font isn't installed.
    //-- appliedFont is a Font object, or a plain "Family<tab>Style" string for a missing font.
    function fontLabel(style) {
        var f = style.appliedFont, family, missing = false;
        if (typeof f === 'string') { family = f.split('\t')[0]; missing = true; }
        else {
            try { family = String(f.fontFamily); } catch (e) { family = String(f).split('\t')[0]; }
        }
        return family + ' ' + String(style.fontStyle) + (missing ? ' (missing)' : '');
    }

    function safeName(obj, fallback) {
        try { return (obj && obj.isValid) ? String(obj.name) : fallback; } catch (e) { return fallback; }
    }

    function safeFileName(name) {
        return String(name).replace(/[\/\\:*?"<>|]/g, '_');
    }

    function readableDate(d) {
        var months = ['January', 'February', 'March', 'April', 'May', 'June', 'July',
                      'August', 'September', 'October', 'November', 'December'];
        var h = d.getHours(), ampm = h >= 12 ? 'PM' : 'AM';
        h = h % 12; if (h === 0) { h = 12; }
        var min = ('0' + d.getMinutes()).slice(-2);
        return months[d.getMonth()] + ' ' + d.getDate() + ', ' + d.getFullYear() + ' at ' + h + ':' + min + ' ' + ampm;
    }

    //-- Minimal JSON serializer (ExtendScript has no JSON object).
    //-- Escapes "<" so no value can close the <script> tag it's embedded in.
    function toJSON(v) {
        if (v === null || v === undefined) { return 'null'; }
        var t = typeof v;
        if (t === 'boolean') { return v ? 'true' : 'false'; }
        if (t === 'number')  { return isFinite(v) ? String(v) : 'null'; }
        if (t === 'string')  { return quoteJSON(v); }
        var parts = [], p;
        if (v instanceof Array) {
            for (p = 0; p < v.length; p++) { parts.push(toJSON(v[p])); }
            return '[' + parts.join(',') + ']';
        }
        for (p in v) {
            if (v.hasOwnProperty(p)) { parts.push(quoteJSON(p) + ':' + toJSON(v[p])); }
        }
        return '{' + parts.join(',') + '}';
    }

    function quoteJSON(s) {
        s = String(s);
        var out = '';
        for (var c = 0; c < s.length; c++) {
            var ch = s.charAt(c), code = s.charCodeAt(c);
            if (ch === '"') { out += '\\"'; }
            else if (ch === '\\') { out += '\\\\'; }
            else if (ch === '\n') { out += '\\n'; }
            else if (ch === '\r') { out += '\\r'; }
            else if (ch === '\t') { out += '\\t'; }
            else if (ch === '<' || ch === '>' || ch === '&' || code < 0x20 || code === 0x2028 || code === 0x2029) {
                out += '\\u' + ('000' + code.toString(16)).slice(-4);
            }
            else { out += ch; }
        }
        return '"' + out + '"';
    }


    //=============  DIALOG  =============//
    //-- Returns an array of selected list indexes (plain numbers), or null if cancelled / empty.
    //-- Indexes are copied out while the dialog still exists; ListItem objects can go stale once it closes.
    function promptForStyles(names) {
        var stylePickerDialog = new Window('dialog', 'Source Paragraph Style', undefined, {resizeable: true});
        stylePickerDialog.preferredSize = [300, 500];
        stylePickerDialog.minimumSize   = [260, 300];
        stylePickerDialog.margins       = 23;
        stylePickerDialog.alignChildren = ['fill', 'fill'];

        var promptText = stylePickerDialog.add('statictext', undefined,
            'Select the style(s) to use when generating the GREP report\n(multiple selections allowed)',
            {multiline: true});
        promptText.alignment = ['fill', 'top'];

        var styleList = stylePickerDialog.add('listbox', undefined, names, {scrolling: true, multiselect: true});
        styleList.alignment     = ['fill', 'fill'];
        styleList.preferredSize = [350, 200];
        styleList.selection     = 0;

        var buttons = stylePickerDialog.add('group');
        buttons.orientation   = 'row';
        buttons.alignment     = ['right', 'bottom'];
        buttons.alignChildren = ['right', 'center'];
        buttons.add('button', undefined, 'Cancel',   {name: 'cancel'});
        buttons.add('button', undefined, 'Continue', {name: 'ok'});

        stylePickerDialog.onResizing = stylePickerDialog.onResize = function () { this.layout.resize(); };

        var picked = null;
        stylePickerDialog.onClose = function () {
            var sel = styleList.selection;
            if (!sel) { picked = null; return; }
            if (!(sel instanceof Array)) { sel = [sel]; }
            picked = [];
            for (var i = 0; i < sel.length; i++) { picked.push(sel[i].index); }
        };

        if (stylePickerDialog.show() !== 1) { return null; }
        return (picked && picked.length) ? picked : null;
    }


    //=============  HTML TEMPLATE  =============//
    //-- Edit the page as a normal .html file, then re-inline it here one line per string.
    //-- The data is injected where /*__REPORT_DATA__*/null appears.
    function getTemplate() {
        return [
            "<!DOCTYPE html>",
            "<html lang=\"en\">",
            "<head>",
            "<meta charset=\"utf-8\">",
            "<meta name=\"viewport\" content=\"width=device-width, initial-scale=1\">",
            "<title>GREP style report</title>",
            "<style>",
            ":root {",
            "  --paper: #f4f6f7;",
            "  --surface: #ffffff;",
            "  --ink: #1b2430;",
            "  --muted: #5e6b78;",
            "  --rule: #d6dce1;",
            "  --accent: #0079b3;",
            "  --accent-soft: #e2f1f8;",
            "  --focus: #0079b3;",
            "  --cat-text: #6b5bb5;",
            "  --cat-cleansing: #0079b3;",
            "  --cat-image: #2f8a57;",
            "  --cat-custom: #b0651b;",
            "  --cat-hyperlink: #b23a67;",
            "  --cat-other: #5e6b78;",
            "  --cat-6: #127a7a;",
            "  --ui: \"Avenir Next\", \"Segoe UI Variable Text\", \"Segoe UI\", system-ui, -apple-system, sans-serif;",
            "  --code: \"SF Mono\", Menlo, Consolas, \"Cascadia Mono\", monospace;",
            "  color-scheme: light dark;",
            "}",
            "@media (prefers-color-scheme: dark) {",
            "  :root {",
            "    --paper: #161c22;",
            "    --surface: #1e262e;",
            "    --ink: #e3e8ec;",
            "    --muted: #97a4b0;",
            "    --rule: #2f3a44;",
            "    --accent: #4bb6e8;",
            "    --accent-soft: #1f3746;",
            "    --focus: #4bb6e8;",
            "    --cat-text: #a99af0;",
            "    --cat-cleansing: #4bb6e8;",
            "    --cat-image: #5cc48a;",
            "    --cat-custom: #e39a52;",
            "    --cat-hyperlink: #ec7fa6;",
            "    --cat-other: #97a4b0;",
            "    --cat-6: #4cc2c2;",
            "  }",
            "}",
            "* { box-sizing: border-box; }",
            "html, body { margin: 0; }",
            "body {",
            "  background: var(--paper);",
            "  color: var(--ink);",
            "  font: 15px/1.5 var(--ui);",
            "}",
            "button, input { font: inherit; color: inherit; }",
            ":focus-visible { outline: 2px solid var(--focus); outline-offset: 2px; }",
            "",
            ".masthead {",
            "  padding: 28px 32px 20px;",
            "  border-bottom: 1px solid var(--rule);",
            "  background: var(--surface);",
            "}",
            ".masthead h1 {",
            "  margin: 0;",
            "  font-size: 30px;",
            "  line-height: 1.15;",
            "  font-weight: 600;",
            "  letter-spacing: -0.01em;",
            "}",
            ".masthead h1 span { color: var(--muted); font-weight: 400; }",
            ".masthead p { margin: 6px 0 0; color: var(--muted); font-size: 14px; }",
            "",
            ".toolbar {",
            "  position: sticky;",
            "  top: 0;",
            "  z-index: 5;",
            "  display: flex;",
            "  gap: 16px;",
            "  align-items: center;",
            "  padding: 12px 32px;",
            "  background: var(--surface);",
            "  border-bottom: 1px solid var(--rule);",
            "}",
            ".search {",
            "  flex: 1 1 auto;",
            "  max-width: 520px;",
            "  position: relative;",
            "}",
            ".search input {",
            "  width: 100%;",
            "  padding: 9px 12px 9px 34px;",
            "  border: 1px solid var(--rule);",
            "  border-radius: 6px;",
            "  background: var(--paper);",
            "}",
            ".search svg {",
            "  position: absolute; left: 11px; top: 50%;",
            "  width: 15px; height: 15px; margin-top: -7.5px;",
            "  color: var(--muted);",
            "}",
            ".count { color: var(--muted); font-size: 14px; white-space: nowrap; }",
            ".count strong { color: var(--ink); font-weight: 600; }",
            "",
            ".layout {",
            "  display: grid;",
            "  grid-template-columns: 240px minmax(0, 1fr);",
            "  align-items: start;",
            "}",
            ".filters {",
            "  position: sticky;",
            "  top: 62px;",
            "  padding: 20px 24px 32px 32px;",
            "  max-height: calc(100vh - 62px);",
            "  overflow-y: auto;",
            "}",
            ".filters fieldset { border: 0; margin: 0 0 22px; padding: 0; }",
            ".filters legend { font-weight: 600; font-size: 14px; margin-bottom: 8px; padding: 0; }",
            ".check {",
            "  display: flex; align-items: center; gap: 8px;",
            "  padding: 3px 0; font-size: 14px; cursor: pointer;",
            "}",
            ".check input { margin: 0; accent-color: var(--accent); }",
            ".check .n { margin-left: auto; color: var(--muted); font-variant-numeric: tabular-nums; }",
            ".swatch { width: 9px; height: 9px; border-radius: 2px; flex: none; }",
            "",
            ".segmented { display: inline-flex; border: 1px solid var(--rule); border-radius: 6px; overflow: hidden; }",
            ".segmented button {",
            "  border: 0; background: transparent; padding: 5px 11px; font-size: 13px; cursor: pointer;",
            "}",
            ".segmented button + button { border-left: 1px solid var(--rule); }",
            ".segmented button[aria-pressed=\"true\"] { background: var(--accent-soft); color: var(--accent); font-weight: 600; }",
            "",
            ".clear {",
            "  border: 1px solid var(--rule); background: var(--surface);",
            "  border-radius: 6px; padding: 6px 12px; font-size: 13px; cursor: pointer;",
            "}",
            "",
            ".fields { padding: 20px 32px 64px 8px; }",
            ".field {",
            "  display: grid;",
            "  grid-template-columns: minmax(180px, 260px) minmax(0, 1fr);",
            "  gap: 0 24px;",
            "  padding: 18px 0;",
            "  border-bottom: 1px solid var(--rule);",
            "}",
            ".field:first-child { padding-top: 4px; }",
            ".field h2 { margin: 0; font-size: 16px; font-weight: 600; line-height: 1.35; overflow-wrap: anywhere; }",
            ".field .ftype { margin-top: 2px; font-size: 13px; color: var(--muted); }",
            ".field .ftype.custom { color: var(--cat-custom); }",
            "",
            ".opts { display: grid; gap: 10px; }",
            ".opt {",
            "  display: grid;",
            "  grid-template-columns: 170px minmax(0, 1fr) auto;",
            "  gap: 12px;",
            "  align-items: start;",
            "  padding-left: 12px;",
            "  border-left: 3px solid var(--cat, var(--cat-other));",
            "}",
            ".opt .label { font-size: 14px; padding-top: 5px; }",
            ".opt .label em { display: block; font-style: normal; font-size: 12px; color: var(--muted); }",
            ".opt.is-default { opacity: 0.62; }",
            ".value {",
            "  margin: 0;",
            "  padding: 6px 10px;",
            "  background: var(--surface);",
            "  border: 1px solid var(--rule);",
            "  border-radius: 4px;",
            "  font: 13px/1.5 var(--code);",
            "  white-space: pre-wrap;",
            "  overflow-wrap: anywhere;",
            "  max-height: 16.5em;",
            "  overflow: auto;",
            "}",
            ".copy {",
            "  border: 1px solid var(--rule); background: transparent; border-radius: 4px;",
            "  padding: 4px 9px; font-size: 12px; color: var(--muted); cursor: pointer;",
            "  min-width: 58px; margin-top: 3px;",
            "}",
            ".copy:hover { color: var(--ink); }",
            ".copy.done { color: var(--cat-image); border-color: var(--cat-image); }",
            "",
            "mark { background: var(--accent-soft); color: inherit; border-radius: 2px; box-shadow: 0 0 0 1px var(--accent-soft); }",
            "",
            ".empty { padding: 48px 8px; max-width: 460px; }",
            ".empty h2 { margin: 0 0 6px; font-size: 18px; }",
            ".empty p { margin: 0 0 14px; color: var(--muted); }",
            "",
            "@media (max-width: 900px) {",
            "  .layout { grid-template-columns: 1fr; }",
            "  .filters { position: static; max-height: none; padding: 16px 20px 0; display: flex; flex-wrap: wrap; gap: 0 32px; }",
            "  .fields { padding: 12px 20px 48px; }",
            "  .field { grid-template-columns: 1fr; gap: 10px; }",
            "  .opt { grid-template-columns: 1fr auto; }",
            "  .opt .label { grid-column: 1 / -1; padding-top: 0; }",
            "  .masthead, .toolbar { padding-left: 20px; padding-right: 20px; }",
            "}",
            "@media print {",
            "  .toolbar, .filters, .copy { display: none; }",
            "  .layout { display: block; }",
            "  .value { max-height: none; }",
            "}",
            ".meta { margin-top: 4px; font-size: 13px; color: var(--muted); line-height: 1.45; }",
            ".meta div { overflow-wrap: anywhere; }",
            ".none { font-size: 14px; color: var(--muted); padding-top: 4px; }",
            ".opt .label .order { font-variant-numeric: tabular-nums; }",
            "</style>",
            "</head>",
            "<body>",
            "<header class=\"masthead\">",
            "  <h1 id=\"title\"></h1>",
            "  <p id=\"subtitle\"></p>",
            "</header>",
            "",
            "<div class=\"toolbar\">",
            "  <label class=\"search\">",
            "    <svg viewBox=\"0 0 16 16\" fill=\"none\" stroke=\"currentColor\" stroke-width=\"1.6\" aria-hidden=\"true\"><circle cx=\"7\" cy=\"7\" r=\"5\"/><path d=\"M11 11l3.5 3.5\"/></svg>",
            "    <input id=\"q\" type=\"search\" placeholder=\"Search paragraph styles\" autocomplete=\"off\" aria-label=\"Search paragraph styles\">",
            "  </label>",
            "  <div class=\"count\" id=\"count\" aria-live=\"polite\"></div>",
            "</div>",
            "",
            "<div class=\"layout\">",
            "  <aside class=\"filters\" aria-label=\"Filters\">",
            "    <fieldset>",
            "      <legend>GREP styles</legend>",
            "      <div class=\"segmented\" id=\"hasgrep\">",
            "        <button type=\"button\" data-v=\"all\" aria-pressed=\"true\">All</button>",
            "        <button type=\"button\" data-v=\"with\" aria-pressed=\"false\">With</button>",
            "        <button type=\"button\" data-v=\"without\" aria-pressed=\"false\">Without</button>",
            "      </div>",
            "    </fieldset>",
            "    <fieldset>",
            "      <legend>Uses character style</legend>",
            "      <div id=\"charlist\"></div>",
            "    </fieldset>",
            "    <fieldset>",
            "      <legend>Search</legend>",
            "      <label class=\"check\"><input type=\"checkbox\" id=\"searchValues\"> Include expressions and character styles</label>",
            "    </fieldset>",
            "    <button type=\"button\" class=\"clear\" id=\"clearAll\">Clear filters</button>",
            "  </aside>",
            "",
            "  <main class=\"fields\" id=\"styles\"></main>",
            "</div>",
            "",
            "<script>",
            "var REPORT = /*__REPORT_DATA__*/null;",
            "",
            "(function () {",
            "  var PALETTE = [\"cleansing\", \"image\", \"custom\", \"hyperlink\", \"text\", \"6\"];",
            "  var data = REPORT || { document: \"Sample\", generated: \"\", styles: [] };",
            "  var state = { q: \"\", hasgrep: \"all\", chars: {}, searchValues: false };",
            "",
            "  var el = function (id) { return document.getElementById(id); };",
            "  var listEl = el(\"styles\");",
            "",
            "  // Stable stripe color per character style, in order of first appearance",
            "  var colorOf = {}, nextColor = 0, charCounts = {}, charOrder = [];",
            "  data.styles.forEach(function (s) {",
            "    var seen = {};",
            "    s.greps.forEach(function (g) {",
            "      if (!colorOf.hasOwnProperty(g.charStyle)) {",
            "        colorOf[g.charStyle] = \"var(--cat-\" + PALETTE[nextColor++ % PALETTE.length] + \")\";",
            "        charOrder.push(g.charStyle);",
            "        charCounts[g.charStyle] = 0;",
            "      }",
            "      if (!seen[g.charStyle]) { seen[g.charStyle] = true; charCounts[g.charStyle]++; }",
            "    });",
            "  });",
            "",
            "  el(\"title\").textContent = \"\";",
            "  el(\"title\").appendChild(document.createTextNode(data.document + \" \"));",
            "  var t2 = document.createElement(\"span\"); t2.textContent = \"GREP styles\"; el(\"title\").appendChild(t2);",
            "  document.title = data.document + \" GREP styles\";",
            "  var greps = 0; data.styles.forEach(function (s) { greps += s.greps.length; });",
            "  var sub = [data.styles.length + \" paragraph style\" + (data.styles.length === 1 ? \"\" : \"s\") + \" with \" + greps + \" GREP style\" + (greps === 1 ? \"\" : \"s\") + \".\"];",
            "  if (data.generated) sub.push(\"Generated \" + data.generated + \".\");",
            "  el(\"subtitle\").textContent = sub.join(\" \");",
            "",
            "  // Character style filter list",
            "  var charList = el(\"charlist\");",
            "  if (!charOrder.length) {",
            "    var none = document.createElement(\"div\"); none.className = \"none\"; none.textContent = \"No GREP styles in this report.\";",
            "    charList.appendChild(none);",
            "  }",
            "  charOrder.slice().sort(function (a, b) { return a.toLowerCase() < b.toLowerCase() ? -1 : 1; }).forEach(function (c) {",
            "    var lab = document.createElement(\"label\"); lab.className = \"check\";",
            "    var cb = document.createElement(\"input\"); cb.type = \"checkbox\"; cb.value = c;",
            "    cb.addEventListener(\"change\", function () { if (cb.checked) state.chars[c] = true; else delete state.chars[c]; render(); });",
            "    var sw = document.createElement(\"span\"); sw.className = \"swatch\"; sw.style.background = colorOf[c];",
            "    var n = document.createElement(\"span\"); n.className = \"n\"; n.textContent = charCounts[c];",
            "    lab.appendChild(cb); lab.appendChild(sw); lab.appendChild(document.createTextNode(c)); lab.appendChild(n);",
            "    charList.appendChild(lab);",
            "  });",
            "",
            "  function highlight(parent, text, q) {",
            "    if (!q) { parent.textContent = text; return; }",
            "    var lower = text.toLowerCase(), i = 0, j;",
            "    while ((j = lower.indexOf(q, i)) !== -1) {",
            "      if (j > i) parent.appendChild(document.createTextNode(text.slice(i, j)));",
            "      var m = document.createElement(\"mark\"); m.textContent = text.slice(j, j + q.length); parent.appendChild(m);",
            "      i = j + q.length;",
            "    }",
            "    if (i < text.length) parent.appendChild(document.createTextNode(text.slice(i)));",
            "  }",
            "",
            "  function copyText(text, btn) {",
            "    function ok() { btn.textContent = \"Copied\"; btn.classList.add(\"done\"); setTimeout(function () { btn.textContent = \"Copy\"; btn.classList.remove(\"done\"); }, 1400); }",
            "    function fallback() {",
            "      var ta = document.createElement(\"textarea\"); ta.value = text; ta.style.position = \"fixed\"; ta.style.opacity = \"0\";",
            "      document.body.appendChild(ta); ta.select();",
            "      try { document.execCommand(\"copy\"); ok(); } catch (e) {}",
            "      document.body.removeChild(ta);",
            "    }",
            "    if (navigator.clipboard && navigator.clipboard.writeText) navigator.clipboard.writeText(text).then(ok, fallback);",
            "    else fallback();",
            "  }",
            "",
            "  function matches(s) {",
            "    if (state.hasgrep === \"with\" && !s.greps.length) return false;",
            "    if (state.hasgrep === \"without\" && s.greps.length) return false;",
            "    if (Object.keys(state.chars).length) {",
            "      if (!s.greps.some(function (g) { return state.chars[g.charStyle]; })) return false;",
            "    }",
            "    if (state.q) {",
            "      if (s.name.toLowerCase().indexOf(state.q) !== -1) return true;",
            "      if (state.searchValues) {",
            "        return s.greps.some(function (g) {",
            "          return g.expression.toLowerCase().indexOf(state.q) !== -1 || g.charStyle.toLowerCase().indexOf(state.q) !== -1;",
            "        });",
            "      }",
            "      return false;",
            "    }",
            "    return true;",
            "  }",
            "",
            "  function render() {",
            "    listEl.innerHTML = \"\";",
            "    var shown = 0, frag = document.createDocumentFragment();",
            "    var vq = state.searchValues ? state.q : \"\";",
            "",
            "    data.styles.forEach(function (s) {",
            "      if (!matches(s)) return;",
            "      shown++;",
            "",
            "      var row = document.createElement(\"section\"); row.className = \"field\";",
            "      var head = document.createElement(\"div\");",
            "      var h = document.createElement(\"h2\"); highlight(h, s.name, state.q);",
            "      var meta = document.createElement(\"div\"); meta.className = \"meta\";",
            "      [[\"Based on \", s.basedOn], [\"\", s.font]].forEach(function (m) {",
            "        var d = document.createElement(\"div\"); d.textContent = m[0] + m[1]; meta.appendChild(d);",
            "      });",
            "      head.appendChild(h); head.appendChild(meta);",
            "",
            "      var opts = document.createElement(\"div\"); opts.className = \"opts\";",
            "      if (!s.greps.length) {",
            "        var n = document.createElement(\"div\"); n.className = \"none\"; n.textContent = \"No GREP styles applied.\";",
            "        opts.appendChild(n);",
            "      }",
            "      s.greps.forEach(function (g, i) {",
            "        var r = document.createElement(\"div\"); r.className = \"opt\";",
            "        r.style.setProperty(\"--cat\", colorOf[g.charStyle]);",
            "        var l = document.createElement(\"div\"); l.className = \"label\";",
            "        highlight(l, g.charStyle, vq);",
            "        var em = document.createElement(\"em\"); em.className = \"order\"; em.textContent = \"GREP style \" + (i + 1) + \" of \" + s.greps.length;",
            "        l.appendChild(em);",
            "        var v = document.createElement(\"pre\"); v.className = \"value\";",
            "        highlight(v, g.expression, vq);",
            "        var b = document.createElement(\"button\"); b.type = \"button\"; b.className = \"copy\"; b.textContent = \"Copy\";",
            "        b.setAttribute(\"aria-label\", \"Copy GREP expression \" + (i + 1) + \" for \" + s.name);",
            "        b.addEventListener(\"click\", function () { copyText(g.expression, b); });",
            "        r.appendChild(l); r.appendChild(v); r.appendChild(b);",
            "        opts.appendChild(r);",
            "      });",
            "",
            "      row.appendChild(head); row.appendChild(opts);",
            "      frag.appendChild(row);",
            "    });",
            "",
            "    if (shown === 0) {",
            "      var e = document.createElement(\"div\"); e.className = \"empty\";",
            "      var eh = document.createElement(\"h2\"); eh.textContent = \"No paragraph styles match\";",
            "      var ep = document.createElement(\"p\"); ep.textContent = \"Nothing matches the current search and filters.\";",
            "      var eb = document.createElement(\"button\"); eb.type = \"button\"; eb.className = \"clear\"; eb.textContent = \"Clear filters\";",
            "      eb.addEventListener(\"click\", clearAll);",
            "      e.appendChild(eh); e.appendChild(ep); e.appendChild(eb);",
            "      frag.appendChild(e);",
            "    }",
            "",
            "    listEl.appendChild(frag);",
            "    var c = el(\"count\"); c.innerHTML = \"\";",
            "    var s1 = document.createElement(\"strong\"); s1.textContent = shown;",
            "    c.appendChild(document.createTextNode(\"Showing \")); c.appendChild(s1);",
            "    c.appendChild(document.createTextNode(\" of \" + data.styles.length + \" styles\"));",
            "  }",
            "",
            "  function setHasGrep(v) {",
            "    state.hasgrep = v;",
            "    Array.prototype.forEach.call(el(\"hasgrep\").querySelectorAll(\"button\"), function (b) { b.setAttribute(\"aria-pressed\", b.getAttribute(\"data-v\") === v ? \"true\" : \"false\"); });",
            "  }",
            "  function clearAll() {",
            "    state.q = \"\"; state.chars = {}; state.searchValues = false;",
            "    el(\"q\").value = \"\"; el(\"searchValues\").checked = false;",
            "    el(\"q\").placeholder = \"Search paragraph styles\";",
            "    Array.prototype.forEach.call(charList.querySelectorAll(\"input\"), function (i) { i.checked = false; });",
            "    setHasGrep(\"all\");",
            "    render();",
            "  }",
            "",
            "  el(\"q\").addEventListener(\"input\", function () { state.q = this.value.trim().toLowerCase(); render(); });",
            "  el(\"searchValues\").addEventListener(\"change\", function () {",
            "    state.searchValues = this.checked;",
            "    el(\"q\").placeholder = this.checked ? \"Search styles, expressions and character styles\" : \"Search paragraph styles\";",
            "    render();",
            "  });",
            "  el(\"hasgrep\").addEventListener(\"click\", function (e) { var b = e.target.closest(\"button\"); if (!b) return; setHasGrep(b.getAttribute(\"data-v\")); render(); });",
            "  el(\"clearAll\").addEventListener(\"click\", clearAll);",
            "  document.addEventListener(\"keydown\", function (e) {",
            "    if (e.key === \"/\" && document.activeElement !== el(\"q\")) { e.preventDefault(); el(\"q\").focus(); }",
            "  });",
            "",
            "  render();",
            "})();",
            "</script>",
            "</body>",
            "</html>"
        ].join('\n');
    }

}());
