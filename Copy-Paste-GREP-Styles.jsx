#target 'indesign'

//==========================================================================================================================================================//
/*

    Copy GREP Styles Between Paragraph Styles In A Document

    Pick a source paragraph style (only styles that have GREP styles are listed), choose which of its
    GREP styles to copy, then choose the paragraph styles to paste them into.

    Author:   Jeremy Howard
    Email:    howarddesigns@live.com
    LinkedIn: https://www.linkedin.com/in/howarddesigns/

*/
//==========================================================================================================================================================//

(function () {

    var SCRIPT_TITLE = 'Copy GREP Styles';

    if (app.documents.length === 0) {
        alert('Please open a document before running this script.');
        return;
    }

    var doc = app.activeDocument;

    //-- [No Paragraph Style] is always the first root style. Matching by id works in every language.
    var noStyleId = doc.paragraphStyles[0].id;

    var allStyles = doc.allParagraphStyles;
    var styles = [];   //-- { ref, id, name, grepCount }
    for (var i = 0; i < allStyles.length; i++) {
        if (allStyles[i].id === noStyleId) { continue; }
        styles.push({
            ref:       allStyles[i],
            id:        allStyles[i].id,
            name:      displayName(allStyles[i]),
            grepCount: allStyles[i].nestedGrepStyles.length
        });
    }

    var sources = [];
    for (var s = 0; s < styles.length; s++) {
        if (styles[s].grepCount > 0) { sources.push(styles[s]); }
    }

    if (sources.length === 0) {
        alert('Nothing to Copy!\r\rNo paragraph styles in this document have GREP styles.', SCRIPT_TITLE);
        return;
    }
    if (styles.length < 2) {
        alert('Nothing to Copy Into!\r\rThis document needs at least two paragraph styles.', SCRIPT_TITLE);
        return;
    }

    var choice = showDialog();
    if (!choice) { return; }

    //-- Apply as one undoable step
    var result = null;
    app.doScript(function () {
        result = copyGrepStyles(choice.rules, choice.targets, choice.replace);
    }, ScriptLanguage.JAVASCRIPT, undefined, UndoModes.ENTIRE_SCRIPT, 'Copy GREP Styles');

    reportResult(result, choice);


    //=============================================================================================
    //  Dialog
    //=============================================================================================

    //-- Returns { source, rules:[{expression, charStyle}], targets:[style], replace:bool } or null
    function showDialog() {
        var current = null;           //-- selected source entry
        var chosenRules = [];         //-- captured on Copy, before the dialog closes
        var targetSel = {};           //-- style id -> true; survives target searches
        var busy = false;

        var w = new Window('dialog', SCRIPT_TITLE, undefined, {resizeable: true});
        w.orientation = 'column';
        w.alignChildren = ['fill', 'fill'];
        w.margins = 16;
        w.spacing = 12;

        var cols = w.add('group');
        cols.orientation = 'row';
        cols.alignChildren = ['fill', 'fill'];
        cols.spacing = 16;

        //-- Left: source style and its rules
        var left = cols.add('panel', undefined, 'Copy from');
        left.orientation = 'column';
        left.alignChildren = ['fill', 'top'];
        left.margins = [14, 20, 14, 14];
        left.spacing = 6;

        left.add('statictext', undefined, 'Paragraph styles with GREP styles:');
        var sourceList = left.add('listbox', undefined, [], {multiselect: false});
        sourceList.preferredSize = [360, 170];

        left.add('statictext', undefined, 'GREP styles to copy (Shift or Cmd/Ctrl-click to choose):');
        var rulesList = left.add('listbox', undefined, [], {
            multiselect:     true,
            numberOfColumns: 2,
            showHeaders:     true,
            columnTitles:    ['Character Style', 'GREP Expression'],
            columnWidths:    [130, 220]
        });
        rulesList.preferredSize = [360, 190];

        var ruleBtns = left.add('group');
        ruleBtns.alignment = ['left', 'top'];
        var allRulesBtn = ruleBtns.add('button', undefined, 'Select All');
        var noRulesBtn  = ruleBtns.add('button', undefined, 'Select None');

        //-- Right: targets
        var right = cols.add('panel', undefined, 'Paste into');
        right.orientation = 'column';
        right.alignChildren = ['fill', 'top'];
        right.margins = [14, 20, 14, 14];
        right.spacing = 6;

        var search = right.add('edittext', undefined, '');
        search.helpTip = 'Type to filter the paragraph styles. Not case sensitive.';
        var targetList = right.add('listbox', undefined, [], {multiselect: true});
        targetList.preferredSize = [300, 370];
        targetList.helpTip = 'Shift or Cmd/Ctrl-click to choose several styles.';

        var targetBtns = right.add('group');
        targetBtns.alignment = ['left', 'top'];
        var allShownBtn = targetBtns.add('button', undefined, 'Select All Shown');
        var clearBtn    = targetBtns.add('button', undefined, 'Clear');

        //-- Options
        var opts = w.add('panel', undefined, 'If a paragraph style already has GREP styles');
        opts.orientation = 'column';
        opts.alignChildren = ['left', 'top'];
        opts.margins = [14, 20, 14, 12];
        opts.spacing = 4;
        var addMode     = opts.add('radiobutton', undefined, 'Keep them, and skip any rule it already has');
        var replaceMode = opts.add('radiobutton', undefined, 'Replace them with the copied rules');
        addMode.value = true;

        var status = w.add('statictext', undefined, '', {justify: 'center'});
        status.alignment = ['fill', 'bottom'];

        var btns = w.add('group');
        btns.alignment = ['right', 'bottom'];
        var cancelBtn = btns.add('button', undefined, 'Cancel', {name: 'cancel'});
        var copyBtn   = btns.add('button', undefined, 'Copy GREP Styles', {name: 'ok'});

        //-- Populate sources
        for (var i = 0; i < sources.length; i++) {
            var it = sourceList.add('item', sources[i].name + '  (' + sources[i].grepCount + ')');
            it.entry = sources[i];
        }

        //-- Behavior

        function showRules() {
            busy = true;
            rulesList.removeAll();
            if (current) {
                var rules = current.ref.nestedGrepStyles;
                for (var r = 0; r < rules.length; r++) {
                    var row = rulesList.add('item', charStyleName(rules[r].appliedCharacterStyle));
                    row.subItems[0].text = String(rules[r].grepExpression);
                    row.ruleIndex = r;
                }
                selectAllRules(true);
            }
            busy = false;
        }

        function selectAllRules(on) {
            busy = true;
            rulesList.selection = null;
            if (on) {
                var all = [];
                for (var r = 0; r < rulesList.items.length; r++) { all.push(r); }
                if (all.length) { rulesList.selection = all; }
            }
            busy = false;
            updateStatus();
        }

        function showTargets() {
            busy = true;
            targetList.removeAll();
            var q = search.text.toLowerCase();
            var toSelect = [];
            for (var t = 0; t < styles.length; t++) {
                var st = styles[t];
                if (current && st.id === current.id) { continue; }
                if (q && st.name.toLowerCase().indexOf(q) === -1) { continue; }
                var label = st.name + (st.grepCount ? '  (' + st.grepCount + ' GREP)' : '');
                var item = targetList.add('item', label);
                item.entry = st;
                if (targetSel[st.id]) { toSelect.push(targetList.items.length - 1); }
            }
            if (toSelect.length) { targetList.selection = toSelect; }
            busy = false;
            updateStatus();
        }

        function selectedRules() {
            var out = [];
            if (!current || !rulesList.selection) { return out; }
            var sel = rulesList.selection;
            if (!(sel instanceof Array)) { sel = [sel]; }
            var rules = current.ref.nestedGrepStyles;
            for (var r = 0; r < sel.length; r++) {
                var g = rules[sel[r].ruleIndex];
                out.push({ index: sel[r].ruleIndex, expression: g.grepExpression, charStyle: g.appliedCharacterStyle });
            }
            out.sort(function (a, b) { return a.index - b.index; }); //-- keep the source's order
            return out;
        }

        function selectedTargets() {
            var out = [];
            for (var t = 0; t < styles.length; t++) {
                if (targetSel[styles[t].id] && (!current || styles[t].id !== current.id)) { out.push(styles[t]); }
            }
            return out;
        }

        function updateStatus() {
            var nRules = current && rulesList.selection ? (rulesList.selection.length || 1) : 0;
            var targets = selectedTargets();
            var hidden = 0;
            for (var t = 0; t < targets.length; t++) {
                var visible = false;
                for (var v = 0; v < targetList.items.length; v++) {
                    if (targetList.items[v].entry.id === targets[t].id) { visible = true; break; }
                }
                if (!visible) { hidden++; }
            }

            var text;
            if (!current)                 { text = 'Choose a paragraph style to copy from.'; }
            else if (!nRules)             { text = 'Choose at least one GREP style to copy.'; }
            else if (!targets.length)     { text = 'Choose at least one paragraph style to paste into.'; }
            else {
                text = 'Copy ' + nRules + ' GREP style' + plural(nRules) + ' into ' +
                       targets.length + ' paragraph style' + plural(targets.length) + '.';
                if (hidden) { text += '  (' + hidden + ' selected but hidden by the search)'; }
            }
            status.text = text;
            copyBtn.enabled = !!(current && nRules && targets.length);
        }

        sourceList.onChange = function () {
            if (busy) { return; }
            current = sourceList.selection ? sourceList.selection.entry : null;
            if (current) { delete targetSel[current.id]; }
            showRules();
            showTargets();
        };

        rulesList.onChange = function () { if (!busy) { updateStatus(); } };

        targetList.onChange = function () {
            if (busy) { return; }
            //-- Update the model for visible items only; hidden selections are kept
            for (var v = 0; v < targetList.items.length; v++) {
                var item = targetList.items[v];
                if (item.selected) { targetSel[item.entry.id] = true; }
                else { delete targetSel[item.entry.id]; }
            }
            updateStatus();
        };

        search.onChanging = showTargets;
        allRulesBtn.onClick = function () { selectAllRules(true); };
        noRulesBtn.onClick  = function () { selectAllRules(false); };

        allShownBtn.onClick = function () {
            for (var v = 0; v < targetList.items.length; v++) { targetSel[targetList.items[v].entry.id] = true; }
            showTargets();
        };
        clearBtn.onClick = function () { targetSel = {}; showTargets(); };

        cancelBtn.onClick = function () { w.close(2); };
        copyBtn.onClick = function () {
            if (replaceMode.value) {
                var n = selectedTargets().length;
                if (!confirm('Replace GREP styles?\r\rAny existing GREP styles in the ' + n + ' selected paragraph style' + plural(n) +
                             ' will be removed and replaced with the copied rules.\r\rYou can undo this with Edit > Undo.', false, SCRIPT_TITLE)) {
                    return;
                }
            }
            //-- Read the rule selection now, while the dialog still exists
            chosenRules = selectedRules();
            w.close(1);
        };

        w.onResizing = w.onResize = function () { this.layout.resize(); };

        //-- Start with the first source selected
        sourceList.selection = 0;
        if (!current) { sourceList.onChange(); }
        w.onShow = function () { search.active = true; };

        if (w.show() !== 1) { return null; }

        var targets = selectedTargets(), refs = [];
        for (var t = 0; t < targets.length; t++) { refs.push(targets[t]); }

        return { source: current, rules: chosenRules, targets: refs, replace: replaceMode.value };
    }


    //=============================================================================================
    //  Copy
    //=============================================================================================

    function copyGrepStyles(rules, targets, replace) {
        var res = { added: 0, skipped: 0, removed: 0, touched: 0, failed: [] };

        for (var t = 0; t < targets.length; t++) {
            var target = targets[t].ref;
            var addedHere = 0;

            try {
                if (replace) {
                    var existing = target.nestedGrepStyles;
                    for (var x = existing.length - 1; x >= 0; x--) {
                        existing[x].remove();
                        res.removed++;
                    }
                }

                for (var r = 0; r < rules.length; r++) {
                    if (!replace && hasRule(target, rules[r])) {
                        res.skipped++;
                        continue;
                    }
                    target.nestedGrepStyles.add({
                        grepExpression:        rules[r].expression,
                        appliedCharacterStyle: rules[r].charStyle
                    });
                    res.added++;
                    addedHere++;
                }
            } catch (e) {
                res.failed.push(targets[t].name + ': ' + e.message);
            }

            if (addedHere > 0 || replace) { res.touched++; }
        }
        return res;
    }

    //-- Same expression and same character style (compared by id)
    function hasRule(style, rule) {
        var existing = style.nestedGrepStyles;
        for (var i = 0; i < existing.length; i++) {
            if (existing[i].grepExpression === rule.expression &&
                existing[i].appliedCharacterStyle.id === rule.charStyle.id) {
                return true;
            }
        }
        return false;
    }

    function reportResult(res, choice) {
        if (!res) { return; }

        var lines = [];
        if (res.added === 0 && !choice.replace) {
            lines.push('No GREP styles were added. Every selected paragraph style already had ' +
                       (choice.rules.length === 1 ? 'this rule.' : 'these rules.'));
        } else {
            lines.push('Added ' + res.added + ' GREP style' + plural(res.added) + ' to ' +
                       res.touched + ' paragraph style' + plural(res.touched) + '.');
            if (res.skipped) { lines.push(res.skipped + ' already present and skipped.'); }
            if (res.removed) { lines.push(res.removed + ' existing GREP style' + plural(res.removed) + ' replaced.'); }
        }
        if (res.failed.length) {
            lines.push('');
            lines.push('These paragraph styles couldn\'t be updated:');
            lines.push(res.failed.join('\r'));
        }

        alert((res.failed.length ? 'Finished With Errors!' : 'Done!') + '\r\r' + lines.join('\r'), SCRIPT_TITLE);
    }


    //=============================================================================================
    //  Helpers
    //=============================================================================================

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

    function charStyleName(cs) {
        try {
            var parts = [cs.name];
            var p = cs.parent;
            while (p && p.constructor.name === 'CharacterStyleGroup') {
                parts.unshift(p.name);
                p = p.parent;
            }
            return parts.join(' / ');
        } catch (e) {
            return '[None]';
        }
    }

    function plural(n) { return n === 1 ? '' : 's'; }

}());
