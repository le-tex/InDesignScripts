/*
 * page-endnotes.jsx
 *
 * Converts all footnotes of the active InDesign document into native endnotes.
 * The endnote story is threaded through one frame per page, placed at a
 * configurable position/size (relative to the top-left corner of each page)
 * and formatted with a configurable object style.
 *
 * Options (dialog):
 *  - X, Y, width, height of the endnote frame (document ruler units, a unit
 *    suffix like "12mm" or "30pt" may be typed explicitly)
 *  - object style of the endnote frame
 *  - character style of the endnote references and paragraph style of the
 *    endnote text; both are stored in the document endnote options, so
 *    InDesign applies them automatically to endnotes added later
 *  - whether local formatting overrides are cleared when the endnote
 *    paragraph style is applied (moved text keeps its character formatting
 *    otherwise, which shows as style overrides)
 *  - start number of the endnote numbering
 *  - mark the first note with a special character (default "*"). This note
 *    becomes a static paragraph at the beginning of the endnote story and does
 *    not consume a number; the first real endnote receives the start number.
 *    All real endnotes are numbered automatically by InDesign. If InDesign
 *    refuses text outside endnotes in the endnote story, the note is placed
 *    in a separate frame above the endnote frame instead.
 *
 * Caveats:
 *  - The endnote story is one continuous thread. Endnotes fill the frames in
 *    order, so an endnote is not guaranteed to appear on the page of its
 *    reference.
 *  - The static first note is not managed by InDesign. Do not delete its
 *    reference, it will not be removed automatically. On re-runs an existing
 *    marked note is detected via a label and kept; no further note is marked.
 *  - Footnotes inside table cells are not converted.
 *
 * PDF/UA note: InDesign/MadeToTag export the link annotations on endnote
 * references with a whitespace-only /Contents entry (PAC warning). This
 * cannot be repaired from within InDesign (the annotations only exist after
 * PDF export) nor with Acrobat JavaScript (no access to link /Contents).
 * Drag the exported PDF onto fix-link-contents.bat (fix_link_contents.py).
 *
 * Requires InDesign CC 2018 (13.0) or later.
 *
 * Authors: Martin Kraetke (@mkraetke), Claude, Kimi
 */

#target indesign

(function () {

    var SCRIPT_NAME = "page-endnotes";
    var LABEL_KEY = "ltxpend.settings";
    var STAR_LABEL = "ltxpend.star";
    var MIN_VERSION = 13;
    var STAR_GAP_PT = 6;
    var MIN_FRAME_HEIGHT_PT = 12;
    var SCRIPT_VERSION = "v0.1";

    // ------------------------------------------------------------------
    // Localization
    // ------------------------------------------------------------------

    var STRINGS = {
        en: {
            title: "le-tex: page endnotes " + SCRIPT_VERSION,
            frameGroup: "Endnote frame",
            x: "X:",
            y: "Y:",
            width: "Width:",
            height: "Height:",
            objectStyle: "Object style:",
            stylesGroup: "Styles",
            referenceStyle: "Reference character style:",
            noteStyle: "Endnote paragraph style:",
            clearOverrides: "Clear local formatting overrides",
            numberingGroup: "Numbering",
            startAt: "Start endnote numbering at:",
            manualFirst: "Mark first note with special character",
            specialChar: "Character:",
            ok: "OK",
            cancel: "Cancel",
            errVersion: "This script requires InDesign CC 2018 (13.0) or later.",
            errNoDoc: "Please open a document first.",
            errNoFootnotes: "The document does not contain any footnotes.",
            errNumber: "Please enter a valid number for \"%1\".",
            errPositive: "Width and height must be greater than zero.",
            errStart: "The start number must be a whole number of 1 or higher.",
            errChar: "Please enter a special character.",
            errEndnotes: "Endnotes could not be created. Does this InDesign version support endnotes?",
            confirmExisting: "The document already contains %1 endnote(s). Their story will be re-threaded into the configured frames and the numbering may change. Continue?",
            done: "%1 footnote(s) converted to endnotes.\n%2 endnote frame(s) created.",
            doneStar: "The first note was marked with \"%1\".",
            emptyRemoved: "%1 empty endnote frame(s) removed.",
            starKept: "A note marked with a special character already exists and was kept; no new note was marked.",
            starInFrame: "It could not be added to the endnote story and was placed in a separate frame.",
            overset: "Warning: the endnote story is overset. Increase the frame height or add pages.",
            starOverset: "Warning: the frame of the marked note is overset.",
            warnLossy: "Warning: at least one note could only be inserted as plain text; its formatting was lost.",
            errFrame: "An endnote frame could not be created. Check for locked layers or page items.",
            confirmFrameBounds: "The frame exceeds the bounds of at least one page. Place it anyway?",
            warnStart: "Warning: the start number %1 could not be set. Please set it under Type > Document Endnote Options.",
            error: "An error occurred:\n%1 (line %2)",
            undo: "Convert footnotes to endnotes"
        },
        de: {
            title: "le-tex: Seiten-Endnoten " + SCRIPT_VERSION,
            frameGroup: "Endnotenrahmen",
            x: "X:",
            y: "Y:",
            width: "Breite:",
            height: "H\u00F6he:",
            objectStyle: "Objektformat:",
            stylesGroup: "Formate",
            referenceStyle: "Zeichenformat Verweis:",
            noteStyle: "Absatzformat Endnote:",
            clearOverrides: "Lokale Format\u00FCberschreibungen entfernen",
            numberingGroup: "Nummerierung",
            startAt: "Endnotennummerierung beginnen bei:",
            manualFirst: "Erste Anmerkung mit Sonderzeichen markieren",
            specialChar: "Zeichen:",
            ok: "OK",
            cancel: "Abbrechen",
            errVersion: "Dieses Skript ben\u00F6tigt InDesign CC 2018 (13.0) oder neuer.",
            errNoDoc: "Bitte \u00F6ffnen Sie zuerst ein Dokument.",
            errNoFootnotes: "Das Dokument enth\u00E4lt keine Fu\u00DFnoten.",
            errNumber: "Bitte geben Sie f\u00FCr \u201E%1\u201C eine g\u00FCltige Zahl ein.",
            errPositive: "Breite und H\u00F6he m\u00FCssen gr\u00F6\u00DFer als null sein.",
            errStart: "Die Startnummer muss eine ganze Zahl ab 1 sein.",
            errChar: "Bitte geben Sie ein Sonderzeichen ein.",
            errEndnotes: "Endnoten konnten nicht erzeugt werden. Unterst\u00FCtzt diese InDesign-Version Endnoten?",
            confirmExisting: "Das Dokument enth\u00E4lt bereits %1 Endnote(n). Der Endnotentext wird neu verkettet und die Nummerierung kann sich \u00E4ndern. Fortfahren?",
            done: "%1 Fu\u00DFnote(n) in Endnoten umgewandelt.\n%2 Endnotenrahmen erstellt.",
            doneStar: "Die erste Anmerkung wurde mit \u201E%1\u201C markiert.",
            emptyRemoved: "%1 leere(r) Endnotenrahmen entfernt.",
            starKept: "Eine mit Sonderzeichen markierte Anmerkung ist bereits vorhanden und wurde beibehalten; keine neue Anmerkung wurde markiert.",
            starInFrame: "Sie konnte nicht in den Endnotentext eingef\u00FCgt werden und steht in einem eigenen Rahmen.",
            overset: "Warnung: Der Endnotentext ist \u00FCbersatzt. Vergr\u00F6\u00DFern Sie die Rahmenh\u00F6he oder f\u00FCgen Sie Seiten hinzu.",
            starOverset: "Warnung: Der Rahmen der markierten Anmerkung ist \u00FCbersatzt.",
            warnLossy: "Warnung: Mindestens eine Anmerkung konnte nur als unformatierter Text eingef\u00FCgt werden.",
            errFrame: "Ein Endnotenrahmen konnte nicht erstellt werden. Pr\u00FCfen Sie gesperrte Ebenen oder Objekte.",
            confirmFrameBounds: "Der Endnotenrahmen ragt auf mindestens einer Seite \u00FCber den Seitenrand hinaus. Trotzdem platzieren?",
            warnStart: "Warnung: Die Startnummer %1 konnte nicht gesetzt werden. Bitte unter Schrift > Endnotenoptionen f\u00FCr Dokument einstellen.",
            error: "Ein Fehler ist aufgetreten:\n%1 (Zeile %2)",
            undo: "Fu\u00DFnoten in Endnoten umwandeln"
        }
    };

    var LOCALE_MAP = [
        ["GERMAN_LOCALE", "de"],
        ["ENGLISH_LOCALE", "en"],
        ["INTERNATIONAL_ENGLISH_LOCALE", "en"]
    ];

    function detectLanguage() {
        var code = null, i;
        try {
            for (i = 0; i < LOCALE_MAP.length; i++) {
                if (Locale[LOCALE_MAP[i][0]] !== undefined && app.locale == Locale[LOCALE_MAP[i][0]]) {
                    code = LOCALE_MAP[i][1];
                    break;
                }
            }
        } catch (e) {}
        if (!code) {
            code = String($.locale || "en").substr(0, 2).toLowerCase();
        }
        return STRINGS[code] ? code : "en";
    }

    var LANG = detectLanguage();

    function L(key) {
        var s = STRINGS[LANG][key];
        if (s === undefined) s = STRINGS.en[key];
        for (var i = 1; i < arguments.length; i++) {
            s = s.split("%" + i).join(String(arguments[i]));
        }
        return s;
    }

    // ------------------------------------------------------------------
    // Units
    // ------------------------------------------------------------------

    var UNIT_SUFFIX_TO_PT = {
        pt: 1, p: 12, pc: 12, "in": 72, "\"": 72, mm: 72 / 25.4, cm: 72 / 2.54,
        c: 12.7878, ci: 12.7878, ag: 5.142857, px: 1, q: 72 / 25.4 / 4, h: 72 / 25.4 / 4
    };

    function measurementUnitInfo(unitEnum) {
        var table = [
            ["POINTS", "pt", 1],
            ["PICAS", "p", 12],
            ["INCHES", "in", 72],
            ["INCHES_DECIMAL", "in", 72],
            ["MILLIMETERS", "mm", 72 / 25.4],
            ["CENTIMETERS", "cm", 72 / 2.54],
            ["CICEROS", "c", 12.7878],
            ["AGATES", "ag", 5.142857],
            ["PIXELS", "px", 1],
            ["Q", "q", 72 / 25.4 / 4],
            ["HA", "h", 72 / 25.4 / 4]
        ];
        for (var i = 0; i < table.length; i++) {
            try {
                if (MeasurementUnits[table[i][0]] !== undefined && unitEnum == MeasurementUnits[table[i][0]]) {
                    return { suffix: table[i][1], factor: table[i][2] };
                }
            } catch (e) {}
        }
        return { suffix: "pt", factor: 1 };
    }

    /* Parses user input like "12", "12,5", "12 mm" or "3p6" into points. Returns NaN on error. */
    function parseLength(str, unitInfo) {
        var s = String(str).replace(/,/g, ".");
        var m = s.match(/^\s*([+-]?(?:\d+\.?\d*|\.\d+))\s*([a-z"]*)\s*$/i);
        if (m) {
            var value = parseFloat(m[1]);
            var suffix = m[2].toLowerCase();
            if (suffix === "") return value * unitInfo.factor;
            if (UNIT_SUFFIX_TO_PT[suffix] === undefined) return NaN;
            return value * UNIT_SUFFIX_TO_PT[suffix];
        }
        // composite notation: "3p6" = 3 picas 6 points, "2c3" = 2 ciceros 3 points
        m = s.match(/^\s*([+-]?(?:\d+\.?\d*|\.\d+))\s*(p|c)\s*(\d*\.?\d+)\s*$/i);
        if (!m) return NaN;
        var whole = parseFloat(m[1]);
        var frac = parseFloat(m[3]);
        var unitPt = m[2].toLowerCase() === "p" ? 12 : 12.7878;
        return whole * unitPt + (whole < 0 ? -frac : frac);
    }

    function formatNumber(v) {
        var s = String(Math.round(v * 1000) / 1000);
        return LANG === "de" ? s.replace(".", ",") : s;
    }

    function withPoints(doc, fn) {
        var vp = doc.viewPreferences;
        var h = vp.horizontalMeasurementUnits;
        var v = vp.verticalMeasurementUnits;
        vp.horizontalMeasurementUnits = MeasurementUnits.POINTS;
        vp.verticalMeasurementUnits = MeasurementUnits.POINTS;
        try {
            return fn();
        } finally {
            vp.horizontalMeasurementUnits = h;
            vp.verticalMeasurementUnits = v;
        }
    }

    // ------------------------------------------------------------------
    // Settings
    // ------------------------------------------------------------------

    function defaultSettings(doc) {
        return withPoints(doc, function () {
            var page = doc.pages[0];
            var b = page.bounds;
            var mp = page.marginPreferences;
            var pageW = b[3] - b[1];
            var pageH = b[2] - b[0];
            var h = 120;
            var start = sanitizeStartNumber(getEndnoteOption(doc, "start"));
            var refStyle = getEndnoteOption(doc, "markerStyle");
            if (!refStyle || isDefaultStyle(refStyle, doc.characterStyles, 0)) refStyle = doc.footnoteOptions.footnoteMarkerStyle;
            var noteStyle = getEndnoteOption(doc, "textStyle");
            if (!noteStyle || isDefaultStyle(noteStyle, doc.paragraphStyles, 1)) noteStyle = doc.footnoteOptions.footnoteTextStyle;
            return {
                x: mp.left,
                y: pageH - mp.bottom - h,
                w: pageW - mp.left - mp.right,
                h: h,
                objectStyle: "",
                referenceStyle: styleLabel(refStyle),
                noteStyle: styleLabel(noteStyle),
                clearOverrides: true,
                manualFirst: false,
                specialChar: "*",
                startNumber: start
            };
        });
    }

    function loadSettings(doc) {
        var s = defaultSettings(doc);
        var raw = doc.extractLabel(LABEL_KEY) || app.extractLabel(LABEL_KEY);
        if (raw) {
            try { deserializeInto(s, raw); } catch (e) {}
        }
        s.startNumber = sanitizeStartNumber(s.startNumber);
        if (typeof s.specialChar !== "string" || s.specialChar === "") s.specialChar = "*";
        return s;
    }

    function sanitizeStartNumber(v) {
        var n = parseInt(v, 10);
        return (isNaN(n) || n < 1) ? 1 : n;
    }

    /* Settings are stored as "key=value&..." pairs; value types are restored
       from the defaults. (No eval, so a tampered label cannot execute code.
       Labels written by older script versions are ignored.) */
    function serializeSettings(s) {
        var parts = [];
        for (var k in s) {
            if (s.hasOwnProperty(k)) parts.push(encodeURIComponent(k) + "=" + encodeURIComponent(String(s[k])));
        }
        return parts.join("&");
    }

    function deserializeInto(defaults, raw) {
        var pairs = raw.split("&");
        for (var i = 0; i < pairs.length; i++) {
            var eq = pairs[i].indexOf("=");
            if (eq < 1) continue;
            var k = decodeURIComponent(pairs[i].substring(0, eq));
            var v = decodeURIComponent(pairs[i].substring(eq + 1));
            if (!defaults.hasOwnProperty(k)) continue;
            switch (typeof defaults[k]) {
                case "number":
                    var n = parseFloat(v);
                    if (!isNaN(n)) defaults[k] = n;
                    break;
                case "boolean":
                    defaults[k] = (v === "true");
                    break;
                default:
                    defaults[k] = v;
            }
        }
    }

    function saveSettings(doc, s) {
        var raw = serializeSettings(s);
        try { doc.insertLabel(LABEL_KEY, raw); } catch (e) {}
        try { app.insertLabel(LABEL_KEY, raw); } catch (e2) {}
    }

    // ------------------------------------------------------------------
    // Styles
    // ------------------------------------------------------------------

    /* Style name including its style groups, e.g. "Notes : Endnote". */
    function styleLabel(style) {
        if (!style) return "";
        var path = [style.name];
        try {
            var p = style.parent;
            while (p && p.constructor && /StyleGroup$/.test(p.constructor.name)) {
                path.unshift(p.name);
                p = p.parent;
            }
        } catch (e) {}
        return path.join(" : ");
    }

    function styleList(styles) {
        var list = [];
        for (var i = 0; i < styles.length; i++) {
            list.push({ label: styleLabel(styles[i]), style: styles[i] });
        }
        return list;
    }

    // ------------------------------------------------------------------
    // Dialog
    // ------------------------------------------------------------------

    function showDialog(doc, settings) {
        var vp = doc.viewPreferences;
        var hUnit = measurementUnitInfo(vp.horizontalMeasurementUnits);
        var vUnit = measurementUnitInfo(vp.verticalMeasurementUnits);
        var objectStyles = styleList(doc.allObjectStyles);
        var charStyles = styleList(doc.allCharacterStyles);
        var paraStyles = styleList(doc.allParagraphStyles);

        var w = new Window("dialog", L("title"));
        w.orientation = "column";
        w.alignChildren = "fill";

        function lengthRow(parent, label, valuePt, unit) {
            var g = parent.add("group");
            var st = g.add("statictext", undefined, label);
            st.preferredSize.width = 90;
            var et = g.add("edittext", undefined, formatNumber(valuePt / unit.factor));
            et.characters = 8;
            g.add("statictext", undefined, unit.suffix);
            return et;
        }

        function styleRow(parent, label, labelWidth, list, selectedLabel) {
            var g = parent.add("group");
            var st = g.add("statictext", undefined, label);
            st.preferredSize.width = labelWidth;
            var dd = g.add("dropdownlist");
            dd.preferredSize.width = 220;
            var selected = 0;
            for (var i = 0; i < list.length; i++) {
                dd.add("item", list[i].label);
                if (list[i].label === selectedLabel) selected = i;
            }
            dd.selection = selected;
            return dd;
        }

        var pStyles = w.add("panel", undefined, L("stylesGroup"));
        pStyles.alignChildren = "left";
        pStyles.margins = 15;
        var ddObject = styleRow(pStyles, L("objectStyle"), 150, objectStyles, settings.objectStyle);
        var ddRef = styleRow(pStyles, L("referenceStyle"), 150, charStyles, settings.referenceStyle);
        var ddNote = styleRow(pStyles, L("noteStyle"), 150, paraStyles, settings.noteStyle);
        var cbClear = pStyles.add("checkbox", undefined, L("clearOverrides"));
        cbClear.value = settings.clearOverrides;

        var pNum = w.add("panel", undefined, L("numberingGroup"));
        pNum.alignChildren = "left";
        pNum.margins = 15;

        var gStart = pNum.add("group");
        gStart.add("statictext", undefined, L("startAt"));
        var etStart = gStart.add("edittext", undefined, String(settings.startNumber));
        etStart.characters = 5;

        var cbManual = pNum.add("checkbox", undefined, L("manualFirst"));
        cbManual.value = settings.manualFirst;

        var gChar = pNum.add("group");
        gChar.add("statictext", undefined, L("specialChar"));
        var etChar = gChar.add("edittext", undefined, settings.specialChar);
        etChar.characters = 5;
        gChar.enabled = cbManual.value;
        cbManual.onClick = function () { gChar.enabled = cbManual.value; };

        var pFrame = w.add("panel", undefined, L("frameGroup"));
        pFrame.alignChildren = "left";
        pFrame.margins = 15;
        var gCols = pFrame.add("group");
        gCols.alignChildren = "top";
        gCols.spacing = 20;
        var colPos = gCols.add("group");
        colPos.orientation = "column";
        colPos.alignChildren = "left";
        colPos.spacing = 10;
        var colSize = gCols.add("group");
        colSize.orientation = "column";
        colSize.alignChildren = "left";
        colSize.spacing = 10;
        var etX = lengthRow(colPos, L("x"), settings.x, hUnit);
        var etY = lengthRow(colPos, L("y"), settings.y, vUnit);
        var etW = lengthRow(colSize, L("width"), settings.w, hUnit);
        var etH = lengthRow(colSize, L("height"), settings.h, vUnit);

        var gBtn = w.add("group");
        gBtn.alignment = "right";
        var btnCancel = gBtn.add("button", undefined, L("cancel"), { name: "cancel" });
        var btnOk = gBtn.add("button", undefined, L("ok"), { name: "ok" });

        var result = null;

        btnOk.onClick = function () {
            var fields = [
                [etX, L("x"), hUnit], [etY, L("y"), vUnit],
                [etW, L("width"), hUnit], [etH, L("height"), vUnit]
            ];
            var values = [];
            for (var j = 0; j < fields.length; j++) {
                var v = parseLength(fields[j][0].text, fields[j][2]);
                if (isNaN(v)) {
                    alert(L("errNumber", fields[j][1].replace(/:$/, "")));
                    fields[j][0].active = true;
                    return;
                }
                values.push(v);
            }
            if (values[2] <= 0 || values[3] <= 0) {
                alert(L("errPositive"));
                return;
            }
            var start = Number(etStart.text);
            if (!/^\s*\d+\s*$/.test(etStart.text) || start < 1) {
                alert(L("errStart"));
                etStart.active = true;
                return;
            }
            if (cbManual.value && etChar.text === "") {
                alert(L("errChar"));
                etChar.active = true;
                return;
            }
            result = {
                x: values[0],
                y: values[1],
                w: values[2],
                h: values[3],
                objectStyle: objectStyles[ddObject.selection.index].label,
                referenceStyle: charStyles[ddRef.selection.index].label,
                noteStyle: paraStyles[ddNote.selection.index].label,
                clearOverrides: cbClear.value,
                manualFirst: cbManual.value,
                specialChar: etChar.text || "*",
                startNumber: start
            };
            w.close(1);
        };
        btnCancel.onClick = function () { w.close(0); };

        w.show();
        if (result) {
            result.objectStyleRef = objectStyles[ddObject.selection.index].style;
            result.referenceStyleRef = charStyles[ddRef.selection.index].style;
            result.noteStyleRef = paraStyles[ddNote.selection.index].style;
        }
        return result;
    }

    // ------------------------------------------------------------------
    // Helpers
    // ------------------------------------------------------------------

    var SEPARATOR_METACHARS = {
        "^t": "\t", "^>": "\u2002", "^m": "\u2003", "^s": "\u00A0", "^S": "\u202F",
        "^<": "\u2009", "^|": "\u200A", "^/": "\u2007", "^.": "\u2008",
        "^f": "\u2001", "^3": "\u2004", "^4": "\u2005", "^%": "\u2006"
    };

    function resolveSeparator(sep) {
        var s = String(sep || "");
        for (var k in SEPARATOR_METACHARS) {
            if (SEPARATOR_METACHARS.hasOwnProperty(k)) s = s.split(k).join(SEPARATOR_METACHARS[k]);
        }
        return s;
    }

    function isWhitespaceChar(c) {
        if (typeof c === "string") return /^[\s\u00A0\u2000-\u200B\u202F\u3000]$/.test(c);
        var names = ["EN_SPACE", "EM_SPACE", "THIN_SPACE", "HAIR_SPACE", "FIGURE_SPACE",
            "PUNCTUATION_SPACE", "NONBREAKING_SPACE", "FIXED_WIDTH_NONBREAKING_SPACE",
            "SIXTH_SPACE", "QUARTER_SPACE", "THIRD_SPACE", "FLUSH_SPACE"];
        for (var i = 0; i < names.length; i++) {
            try { if (c == SpecialCharacters[names[i]]) return true; } catch (e) {}
        }
        return false;
    }

    function isFootnoteMarker(c) {
        if (c === "\u0004") return true;
        try { return c == SpecialCharacters.FOOTNOTE_SYMBOL; } catch (e) { return false; }
    }

    /* Index of the first content character of a footnote, after marker and separator. */
    function footnoteContentStart(fn, separator) {
        var chars = fn.texts[0].characters;
        var len = chars.length;
        var s = 0;
        if (len > 0 && isFootnoteMarker(chars[0].contents)) s = 1;
        if (separator) {
            var matches = s + separator.length <= len;
            for (var i = 0; matches && i < separator.length; i++) {
                if (chars[s + i].contents !== separator.charAt(i)) matches = false;
            }
            if (matches) s += separator.length;
        }
        while (s < len && isWhitespaceChar(chars[s].contents)) s++;
        return s;
    }

    function footnoteContentRange(fn, separator) {
        var chars = fn.texts[0].characters;
        var start = footnoteContentStart(fn, separator);
        if (start >= chars.length) return null;
        return chars.itemByRange(start, chars.length - 1);
    }

    function captureParagraphStyles(text) {
        var styles = [];
        var paras = text.paragraphs;
        for (var i = 0; i < paras.length; i++) styles.push(paras[i].appliedParagraphStyle);
        return styles;
    }

    /* Applies the chosen note paragraph style to the paragraphs of a moved note.
       Paragraphs that had the footnote style, the style of the first footnote
       paragraph or a default style get the note style; other paragraph styles
       (e.g. quotations inside a note) are kept. Local formatting overrides are
       cleared if ctx.clearOverrides is set; applied character styles are kept
       either way. */
    function applyNoteParagraphStyles(paras, origStyles, ctx) {
        var count = paras.length;
        for (var i = 0; i < count; i++) {
            var st = ctx.noteStyle;
            if (count === origStyles.length && i > 0) {
                var orig = origStyles[i];
                var keep = orig.id !== origStyles[0].id &&
                    !(ctx.footnoteStyle && orig.id === ctx.footnoteStyle.id) &&
                    !isDefaultStyle(orig, ctx.doc.paragraphStyles, 1);
                if (keep) st = orig;
            }
            if (!st) continue;
            try { paras[i].applyParagraphStyle(st, ctx.clearOverrides === true); } catch (e) {}
        }
    }

    /* Returns false if only the lossy plain-text fallback worked. */
    function moveText(range, target) {
        try {
            range.move(LocationOptions.AT_END, target);
            return true;
        } catch (e) {}
        try {
            range.move(LocationOptions.BEFORE, target.insertionPoints[-1]);
            return true;
        } catch (e2) {}
        target.insertionPoints[-1].contents = range.contents;
        range.remove();
        return false;
    }

    function storyIdSet(doc) {
        var set = {};
        var stories = doc.stories;
        for (var i = 0; i < stories.length; i++) set[stories[i].id] = true;
        return set;
    }

    function countEndnotes(doc) {
        var n = 0;
        var stories = doc.stories;
        for (var i = 0; i < stories.length; i++) {
            try { n += stories[i].endnotes.length; } catch (e) {}
        }
        return n;
    }

    function collectFootnotes(doc) {
        var list = [];
        var stories = doc.stories;
        for (var i = 0; i < stories.length; i++) {
            if (stories[i].footnotes.length === 0) continue;
            var fns = stories[i].footnotes.everyItem().getElements();
            for (var j = 0; j < fns.length; j++) list.push(footnoteInfo(fns[j], i));
        }
        list.sort(compareFootnoteInfo);
        return list;
    }

    function footnoteInfo(fn, storyIndex) {
        var info = { fn: fn, pageOffset: 1e9, top: 1e9, left: 1e9, storyIndex: storyIndex, charIndex: 0, page: null };
        try {
            var ip = fn.storyOffset;
            info.charIndex = ip.index;
            var frames = ip.parentTextFrames;
            if (frames.length > 0) {
                var frame = frames[0];
                var page = frame.parentPage;
                if (page) {
                    info.page = page;
                    info.pageOffset = page.documentOffset;
                }
                var gb = frame.geometricBounds;
                info.top = gb[0];
                info.left = gb[1];
            }
        } catch (e) {}
        return info;
    }

    function compareFootnoteInfo(a, b) {
        var keys = ["pageOffset", "top", "left", "storyIndex", "charIndex"];
        for (var i = 0; i < keys.length; i++) {
            if (a[keys[i]] !== b[keys[i]]) return a[keys[i]] - b[keys[i]];
        }
        return 0;
    }

    function frameBounds(page, cfg) {
        var b = page.bounds;
        return [b[0] + cfg.y, b[1] + cfg.x, b[0] + cfg.y + cfg.h, b[1] + cfg.x + cfg.w];
    }

    /* True if the configured frame lies within the bounds of every page. */
    function frameFitsPages(doc, cfg) {
        return withPoints(doc, function () {
            for (var i = 0; i < doc.pages.length; i++) {
                var b = doc.pages[i].bounds;
                if (cfg.x < 0 || cfg.y < 0) return false;
                if (cfg.x + cfg.w > b[3] - b[1] || cfg.y + cfg.h > b[2] - b[0]) return false;
            }
            return true;
        });
    }

    function styleFrame(frame, style, bounds) {
        if (style) {
            try { frame.applyObjectStyle(style, true); } catch (e) {}
        }
        frame.geometricBounds = bounds;
    }

    function addFrame(page, bounds, style) {
        var frame = page.textFrames.add({ geometricBounds: bounds });
        styleFrame(frame, style, bounds);
        return frame;
    }

    function isDefaultStyle(style, collection, maxIndex) {
        try {
            for (var i = 0; i <= maxIndex && i < collection.length; i++) {
                if (collection[i].id === style.id) return true;
            }
        } catch (e) {}
        return false;
    }

    // Property names of EndnoteOption differ between InDesign versions and an
    // unknown property silently reads as undefined, so names are resolved via
    // reflection: known candidates first, then a name pattern.
    var ENDNOTE_PROPS = {
        start: { names: ["startEndnoteNumberAt", "startEndnoteNumberingAt", "startAt"], pattern: /^start/i },
        scope: { names: ["scopeValue", "endnoteScope"], pattern: /scope/i },
        restart: { names: ["restartEndnoteNumbering", "restartNumbering"], pattern: /restart/i },
        textStyle: { names: ["endnoteTextStyle", "endnoteParagraphStyle"], pattern: /(text|paragraph)Style$/i },
        markerStyle: { names: ["endnoteMarkerStyle", "endnoteReferenceStyle"], pattern: /(marker|reference)Style$/i },
        separator: { names: ["endnoteSeparatorText", "separatorText"], pattern: /separator/i }
    };

    var resolvedPropNames = {};

    function endnotePropName(doc, key) {
        if (resolvedPropNames.hasOwnProperty(key)) return resolvedPropNames[key];
        var spec = ENDNOTE_PROPS[key];
        var available = [];
        try {
            var props = doc.endnoteOptions.reflect.properties;
            for (var i = 0; i < props.length; i++) available.push(String(props[i].name));
        } catch (e) {}
        var name = null, j;
        for (j = 0; !name && j < spec.names.length; j++) {
            for (var k = 0; k < available.length; k++) {
                if (available[k] === spec.names[j]) { name = available[k]; break; }
            }
        }
        for (j = 0; !name && j < available.length; j++) {
            if (spec.pattern.test(available[j])) name = available[j];
        }
        resolvedPropNames[key] = name;
        return name;
    }

    function getEndnoteOption(doc, key) {
        var name = endnotePropName(doc, key);
        if (!name) return undefined;
        try { return doc.endnoteOptions[name]; } catch (e) { return undefined; }
    }

    /* Sets an endnote option and returns true if the value was accepted. */
    function setEndnoteOption(doc, key, value) {
        var name = endnotePropName(doc, key);
        if (!name || value === undefined || value === null) return false;
        try {
            doc.endnoteOptions[name] = value;
            var actual = doc.endnoteOptions[name];
            if (typeof value === "object" && value.id !== undefined) return !!actual && actual.id === value.id;
            return actual == value;
        } catch (e) {
            return false;
        }
    }

    function setEndnoteEnum(doc, key, enumPaths) {
        for (var i = 0; i < enumPaths.length; i++) {
            var v;
            try { v = eval(enumPaths[i]); } catch (e) { continue; }
            if (v !== undefined && setEndnoteOption(doc, key, v)) return true;
        }
        return false;
    }

    // ------------------------------------------------------------------
    // Conversion steps
    // ------------------------------------------------------------------

    /* Writes numbering and styles into the document endnote options, so that
       InDesign applies them to endnotes added later as well. */
    function configureEndnoteOptions(doc, cfg) {
        setEndnoteEnum(doc, "scope", ["EndnoteScope.ENDNOTE_DOCUMENT_SCOPE", "EndnoteScope.DOCUMENT_SCOPE"]);
        setEndnoteEnum(doc, "restart", ["EndnoteRestarting.CONTINUOUS", "EndnoteRestarting.DONT_RESTART"]);
        try {
            var fnSeparator = doc.footnoteOptions.separatorText;
            if (fnSeparator) setEndnoteOption(doc, "separator", fnSeparator);
        } catch (e) {}
        return {
            startOk: setEndnoteOption(doc, "start", cfg.startNumber),
            referenceStyleOk: setEndnoteOption(doc, "markerStyle", cfg.referenceStyleRef),
            noteStyleOk: setEndnoteOption(doc, "textStyle", cfg.noteStyleRef)
        };
    }

    function applyReferenceStyle(doc, range, style) {
        if (style && !isDefaultStyle(style, doc.characterStyles, 0)) {
            range.applyCharacterStyle(style);
        } else {
            range.position = Position.SUPERSCRIPT;
        }
    }

    /* Applies the reference style to the endnote marker in the main text. Only
       needed if InDesign did not accept the style in the endnote options. */
    function applyEndnoteReferenceStyle(doc, en, style) {
        try {
            var ip = en.storyOffset;
            var story = ip.parentStory;
            var candidates = [ip.index, ip.index - 1];
            for (var i = 0; i < candidates.length; i++) {
                var c = candidates[i];
                if (c < 0 || c >= story.characters.length) continue;
                var ch = story.characters[c];
                var v = ch.contents;
                if (typeof v !== "string" || /^[\u0000-\u001F\uFEFF]$/.test(v)) {
                    applyReferenceStyle(doc, ch, style);
                    return;
                }
            }
        } catch (e) {}
    }

    /* Replaces the footnote reference of the first note by the special character. */
    function insertStarReference(doc, fn, cfg) {
        var ip = fn.storyOffset;
        var story = ip.parentStory;
        var idx = ip.index;
        ip.contents = cfg.specialChar;
        var ref = story.characters.itemByRange(idx, idx + cfg.specialChar.length - 1);
        applyReferenceStyle(doc, ref, cfg.referenceStyleRef);
    }

    /* Inserts the first note as a static paragraph at the given index of the
       endnote story. Throws if InDesign does not accept text there. */
    function insertStarIntoStory(story, index, fn, cfg, separator, ctx) {
        var fnChars = fn.texts[0].characters;
        var origStyles = captureParagraphStyles(fn.texts[0]);
        var start = footnoteContentStart(fn, separator);
        var contentLen = fnChars.length - start;
        var prefix = cfg.specialChar + (separator || "\t");
        var before = story.characters.length;
        try {
            story.insertionPoints[index].contents = prefix + "\r";
            if (story.characters.length !== before + prefix.length + 1) throw new Error("insert rejected");
            if (contentLen > 0) {
                fnChars.itemByRange(start, fnChars.length - 1)
                    .move(LocationOptions.BEFORE, story.characters[index + prefix.length]);
            }
        } catch (e) {
            var added = story.characters.length - before;
            if (added > 0) story.characters.itemByRange(index, index + added - 1).remove();
            throw e;
        }
        try {
            story.characters.itemByRange(index, index + prefix.length - 1)
                .applyCharacterStyle(ctx.doc.characterStyles[0]);
        } catch (e2) {}
        var text = story.characters.itemByRange(index, index + prefix.length + contentLen);
        applyNoteParagraphStyles(text.paragraphs, origStyles, ctx);
        try { text.paragraphs[0].insertLabel(STAR_LABEL, "1"); } catch (e3) {}
    }

    /* Fallback: places the first note in its own frame on the page of its
       reference. Returns { page, bottom } of the frame. */
    function placeStarInFrame(doc, info, cfg, separator, ctx) {
        var fn = info.fn;
        var page = info.page || doc.pages[0];
        var bounds = frameBounds(page, cfg);
        var frame = addFrame(page, bounds, cfg.objectStyleRef);
        try { frame.insertLabel(STAR_LABEL, "1"); } catch (e) {}
        var noteStory = frame.parentStory;
        var origStyles = captureParagraphStyles(fn.texts[0]);
        var range = footnoteContentRange(fn, separator);
        if (range && !moveText(range, noteStory)) ctx.lossyMove = true;
        noteStory.insertionPoints[0].contents = cfg.specialChar + (separator || "\t");
        applyNoteParagraphStyles(noteStory.paragraphs, origStyles, ctx);

        // shrink the frame to its content, keep top/left/width
        try { frame.fit(FitOptions.FRAME_TO_CONTENT); } catch (e2) {}
        var gb = frame.geometricBounds;
        frame.geometricBounds = [bounds[0], bounds[1], Math.max(gb[2], bounds[0] + 1), bounds[3]];
        var pageBottom = page.bounds[2];
        while (frame.overflows && frame.geometricBounds[2] < pageBottom) {
            gb = frame.geometricBounds;
            frame.geometricBounds = [gb[0], gb[1], Math.min(gb[2] + 12, pageBottom), gb[3]];
        }
        var overset = false;
        try { overset = frame.overflows; } catch (e3) {}
        return { page: page, bottom: frame.geometricBounds[2], overset: overset };
    }

    /* Converts the first note into a static note marked with cfg.specialChar.
       Returns null if the note went into the endnote story, otherwise the
       { page, bottom } of the fallback frame. */
    function convertStarNote(doc, info, cfg, separator, ctx, endnoteStory, insertIndex) {
        insertStarReference(doc, info.fn, cfg);
        var frameInfo = null;
        var inStory = false;
        if (endnoteStory) {
            try {
                insertStarIntoStory(endnoteStory, insertIndex, info.fn, cfg, separator, ctx);
                inStory = true;
            } catch (e) {}
        }
        if (!inStory) frameInfo = placeStarInFrame(doc, info, cfg, separator, ctx);
        info.fn.remove();
        return frameInfo;
    }

    function endnoteTextOf(en) {
        try { if (en.endnoteText && en.endnoteText.isValid) return en.endnoteText; } catch (e) {}
        return en.texts[0];
    }

    /* Story index of the paragraph start of the earliest endnote. */
    function firstEndnoteIndex(endnotes) {
        var min = -1;
        for (var i = 0; i < endnotes.length; i++) {
            try {
                var idx = endnoteTextOf(endnotes[i]).paragraphs[0].index;
                if (min < 0 || idx < min) min = idx;
            } catch (e) {}
        }
        return min < 0 ? 0 : min;
    }

    function convertToEndnote(doc, fn, separator, ctx) {
        var ip = fn.storyOffset;
        if (!ip.createEndnote) throw new Error(L("errEndnotes"));
        var en = ip.createEndnote();
        var origStyles = captureParagraphStyles(fn.texts[0]);
        // InDesign inserts the endnote separator itself (endnote options)
        var range = footnoteContentRange(fn, separator);
        if (range && !moveText(range, endnoteTextOf(en))) ctx.lossyMove = true;
        applyNoteParagraphStyles(endnoteTextOf(en).paragraphs, origStyles, ctx);
        if (!ctx.referenceStyleOk) applyEndnoteReferenceStyle(doc, en, ctx.referenceStyle);
        fn.remove();
        return en;
    }

    function findEndnoteStory(doc, en, knownStoryIds) {
        try {
            var s = endnoteTextOf(en).parentStory;
            if (s && s.isValid) return s;
        } catch (e) {}
        var stories = doc.stories;
        for (var i = 0; i < stories.length; i++) {
            if (!knownStoryIds[stories[i].id] && stories[i].length > 0) return stories[i];
        }
        return null;
    }

    /* Finds a marked note from a previous run via its label. Returns
       { frame: TextFrame|null } (frame is null for an in-story note),
       or null if no marked note exists. */
    function findExistingStar(doc) {
        var i, j;
        var stories = doc.stories;
        for (i = 0; i < stories.length; i++) {
            var hasEndnotes = false;
            try { hasEndnotes = stories[i].endnotes.length > 0; } catch (e) {}
            if (!hasEndnotes) continue;
            var paras = stories[i].paragraphs;
            for (j = 0; j < paras.length; j++) {
                try { if (paras[j].extractLabel(STAR_LABEL) === "1") return { frame: null }; } catch (e2) {}
            }
        }
        var frames = doc.textFrames;
        for (i = 0; i < frames.length; i++) {
            try { if (frames[i].extractLabel(STAR_LABEL) === "1") return { frame: frames[i] }; } catch (e3) {}
        }
        return null;
    }

    /* Moves the endnote story into one threaded frame per page. Returns the number of frames. */
    function layoutEndnoteFrames(doc, story, cfg, firstPageOffset, origPageCount, star) {
        var containers = story.textContainers;
        if (containers.length === 0) return 0;
        var autoFrame = containers[0];
        for (var i = containers.length - 1; i >= 1; i--) {
            try { containers[i].remove(); } catch (e) {}
        }

        var prev = null;
        var frameToRemove = null;
        var count = 0;
        for (var p = firstPageOffset; p < origPageCount; p++) {
            var page = doc.pages[p];
            var b = frameBounds(page, cfg);
            if (star && star.page.id === page.id) {
                b[0] = star.bottom + STAR_GAP_PT;
                if (b[2] - b[0] < MIN_FRAME_HEIGHT_PT) continue;
            }
            var frame;
            if (!prev) {
                try {
                    autoFrame.move(page);
                    styleFrame(autoFrame, cfg.objectStyleRef, b);
                    frame = autoFrame;
                } catch (e2) {
                    frame = addFrame(page, b, cfg.objectStyleRef);
                    autoFrame.nextTextFrame = frame;
                    frameToRemove = autoFrame;
                }
            } else {
                try {
                    frame = addFrame(page, b, cfg.objectStyleRef);
                    prev.nextTextFrame = frame;
                } catch (eFrame) {
                    throw new Error(L("errFrame"));
                }
            }
            prev = frame;
            count++;
        }
        if (frameToRemove) {
            try { frameToRemove.remove(); } catch (e3) {}
        }

        for (var k = doc.pages.length - 1; k >= origPageCount; k--) {
            try {
                if (doc.pages[k].pageItems.length === 0) doc.pages[k].remove();
            } catch (e4) {}
        }
        return count;
    }

    /* Removes frames at the end of the endnote thread that received no text.
       Text fills the thread in order, so only trailing frames can be empty.
       Returns the number of removed frames. */
    function removeEmptyEndnoteFrames(story) {
        try { story.recompose(); } catch (e) {}
        var containers = story.textContainers;
        var removed = 0;
        for (var i = containers.length - 1; i >= 1; i--) {
            var frame = containers[i];
            var empty = false;
            try { empty = frame.characters.length === 0; } catch (e2) {}
            if (!empty) break;
            try {
                frame.remove();
                removed++;
            } catch (e3) {
                break;
            }
        }
        return removed;
    }

    // ------------------------------------------------------------------
    // Main
    // ------------------------------------------------------------------

    function run(doc, cfg) {
        var report = { converted: 0, frames: 0, emptyRemoved: 0, star: false, starInFrame: false, starKept: false, starOverset: false, overset: false, startFailed: false, lossy: false };
        var fo = doc.footnoteOptions;
        var separator = resolveSeparator(fo.separatorText);

        withPoints(doc, function () {
            var origPageCount = doc.pages.length;
            var notes = collectFootnotes(doc);
            var firstPageOffset = notes[0].pageOffset < 1e9 ? notes[0].pageOffset : 0;

            var options = configureEndnoteOptions(doc, cfg);
            report.startFailed = !options.startOk;
            var ctx = {
                doc: doc,
                noteStyle: cfg.noteStyleRef,
                footnoteStyle: fo.footnoteTextStyle,
                referenceStyle: cfg.referenceStyleRef,
                referenceStyleOk: options.referenceStyleOk,
                clearOverrides: cfg.clearOverrides === true
            };

            // a marked note from a previous run is kept; new notes are not marked again
            var existingStar = cfg.manualFirst ? findExistingStar(doc) : null;
            var startIndex = (cfg.manualFirst && !existingStar) ? 1 : 0;
            var knownStoryIds = storyIdSet(doc);
            var endnotes = [];
            for (var i = startIndex; i < notes.length; i++) {
                endnotes.push(convertToEndnote(doc, notes[i].fn, separator, ctx));
                report.converted++;
            }

            var story = null;
            if (endnotes.length > 0) {
                story = findEndnoteStory(doc, endnotes[0], knownStoryIds);
                if (!story) throw new Error(L("errEndnotes"));
            }

            var starFrame = null;
            if (cfg.manualFirst && !existingStar) {
                starFrame = convertStarNote(doc, notes[0], cfg, separator, ctx, story, firstEndnoteIndex(endnotes));
                report.star = true;
                report.starInFrame = starFrame !== null;
                report.starOverset = !!(starFrame && starFrame.overset);
            } else if (existingStar) {
                report.starKept = true;
                // keep the gap below a marked note that lives in its own frame
                if (existingStar.frame && existingStar.frame.isValid) {
                    try {
                        var starPage = existingStar.frame.parentPage;
                        if (starPage) starFrame = { page: starPage, bottom: existingStar.frame.geometricBounds[2] };
                    } catch (eStar) {}
                }
            }
            report.lossy = !!ctx.lossyMove;

            if (!story) return;
            report.frames = layoutEndnoteFrames(doc, story, cfg, firstPageOffset, origPageCount, starFrame);
            report.emptyRemoved = removeEmptyEndnoteFrames(story);
            report.frames -= report.emptyRemoved;
            try { report.overset = story.overflows; } catch (e) {}
        });
        return report;
    }

    function main() {
        if (parseFloat(app.version) < MIN_VERSION) {
            alert(L("errVersion"));
            return;
        }
        if (app.documents.length === 0) {
            alert(L("errNoDoc"));
            return;
        }
        var doc = app.activeDocument;
        var footnoteCount = 0;
        for (var i = 0; i < doc.stories.length; i++) footnoteCount += doc.stories[i].footnotes.length;
        if (footnoteCount === 0) {
            alert(L("errNoFootnotes"));
            return;
        }

        var cfg = showDialog(doc, loadSettings(doc));
        if (!cfg) return;

        var existing = countEndnotes(doc);
        if (existing > 0 && !confirm(L("confirmExisting", existing))) return;
        if (!frameFitsPages(doc, cfg) && !confirm(L("confirmFrameBounds"))) return;

        var stored = {};
        for (var k in cfg) {
            if (cfg.hasOwnProperty(k) && !/Ref$/.test(k)) stored[k] = cfg[k];
        }
        saveSettings(doc, stored);

        var report = null;
        var error = null;
        var redraw = app.scriptPreferences.enableRedraw;
        app.scriptPreferences.enableRedraw = false;
        try {
            app.doScript(function () {
                try {
                    report = run(doc, cfg);
                } catch (e) {
                    error = e;
                }
            }, ScriptLanguage.JAVASCRIPT, undefined, UndoModes.ENTIRE_SCRIPT, L("undo"));
        } finally {
            app.scriptPreferences.enableRedraw = redraw;
        }

        if (error) {
            alert(L("error", error.message || error, error.line || "?"), SCRIPT_NAME, true);
            return;
        }
        var msg = report.converted > 0 ? L("done", report.converted, report.frames) : "";
        if (report.emptyRemoved > 0) msg += (msg ? "\n" : "") + L("emptyRemoved", report.emptyRemoved);
        if (report.star) msg += (msg ? "\n" : "") + L("doneStar", cfg.specialChar);
        if (report.starInFrame) msg += "\n" + L("starInFrame");
        if (report.starKept) msg += (msg ? "\n" : "") + L("starKept");
        if (report.startFailed) msg += "\n\n" + L("warnStart", cfg.startNumber);
        if (report.lossy) msg += "\n\n" + L("warnLossy");
        if (report.starOverset) msg += "\n\n" + L("starOverset");
        if (report.overset) msg += "\n\n" + L("overset");
        alert(msg, SCRIPT_NAME);
    }

    main();

}());
