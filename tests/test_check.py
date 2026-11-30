"""Test CheckNumbering.jsx on broken and correct documents (InDesign via COM).

Each case builds a new hidden document, runs checkNumbering() on it,
prints the result and the numbers InDesign shows, and closes the document.
Set ID_PROGID (for example InDesign.Application.2026) to pick a version.
"""
import os
from pathlib import Path
import pythoncom
import win32com.client

SRC = Path(__file__).resolve().parent.parent / "CheckNumbering.jsx"
body = SRC.read_text(encoding="ascii")
lib = body[: body.rindex("if (app.documents.length)")]

TEST = r"""
var log = [];
function build(setup) {
    var d = app.documents.add(false);
    var lst = d.numberingLists.add({name: "Heads"});
    var S = {};
    function mk(n, lv, ex) {
        var s = d.paragraphStyles.add({name: n});
        s.bulletsAndNumberingListType = ListType.NUMBERED_LIST;
        s.appliedNumberingList = lst; s.numberingLevel = lv; s.numberingExpression = ex;
        if (lv > 1) { s.numberingApplyRestartPolicy = true; s.numberingRestartPolicies.numberingPolicy = RestartPolicy.ANY_PREVIOUS_LEVEL; }
        return s;
    }
    S.A = mk("Title", 1, "^1^t"); S.B = mk("Head1", 2, "^1.^2^t"); S.C = mk("Head2", 3, "^1.^2.^3^t");
    S.body = d.paragraphStyles.add({name: "Body"});
    var rows = [["LOGO", "A"], ["CORRECT", "B"], ["IDEA", "C"], ["SPACE", "C"], ["WRONG", "B"], ["body text", "body"],
                ["TYPE", "A"], ["FONTS", "B"], ["SIZES", "C"], ["COLOR", "A"], ["PRINT", "B"], ["SCREEN", "B"]];
    var f = d.pages[0].textFrames.add({geometricBounds: [10, 10, 280, 200]});
    var t = []; for (var i = 0; i < rows.length; i++) { t.push(rows[i][0]); }
    f.contents = t.join("\r");
    for (i = 0; i < rows.length; i++) { f.parentStory.paragraphs[i].appliedParagraphStyle = S[rows[i][1]]; }
    setup(d, S, f.parentStory, lst);
    d.recompose();
    var o = [];
    var all = storyParagraphs(f.parentStory);
    for (i = 0; i < all.length; i++) {
        var p = all[i], txt = String(p.contents).replace(/[\r\n]/g, "");
        if (p.bulletsAndNumberingListType == ListType.NUMBERED_LIST) { o.push(p.bulletsAndNumberingResultText.replace(/\t/g, "") + " " + txt); }
    }
    return {d: d, shown: o.join(" | ")};
}
function run(label, setup) {
    var r;
    try {
        r = build(setup);
        log.push("=== " + label + "\nshown: " + r.shown + "\n" + checkNumbering(r.d));
        if (PDF_DIR) { r.d.exportFile(ExportFormat.PDF_TYPE, File(PDF_DIR + "/" + label.split(" ")[0] + ".pdf"), false); }
    } catch (e) { log.push("=== " + label + " ERROR " + e + " line " + e.line); }
    try { r.d.close(SaveOptions.NO); } catch (e2) {}
}
run("C0 correct (negative control)", function () {});
run("C1 the broken setup at the top of the written guide", function (d, S) {
    S.A.numberingExpression = "^#^t"; S.B.numberingExpression = "^#.^#^t"; S.C.numberingExpression = "^#.^#.^#^t";
    S.B.numberingApplyRestartPolicy = false;
    S.C.numberingRestartPolicies.numberingPolicy = RestartPolicy.AFTER_SPECIFIC_LEVEL;
    S.C.numberingRestartPolicies.numberingLowerLevel = 2; S.C.numberingRestartPolicies.numberingUpperLevel = 2;
});
run("C2 Head2 in another list", function (d, S) { S.C.appliedNumberingList = d.numberingLists.add({name: "Other"}); });
run("C3 Title numbering off", function (d, S) { S.A.bulletsAndNumberingListType = ListType.NO_LIST; });
run("C4 Title number field empty", function (d, S) { S.A.numberingExpression = ""; });
run("C5 Title number hidden by character style (negative control)", function (d, S) {
    var hid = d.characterStyles.add({name: "HiddenNum", pointSize: 0.1, fillColor: d.swatches.itemByName("None")});
    S.A.numberingExpression = "^1"; S.A.numberingCharacterStyle = hid;
});
run("C6 manual restart on FONTS", function (d, S, st) { var p = st.paragraphs[7]; p.numberingContinue = false; p.numberingStartAt = 5; });
run("C7 local level on PRINT", function (d, S, st) { st.paragraphs[10].numberingLevel = 3; });
run("C8 skipped level (FONTS set to Head2)", function (d, S, st) { st.paragraphs[7].appliedParagraphStyle = S.C; });
run("C9 Head2 restarts only after level 1", function (d, S) {
    S.C.numberingRestartPolicies.numberingPolicy = RestartPolicy.AFTER_SPECIFIC_LEVEL;
    S.C.numberingRestartPolicies.numberingLowerLevel = 1; S.C.numberingRestartPolicies.numberingUpperLevel = 1;
});
run("C11 a separate step list between headings (negative control)", function (d, S, st) {
    var step = d.paragraphStyles.add({name: "Step"});
    step.bulletsAndNumberingListType = ListType.NUMBERED_LIST; step.numberingExpression = "^#.^t";
    st.paragraphs[5].appliedParagraphStyle = step;
    st.paragraphs[5].insertionPoints[-2].contents = String.fromCharCode(13) + "second step";
    st.paragraphs[6].appliedParagraphStyle = step;
});
run("C10 Head2 restart off", function (d, S) { S.C.numberingApplyRestartPolicy = false; });
run("C12 step style set to Start At 1 (negative control)", function (d, S, st) {
    var step = d.paragraphStyles.add({name: "Step"});
    step.bulletsAndNumberingListType = ListType.NUMBERED_LIST; step.numberingExpression = "^#.^t";
    step.numberingContinue = false; step.numberingStartAt = 1;
    st.paragraphs[5].appliedParagraphStyle = step;
});
run("C13 numbering turned off in the WRONG paragraph", function (d, S, st) {
    st.paragraphs[4].bulletsAndNumberingListType = ListType.NO_LIST;
});
run("C14 two groups with a style named Section", function (d, S, st, lst) {
    var g1 = d.paragraphStyleGroups.add({name: "Manual"}), g2 = d.paragraphStyleGroups.add({name: "Guide"});
    var a = g1.paragraphStyles.add({name: "Section"}), b = g2.paragraphStyles.add({name: "Section"});
    var both = [a, b];
    for (var k = 0; k < 2; k++) {
        both[k].bulletsAndNumberingListType = ListType.NUMBERED_LIST; both[k].appliedNumberingList = lst;
        both[k].numberingLevel = 2; both[k].numberingExpression = "^1.^2^t";
    }
    a.numberingApplyRestartPolicy = true; a.numberingRestartPolicies.numberingPolicy = RestartPolicy.ANY_PREVIOUS_LEVEL;
    b.numberingApplyRestartPolicy = false;
    st.paragraphs[10].appliedParagraphStyle = a; st.paragraphs[11].appliedParagraphStyle = b;
});
run("C15 skipped level after chapter 1 ends at section 1.4", function (d, S, st) {
    st.paragraphs[2].appliedParagraphStyle = S.B; st.paragraphs[3].appliedParagraphStyle = S.B;
    st.paragraphs[7].appliedParagraphStyle = S.C;
});
run("C16 same as C15 with FONTS as a section (fix)", function (d, S, st) {
    st.paragraphs[2].appliedParagraphStyle = S.B; st.paragraphs[3].appliedParagraphStyle = S.B;
});
run("C6b manual restart on FONTS, then switched back to Continue", function (d, S, st) {
    var p = st.paragraphs[7]; p.numberingContinue = false; p.numberingStartAt = 5; p.numberingContinue = true;
});
run("C17 restart turned off in the SIZES paragraph", function (d, S, st) { st.paragraphs[8].numberingApplyRestartPolicy = false; });
run("C18 chapter numbers added to the paragraphs, chapter style not numbered", function (d, S, st, lst) {
    S.A.bulletsAndNumberingListType = ListType.NO_LIST;
    var idx = [0, 6, 9];
    for (var k = 0; k < idx.length; k++) {
        var p = st.paragraphs[idx[k]];
        p.bulletsAndNumberingListType = ListType.NUMBERED_LIST; p.appliedNumberingList = lst;
        p.numberingLevel = 1; p.numberingExpression = "^1^t";
    }
});
run("C19 numbering only on paragraphs, no numbered styles", function (d, S, st, lst) {
    var all = [S.A, S.B, S.C];
    for (var k = 0; k < 3; k++) { all[k].bulletsAndNumberingListType = ListType.NO_LIST; }
    var p = st.paragraphs[0];
    p.bulletsAndNumberingListType = ListType.NUMBERED_LIST; p.appliedNumberingList = lst;
    p.numberingLevel = 1; p.numberingExpression = "^1^t";
});
run("C20 Head2 number field ^1.^#.^#", function (d, S) { S.C.numberingExpression = "^1.^#.^#^t"; });
function cellTable(st, n) {
    var t = st.insertionPoints[-1].tables.add({bodyRowCount: n, columnCount: 1});
    return t;
}
run("C21a numbering only in table cells, no numbered styles", function (d, S, st, lst) {
    var all = [S.A, S.B, S.C];
    for (var k = 0; k < 3; k++) { all[k].bulletsAndNumberingListType = ListType.NO_LIST; }
    var t = cellTable(st, 2);
    t.cells[0].contents = "Cell chapter"; t.cells[1].contents = "Cell section";
    var lvls = [1, 2], exs = ["^1^t", "^1.^2^t"];
    for (k = 0; k < 2; k++) {
        var p = t.cells[k].paragraphs[0];
        p.bulletsAndNumberingListType = ListType.NUMBERED_LIST; p.appliedNumberingList = lst;
        p.numberingLevel = lvls[k]; p.numberingExpression = exs[k];
    }
});
run("C21b chapter numbers added in table cells, chapter style not numbered", function (d, S, st, lst) {
    S.A.bulletsAndNumberingListType = ListType.NO_LIST;
    var t = cellTable(st, 4);
    var txt = ["Cell chapter A", "Cell section A", "Cell chapter B", "Cell section B"];
    for (var k = 0; k < 4; k++) {
        t.cells[k].contents = txt[k];
        var p = t.cells[k].paragraphs[0];
        if (k % 2 === 0) {
            p.bulletsAndNumberingListType = ListType.NUMBERED_LIST; p.appliedNumberingList = lst;
            p.numberingLevel = 1; p.numberingExpression = "^1^t";
        } else { p.appliedParagraphStyle = S.B; }
    }
});
run("C22 FONTS: Continue with start value 5, Head1 style set to Start At 1", function (d, S, st) {
    S.B.numberingContinue = false; S.B.numberingStartAt = 1;
    var p = st.paragraphs[7]; p.numberingContinue = true; p.numberingStartAt = 5;
});
run("C23 Head1 number field with a literal caret ^^# ^1.^#^t (negative control)", function (d, S) { S.B.numberingExpression = "^^# ^1.^#^t"; });
run("C23b Head1 number field with a literal ^^t (listing check)", function (d, S) { S.B.numberingExpression = "^1.^2^^t"; });
function numberCell(p, lst, lv) {
    p.bulletsAndNumberingListType = ListType.NUMBERED_LIST; p.appliedNumberingList = lst;
    p.numberingLevel = lv; p.numberingExpression = ["^1^t", "^1.^2^t", "^1.^2.^3^t"][lv - 1];
    if (lv > 1) { p.numberingApplyRestartPolicy = true; p.numberingRestartPolicies.numberingPolicy = RestartPolicy.ANY_PREVIOUS_LEVEL; }
}
run("C24 levels 1, 2, 1, 3 in four table cells (skip inside a table)", function (d, S, st, lst) {
    var t = cellTable(st, 4), lv = [1, 2, 1, 3], txt = ["Cell ch A", "Cell sec A", "Cell ch B", "Cell sub B"];
    for (var k = 0; k < 4; k++) { t.cells[k].contents = txt[k]; numberCell(t.cells[k].paragraphs[0], lst, lv[k]); }
});
// Keep only the first paragraph (chapter LOGO) numbered.
function onlyChapter(st, S) {
    for (var k = 1; k < st.paragraphs.length; k++) { st.paragraphs[k].appliedParagraphStyle = S.body; }
}
function addPara(st, text, style) {
    st.insertionPoints[-1].contents = String.fromCharCode(13) + text;
    var p = st.paragraphs.lastItem(); p.appliedParagraphStyle = style; return p;
}
// Revised after round 5: three numbered paragraphs, the cell is the only section.
run("C25 chapter in text, section in a table cell, subsection in text (no skip)", function (d, S, st, lst) {
    onlyChapter(st, S);
    var tp = addPara(st, "x", S.body);
    var t = tp.insertionPoints[0].tables.add({bodyRowCount: 1, columnCount: 1});
    tp.characters.lastItem().remove();
    t.cells[0].contents = "Cell section";
    t.cells[0].paragraphs[0].appliedParagraphStyle = S.B;
    addPara(st, "AFTER", S.C);
});
function tableInSection(st, S, pos, text) {
    onlyChapter(st, S);
    var host = addPara(st, text ? text : "x", S.B);
    var t = host.insertionPoints[pos].tables.add({bodyRowCount: 1, columnCount: 1});
    if (!text) { host.characters.lastItem().remove(); }
    t.cells[0].contents = "Cell sub";
    t.cells[0].paragraphs[0].appliedParagraphStyle = S.C;
    addPara(st, "NEXT SUB", S.C);
}
run("C26a section paragraph starts with a table (no number for the section)", function (d, S, st) { tableInSection(st, S, 0, "Section text"); });
run("C26b same, table after the first letters (negative control)", function (d, S, st) { tableInSection(st, S, 3, "Section text"); });
run("C26c section paragraph holds only a table", function (d, S, st) { tableInSection(st, S, 0, ""); });
run("C26d section paragraph starts with a table of body text, subsection after it in the story", function (d, S, st) {
    tableInSection(st, S, 0, "Section text");
    st.tables[0].cells[0].paragraphs[0].appliedParagraphStyle = S.body;
});
run("C27 section paragraph of three spaces, numbering turned off (excerpt control)", function (d, S, st) {
    onlyChapter(st, S);
    var p = addPara(st, "   ", S.B); p.bulletsAndNumberingListType = ListType.NO_LIST;
});
run("C28 subsection directly after the first chapter, same list, no table", function (d, S, st) {
    onlyChapter(st, S); addPara(st, "SUB", S.C);
});
run("C28b same, the subsection paragraph is three spaces (excerpt in skip warning)", function (d, S, st) {
    onlyChapter(st, S); addPara(st, "   ", S.C);
});
run("C29 section paragraph with numbering turned off locally, subsection after it", function (d, S, st) {
    onlyChapter(st, S);
    var p = addPara(st, "SECTION", S.B); p.bulletsAndNumberingListType = ListType.NO_LIST;
    addPara(st, "SUB", S.C);
});
run("C30 section style Number field empty", function (d, S, st) { S.B.numberingExpression = ""; });
run("C31 section style Number field is a label without ^2 (Section ^1^t)", function (d, S, st) { S.B.numberingExpression = "Section ^1^t"; });
run("C33 one section paragraph has an empty Number field (style is fine)", function (d, S, st) {
    var ps = st.paragraphs.everyItem().getElements();
    for (var k = 0; k < ps.length; k++) { if (ps[k].appliedParagraphStyle == S.B) { ps[k].numberingExpression = ""; break; } }
});
run("C34 section style Number field holds only a tab", function (d, S, st) { S.B.numberingExpression = "^t"; });
run("C35 one section paragraph on another list (styles all on Heads)", function (d, S, st) {
    var other = d.numberingLists.add({name: "Other"});
    var ps = st.paragraphs.everyItem().getElements();
    for (var k = 0; k < ps.length; k++) { if (ps[k].appliedParagraphStyle == S.B) { ps[k].appliedNumberingList = other; break; } }
});
run("C36 one subsection paragraph has a typed 0 (style is fine)", function (d, S, st) {
    var ps = st.paragraphs.everyItem().getElements();
    for (var k = 0; k < ps.length; k++) { if (ps[k].appliedParagraphStyle == S.C) { ps[k].numberingExpression = "^1.0.^3^t"; break; } }
});
run("C37 section style Number field holds only an em space (^m)", function (d, S, st) { S.B.numberingExpression = "^m"; });
run("C38 section style Number field holds only a figure space (^/)", function (d, S, st) { S.B.numberingExpression = "^/"; });
run("C39 section style Number field holds only ^f (prints visible characters, not spacing)", function (d, S, st) { S.B.numberingExpression = "^f"; });
run("C32 subsection field has a literal 0 in place of ^2 (no warning expected)", function (d, S, st) { S.C.numberingExpression = "^1.0.^3^t"; });
log.join("\n");
"""

pythoncom.CoInitialize()
app = win32com.client.Dispatch(os.environ.get("ID_PROGID", "InDesign.Application"))
print(app.Name, app.Version)
pdf_dir = os.environ.get("PDF_DIR", "").replace("\\", "/")
print(app.DoScript(lib + "var PDF_DIR = '" + pdf_dir + "';\n" + TEST, 1246973031))
