/* VDP for Word 1.1.0. Van Der Peet Legal. */
(function () {
  "use strict";

  var VERSION = "1.1.0";
  var YELLOW = "#FFFF00";
  var PROBE_STYLE = "VDP Level 2";
  var TOC_SWITCHES = '\\h \\z \\t "VDP Section,5,VDP Schedule,3,VDP Annexure,4" \\n 4-4';

  // Paragraph styles. builtIn = Word's own style (restyled in the VDP master); name = VDP style.
  var STYLES = {
    level1: { builtIn: "Heading1" },
    subheading: { builtIn: "Heading2" },
    level2: { name: "VDP Level 2" },
    level3: { name: "VDP Level 3" },
    level4: { name: "VDP Level 4" },
    level5: { name: "VDP Level 5" },
    body: { builtIn: "Normal" },
    body1: { name: "VDP Body 1" },
    body2: { name: "VDP Body 2" },
    body3: { name: "VDP Body 3" },
    body4: { name: "VDP Body 4" },
    section: { name: "VDP Section" },
    label: { name: "VDP Section Label" },
    party: { name: "VDP Party" },
    recital: { name: "VDP Recital" },
    definition: { name: "VDP Definition" },
    definitionA: { name: "VDP Definition (a)" },
    definitionI: { name: "VDP Definition (i)" },
    schedule: { name: "VDP Schedule", dash: true },
    schedule1: { name: "VDP Schedule Level 1" },
    schedule2: { name: "VDP Schedule Level 2" },
    schedule3: { name: "VDP Schedule Level 3" },
    annexure: { name: "VDP Annexure", dash: true }
  };

  if (typeof Office === "undefined") {
    // Opened in a browser, or Office could not be reached.
    var note = document.getElementById("status");
    if (note) { note.textContent = "This panel only works inside Word."; note.className = "status error"; }
    return;
  }

  // ------------------------------------------------------------------ helpers
  function supports(version) {
    try { return Office.context.requirements.isSetSupported("WordApi", version); } catch (e) { return false; }
  }

  // Word on Windows and Mac can edit a new document before it opens; Word on the web cannot.
  function canEditNewDocument() {
    try { return Office.context.requirements.isSetSupported("WordApiHiddenDocument", "1.3"); } catch (e) { return false; }
  }

  // Today's date as the firm writes it: 8 December 2026.
  var MONTHS = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"];
  function today() {
    var d = new Date();
    return d.getDate() + " " + MONTHS[d.getMonth()] + " " + d.getFullYear();
  }

  function Friendly(message) { this.message = message; this.friendly = true; }

  function setStatus(text, isError) {
    var el = document.getElementById("status");
    if (!el) return;
    el.textContent = text || "";
    el.className = text ? (isError ? "status error" : "status ok") : "status";
  }

  function report(error) {
    var message;
    if (error && error.friendly) message = error.message;
    else if (error && error.code === "ItemNotFound") message = "Word could not find what this button needs in the document.";
    else message = "Word could not do that here. " + ((error && error.message) || "");
    setStatus(message, true);
    // Ribbon buttons have no place to show a message, so open the panel.
    try { if (Office.addin && Office.addin.showAsTaskpane) Office.addin.showAsTaskpane(); } catch (e) { /* panel not available */ }
  }

  // Runs one batch against the document. Never rejects: failures go to the status line.
  function run(task, done) {
    setStatus("", false);
    return Word.run(task).then(function () { if (done) setStatus(done, false); }, report);
  }

  // Stops a button from half-working in a document that was not started from a VDP master.
  async function requireVdpStyles(context) {
    if (!supports("1.5")) return;
    var probe = context.document.getStyles().getByNameOrNullObject(PROBE_STYLE);
    probe.load("nameLocal");
    await context.sync();
    if (probe.isNullObject) {
      throw new Friendly("This document does not have the VDP styles. Start from New deed, or use Add VDP styles in the panel.");
    }
  }

  // ------------------------------------------------------------------ actions
  function applyStyle(key) {
    var spec = STYLES[key];
    return run(async function (context) {
      await requireVdpStyles(context);
      var paragraphs = context.document.getSelection().paragraphs;
      paragraphs.load("items/text");
      await context.sync();
      paragraphs.items.forEach(function (p) {
        if (spec.builtIn) p.styleBuiltIn = spec.builtIn; else p.style = spec.name;
        // Schedule and Annexure headings read "Schedule 1 – Title": the number is automatic, the dash is text.
        if (spec.dash && !/^\s*[–—-]/.test(p.text || "")) p.insertText("– ", "Start");
      });
      await context.sync();
    });
  }

  function newDocument(key, fillDate) {
    return run(async function (context) {
      var file = window.VDP_TEMPLATES && window.VDP_TEMPLATES[key];
      if (!file) throw new Friendly("That master is not included in this version.");
      var doc = context.application.createDocument(file);
      if (fillDate && canEditNewDocument()) {
        // The letter's [date] placeholder becomes today's date as plain text, so it never changes after the letter is sent.
        var hits = doc.body.search("[date]", { matchCase: true });
        hits.load("items");
        await context.sync();
        if (hits.items.length) hits.items[0].insertText(today(), "Replace").font.highlightColor = null;
      }
      doc.open();
      await context.sync();
    });
  }

  function definedTerm() {
    return run(async function (context) {
      var selection = context.document.getSelection();
      selection.load("isEmpty");
      await context.sync();
      if (selection.isEmpty) throw new Friendly("Select the term first.");
      selection.font.bold = true;
      await context.sync();
    });
  }

  function placeholder() {
    return run(async function (context) {
      var selection = context.document.getSelection();
      selection.load("isEmpty");
      selection.font.load("highlightColor");
      await context.sync();
      if (selection.isEmpty) {
        var inserted = selection.insertText("[insert]", "Replace");
        inserted.font.highlightColor = YELLOW;
        inserted.select();
      } else if ((selection.font.highlightColor || "").toUpperCase() === YELLOW) {
        selection.font.highlightColor = null;
      } else {
        selection.font.highlightColor = YELLOW;
      }
      await context.sync();
    });
  }

  function table() {
    return run(async function (context) {
      await requireVdpStyles(context);
      var selection = context.document.getSelection();
      var current = selection.parentTableOrNullObject;
      current.load("isNullObject");
      await context.sync();
      var target = current;
      if (current.isNullObject) {
        target = selection.insertTable(3, 3, "After", [["Heading", "Heading", "Heading"], ["", "", ""], ["", "", ""]]);
      }
      target.style = "VDP Table";
      target.headerRowCount = 1;
      target.styleBandedRows = false;
      target.styleBandedColumns = false;
      target.styleFirstColumn = false;
      target.styleLastColumn = false;
      target.styleTotalRow = false;
      await context.sync();
    });
  }

  // depth 1 = Level 1 headings only; depth 2 = Level 1 headings and subheadings.
  function contents(depth) {
    return run(async function (context) {
      if (!supports("1.5")) throw new Friendly("This version of Word cannot change the contents from a button. Right-click the contents and choose Update Field.");
      await requireVdpStyles(context);
      var tocs = context.document.body.fields.getByTypes(["TOC"]);
      tocs.load("items/code");
      await context.sync();
      var outline = '\\o "1-' + depth + '"';
      if (tocs.items.length) {
        var field = tocs.items[0];
        var code = field.code || "";
        field.code = /\\o\s*"\d-\d"/.test(code) ? code.replace(/\\o\s*"\d-\d"/, outline) : " TOC " + outline + " " + TOC_SWITCHES + " ";
        field.updateResult();
      } else {
        context.document.getSelection().insertField("Replace", "TOC", outline + " " + TOC_SWITCHES, false);
      }
      await context.sync();
    }, depth === 1 ? "Contents now shows Level 1 headings." : "Contents now shows Level 1 headings and subheadings.");
  }

  function updateFields() {
    return run(async function (context) {
      if (!supports("1.5")) throw new Friendly("This version of Word cannot update fields from a button. Press Ctrl+A, then F9.");
      var sections = context.document.sections;
      sections.load("items");
      var bodyFields = context.document.body.fields;
      bodyFields.load("items");
      await context.sync();
      bodyFields.items.forEach(function (f) { f.updateResult(); });
      await context.sync();
      // Headers and footers repeat the title, parties and draft status from the cover.
      var groups = [];
      sections.items.forEach(function (section) {
        groups.push(section.getHeader("Primary").fields, section.getFooter("Primary").fields);
      });
      groups.forEach(function (g) { g.load("items"); });
      await context.sync();
      groups.forEach(function (g) { g.items.forEach(function (f) { f.updateResult(); }); });
      await context.sync();
    }, "Fields updated.");
  }

  function addStyles() {
    return run(async function (context) {
      if (!supports("1.6")) throw new Friendly("This version of Word cannot import styles. Start from New deed instead.");
      var file = window.VDP_TEMPLATES && window.VDP_TEMPLATES.deed;
      var styles = context.application.retrieveStylesFromBase64(file);
      await context.sync();
      context.document.importStylesFromJson(styles.value);
      await context.sync();
    }, "VDP styles added. Check the numbering on the first clause you format.");
  }

  // ------------------------------------------------------------------ registry
  var ACTIONS = {
    newDeed: function () { return newDocument("deed"); },
    newLetter: function () { return newDocument("letter", true); },
    contents1: function () { return contents(1); },
    contents2: function () { return contents(2); },
    updateFields: updateFields,
    definedTerm: definedTerm,
    placeholder: placeholder,
    table: table,
    addStyles: addStyles
  };
  Object.keys(STYLES).forEach(function (key) {
    ACTIONS[key] = function () { return applyStyle(key); };
  });

  // Ribbon buttons. Each FunctionName in the manifest is "vdp_" + the action name.
  Object.keys(ACTIONS).forEach(function (name) {
    Office.actions.associate("vdp_" + name, function (event) {
      var finish = function () { event.completed(); };
      ACTIONS[name]().then(finish, finish);
    });
  });

  // Panel buttons.
  Office.onReady(function () {
    var buttons = document.querySelectorAll("[data-run]");
    Array.prototype.forEach.call(buttons, function (button) {
      button.addEventListener("click", function () {
        var action = ACTIONS[button.getAttribute("data-run")];
        if (action) action();
      });
    });
    var version = document.getElementById("version");
    if (version) version.textContent = VERSION;
  });

  window.VDP = { actions: ACTIONS, version: VERSION };
})();
