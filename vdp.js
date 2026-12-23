/* VDP for Word 1.3.0. Van Der Peet Legal. */
(function () {
  "use strict";

  var VERSION = "1.3.0";
  var YELLOW = "#FFFF00";
  var PROBE_STYLE = "VDP Level 2";
  // Numbered Level 2 headings (1.1 Definitions) in documents built from the firm's precedents.
  var LEVEL2_HEADING = "VDP Level 2 Heading";
  // The letter master's date placeholder, exactly as it is stored in word/document.xml.
  var DATE_RUN = '<w:r><w:rPr><w:highlight w:val="yellow"/></w:rPr><w:t xml:space="preserve">[date]</w:t></w:r>';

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
    letterA: { name: "VDP Letter (a)" },
    letterI: { name: "VDP Letter (i)" },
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

  // Today's date as the firm writes it: 9 December 2026.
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

  function showPanel() {
    try { if (Office.addin && Office.addin.showAsTaskpane) Office.addin.showAsTaskpane(); } catch (e) { /* panel not available */ }
  }

  function report(error) {
    var message;
    if (error && error.friendly) message = error.message;
    else if (error && error.code === "ItemNotFound") message = "Word could not find what this button needs in the document.";
    else message = "Word could not do that here. " + ((error && error.message) || "");
    setStatus(message, true);
    // Ribbon buttons have no place to show a message, so open the panel.
    showPanel();
  }

  // Runs one batch against the document. Never rejects: failures go to the status line.
  function run(task, done) {
    setStatus("", false);
    return Word.run(task).then(function () { if (done) setStatus(done, false); }, report);
  }

  // Stops a button from half-working in a document that does not have the style it needs.
  async function requireStyle(context, name) {
    if (!supports("1.5")) return;
    var styles = context.document.getStyles();
    var probe = styles.getByNameOrNullObject(PROBE_STYLE);
    var style = name === PROBE_STYLE ? probe : styles.getByNameOrNullObject(name);
    probe.load("nameLocal");
    style.load("nameLocal");
    await context.sync();
    if (probe.isNullObject) {
      throw new Friendly("This document does not have the VDP styles. Start from New deed or New letter, or use Add VDP styles in the panel.");
    }
    if (style.isNullObject) {
      // A document started before this style was added to the masters.
      throw new Friendly("This document does not have the " + name + " style. Use Add VDP styles in the panel, or start from New deed or New letter.");
    }
  }
  function requireVdpStyles(context) { return requireStyle(context, PROBE_STYLE); }

  // ------------------------------------------------------------------ zip (for the dated letter)
  // A .docx is a zip. The dated letter is written as a plain zip (no compression) from the master's parts.
  var CRC_TABLE = null;
  function crc32(bytes) {
    if (!CRC_TABLE) {
      CRC_TABLE = [];
      for (var n = 0; n < 256; n++) {
        var c = n;
        for (var k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1;
        CRC_TABLE[n] = c >>> 0;
      }
    }
    var crc = 0xFFFFFFFF;
    for (var i = 0; i < bytes.length; i++) crc = CRC_TABLE[(crc ^ bytes.charCodeAt(i)) & 0xFF] ^ (crc >>> 8);
    return (crc ^ 0xFFFFFFFF) >>> 0;
  }
  function u16(n) { return String.fromCharCode(n & 0xFF, (n >>> 8) & 0xFF); }
  function u32(n) { return String.fromCharCode(n & 0xFF, (n >>> 8) & 0xFF, (n >>> 16) & 0xFF, (n >>> 24) & 0xFF); }

  // files: [[name, bytes as a binary string]]. Returns the zip as base64.
  function zipBase64(files) {
    var out = [], central = [], offset = 0;
    files.forEach(function (file) {
      var name = file[0], data = file[1], crc = crc32(data);
      // version 2.0, no flags, stored, 1 January 1980 00:00, crc, sizes, name length
      var common = u16(20) + u16(0) + u16(0) + u16(0) + u16(0x21) + u32(crc) + u32(data.length) + u32(data.length) + u16(name.length);
      var local = "PK\x03\x04" + common + u16(0) + name;
      central.push("PK\x01\x02" + u16(20) + common + u16(0) + u16(0) + u16(0) + u16(0) + u32(0) + u32(offset) + name);
      out.push(local, data);
      offset += local.length + data.length;
    });
    var directory = central.join("");
    out.push(directory, "PK\x05\x06" + u16(0) + u16(0) + u16(files.length) + u16(files.length) + u32(directory.length) + u32(offset) + u16(0));
    return btoa(out.join(""));
  }

  // The letter master with [date] replaced by dateText as plain text, so the date never changes after the letter is sent.
  function datedLetter(dateText) {
    var parts = window.VDP_TEMPLATES && window.VDP_TEMPLATES.letterParts;
    if (!parts) return null;
    var dated = false;
    var files = parts.map(function (part) {
      var data = atob(part[1]);
      if (part[0] === "word/document.xml" && data.indexOf(DATE_RUN) >= 0) {
        data = data.replace(DATE_RUN, function () { return '<w:r><w:t xml:space="preserve">' + dateText + "</w:t></w:r>"; });
        dated = true;
      }
      return [part[0], data];
    });
    return dated ? zipBase64(files) : null;
  }

  // ------------------------------------------------------------------ actions
  function applyStyle(key) {
    var spec = STYLES[key];
    return run(async function (context) {
      await requireStyle(context, spec.name || PROBE_STYLE);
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

  function newDocument(key) {
    return run(async function (context) {
      var file = window.VDP_TEMPLATES && window.VDP_TEMPLATES[key];
      if (!file) throw new Friendly("That master is not included in this version.");
      context.application.createDocument(file).open();
      await context.sync();
    });
  }

  // Opens a letter dated today. If the dated copy cannot be made or opened, the master opens with [date] to type.
  function newLetter() {
    var dated = null;
    try { dated = datedLetter(today()); } catch (e) { dated = null; }
    if (!dated) return newDocument("letter");
    setStatus("", false);
    return Word.run(async function (context) {
      context.application.createDocument(dated).open();
      await context.sync();
    }).then(null, function () { return newDocument("letter"); });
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

  // The contents field. Level 1 only, or Level 1 with Level 2 headings and subheadings.
  // Page numbers are left off annexures (level 4), whose pages carry none.
  function contentsCode(depth, hasLevel2Heading) {
    var custom = "VDP Section,5,VDP Schedule,3,VDP Annexure,4" + (depth > 1 && hasLevel2Heading ? "," + LEVEL2_HEADING + ",6" : "");
    return '\\o "1-' + depth + '" \\h \\z \\t "' + custom + '" \\n 4-4';
  }

  function onTheWeb() {
    try { return Office.context.platform === Office.PlatformType.OfficeOnline; } catch (e) { return false; }
  }

  function contents(depth) {
    return run(async function (context) {
      if (onTheWeb()) throw new Friendly("Word on the web cannot rebuild a contents page. Open the document in the Word desktop app and use this button there.");
      if (!supports("1.5")) throw new Friendly("This version of Word cannot change the contents from a button. Right-click the contents and choose Update Field.");
      await requireVdpStyles(context);
      var level2 = context.document.getStyles().getByNameOrNullObject(LEVEL2_HEADING);
      level2.load("nameLocal");
      var tocs = context.document.body.fields.getByTypes(["TOC"]);
      tocs.load("items/code");
      await context.sync();
      var code = contentsCode(depth, !level2.isNullObject);
      var field;
      if (tocs.items.length) {
        // Rewrite the whole code: switches left from another setting would keep Level 2 headings in, or out.
        field = tocs.items[0];
        field.code = " TOC " + code + " ";
        field.updateResult();
      } else {
        field = context.document.getSelection().insertField("Replace", "TOC", code, false);
      }
      await context.sync();
      field.result.load("text");
      await context.sync();
      if (/^\s*Error!/.test(field.result.text || "")) {
        throw new Friendly("Word found no headings for the contents. Apply the clause levels first, then try again.");
      }
    }, depth === 1 ? "Contents now shows Level 1 headings." : "Contents now shows Level 1 headings, Level 2 headings and subheadings.");
  }

  function updateFields() {
    return run(async function (context) {
      if (onTheWeb()) throw new Friendly("Word on the web cannot update the contents. Open the document in the Word desktop app and use this button there.");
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

  // Cross-references (Insert > Cross-reference) keep their old numbers until they are updated.
  // Updates them all, then selects the first one whose text has been deleted.
  function crossReferences() {
    return run(async function (context) {
      if (!supports("1.5")) throw new Friendly("This version of Word cannot update cross-references from a button. Press Ctrl+A, then F9.");
      var refs = context.document.body.fields.getByTypes(["Ref", "PageRef", "NoteRef"]);
      refs.load("items/code");
      await context.sync();
      // Page numbers inside the contents belong to the contents: Update refreshes those.
      var items = refs.items.filter(function (f) { return !/_Toc\d/.test(f.code || ""); });
      if (!items.length) { setStatus("This document has no cross-references.", false); return; }
      items.forEach(function (f) { f.updateResult(); });
      await context.sync();
      items.forEach(function (f) { f.result.load("text"); });
      await context.sync();
      var broken = items.filter(function (f) { return /^\s*Error!/.test(f.result.text || ""); });
      if (broken.length) {
        broken[0].select();
        await context.sync();
        throw new Friendly(broken.length === 1
          ? "Cross-references updated, but 1 points to text that was deleted. It is selected: delete it, or insert it again from Insert > Cross-reference."
          : "Cross-references updated, but " + broken.length + " point to text that was deleted. The first is selected: delete it, or insert it again from Insert > Cross-reference.");
      }
      setStatus(items.length === 1 ? "1 cross-reference updated." : items.length + " cross-references updated.", false);
    });
  }

  function addStyles() {
    return run(async function (context) {
      if (!supports("1.6")) throw new Friendly("This version of Word cannot import styles. Start from New deed or New letter instead.");
      // A letter takes its styles from the letter master (Heading 1 at body size); anything else from the deed master.
      var letter = context.document.getStyles().getByNameOrNullObject("VDP Letter Subject");
      letter.load("nameLocal");
      await context.sync();
      var file = window.VDP_TEMPLATES && window.VDP_TEMPLATES[letter.isNullObject ? "deed" : "letter"];
      var styles = context.application.retrieveStylesFromBase64(file);
      await context.sync();
      context.document.importStylesFromJson(styles.value);
      await context.sync();
    }, "VDP styles added. Check the numbering on the first clause you format.");
  }

  // ------------------------------------------------------------------ registry
  var ACTIONS = {
    newDeed: function () { return newDocument("deed"); },
    newLetter: newLetter,
    contents1: function () { return contents(1); },
    contents2: function () { return contents(2); },
    updateFields: updateFields,
    crossRefs: crossReferences,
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

  window.VDP = { actions: ACTIONS, version: VERSION, datedLetter: datedLetter, contentsCode: contentsCode };
})();
