const { test } = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const crypto = require("node:crypto");
const XLSX = require("../libs/sheetjs/xlsx.full.min.js");
const { ROOT, loadBrowserScripts } = require("./helpers");

const api = (globals = {}) => loadBrowserScripts(["mini/shared/self-assessment.js"], { XLSX, ...globals }).AutoBerichtAsaV2;
const plain = (value) => JSON.parse(JSON.stringify(value));
const readSeed = (language) => JSON.parse(fs.readFileSync(path.join(ROOT, "data", "seed", `asa_v2_${language}.json`)));
const q1 = "IS-01.01";
const q2 = "IS-01.02";
const iso = "IS-02.15";

function exampleWorkbook(lang = "de") {
  const w = XLSX.utils.book_new();
  const fr = lang === "fr";
  const word = (de, french) => fr ? french : de;
  const append = (name, rows) => {
    const sheet = XLSX.utils.aoa_to_sheet(rows);
    XLSX.utils.book_append_sheet(w, sheet, name);
    return sheet;
  };
  const id = word("Frage-Nr.", "Nº de question"), ch = word("Kapitel", "Chapitre");
  const yes = word("Ja", "Oui"), no = word("Nein", "Non");
  const field = word("Frage", "Question"), units = ["exact  text\nkept?", "test B?", "test ISO?"];
  append("Arbitrary A", [
    ["title"], [id, ch, field, "", "", word("Bewertung Suva", "Évaluation Suva")],
    [q2, 1, units[1], "ignore", "", "0 %", "source B", "recommend B"],
    [iso, 2, units[2], "", "", "N/A", "descriptive observation"],
    [q1, 1, units[0], "", "", 0.5],
  ]);
  const company = append("Arbitrary B", [
    [word("Betriebsangabe", "Rubrique"), word("Angaben der Firma", "Données de l’entreprise"), "hint"],
    ["Site", "site A", "description"],
  ]);
  company.B2 = { t: "n", v: 45000, z: "yyyy-mm-dd" };
  append("Arbitrary C", [
    [ch, word("Thema", "Thème")], [1, "title1", 1, 1, "62.5%", 1, "field visit"], [2, "title2"],
  ]);
  const s = append("Arbitrary D", [
    ["Preamble"], [], [id, ch, field, word("Antwort", "Réponse"), "note", "evidence"],
    [q1, 1, units[0], yes, "note", "1A"], [q2, 1, units[1], no], [iso, 2, units[2], yes, "ISO sample"],
  ]);
  s.C4.c = [{ a: "anonymous", t: "hint\nsecond line" }];
  append("Arbitrary E", [
    ["Code", ch], ["1A", "1 title", "Attachment A", "generic sample", "evidence note", q2],
  ]);
  append("Arbitrary F", [
    [id, ch, field, word("EKAS-Nr. 6074", "N° CFST 6074")], [q1, "1 title", "", "1.1", "Major", "FK", "dimension"],
  ]);
  append("Arbitrary G", [
    [ch, "", "", "", "", word("Massnahmenvorschläge", "Mesures proposées")],
    ["1 title", "", "", "", "finding", "• suggestion 1\n• suggestion 2", "owner"],
    [word("Priorität", "Priorité"), id, ch], [], ["1", q1, "1", "2026-08-01", "agreed", "target", "owner", "2026-09-01"],
    Array(8).fill(word("EKAS-Major-Fragen", "Questions Major")), ["computed row"],
  ]);
  append("Arbitrary H", [
    [word("Kapitel V14", "Chapitre V14"), word("V14-Nr.", "Nº V14")],
    [1, "1.0", "context", "sample", "use", q1, "current", "note"],
  ]);
  return w;
}

test("both languages bind worksheet roles and question records independently of row order", () => {
  const model = api();
  for (const lang of ["de", "fr"]) {
    const w = exampleWorkbook(lang);
    const d = model.parseWorkbook(w);
    assert.equal(d.language, lang);
    assert.equal(d.questions[0].text, "exact  text\nkept?");
    assert.equal(d.questions[0].help, "hint\nsecond line");
    assert.equal(d.questions[0].suva, 0.5);
    assert.equal(d.questions[0].firm, "yes");
    assert.equal(d.questions[0].classification, "Major");
    assert.equal(d.questions[0].culture, "dimension");
    assert.equal(d.questions[1].suva, 0);
    assert.equal(d.questions[1].suvaNote, "source B");
    assert.deepEqual(plain(d.questions[1].attachmentCodes), ["1A"]);
    assert.equal(d.questions[2].kind, "context");
    assert.equal(d.questions[2].firmNote, "ISO sample");
    assert.equal(d.company[0].value, "2023-03-15");
    assert.equal(d.attachments[0].reference, "evidence note");
    assert.equal(d.actions.length, 1);
    assert.equal(d.actions[0].slot, 2);
    assert.equal(d.actions[0].measure, "agreed");
    assert.deepEqual(plain(d.chapters[0].measures), ["suggestion 1", "suggestion 2"]);
    assert.deepEqual(plain(d.v14[0].questionIds), [q1]);
    const [one, two] = model.chapterScores(d);
    assert.equal(one.firm, 0.5);
    assert.equal(one.suvaCalculated, 0.25);
    assert.equal(one.suva, 0.625);
    assert.equal(two.total, 0);
    assert.equal(two.suva, null);
    assert.equal(two.firm, null);
    d.questions[0].suva = "na";
    d.questions[1].firm = null;
    assert.equal(model.chapterScores(d)[0].suvaCalculated, 0);
    assert.equal(model.chapterScores(d)[0].firmOpen, 1);
    assert.equal(model.chapterScores(d)[0].suvaNA, 1);
  }
});

test("unexpected answers, wrong chapters, duplicate and joined unknown IDs fail before updating a project", () => {
  const model = api();
  for (const [sheet, cell, value] of [
    ["Arbitrary D", "D4", "75%"], ["Arbitrary A", "F3", 0.1], ["Arbitrary C", "E2", 1.2],
    ["Arbitrary D", "A5", q1], ["Arbitrary D", "B4", 5], ["Arbitrary A", "A3", "IS-04.28"],
  ]) {
    const w = exampleWorkbook();
    w.Sheets[sheet][cell].v = value;
    assert.throws(() => model.parseWorkbook(w), new RegExp(sheet));
  }
});

test("stable-ID reimport preserves edits and explicit clears, tombstones and links, accepts changes on untouched inputs", () => {
  const model = api(), w = exampleWorkbook();
  const original = model.mergeAssessment(null, model.parseWorkbook(w));
  original.questions[0].firm = "na";
  original.questions[0].firmNote = "";
  original.questions[0].findingType = "positive";
  original.questions[0].photoIds = ["p-a"];
  original.questions[0].fk = "local";
  original.questions[1].recommendation = "local recommendation";
  original.chapters[0].measures = [];
  original.scope = "core";
  original.actions = [{ slot: 8, measure: "from app" }];
  original.removedActionSlots = [2];
  original.nextActionSlot = 9;
  const next = model.parseWorkbook(w);
  next.questions[0].firm = "no";
  next.questions[0].text = "new catalog label";
  next.questions[0].firmNote = "input";
  next.questions[1].firmNote = "new external field";
  next.questions.reverse();
  next.chapters[0].measures = ["external suggestion"];
  const merged = model.mergeAssessment(original, next);
  assert.equal(merged.questions[2].id, q1);
  assert.equal(merged.questions[2].firm, "na");
  assert.equal(merged.questions[2].firmNote, "");
  assert.equal(merged.questions[2].text, "new catalog label");
  assert.equal(merged.questions[2].findingType, "positive");
  assert.equal(merged.questions[2].fk, "local");
  assert.deepEqual(merged.questions[2].photoIds, ["p-a"]);
  assert.equal(merged.questions[1].firmNote, "new external field");
  assert.equal(merged.questions[1].recommendation, "local recommendation");
  assert.deepEqual(plain(merged.chapters[0].measures), []);
  assert.deepEqual(plain(merged.actions), [{ slot: 8, measure: "from app" }]);
  assert.equal(merged.nextActionSlot, 9);
  assert.equal(merged.scope, "core");
  const repeat = model.mergeAssessment(merged, next);
  assert.deepEqual(plain(repeat), plain(merged));
});


test("a firm-only sheet refresh leaves internal source evidence, findings, ratings, actions and V14 data intact", () => {
  const model = api(), w = exampleWorkbook();
  const a = model.mergeAssessment(null, model.parseWorkbook(w));
  const stripped = { SheetNames: ["Arbitrary D"], Sheets: { "Arbitrary D": w.Sheets["Arbitrary D"] } };
  stripped.Sheets["Arbitrary D"].D4.v = "Nein";
  const next = model.mergeAssessment(a, model.parseWorkbook(stripped));
  assert.equal(next.questions[0].firm, "no");
  assert.equal(next.questions[0].suva, 0.5);
  assert.equal(next.questions[0].classification, "Major");
  assert.equal(next.attachments[0].reference, "evidence note");
  assert.equal(next.chapters[0].title, "title1");
  assert.equal(next.chapters[0].override, 0.625);
  assert.equal(next.chapters[0].findings, "finding");
  assert.equal(next.actions[0].measure, "agreed");
  assert.equal(next.v14[0].id, "1.0");
});

test("public catalogs are blank, localized and have the agreed stable inventory and profiles", async () => {
  const model = api({
    fetch: async (url) => ({ ok: true, json: async () => readSeed(url.match(/(de|fr)\.json$/)[1]) }),
  });
  assert.equal(await model.loadSeed("it-CH"), null);
  const de = await model.loadSeed("de-CH"), fr = await model.loadSeed("fr-CH");
  for (const d of [de, fr]) {
    assert.equal(d.questions.length, 125);
    assert.equal(crypto.createHash("sha256").update(d.questions.map(q => q.id).join("\n")).digest("hex"),
      "2c18e2c9289aaf023e46a73ac86309de68471eb94d2f32e18feae28d874d410c");
    assert.ok(d.questions.every(q => q.firm === null && q.suva === null && !q.firmNote && !q.suvaNote && !q.recommendation && q.help));
    assert.equal(d.questions.filter(q => q.kind === "context").length, 1);
    assert.equal(d.questions.find(q => q.kind === "context").id, iso);
    assert.ok(d.questions.filter(q=>q.classification === "Major").length === 13);
    assert.ok(d.questions.filter(q=>q.classification === "Minor").length === 27);
    assert.equal(d.company.length, 15);
    assert.ok(d.company.every(c => c.value === ""));
    assert.equal(d.attachments.length, 21);
    assert.ok(d.attachments.every(a => a.reference === ""));
    assert.equal(d.actions.length + d.v14.length, 0);
    assert.equal(d.chapters.length, 13);
    assert.ok(d.chapters.every(c => c.override === null && !c.findings && c.measures.length === 4));
    const { core, all } = model.chartProfiles(d);
    assert.deepEqual(plain(all.map(c => c.total)), [11,14,14,12,11,7,9,5,17,8,7,3,6]);
    assert.equal(core.length, 11);
    assert.equal(all.length, 13);
    assert.ok(all.every(c => c.firm === null && c.suva === null));
  }
  assert.deepEqual(de.questions.map(q=>q.id),fr.questions.map(q=>q.id));
  assert.ok(de.questions.every((q,i) => q.text !== fr.questions[i].text));
  const next = await model.loadSeed("de");
  de.questions[0].firm = "yes";
  assert.equal(next.questions[0].firm, null);
  await assert.rejects(() => api({ fetch: async () => ({ ok: true, json: async () => ({ version: 2 }) }) }).loadSeed("de"));
});

test("a compact company return updates the firm's inputs without replacing the full private catalog", async () => {
  const model = api({ fetch: async url => ({ ok: true, json: async () => readSeed(url.includes("_fr.") ? "fr" : "de") }) });
  for (const lang of ["de", "fr"]) {
    const fr = lang === "fr";
    const yes = fr ? "Oui" : "Ja";
    const no = fr ? "Non" : "Nein";
    const full = await model.loadSeed(lang);
    const workbook = XLSX.utils.book_new();
    const add = (name, rows) => XLSX.utils.book_append_sheet(workbook, XLSX.utils.aoa_to_sheet(rows), name);
    add("Instructions", [["ASA"]]);
    add("Information", [
      fr ? ["Rubrique", "Données de l’entreprise"] : ["Betriebsangabe", "Angaben der Firma"],
      ...full.company.filter(field => field.id !== 8).map(field => [field.label, "field " + field.id]),
      [fr ? "Annexes" : "Anhänge"],
      ["Code", fr ? "Pièce et exemple" : "Unterlage und Beispiel"],
      ...full.attachments.map(file => [file.code, file.example]),
    ]);
    const seen = new Set();
    add("Formular", [
      [fr ? "Nº de question" : "Frage-Nr.", fr ? "Chapitre" : "Kapitel", fr ? "Question" : "Frage", fr ? "Réponse" : "Antwort"],
      ...full.questions.map((q, i) => {
        const codes = q.attachmentCodes.filter(code => !seen.has(code));
        codes.forEach(code => seen.add(code));
        const answer = i === 0 ? no : i === 1 ? yes : i === 2 ? "N/A" : null;
        return [q.id, q.chapter, q.text, answer, q.kind === "context" ? "ISO 9001" : "", codes.join(", ")];
      }),
    ]);
    const incoming = model.parseWorkbook(workbook);
    assert.equal(incoming.company.length, 14);
    assert.equal(incoming.questions.flatMap(q => q.attachmentCodes).length, 21);
    assert.equal(incoming.questions[0].help, "");

    // Match real existing cases, where the private data came from an earlier workbook.
    // These values are part of the original import baseline, not protected local edits.
    full.questions[0].suva = 0;
    full.questions[0].suvaNote = "Private source";
    full.questions[0].recommendation = "Private recommendation";
    full.company[7].value = "Private certificates";
    full.attachments[0].reference = "retained.pdf";
    full.chapters[0].override = 0;
    full.chapters[0].findings = "Private finding";
    full.actions = [{ slot: 1, measure: "Private action" }];
    full.v14 = [{ id: "1.1.1", note: "Private archive" }];
    const previous = model.mergeAssessment(null, full);
    const merged = await model.applyWorkbook(previous, incoming);
    assert.deepEqual(plain(merged.company.map(c => c.id)), plain(previous.company.map(c => c.id)));
    assert.ok(merged.company.every(c => c.value === (c.id === 8 ? "Private certificates" : "field " + c.id)));
    assert.deepEqual(plain(merged.questions.map(q => [q.help, q.attachmentCodes, q.ekasId, q.culture])),
      plain(previous.questions.map(q => [q.help, q.attachmentCodes, q.ekasId, q.culture])));
    assert.deepEqual(plain(merged.attachments), plain(previous.attachments));
    assert.deepEqual(plain(merged.v14), plain(previous.v14));
    assert.deepEqual(plain(merged.actions), plain(previous.actions));
    assert.equal(merged.chapters[0].findings, previous.chapters[0].findings);
    assert.equal(merged.questions[0].suvaNote, previous.questions[0].suvaNote);
    assert.equal(merged.questions[0].recommendation, previous.questions[0].recommendation);
    assert.deepEqual(plain(merged.questions.slice(0, 4).map(q => q.firm)), ["no", "yes", "na", null]);
    assert.equal(merged.questions.find(q => q.kind === "context").firmNote, "ISO 9001");
    assert.equal(model.chapterScores(merged)[0].firm, 0.5);
    assert.equal(model.chapterScores(merged)[0].suva, 0);
    const fresh = await model.applyWorkbook(null, incoming);
    assert.equal(fresh.company.length, 15);
    assert.equal(fresh.questions.flatMap(q => q.attachmentCodes).length, 45);
    assert.equal(fresh.questions.filter(q => q.help).length, 125);
    assert.equal(model.chapterScores(fresh)[0].suva, null);
    assert.deepEqual(plain(await model.applyWorkbook(merged, incoming)), plain(merged));
  }
});
