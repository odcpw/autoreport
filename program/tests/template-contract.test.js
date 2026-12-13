const test = require("node:test");
const assert = require("node:assert/strict");
const path = require("node:path");
const { spawnSync } = require("node:child_process");
const { ROOT } = require("./helpers");

const templates = [
  "Vorlage IST-Aufnahme-Bericht d.V01.docx",
  "Vorlage IST-Aufnahme-Bericht f.V01.docx",
  "Vorlage IST-Aufnahme-Bericht i.V01.docx",
];

const ooxmlAvailable = spawnSync("ooxml", ["--json", "capabilities"], { encoding: "utf8" }).status === 0;

test("Word templates are valid and expose the required Chapter 0 markers", { skip: !ooxmlAvailable && "ooxml CLI not installed" }, () => {
  templates.forEach((name) => {
    const file = path.join(ROOT, "..", "templates", name);
    const validation = spawnSync("ooxml", ["validate", "--strict", file], { encoding: "utf8" });
    assert.equal(validation.status, 0, validation.stderr || validation.stdout);
    const extraction = spawnSync("ooxml", ["docx", "text", file, "--json"], { encoding: "utf8" });
    assert.equal(extraction.status, 0, extraction.stderr || extraction.stdout);
    assert.match(extraction.stdout, /CHAPTER0_FRONT_MATTER\$\$/);
    assert.match(extraction.stdout, /CHAPTER0\$\$/);
    assert.match(extraction.stdout, /SPIDER\$\$/);
  });
});

test("original Word templates retain all ten assessment chapters, thermometers and observations", async () => {
  const fs = require("node:fs");
  const {loadBrowserScripts} = require("./helpers");
  const {AutoBerichtWordDocxZip} = loadBrowserScripts(["mini/shared/word-docx-zip.js"], {Blob, Response, DecompressionStream});
  const markers = ["CHAPTER0_FRONT_MATTER", "CHAPTER0", "CHAPTER4.8", "SPIDER"];
  for (let chapter = 1; chapter <= 10; chapter++) markers.push("CHAPTER" + chapter, "THERMO" + chapter);
  for (const name of templates.slice(0, 2)) {
    const source = fs.readFileSync(path.join(ROOT, "..", "templates", name));
    const entries = await AutoBerichtWordDocxZip.unzipAllEntries(source.buffer.slice(source.byteOffset,source.byteOffset+source.byteLength));
    assert.ok(!entries.some(e => e.name.includes("vbaProject")));
    const xml = new TextDecoder().decode(entries.find(e => e.name === "word/document.xml").data);
    const text = xml.replace(/<[^>]+>/g, "");
    for (const marker of markers) assert.ok(text.includes(marker + "$$"), name + " " + marker);
  }
});
