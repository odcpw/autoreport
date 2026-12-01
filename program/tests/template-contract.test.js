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

test("published ASA v2 Word templates have only reviewed parts and all native insertion markers", async () => {
  const fs = require("node:fs");
  const {loadBrowserScripts} = require("./helpers");
  const {AutoBerichtWordDocxZip} = loadBrowserScripts(["mini/shared/word-docx-zip.js"], {Blob, Response, DecompressionStream});
  const markers = ["TITLE","CONTENTS","GLOSSARY","FRONT","SUMMARY","COMPARISON","SAMPLES4","ACTIONPLAN","BEGIN12","END12","BEGIN13","END13"];
  for (let chapter=1; chapter<=13; chapter++) {
    for (const field of ["CHAPTER","POSITIVE","IMPROVE","SOLUTIONS","PHOTOS"]) markers.push(field+chapter);
  }
  for (const lang of ["DE","FR"]) {
    const source = fs.readFileSync(path.join(ROOT,"..","templates",`Vorlage IST-Aufnahme-Bericht v2 ${lang}.docx`));
    const entries = await AutoBerichtWordDocxZip.unzipAllEntries(source.buffer.slice(source.byteOffset,source.byteOffset+source.byteLength));
    assert.deepEqual(Array.from(entries,e=>e.name).sort(),["[Content_Types].xml","_rels/.rels","word/_rels/document.xml.rels","word/document.xml","word/footer1.xml","word/settings.xml","word/styles.xml"].sort());
    const parts = Object.fromEntries(entries.map(e=>[e.name, Buffer.from(e.data).toString("utf8")]));
    assert.doesNotMatch(Object.values(parts).join(""),/TargetMode="External"|w:(?:comment|ins|del|object|drawing|hyperlink|altChunk)\b|macroEnabled|vbaProject/);
    const body = parts["word/document.xml"];
    assert.deepEqual([...body.matchAll(/<w:t>([A-Z0-9]+)_V2\$\$<\/w:t>/g)].map(m=>m[1]).sort(),markers.slice().sort());
    for (const bookmark of ["asa_foreword","asa_summary","asa_profile","asa_actions",...Array.from({length:13},(_,i)=>`asa_ch${i+1}`)]) assert.ok(body.includes(`w:name="${bookmark}"`));
    for (const style of ["Contents","ListText","Light","TableHeader","TableBody"]) assert.ok(parts["word/styles.xml"].includes(`w:styleId="${style}"`));
  }
});
