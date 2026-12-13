const test = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const { spawnSync } = require("node:child_process");
const { ROOT } = require("./helpers");

let chromium;
try { ({ chromium } = require("playwright")); } catch { /* Optional browser integration. */ }
const binary = [process.env.CHROME_BIN, chromium?.executablePath(), "/usr/bin/chromium"].find(file => file && fs.existsSync(file) && spawnSync(file, ["--version"]).status === 0);

test("Excel action plans use approved actions and preserve the legacy report workflow", {
  skip: !chromium || !binary ? "Chromium and Playwright required for native spreadsheet XML" : false,
}, async t => {
  const browser = await chromium.launch({executablePath: binary, args: ["--no-sandbox"]});
  t.after(() => browser.close());
  const page = await browser.newPage();
  await page.route("http://localhost/autobericht", route => route.fulfill({contentType: "text/html", body: "<!doctype html>"}));
  await page.goto("http://localhost/autobericht");
  for (const script of ["word-docx-zip.js", "report-rows.js", "word-v2.js", "io-sidecar.js"]) {
    await page.addScriptTag({path: path.join(ROOT, "mini/shared", script)});
  }
  for (const [language, templateCode, legacy] of [["de", "d", false], ["fr", "f", false], ["it", "i", true]]) {
    const filename = `Vorlage Aktionsplan ${templateCode}.V01.xlsx`;
    const template = fs.readFileSync(path.join(ROOT, "..", "templates", filename)).toString("base64");
    const result = await page.evaluate(async ({language, filename, template, legacy}) => {
      const dir = await navigator.storage.getDirectory();
      const templates = await dir.getDirectoryHandle("templates", {create:true});
      const original = await templates.getFileHandle(filename, {create:true});
      const writer = await original.createWritable();
      await writer.write(Uint8Array.from(atob(template), c => c.charCodeAt(0)));
      await writer.close();
      const legacyRow = {id:"1.1.1", workstate:{done:true, includeFinding:true, findingText:"legacy finding", recommendationText:"legacy advice"}};
      const project = {meta:{locale:language},chapters:[{id:"1",rows:[legacyRow]}]};
      if (!legacy) project.asaV2 = {
        version:2, language, scope:"core", company:[],
        chapters:[{id:1,title:"Test",measures:["unused proposal"]}],
        questions:[{id:"IS-01.01",chapter:1,text:"Test question",suvaNote:"private source note",recommendation:"unselected advice"}],
        actions:[
          {slot:31,evidence:"Observed example",questionId:"IS-01.01",chapter:"1",measure:"=literal action",priority:"1",owner:"Owner 1",due:"2027-02-01",successCriteria:"Success 1",checkDate:"2027-04-05"},
          {slot:12,chapter:"1",measure:"Chapter-only action",due:"after review"},
          ...Array.from({length:5},(_,i)=>({slot:i+60,chapter:"1",measure:"Extra "+i})),
          {slot:22,chapter:"12",measure:"Excluded scope"},{slot:14,chapter:"1",measure:""},
        ],
      };
      const api = window.AutoBerichtSidecar.init({state:{project},runtime:{dirHandle:dir},i18n:{t:k=>k},setStatus(){},debug:{logLine(){}}}, {stateHelpers:{}});
      const {savedAs} = await api.exportActionPlanExcel();
      const folder = await dir.getDirectoryHandle("outputs");
      const file = await (await folder.getFileHandle(savedAs.split("/").pop())).getFile();
      const entries = await window.AutoBerichtWordDocxZip.unzipAllEntries(await file.arrayBuffer());
      const parser = new DOMParser();
      const part = name => parser.parseFromString(new TextDecoder().decode(entries.find(x=>x.name===name).data),"application/xml");
      const plan = part("xl/worksheets/sheet1.xml"), report = part("xl/worksheets/sheet2.xml");
      const cell = (doc, ref) => doc.querySelector(`c[r="${ref}"]`);
      const value = (doc, ref) => cell(doc,ref)?.textContent || "";
      const table = part("xl/tables/table1.xml").documentElement;
      let emptyMessage;
      if (!legacy) {
        project.asaV2.actions = [];
        try { await api.exportActionPlanExcel(); } catch (err) { emptyMessage = err.message; }
      }
      return {
        plan: ["A5","B5","C5","D5","E5","F5","G5","H5","I5","A6","G6"].map(k=>value(plan,k)),
        report: ["A3","D3","E3","F3","G3","H3","I3","B4","H4"].map(k=>value(report,k)),
        literal: cell(plan,"B5").getAttribute("t"), numericDate: cell(plan,"G5").getAttribute("t"),
        workbookText:plan.documentElement.textContent+report.documentElement.textContent,
        range:table.getAttribute("ref"), header:value(plan,"B4"), emptyMessage,
        headers:Array.from(table.querySelectorAll("tableColumn"),c=>c.getAttribute("name")),
      };
    }, {language, filename, template, legacy});
    if (legacy) {
      assert.equal(result.plan[0],"");
      assert.equal(result.report[2],"legacy advice");
      assert.equal(result.range,"A4:T9");
      continue;
    }
    assert.equal(result.header,language==="fr" ? "Mesure convenue" : "Vereinbarte Massnahme");
    assert.deepEqual(result.plan,["action-31","=literal action","Success 1","IS-01.01\nObserved example","Owner 1","46482","46419","","1","action-12","after review"]);
    assert.equal(result.literal,"inlineStr");
    assert.equal(result.numericDate,"n");
    assert.deepEqual(result.report.slice(0,6),["IS-01.01","Observed example","=literal action","1",language==="fr" ? "Convenue" : "Vereinbart","action-31"]);
    assert.match(result.report[6],/INDEX\(/);
    assert.equal(result.report[7],"1 · Test");
    assert.equal(result.report[8],"action-12");
    assert.equal(result.range,"A4:T11");
    assert.equal(new Set(result.headers).size,20);
    assert.ok(result.headers.every(Boolean));
    assert.doesNotMatch(result.workbookText,/unused proposal|unselected advice|private source note|Excluded scope|legacy advice/);
    assert.match(result.emptyMessage,language==="fr"?/mesure convenue/:/vereinbarte Massnahme/);
  }
});
