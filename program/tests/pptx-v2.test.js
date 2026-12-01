const test = require("node:test");
const assert = require("node:assert/strict");
const {loadBrowserScripts} = require("./helpers");

const app = loadBrowserScripts(["libs/sheetjs/xlsx.full.min.js", "mini/shared/word-v2.js", "mini/shared/pptx-v2.js"]);
const chapters = Array.from({length:13}, (_,i) => ({id:i+1, measures:[]}));
const scoreRows = chapters.map(({id}) => ({
  id:String(id), company:id === 1 ? 0 : null, consultant:id === 1 ? 25 : null,
}));
const spider = {effective:{chapters_1_11:scoreRows.slice(0,11), chapters_1_13:scoreRows}};
const sidecarPhotos = {photos:{"photos/image.png":{
  notes:"Observation consignée", photoNumber:3, assessment:{chapterId:4,type:"observation",priority:2},
}}};

for (const [locale,scope,expected] of [["de","all",2],["fr","core",1]]) {
  test("Editable PowerPoint profile, case scope and evidence in " + locale, () => {
    const project = {meta:{company:"Atelier Exemple"}, asaV2:{version:2,language:locale,scope,chapters,
      questions:[],actions:[{slot:1,chapter:"4",measure:"Contrôle",owner:"Équipe locale",due:"2027-05-01"},
        {slot:2,chapter:"12",measure:"Optional action"}]}};
    const view = app.AutoBerichtReportV2.buildView(project,spider,sidecarPhotos);
    const plan = app.AutoBerichtPptxV2.makePlan({project,view,omitPhotos:false});
    const charts = plan.filter(slide => slide.radar);
    assert.equal(charts.length, expected);
    assert.equal(plan[0].title, project.meta.company);
    const body = plan.map(s => s.body).join("\n");
    assert.match(body,/Équipe locale/);
    assert.match(body,/2027-05-01/);
    assert.equal(body.includes("Optional action"), scope === "all");
    assert.equal(plan.filter(s => s.images.length).length, 1);
    const idms = app.AutoBerichtPptxV2.makePlan({project,view,omitPhotos:true});
    assert.equal(idms.filter(s => s.images.length).length, 0);

    for (const slide of charts) {
      const n = slide.radar.rows.length;
      const chart = app.AutoBerichtPptxV2.radarXml(slide.radar);
      assert.ok(n === 11 || n === 13);
      assert.ok(chart.includes('<c:radarStyle val="marker"/>'));
      assert.ok(chart.includes('<c:dispBlanksAs val="gap"/>'));
      assert.ok(chart.includes('<c:externalData r:id="rId1">'));
      const numeric = [...chart.matchAll(/<c:numCache>(.*?)<\/c:numCache>/gs)];
      assert.equal(numeric.length, 2);
      assert.equal((numeric[0][1].match(/<c:pt idx=/g) || []).length,1);
      assert.match(numeric[0][1],/<c:pt idx="0"><c:v>0<\/c:v>/);
      assert.match(numeric[1][1],/<c:pt idx="0"><c:v>0.25<\/c:v>/);
      const wb = app.XLSX.read(app.AutoBerichtPptxV2.embeddedScores(slide.radar), {type:"array"});
      const sheet = wb.Sheets.Profil;
      assert.equal(sheet.B2.v,0);
      assert.equal(sheet.C2.v,0.25);
      assert.equal(sheet.B3,undefined);
      assert.equal(sheet.A1.v, locale === "de" ? "Kapitel" : "Chapitre");
    }
  });
}
