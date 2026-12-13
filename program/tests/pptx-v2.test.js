const test = require("node:test");
const assert = require("node:assert/strict");
const {loadBrowserScripts} = require("./helpers");

const app = loadBrowserScripts(["libs/sheetjs/xlsx.full.min.js", "mini/shared/state.js", "mini/shared/normalize.js",
  "mini/shared/report-rows.js", "mini/shared/photo-assessment.js", "mini/shared/word-v2.js", "mini/shared/pptx-v2.js",
  "mini/shared/markdown.js", "mini/shared/pptx-export.js"]);
const makePlan = (project, view, photos, omitReportPhotos = false) =>
  app.AutoBerichtPptxExport.buildReportSlidePlan({
    project, view, sidecarDoc:{photos}, layoutInfos:new Map(), omitReportPhotos,
  });
const chapters = Array.from({length:13}, (_,i) => ({id:i+1, measures:[]}));
const scoreRows = chapters.map(({id}) => ({
  id:String(id), company:id === 1 ? 0 : null, consultant:id === 1 ? 25 : null,
}));
const spider = {effective:{chapters_1_11:scoreRows.slice(0,11), chapters_1_13:scoreRows}};
const sidecarPhotos = {photos:{"photos/image.png":{
  notes:"Observation consignée", photoNumber:3, assessment:{chapterId:4,type:"observation",priority:2},
}, "photos/old.png":{tags:{report:["4.2","4.3"]}}, "photos/new.png":{tags:{report:["4"]}}}};

for (const [locale,scope] of [["de","all"],["fr","core"]]) {
  test("Editable ten-chapter PowerPoint profile and chapter photos in " + locale, () => {
    const project = {chapters:[], meta:{company:"Atelier Exemple"}, asaV2:{version:2,language:locale,scope,chapters,
      questions:[],actions:[{slot:1,chapter:"4",measure:"Contrôle",owner:"Équipe locale",due:"2027-05-01"},
        {slot:2,chapter:"12",measure:"Optional action"}]}};
    app.AutoBerichtNormalize.normalizeProject(project);
    const view = app.AutoBerichtReportV2.buildView(project,spider,sidecarPhotos);
    const plan = makePlan(project, view, sidecarPhotos);
    const charts = plan.filter(slide => slide.radar);
    assert.equal(charts.length, 1);
    assert.equal(plan[0].layout, "ab_chapterorange");
    assert.equal(plan[plan.indexOf(charts[0]) - 1].title, charts[0].title);
    assert.equal(charts[0].radar.t.firm, project.meta.company);
    const body = plan.map(s => s.body).join("\n");
    assert.match(body,/Équipe locale/);
    assert.match(body,/2027-05-01/);
    assert.doesNotMatch(body, /Optional action|Observation consignée/);
    const pictures = plan.filter(s => s.images.length);
    assert.ok(pictures.every(p => p.title.startsWith("4. ")));
    assert.deepEqual(Array.from(pictures).flatMap(p => [...p.images]).sort(), Object.keys(sidecarPhotos.photos).sort());
    const idms = makePlan(project, view, sidecarPhotos, true);
    assert.equal(idms.filter(s => s.images.length).length, 0);

    for (const slide of charts) {
      const n = slide.radar.rows.length;
      const chart = app.AutoBerichtPptxV2.radarXml(slide.radar);
      assert.equal(n, 10);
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

    // The discussion uses the published findings. Recommendations belong
    // in the report. A keeps the point IDs and B uses the reviewed prose.
    const fourth = project.chapters.find(c => String(c.id) === "4");
    const ready = {done:true, includeFinding:true, includeRecommendation:true};
    fourth.rows = [
      {id:"IS-04.01", type:"asa", titleOverride:"Internal question?", workstate:{...ready,
        findingText:"First finding", includeRecommendation:false, recommendationText:"Hidden advice"}},
      {id:"IS-04.05", type:"asa", workstate:{...ready, priority:2,
        findingText:"Later finding", recommendationText:"Later advice"}},
    ];
    fourth.meta.prose = {include:true, done:true, findings:"Chapter finding", recommendations:"Chapter advice"};
    const observations = project.chapters.find(c => c.id === "4.8");
    observations.rows.push({id:"4.8.31", type:"field_observation", tag:"Carts", titleOverride:"Aisle",
      workstate:{...ready, findingText:"Two carts", recommendationText:"Move carts"}});
    const photos = {photos:{
      "detail.jpg":{photoNumber:2, tags:{observations:["Carts"]}},
      "overview.jpg":{photoNumber:1, tags:{observations:["Carts"]}},
    }};
    for (const format of ["A","B"]) {
      project.meta.reportFormat = format;
      const view = app.AutoBerichtReportV2.buildView(project, spider, photos);
      const slides = makePlan(project, view, photos);
      const text = slides.map(s => s.body).join("\n");
      assert.doesNotMatch(text, /Internal question|Hidden advice|Later advice|Chapter advice|Move carts/);
      if (format === "A") {
        assert.match(text, /4\.1.*First finding[\s\S]*4\.5.*Later finding/);
        assert.doesNotMatch(text, /Chapter finding/);
      } else {
        assert.match(text, /Chapter finding/);
        assert.doesNotMatch(text, /First finding|Later finding/);
      }
      const overview = slides.find(s => s.images.includes("overview.jpg"));
      const detail = slides.find(s => s.images.includes("detail.jpg"));
      assert.match(overview.title, /^1\.\s+Aisle/);
      assert.equal(overview.title, detail.title);
      assert.match(overview.body, /Two carts/);
      assert.equal(detail.body, "");
      assert.equal(overview.layout, "ab_textandpicture");
      assert.equal(detail.layout, "ab_titleandpicture");
      const idms = makePlan(project, view, photos, true);
      assert.ok(idms.every(s => !s.images.length));
      assert.ok(idms.some(s => /Two carts/.test(s.body)));
    }
  });
}
