const test = require("node:test");
const assert = require("node:assert/strict");
const {loadBrowserScripts} = require("./helpers");

test("v2 shares the same unrounded scores, including zero and missing axes, in both scopes", async () => {
  const rows = Array.from({length: 13}, (_, i) => ({
    id: i + 1, title: "Chapter " + (i + 1), firm: null, suvaCalculated: null, suva: null,
  }));
  Object.assign(rows[0], {firm: 0, suvaCalculated: 1 / 3, suva: 0.57});
  const app = loadBrowserScripts(["mini/shared/spider.js"], {AutoBerichtAsaV2: {
    chartProfiles: () => ({core: rows.slice(0,11), all: rows}),
  }});
  const result = await app.AutoBerichtSpider.computeSpider({project: {asaV2: {version:2}}});
  assert.equal(result.effective.chapters_1_11.length,11);
  assert.equal(result.effective.chapters_1_13.length,13);
  assert.ok(Math.abs(result.baseline.chapters_1_11[0].consultant - 100/3) < 1e-12);
  assert.ok(Math.abs(result.effective.chapters_1_13[0].consultant-57)<1e-10);
  assert.equal(result.effective.chapters_1_11[0].company,0);
  assert.equal(result.effective.chapters_1_13[1].company,null);
  assert.equal(result.effective.chapters_1_13[1].consultant,null);
});

test("a lone real zero draws one central marker and missing answers draw no markers", () => {
  const app = loadBrowserScripts(["mini/shared/spider-chart.js"]);
  const squares=[], circles=[];
  const ctx = new Proxy({
    measureText: s => ({width: s.length*7}),
    strokeRect: (...args) => squares.push(args),
    arc: (...args) => circles.push(args),
  }, {get: (obj, key) => key in obj ? obj[key] : () => {}});
  const canvas = {style:{},getContext: () => ctx};
  const scores = Array.from({length:11}, (_, index) => ({id:index+1,company:null,consultant:null}));
  scores[0].company=0;
  scores[2].consultant=50;
  app.AutoBerichtSpiderChart.drawToCanvas(canvas, scores, {v2:true,width:800,height:500});
  assert.deepEqual(squares,[[395,225,10,10]]);
  assert.equal(circles.length,1);
  assert.ok(circles[0][0]>400);
});
