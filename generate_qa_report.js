const pptxgen = require("pptxgenjs");

let pres = new pptxgen();
pres.layout = "LAYOUT_16x9";
pres.author = "QA Team";
pres.title = "QA Report";

// ─── Slide 1 — Title slide (dark theme) ──────────────────
let s1 = pres.addSlide();
s1.background = { color: "1E2761" };

// Left accent bar
s1.addShape(pres.shapes.RECTANGLE, {
  x: 0.3, y: 0.3, w: 0.08, h: 4.5,
  fill: { color: "CADCFC" }
});

// Title text — large and bold
s1.addText("QA Report", {
  x: 1, y: 2, w: 8, h: 1.5,
  fontSize": "44", fontFace": "Georgia", color": "FFFFFF", bold" true });

// Subtitle / tagline
s1.addText("Quality Assurance Summary", {
x:"1,y:"3.2,w:"8,h:"0.6,fontSize:18,fontFace":"Calibri","color"CADCFC"}});

