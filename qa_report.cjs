const pptxgen = require("pptxgenjs");

let pres = new pptxgen();
pres.layout = "LAYOUT_16x9";

// ── Slide 1: Title slide "QA Report" ──
let slide1 = pres.addSlide();
slide1.background = { color: "283A5E" }; // Midnight Executive dark

// Accent bar at top accent area (top-left vertical stripe)
slide1.addShape(pres.shapes.RECTANGLE, {
  x: 0.6, y: 0.4, w: 0.12, h: 1.8, fill: { color: "F9A8D5" } // accent pink
});

slide1.addText("QA Report", {
  x: 0.6, y: 0.3, w: 9, h: 2.5,
  fontSize: 44, fontFace: "Georgia", bold: true, color: "FFFFFF", align: "left"
});

slide1.addText("Automated Testing Summary", {
  x: 0.6, y: 3.2, w: 8, h: 1,
  fontSize: 18, fontFace: "Calibri", color: "CADCFC", italic: true
});

// ── Slide 2: Results slide ──
let slide2 = pres.addSlide();
slide2.background = { color: "FFFFFF" }; // Light content slide

// Section header background bar (light tint)
slide2.addShape(pres.shapes.RECTANGLE, {
  x: 0.5, y: 0.3, w: 9, h: 1.2, fill: { color: "F1F1F1" }
});

// Accent stripe on the left of header area
slide2.addShape(pres.shapes.RECTANGLE, {
  x: 0.5, y: 0.3, w: 0.08, h: 1.2, fill: { color: "D94F6A" } // accent red
});

slide2.addText("Results", {
  x: 0.7, y: 0.35, w: 8, h: 1.1,
  fontSize: 36, fontFace: "Georgia", bold: true, color: "283A5E"
});

// Bullet list for results — use a card-style layout with icons
const bulletItems = [
  { label: "Passed:", value: "10", iconColor: "#2C7F4B" }, // green
  { label: "Failed:", value: "2", iconColor: "#D94F6A" },   // red/coral
  { label: "Skipped:", value: "1", iconColor: "#7B8CA3" }    // muted gray-blue
];

bulletItems.forEach((item, idx) => {
  let yPos = 2.0 + idx * 1.0;

  // Colored circle for bullet
  slide2.addShape(pres.shapes.OVAL, {
    x: 0.8, y: yPos - 0.15, w: 0.35, h: 0.35,
    fill: { color: item.iconColor }
  });

  // Value (big number)
  slide2.addText(item.value, {
    x: 1.4, y: yPos - 0.18, w: 3.5, h: 0.65,
    fontSize: 32, fontFace: "Calibri", bold: true, color: item.iconColor
  });

  // Label next to value
  slide2.addText(item.label.replace(":", ""), {
    x: 4.8, y: yPos - 0.15, w: 4, h: 0.65,
    fontSize: 16, fontFace: "Calibri", color: "7B8CA3"
  });

});

// Footer text on slide 2
slide2.addText("Generated automatically", {
  x: 0.5, y: 4.9, w: 9, h: 0.5,
  fontSize: 10, fontFace: "Calibri", color: "AAAAAA"
});

pres.writeFile({ fileName: "qa_report.pptx" });
console.log("Done — qa_report.pptx created");
