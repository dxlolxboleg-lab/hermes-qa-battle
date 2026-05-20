import PptxGenJS from "pptxgenjs";

let pres = new PptxGenJS();

// Slide 1: Title slide - dark navy background, centered title
let s1 = pres.addSlide();
s1.background = { color: "1E2761" };

s1.addText("QA Report", { x: 0.5, y: 2.0, w: 9, h: 2, fontSize:44, fontFace:"Calibri", bold:true,color:"FFFFFF",align:"center" });

// Slide 2 Results - light background with title and bullet list
let s2 = pres.addSlide();
s2.background={color:"F5F5F5"};

s2.addText("Results",{x0.4,y:0.4,w9,h1fontSize36,fontFace"Calibri",bold:true,color:"1E2761"});

let bullets=[{text:"Passed:",options:{bulletSize"M",breakLine:true}},{text:"Failed:",options:{bulletSizeM,breakLine:true}},{text:"Skipped:"]};
s2.addText(bullets,{x0.5,y2,w8,h3});

pres.writeFile({fileName"qa_report.pptx"}).then(()=>console.log("Done"));
