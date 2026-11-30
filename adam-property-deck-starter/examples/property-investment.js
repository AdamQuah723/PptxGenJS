const pptxgen = require("pptxgenjs");
const fs = require("fs");
const path = require("path");

const pptx = new pptxgen();
pptx.layout = "LAYOUT_WIDE";
pptx.author = "AdamQuah723";
pptx.subject = "Editable property investment presentation starter";
pptx.title = "Property Investment Overview";
pptx.company = "AdamQuah723";
pptx.lang = "en-MY";
pptx.theme = {
  headFontFace: "Aptos Display",
  bodyFontFace: "Aptos",
  lang: "en-MY",
};

const SW = 13.333;
const SH = 7.5;
const FONT_HEAD = "Aptos Display";
const FONT_BODY = "Aptos";

const C = {
  ink: "14242B",
  navy: "18323D",
  teal: "2C7A78",
  mint: "DCEBE7",
  paper: "F5F4EF",
  white: "FFFFFF",
  muted: "68777B",
  line: "D9E0DD",
  gold: "C99B55",
  pale: "EAF0ED",
};

function addBackground(slide, color = C.paper) {
  slide.background = { color };
}

function addText(slide, text, x, y, w, h, opts = {}) {
  slide.addText(text, {
    x, y, w, h,
    margin: 0,
    breakLine: false,
    fontFace: FONT_BODY,
    fontSize: 14,
    color: C.ink,
    valign: "mid",
    fit: "shrink",
    ...opts,
  });
}

function addHeader(slide, eyebrow, title, page) {
  addText(slide, eyebrow.toUpperCase(), 0.62, 0.38, 8.5, 0.22, {
    fontSize: 9,
    bold: true,
    charSpacing: 1.5,
    color: C.teal,
  });
  addText(slide, title, 0.62, 0.72, 11.7, 0.55, {
    fontFace: FONT_HEAD,
    fontSize: 27,
    bold: true,
    color: C.ink,
  });
  slide.addShape(pptx.ShapeType.line, {
    x: 0.62, y: 1.42, w: 12.05, h: 0,
    line: { color: C.line, width: 1 },
  });
  addText(slide, "PROPERTY INVESTMENT • SAMPLE TEMPLATE", 0.62, 7.13, 7.5, 0.16, {
    fontSize: 8,
    color: C.muted,
    charSpacing: 0.8,
  });
  addText(slide, String(page).padStart(2, "0"), 12.0, 7.08, 0.6, 0.22, {
    fontSize: 9,
    color: C.muted,
    align: "right",
  });
}

function addCard(slide, x, y, w, h, label, value, note = "") {
  slide.addShape(pptx.ShapeType.roundRect, {
    x, y, w, h,
    rectRadius: 0.08,
    fill: { color: C.white },
    line: { color: C.line, width: 0.8 },
    radius: 0.08,
  });
  addText(slide, label.toUpperCase(), x + 0.2, y + 0.18, w - 0.4, 0.2, {
    fontSize: 8,
    bold: true,
    charSpacing: 1,
    color: C.muted,
  });
  addText(slide, value, x + 0.2, y + 0.52, w - 0.4, 0.44, {
    fontFace: FONT_HEAD,
    fontSize: 23,
    bold: true,
    color: C.navy,
  });
  if (note) {
    addText(slide, note, x + 0.2, y + h - 0.42, w - 0.4, 0.22, {
      fontSize: 9,
      color: C.muted,
    });
  }
}

// 1 — Cover
{
  const slide = pptx.addSlide();
  addBackground(slide, C.navy);
  slide.addShape(pptx.ShapeType.rect, {
    x: 8.25, y: 0, w: 5.083, h: SH,
    fill: { color: "234A50" },
    line: { color: "234A50" },
  });
  slide.addShape(pptx.ShapeType.line, {
    x: 8.82, y: 1.1, w: 3.65, h: 4.9,
    line: { color: "8BB7A9", transparency: 25, width: 1.2 },
  });
  slide.addShape(pptx.ShapeType.rect, {
    x: 9.28, y: 2.05, w: 2.75, h: 3.8,
    fill: { color: "315F63", transparency: 5 },
    line: { color: "A9C7BB", transparency: 15, width: 1 },
  });
  for (let i = 0; i < 5; i++) {
    slide.addShape(pptx.ShapeType.line, {
      x: 9.28, y: 2.65 + i * 0.62, w: 2.75, h: 0,
      line: { color: "A9C7BB", transparency: 15, width: 0.8 },
    });
  }
  addText(slide, "PROPERTY INVESTMENT", 0.85, 1.0, 6.5, 0.25, {
    fontSize: 10,
    bold: true,
    charSpacing: 2.2,
    color: "A9C7BB",
  });
  addText(slide, "Project Name\nInvestment Overview", 0.85, 1.75, 6.8, 1.7, {
    fontFace: FONT_HEAD,
    fontSize: 33,
    bold: true,
    color: C.white,
    valign: "mid",
    breakLine: false,
    lineSpacingMultiple: 0.92,
  });
  addText(slide, "A practical review of location, tenant demand, rental evidence and investment assumptions.", 0.88, 3.85, 6.1, 0.8, {
    fontSize: 16,
    color: "DCE8E4",
    valign: "top",
  });
  addText(slide, "PREPARED BY: ADAM  •  DATE: [INSERT DATE]", 0.88, 6.58, 6.5, 0.25, {
    fontSize: 9,
    bold: true,
    charSpacing: 0.7,
    color: "A9C7BB",
  });
  addText(slide, "Replace the abstract graphic with an actual project photo.", 8.62, 6.6, 4.2, 0.25, {
    fontSize: 8,
    color: "DCE8E4",
    align: "center",
  });
}

// 2 — Project snapshot
{
  const slide = pptx.addSlide();
  addBackground(slide);
  addHeader(slide, "01 / Project overview", "Project snapshot", 2);

  addCard(slide, 0.65, 1.82, 2.9, 1.55, "Indicative asking price", "RM [___]", "Replace with verified price");
  addCard(slide, 3.72, 1.82, 2.9, 1.55, "Built-up area", "[___] sqft", "Use official layout details");
  addCard(slide, 6.79, 1.82, 2.9, 1.55, "Tenure", "[Freehold / Leasehold]", "Verify against title / official source");
  addCard(slide, 9.86, 1.82, 2.82, 1.55, "Unit supply", "[___] units", "State source and date");

  addText(slide, "PROJECT FACTS", 0.68, 3.82, 4, 0.25, {
    fontSize: 9, bold: true, charSpacing: 1.2, color: C.teal,
  });
  const rows = [
    ["Project name", "[Insert official project name]"],
    ["Address", "[Insert full address]"],
    ["Property type", "[Condominium / serviced residence / etc.]"],
    ["Layout", "[Bedrooms] + [Bathrooms]"],
    ["Management fee", "RM [___] / sqft or RM [___] per month"],
  ];
  slide.addTable(
    [["ITEM", "VERIFIED INFORMATION"], ...rows],
    {
      x: 0.68, y: 4.18, w: 11.95, h: 2.3,
      colW: [3.0, 8.95],
      rowH: 0.42,
      border: { type: "solid", color: C.line, pt: 0.8 },
      fill: C.white,
      color: C.ink,
      fontFace: FONT_BODY,
      fontSize: 11,
      margin: 0.12,
      valign: "mid",
      autoFit: false,
    }
  );
}

// 3 — Rental evidence
{
  const slide = pptx.addSlide();
  addBackground(slide);
  addHeader(slide, "02 / Rental market", "Room rental evidence", 3);

  addText(slide, "Illustrative room-rent assumptions", 0.72, 1.8, 5.8, 0.35, {
    fontFace: FONT_HEAD, fontSize: 17, bold: true,
  });
  addText(slide, "Replace these sample values with current comparable listings and achieved rents.", 0.72, 2.18, 5.8, 0.35, {
    fontSize: 10, color: C.muted,
  });

  slide.addChart(pptx.ChartType.bar, [
    { name: "Monthly rent (RM)", labels: ["Master room", "Room 2", "Room 3"], values: [650, 550, 450] },
  ], {
    x: 0.72, y: 2.68, w: 6.1, h: 3.55,
    catAxisLabelFontFace: FONT_BODY,
    catAxisLabelFontSize: 10,
    valAxisLabelFontFace: FONT_BODY,
    valAxisLabelFontSize: 9,
    valAxisMinVal: 0,
    valAxisMaxVal: 800,
    valAxisMajorUnit: 200,
    showLegend: false,
    showTitle: false,
    showValue: true,
    showCatName: false,
    showValAxisTitle: false,
    showCatAxisTitle: false,
    chartColors: [C.teal],
    dataLabelPosition: "outEnd",
    showBorder: false,
    showCatName: false,
  });

  slide.addShape(pptx.ShapeType.roundRect, {
    x: 7.25, y: 2.05, w: 5.3, h: 3.95,
    fill: { color: C.white },
    line: { color: C.line, width: 0.8 },
  });
  addText(slide, "EVIDENCE TO CAPTURE", 7.58, 2.38, 4.5, 0.25, {
    fontSize: 9, bold: true, charSpacing: 1.1, color: C.teal,
  });
  const evidence = [
    "Listing URL and platform",
    "Date captured and asking rent",
    "Room type, furnishing and utilities",
    "Comparable unit / building",
    "Listing status and duplicate check",
    "Achieved rent, where independently verified",
  ];
  evidence.forEach((item, i) => {
    slide.addShape(pptx.ShapeType.ellipse, {
      x: 7.62, y: 2.92 + i * 0.45, w: 0.12, h: 0.12,
      fill: { color: C.gold }, line: { color: C.gold },
    });
    addText(slide, item, 7.9, 2.86 + i * 0.45, 4.25, 0.26, { fontSize: 11 });
  });
  addText(slide, "Asking rents are not proof of achieved rents or occupancy.", 7.58, 5.55, 4.5, 0.25, {
    fontSize: 9, italic: true, color: C.muted,
  });
}

// 4 — Cash flow
{
  const slide = pptx.addSlide();
  addBackground(slide);
  addHeader(slide, "03 / Investment analysis", "Illustrative monthly cash flow", 4);

  const assumptions = [
    ["Gross monthly room rent", "RM [___]"],
    ["Mortgage instalment", "(RM [___])"],
    ["Maintenance + sinking fund", "(RM [___])"],
    ["Utilities / Wi-Fi", "(RM [___])"],
    ["Vacancy and repair reserve", "(RM [___])"],
    ["Estimated net cash flow", "RM [___]"],
  ];

  slide.addTable(
    [["MONTHLY ITEM", "AMOUNT"], ...assumptions],
    {
      x: 0.72, y: 1.9, w: 7.0, h: 4.3,
      colW: [4.7, 2.3],
      rowH: 0.61,
      border: { type: "solid", color: C.line, pt: 0.8 },
      fill: C.white,
      color: C.ink,
      fontFace: FONT_BODY,
      fontSize: 12,
      margin: 0.16,
      valign: "mid",
    }
  );

  slide.addShape(pptx.ShapeType.roundRect, {
    x: 8.12, y: 1.92, w: 4.4, h: 4.28,
    fill: { color: C.navy },
    line: { color: C.navy },
  });
  addText(slide, "UNDERWRITING REMINDER", 8.5, 2.35, 3.65, 0.25, {
    fontSize: 9, bold: true, charSpacing: 1.1, color: "A9C7BB",
  });
  addText(slide, "Gross rent is not net profit.", 8.5, 2.92, 3.6, 0.8, {
    fontFace: FONT_HEAD, fontSize: 23, bold: true, color: C.white,
    valign: "top",
  });
  addText(slide, "Include financing, maintenance, sinking fund, utilities, vacancy, repairs, furnishing, agent fees and one-off setup costs.", 8.5, 4.05, 3.4, 1.2, {
    fontSize: 12, color: "E1EBE7", valign: "top",
  });
}

// 5 — Due diligence and risk
{
  const slide = pptx.addSlide();
  addBackground(slide);
  addHeader(slide, "04 / Decision framework", "Demand, risks and verification", 5);

  const cols = [
    {
      x: 0.72,
      title: "DEMAND SIGNALS",
      items: ["Nearby employers and institutions", "Real tenant profile and travel pattern", "Comparable room and whole-unit listings", "Evidence of achieved rents"],
    },
    {
      x: 4.78,
      title: "SUPPLY & RISKS",
      items: ["Total competing unit supply", "Vacant and available listings", "Maintenance and management quality", "Rules on room rental / partitioning"],
    },
    {
      x: 8.84,
      title: "BEFORE RECOMMENDING",
      items: ["Verify every key project fact", "Speak with local property managers", "Stress-test lower rent and vacancy", "Disclose assumptions and uncertainties"],
    },
  ];

  cols.forEach((col) => {
    slide.addShape(pptx.ShapeType.roundRect, {
      x: col.x, y: 2.0, w: 3.75, h: 3.92,
      fill: { color: C.white },
      line: { color: C.line, width: 0.8 },
    });
    addText(slide, col.title, col.x + 0.25, 2.32, 3.25, 0.25, {
      fontSize: 9, bold: true, charSpacing: 1, color: C.teal,
    });
    col.items.forEach((item, i) => {
      slide.addShape(pptx.ShapeType.ellipse, {
        x: col.x + 0.27, y: 2.92 + i * 0.62, w: 0.12, h: 0.12,
        fill: { color: C.gold }, line: { color: C.gold },
      });
      addText(slide, item, col.x + 0.53, 2.84 + i * 0.62, 2.95, 0.37, {
        fontSize: 10, valign: "mid",
      });
    });
  });

  addText(slide, "A responsible recommendation distinguishes verified facts, observed listings, assumptions and unknowns.", 0.78, 6.28, 11.7, 0.36, {
    fontFace: FONT_HEAD, fontSize: 15, bold: true, color: C.navy,
    align: "center",
  });
}

const outDir = path.join(__dirname, "..", "dist");
fs.mkdirSync(outDir, { recursive: true });
const outFile = path.join(outDir, "property-investment-demo.pptx");

pptx.writeFile({ fileName: outFile })
  .then(() => {
    console.log(`PowerPoint written to: ${outFile}`);
  })
  .catch((error) => {
    console.error("Failed to generate PowerPoint:", error);
    process.exitCode = 1;
  });
