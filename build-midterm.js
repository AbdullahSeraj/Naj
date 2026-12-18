const fs = require("fs");
const path = require("path");
const { execFileSync } = require("child_process");
const { Resvg } = require("@resvg/resvg-js");
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  Header, Footer, AlignmentType, HeadingLevel, BorderStyle, WidthType,
  PageNumber, ImageRun, VerticalAlign, ShadingType, PageBreak,
  convertMillimetersToTwip,
} = require("docx");
const PptxGenJS = require("pptxgenjs");

const ROOT = __dirname;
const CFG = {
  accuracy: "85%",
  precision: "80%",
  recall: "80%",
  f1: "0.80",
  latency: "2 seconds",
  words: "1,000",
  dataset: "5,000",
  floor: "3,000",
  months: "12",
  budget: "10,000",
  cap: "12,000",
  audit: "200",
  lead: "M NAJIB SERAJ ALDDIN",
  leadId: "220408910",
  partner: "M. FATEH KOUDSI",
  partnerId: "230408906",
  advisor: "Assist. Prof. Mhd Raja Abou Harb",
};

const NAVY = "0B3A5B";
const TEAL = "1F6F8B";
const GOLD = "A67C2D";
const INK = "222222";
const RULE = "D0D7DE";
const PAGE_W = convertMillimetersToTwip(210);
const MARGIN = convertMillimetersToTwip(16);
const CONTENT_W = PAGE_W - 2 * MARGIN;

function svgToPng(name, svg) {
  const png = new Resvg(svg, {
    fitTo: { mode: "width", value: 1600 },
    font: { loadSystemFonts: true, defaultFontFamily: "Arial" },
  }).render().asPng();
  const file = path.join(ROOT, name);
  fs.writeFileSync(file, png);
  return file;
}

function box(x, y, w, h, title, sub, fill) {
  const lines = String(sub || "").split("\n");
  const titleY = sub ? y + 28 : y + h / 2 + 6;
  let text = `<text x="${x + w / 2}" y="${titleY}" text-anchor="middle" font-family="Arial" font-size="16" font-weight="700" fill="#0B3A5B">${title}</text>`;
  lines.forEach((line, i) => {
    text += `<text x="${x + w / 2}" y="${titleY + 22 + i * 18}" text-anchor="middle" font-family="Arial" font-size="13" fill="#333333">${line}</text>`;
  });
  return `<rect x="${x}" y="${y}" width="${w}" height="${h}" rx="10" fill="${fill}" stroke="#0B3A5B" stroke-width="2"/>${text}`;
}

function architectureSvg() {
  const arrow = `<defs><marker id="ah" markerWidth="10" markerHeight="8" refX="8" refY="4" orient="auto"><polygon points="0 0, 10 4, 0 8" fill="#0B3A5B"/></marker></defs>`;
  const row = 78;
  const y1 = 70;
  const w = 170;
  const h = 78;
  const xs = [30, 220, 410, 600, 790, 980];
  const labels = [
    ["1. User", "Pastes message text"],
    ["2. Interface", "Accepts the text"],
    ["3. Input check", "Rejects empty text"],
    ["4. Text cleaning", "Same steps as training"],
    ["5. Term weights", "Training-only weights"],
    ["6. Classifier", "Phishing or legitimate"],
  ];
  let boxes = labels.map((lb, i) => box(xs[i], y1, w, h, lb[0], lb[1], i === 5 ? "#F4E8C8" : "#E7F2F6")).join("");
  let arrows = "";
  for (let i = 0; i < xs.length - 1; i++) {
    arrows += `<line x1="${xs[i] + w}" y1="${y1 + h / 2}" x2="${xs[i + 1] - 8}" y2="${y1 + h / 2}" stroke="#0B3A5B" stroke-width="2" marker-end="url(#ah)"/>`;
  }
  const result = box(980, 190, 170, 78, "7. Result", "Shown on the interface", "#F4E8C8");
  arrows += `<line x1="1065" y1="${y1 + h}" x2="1065" y2="182" stroke="#0B3A5B" stroke-width="2" marker-end="url(#ah)"/>`;

  const y2 = 340;
  const train = [
    [30, "A. Public emails", "Phishing and legitimate"],
    [250, "B. Same cleaning", "Identifiers replaced"],
    [470, "C. Fit and train", "Train split only"],
    [690, "D. Saved files", "Vectorizer and classifier"],
  ];
  let trainBoxes = train.map((t) => box(t[0], y2, 200, 84, t[1], t[2], "#F7F1E6")).join("");
  for (let i = 0; i < 3; i++) {
    arrows += `<line x1="${train[i][0] + 200}" y1="${y2 + 42}" x2="${train[i + 1][0] - 8}" y2="${y2 + 42}" stroke="#8C5A12" stroke-width="2" marker-end="url(#ah)"/>`;
  }
  arrows += `<path d="M790 340 C790 280, 875 250, 875 148" fill="none" stroke="#8C5A12" stroke-width="2" marker-end="url(#ah)"/>`;
  arrows += `<path d="M790 340 C900 300, 1065 280, 1065 156" fill="none" stroke="#8C5A12" stroke-width="2" marker-end="url(#ah)"/>`;

  const notes = `
    <text x="30" y="36" font-family="Arial" font-size="18" font-weight="700" fill="#0B3A5B">Online classification</text>
    <text x="30" y="320" font-family="Arial" font-size="18" font-weight="700" fill="#8C5A12">Offline preparation</text>
    <text x="30" y="470" font-family="Arial" font-size="15" fill="#333333">The saved vectorizer and classifier are the only model files used at prediction time.</text>
    <text x="30" y="496" font-family="Arial" font-size="15" fill="#333333">Feature weights are estimated on the training split and are never refit on the test split.</text>
    <rect x="30" y="530" width="18" height="18" fill="#E7F2F6" stroke="#0B3A5B"/>
    <text x="56" y="544" font-family="Arial" font-size="14" fill="#333">Prediction step</text>
    <rect x="230" y="530" width="18" height="18" fill="#F7F1E6" stroke="#0B3A5B"/>
    <text x="256" y="544" font-family="Arial" font-size="14" fill="#333">Training step</text>
    <rect x="430" y="530" width="18" height="18" fill="#F4E8C8" stroke="#0B3A5B"/>
    <text x="456" y="544" font-family="Arial" font-size="14" fill="#333">Decision shown to the user</text>`;
  return `<?xml version="1.0" encoding="UTF-8"?>
<svg xmlns="http://www.w3.org/2000/svg" width="1200" height="580" viewBox="0 0 1200 580">${arrow}${notes}${boxes}${result}${trainBoxes}${arrows}</svg>`;
}

function ganttSvg() {
  const left = 210;
  const top = 70;
  const rowH = 46;
  const colW = 74;
  const rows = [
    ["WP1 Data preparation", 1, 3, "#1F6F8B"],
    ["WP2 Model comparison", 2, 7, "#0B3A5B"],
    ["WP3 Prototype and latency", 6, 9, "#3D7A4A"],
    ["WP4 Final evaluation", 9, 12, "#8C5A12"],
  ];
  let grid = "";
  for (let m = 1; m <= 12; m++) {
    const x = left + (m - 1) * colW;
    grid += `<text x="${x + colW / 2}" y="52" text-anchor="middle" font-family="Arial" font-size="14" font-weight="700" fill="#0B3A5B">${m}</text>`;
    grid += `<line x1="${x}" y1="60" x2="${x}" y2="${top + rows.length * rowH}" stroke="#E1E6EA"/>`;
  }
  grid += `<line x1="${left + 12 * colW}" y1="60" x2="${left + 12 * colW}" y2="${top + rows.length * rowH}" stroke="#E1E6EA"/>`;
  rows.forEach((r, i) => {
    const y = top + i * rowH;
    grid += `<text x="16" y="${y + 28}" font-family="Arial" font-size="15" fill="#222">${r[0]}</text>`;
    grid += `<rect x="${left + (r[1] - 1) * colW + 6}" y="${y + 10}" width="${(r[2] - r[1] + 1) * colW - 12}" height="26" rx="6" fill="${r[3]}"/>`;
  });
  const marks = [
    [3, "M1"],
    [5, "M2"],
    [7, "M3"],
    [9, "M4"],
    [12, "M5"],
  ];
  marks.forEach((m) => {
    const x = left + m[0] * colW - 4;
    grid += `<polygon points="${x},${top + rows.length * rowH + 16} ${x + 8},${top + rows.length * rowH + 28} ${x},${top + rows.length * rowH + 40} ${x - 8},${top + rows.length * rowH + 28}" fill="#A67C2D"/>`;
    grid += `<text x="${x}" y="${top + rows.length * rowH + 58}" text-anchor="middle" font-family="Arial" font-size="12" fill="#8C5A12">${m[1]}</text>`;
  });
  const note = `<text x="16" y="360" font-family="Arial" font-size="14" fill="#333">Milestones: M1 dataset frozen · M2 accuracy checkpoint · M3 model locked · M4 latency checked · M5 final test</text>
  <text x="16" y="384" font-family="Arial" font-size="14" fill="#333">Critical chain: M1 → M3 → M4 → M5. Overlapping months are planned, not slack that can all be removed.</text>
  <text x="${left + 6 * colW}" y="28" text-anchor="middle" font-family="Arial" font-size="16" font-weight="700" fill="#0B3A5B">Project month</text>`;
  return `<?xml version="1.0" encoding="UTF-8"?>
<svg xmlns="http://www.w3.org/2000/svg" width="1140" height="410" viewBox="0 0 1140 410">${note}${grid}</svg>`;
}

function usecaseSvg() {
  const cases = [
    [110, "Enter email text", "Paste a message body"],
    [210, "Submit for classification", "Start the saved pipeline"],
    [310, "View the decision", "Phishing or legitimate"],
    [410, "See a validation error", "Empty or oversized input"],
  ];
  const ellipses = cases.map(([y, t1, t2]) => `
    <ellipse cx="690" cy="${y}" rx="210" ry="38" fill="#E7F2F6" stroke="#0B3A5B" stroke-width="2"/>
    <text x="690" y="${y - 4}" text-anchor="middle" font-family="Arial" font-size="16" font-weight="700" fill="#0B3A5B">${t1}</text>
    <text x="690" y="${y + 16}" text-anchor="middle" font-family="Arial" font-size="13" fill="#333333">${t2}</text>
    <line x1="210" y1="250" x2="480" y2="${y}" stroke="#0B3A5B" stroke-width="1.6"/>`).join("");
  return `<?xml version="1.0" encoding="UTF-8"?>
<svg xmlns="http://www.w3.org/2000/svg" width="1100" height="500" viewBox="0 0 1100 500">
  <rect x="300" y="30" width="760" height="440" rx="12" fill="#FAFBFC" stroke="#D0D7DE"/>
  <text x="680" y="62" text-anchor="middle" font-family="Arial" font-size="16" font-weight="700" fill="#0B3A5B">Phishing-email text classifier</text>
  <circle cx="150" cy="210" r="34" fill="#F4E8C8" stroke="#0B3A5B" stroke-width="2"/>
  <text x="150" y="206" text-anchor="middle" font-family="Arial" font-size="14" font-weight="700" fill="#0B3A5B">User</text>
  <line x1="150" y1="244" x2="150" y2="300" stroke="#0B3A5B" stroke-width="2"/>
  <line x1="128" y1="300" x2="172" y2="300" stroke="#0B3A5B" stroke-width="2"/>
  <line x1="150" y1="244" x2="210" y2="250" stroke="#0B3A5B" stroke-width="1.6"/>
  ${ellipses}
</svg>`;
}

function classSvg() {
  const card = (x, y, title, lines) => {
    const body = lines.map((ln, i) => `<text x="${x + 12}" y="${y + 48 + i * 18}" font-family="Arial" font-size="13" fill="#333">${ln}</text>`).join("");
    return `<rect x="${x}" y="${y}" width="240" height="${36 + lines.length * 18 + 16}" rx="8" fill="#FFFFFF" stroke="#0B3A5B" stroke-width="1.5"/>
      <rect x="${x}" y="${y}" width="240" height="28" rx="8" fill="#0B3A5B"/>
      <rect x="${x}" y="${y + 16}" width="240" height="12" fill="#0B3A5B"/>
      <text x="${x + 120}" y="${y + 19}" text-anchor="middle" font-family="Arial" font-size="14" font-weight="700" fill="#FFFFFF">${title}</text>${body}`;
  };
  return `<?xml version="1.0" encoding="UTF-8"?>
<svg xmlns="http://www.w3.org/2000/svg" width="1100" height="430" viewBox="0 0 1100 430">
  ${card(40, 30, "DetectionUI", ["+ text input", "+ show result", "+ show error"])}
  ${card(320, 30, "EmailInput", ["+ raw text", "+ validate()", "+ word count"])}
  ${card(600, 30, "TextPreprocessor", ["+ clean()", "+ placeholders", "+ same steps at train and use"])}
  ${card(40, 220, "FeatureVectorizer", ["+ fit on training only", "+ transform(text)", "+ saved file"])}
  ${card(320, 220, "PhishingClassifier", ["+ train(features, labels)", "+ predict(features)", "+ saved file"])}
  ${card(600, 220, "PredictionResult", ["+ label", "+ shown to the user"])}
  ${card(860, 120, "TrainingPipeline", ["+ load public corpora", "+ freeze the split", "+ write both saved files"])}
  <text x="40" y="410" font-family="Arial" font-size="14" fill="#333">TrainingPipeline produces the two saved files. DetectionUI never refits them.</text>
</svg>`;
}

const fig1 = svgToPng("fig1-architecture.png", architectureSvg());
const fig2 = svgToPng("fig2-gantt.png", ganttSvg());
const fig3 = svgToPng("fig3-usecase.png", usecaseSvg());
const fig4 = svgToPng("fig4-class.png", classSvg());

const ABSTRACT = `Phishing emails are still a common way to steal passwords and personal information. Public monitoring counted about 3.8 million phishing attacks in 2025, and a 2026 breach report still attributes 16 percent of breaches to phishing. Many research systems report very high accuracy, but they often rely on heavy models, mix message text with other email content, and test only one collection, without a stated time limit on an ordinary computer. This project asks a narrower question. It will test whether cleaned English message text, represented by term frequency–inverse document frequency weights, is enough for a classical supervised classifier to meet fixed targets. The same cleaning steps and the same feature step will be used for every classifier. The chosen model will be locked on a validation split and measured once on a held-out test split. A second public collection will be reported only as a robustness check. The targets, fixed before testing, are at least 85 percent accuracy, at least 80 percent precision and recall for the phishing class, a balanced precision–recall score of at least 0.80, and a median decision time of at most 2 seconds for a message of up to 1,000 words. The project lasts 12 months and has four technical work packages: data preparation, model comparison, a local text-entry prototype, and final evaluation. Two undergraduate students will do the work at Biruni University with one academic advisor, on existing laboratory computers. Expected outputs are a tested prototype, a written experimental protocol, and one conference paper. The protocol is intended as a low-cost baseline for teaching and for a later study of Turkish phishing emails.`;

function wordCount(text) {
  return text.trim().split(/\s+/).length;
}

const thin = { style: BorderStyle.SINGLE, size: 4, color: RULE };
const borders = { top: thin, bottom: thin, left: thin, right: thin };
const noBorder = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };

function runs(text, size, color, extra = {}) {
  const parts = String(text).split(/(\*\*[^*]+\*\*)/g).filter((p) => p !== "");
  return parts.map((part) => {
    const bold = part.startsWith("**") && part.endsWith("**");
    return new TextRun({
      text: bold ? part.slice(2, -2) : part,
      bold: bold || extra.bold,
      italics: extra.italics,
      font: extra.font || "Times New Roman",
      size,
      color: color || INK,
    });
  });
}

function para(text, opts = {}) {
  collected.push(String(text));
  return new Paragraph({
    alignment: opts.align || AlignmentType.JUSTIFIED,
    spacing: { before: opts.before || 0, after: opts.after ?? 140, line: opts.line || 276 },
    children: runs(text, opts.size || 24, opts.color || INK, opts),
  });
}

function bullet(text) {
  collected.push(String(text));
  return new Paragraph({
    alignment: AlignmentType.JUSTIFIED,
    spacing: { before: 40, after: 60, line: 276 },
    indent: { left: 420, hanging: 280 },
    children: runs("•  " + text, 24, INK),
  });
}

function heading(text, level) {
  const size = level === 1 ? 32 : 26;
  return new Paragraph({
    heading: level === 1 ? HeadingLevel.HEADING_1 : HeadingLevel.HEADING_2,
    border: level === 1 ? { bottom: { style: BorderStyle.SINGLE, size: 12, color: NAVY, space: 1 } } : undefined,
    spacing: { before: level === 1 ? 320 : 220, after: 120 },
    children: [new TextRun({ text, bold: true, font: "Times New Roman", size, color: NAVY })],
  });
}

function caption(text) {
  return new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { before: 60, after: 180 },
    children: [new TextRun({ text, italics: true, font: "Times New Roman", size: 20, color: "444444" })],
  });
}

function cell(text, width, opts = {}) {
  collected.push(String(text));
  const fill = opts.fill || (opts.header ? NAVY : "FFFFFF");
  const color = opts.header ? "FFFFFF" : INK;
  const lines = String(text).split("\n");
  return new TableCell({
    width: { size: width, type: WidthType.DXA },
    borders,
    shading: { type: ShadingType.CLEAR, fill },
    margins: { top: 50, bottom: 50, left: 70, right: 70 },
    verticalAlign: VerticalAlign.CENTER,
    columnSpan: opts.span,
    children: lines.map((line, i) => new Paragraph({
      alignment: opts.align || AlignmentType.LEFT,
      spacing: { before: 20, after: 20 },
      children: runs(line, opts.size || 18, color, { bold: opts.header || opts.bold }),
    })),
  });
}

function makeTable(headers, rows, widths, opts = {}) {
  const headerRow = new TableRow({
    tableHeader: true,
    cantSplit: true,
    children: headers.map((h, i) => cell(h, widths[i], { header: true, size: opts.size || 17 })),
  });
  const body = rows.map((row, r) => new TableRow({
    cantSplit: true,
    children: row.map((value, i) => cell(value, widths[i], {
      fill: r % 2 === 0 ? "F7FAFC" : "FFFFFF",
      size: opts.size || 17,
      bold: opts.boldFirst && i === 0,
    })),
  }));
  return new Table({
    width: { size: CONTENT_W, type: WidthType.DXA },
    columnWidths: widths,
    rows: [headerRow, ...body],
  });
}

function image(file, widthPx, heightPx, alt) {
  return new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { before: 120, after: 40 },
    children: [new ImageRun({
      type: "png",
      data: fs.readFileSync(file),
      transformation: { width: widthPx, height: heightPx },
      altText: { name: alt, title: alt, description: alt },
    })],
  });
}

function scale(file, maxW) {
  // PNGs are rendered at 1600 px wide; heights follow the SVG aspect via a probe of the PNG header.
  const buf = fs.readFileSync(file);
  const w = buf.readUInt32BE(16);
  const h = buf.readUInt32BE(20);
  const width = maxW;
  const height = Math.round(maxW * h / w);
  return { width, height };
}

const collected = [];
function keep(node, sourceText) {
  if (sourceText) collected.push(sourceText);
  return node;
}

const W = [1400, 1500, 1500, 1700, 1700];
function widths(parts) {
  const sum = parts.reduce((a, b) => a + b, 0);
  const scaled = parts.map((p) => Math.round(CONTENT_W * p / sum));
  scaled[scaled.length - 1] += CONTENT_W - scaled.reduce((a, b) => a + b, 0);
  return scaled;
}

const s1 = image(fig1, scale(fig1, 620).width, scale(fig1, 620).height, "System architecture");
const s2 = image(fig2, scale(fig2, 620).width, scale(fig2, 620).height, "Gantt chart");
const s3 = image(fig3, scale(fig3, 580).width, scale(fig3, 580).height, "Use case diagram");
const s4 = image(fig4, scale(fig4, 580).width, scale(fig4, 580).height, "Class diagram");

const children = [];
function add(node, text) {
  children.push(keep(node, text));
}

add(new Paragraph({
  alignment: AlignmentType.CENTER,
  spacing: { before: 0, after: 40 },
  children: [new TextRun({ text: "BIRUNI UNIVERSITY", bold: true, font: "Times New Roman", size: 36, color: NAVY })],
}));
add(para("Faculty of Engineering and Natural Sciences", { align: AlignmentType.CENTER, size: 22, after: 0 }));
add(para("Department of Computer Engineering", { align: AlignmentType.CENTER, size: 22, after: 80 }));
add(para("CMP403 Computer Project 1  ·  Fall 2026", { align: AlignmentType.CENTER, size: 22, bold: true, after: 40 }));
add(para("Midterm Exam: TÜBİTAK 2209-A Research Proposal Draft", { align: AlignmentType.CENTER, size: 24, bold: true, color: NAVY, after: 200 }));

add(para("**Program:** 2209-A, University Students Research Projects Support Programme", { align: AlignmentType.LEFT, after: 60 }));
add(para("**Project title:** Lightweight Supervised Classification of English Phishing Emails from Message Text on a Laboratory Computer", { align: AlignmentType.LEFT, after: 60 }));
add(para("**Turkish title:** Laboratuvar Bilgisayarında Çalışan Hafif bir Denetimli Öğrenme Sistemi ile İngilizce Oltalama E-postalarının Metinden Sınıflandırılması", { align: AlignmentType.LEFT, after: 60 }));
add(para("**Course project title (presentation slot 24):** AI-Based Phishing Email Detection System Using Natural Language Processing", { align: AlignmentType.LEFT, after: 60 }));
add(para("**Priority area:** Artificial intelligence and cybersecurity", { align: AlignmentType.LEFT, after: 60 }));
add(para("**Duration:** 12 months    **Requested budget:** 10,000 TL    **Program ceiling:** 12,000 TL", { align: AlignmentType.LEFT, after: 160 }));

add(makeTable(
  ["Role", "Name", "Student ID"],
  [
    ["Project lead (yürütücü)", CFG.lead, CFG.leadId],
    ["Partner (ortak)", CFG.partner, CFG.partnerId],
    ["Academic advisor", CFG.advisor, "—"],
  ],
  widths([1.3, 2.4, 1.2]),
));
add(para(""));
add(para("**Institution where the research will be carried out:** Biruni University, Faculty of Engineering and Natural Sciences, Department of Computer Engineering, Istanbul, Türkiye.", { align: AlignmentType.LEFT }));
add(para("**Presentation:** Slot 24, Friday 6 November 2026, 15:00–15:10. This English draft follows the section order of the official 2209-A research proposal form so that it can be translated into Turkish before the call closes on 11 November 2026 at 17:30.", { align: AlignmentType.LEFT }));
add(para("The project studies English email text only. It does not connect to a commercial mail service, does not delete or block messages, and does not open attachments or links.", { align: AlignmentType.LEFT }));

add(heading("Abstract (Özet) and Keywords (Anahtar Kelimeler)", 1));
add(para(ABSTRACT));
add(para("**Keywords:** phishing email detection, natural language processing, supervised machine learning, text classification, cybersecurity", { align: AlignmentType.LEFT }));

add(heading("1.1 Importance of the Topic, Originality, and Research Question/Hypothesis (Konunun Önemi, Özgünlük ve Araştırma Sorusu/Hipotez)", 1));
add(para("Phishing is a social-engineering attack that persuades a person to reveal a password, a payment detail, or another secret. Email is still one of its main channels. The Anti-Phishing Working Group counted about 3.8 million phishing attacks during 2025, slightly above 3.76 million in 2024 [1]. The same series of reports shows that the pressure has not fallen in 2026: observed attacks rose from 971,181 in the first quarter to 1,069,681 in the second quarter, an increase of 10.1 percent [2]. In the 2026 Verizon Data Breach Investigations Report, the human element was present in 62 percent of breaches, and phishing remained involved in 16 percent of breaches [3]. Students and other ordinary users are part of this population. A message can look urgent and familiar even when the underlying text is a repeated pattern. A filter that the user cannot inspect, or that requires a heavy model and a specialist server, does not help a student understand or reproduce the decision."));
add(para("The research literature already treats phishing-email detection as a text-classification problem, and it is large. An extended systematic review of 100 studies published from 2006 to 2022 found that feature extraction was the main research focus, that support vector machines were the most commonly used classifiers, and that term frequency–inverse document frequency weights and word embeddings were the most common natural-language representations [4]. An earlier survey by the same lead authors had already argued that natural language processing and machine learning are suitable tools, while also concluding that no single published method had closed the problem [5]. A 2020 review of spam and phishing filtering separated content features from behavior features and reported that its own classical models reached about 99 percent accuracy on unsolicited bulk mail [6]. That result is important, but it mixes spam with phishing and it is not a latency-limited study of message text alone."));
add(para("Deep-learning reviews describe a second family of methods. A 2023 review of deep models for phishing email concludes that convolutional and recurrent networks can learn patterns that blacklist and signature filters miss, but it also points to unclear dataset descriptions, remaining misclassification, and little measurement of running time [7]. A 2024 review of 33 deep-learning papers reaches a sharper conclusion: the main open problem is no longer a single accuracy number, but whether a detector still works when phishing text changes [8]. These reviews justify taking deep models seriously. They also show why a 12-month undergraduate project should not start by training a large neural model."));
add(para("The empirical papers fall into three groups."));
add(para("**Text and graph models.** Alhogail and Alsabih classified the body of the email with a graph convolutional network and reported 98.2 percent accuracy and a false-positive rate of 0.015 [9]. The study is directly relevant because it uses message text and explicitly does not analyze attachments or linked pages. The model, however, is heavier than a term-weighting pipeline, and the paper does not set a decision-time limit on an ordinary computer. Al Tawil and colleagues compared term-weighting features, word embeddings, and a pretrained transformer on a public set of 18,650 messages [10]. Their best term-weighting multilayer model reached 0.98 accuracy, and the transformer reached 0.99. The scores are high, yet they come from one collection, with no separate robustness corpus and no stated time budget. Meléndez, Ptaszynski, and Masui compared classical models and transformers on 119,148 messages [11]. The best classical model, using term weights, reached 0.9876 accuracy. The best transformer reached 0.9943. The gain from the heavy model was therefore small. Their training split was also unusual: only 30 percent of the data was used for training, and the split was not shuffled. The paper shows that classical term-weighting models can already be very strong, and that a higher headline number is not, by itself, evidence that a heavier model is needed."));
add(para("**Hybrid and ensemble models.** Bountakas and Xenakis combined message text with other email content, including header and link traits, and classified the result with ensemble methods [12]. On an imbalanced set of 32,051 legitimate messages and 3,460 phishing messages, soft voting reached an F1 score of 0.9942. The paper is a strong argument that extra email traits can help. It is also a different problem from the one fixed for this project since the first course assignment: message text only, with no attachment analysis and no live link inspection. The ensemble is also more complex than a single classical classifier, which matters when the computer is a shared laboratory machine."));
add(para("**Turkish email-text research.** Güven compared classical models and pretrained language models on Turkish spam email [13]. The best neural-network result among the classical group was 90.15 percent accuracy, and the best language models reached 94.08 percent. This is useful local evidence that Turkish email text can be classified, and that a heavier language model can gain a few points. It is spam detection rather than phishing detection, and it is Turkish rather than English. This project does not change its language. The approved scope is English message text. Turkish phishing text is a follow-up study, not a silent change of topic, and this proposal does not claim that no Turkish phishing study exists."));

add(para("Table 1 puts the closest experimental studies side by side. The numbers are the authors’ reported figures. They are not a single benchmark, because the collections, the class balances, and the splits differ."));
add(makeTable(
  ["Study", "Method", "Data", "Reported result", "Limitation for this project"],
  [
    ["[9]", "Graph network on the message body", "Email body text", "98.2% accuracy; false-positive rate 0.015", "Heavier than term weights; no time limit on an ordinary computer"],
    ["[10]", "Term weights, embeddings, and a pretrained transformer", "18,650 public messages", "0.98 and 0.99 accuracy for the best models in each family", "One collection; no separate robustness test; no time limit"],
    ["[11]", "Classical term-weighting models versus transformers", "119,148 messages", "0.9876 classical; 0.9943 transformer", "Unusual 30% training split; the extra accuracy is small"],
    ["[12]", "Hybrid content and text features with an ensemble", "32,051 legitimate and 3,460 phishing", "F1 score 0.9942", "Uses more than message text; complex; strong imbalance"],
    ["[13]", "Classical models and language models", "Turkish email", "90.15% and 94.08% accuracy", "Spam rather than phishing; Turkish rather than English"],
  ],
  widths([0.7, 1.7, 1.5, 1.6, 1.8]),
  { size: 16 },
));
add(caption("Table 1. Comparison of closely related studies. Reported results are not directly comparable across rows."));

add(para("**The gap.** High accuracy on one collection is not the same as a reproducible answer to a pre-stated question. Studies [9]–[12] report accuracy or F1 scores above 0.98, but they do not share one split, one definition of the text, or one limit on decision time. Reviews [7] and [8] add that datasets are often poorly specified and that adaptation to new phishing text is unresolved. What is missing is a small, fully specified experiment with all of the following fixed before the final measurement: English message text only; one cleaning pipeline; term weights estimated only on the training messages; a model chosen on a validation split and then locked; one use of a held-out test split; a second public collection that did not vote in that choice; and a median decision time of at most 2 seconds for a message of up to 1,000 words on a laboratory computer. That is the gap this project fills."));
add(para("**Originality.** The scientific value is a measurement of how far a fixed lightweight pipeline goes when the thresholds and the time limit are declared in advance [4], [8], [11]. The novelty is not a new learning algorithm. Support vector machines and term weights are already common [4], and classical models can already score close to transformers [11]. The contribution is methodological. It is the package itself: a frozen split, a shared cleaning path, a training-only feature fit, a single test, a separate robustness collection, and a time limit that matches a normal laboratory computer. The topic sits in the national priority areas of artificial intelligence and cybersecurity, which is the alignment recorded for this team since Homework 1."));
add(para("**Research question.** Can a classical supervised classifier, using only cleaned English message text and term frequency–inverse document frequency weights, reach at least 85% accuracy and a phishing-class F1 score of at least 0.80 on a held-out test set, with a median prediction time of at most 2 seconds for messages of up to 1,000 words on a standard laboratory computer?"));
add(para("**Hypotheses.** H0: the accuracy of the locked classifier on the predefined held-out test set is below 85%. H1: that accuracy is at least 85%. The phishing-class precision target of 80%, the recall target of 80%, and the F1 target of 0.80 are co-primary success criteria, not optional extras. A paired comparison with the strongest candidate that was not selected will use McNemar’s test with continuity correction, two-sided, at α = 0.05. A Wilson 95% confidence interval for accuracy will be reported with the point estimate. The project success rule remains the pre-stated point-estimate thresholds, so the interval informs the reader without silently changing the target. H1 is rejected by the project’s own rule if the test accuracy is below 85%, or if any co-primary threshold is missed."));

add(heading("1.2 Aim and Objectives (Amaç ve Hedefler)", 1));
add(para("**Aim.** The aim of this project is to develop and evaluate a lightweight text-only system that classifies English emails as phishing or legitimate, using natural language processing, term frequency–inverse document frequency weights, and a classical supervised classifier, on a standard laboratory computer."));
add(para("The objectives restate the measurable targets from Homework 3 in the action-verb form required by the proposal. Each objective is an outcome, and each one reappears in a work-package success criterion."));
add(bullet("Prepare a cleaned, labeled collection of at least 5,000 English emails, with direct identifiers replaced and a stratified training, validation, and test split written down before any model is compared (WP1)."));
add(bullet("Select, on the validation split only, a classical classifier that reaches at least 85% accuracy and a phishing-class F1 score of at least 0.80 (WP2)."));
add(bullet("Deliver a local text-entry prototype that returns “Phishing” or “Legitimate” with a median time of at most 2 seconds for a message of up to 1,000 words, measured after the model has been loaded (WP3)."));
add(bullet("Confirm, on the untouched test split, at least 85% accuracy, 80% phishing precision, 80% phishing recall, and a phishing F1 score of at least 0.80, and classify at least 90 of 100 test messages correctly through the prototype (WP4)."));
add(bullet("Report an error analysis of the misclassified test messages and a robustness result on a second public collection that was not used to choose the classifier (WP4)."));
add(para("Objectives that only say “review the literature” or “learn a programming language” are intentionally absent. Reading and implementation skill are part of the technical packages, not separate outcomes."));

add(heading("2. Method (Yöntem)", 1));
add(para("**Research design.** The study is a quantitative design-and-build experiment. Several classical classifiers are compared under one locked text pipeline, and the selected classifier is then tested once. The design is comparative rather than a survey of users. No volunteer is asked to label private mail, and no person’s screen or mailbox is recorded."));
add(para("**Why this method.** Term weights and support vector machines are the most common representation and classifier family in the phishing-email literature reviewed by Salloum and colleagues [4]. A large head-to-head comparison found that a classical term-weighting model already reached 0.9876 accuracy, within one point of the best transformer in that study [11]. A graph model can score higher on body text [9], and a hybrid ensemble can score higher still when headers and links are added [12], but both move away from the lightweight, text-only constraint fixed for this project. The chosen method is therefore the simplest method that the literature says is competitive, and it can be trained on the department’s ordinary computers. A dedicated graphics accelerator is not required and is not requested."));
add(para("**System architecture.** Figure 1 shows the two paths that must stay consistent. In the offline path, public emails are cleaned, the term weights are fit on the training split, and the classifier is trained. The fitted vectorizer and the classifier are saved. In the online path, the user pastes a message, the interface rejects empty text, the same cleaning steps run, the saved vectorizer transforms the text, and the saved classifier returns one label. The interface displays that label. Homework 4–5 produced the same decomposition; Figure 1 is the proposal version of that architecture. The use-case and class views are in Annex 3 so that this section stays on the experimental method."));
add(s1, "Figure 1. System architecture. The offline path writes the two saved files used by the online path.");
add(caption("Figure 1. System architecture of the text-only classifier. Gold boxes are the decision the user sees. The brown path is training and is not repeated when a new message is classified."));

add(para("**Requirements.** Table 2 summarizes the requirements that the method must satisfy. The full list and the traceability matrix from Homework 4–5 are in Annex 2."));
add(makeTable(
  ["ID", "Requirement", "Target"],
  [
    ["FR-1", "Accept message text typed or pasted by the user", "Text body only"],
    ["FR-2", "Clean that text with the pipeline used in training", "Same steps, no refit"],
    ["FR-3", "Convert the cleaned text with the saved term-weighting model", "Training-split weights"],
    ["FR-4", "Label a valid message as Phishing or Legitimate", "One of the two labels"],
    ["FR-5", "Display the label, or a clear validation error", "Empty input is rejected"],
    ["NFR-1", "Accuracy on the untouched test split", "At least 85%"],
    ["NFR-2", "Phishing precision, recall, and F1 score", "At least 80%, 80%, and 0.80"],
    ["NFR-3", "Median decision time after the model is loaded", "At most 2 seconds up to 1,000 words"],
    ["NFR-4", "Hardware", "A laboratory computer, with no dedicated accelerator"],
  ],
  widths([0.8, 2.6, 1.6]),
));
add(caption("Table 2. Requirements that the method is built to meet."));

add(para("**Data.** Phishing messages will be taken from the public Nazario phishing corpus, which the 2022 review identified as the most commonly used phishing-email collection [4]. Legitimate messages will be taken from the ham subset of the public SpamAssassin corpus. If that subset is too small after cleaning, further legitimate messages will be sampled from a second public research corpus of real corporate mail. The licence of each corpus, the exact counts, and the class balance will be written into a dataset note before training starts. The preparation target is at least 5,000 labeled English messages after cleaning. Messages are deduplicated on the cleaned body so that the same text cannot sit in both the training split and the test split."));
add(para("Cleaning keeps the message body and removes the header from the features. This is a deliberate limit: header fields can help [12], but they are outside the text-only question. Addresses, phone-like numbers, and links are replaced by placeholder tokens, so the model may learn that a link is present without storing the raw address, and without fetching the link. Letters are lower-cased, markup is removed, the text is tokenized, and stop words are removed. Stemming is allowed only if it is chosen during WP1 and then frozen. The same steps are used for training messages and for pasted messages. Both students will re-read an audit sample of 200 messages. If more than 10 percent of the audited phishing labels are clearly wrong, that corpus is not used."));
add(para("The split is stratified by class: 70 percent training, 15 percent validation, and 15 percent test. For a collection of 5,000 messages the test split contains about 750 messages. At an accuracy of 0.85, the standard error of that proportion is about 1.3 percentage points, which is small enough to tell a result near the target from a result that has clearly missed it. The test split is stored separately after the split is frozen. Model selection is forbidden from reading it. The robustness collection is a public source that contributed no training message. If only two sources are available, one entire source is held out for the robustness check and is not used to choose the classifier. About 15 percent of 5,000 is also the basis for the interface check: 100 of the test messages are passed through the prototype, and at least 90 must match the true label."));

add(para("**Algorithms and comparison.** The candidates are multinomial naive Bayes, L2-regularized logistic regression, a linear support vector machine, and a random forest if its training time on the laboratory computer stays practical. All four, or the first three if the forest is too slow, use the same term-weighting representation. The vectorizer is fit on the training split only. If the phishing class is under 30 percent of the training split, class weights are used where the algorithm allows them. The selection rule is fixed now: choose the candidate with the highest phishing-class F1 score on the validation split, among those with validation accuracy of at least 85%. If none meets 85%, the Month 5 risk plan in Section 3.2 is triggered, and the test split is still not opened. The decision threshold may be tuned on the validation split to raise the phishing F1 score, and that threshold is then frozen. A random seed is recorded so the comparison can be repeated."));
add(para("**Evaluation plan.** After the model is locked, the test split is used once. The reported figures are accuracy; precision, recall, and F1 score for the phishing class; and the confusion matrix. A Wilson 95% confidence interval is reported for accuracy. McNemar’s test with continuity correction compares the locked model with the strongest candidate that was not selected, at α = 0.05. A majority-class baseline, which labels every message with the larger training class, is reported as a sanity check. Latency is measured on 100 test messages of at most 1,000 words, with the model already loaded. The median must be at most 2 seconds. The 95th percentile is reported even though it is not a pass/fail gate. The robustness collection is scored once with the locked model and is not allowed to change the model. Misclassified test messages are grouped, at least into short messages, legitimate mail that looks like a newsletter, and phishing mail that lacks urgent wording. No result from this evaluation exists yet. Homework 1–5 specified the system; they did not train it."));
add(para("**Link to the work packages.** WP1 builds and freezes the collection and the split. WP2 runs the comparison and locks the model. WP3 puts the saved files behind the text-entry interface and measures latency. WP4 runs the single test, the 100-message interface check, the robustness check, and the error analysis. Literature reading, purchasing, and writing sit inside these packages. They are not separate work packages."));
add(para("**Boundaries.** The system will not connect to a commercial mail service, will not delete, block, or send mail, and will not open an attachment or a link. Those boundaries were fixed in Homework 1 and are part of the claim, not a later reduction of it."));

add(heading("3.1 Work-Time Schedule (İş-Zaman Çizelgesi)", 1));
add(para("The project duration is 12 months from the start of funding. Months are numbered, not dated, because the calendar start depends on the funding decision. The four packages overlap on purpose. Their contribution weights sum to 100 percent. Table 3 is the schedule. Figure 2 is the same schedule as a Gantt chart, with the five milestones marked."));
add(makeTable(
  ["WP", "Work package and goal", "Who", "Months", "Success criterion and contribution"],
  [
    ["WP1", "Dataset construction and label audit. Produce a cleaned English collection and freeze the split.", `${CFG.partner} (lead), ${CFG.lead}`, "1–3", `At least 5,000 labeled emails, a written stratified split, and a completed audit of 200 messages. Contribution 25%.`],
    ["WP2", "Classifier comparison under one term-weighting pipeline. Lock the model on the validation split.", `${CFG.lead} (lead), ${CFG.partner}`, "2–7", `Selected model reaches at least 85% validation accuracy and a phishing F1 score of at least 0.80. Contribution 35%.`],
    ["WP3", "Text-entry prototype and latency test. Serve the saved files through a local interface.", `${CFG.partner} (lead), ${CFG.lead}`, "6–9", `The interface returns Phishing or Legitimate, and the median time is at most 2 seconds for messages of up to 1,000 words. Contribution 20%.`],
    ["WP4", "Held-out evaluation and error analysis. Use the test split once and report the robustness check.", "Both members", "9–12", `Test accuracy at least 85%; phishing precision, recall, and F1 at least 80%, 80%, and 0.80; at least 90 of 100 interface checks correct. Contribution 20%.`],
  ],
  widths([0.55, 1.7, 1.15, 0.7, 2.1]),
  { size: 16 },
));
add(caption("Table 3. Work-time schedule. Contribution weights are 25 + 35 + 20 + 20 = 100."));
add(s2, "Figure 2. Twelve-month Gantt chart.");
add(caption("Figure 2. Gantt chart for the 12 project months. The month ranges match Table 3. M1 is the end of Month 3, M2 the end of Month 5, M3 the end of Month 7, M4 the end of Month 9, and M5 the end of Month 12."));
add(para("The critical chain is M1 (dataset frozen) to M3 (model locked) to M4 (latency checked) to M5 (final test). M2, at the end of Month 5, is the checkpoint that triggers the accuracy contingency in Section 3.2. WP2 starts in Month 2 so that cleaning code can be tested on the first corpus, but model selection cannot finish before M1. WP4 cannot start the official test before the prototype can run the 100-message check, so WP3 sits on the chain even though the accuracy model is locked at M3."));

add(heading("3.2 Risk Management (Risk Yönetimi)", 1));
add(para("Each package has one main risk. The contingency still aims at the same classification question. It may use a smaller collection or a simpler feature variant. It does not drop the text-only scope, and it does not open the test split early."));
add(makeTable(
  ["WP", "Most important risk (probability / impact)", "Plan B"],
  [
    ["WP1", "The ethics exemption or a corpus licence is delayed, or cleaning leaves fewer than 5,000 usable messages (Medium / High).", "Submit the ethics request in Month 1. If it is unresolved at the end of Month 2, use only the corpora the committee allows. If cleaning leaves fewer than 5,000 messages, continue with a written floor of 3,000 and spend the Month 2–3 overlap on a second public source. Do not collect new personal messages."],
    ["WP2", "Validation accuracy is still below 80% at the end of Month 5 (Medium / High).", "If accuracy is below 80% at the end of Month 5, add character n-grams to the word features and apply class weights. If it is still below 85% at the end of Month 6, tune the validation threshold for the phishing F1 score and keep the lightweight models. Do not switch the project to a large neural model."],
    ["WP3", "The median decision time is above 2 seconds (Low / Medium).", "Limit the vocabulary to the 5,000 highest-weighted terms and load the saved model once. Messages above 1,000 words are rejected with an explanation, because they are outside NFR-3. The core classifier is unchanged."],
    ["WP4", "On the robustness collection, the phishing F1 score falls below 0.70 (Medium / High).", "The pass/fail target remains the frozen in-corpus test. The external score is reported as a robustness result. If it is below 0.70, analyze the errors and, without touching the frozen test split, check whether a small additional public sample from that same source recovers the score. The 85% in-corpus target is not abandoned."],
  ],
  widths([0.55, 2.2, 3.2]),
  { size: 16 },
));
add(caption("Table 4. One principal risk and a concrete contingency for each work package."));
add(para("A schedule risk sits across the chain. Examinations can slow Months 4 and 8. The response is the overlap already drawn in Figure 2, not an open-ended extension. If a member is unavailable for more than two weeks, the other member continues the active package and the advisor is told in the same week. “Work harder” is not the contingency. Loss of the frozen split, and a power cut during fitting or during the timing run, are handled by the equipment in Section 5: a second copy of the split, and a power supply that covers one laboratory computer."));

add(heading("3.3 Research Facilities (Araştırma Olanakları)", 1));
add(para("The computation fits on computers the department already provides. Those computers are listed here so that they are not requested again in the budget. A graphics workstation is not listed, because the project does not need one and this draft does not assume that the department has a free accelerator."));
add(makeTable(
  ["Infrastructure already available", "Use in the project"],
  [
    ["Computer engineering laboratory workstations", "Cleaning, classical training, prototype runs, and the latency measurement (WP2, WP3, WP4)"],
    ["University electronic library", "Access to the publisher copies of the cited papers during writing, which is done inside the technical packages"],
    ["Ordinary office software on laboratory computers", "Tables, the Gantt chart, and the proposal documents"],
  ],
  widths([1.6, 2.6]),
));
add(caption("Table 5. Facilities that the university already provides."));
add(para("Shared laboratory accounts are a poor long-term store for a frozen test split and for the two saved model files, and Table 5 does not include a battery backup assigned to this project. That is why Section 5 requests two portable solid-state drives and one uninterruptible power supply for a single laboratory computer. Those items are not listed above, because the university does not already provide them to this project."));

add(heading("4. Broad Impact (Yaygın Etki)", 1));
add(makeTable(
  ["Output type", "Expected output"],
  [
    ["Scientific / academic", "One paper submitted to a national student or engineering meeting, plus a full experimental note that could be revised into a journal article. Two papers are not promised. A 12-month undergraduate project can support one careful submission."],
    ["Economic / commercial / social", "A working prototype on a laboratory computer; a written protocol with the frozen split rules; and, where the corpus licence allows, a shareable description of the split rather than a republication of the raw mail. The interesting cost result is that no extra accelerator is required. A commercial product and a patent are not expected outcomes."],
    ["Researcher training and new projects", "Both students complete a supervised research cycle and can extend the same question as the graduation project. The natural next study is Turkish phishing text, using this protocol as the baseline. A later industry application under 2209-B is possible only after an industry partner exists. None exists now."],
  ],
  widths([1.5, 3.6]),
));
add(caption("Table 6. Expected outputs after the 12-month project."));

add(heading("5. Budget Request Table (Bütçe Talep Çizelgesi)", 1));
add(para("The pipeline trains on laboratory computers, so the budget does not buy a computer, an accelerator, or cloud computing. Those purchases would duplicate Table 5 or would contradict the lightweight requirement. Conference fees, publication fees, patent costs, meals, and accommodation are ineligible and are not requested. Consumables are zero because no material is used up. Service procurement is zero because paid computation would contradict the lightweight requirement. Travel is zero because every experiment is on campus."));
add(para("Three durable items are requested, and they sum to 10,000 TL. A Turkish retail comparison on 9 October 2026 listed a 512 GB portable solid-state drive at 3,799 TL. The request uses 3,800 TL for a working copy and 3,800 TL for a second, identical backup copy. The working copy holds the public corpora, the cleaned collection, the frozen split, and the saved vectorizer and classifier between laboratory sessions (WP1, WP2, and WP4). The backup copy is kept by the other student, so a drive failure does not destroy the locked test split that milestone M1 and the final test depend on. A larger single drive is not requested. The text collection does not need more than 512 GB, and two separate copies protect the split better than one larger device."));
add(para("The third item is a line-interactive uninterruptible power supply in the 850 VA class, requested at 2,400 TL. A retail comparison on 11 October 2026 listed such a unit at 2,400 TL. It covers one laboratory computer during model fitting (WP2) and during the latency measurement (WP3 and the 2-second requirement). A short outage can corrupt the saved classifier or force the timing run to be discarded. All three items will be registered in the university inventory after the project."));
add(makeTable(
  ["Item", "Category", "Qty", "Unit (TL)", "Total (TL)", "Linked to", "Justification"],
  [
    [
      "Portable solid-state drive, 512 GB, working copy",
      "Machinery / equipment",
      "1",
      "3,800",
      "3,800",
      "WP1, WP2, WP4",
      "Holds the corpora, the frozen split, and the saved models. Listed at 3,799 TL on 9 October 2026.",
    ],
    [
      "Portable solid-state drive, 512 GB, backup copy",
      "Machinery / equipment",
      "1",
      "3,800",
      "3,800",
      "WP1, WP4",
      "Second copy of the locked test split, kept by the other student, so one drive failure does not erase milestone M1.",
    ],
    [
      "Line-interactive uninterruptible power supply, 850 VA",
      "Machinery / equipment",
      "1",
      "2,400",
      "2,400",
      "WP2, WP3",
      "Covers one laboratory computer during fitting and the timing run. Listed at 2,400 TL on 11 October 2026.",
    ],
  ],
  widths([1.2, 0.85, 0.4, 0.55, 0.6, 0.75, 1.85]),
  { size: 14 },
));
add(caption("Table 7. Detailed budget items. No brand name is specified. Any current unit of the stated capacity, at the stated price, meets the need. The three lines sum to 10,000 TL."));
add(makeTable(
  ["Budget type", "Requested amount (TL)", "Justification of the request"],
  [
    ["Consumables (Sarf Malzeme)", "0", "No material is used up. Each drive includes its own cable."],
    ["Machinery / equipment (Makine/Teçhizat – Demirbaş)", "10,000", "Two 512 GB portable solid-state drives (3,800 TL each) and one 850 VA line-interactive power supply (2,400 TL), for WP1–WP4."],
    ["Service procurement (Hizmet Alımı)", "0", "Classical training fits on laboratory computers. Paid computation would contradict NFR-4."],
    ["Travel (Ulaşım)", "0", "All collection, training, and testing are at Biruni University."],
    ["TOTAL", "10,000", "Within the 12,000 TL ceiling of the 2026 2209-A call. This figure is the figure to enter in the online application, and it cannot be changed after the call closes."],
  ],
  widths([2.2, 1.2, 3.2]),
));
add(caption("Table 8. Budget summary required by the proposal form. 3,800 + 3,800 + 2,400 = 10,000 TL."));

add(heading("6. Other Matters You Wish to State (Belirtmek İstediğiniz Diğer Konular)", 1));
add(para("**Work already completed.** The team has finished the course preparation that this proposal now consolidates. Homework 1 fixed the two-student team, the English text-only scope, and the priority-area alignment. Homework 2 fixed the success thresholds and reviewed the first studies. Homework 3 wrote the problem statement, the objectives tree, the requirements, the hypothesis, and the SMART goal. Homework 4–5 drew the architecture, the use case, the class structure, the sequence of a classification, and the traceability matrix. There is no trained model and no measured accuracy yet. Claiming otherwise would be false."));
add(para("**Ethics.** The project does not recruit participants, does not run a questionnaire, and does not record voice, health, or wearable data. It does use public corpora of real correspondence, which can contain names and addresses. Direct identifiers will be replaced by placeholders before features are fit. Because the texts come from real messages, the team will ask the university ethics committee in Month 1 for an exemption, or for confirmation that an exemption is the right document. Training will not start until that answer is received. If a later usability test with volunteers is proposed, it will not start without a separate approval. No such test is in the current plan. The 100-message check is performed by the two students on the public test split."));
add(para("**Responsible use of generative tools.** A generative writing tool was used to help assemble this draft. The team is responsible for every sentence, figure, and reference. Every scholarly source in Annex 1 was checked against a publisher page or a DOI. Statistical figures from [1]–[3] were taken from the cited reports. No experimental result of this project has been invented, because none exists yet."));
add(para("**Before 11 November 2026.** The remaining application steps are to confirm the advisor record, register both students in the researcher information system, file the ethics request, translate this draft into the official Turkish form without changing the targets or the 10,000 TL budget, and keep copies of the 9 October 2026 storage quotation and the 11 October 2026 power-supply quotation. The presentation is on 6 November 2026, after the written deadline of 29 October 2026. An updated slide file, if needed, can be uploaded until 5 November 2026 at 23:59."));

add(new Paragraph({ children: [new PageBreak()] }));
add(heading("7. Annexes (Ekler)", 1));
add(para("Annexes are outside the body page count. Annex 1 is the reference list. Annex 2 repeats the requirements and the traceability matrix. Annex 3 holds the supporting diagrams. Annex 4 is the detailed work breakdown."));

add(heading("Annex 1. References (Kaynaklar)", 2));
add(para("Entries [4]–[13] are the ten scholarly sources. At least half of them were published in 2021–2026; only [6] is older. Entries [1]–[3] are official statistical reports. They support the importance of the problem and are not counted toward the scholarly minimum. Every entry below is cited in the body. The citation style is IEEE.", { align: AlignmentType.LEFT }));

const references = [
  "[1] Anti-Phishing Working Group, “Phishing activity trends report, 4th quarter 2025,” APWG, 2026. [Online]. Available: https://docs.apwg.org/reports/apwg_trends_report_q4_2025.pdf",
  "[2] Anti-Phishing Working Group, “Phishing activity trends report, 2nd quarter 2026,” APWG, 2026. [Online]. Available: https://docs.apwg.org/reports/apwg_trends_report_q2_2026.pdf",
  "[3] Verizon, “2026 Data Breach Investigations Report,” Verizon, 2026.",
  "[4] S. Salloum, T. Gaber, S. Vadera, and K. Shaalan, “A systematic literature review on phishing email detection using natural language processing techniques,” IEEE Access, vol. 10, pp. 65703–65727, 2022, doi: 10.1109/ACCESS.2022.3183083.",
  "[5] S. A. Salloum, T. Gaber, S. Vadera, and K. Shaalan, “Phishing email detection using natural language processing techniques: A literature survey,” Procedia Computer Science, vol. 189, pp. 19–28, 2021, doi: 10.1016/j.procs.2021.05.077.",
  "[6] T. Gangavarapu, C. D. Jaidhar, and B. Chanduka, “Applicability of machine learning in spam and phishing email filtering: review and approaches,” Artificial Intelligence Review, vol. 53, no. 7, pp. 5019–5081, 2020, doi: 10.1007/s10462-020-09814-9.",
  "[7] K. Thakur, M. L. Ali, M. A. Obaidat, and A. Kamruzzaman, “A systematic review on deep-learning-based phishing email detection,” Electronics, vol. 12, no. 21, Art. no. 4545, 2023, doi: 10.3390/electronics12214545.",
  "[8] P. H. Kyaw, J. Gutierrez, and A. Ghobakhlou, “A systematic review of deep learning techniques for phishing email detection,” Electronics, vol. 13, no. 19, Art. no. 3823, 2024, doi: 10.3390/electronics13193823.",
  "[9] A. Alhogail and A. Alsabih, “Applying machine learning and natural language processing to detect phishing email,” Computers & Security, vol. 110, Art. no. 102414, 2021, doi: 10.1016/j.cose.2021.102414.",
  "[10] A. Al Tawil, L. Almazaydeh, D. Qawasmeh, B. Qawasmeh, M. Alshinwan, and K. Elleithy, “Comparative analysis of machine learning algorithms for email phishing detection using TF-IDF, Word2Vec, and BERT,” Computers, Materials & Continua, vol. 81, no. 2, 2024, doi: 10.32604/cmc.2024.057279.",
  "[11] R. Meléndez, M. Ptaszynski, and F. Masui, “Comparative investigation of traditional machine-learning models and transformer models for phishing email detection,” Electronics, vol. 13, no. 24, Art. no. 4877, 2024, doi: 10.3390/electronics13244877.",
  "[12] P. Bountakas and C. Xenakis, “HELPHED: Hybrid ensemble learning phishing email detection,” Journal of Network and Computer Applications, vol. 210, Art. no. 103545, 2023, doi: 10.1016/j.jnca.2022.103545.",
  "[13] Z. A. Güven, “Türkçe e-postalarda spam tespiti için makine öğrenme yöntemlerinin ve dil modellerinin analizi,” Avrupa Bilim ve Teknoloji Dergisi, no. 47, pp. 1–6, 2023, doi: 10.31590/ejosat.1234079.",
];
references.forEach((ref) => add(para(ref, { align: AlignmentType.LEFT, size: 21, after: 80 })));

add(heading("Annex 2. Requirements and traceability", 2));
add(para("Table 9 is the traceability matrix prepared in Homework 4–5 and aligned with Table 2. Non-functional targets are tested in WP2 and WP4 rather than by a single class."));
add(makeTable(
  ["Requirement", "Architecture in Figure 1", "Supporting diagram"],
  [
    ["FR-1 Accept message text", "Block 2, Detection interface", "Figure 3 use case “Enter email text”; Figure 4 DetectionUI and EmailInput"],
    ["FR-2 Same cleaning pipeline", "Block 4 and block B", "Figure 4 TextPreprocessor"],
    ["FR-3 Term weights from the saved model", "Block 5 and block D", "Figure 4 FeatureVectorizer"],
    ["FR-4 Classify as Phishing or Legitimate", "Block 6", "Figure 4 PhishingClassifier"],
    ["FR-5 Show the label or an error", "Block 7 and block 3", "Figure 3 “View the decision” and “See a validation error”"],
    ["NFR-1 to NFR-3 Metrics and latency", "Blocks 6 and 7, measured in WP4 and WP3", "Not a structural class; they are evaluation procedures"],
    ["NFR-4 No dedicated accelerator", "Training blocks C and D on a laboratory computer", "Budget Section 5 requests no accelerator"],
  ],
  widths([1.5, 1.8, 2.2]),
  { size: 16 },
));
add(caption("Table 9. Traceability from requirements to the architecture and the annex diagrams."));

add(heading("Annex 3. Supporting diagrams from Homework 4–5", 2));
add(para("Figure 3 is the use-case view. The only actor is the user. Training is not a user action. Figure 4 is the class view. The sequence of a successful classification is: the user submits text; EmailInput validates it; TextPreprocessor cleans it; FeatureVectorizer transforms it with the saved weights; PhishingClassifier predicts; PredictionResult returns to DetectionUI. If validation fails, the sequence stops at the error message and the classifier is not called."));
add(s3, "Figure 3. Use case diagram.");
add(caption("Figure 3. Use-case diagram. The system boundary excludes mailbox actions such as deleting or forwarding a message."));
add(s4, "Figure 4. Class diagram.");
add(caption("Figure 4. Class diagram. TrainingPipeline is the only component allowed to fit the vectorizer and the classifier."));

add(heading("Annex 4. Detailed work breakdown", 2));
add(para("The breakdown below is inside the four work packages. It is not a fifth package, and it contains no package called “literature review,” “purchasing,” or “report writing.”"));
add(bullet("WP1.1 Record the licence and the source address of each corpus. WP1.2 Remove exact duplicate bodies after cleaning. WP1.3 Replace addresses, phone-like numbers, and links with placeholders. WP1.4 Write the 70/15/15 stratified split and store the test split apart from the rest. WP1.5 Complete the 200-message label audit. Exit criterion: the dataset note is frozen (milestone M1)."));
add(bullet("WP2.1 Freeze the cleaning steps. WP2.2 Fit term weights on the training split only. WP2.3 Train the candidate classifiers. WP2.4 Compare them on the validation split. WP2.5 Apply the Month 5 checkpoint (milestone M2) and lock the model and the threshold at milestone M3."));
add(bullet("WP3.1 Build the text box, the validation message, and the two-label display. WP3.2 Load the saved files once per session. WP3.3 Measure the median and the 95th percentile latency. Exit criterion: milestone M4."));
add(bullet("WP4.1 Score the frozen test split once. WP4.2 Pass 100 of those test messages through the interface. WP4.3 Score the robustness collection once, without changing the model. WP4.4 Group the errors and compute the Wilson interval and McNemar’s test. Exit criterion: milestone M5."));

add(para("End of the proposal draft.", { align: AlignmentType.CENTER, before: 200 }));

const abstractWords = wordCount(ABSTRACT);
if (abstractWords < 200 || abstractWords > 300) {
  throw new Error(`Abstract word count ${abstractWords} is outside 200–300`);
}

const blob = collected.join("\n") + "\n" + ABSTRACT + "\n" + references.join("\n");
const order = [];
for (const match of blob.matchAll(/\[(\d+)\]/g)) {
  const n = Number(match[1]);
  if (!order.includes(n)) order.push(n);
}
const expected = Array.from({ length: references.length }, (_, i) => i + 1);
if (order.join(",") !== expected.join(",")) {
  throw new Error(`Citation order mismatch.\nFound: ${order.join(",")}\nExpected: ${expected.join(",")}`);
}
for (const token of ["85%", "80%", "0.80", "2 seconds", "5,000", "3,800", "2,400", "10,000", "12,000", "25%", "35%", "20%"]) {
  if (!blob.includes(token)) throw new Error(`Missing consistent token: ${token}`);
}

const header = new Header({
  children: [new Paragraph({
    border: { bottom: { style: BorderStyle.SINGLE, size: 8, color: NAVY, space: 6 } },
    spacing: { after: 80 },
    children: [
      new TextRun({ text: "CMP403  ·  TÜBİTAK 2209-A Proposal Draft  ·  Slot 24", font: "Times New Roman", size: 18, color: NAVY }),
    ],
  })],
});
const footer = new Footer({
  children: [new Paragraph({
    alignment: AlignmentType.CENTER,
    border: { top: { style: BorderStyle.SINGLE, size: 6, color: NAVY, space: 8 } },
    children: [
      new TextRun({ text: "Biruni University  ·  Page ", font: "Times New Roman", size: 18, color: "555555" }),
      new TextRun({ children: [PageNumber.CURRENT], font: "Times New Roman", size: 18, color: "555555" }),
      new TextRun({ text: " of ", font: "Times New Roman", size: 18, color: "555555" }),
      new TextRun({ children: [PageNumber.TOTAL_PAGES], font: "Times New Roman", size: 18, color: "555555" }),
    ],
  })],
});

const doc = new Document({
  creator: "CMP403 project team",
  title: "Lightweight Supervised Classification of English Phishing Emails from Message Text on a Laboratory Computer",
  description: "TÜBİTAK 2209-A midterm proposal draft, slot 24",
  styles: {
    default: {
      document: { styles: [{ id: "Normal", run: { font: "Times New Roman", size: 24 } }] },
    },
  },
  sections: [{
    properties: {
      page: {
        size: { width: PAGE_W, height: convertMillimetersToTwip(297) },
        margin: { top: MARGIN, bottom: MARGIN, left: MARGIN, right: MARGIN, header: 500, footer: 500 },
      },
    },
    headers: { default: header },
    footers: { default: footer },
    children,
  }],
});

const docxName = "24_PhishingEmailNLP_2209A_Draft.docx";
const pptxName = "24_PhishingEmailNLP_Slides.pptx";

function buildSlides() {
  const pres = new PptxGenJS();
  pres.defineLayout({ name: "WIDE", width: 13.333, height: 7.5 });
  pres.layout = "WIDE";
  pres.author = `${CFG.lead} and ${CFG.partner}`;
  pres.title = "2209-A Phishing Email Classification";
  pres.subject = "CMP403 midterm presentation, slot 24";

  const footerBar = (slide, speaker, minutes) => {
    slide.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 13.333, h: 0.12, fill: { color: NAVY } });
    slide.addShape(pres.shapes.RECTANGLE, { x: 0, y: 7.28, w: 13.333, h: 0.22, fill: { color: NAVY } });
    slide.addText("CMP403  ·  TÜBİTAK 2209-A  ·  Slot 24  ·  6 November 2026", {
      x: 0.35, y: 7.28, w: 8.5, h: 0.22, fontFace: "Calibri", fontSize: 11, color: "FFFFFF", margin: 0,
    });
    slide.addText(`${speaker}  ·  ${minutes}`, {
      x: 8.6, y: 7.28, w: 4.4, h: 0.22, fontFace: "Calibri", fontSize: 11, color: "F4E8C8", align: "right", margin: 0,
    });
  };
  const h1 = (slide, text) => {
    slide.addText(text, { x: 0.4, y: 0.28, w: 12.5, h: 0.48, fontFace: "Calibri", fontSize: 26, bold: true, color: NAVY, margin: 0 });
  };

  // 1
  {
    const s = pres.addSlide();
    s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 0.22, h: 7.5, fill: { color: NAVY } });
    s.addText("TÜBİTAK 2209-A  ·  RESEARCH PROPOSAL", {
      x: 0.55, y: 0.85, w: 12, h: 0.32, fontFace: "Calibri", fontSize: 14, bold: true, color: GOLD, margin: 0,
    });
    s.addText("Lightweight Supervised Classification of English Phishing Emails from Message Text", {
      x: 0.55, y: 1.25, w: 12.2, h: 1.35, fontFace: "Calibri", fontSize: 30, bold: true, color: NAVY, margin: 0,
    });
    s.addText("Biruni University  ·  Computer Engineering  ·  CMP403  ·  Fall 2026", {
      x: 0.55, y: 2.75, w: 12, h: 0.32, fontFace: "Calibri", fontSize: 16, color: TEAL, margin: 0,
    });
    s.addTable([
      [
        { text: "Project lead", options: { fill: { color: NAVY }, color: "FFFFFF", bold: true } },
        { text: `${CFG.lead}   ·   ${CFG.leadId}`, options: { fill: { color: "F7FAFC" } } },
      ],
      [
        { text: "Partner", options: { fill: { color: NAVY }, color: "FFFFFF", bold: true } },
        { text: `${CFG.partner}   ·   ${CFG.partnerId}`, options: { fill: { color: "FFFFFF" } } },
      ],
      [
        { text: "Academic advisor", options: { fill: { color: NAVY }, color: "FFFFFF", bold: true } },
        { text: CFG.advisor, options: { fill: { color: "F7FAFC" } } },
      ],
      [
        { text: "Where", options: { fill: { color: NAVY }, color: "FFFFFF", bold: true } },
        { text: "Department of Computer Engineering, Biruni University", options: { fill: { color: "FFFFFF" } } },
      ],
    ], {
      x: 0.55, y: 3.35, w: 10.5, h: 1.9, colW: [2.6, 7.9], fontFace: "Calibri", fontSize: 15, color: INK, border: [{ pt: 0.5, color: "D0D7DE" }, { pt: 0.5, color: "D0D7DE" }, { pt: 0.5, color: "D0D7DE" }, { pt: 0.5, color: "D0D7DE" }], valign: "middle",
    });
    s.addText("Slot 24   ·   Friday 6 November 2026   ·   15:00–15:10   ·   12 months   ·   10,000 TL", {
      x: 0.55, y: 5.55, w: 12, h: 0.35, fontFace: "Calibri", fontSize: 15, color: "333333", margin: 0,
    });
    footerBar(s, "Speaker: Najib", "about 30 seconds");
    s.addNotes("Najib speaks. Introduce the program, the title, both names, and the advisor. Say: We are applying to 2209-A. The project classifies English email text as phishing or legitimate, on an ordinary laboratory computer. I am the project lead. Fateh is the partner. Our advisor is Assist. Prof. Mhd Raja Abou Harb. We present in slot 24.");
  }

  // 2
  {
    const s = pres.addSlide();
    h1(s, "The problem is still large, and it is a text problem");
    const cards = [
      ["3.8 million", "phishing attacks observed in 2025 [1]"],
      ["+10.1%", "from Q1 to Q2 2026, reaching 1,069,681 attacks [2]"],
      ["16%", "of breaches in 2026 still involve phishing [3]"],
    ];
    cards.forEach((c, i) => {
      const x = 0.4 + i * 4.25;
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y: 1.15, w: 4.0, h: 2.15, fill: { color: "F4F8FB" }, rectRadius: 0.08, line: { color: "D0D7DE", pt: 1 } });
      s.addText(c[0], { x, y: 1.35, w: 4.0, h: 0.85, align: "center", fontFace: "Calibri", fontSize: 32, bold: true, color: NAVY, margin: 0 });
      s.addText(c[1], { x: x + 0.2, y: 2.25, w: 3.6, h: 0.8, align: "center", fontFace: "Calibri", fontSize: 14, color: "333333", margin: 0 });
    });
    s.addText("Who is affected: ordinary users and students, who meet urgent, familiar-looking messages.\nWhat this project studies: the words of the English message, not a live mailbox and not an attachment.\nWhat it will not do: connect to a mail service, delete mail, or open links.", {
      x: 0.45, y: 3.6, w: 12.4, h: 1.5, fontFace: "Calibri", fontSize: 18, color: INK, margin: 0,
    });
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.4, y: 5.35, w: 12.5, h: 1.55, fill: { color: NAVY }, rectRadius: 0.08 });
    s.addText("A heavy model on a specialist server does not answer our question: how far can a lightweight text pipeline go on a laboratory computer, when the test rules are fixed first?", {
      x: 0.65, y: 5.55, w: 12.0, h: 1.15, fontFace: "Calibri", fontSize: 18, color: "FFFFFF", margin: 0,
    });
    footerBar(s, "Speaker: Najib", "about 60 seconds");
    s.addNotes("Najib speaks. Read the three numbers slowly. Then say who is affected. Then say our boundary in one sentence: English message text only. End on the dark box: we are not trying to beat every heavy model. We are asking how far a light pipeline goes when the rules are fixed first.");
  }

  // 3
  {
    const s = pres.addSlide();
    h1(s, "High scores exist. A fixed lightweight test does not.");
    s.addTable([
      [
        { text: "Study", options: { fill: { color: NAVY }, color: "FFFFFF", bold: true } },
        { text: "What they showed", options: { fill: { color: NAVY }, color: "FFFFFF", bold: true } },
        { text: "What they did not fix", options: { fill: { color: NAVY }, color: "FFFFFF", bold: true } },
      ],
      ["Graph model on the body [9]", "98.2% accuracy", "No time limit on an ordinary PC"],
      ["Classical vs. transformer [11]", "0.9876 vs. 0.9943", "A heavier model adds little here"],
      ["Hybrid ensemble [12]", "F1 score 0.9942", "Uses headers and links, not text only"],
    ], {
      x: 0.4, y: 1.1, w: 12.5, h: 2.5, colW: [3.6, 4.2, 4.7], fontFace: "Calibri", fontSize: 14, color: INK, border: [{ pt: 0.5, color: "D0D7DE" }, { pt: 0.5, color: "D0D7DE" }, { pt: 0.5, color: "D0D7DE" }, { pt: 0.5, color: "D0D7DE" }], valign: "middle",
    });
    s.addText("Gap: no shared split, no training-only feature fit, no second corpus, and no 2-second limit, all declared before the final test [7], [8].", {
      x: 0.45, y: 3.85, w: 12.3, h: 0.7, fontFace: "Calibri", fontSize: 16, color: INK, margin: 0,
    });
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.4, y: 4.7, w: 12.5, h: 2.2, fill: { color: "F7F1E6" }, rectRadius: 0.08 });
    s.addText("Our contribution is methodological, not a new algorithm.\nTerm weights and classical classifiers are already common [4]. We lock the cleaning, the split, the model choice, the test, and the time limit, then measure once.", {
      x: 0.65, y: 4.95, w: 12.0, h: 1.75, fontFace: "Calibri", fontSize: 18, color: INK, margin: 0,
    });
    footerBar(s, "Speaker: Najib", "about 70 seconds");
    s.addNotes("Najib speaks. Do not read every cell. Say: three strong papers already report scores above 98 percent. Point to the third column: none of them is our experiment. Then say the contribution in one sentence: we do not invent a new algorithm. We lock the rules and measure once. Mention that Turkish spam work exists [13], but our approved scope stays English.");
  }

  // 4
  {
    const s = pres.addSlide();
    h1(s, "Aim, objectives, and the hypothesis");
    s.addText("Aim: build and evaluate a lightweight text-only classifier for English phishing email on a laboratory computer.", {
      x: 0.45, y: 1.05, w: 12.4, h: 0.6, fontFace: "Calibri", fontSize: 18, color: INK, margin: 0,
    });
    const objs = [
      ["1", "Prepare at least 5,000 cleaned, labeled emails and freeze the split."],
      ["2", "Lock a classical model at ≥85% validation accuracy and phishing F1 ≥ 0.80."],
      ["3", "Return a label in a median of ≤2 seconds for a message of up to 1,000 words."],
      ["4", "Confirm the same targets on the untouched test set, including 90 of 100 interface checks."],
    ];
    objs.forEach((o, i) => {
      const y = 1.8 + i * 0.85;
      s.addShape(pres.shapes.OVAL, { x: 0.5, y, w: 0.48, h: 0.48, fill: { color: NAVY } });
      s.addText(o[0], { x: 0.5, y, w: 0.48, h: 0.48, align: "center", valign: "middle", fontFace: "Calibri", fontSize: 16, bold: true, color: "FFFFFF", margin: 0 });
      s.addText(o[1], { x: 1.2, y, w: 11.5, h: 0.55, fontFace: "Calibri", fontSize: 18, color: INK, margin: 0 });
    });
    s.addText("H0: test accuracy is below 85%.    H1: test accuracy is at least 85%.    The 80% precision, 80% recall, and 0.80 F1 targets are co-primary.", {
      x: 0.45, y: 5.35, w: 12.4, h: 0.7, fontFace: "Calibri", fontSize: 16, color: NAVY, margin: 0,
    });
    footerBar(s, "Speaker: Fateh", "about 50 seconds");
    s.addNotes("Fateh speaks from this slide onward. Say the aim in one sentence. Then walk through the four objectives. Stress that objective 4 uses a test set that model selection never saw. Close with H0 and H1. If asked, the fifth objective is the error analysis and the second corpus; it supports objective 4.");
  }

  // 5
  {
    const s = pres.addSlide();
    h1(s, "Method: one pipeline, then a single test");
    s.addImage({ path: fig1, x: 0.2, y: 1.05, w: 8.15, h: 8.15 * 580 / 1200 });
    const points = [
      ["Data", "Nazario phishing corpus and public legitimate mail. At least 5,000 messages."],
      ["Split", "70% train, 15% validation, 15% test. Weights fit on training only."],
      ["Models", "Naive Bayes, logistic regression, linear SVM, and a random forest if it is fast enough."],
      ["Test", "Open the test split once. McNemar test at α = 0.05 against the next-best model."],
    ];
    points.forEach((p, i) => {
      const y = 1.15 + i * 1.35;
      s.addText(p[0], { x: 8.6, y, w: 4.4, h: 0.32, fontFace: "Calibri", fontSize: 15, bold: true, color: NAVY, margin: 0 });
      s.addText(p[1], { x: 8.6, y: y + 0.32, w: 4.4, h: 0.85, fontFace: "Calibri", fontSize: 13, color: INK, margin: 0 });
    });
    footerBar(s, "Speaker: Fateh", "about 60 seconds");
    s.addNotes("Fateh speaks. Point to the top row: that is what the user sees. Point to the lower row: that is training, done once. Say the important rule: the test messages never influence the feature weights. Name the four candidate models. Say we compare them on validation, lock one, and touch the test set once.");
  }

  // 6
  {
    const s = pres.addSlide();
    h1(s, "The same numbers are the pass rule");
    const gates = [
      ["≥ 85%", "Accuracy on the untouched test split"],
      ["≥ 80%", "Phishing precision and phishing recall"],
      ["≥ 0.80", "Phishing F1 score"],
      ["≤ 2 s", "Median time, model already loaded, up to 1,000 words"],
      ["≥ 90 / 100", "Prototype checks on test messages"],
      ["α = 0.05", "McNemar test versus the next-best model"],
    ];
    gates.forEach((g, i) => {
      const col = i % 3;
      const row = Math.floor(i / 3);
      const x = 0.4 + col * 4.25;
      const y = 1.25 + row * 2.5;
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w: 4.05, h: 2.2, fill: { color: i === 0 ? NAVY : "F4F8FB" }, rectRadius: 0.08 });
      s.addText(g[0], { x, y: y + 0.25, w: 4.05, h: 0.8, align: "center", fontFace: "Calibri", fontSize: 28, bold: true, color: i === 0 ? "FFFFFF" : NAVY, margin: 0 });
      s.addText(g[1], { x: x + 0.2, y: y + 1.15, w: 3.65, h: 0.75, align: "center", fontFace: "Calibri", fontSize: 14, color: i === 0 ? "F4E8C8" : "333333", margin: 0 });
    });
    footerBar(s, "Speaker: Fateh", "about 30 seconds");
    s.addNotes("Fateh speaks. Say: these are not slides-only numbers. They are the objectives, the method, and the work-package exit rules. We have no measured accuracy yet. These are targets.");
  }

  // 7
  {
    const s = pres.addSlide();
    h1(s, "Twelve months, four packages, weights sum to 100%");
    s.addImage({ path: fig2, x: 0.25, y: 0.95, w: 8.7, h: 8.7 * 410 / 1140 });
    s.addTable([
      [
        { text: "WP", options: { fill: { color: NAVY }, color: "FFFFFF", bold: true } },
        { text: "Months", options: { fill: { color: NAVY }, color: "FFFFFF", bold: true } },
        { text: "Lead", options: { fill: { color: NAVY }, color: "FFFFFF", bold: true } },
        { text: "Exit rule", options: { fill: { color: NAVY }, color: "FFFFFF", bold: true } },
        { text: "Weight", options: { fill: { color: NAVY }, color: "FFFFFF", bold: true } },
      ],
      ["WP1 Data", "1–3", "Fateh", "≥ 5,000 emails, split frozen", "25%"],
      ["WP2 Models", "2–7", "Najib", "Validation ≥ 85% and F1 ≥ 0.80", "35%"],
      ["WP3 Prototype", "6–9", "Fateh", "Median ≤ 2 seconds", "20%"],
      ["WP4 Evaluation", "9–12", "Both", "Same targets on the test split", "20%"],
    ], {
      x: 0.35, y: 4.25, w: 12.6, h: 2.55, colW: [2.3, 1.5, 1.5, 5.5, 1.8], fontFace: "Calibri", fontSize: 12, color: INK, border: [{ pt: 0.5, color: "D0D7DE" }, { pt: 0.5, color: "D0D7DE" }, { pt: 0.5, color: "D0D7DE" }, { pt: 0.5, color: "D0D7DE" }], valign: "middle",
    });
    footerBar(s, "Speaker: Fateh", "about 45 seconds");
    s.addNotes("Fateh speaks. Point to the overlap: packages run together. Say the critical chain is dataset frozen, model locked, latency checked, final test. The weights are 25, 35, 20, and 20. There is no work package called literature review or report writing.");
  }

  // 8
  {
    const s = pres.addSlide();
    h1(s, "Three risks that could actually stop the result");
    const risks = [
      ["WP1  ·  Medium / High", "Ethics clearance or the corpus is late, or cleaning leaves too few emails.", "Ask in Month 1. If needed, use only approved public mail and a written floor of 3,000. Collect nothing new."],
      ["WP2  ·  Medium / High", "Validation accuracy is still under 80% at the end of Month 5.", "Add character n-grams and class weights. Do not jump to a large neural model, and do not open the test set."],
      ["WP4  ·  Medium / High", "The second corpus scores an F1 below 0.70.", "The pass rule stays the frozen test. Report the drop, analyze the errors, and do not refit on the test split."],
    ];
    risks.forEach((r, i) => {
      const y = 1.1 + i * 1.9;
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.4, y, w: 12.5, h: 1.75, fill: { color: "F7FAFC" }, rectRadius: 0.06, line: { color: "D0D7DE", pt: 1 } });
      s.addText(r[0], { x: 0.6, y: y + 0.12, w: 12.1, h: 0.32, fontFace: "Calibri", fontSize: 14, bold: true, color: GOLD, margin: 0 });
      s.addText(r[1], { x: 0.6, y: y + 0.48, w: 12.1, h: 0.4, fontFace: "Calibri", fontSize: 16, color: INK, margin: 0 });
      s.addText("Plan B:  " + r[2], { x: 0.6, y: y + 1.0, w: 12.1, h: 0.55, fontFace: "Calibri", fontSize: 15, color: TEAL, margin: 0 });
    });
    footerBar(s, "Speaker: Najib", "about 45 seconds");
    s.addNotes("Najib speaks this slide, so both members present a technical part. Pick these three, not every row. For the prototype risk, if asked: we cut the vocabulary to 5,000 terms and refuse messages longer than 1,000 words. The plan is specific. It is not we will work harder.");
  }

  // 9
  {
    const s = pres.addSlide();
    h1(s, "10,000 TL, and three realistic outputs");
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.4, y: 1.15, w: 4.3, h: 5.6, fill: { color: NAVY }, rectRadius: 0.08 });
    s.addText("BUDGET", { x: 0.6, y: 1.4, w: 3.9, h: 0.3, fontFace: "Calibri", fontSize: 14, bold: true, color: GOLD, margin: 0 });
    s.addText("10,000 TL", { x: 0.6, y: 1.85, w: 3.9, h: 0.7, fontFace: "Calibri", fontSize: 36, bold: true, color: "FFFFFF", margin: 0 });
    s.addText("of the 12,000 TL ceiling", { x: 0.6, y: 2.6, w: 3.9, h: 0.35, fontFace: "Calibri", fontSize: 14, color: "F4E8C8", margin: 0 });
    s.addText("3,800 TL  working drive\n3,800 TL  backup drive\n2,400 TL  power backup\n\nLaboratory computers still do the training.\n\nNo cloud service. No travel. No conference fee.", {
      x: 0.6, y: 3.15, w: 3.9, h: 3.2, fontFace: "Calibri", fontSize: 15, color: "FFFFFF", margin: 0,
    });
    const impacts = [
      ["Scientific", "One national meeting paper. Not five journal articles."],
      ["Practical", "A tested prototype and a written protocol. No patent claim."],
      ["Training", "Graduation-project extension, then a possible Turkish-language follow-up."],
    ];
    impacts.forEach((im, i) => {
      const y = 1.15 + i * 1.9;
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 5.0, y, w: 7.9, h: 1.75, fill: { color: "F4F8FB" }, rectRadius: 0.08 });
      s.addText(im[0], { x: 5.25, y: y + 0.2, w: 7.4, h: 0.4, fontFace: "Calibri", fontSize: 18, bold: true, color: NAVY, margin: 0 });
      s.addText(im[1], { x: 5.25, y: y + 0.75, w: 7.4, h: 0.7, fontFace: "Calibri", fontSize: 16, color: INK, margin: 0 });
    });
    footerBar(s, "Speaker: Fateh", "about 35 seconds");
    s.addNotes("Fateh speaks. The total is 10,000 TL, under the 12,000 TL ceiling. Two 512 GB drives cost 3,800 TL each: one working copy and one backup of the frozen split, from a 9 October 2026 listing of 3,799 TL. The 2,400 TL line is an 850 VA power backup for one laboratory computer, from an 11 October 2026 listing, so a power cut does not spoil a training run or the timing test. We still do not buy a graphics processor. Then name the three outputs and say we will not promise five papers.");
  }

  // 10
  {
    const s = pres.addSlide();
    h1(s, "Done so far, and what happens before 11 November");
    s.addText("Completed in Homework 1–5", {
      x: 0.45, y: 1.05, w: 6, h: 0.35, fontFace: "Calibri", fontSize: 16, bold: true, color: NAVY, margin: 0,
    });
    const done = [
      "Team, English text-only scope, priority area",
      "Gap, success thresholds, first literature review",
      "Objectives tree, requirements, hypothesis, SMART goal",
      "Architecture, use case, class, sequence, traceability",
    ];
    done.forEach((d, i) => {
      s.addText("▸   " + d, { x: 0.45, y: 1.55 + i * 0.7, w: 6.2, h: 0.55, fontFace: "Calibri", fontSize: 16, color: INK, margin: 0 });
    });
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 7.0, y: 1.15, w: 5.9, h: 4.55, fill: { color: "F7F1E6" }, rectRadius: 0.08 });
    s.addText("Not done yet — said plainly", { x: 7.25, y: 1.35, w: 5.4, h: 0.4, fontFace: "Calibri", fontSize: 16, bold: true, color: GOLD, margin: 0 });
    s.addText("No trained model.\nNo measured accuracy.\nEthics exemption not yet filed.\nOfficial Turkish form not yet entered.", {
      x: 7.25, y: 1.9, w: 5.4, h: 2.2, fontFace: "Calibri", fontSize: 16, color: INK, margin: 0,
    });
    s.addText("Next: advisor check, researcher registration, ethics request, Turkish form, same 10,000 TL budget.", {
      x: 7.25, y: 4.2, w: 5.4, h: 1.2, fontFace: "Calibri", fontSize: 15, color: NAVY, margin: 0,
    });
    s.addText("Call closes 11 November 2026, 17:30. The budget and the targets cannot be changed after that.", {
      x: 0.45, y: 5.85, w: 12.4, h: 0.7, fontFace: "Calibri", fontSize: 16, color: NAVY, margin: 0,
    });
    footerBar(s, "Speaker: both, Fateh closes", "about 45 seconds");
    s.addNotes("Fateh lists the finished homework. Najib adds one sentence: we have not trained a model, and we will not pretend that we have. Fateh closes with the date: 11 November, 17:30, and the budget stays 10,000 TL. Then stop and take questions. Both of you should be able to answer any slide.");
  }

  return pres.writeFile({ fileName: path.join(ROOT, pptxName) });
}

Packer.toBuffer(doc).then(async (buffer) => {
  const docxPath = path.join(ROOT, docxName);
  fs.writeFileSync(docxPath, buffer);
  await buildSlides();
  console.log(`Abstract words: ${abstractWords}`);
  console.log(`Wrote ${docxName} and ${pptxName}`);
  const soffice = "C:\\Program Files\\LibreOffice\\program\\soffice.exe";
  const profile = path.join(ROOT, "lo-profile");
  fs.mkdirSync(profile, { recursive: true });
  const profileUrl = "file:///" + profile.replace(/\\/g, "/").replace(/ /g, "%20");
  execFileSync(soffice, [
    `-env:UserInstallation=${profileUrl}`,
    "--headless", "--norestore", "--convert-to", "pdf", "--outdir", ROOT, docxPath,
  ], { stdio: "inherit", timeout: 180000 });
  console.log("Wrote PDF");
}).catch((err) => {
  console.error(err);
  process.exit(1);
});
