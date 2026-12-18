/**
 * CMP403 Final Project Presentation — 15 minutes
 * Builds on midterm; focuses on post-midterm work and task split.
 */
const fs = require("fs");
const path = require("path");
const { execFileSync } = require("child_process");
const PptxGenJS = require("pptxgenjs");

const ROOT = __dirname;
const NAVY = "0B3A5B";
const TEAL = "1F6F8B";
const GOLD = "A67C2D";
const INK = "222222";
const LIGHT = "F7FAFC";
const CREAM = "F7F1E6";

const CFG = {
  lead: "M. Najib Seraj Alddin",
  partner: "M. Fateh Koudsi",
  advisor: "Assist. Prof. Mhd Raja Abou Harb",
  title: "Robust Phishing Email Detection from Message Text",
  subtitle: "TF–IDF supervised classification under source, time, and generative-model shift",
  budget: "10,000 TL",
  T: "2018",
};

async function main() {
  const pres = new PptxGenJS();
  pres.defineLayout({ name: "WIDE", width: 13.333, height: 7.5 });
  pres.layout = "WIDE";

  const footer = (s, who, time) => {
    s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 7.05, w: 13.333, h: 0.45, fill: { color: NAVY } });
    s.addText(`CMP403 Final · Slot 24 · ${who} · ${time}`, {
      x: 0.4, y: 7.12, w: 12.5, h: 0.3, fontFace: "Calibri", fontSize: 13, color: "FFFFFF", margin: 0,
    });
  };
  const h1 = (s, t) => s.addText(t, {
    x: 0.45, y: 0.22, w: 12.4, h: 0.5, fontFace: "Calibri", fontSize: 26, bold: true, color: NAVY, margin: 0,
  });
  const card = (s, x, y, w, h, fill = LIGHT) => {
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, {
      x, y, w, h, fill: { color: fill }, rectRadius: 0.08, line: { color: "D0D7DE", pt: 1 },
    });
  };

  // ——— 1 Title ———
  {
    const s = pres.addSlide();
    s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 13.333, h: 7.5, fill: { color: LIGHT } });
    s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 0.18, h: 7.5, fill: { color: NAVY } });
    s.addText("CMP403 Computer Project 1 · Final Presentation", {
      x: 0.55, y: 0.85, w: 12, h: 0.35, fontFace: "Calibri", fontSize: 15, color: GOLD, margin: 0,
    });
    s.addText(CFG.title, {
      x: 0.55, y: 1.35, w: 12, h: 0.9, fontFace: "Calibri", fontSize: 28, bold: true, color: NAVY, margin: 0,
    });
    s.addText(CFG.subtitle, {
      x: 0.55, y: 2.35, w: 12, h: 0.55, fontFace: "Calibri", fontSize: 16, color: TEAL, margin: 0,
    });
    s.addTable([
      [
        { text: "Project lead", options: { fill: { color: NAVY }, color: "FFFFFF", bold: true } },
        { text: CFG.lead, options: { fill: { color: "FFFFFF" } } },
      ],
      [
        { text: "Partner", options: { fill: { color: NAVY }, color: "FFFFFF", bold: true } },
        { text: CFG.partner, options: { fill: { color: LIGHT } } },
      ],
      [
        { text: "Advisor", options: { fill: { color: NAVY }, color: "FFFFFF", bold: true } },
        { text: CFG.advisor, options: { fill: { color: "FFFFFF" } } },
      ],
      [
        { text: "Program", options: { fill: { color: NAVY }, color: "FFFFFF", bold: true } },
        { text: "TÜBİTAK 2209-A · 12 months · " + CFG.budget, options: { fill: { color: LIGHT } } },
      ],
    ], {
      x: 0.55, y: 3.3, w: 10.5, h: 2.2, colW: [2.5, 8], fontFace: "Calibri", fontSize: 15, color: INK,
      border: [{ pt: 0.5, color: "D0D7DE" }, { pt: 0.5, color: "D0D7DE" }, { pt: 0.5, color: "D0D7DE" }, { pt: 0.5, color: "D0D7DE" }],
      valign: "middle",
    });
    footer(s, "Najib opens", "~45 s");
    s.addNotes("Najib: Good morning. This is our final presentation for CMP403. We continue the phishing email text classifier we presented at the midterm. I am Najib, project lead. Fateh is my partner. Our advisor is Assist. Prof. Mhd Raja Abou Harb. Today we will re-introduce the project, show what we added after the midterm, and explain how we split the work.");
  }

  // ——— 2 Project introduction ———
  {
    const s = pres.addSlide();
    h1(s, "1. Project introduction — purpose, problem, features");
    card(s, 0.4, 0.95, 4.0, 5.5, NAVY);
    s.addText("PURPOSE", { x: 0.65, y: 1.2, w: 3.5, h: 0.3, fontFace: "Calibri", fontSize: 14, bold: true, color: GOLD, margin: 0 });
    s.addText("Classify an English email body as phishing or legitimate on a normal lab computer, and show which words drove the decision.", {
      x: 0.65, y: 1.65, w: 3.5, h: 2.2, fontFace: "Calibri", fontSize: 16, color: "FFFFFF", margin: 0,
    });
    s.addText("PROBLEM", { x: 0.65, y: 4.0, w: 3.5, h: 0.3, fontFace: "Calibri", fontSize: 14, bold: true, color: GOLD, margin: 0 });
    s.addText("Phishing is still common. High published scores often ignore time shift, AI rewriting, and source bias.", {
      x: 0.65, y: 4.4, w: 3.5, h: 1.7, fontFace: "Calibri", fontSize: 16, color: "FFFFFF", margin: 0,
    });
    const feats = [
      ["Text only", "Message body — no mailbox, no links opened"],
      ["Classical ML", "TF–IDF + word / word+char n-grams"],
      ["Robustness tests", "Time · AI rewrite · outside corpus"],
      ["Explainable UI", "Label + top contributing words"],
      ["Fixed rules", "Frozen split · test used once"],
    ];
    feats.forEach((f, i) => {
      const y = 0.95 + i * 1.05;
      card(s, 4.7, y, 8.1, 0.95);
      s.addText(f[0], { x: 4.95, y: y + 0.18, w: 2.6, h: 0.55, fontFace: "Calibri", fontSize: 16, bold: true, color: NAVY, margin: 0 });
      s.addText(f[1], { x: 7.6, y: y + 0.22, w: 4.9, h: 0.5, fontFace: "Calibri", fontSize: 15, color: INK, margin: 0 });
    });
    footer(s, "Najib", "~75 s");
    s.addNotes("Najib: Purpose in one sentence. Problem: phishing is still a text problem, and easy accuracy targets are not enough. Then the five features. Stress: we do not connect to Gmail or open attachments.");
  }

  // ——— 3 Midterm baseline ———
  {
    const s = pres.addSlide();
    h1(s, "What we had at the midterm");
    const left = [
      "Team, English text-only scope",
      "Literature review and gap",
      "Objectives, requirements, hypothesis",
      "Architecture / UML diagrams",
      "First 2209-A draft (English)",
      "Target then: ≥85% accuracy, ≤2 s",
    ];
    const right = [
      "No trained model yet",
      "One phishing + one ham source",
      "Accuracy as main success number",
      "Label-only prototype plan",
      "Small storage-only budget",
      "Course details still in the draft",
    ];
    card(s, 0.4, 1.0, 6.0, 5.4);
    s.addText("Completed by midterm", { x: 0.65, y: 1.2, w: 5.5, h: 0.4, fontFace: "Calibri", fontSize: 18, bold: true, color: NAVY, margin: 0 });
    left.forEach((t, i) => s.addText("▸  " + t, { x: 0.7, y: 1.8 + i * 0.65, w: 5.4, h: 0.5, fontFace: "Calibri", fontSize: 16, color: INK, margin: 0 }));
    card(s, 6.8, 1.0, 6.0, 5.4, CREAM);
    s.addText("Still missing / weak", { x: 7.05, y: 1.2, w: 5.5, h: 0.4, fontFace: "Calibri", fontSize: 18, bold: true, color: GOLD, margin: 0 });
    right.forEach((t, i) => s.addText("▸  " + t, { x: 7.1, y: 1.8 + i * 0.65, w: 5.4, h: 0.5, fontFace: "Calibri", fontSize: 16, color: INK, margin: 0 }));
    footer(s, "Najib", "~60 s");
    s.addNotes("Najib: Quick contrast. Midterm gave us the foundation. The advisor later said 85% was too easy because papers already report 98–99%. That pushed the redesign.");
  }

  // ——— 4 Beyond midterm — research redesign ———
  {
    const s = pres.addSlide();
    h1(s, "2. Beyond the midterm — research redesign");
    s.addText("Advisor confirmed supervision and asked for a harder, more honest research question.", {
      x: 0.5, y: 0.85, w: 12.3, h: 0.4, fontFace: "Calibri", fontSize: 16, color: TEAL, margin: 0,
    });
    const items = [
      ["OLD", "≥85% accuracy on one held-out split", "NEW", "How much does performance drop under shift?"],
      ["OLD", "One legitimate source (SpamAssassin)", "NEW", "Two legitimate sources + source check"],
      ["OLD", "Accuracy / F1 as main story", "NEW", "MCC, PR-AUC, recall at 1% false-alarm rate"],
      ["OLD", "McNemar vs next-best model", "NEW", "McNemar: original vs AI-rewritten pairs"],
      ["OLD", "Label only in the UI", "NEW", "Label + words that influenced the decision"],
    ];
    items.forEach((r, i) => {
      const y = 1.35 + i * 1.0;
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.4, y, w: 1.1, h: 0.85, fill: { color: "E8EEF2" }, rectRadius: 0.06 });
      s.addText(r[0], { x: 0.45, y: y + 0.25, w: 1.0, h: 0.35, fontFace: "Calibri", fontSize: 13, bold: true, color: "666666", align: "center", margin: 0 });
      s.addText(r[1], { x: 1.7, y: y + 0.22, w: 4.5, h: 0.45, fontFace: "Calibri", fontSize: 15, color: INK, margin: 0 });
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 6.5, y, w: 1.1, h: 0.85, fill: { color: NAVY }, rectRadius: 0.06 });
      s.addText(r[2], { x: 6.55, y: y + 0.25, w: 1.0, h: 0.35, fontFace: "Calibri", fontSize: 13, bold: true, color: GOLD, align: "center", margin: 0 });
      s.addText(r[3], { x: 7.8, y: y + 0.22, w: 5.0, h: 0.45, fontFace: "Calibri", fontSize: 15, color: INK, margin: 0 });
    });
    footer(s, "Najib", "~90 s");
    s.addNotes("Najib: This is the core of what is new. Walk old → new. Do not claim we already measured the drops. The plan and the written proposal are what we finished.");
  }

  // ——— 5 Beyond midterm — data & tests ———
  {
    const s = pres.addSlide();
    h1(s, "Beyond the midterm — data plan and robustness tests");
    const boxes = [
      ["Phishing", "Nazario corpus\nDate headers used\nCut-off T = " + CFG.T],
      ["Legitimate", "SpamAssassin\n+ Enron\n(two sources)"],
      ["Cleaning", "Remove source/date traces\nGroup near-duplicates\nSource-prediction check"],
      ["Outside set", "CEAS-08\nBoth classes\nNever used in training"],
    ];
    boxes.forEach((b, i) => {
      const x = 0.4 + i * 3.2;
      card(s, x, 1.0, 3.0, 2.8);
      s.addText(b[0], { x: x + 0.2, y: 1.2, w: 2.6, h: 0.4, fontFace: "Calibri", fontSize: 16, bold: true, color: NAVY, margin: 0 });
      s.addText(b[1], { x: x + 0.2, y: 1.75, w: 2.6, h: 1.8, fontFace: "Calibri", fontSize: 15, color: INK, margin: 0 });
    });
    card(s, 0.4, 4.1, 12.5, 2.4, CREAM);
    s.addText("Three robustness checks + H4", { x: 0.7, y: 4.3, w: 12, h: 0.35, fontFace: "Calibri", fontSize: 16, bold: true, color: GOLD, margin: 0 });
    s.addText("(1) Newer phishing after T   ·   (2) AI-rewritten phishing (paired McNemar)   ·   (3) CEAS-08 outside corpus\nH4: character n-grams reduce the performance drop compared with word-only TF–IDF.\nMethod fixes: latency on a non-test pool · UI must match offline model 100/100.", {
      x: 0.7, y: 4.8, w: 12, h: 1.4, fontFace: "Calibri", fontSize: 16, color: INK, margin: 0,
    });
    footer(s, "Fateh", "~90 s");
    s.addNotes("Fateh: Explain why two legitimate sources. CEAS-08 has both classes so the held-out test is fair. Latency is not measured on the final test set anymore.");
  }

  // ——— 6 Beyond midterm — deliverables ———
  {
    const s = pres.addSlide();
    h1(s, "Beyond the midterm — proposal, ethics, budget");
    const cols = [
      ["Turkish 2209-A form", "Full research proposal in Turkish.\nNo course codes, no student IDs,\nno homework dates — ready for TYBS."],
      ["Ethics & scope", "Public corpora only.\nIdentifiers replaced.\nEthics exemption planned\nbefore any training starts."],
      ["Budget " + CFG.budget, "Portable disk + domain +\nhosting + VPS + cloud storage +\nSSL + AI rewrite credits.\nTraining stays on lab PCs."],
    ];
    cols.forEach((c, i) => {
      const x = 0.4 + i * 4.25;
      card(s, x, 1.1, 4.05, 5.3, i === 2 ? NAVY : LIGHT);
      const titleColor = i === 2 ? GOLD : NAVY;
      const bodyColor = i === 2 ? "FFFFFF" : INK;
      s.addText(c[0], { x: x + 0.25, y: 1.4, w: 3.55, h: 0.9, fontFace: "Calibri", fontSize: 18, bold: true, color: titleColor, margin: 0 });
      s.addText(c[1], { x: x + 0.25, y: 2.5, w: 3.55, h: 3.5, fontFace: "Calibri", fontSize: 16, color: bodyColor, margin: 0 });
    });
    footer(s, "Fateh", "~75 s");
    s.addNotes("Fateh: The written Turkish proposal is a major post-midterm deliverable. Budget supports demo hosting and rewrite tests, not a GPU. If a service cannot invoice us, that line becomes zero.");
  }

  // ——— 7 Architecture ———
  {
    const s = pres.addSlide();
    h1(s, "Updated pipeline — prediction and robustness");
    const steps = [
      ["1", "Paste text", "Validate length"],
      ["2", "Clean", "Strip source/date traces"],
      ["3", "TF–IDF", "Saved vectorizer"],
      ["4", "Classify", "Word ± char model"],
      ["5", "Explain", "Top words + label"],
    ];
    steps.forEach((st, i) => {
      const x = 0.35 + i * 2.55;
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y: 1.2, w: 2.35, h: 2.2, fill: { color: i === 4 ? CREAM : LIGHT }, rectRadius: 0.08, line: { color: NAVY, pt: 1.5 } });
      s.addText(st[0], { x, y: 1.4, w: 2.35, h: 0.4, fontFace: "Calibri", fontSize: 20, bold: true, color: GOLD, align: "center", margin: 0 });
      s.addText(st[1], { x: x + 0.1, y: 1.95, w: 2.15, h: 0.45, fontFace: "Calibri", fontSize: 16, bold: true, color: NAVY, align: "center", margin: 0 });
      s.addText(st[2], { x: x + 0.1, y: 2.5, w: 2.15, h: 0.55, fontFace: "Calibri", fontSize: 14, color: INK, align: "center", margin: 0 });
      if (i < 4) {
        s.addText("→", { x: x + 2.2, y: 1.95, w: 0.4, h: 0.4, fontFace: "Calibri", fontSize: 22, bold: true, color: TEAL, margin: 0 });
      }
    });
    card(s, 0.4, 3.8, 12.5, 2.7);
    s.addText("Offline side (after midterm)", { x: 0.7, y: 4.05, w: 12, h: 0.35, fontFace: "Calibri", fontSize: 16, bold: true, color: NAVY, margin: 0 });
    s.addText("Multi-source training  →  grouped split  →  lock model on validation  →  time / rewrite / CEAS-08 tests\nLatency pool is separate from the final test set. Near-duplicates never cross the split.", {
      x: 0.7, y: 4.55, w: 12, h: 1.5, fontFace: "Calibri", fontSize: 16, color: INK, margin: 0,
    });
    footer(s, "Fateh", "~60 s");
    s.addNotes("Fateh: Point to step 5 — explainability was missing at midterm. Then the offline robustness chain.");
  }

  // ——— 8 Course topics applied ———
  {
    const s = pres.addSlide();
    h1(s, "How later course topics entered the project");
    const rows = [
      ["Proposal / funding", "Full 2209-A Turkish form, TYBS-ready sections, realistic budget"],
      ["Requirements & UML", "Updated FR/NFR tables, use-case with explanation, class cards"],
      ["Evaluation design", "MCC, PR-AUC, low false-alarm recall, paired McNemar"],
      ["Risk & ethics", "Per-WP Plan B, ethics exemption before training, no new personal mail"],
      ["Project management", "4 work packages, Gantt, contribution weights = 100%"],
      ["Explainability", "UI must show influential words, not only a label"],
    ];
    rows.forEach((r, i) => {
      const y = 0.95 + i * 0.9;
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.4, y, w: 3.3, h: 0.75, fill: { color: NAVY }, rectRadius: 0.06 });
      s.addText(r[0], { x: 0.55, y: y + 0.2, w: 3.0, h: 0.4, fontFace: "Calibri", fontSize: 14, bold: true, color: "FFFFFF", margin: 0 });
      s.addText(r[1], { x: 3.95, y: y + 0.18, w: 8.8, h: 0.45, fontFace: "Calibri", fontSize: 15, color: INK, margin: 0 });
    });
    footer(s, "Najib", "~60 s");
    s.addNotes("Najib: Connect course weeks to concrete project changes. Keep it short — one line each.");
  }

  // ——— 9 Work split ———
  {
    const s = pres.addSlide();
    h1(s, "3. How we split the work");
    card(s, 0.35, 0.95, 6.15, 5.5);
    s.addText("Najib — project lead", { x: 0.6, y: 1.15, w: 5.7, h: 0.4, fontFace: "Calibri", fontSize: 18, bold: true, color: NAVY, margin: 0 });
    [
      "Research question, H0/H1 → H1–H4",
      "Literature table and gap statement",
      "Model work package (WP2) ownership",
      "Scientific sections of the Turkish draft",
      "Midterm + final science slides",
      "Coordination with the advisor",
    ].forEach((t, i) => s.addText("▸  " + t, { x: 0.65, y: 1.75 + i * 0.7, w: 5.6, h: 0.55, fontFace: "Calibri", fontSize: 15, color: INK, margin: 0 }));

    card(s, 6.8, 0.95, 6.15, 5.5, CREAM);
    s.addText("Fateh — partner", { x: 7.05, y: 1.15, w: 5.7, h: 0.4, fontFace: "Calibri", fontSize: 18, bold: true, color: GOLD, margin: 0 });
    [
      "Data plan, cleaning, CEAS-08 choice",
      "Architecture / use-case / class diagrams",
      "UI + explainability requirements (WP3)",
      "Gantt, risks, facilities tables",
      "Budget lines and price checks",
      "Schedule / management slides",
    ].forEach((t, i) => s.addText("▸  " + t, { x: 7.1, y: 1.75 + i * 0.7, w: 5.6, h: 0.55, fontFace: "Calibri", fontSize: 15, color: INK, margin: 0 }));
    footer(s, "both", "~70 s");
    s.addNotes("Najib lists his column. Fateh lists his. Then Fateh adds: we review every section together before upload, and WP4 robustness is shared.");
  }

  // ——— 10 Coordination ———
  {
    const s = pres.addSlide();
    h1(s, "Coordination — how the parts become one project");
    const steps = [
      ["1", "Shared scope lock", "English body only; no mailbox integration"],
      ["2", "Same numbers everywhere", "Targets repeated in method, WPs, budget, slides"],
      ["3", "Advisor feedback loop", "Email review → redesign → Turkish draft"],
      ["4", "Joint checklist", "References, figures, TYBS budget match"],
      ["5", "Both own the whole story", "Either member can answer any slide"],
    ];
    steps.forEach((st, i) => {
      const y = 1.0 + i * 1.05;
      s.addShape(pres.shapes.OVAL, { x: 0.55, y: y + 0.05, w: 0.7, h: 0.7, fill: { color: NAVY } });
      s.addText(st[0], { x: 0.55, y: y + 0.2, w: 0.7, h: 0.4, fontFace: "Calibri", fontSize: 18, bold: true, color: "FFFFFF", align: "center", margin: 0 });
      s.addText(st[1], { x: 1.55, y: y + 0.05, w: 4.2, h: 0.7, fontFace: "Calibri", fontSize: 18, bold: true, color: NAVY, margin: 0 });
      s.addText(st[2], { x: 5.9, y: y + 0.15, w: 6.8, h: 0.55, fontFace: "Calibri", fontSize: 16, color: INK, margin: 0 });
    });
    footer(s, "Fateh", "~55 s");
    s.addNotes("Fateh: Keep this practical. The important point is we do not work in silos — every number is checked in both the proposal and the slides.");
  }

  // ——— 11 Status ———
  {
    const s = pres.addSlide();
    h1(s, "Current status — honest and clear");
    card(s, 0.4, 1.0, 6.1, 5.4);
    s.addText("Done", { x: 0.65, y: 1.25, w: 5.6, h: 0.4, fontFace: "Calibri", fontSize: 20, bold: true, color: NAVY, margin: 0 });
    [
      "Midterm proposal + presentation",
      "Advisor acceptance as supervisor",
      "Full redesign after review",
      "Turkish 2209-A proposal draft",
      "Updated diagrams and WP plan",
      "Budget and ethics path defined",
    ].forEach((t, i) => s.addText("▸  " + t, { x: 0.7, y: 1.9 + i * 0.65, w: 5.5, h: 0.5, fontFace: "Calibri", fontSize: 16, color: INK, margin: 0 }));

    card(s, 6.8, 1.0, 6.1, 5.4, CREAM);
    s.addText("Not done yet", { x: 7.05, y: 1.25, w: 5.6, h: 0.4, fontFace: "Calibri", fontSize: 20, bold: true, color: GOLD, margin: 0 });
    [
      "No trained model / no measured MCC",
      "Ethics filing still to submit",
      "Nazario date counts to verify for T",
      "Service invoicing to confirm",
      "TYBS entry of the final numbers",
      "Implementation of the explainable UI",
    ].forEach((t, i) => s.addText("▸  " + t, { x: 7.1, y: 1.9 + i * 0.65, w: 5.5, h: 0.5, fontFace: "Calibri", fontSize: 16, color: INK, margin: 0 }));
    footer(s, "both · Najib closes honesty", "~60 s");
    s.addNotes("Fateh: list Done. Najib: list Not done — we will not invent an accuracy number. Then thank the advisor and open questions.");
  }

  // ——— 12 Close ———
  {
    const s = pres.addSlide();
    s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 13.333, h: 7.5, fill: { color: NAVY } });
    s.addText("Thank you", {
      x: 0.6, y: 2.2, w: 12, h: 0.8, fontFace: "Calibri", fontSize: 42, bold: true, color: "FFFFFF", margin: 0,
    });
    s.addText("Questions are welcome — either of us can answer any part.", {
      x: 0.6, y: 3.2, w: 12, h: 0.5, fontFace: "Calibri", fontSize: 20, color: "F4E8C8", margin: 0,
    });
    s.addText(CFG.lead + "  ·  " + CFG.partner + "\nAdvisor: " + CFG.advisor, {
      x: 0.6, y: 4.2, w: 12, h: 1.0, fontFace: "Calibri", fontSize: 16, color: "FFFFFF", margin: 0,
    });
    footer(s, "both", "~20 s");
    s.addNotes("Both stand. Fateh says thank you. Najib invites questions.");
  }

  const outPptx = path.join(ROOT, "24_PhishingEmailNLP_Final_Slides.pptx");
  await pres.writeFile({ fileName: outPptx });
  console.log("Wrote", outPptx);

  const soffice = "C:\\Program Files\\LibreOffice\\program\\soffice.exe";
  const profile = path.join(ROOT, "lo-final");
  fs.mkdirSync(profile, { recursive: true });
  const profileUrl = "file:///" + profile.replace(/\\/g, "/").replace(/ /g, "%20");
  execFileSync(soffice, [
    `-env:UserInstallation=${profileUrl}`,
    "--headless", "--norestore", "--convert-to", "pdf", "--outdir", ROOT, outPptx,
  ], { stdio: "inherit", timeout: 180000 });
  console.log("PDF written");
}

main().catch((e) => {
  console.error(e);
  process.exit(1);
});
