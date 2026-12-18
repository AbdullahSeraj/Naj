/**
 * TÜBİTAK 2209-A Turkish proposal + updated slides
 * Revised per academic advisor feedback (Nov 2026)
 */
const fs = require("fs");
const path = require("path");
const { execFileSync } = require("child_process");
const { Resvg } = require("@resvg/resvg-js");
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  Header, Footer, AlignmentType, BorderStyle, WidthType,
  PageNumber, ImageRun, VerticalAlign, PageBreak,
  convertMillimetersToTwip,
} = require("docx");
const PptxGenJS = require("pptxgenjs");

const ROOT = __dirname;
const NAVY = "0B3A5B";
const TEAL = "1F6F8B";
const GOLD = "A67C2D";
const INK = "222222";
const RULE = "D0D7DE";
const PAGE_W = convertMillimetersToTwip(210);
const MARGIN = convertMillimetersToTwip(16);
const CONTENT_W = PAGE_W - 2 * MARGIN;

const CFG = {
  T: "2018",
  budget: "10.000",
  ssd: "3.800",
  domain: "500",
  hosting: "700",
  vps: "2.000",
  cloudStorage: "600",
  ssl: "500",
  aiService: "1.900",
  serviceTotal: "6.200",
  cap: "12.000",
  months: "12",
  lead: "M. Najib Seraj Alddin",
  partner: "M. Fateh Koudsi",
  advisor: "Dr. Öğr. Üyesi Mhd Raja Abou Harb",
  titleTr:
    "Oltalama E-postalarında Kaynak, Zaman ve Üretken Model Kaymasına Karşı TF–IDF Tabanlı Denetimli Sınıflandırmanın Sağlamlığı",
  titleEn:
    "Robustness of TF–IDF Supervised Classification under Source, Temporal and Generative-Model Shift in Phishing Emails",
};

function svgToPng(name, svg) {
  const png = new Resvg(svg, {
    fitTo: { mode: "width", value: 1600 },
    font: { loadSystemFonts: true, defaultFontFamily: "Arial" },
  }).render().asPng();
  const file = path.join(ROOT, name);
  fs.writeFileSync(file, png);
  return file;
}

function architectureSvg() {
  const box = (x, y, w, h, t1, t2, fill) => `
    <rect x="${x}" y="${y}" width="${w}" height="${h}" rx="10" fill="${fill}" stroke="#0B3A5B" stroke-width="2"/>
    <text x="${x + w / 2}" y="${y + h / 2 - 6}" text-anchor="middle" font-family="Arial" font-size="15" font-weight="700" fill="#0B3A5B">${t1}</text>
    <text x="${x + w / 2}" y="${y + h / 2 + 14}" text-anchor="middle" font-family="Arial" font-size="13" fill="#333">${t2}</text>`;
  const arrow = (x1, y1, x2, y2) =>
    `<line x1="${x1}" y1="${y1}" x2="${x2}" y2="${y2}" stroke="#0B3A5B" stroke-width="2" marker-end="url(#m)"/>`;
  return `<?xml version="1.0" encoding="UTF-8"?>
<svg xmlns="http://www.w3.org/2000/svg" width="1200" height="620" viewBox="0 0 1200 620">
  <defs><marker id="m" markerWidth="8" markerHeight="8" refX="6" refY="3" orient="auto"><path d="M0,0 L6,3 L0,6 Z" fill="#0B3A5B"/></marker></defs>
  <text x="600" y="28" text-anchor="middle" font-family="Arial" font-size="18" font-weight="700" fill="#0B3A5B">Çevrimiçi karar yolu</text>
  ${box(30, 50, 140, 70, "Kullanıcı", "metin yapıştırır", "#F4E8C8")}
  ${box(200, 50, 150, 70, "Arayüz", "giriş denetimi", "#E7F2F6")}
  ${box(380, 50, 160, 70, "Temizleme", "kaynak/tarih sil", "#E7F2F6")}
  ${box(570, 50, 160, 70, "TF–IDF", "kayıtlı ağırlıklar", "#E7F2F6")}
  ${box(760, 50, 160, 70, "Sınıflandırıcı", "kelime ± karakter", "#E7F2F6")}
  ${box(950, 40, 220, 90, "Sonuç + açıklama", "etiket + etkili sözcükler", "#F4E8C8")}
  ${arrow(170, 85, 200, 85)}${arrow(350, 85, 380, 85)}${arrow(540, 85, 570, 85)}
  ${arrow(730, 85, 760, 85)}${arrow(920, 85, 950, 85)}
  <text x="600" y="190" text-anchor="middle" font-family="Arial" font-size="18" font-weight="700" fill="#0B3A5B">Çevrimdışı eğitim ve sağlamlık değerlendirmesi</text>
  ${box(40, 220, 200, 80, "Nazario oltalama", "tarihli iletiler", "#FFFFFF")}
  ${box(260, 220, 200, 80, "İki meşru kaynak", "SpamAssassin + Enron", "#FFFFFF")}
  ${box(480, 220, 200, 80, "Yakın-kopya grupları", "bölünmede sızıntı yok", "#FFFFFF")}
  ${box(700, 220, 200, 80, "Model kilitleme", "doğrulama kümesi", "#FFFFFF")}
  ${box(920, 220, 240, 80, "Kayıtlı model", "vektörleştirici + clf", "#FFFFFF")}
  ${arrow(140, 300, 140, 340)}${arrow(360, 300, 360, 340)}${arrow(580, 300, 580, 340)}
  ${box(40, 350, 280, 90, "Zaman testi", "T=" + CFG.T + " sonrası oltalama", "#E7F2F6")}
  ${box(350, 350, 280, 90, "Üretken yeniden yazım", "eşleştirilmiş örnekler", "#E7F2F6")}
  ${box(660, 350, 280, 90, "Dış derleme (CEAS-08)", "her iki sınıf, eğitim dışı", "#E7F2F6")}
  ${box(970, 350, 190, 90, "Gecikme havuzu", "test kümesi değil", "#F4E8C8")}
  <text x="40" y="490" font-family="Arial" font-size="14" fill="#333">Not: Nihai test kümesine dokunulmadan önce gecikme, doğrulama/gecikme havuzunda ölçülür. Arayüz, çevrimdışı model ile 100/100 uyum göstermelidir.</text>
  <text x="40" y="520" font-family="Arial" font-size="14" fill="#333">McNemar: özgün oltalama ↔ üretken modelle yeniden yazılmış aynı ileti (eşleştirilmiş).</text>
  <text x="40" y="560" font-family="Arial" font-size="14" fill="#8C5A12">Altın kutular kullanıcıya gösterilen karar ve açıklamadır. Kahverengi yol eğitimdir.</text>
</svg>`;
}

function ganttSvg() {
  const left = 160;
  const top = 50;
  const colW = 70;
  const rowH = 48;
  const rows = [
    ["İP1 Veri ve denetim", 1, 3, "#1F6F8B"],
    ["İP2 Modeller", 2, 7, "#0B3A5B"],
    ["İP3 Arayüz+açıklama", 6, 9, "#1F6F8B"],
    ["İP4 Sağlamlık", 9, 12, "#0B3A5B"],
  ];
  let grid = "";
  for (let m = 1; m <= 12; m++) {
    const x = left + (m - 1) * colW;
    grid += `<line x1="${x}" y1="${top}" x2="${x}" y2="${top + rows.length * rowH}" stroke="#E5E7EB"/>`;
    grid += `<text x="${x + colW / 2}" y="${top - 12}" text-anchor="middle" font-family="Arial" font-size="13" fill="#555">${m}</text>`;
  }
  rows.forEach((r, i) => {
    const y = top + i * rowH + 10;
    grid += `<text x="8" y="${y + 22}" font-family="Arial" font-size="14" fill="#0B3A5B">${r[0]}</text>`;
    const x = left + (r[1] - 1) * colW + 4;
    const w = (r[2] - r[1] + 1) * colW - 8;
    grid += `<rect x="${x}" y="${y}" width="${w}" height="28" rx="6" fill="${r[3]}"/>`;
  });
  const marks = [[3, "M1"], [5, "M2"], [7, "M3"], [9, "M4"], [12, "M5"]];
  marks.forEach((m) => {
    const x = left + m[0] * colW - 4;
    grid += `<polygon points="${x},${top + rows.length * rowH + 16} ${x + 8},${top + rows.length * rowH + 28} ${x},${top + rows.length * rowH + 40} ${x - 8},${top + rows.length * rowH + 28}" fill="#A67C2D"/>`;
    grid += `<text x="${x}" y="${top + rows.length * rowH + 58}" text-anchor="middle" font-family="Arial" font-size="12" fill="#8C5A12">${m[1]}</text>`;
  });
  return `<?xml version="1.0" encoding="UTF-8"?>
<svg xmlns="http://www.w3.org/2000/svg" width="1140" height="410" viewBox="0 0 1140 410">
  <text x="${left + 6 * colW}" y="28" text-anchor="middle" font-family="Arial" font-size="16" font-weight="700" fill="#0B3A5B">Proje ayı</text>
  ${grid}
  <text x="16" y="360" font-family="Arial" font-size="14" fill="#333">M1 veri donduruldu · M2 doğrulama kontrolü · M3 model kilitlendi · M4 gecikme+açıklama · M5 sağlamlık testi</text>
  <text x="16" y="384" font-family="Arial" font-size="14" fill="#333">Kritik zincir: M1 → M3 → M4 → M5</text>
</svg>`;
}

function usecaseSvg() {
  const cases = [
    [100, "E-posta metni gir", "Gövde yapıştır"],
    [190, "Sınıflandır", "Kayıtlı boru hattı"],
    [280, "Kararı gör", "Oltalama / meşru"],
    [370, "Etkili sözcükleri gör", "En yüksek katkı"],
    [460, "Doğrulama hatası", "Boş / aşırı uzun"],
  ];
  const ellipses = cases.map(([y, t1, t2]) => `
    <ellipse cx="700" cy="${y}" rx="220" ry="36" fill="#E7F2F6" stroke="#0B3A5B" stroke-width="2"/>
    <text x="700" y="${y - 4}" text-anchor="middle" font-family="Arial" font-size="15" font-weight="700" fill="#0B3A5B">${t1}</text>
    <text x="700" y="${y + 16}" text-anchor="middle" font-family="Arial" font-size="12" fill="#333">${t2}</text>
    <line x1="210" y1="280" x2="480" y2="${y}" stroke="#0B3A5B" stroke-width="1.6"/>`).join("");
  return `<?xml version="1.0" encoding="UTF-8"?>
<svg xmlns="http://www.w3.org/2000/svg" width="1100" height="540" viewBox="0 0 1100 540">
  <rect x="300" y="30" width="760" height="490" rx="12" fill="#FAFBFC" stroke="#D0D7DE"/>
  <text x="680" y="58" text-anchor="middle" font-family="Arial" font-size="16" font-weight="700" fill="#0B3A5B">Oltalama metin sınıflandırıcısı</text>
  <circle cx="150" cy="250" r="34" fill="#F4E8C8" stroke="#0B3A5B" stroke-width="2"/>
  <text x="150" y="246" text-anchor="middle" font-family="Arial" font-size="14" font-weight="700" fill="#0B3A5B">Kullanıcı</text>
  <line x1="150" y1="284" x2="150" y2="330" stroke="#0B3A5B" stroke-width="2"/>
  <line x1="128" y1="330" x2="172" y2="330" stroke="#0B3A5B" stroke-width="2"/>
  ${ellipses}
</svg>`;
}

function classSvg() {
  const card = (x, y, title, lines) => {
    const body = lines.map((ln, i) => `<text x="${x + 12}" y="${y + 48 + i * 18}" font-family="Arial" font-size="13" fill="#333">${ln}</text>`).join("");
    return `<rect x="${x}" y="${y}" width="250" height="${36 + lines.length * 18 + 16}" rx="8" fill="#FFFFFF" stroke="#0B3A5B" stroke-width="1.5"/>
      <rect x="${x}" y="${y}" width="250" height="28" rx="8" fill="#0B3A5B"/>
      <rect x="${x}" y="${y + 16}" width="250" height="12" fill="#0B3A5B"/>
      <text x="${x + 125}" y="${y + 19}" text-anchor="middle" font-family="Arial" font-size="13" font-weight="700" fill="#FFFFFF">${title}</text>${body}`;
  };
  return `<?xml version="1.0" encoding="UTF-8"?>
<svg xmlns="http://www.w3.org/2000/svg" width="1100" height="450" viewBox="0 0 1100 450">
  ${card(20, 30, "DetectionUI", ["+ metin girişi", "+ etiket göster", "+ etkili sözcükler"])}
  ${card(290, 30, "EmailInput", ["+ ham metin", "+ validate()", "+ sözcük sayısı"])}
  ${card(560, 30, "TextPreprocessor", ["+ temizle()", "+ kaynak/tarih sil", "+ yer tutucular"])}
  ${card(20, 230, "FeatureVectorizer", ["+ yalnızca eğitimde fit", "+ kelime ± karakter", "+ kayıtlı dosya"])}
  ${card(290, 230, "PhishingClassifier", ["+ eğit", "+ predict", "+ katkı sırası"])}
  ${card(560, 230, "PredictionResult", ["+ etiket", "+ üst-k sözcükler"])}
  ${card(830, 120, "TrainingPipeline", ["+ çok kaynaklı veri", "+ gruplu bölme", "+ yeniden yazım seti"])}
</svg>`;
}

const fig1 = svgToPng("fig1-architecture.png", architectureSvg());
const fig2 = svgToPng("fig2-gantt.png", ganttSvg());
const fig3 = svgToPng("fig3-usecase.png", usecaseSvg());
const fig4 = svgToPng("fig4-class.png", classSvg());

const ABSTRACT = `Oltalama e-postaları parola ve kişisel veri hırsızlığında yaygın bir kanaldır. 2025 yılında kamuya açık izleme yaklaşık 3,8 milyon oltalama saldırısı saymış; 2026 tarihli bir ihlal raporu ihlallerin yüzde 16’sında oltalamayı işaret etmiştir. Literatürde TF–IDF ve klasik denetimli modellerle yüzde 98–99 civarı skorlar bildirilmiştir. Bu düzeyde bir iç-dağılım doğruluğu tek başına araştırma riski taşımaz. Asıl açık, modelin yeni dönem oltalama metinlerinde, üretken bir dil modeliyle yeniden yazılmış oltalama metinlerinde ve eğitimde hiç kullanılmamış ayrı bir e-posta derlemesinde ne kadar düştüğünün ölçülmemiş olmasıdır. Bu proje, İngilizce ileti gövdesine dayalı TF–IDF özellikleriyle klasik bir denetimli sınıflandırıcının kaynak, zaman ve üretken-model kayması altındaki sağlamlığını inceler. Oltalama için Nazario derlemesi, meşru sınıf için SpamAssassin ile Enron olmak üzere iki ayrı kaynak kullanılır; kaynak ve tarih izleri temizlikte kaldırılır; yakın kopyalar aynı bölünme grubunda tutulur. Kesim yılı T=${CFG.T} sonrası iletiler zaman testine ayrılır. Üretken yeniden yazım eşleştirilmiş örneklerle McNemar sınamasına girer. Dış sağlamlık kümesi, her iki sınıfı içeren CEAS-08 derlemesidir. Kelime tabanlı TF–IDF ile kelime+karakter n-gramı karşılaştırılır; dördüncü hipotez karakter n-gramlarının düşüşü azaltacağını söyler. Başarı ölçütleri Matthews korelasyon katsayısı, kesinlik–anımsama eğrisi altı alan ve yüzde 1 yanlış alarm oranında anımsamadır. Arayüz yalnızca etiketi değil, kararı en çok etkileyen sözcükleri de gösterir. Proje 12 ay sürer ve dört iş paketinden oluşur; ekip iki lisans öğrencisi ile bir akademik danışmandan ibarettir. Eğitim laboratuvar bilgisayarında kalır; açıklanabilir arayüzün uzaktan gösterimi, dondurulmuş verinin yedeklenmesi ve üretken yeniden yazım için alan adı, barındırma, bulut sanal sunucu, nesne depolama, SSL ve API aboneliği talep edilir. Toplam bütçe ${CFG.budget} TL’dir. Beklenen çıktılar çalışan bir arayüz, yazılı sağlamlık protokolü ve bir bildiri taslağıdır.`;

const abstractWords = ABSTRACT.trim().split(/\s+/).length;

const thin = { style: BorderStyle.SINGLE, size: 4, color: RULE };
const borders = { top: thin, bottom: thin, left: thin, right: thin };
const collected = [];

function runs(text, size, color, extra = {}) {
  const parts = String(text).split(/(\*\*[^*]+\*\*)/g).filter((p) => p !== "");
  return parts.map((p) => {
    if (p.startsWith("**") && p.endsWith("**")) {
      return new TextRun({ text: p.slice(2, -2), bold: true, font: "Times New Roman", size, color, ...extra });
    }
    return new TextRun({ text: p, font: "Times New Roman", size, color, ...extra });
  });
}

function para(text, opts = {}) {
  collected.push(String(text));
  return new Paragraph({
    alignment: opts.align || AlignmentType.JUSTIFIED,
    spacing: { after: opts.after ?? 120, before: opts.before ?? 0, line: 276 },
    children: runs(text, opts.size || 24, opts.color || INK),
  });
}

function bullet(text) {
  collected.push(String(text));
  return new Paragraph({
    alignment: AlignmentType.JUSTIFIED,
    spacing: { after: 80, line: 276 },
    indent: { left: 360 },
    children: [
      new TextRun({ text: "• ", font: "Times New Roman", size: 24, color: TEAL }),
      ...runs(text, 24, INK),
    ],
  });
}

function heading(text, level) {
  const sizes = { 1: 28, 2: 26 };
  return new Paragraph({
    spacing: { before: level === 1 ? 240 : 180, after: 120 },
    border: level === 1 ? { bottom: { style: BorderStyle.SINGLE, size: 12, color: NAVY, space: 4 } } : undefined,
    children: [new TextRun({ text, bold: true, font: "Times New Roman", size: sizes[level] || 26, color: NAVY })],
  });
}

function caption(text) {
  return new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { after: 160, before: 40 },
    children: [new TextRun({ text, italics: true, font: "Times New Roman", size: 20, color: "555555" })],
  });
}

function cell(text, width, opts = {}) {
  collected.push(String(text));
  const fill = opts.fill || (opts.header ? NAVY : "FFFFFF");
  const color = opts.header ? "FFFFFF" : INK;
  return new TableCell({
    width: { size: width, type: WidthType.DXA },
    borders,
    shading: { fill },
    verticalAlign: VerticalAlign.CENTER,
    children: [new Paragraph({
      spacing: { after: 40, before: 40 },
      children: runs(String(text), opts.size || 17, color, opts.header ? { bold: true } : { bold: !!opts.bold }),
    })],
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

function widths(parts) {
  const sum = parts.reduce((a, b) => a + b, 0);
  const scaled = parts.map((p) => Math.round(CONTENT_W * p / sum));
  scaled[scaled.length - 1] += CONTENT_W - scaled.reduce((a, b) => a + b, 0);
  return scaled;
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
  const buf = fs.readFileSync(file);
  const w = buf.readUInt32BE(16);
  const h = buf.readUInt32BE(20);
  return { width: maxW, height: Math.round(maxW * h / w) };
}

const s1 = image(fig1, scale(fig1, 620).width, scale(fig1, 620).height, "Mimari");
const s2 = image(fig2, scale(fig2, 620).width, scale(fig2, 620).height, "Gantt");
const s3 = image(fig3, scale(fig3, 520).width, scale(fig3, 520).height, "Use case");
const s4 = image(fig4, scale(fig4, 560).width, scale(fig4, 560).height, "Sınıf diyagramı");

const children = [];
function add(...nodes) {
  for (const n of nodes) {
    if (Array.isArray(n)) children.push(...n);
    else if (n) children.push(n);
  }
}

// —— COVER (no course code, no student IDs, no homework dates) ——
add(new Paragraph({
  alignment: AlignmentType.CENTER,
  spacing: { after: 80 },
  children: [new TextRun({ text: "TÜBİTAK 2209-A", bold: true, font: "Times New Roman", size: 32, color: NAVY })],
}));
add(new Paragraph({
  alignment: AlignmentType.CENTER,
  spacing: { after: 200 },
  children: [new TextRun({ text: "Üniversite Öğrencileri Araştırma Projeleri Destekleme Programı", font: "Times New Roman", size: 22, color: TEAL })],
}));
add(new Paragraph({
  alignment: AlignmentType.CENTER,
  spacing: { after: 80 },
  children: [new TextRun({ text: "Araştırma Önerisi", bold: true, font: "Times New Roman", size: 28, color: NAVY })],
}));
add(para(`**Proje başlığı:** ${CFG.titleTr}`, { align: AlignmentType.LEFT, after: 80 }));
add(para(`**English title:** ${CFG.titleEn}`, { align: AlignmentType.LEFT, after: 80 }));
add(para("**Program:** 2209-A", { align: AlignmentType.LEFT, after: 40 }));
add(para(`**Süre:** ${CFG.months} ay    **Talep edilen bütçe:** ${CFG.budget} TL    **Program tavanı:** ${CFG.cap} TL`, { align: AlignmentType.LEFT, after: 120 }));
add(makeTable(
  ["Rol", "Ad Soyad"],
  [
    ["Proje yürütücüsü", CFG.lead],
    ["Proje ortağı", CFG.partner],
    ["Akademik danışman", CFG.advisor],
  ],
  widths([1.2, 3.5]),
));
add(para("**Araştırmanın yürütüleceği kurum:** Biruni Üniversitesi, Mühendislik ve Doğa Bilimleri Fakültesi, Bilgisayar Mühendisliği Bölümü, İstanbul, Türkiye.", { align: AlignmentType.LEFT, after: 80 }));
add(para("Bu metin TYBS ekine doğrudan yüklenecek araştırma önerisidir. Marka veya ticari ürün adı içermez.", { align: AlignmentType.LEFT, after: 160 }));

add(heading("Özet ve Anahtar Kelimeler", 1));
add(para(ABSTRACT));
add(para(`(Sözcük sayısı: ${abstractWords})`, { align: AlignmentType.LEFT, size: 20, after: 80 }));
add(para("**Anahtar kelimeler:** oltalama e-postası tespiti, sağlamlık, TF–IDF, üretken model kayması, metin sınıflandırma", { align: AlignmentType.LEFT }));

add(heading("1.1 Konunun Önemi, Özgün Değer ve Araştırma Sorusu / Hipotez", 1));
add(para("Oltalama, kişiyi parola veya ödeme bilgisi vermeye ikna eden bir sosyal mühendislik saldırısıdır. Anti-Phishing Working Group 2025 yılında yaklaşık 3,8 milyon oltalama saldırısı saymıştır [1]. 2026’nın ikinci çeyreğinde gözlenen saldırılar bir önceki çeyreğe göre yüzde 10,1 artmıştır [2]. Verizon 2026 Veri İhlali İncelemeleri Raporu’nda insan unsuru ihlallerin yüzde 62’sinde yer almış; oltalama ihlallerin yüzde 16’sında görülmüştür [3]."));
add(para("**Literatür.** Doğal dil işleme ile oltalama tespiti üzerine sistematik incelemeler, özellik çıkarımının merkezi olduğunu ve TF–IDF ile kelime gömme yöntemlerinin yaygın kullanıldığını göstermektedir [4], [5]. Spam ve oltalama karışımı derlemelerde klasik öğrenme yöntemleri yüksek skorlar bildirmiştir [6]. Derin öğrenme incelemeleri ise veri kümelerinin zayıf betimlendiğini ve uyarlanabilirliğin açık kaldığını vurgulamaktadır [7], [8]. Alhogail ve Alsabih gövde metni üzerinde çizge evrişim ağı ile yüzde 98,2 doğruluk bildirmiştir [9]. Al Tawil ve arkadaşları TF–IDF tabanlı çok katmanlı bir modelde 0,98; dönüştürücü modelde 0,99 skorları raporlamıştır [10]. Meléndez ve arkadaşlarında klasik TF–IDF modeli 0,9876; en iyi dönüştürücü 0,9943 doğruluğa ulaşmıştır [11]. HELPHED hibrit topluluk modeli 0,9942 F1 skoru vermiştir; ancak başlık ve bağlantı özelliklerini de kullanır [12]. Türkçe spam üzerinde klasik ve dil modeli karşılaştırması mevcuttur [13]. Çok kaynaklı derlemlerin dikkatli birleştirilmesi gerektiği, küratörlü veri çalışmalarında da gösterilmiştir [14]."));
add(para("**Boşluk.** Yukarıdaki çalışmaların çoğu tek derlem üzerinde, rastgele bölünmeyle ve iç-dağılım doğruluğuyla değerlendirilmiştir. Nazario oltalama ile SpamAssassin meşru postası gibi farklı dönem ve kaynaklardan gelen sınıflar birleştirildiğinde model oltalamayı değil kaynağı öğrenebilir. Üretken dil modelleriyle yeniden yazılmış oltalama metinleri ve eğitimde hiç görülmemiş bir dış derleme için düşüşün büyüklüğü çoğu çalışmada raporlanmamıştır. Karakter n-gramlarının bu düşüşü azaltıp azaltmadığı da aynı protokol altında sınanmamıştır."));
add(para("**Özgün değer.** Bu projenin katkısı yeni bir algoritma icat etmek değildir. Katkı yöntemseldir: (1) iki meşru kaynak ve bir oltalama kaynağı; (2) kaynak/tarih izlerinin temizlenmesi ve açık bir kaynak-tahmin denetimi; (3) yakın kopyaların gruplanarak bölünmesi; (4) T yılına göre zaman testi; (5) üretken yeniden yazımda eşleştirilmiş McNemar; (6) her iki sınıfı içeren dış derleme; (7) kelime ile kelime+karakter n-gram karşılaştırması; (8) MCC, PR-AUC ve yüzde 1 yanlış alarmda anımsama; (9) kararı etkileyen sözcüklerin arayüzde gösterilmesi."));
add(para(`**Araştırma sorusu.** TF–IDF ve klasik denetimli bir sınıflandırıcı, İngilizce ileti gövdesi üzerinde eğitildiğinde, (a) T=${CFG.T} sonrası oltalama iletilerinde, (b) üretken dil modeliyle yeniden yazılmış oltalama iletilerinde ve (c) eğitimde kullanılmamış CEAS-08 dış derlemesinde performans ne kadar düşer? Karakter n-gramları bu düşüşü azaltır mı?`));
add(para("**Hipotezler.** H1₀: Zaman testinde MCC düşüşü istatistiksel olarak anlamlı değildir. H1₁: Düşüş anlamlıdır. H2₀: Özgün ile yeniden yazılmış oltalama kararları arasında McNemar farkı yoktur. H2₁: Fark vardır. H3₀: Dış derlemede MCC, iç test MCC’sinden anlamlı biçimde düşük değildir. H3₁: Düşüktür. H4₀: Kelime+karakter n-gram modeli, kelime-yalnız modele göre düşüşü azaltmaz. H4₁: Azaltır. Anlamlılık düzeyi α = 0,05."));
add(makeTable(
  ["Çalışma", "Yöntem", "Veri", "Bildirilen sonuç", "Sınır"],
  [
    ["[9]", "Çizge ağı, gövde", "Oltalama gövdesi", "%98,2 doğruluk", "Zaman sınırı yok"],
    ["[10]", "TF–IDF / dönüştürücü", "18.650 ileti", "0,98 / 0,99", "Tek derleme"],
    ["[11]", "TF–IDF SVM / dönüştürücü", "119.148 ileti", "0,9876 / 0,9943", "Sağlamlık yok"],
    ["[12]", "Hibrit topluluk", "Dengesiz derlem", "F1 0,9942", "Metin-dışı özellik"],
    ["[14]", "Küratörlü çok kaynak", "Birden fazla derlem", "Kaynak birleştirme uyarısı", "Bu projenin protokolü değil"],
  ],
  widths([0.6, 1.3, 1.2, 1.2, 1.2]),
  { size: 15 },
));
add(caption("Tablo 1. İlgili çalışmaların özeti. Skorlar ortak bir kıyas değildir."));

add(heading("1.2 Amaç ve Hedefler", 1));
add(para("**Amaç:** İngilizce oltalama e-postalarında TF–IDF tabanlı klasik denetimli sınıflandırmanın kaynak, zaman ve üretken model kayması altındaki sağlamlığını ölçmek; karakter n-gramlarının düşüşü azaltıp azaltmadığını sınamak; kararı etkileyen sözcükleri gösteren bir yerel arayüz sunmaktır."));
add(bullet("En az 5.000 temizlenmiş, etiketlenmiş İngilizce ileti hazırlamak; Nazario oltalama [15], SpamAssassin meşru [16] ve Enron meşru [17] kaynaklarını kullanmak; yakın kopyaları gruplamak; kaynak/tarih izlerini kaldırmak; açık kaynak-tahmin denetimini tamamlamak (İP1)."));
add(bullet("Doğrulama kümesinde MCC ≥ 0,70 ve oltalama F1 ≥ 0,80 sağlayan kelime-TF–IDF ile kelime+karakter n-gram modellerini kilitlemek (İP2)."));
add(bullet("Yerel metin arayüzünde etiketi ve en etkili sözcükleri göstermek; gecikmeyi test kümesi dışında tutulan havuzda, model yüklendikten sonra medyan ≤ 2 sn olacak biçimde ölçmek; arayüz ile çevrimdışı model arasında 100/100 uyum sağlamak (İP3)."));
add(bullet(`T=${CFG.T} sonrası zaman testinde, üretken yeniden yazımda ve CEAS-08 dış derlemesinde MCC, PR-AUC ve %1 yanlış alarmda anımsama düşüşlerini raporlamak; H1–H4’ü α = 0,05 ile sınamak (İP4).`));

add(heading("2. Yöntem", 1));
add(para(`**Veri.** Oltalama sınıfı Nazario derlemesinden alınır [15]. Meşru sınıf için iki kaynak kullanılır: SpamAssassin genel meşru postası [16] ve Enron kurumsal postası [17]. Böylece modelin tek bir meşru kaynaktaki üslubu öğrenmesi zorlaştırılır. Dış sağlamlık kümesi CEAS-08’dir; hem istenmeyen/oltalama hem meşru sınıfları içerir ve eğitim, doğrulama veya iç testte hiçbir örneği kullanılmaz [14]. Nazario iletilerinin Date başlıkları ayrıştırılır; tarih çözümlenemeyen iletiler zaman testine alınmaz. Kesim yılı T = ${CFG.T}’dir: eğitim ve doğrulama ≤ ${CFG.T}, zaman testi ≥ ${CFG.T}+1. Her iki tarafta en az 500 oltalama iletisi yoksa T bir yıl geri alınır ve gerekçe yazılır.`));
add(para("**Temizleme ve sızıntı önleme.** Başlık alanları özelliklerden çıkarılır. Adres, telefon ve bağlantı dizgileri yer tutucuya çevrilir; bağlantılar açılmaz. Kaynak adı, klasör yolu ve ham tarih dizgileri gövdeden silinir. Yakın kopyalar (yüksek örtüşmeli gövdeler) aynı gruba alınır; gruplar bölünmede tek parçada kalır. Açık kaynak denetimi: gövde metninden ileti kaynağını tahmin eden bir yardımcı sınıflandırıcı eğitilir; yüksek doğruluk, kalıntı kaynak sinyalinin hâlâ var olduğunu gösterir ve temizleme sıkılaştırılır."));
add(para("**Bölünme.** Gruplu ve tabakalı bölünme: yüzde 70 eğitim, yüzde 15 doğrulama, yüzde 15 iç test. Vektörleştirici yalnızca eğitimde fit edilir. İç test bir kez açılır. Gecikme ölçümü, iç testten ayrı ayrılmış doğrulama/gecikme havuzunda yapılır; böylece gecikme koşusu nihai teste sızmaz."));
add(para("**Modeller.** Adaylar: çok terimli naif Bayes, L2 lojistik bağlanım, doğrusal destek vektör makinesi; yeterince hızlıysa rastgele orman. İki özellik ailesi: (A) kelime TF–IDF; (B) kelime + karakter n-gram TF–IDF. Seçim: doğrulamada MCC ≥ 0,70 ve oltalama F1 ≥ 0,80 koşulunu sağlayanlar arasından en yüksek oltalama F1. Eşik doğrulamada ayarlanır ve dondurulur."));
add(para("**Üretken yeniden yazım.** İç testteki oltalama iletilerinden tabakalı bir alt örnek, anlamı koruyacak biçimde üretken dil modeli API’si ile yeniden yazılır. Özgün–yeniden yazılmış çiftler McNemar (süreklilik düzeltmeli, iki yönlü, α = 0,05) ile karşılaştırılır. Bu, H2’nin doğrudan sınamasıdır."));
add(para("**Ölçütler.** Birincil: MCC, PR-AUC, yüzde 1 yanlış alarm oranında anımsama. Destekleyici: oltalama kesinlik, anımsama, F1. Doğruluk tek başına karar ölçütü değildir. Arayüz başarısı: aynı 100 ileti için çevrimdışı model ile arayüz çıktısının 100/100 uyumu (etiket). Bu kural, eski 90/100 ile yüzde 85 hedefin çelişmesini ortadan kaldırır."));
add(para("**Açıklanabilirlik.** Doğrusal modellerde her sözcüğün katkısı (ağırlık × TF–IDF) sıralanır; arayüz en yüksek katkıya sahip sözcükleri gösterir. Böylece Bölüm 1.1’deki “kararın incelenebilir olması” iddiası arayüzde somutlaşır."));
add(s1);
add(caption("Şekil 1. Sistem mimarisi: çevrimiçi karar+açıklama yolu ve çevrimdışı eğitim/sağlamlık değerlendirmesi."));

add(heading("3.1 İş–Zaman Çizelgesi", 1));
add(makeTable(
  ["İP", "İçerik", "Sorumlu", "Aylar", "Çıkış ölçütü / katkı"],
  [
    ["İP1", "Çok kaynaklı veri, temizleme, gruplu bölme, kaynak denetimi, T kesimi", `${CFG.partner} (yürütücü), ${CFG.lead}`, "1–3", "≥5.000 ileti, dondurulmuş bölme, kaynak denetimi notu. Katkı %25."],
    ["İP2", "Kelime ve kelime+karakter modelleri, doğrulama kilidi", `${CFG.lead} (yürütücü), ${CFG.partner}`, "2–7", "MCC ≥ 0,70 ve F1 ≥ 0,80. Katkı %30."],
    ["İP3", "Arayüz, etkili sözcükler, gecikme havuzu, 100/100 uyum", `${CFG.partner} (yürütücü), ${CFG.lead}`, "6–9", "Medyan ≤ 2 sn; 100/100 uyum. Katkı %20."],
    ["İP4", "Zaman, yeniden yazım, CEAS-08, McNemar, H1–H4", "Her ikisi", "9–12", "Üç kayma raporu + hipotez sonuçları. Katkı %25."],
  ],
  widths([0.5, 2.0, 1.3, 0.6, 2.0]),
  { size: 15 },
));
add(caption("Tablo 2. İş paketleri. Ağırlıklar toplamı %100’dür. Literatür tarama veya rapor yazma ayrı İP değildir."));
add(s2);
add(caption("Şekil 2. On iki aylık Gantt şeması. Ay aralıkları Tablo 2 ile aynıdır."));

add(heading("3.2 Risk Yönetimi", 1));
add(makeTable(
  ["İP", "Risk (olasılık / etki)", "B planı"],
  [
    ["İP1", "Etik muafiyet gecikir veya Nazario tarihlerinde yeterli örnek yoktur (Orta / Yüksek).", "Ay 1’de etik başvurusu. Tarih çözümlenemeyen iletiler zaman testine alınmaz; T her iki tarafta ≥500 oltalama kalacak şekilde kaydırılır. Yeni kişisel posta toplanmaz."],
    ["İP2", "Doğrulama MCC’si Ay 5 sonunda 0,60’ın altındadır (Orta / Yüksek).", "Karakter n-gramı ve sınıf ağırlıkları eklenir. İç test açılmaz. Büyük sinir ağına geçilmez."],
    ["İP3", "Medyan gecikme > 2 sn veya arayüz–model uyumsuzluğu (Düşük / Orta).", "Sözlük 5.000 terimle sınırlanır; model bir kez yüklenir; 100 ileti çevrimdışı çıktıyla tek tek karşılaştırılır."],
    ["İP4", "API veya bulut hizmeti faturası yürütücü adına kesilemez (Orta / Yüksek).", "Üretken yeniden yazım yerel açık modele alınır; arayüz gösterimi laboratuvar bilgisayarında kalır. CEAS-08 ve zaman testi değişmez. Kullanılmayan hizmet kalemleri TYBS kurallarına göre düşülür."],
  ],
  widths([0.5, 2.3, 3.0]),
  { size: 15 },
));
add(caption("Tablo 3. Her iş paketi için somut risk ve B planı."));

add(heading("3.3 Araştırma Olanakları", 1));
add(makeTable(
  ["Mevcut altyapı", "Projedeki kullanımı"],
  [
    ["Bilgisayar mühendisliği laboratuvar bilgisayarları", "Temizleme, eğitim, gecikme ölçümü, arayüz (İP2–İP4)"],
    ["Üniversite elektronik kütüphanesi", "Atıf yapılan makalelere erişim"],
    ["Standart ofis yazılımı", "Tablolar, Gantt, öneri metni"],
  ],
  widths([2.0, 3.5]),
));
add(caption("Tablo 4. Üniversitenin hâlihazırda sağladığı olanaklar. Bunlar bütçede tekrar istenmez. Alan adı, barındırma, bulut sanal sunucu, nesne depolama ve SSL Bölüm 5’te talep edilir; laboratuvar bunları bu projeye tahsis etmez."));

add(heading("4. Yaygın Etki", 1));
add(makeTable(
  ["Çıktı türü", "Beklenen çıktı"],
  [
    ["Bilimsel / akademik", "Bir ulusal öğrenci veya mühendislik toplantısına bildiri; sağlamlık sonuçlarını içeren deney notu. Beş dergi makalesi vaat edilmez."],
    ["Ekonomik / ticari / toplumsal", "Etkili sözcükleri gösteren çalışan arayüz; yazılı deney protokolü; lisans izin verdiği ölçüde bölünme betimlemesi. Patent beklenmez."],
    ["Araştırmacı yetiştirme", "İki lisans öğrencisi için denetimli araştırma döngüsü; bitirme projesine uzatma; ileride Türkçe oltalama metni için temel."],
  ],
  widths([1.5, 4.0]),
));
add(caption("Tablo 5. On iki ayın sonunda beklenen çıktılar."));

add(heading("5. Bütçe Talep Çizelgesi", 1));
add(para("Model eğitimi laboratuvar bilgisayarında kalır; masaüstü bilgisayar veya grafik hızlandırıcı satın alınmaz. Konferans, yayın, patent, yemek ve konaklama uygun değildir; seyahat sıfırdır. Buna karşılık sağlamlık protokolü dondurulmuş bölmeyi, üretken yeniden yazım çıktılarını ve etkili sözcükleri gösteren arayüzün danışmana uzaktan gösterimini gerektirir. Bu yüzden tek taşınabilir bellek ile alan adı, web barındırma, bulut sanal sunucu, nesne depolama, SSL sertifikası ve üretken-model API aboneliği talep edilir. Marka adı yazılmaz."));
add(para(`Demirbaş: 31 Ekim 2026 perakende karşılaştırmasında 512 GB taşınabilir katı hâl bellek 3.799 TL listelenmiştir; talep ${CFG.ssd} TL’dir. Hizmetler: alan adı bir yıl ${CFG.domain} TL; proje bilgi sayfası için paylaşımlı barındırma on iki ay ${CFG.hosting} TL; açıklanabilir arayüzün İP3–İP4 süresince yayını için bulut sanal sunucu (aylık yaklaşık 250 TL × 8 ay) ${CFG.vps} TL; dondurulmuş bölme ve yeniden yazılmış derlemenin yedeği için bulut nesne depolama on iki ay ${CFG.cloudStorage} TL; HTTPS için DV sınıfı SSL sertifikası bir yıl ${CFG.ssl} TL; H2 McNemar sınaması için üretken dil modeli API aboneliği / kredi paketi ${CFG.aiService} TL. Toplam ${CFG.budget} TL’dir (${CFG.ssd} + ${CFG.serviceTotal}). Bir hizmet faturası yürütücü adına kesilemezse o kalem 0 yapılır ve yerel / laboratuvar alternatifi kullanılır. Demirbaş proje sonunda üniversite envanterine işlenir.`));
add(makeTable(
  ["Kalem", "Tür", "Adet", "Birim (TL)", "Toplam (TL)", "Bağlantı", "Gerekçe"],
  [
    ["Taşınabilir katı hâl bellek, 512 GB", "Makine/Teçhizat", "1", CFG.ssd, CFG.ssd, "İP1–İP4", "Dondurulmuş bölme ve kayıtlı model; 31.10.2026’da 3.799 TL."],
    ["Alan adı tescili, 1 yıl", "Hizmet Alımı", "1", CFG.domain, CFG.domain, "İP3", "Açıklanabilir arayüz ve proje sayfası için kalıcı adres."],
    ["Paylaşımlı web barındırma, 12 ay", "Hizmet Alımı", "1", CFG.hosting, CFG.hosting, "İP3–İP4", "Protokol özeti ve sonuç sayfasının yayını."],
    ["Bulut sanal sunucu, 8 ay", "Hizmet Alımı", "8", "250", CFG.vps, "İP3–İP4", "Etkili sözcükleri gösteren arayüzün uzaktan gösterimi; eğitim yerelde kalır."],
    ["Bulut nesne depolama, 12 ay", "Hizmet Alımı", "1", CFG.cloudStorage, CFG.cloudStorage, "İP1, İP4", "Bölme, yeniden yazım seti ve model yedeği."],
    ["SSL / TLS sertifikası, DV, 1 yıl", "Hizmet Alımı", "1", CFG.ssl, CFG.ssl, "İP3", "Demo trafiğinin şifrelenmesi."],
    ["Üretken dil modeli API aboneliği", "Hizmet Alımı", "1", CFG.aiService, CFG.aiService, "İP4 / H2", "Eşleştirilmiş oltalama yeniden yazımı; fatura yoksa yerel model."],
  ],
  widths([1.35, 0.8, 0.35, 0.5, 0.55, 0.65, 1.7]),
  { size: 13 },
));
add(caption("Tablo 6. Ayrıntılı bütçe kalemleri. Marka veya ürün adı yazılmaz; birim fiyatlar 2026 Türkiye piyasasına göredir."));
add(makeTable(
  ["Bütçe türü", "Talep (TL)", "Gerekçe"],
  [
    ["Sarf Malzeme", "0", "Tüketilen malzeme yoktur."],
    ["Makine/Teçhizat – Demirbaş", CFG.ssd, "Bir adet 512 GB taşınabilir bellek."],
    ["Hizmet Alımı", CFG.serviceTotal, `Alan adı ${CFG.domain} + barındırma ${CFG.hosting} + sanal sunucu ${CFG.vps} + depolama ${CFG.cloudStorage} + SSL ${CFG.ssl} + API ${CFG.aiService}.`],
    ["Ulaşım", "0", "Tüm deneyler kampüstedir; sunucu uzaktan yönetilir."],
    ["TOPLAM", CFG.budget, `2026 2209-A tavanı ${CFG.cap} TL içindedir. TYBS’ye yazılacak tutar budur.`],
  ],
  widths([2.0, 1.0, 3.5]),
));
add(caption(`Tablo 7. Bütçe özeti. ${CFG.ssd} + ${CFG.serviceTotal} = ${CFG.budget} TL.`));

add(heading("6. Belirtmek İstediğiniz Diğer Konular", 1));
add(para("**Ön çalışmalar.** Konu seçimi, kapsam (yalnızca İngilizce gövde metni), başarı eşiklerinin ilk sürümü, gereksinimler ve yazılım diyagramları tamamlanmıştır. Eğitilmiş model ve ölçülmüş MCC henüz yoktur."));
add(para("**Etik.** Yeni katılımcı, anket, ses, sağlık veya giyilebilir veri yoktur. Kamuya açık gerçek yazışmalar ad ve adres içerebilir; doğrudan kimlikler yer tutucuya çevrilir. Ay 1’de etik kuruldan muafiyet veya uygun belgenin teyidi istenir; yanıt gelmeden eğitim başlamaz."));
add(para("**Üretken araçlar.** Bu metnin derlenmesinde üretken yazım aracı yardımcı olarak kullanılmıştır. Her cümle, şekil ve kaynaktan ekip sorumludur. Bilimsel kaynaklar DOI veya yayımcı sayfasından doğrulanmıştır."));
add(para(`**TYBS notu.** Bu öneride ders kodu, ödev numarası, öğrenci numarası ve ders içi sunum tarihleri yer almaz. Bütçe tablosundaki ${CFG.budget} TL ile sisteme girilen tutar birebir aynı olmalıdır.`));

add(new Paragraph({ children: [new PageBreak()] }));
add(heading("7. Ekler", 1));
add(heading("Ek 1. Kaynaklar", 2));
add(para("[1]–[3] resmi istatistik raporlarıdır; bilimsel on kaynağın dışındadır. [4]–[14] bilimsel kaynaklardır (en az yarısı 2021–2026). [15]–[17] veri kümesi kaynaklarıdır. IEEE numaralı atıf kullanılmıştır.", { align: AlignmentType.LEFT }));

const references = [
  "[1] Anti-Phishing Working Group, “Phishing activity trends report, 4th quarter 2025,” APWG, 2026. [Online]. Available: https://docs.apwg.org/reports/apwg_trends_report_q4_2025.pdf",
  "[2] Anti-Phishing Working Group, “Phishing activity trends report, 2nd quarter 2026,” APWG, 2026. [Online]. Available: https://docs.apwg.org/reports/apwg_trends_report_q2_2026.pdf",
  "[3] Verizon, “2026 Data Breach Investigations Report,” Verizon, 2026. [Online]. Available: https://www.verizon.com/business/resources/T335/reports/2026-dbir-data-breach-investigations-report.pdf",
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
  "[14] A. I. Champa, M. F. Rabbi, and M. F. Zibran, “Curated datasets and feature analysis for phishing email detection with machine learning,” in Proc. 3rd IEEE Int. Conf. Computing and Machine Intelligence (ICMI), 2024, pp. 1–7, doi: 10.1109/icmi60790.2024.10585821.",
  "[15] J. Nazario, “Phishing corpus,” [Online]. Available: https://monkey.org/~jose/phishing/",
  "[16] Apache SpamAssassin Project, “Public corpus,” [Online]. Available: https://spamassassin.apache.org/old/publiccorpus/",
  "[17] B. Klimt and Y. Yang, “The Enron corpus: A new dataset for email classification research,” in Proc. European Conf. Machine Learning (ECML), LNCS, vol. 3201, 2004, pp. 217–226, doi: 10.1007/978-3-540-30115-8_22.",
];
references.forEach((r) => {
  collected.push(r);
  add(new Paragraph({
    alignment: AlignmentType.LEFT,
    spacing: { after: 80 },
    indent: { left: 220, hanging: 220 },
    children: [new TextRun({ text: r, font: "Times New Roman", size: 20, color: INK })],
  }));
});

add(heading("Ek 2. Gereksinimler ve İzlenebilirlik", 2));
add(makeTable(
  ["Kod", "Gereksinim", "İP / sınama"],
  [
    ["FR-1", "Kullanıcı İngilizce gövde metni yapıştırır", "İP3"],
    ["FR-2", "Sistem oltalama veya meşru etiketi döndürür", "İP3"],
    ["FR-3", "Kararı en çok etkileyen sözcükler gösterilir", "İP3"],
    ["FR-4", "Yakın kopyalar aynı bölünme grubunda kalır", "İP1"],
    ["FR-5", "Kaynak/tarih izleri temizlikte kaldırılır; kaynak denetimi yapılır", "İP1"],
    ["FR-6", "Zaman, yeniden yazım ve CEAS-08 sağlamlık raporları üretilir", "İP4"],
    ["NFR-1", "Doğrulama MCC ≥ 0,70 ve oltalama F1 ≥ 0,80", "İP2"],
    ["NFR-2", "Gecikme havuzunda medyan ≤ 2 sn (test kümesi değil)", "İP3"],
    ["NFR-3", "Arayüz ↔ çevrimdışı model 100/100 etiket uyumu", "İP3"],
    ["NFR-4", "Özel hızlandırıcı yok; laboratuvar bilgisayarı", "İP2–İP4"],
  ],
  widths([0.7, 3.5, 1.2]),
  { size: 15 },
));
add(caption("Tablo 8. Güncellenmiş işlevsel ve işlevsel olmayan gereksinimler."));

add(heading("Ek 3. Destekleyici Diyagramlar", 2));
add(s3);
add(caption("Şekil 3. Kullanım durumu diyagramı (etkili sözcükleri görme eklendi)."));
add(s4);
add(caption("Şekil 4. Sınıf kartları. Eğitim boru hattı vektörleştiriciyi ve sınıflandırıcıyı fit eder; arayüz yeniden eğitmez."));

add(heading("Ek 4. İş Kırılımı (İP içinde)", 2));
add(bullet(`İP1.1 Kaynak lisanslarını kaydet. İP1.2 Nazario Date başlıklarını ayrıştır; T=${CFG.T}. İP1.3 İki meşru kaynağı birleştir; kaynak izlerini sil. İP1.4 Yakın kopyaları grupla; 70/15/15 böl. İP1.5 Kaynak-tahmin denetimi.`));
add(bullet("İP2.1 Kelime TF–IDF adayları. İP2.2 Kelime+karakter adayları. İP2.3 Doğrulama eşiği. İP2.4 Modeli kilitle."));
add(bullet("İP3.1 Arayüz. İP3.2 Etkili sözcük listesi. İP3.3 Gecikme havuzu. İP3.4 100/100 uyum."));
add(bullet("İP4.1 Zaman testi. İP4.2 Üretken yeniden yazım + McNemar. İP4.3 CEAS-08. İP4.4 H1–H4 raporu."));

// citation order check on body (collected includes refs at end — check first appearances)
const joined = collected.join("\n");
const first = [];
for (let i = 1; i <= 17; i++) {
  const re = new RegExp(`\\[${i}\\]`);
  const idx = joined.search(re);
  if (idx >= 0) first.push({ i, idx });
}
first.sort((a, b) => a.idx - b.idx);
const order = first.map((x) => x.i);
const expected = [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17];
if (order.join(",") !== expected.join(",")) {
  console.warn("Citation first-appearance order:", order.join(","));
}
for (const token of ["MCC", "PR-AUC", "CEAS-08", String(CFG.T), "10.000", "3.800", "1.900", "2.000", "100/100", "McNemar", "Alan adı"]) {
  if (!joined.includes(token)) console.warn("Missing token:", token);
}
console.log("Abstract words:", abstractWords);

const doc = new Document({
  styles: { default: { document: { styles: [] } } },
  sections: [{
    properties: {
      page: {
        size: { width: PAGE_W, height: convertMillimetersToTwip(297) },
        margin: { top: MARGIN, bottom: MARGIN, left: MARGIN, right: MARGIN },
      },
    },
    headers: {
      default: new Header({
        children: [new Paragraph({
          children: [new TextRun({ text: "TÜBİTAK 2209-A · Araştırma Önerisi · Oltalama E-postası Sağlamlığı", font: "Times New Roman", size: 16, color: TEAL })],
        })],
      }),
    },
    footers: {
      default: new Footer({
        children: [new Paragraph({
          alignment: AlignmentType.CENTER,
          children: [
            new TextRun({ text: "Biruni Üniversitesi · Sayfa ", font: "Times New Roman", size: 16, color: "666666" }),
            new TextRun({ children: [PageNumber.CURRENT], font: "Times New Roman", size: 16, color: "666666" }),
            new TextRun({ text: " / ", font: "Times New Roman", size: 16, color: "666666" }),
            new TextRun({ children: [PageNumber.TOTAL_PAGES], font: "Times New Roman", size: 16, color: "666666" }),
          ],
        })],
      }),
    },
    children,
  }],
});

async function buildSlides() {
  const pres = new PptxGenJS();
  pres.defineLayout({ name: "WIDE", width: 13.333, height: 7.5 });
  pres.layout = "WIDE";
  const footerBar = (s, who, time) => {
    s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 7.05, w: 13.333, h: 0.45, fill: { color: NAVY } });
    s.addText(`TÜBİTAK 2209-A · Robustness study · ${who} · ${time}`, {
      x: 0.4, y: 7.12, w: 12.5, h: 0.3, fontFace: "Calibri", fontSize: 12, color: "FFFFFF", margin: 0,
    });
  };
  const h1 = (s, t) => s.addText(t, {
    x: 0.45, y: 0.25, w: 12.4, h: 0.55, fontFace: "Calibri", fontSize: 26, bold: true, color: NAVY, margin: 0,
  });

  {
    const s = pres.addSlide();
    s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 13.333, h: 7.5, fill: { color: "F7FAFC" } });
    s.addText("TÜBİTAK 2209-A", { x: 0.55, y: 0.9, w: 12, h: 0.35, fontFace: "Calibri", fontSize: 16, color: GOLD, margin: 0 });
    s.addText(CFG.titleEn, { x: 0.55, y: 1.35, w: 12, h: 1.1, fontFace: "Calibri", fontSize: 24, bold: true, color: NAVY, margin: 0 });
    s.addText(`Lead: ${CFG.lead}    Partner: ${CFG.partner}\nAdvisor: ${CFG.advisor}\n12 months · ${CFG.budget} TL · Focus: robustness, not easy in-distribution accuracy`, {
      x: 0.55, y: 2.8, w: 12, h: 1.5, fontFace: "Calibri", fontSize: 16, color: INK, margin: 0,
    });
    footerBar(s, "Najib", "~30 s");
    s.addNotes("Najib: We changed the research question after advisor review. The old 85% target was too easy. The new question is how much performance drops under source, time, and AI-rewrite shift.");
  }
  {
    const s = pres.addSlide();
    h1(s, "Why 85% accuracy was not enough");
    s.addText("Cited papers already report 98–99% with TF–IDF and classical models.\nA reviewer would see almost no research risk.\n\nNew question: how large is the drop on\n(1) newer phishing after year T=" + CFG.T + ",\n(2) phishing rewritten by a generative model,\n(3) a separate collection with both classes (CEAS-08)?\n\nFourth hypothesis: character n-grams reduce that drop.", {
      x: 0.55, y: 1.1, w: 12.2, h: 5.2, fontFace: "Calibri", fontSize: 20, color: INK, margin: 0,
    });
    footerBar(s, "Najib", "~60 s");
    s.addNotes("Najib: Say the old target was too easy. Point to the three shift tests and H4.");
  }
  {
    const s = pres.addSlide();
    h1(s, "Data plan that removes the source confound");
    const rows = [
      ["Phishing", "Nazario (with usable Date headers)"],
      ["Legitimate", "Two sources: SpamAssassin + Enron"],
      ["Cleaning", "Remove source and date traces"],
      ["Split", "Near-duplicates stay in the same group"],
      ["Outside set", "CEAS-08: both classes, never used in training"],
      ["Cut-off T", CFG.T + " (train ≤ T, time test ≥ T+1)"],
    ];
    rows.forEach((r, i) => {
      const y = 1.05 + i * 0.85;
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.5, y, w: 12.3, h: 0.75, fill: { color: i % 2 ? "F7FAFC" : "FFFFFF" }, rectRadius: 0.05, line: { color: "D0D7DE", pt: 1 } });
      s.addText(r[0], { x: 0.7, y: y + 0.18, w: 2.8, h: 0.4, fontFace: "Calibri", fontSize: 16, bold: true, color: NAVY, margin: 0 });
      s.addText(r[1], { x: 3.6, y: y + 0.18, w: 8.9, h: 0.4, fontFace: "Calibri", fontSize: 16, color: INK, margin: 0 });
    });
    footerBar(s, "Najib", "~55 s");
    s.addNotes("Najib: Two legitimate sources. Explicit source check. CEAS-08 for outside robustness because it has both classes.");
  }
  {
    const s = pres.addSlide();
    h1(s, "Method fixes from the review");
    s.addText("1. Latency is measured on a non-test pool, not on the final test set.\n2. Interface check is 100/100 agreement with the offline model.\n3. McNemar compares original vs AI-rewritten paired messages.\n4. Primary metrics: MCC, PR-AUC, recall at 1% false-alarm rate.\n5. UI shows the words that most influenced the decision.\n6. Budget " + CFG.budget + " TL: disk, domain, hosting, VPS, cloud storage, SSL, AI API.", {
      x: 0.55, y: 1.15, w: 12.2, h: 5.2, fontFace: "Calibri", fontSize: 20, color: INK, margin: 0,
    });
    footerBar(s, "Fateh", "~55 s");
    s.addNotes("Fateh: Walk the six fixes. Training stays on the lab PC. The cloud lines are for the demo UI, backup, and AI rewrite only.");
  }
  {
    const s = pres.addSlide();
    h1(s, "Architecture");
    const sc = scale(fig1, 900);
    const imgW = 11.2;
    const imgH = imgW * (sc.height / sc.width);
    s.addImage({ path: fig1, x: 1.05, y: 0.95, w: imgW, h: Math.min(imgH, 5.85) });
    footerBar(s, "Fateh", "~50 s");
    s.addNotes("Fateh: Top row is online decision plus explanation. Bottom is training and the three robustness tests.");
  }
  {
    const s = pres.addSlide();
    h1(s, "12 months · four packages · 100%");
    s.addTable([
      [
        { text: "WP", options: { fill: { color: NAVY }, color: "FFFFFF", bold: true } },
        { text: "Months", options: { fill: { color: NAVY }, color: "FFFFFF", bold: true } },
        { text: "Exit", options: { fill: { color: NAVY }, color: "FFFFFF", bold: true } },
        { text: "%", options: { fill: { color: NAVY }, color: "FFFFFF", bold: true } },
      ],
      ["WP1 Data", "1–3", "≥5,000 emails, frozen split, source check", "25"],
      ["WP2 Models", "2–7", "MCC ≥ 0.70, F1 ≥ 0.80", "30"],
      ["WP3 UI + explain", "6–9", "≤2 s on latency pool, 100/100 match", "20"],
      ["WP4 Robustness", "9–12", "Time / rewrite / CEAS-08 + H1–H4", "25"],
    ], {
      x: 0.5, y: 1.2, w: 12.3, h: 4.8, colW: [2.4, 1.5, 7.0, 1.4], fontFace: "Calibri", fontSize: 15, color: INK,
      border: [{ pt: 0.5, color: "D0D7DE" }, { pt: 0.5, color: "D0D7DE" }, { pt: 0.5, color: "D0D7DE" }, { pt: 0.5, color: "D0D7DE" }],
      valign: "middle",
    });
    footerBar(s, "Fateh", "~40 s");
    s.addNotes("Fateh: Weights 25+30+20+25=100. Critical chain M1 to M5.");
  }
  {
    const s = pres.addSlide();
    h1(s, "Budget " + CFG.budget + " TL");
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.4, y: 1.05, w: 6.2, h: 5.5, fill: { color: NAVY }, rectRadius: 0.08 });
    s.addText(CFG.budget + " TL", { x: 0.65, y: 1.25, w: 5.7, h: 0.55, fontFace: "Calibri", fontSize: 34, bold: true, color: "FFFFFF", margin: 0 });
    s.addText("Portable disk     " + CFG.ssd + "\nDomain            " + CFG.domain + "\nWeb hosting       " + CFG.hosting + "\nCloud VPS (8 mo)  " + CFG.vps + "\nCloud storage     " + CFG.cloudStorage + "\nSSL certificate   " + CFG.ssl + "\nAI API credits    " + CFG.aiService + "\n\nTraining stays on the lab PC.\nNo brand names in the form.", {
      x: 0.65, y: 1.95, w: 5.7, h: 4.3, fontFace: "Calibri", fontSize: 15, color: "FFFFFF", margin: 0,
    });
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 6.9, y: 1.05, w: 5.9, h: 5.5, fill: { color: "F4F8FB" }, rectRadius: 0.08 });
    s.addText("Why each line\n\n• Disk: frozen split + models\n• Domain + hosting: project page\n• VPS: remote explainable UI\n• Cloud storage: off-site backup\n• SSL: encrypted demo traffic\n• AI API: paired rewrite for H2\n\nOutputs: paper, explained UI,\nrobustness protocol.", {
      x: 7.2, y: 1.35, w: 5.4, h: 4.9, fontFace: "Calibri", fontSize: 16, color: INK, margin: 0,
    });
    footerBar(s, "Fateh", "~40 s");
    s.addNotes("Fateh: Total is 10,000 TL. Equipment 3,800 plus services 6,200. If a service cannot invoice us, that line becomes zero and we fall back to local options.");
  }
  {
    const s = pres.addSlide();
    h1(s, "Before TYBS submission");
    s.addText("• Turkish proposal is ready for the attachment (no course codes, no student IDs).\n• Confirm Nazario date counts around T=" + CFG.T + ".\n• Confirm each paid service can invoice the project lead.\n• Enter " + CFG.budget + " TL in TYBS exactly as in Table 7.\n• Ethics request in Month 1 before training.\n• Keep price screenshots for the disk and every service line.\n• Tell the advisor the budget rose to " + CFG.budget + " TL for demo hosting and rewrite.", {
      x: 0.55, y: 1.15, w: 12.2, h: 5.2, fontFace: "Calibri", fontSize: 18, color: INK, margin: 0,
    });
    footerBar(s, "both", "~40 s");
    s.addNotes("Najib: no trained model yet. Fateh: the advisor earlier preferred 4,800 TL; if he objects, we can cut hosting lines. Stop for questions.");
  }

  const out = path.join(ROOT, "OltalamaEposta_Saglamlik_Slides.pptx");
  await pres.writeFile({ fileName: out });
  return out;
}

const docxName = "OltalamaEposta_Saglamlik_2209A_Oneri.docx";
Packer.toBuffer(doc).then(async (buffer) => {
  const docxPath = path.join(ROOT, docxName);
  fs.writeFileSync(docxPath, buffer);
  await buildSlides();
  console.log("Wrote", docxName);
  const soffice = "C:\\Program Files\\LibreOffice\\program\\soffice.exe";
  const profile = path.join(ROOT, "lo-profile-tr");
  fs.mkdirSync(profile, { recursive: true });
  const profileUrl = "file:///" + profile.replace(/\\/g, "/").replace(/ /g, "%20");
  execFileSync(soffice, [
    `-env:UserInstallation=${profileUrl}`,
    "--headless", "--norestore", "--convert-to", "pdf", "--outdir", ROOT, docxPath,
  ], { stdio: "inherit", timeout: 180000 });
  execFileSync(soffice, [
    `-env:UserInstallation=${profileUrl}`,
    "--headless", "--norestore", "--convert-to", "pdf", "--outdir", ROOT,
    path.join(ROOT, "OltalamaEposta_Saglamlik_Slides.pptx"),
  ], { stdio: "inherit", timeout: 180000 });
  console.log("PDFs written");
}).catch((err) => {
  console.error(err);
  process.exit(1);
});
