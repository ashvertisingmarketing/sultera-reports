// Bina template slide Sultera (MPR) — node build_template.js
// Hasil: Sultera-MPR-Template.pptx (contoh setiap jenis slide) dan Sultera-MPR-Template.potx
// Semua warna, font dan gaya jadual/carta ditetapkan di bahagian "SISTEM DESIGN" di bawah.
// Ubah di situ sahaja — jangan ubah warna terus pada slide.

const path = require("path");
const fs = require("fs");
const pptxgen = require("pptxgenjs");

const ASSETS = path.join(__dirname, "assets");
const OUT_PPTX = path.join(__dirname, "Sultera-MPR-Template.pptx");
const OUT_POTX = path.join(__dirname, "Sultera-MPR-Template.potx");

// ============================================================
// SISTEM DESIGN
// ============================================================
const BRAND = {
  gold: "BB9560", // warna utama: tajuk divider, aksen, carta siri 2
  brown: "5B4337", // header jadual, carta siri 1, nombor penting
  espresso: "302B24", // teks gelap pada kad
  taupe: "C0B8AB", // carta siri 3, garisan lembut
  sand: "E8DFD3", // garisan jadual, latar bar kemajuan
  beige: "F4EFEA", // latar kad / panel ringkasan
  cream: "F8F4ED", // baris selang-seli jadual
  text: "262626", // teks biasa
  muted: "6B5A50", // teks kecil / keterangan
  white: "FFFFFF",
};
// Warna status — guna HANYA untuk tanda baik/buruk, bukan hiasan
const STATUS = {
  good: { fg: "2E7D32", bg: "E3F1E4" }, // capai / naik
  warn: { fg: "9A6A12", bg: "FBF0D9" }, // hampir / perhatian
  bad: { fg: "C62828", bg: "FBE4E2" }, // tak capai / turun
};
const FONT = "Century Gothic";
const CHART_COLORS = [BRAND.brown, BRAND.gold, BRAND.taupe, BRAND.espresso, "8C6E4F", BRAND.sand];

const THEME = {
  name: "Sultera MPR",
  headFontFace: FONT,
  bodyFontFace: FONT,
  colors: {
    dk1: BRAND.text,
    lt1: BRAND.white,
    dk2: BRAND.brown,
    lt2: BRAND.beige,
    accent1: BRAND.brown,
    accent2: BRAND.gold,
    accent3: BRAND.taupe,
    accent4: BRAND.espresso,
    accent5: "8C6E4F",
    accent6: BRAND.sand,
    hlink: BRAND.gold,
    folHlink: BRAND.brown,
  },
};

// Saiz teks (pt)
const SIZE = { title: 22, divider: 44, body: 14, table: 12, caption: 10, kpi: 26, kpiLabel: 11 };

// Kawasan kandungan (inci) — slide 13.333 x 7.5
const AREA = { x: 0.6, y: 1.25, w: 12.13, h: 5.35 };

// ============================================================
// GAYA JADUAL & CARTA (guna fungsi ini untuk SEMUA jadual/carta)
// ============================================================
const border = () => ({ type: "solid", pt: 0.75, color: BRAND.sand });

function styledTable(header, rows, opts = {}) {
  // header: ["Lajur", ...]; rows: [[...], ...]
  // opts.totalRow: true = baris terakhir ialah JUMLAH
  // opts.status: { "r,c": "good"|"warn"|"bad" } untuk warnakan sel status
  // opts.textCols: bilangan lajur teks di kiri (rata kiri); lajur lain = nombor (rata kanan)
  const textCols = opts.textCols || 1;
  const out = [];
  out.push(
    header.map((h, c) => ({
      text: h,
      options: {
        bold: true, color: BRAND.white, fill: { color: BRAND.brown },
        align: c < textCols ? "left" : "center", valign: "middle", border: border(),
      },
    }))
  );
  rows.forEach((r, ri) => {
    const isTotal = opts.totalRow && ri === rows.length - 1;
    out.push(
      r.map((cell, c) => {
        const st = opts.status && opts.status[`${ri},${c}`];
        const o = {
          color: BRAND.text, valign: "middle", border: border(),
          align: c < textCols ? "left" : "right",
          fill: { color: isTotal ? BRAND.beige : ri % 2 ? BRAND.cream : BRAND.white },
          bold: isTotal,
        };
        if (st) { o.color = STATUS[st].fg; o.fill = { color: STATUS[st].bg }; o.bold = true; o.align = "center"; }
        return { text: String(cell), options: o };
      })
    );
  });
  return out;
}

function tableOpts(extra) {
  return Object.assign({ fontFace: FONT, fontSize: SIZE.table, margin: [3, 6, 3, 6], autoPage: false }, extra);
}

function chartBase(extra) {
  return Object.assign(
    {
      chartColors: CHART_COLORS,
      catAxisLabelColor: BRAND.muted, valAxisLabelColor: BRAND.muted,
      catAxisLabelFontFace: "+mn-lt", valAxisLabelFontFace: "+mn-lt",
      catAxisLabelFontSize: 10, valAxisLabelFontSize: 10,
      dataLabelFontFace: "+mn-lt", dataLabelFontSize: 10, dataLabelColor: BRAND.text,
      legendFontFace: "+mn-lt", legendFontSize: 10, legendColor: BRAND.muted,
      titleFontFace: "+mn-lt", titleFontSize: 12, titleColor: BRAND.brown,
      valGridLine: { color: "EEE8E0", size: 0.75 }, catGridLine: { style: "none" },
      catAxisLineShow: false, valAxisLineShow: false,
    },
    extra
  );
}

// ============================================================
// LAYOUT (rangka slide) — tajuk, logo, tagline & nombor slide di sini sahaja
// ============================================================
const pres = new pptxgen();
pres.layout = "LAYOUT_WIDE";
pres.theme = { headFontFace: FONT, bodyFontFace: FONT };
pres.title = "Sultera Monthly Performance Review";
pres.company = "Ashvertising Marketing Sdn Bhd";
const C = pres.SchemeColor;

const tagline = {
  text: {
    text: "PERFECT FOR YOUR LIVING",
    options: { x: 4.67, y: 6.98, w: 4, h: 0.3, align: "center", fontSize: 10, bold: true, color: BRAND.gold, charSpacing: 1 },
  },
};
const slideNum = { x: 12.2, y: 6.98, w: 0.6, h: 0.3, fontSize: 10, color: BRAND.muted, align: "right" };
const titlePh = {
  placeholder: {
    options: {
      name: "title", type: "title", x: 0.53, y: 0.28, w: 8.4, h: 0.62,
      fontSize: SIZE.title, bold: true, color: BRAND.white, align: "left", valign: "middle", margin: 0,
    },
    text: "TAJUK SLIDE",
  },
};

pres.defineSlideMaster({
  title: "COVER",
  background: { path: path.join(ASSETS, "bg-cover.jpg") },
  objects: [
    { placeholder: { options: { name: "kicker", type: "body", x: 0.89, y: 1.6, w: 7.15, h: 0.35, fontSize: 12, bold: true, color: BRAND.gold, charSpacing: 2, margin: 0 }, text: "SULTERA · MONTHLY REVIEW" } },
    { placeholder: { options: { name: "title", type: "title", x: 0.89, y: 2.05, w: 7.15, h: 2.4, fontSize: 48, bold: true, color: BRAND.gold, align: "left", valign: "top", margin: 0 }, text: "MONTHLY PERFORMANCE" } },
    { placeholder: { options: { name: "subtitle", type: "body", x: 0.89, y: 4.65, w: 6.9, h: 0.9, fontSize: 16, color: BRAND.muted, valign: "top", margin: 0 }, text: "Ringkasan satu ayat tentang isi deck." } },
    { placeholder: { options: { name: "company", type: "body", x: 0.89, y: 6.2, w: 6, h: 0.35, fontSize: 12, bold: true, color: BRAND.gold, margin: 0 }, text: "ASHVERTISING MARKETING SDN BHD" } },
  ],
});

pres.defineSlideMaster({
  title: "SECTION",
  background: { path: path.join(ASSETS, "bg-section.jpg") },
  objects: [
    { placeholder: { options: { name: "title", type: "title", x: 2.25, y: 2.35, w: 8.83, h: 2.2, fontSize: SIZE.divider, bold: true, color: BRAND.gold, align: "center", valign: "bottom", margin: 0 }, text: "NAMA JABATAN" } },
    { placeholder: { options: { name: "subtitle", type: "body", x: 2.67, y: 4.7, w: 8, h: 0.45, fontSize: 16, bold: true, color: BRAND.espresso, align: "center", margin: 0 }, text: "BULAN TAHUN" } },
    tagline,
  ],
});

pres.defineSlideMaster({
  title: "TITLE_ONLY",
  background: { path: path.join(ASSETS, "bg-content.jpg") },
  objects: [titlePh, tagline],
  slideNumber: slideNum,
});

pres.defineSlideMaster({
  title: "TITLE_BODY",
  background: { path: path.join(ASSETS, "bg-content.jpg") },
  objects: [
    titlePh,
    { placeholder: { options: { name: "body", type: "body", x: AREA.x, y: AREA.y, w: AREA.w, h: AREA.h, fontSize: SIZE.body, color: BRAND.text, valign: "top", paraSpaceAfter: 6 }, text: "Isi kandungan" } },
    tagline,
  ],
  slideNumber: slideNum,
});

pres.defineSlideMaster({
  title: "CHART_SUMMARY",
  background: { path: path.join(ASSETS, "bg-content.jpg") },
  objects: [
    titlePh,
    { rect: { x: 9.15, y: AREA.y, w: 3.58, h: AREA.h, fill: { color: BRAND.beige }, rectRadius: 0 } },
    { placeholder: { options: { name: "chart", type: "chart", x: AREA.x, y: AREA.y, w: 8.3, h: AREA.h, color: BRAND.text }, text: "" } },
    { placeholder: { options: { name: "summary", type: "body", x: 9.35, y: AREA.y + 0.2, w: 3.2, h: AREA.h - 0.4, fontSize: SIZE.body, color: BRAND.text, valign: "top", margin: 0 }, text: "Rumusan / insight" } },
    tagline,
  ],
  slideNumber: slideNum,
});

// ============================================================
// KOMPONEN (kad KPI, kad seksyen, nota)
// ============================================================
function kpiCard(slide, x, y, w, h, label, value, note, status) {
  slide.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h, fill: { color: BRAND.beige }, line: { color: BRAND.beige }, rectRadius: 0.08, objectName: "Kad KPI" });
  slide.addText(label.toUpperCase(), { x: x + 0.2, y: y + 0.12, w: w - 0.4, h: 0.3, fontSize: SIZE.kpiLabel, bold: true, color: BRAND.muted, margin: 0, isTextBox: true });
  slide.addText(value, { x: x + 0.2, y: y + 0.42, w: w - 0.4, h: 0.5, fontSize: SIZE.kpi, bold: true, color: BRAND.brown, margin: 0, isTextBox: true });
  if (note) {
    slide.addText(note, { x: x + 0.2, y: y + h - 0.42, w: w - 0.4, h: 0.3, fontSize: SIZE.kpiLabel, bold: !!status, color: status ? STATUS[status].fg : BRAND.muted, margin: 0, isTextBox: true });
  }
}

function sectionCard(slide, x, y, w, h, heading, bullets) {
  slide.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h, fill: { color: BRAND.white }, line: { color: BRAND.sand, width: 1 }, rectRadius: 0.1, objectName: "Kad" });
  slide.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: x + 0.15, y: y + 0.15, w: w - 0.3, h: 0.55, fill: { color: BRAND.brown }, line: { color: BRAND.brown }, rectRadius: 0.06, objectName: "Kepala kad" });
  slide.addText(heading.toUpperCase(), { x: x + 0.15, y: y + 0.15, w: w - 0.3, h: 0.55, fontSize: 13, bold: true, color: BRAND.white, align: "center", valign: "middle", isTextBox: true });
  slide.addText(
    bullets.map((b, i) => ({ text: b, options: { bullet: true, breakLine: i < bullets.length - 1 } })),
    { x: x + 0.2, y: y + 0.85, w: w - 0.4, h: h - 1.0, fontSize: SIZE.body, color: BRAND.text, valign: "top", paraSpaceAfter: 6, isTextBox: true }
  );
}

// ============================================================
// CONTOH SLIDE — satu bagi setiap jenis slide dalam MPR
// ============================================================
const S = {};
function add(master, section) {
  if (!S[section]) { pres.addSection({ title: section }); S[section] = true; }
  return pres.addSlide({ masterName: master, sectionTitle: section });
}

// 1. Cover
let s = add("COVER", "Pembuka");
s.addText("SULTERA · MONTHLY REVIEW", { placeholder: "kicker" });
s.addText("MONTHLY PERFORMANCE\nBULAN 2026", { placeholder: "title" });
s.addText("Units sold, channels, categories and stock. Read before the meeting; in the room we discuss only red items and decisions.", { placeholder: "subtitle" });
s.addText("ASHVERTISING MARKETING SDN BHD", { placeholder: "company" });
s.addNotes("COVER: tukar bulan pada tajuk. Jangan ubah gambar latar.");

// 2. Divider jabatan
s = add("SECTION", "Contoh jabatan");
s.addText("NAMA JABATAN\nUPDATE", { placeholder: "title" });
s.addText("BULAN 2026", { placeholder: "subtitle" });
s.addNotes("DIVIDER: satu untuk setiap jabatan (Marketing, Finance, Reseller, Ecom HQ, TikTok, Shopee, Procurement, Creative...). Tajuk 2-3 baris, huruf besar.");

// 3. Sekilas pandang (kad KPI + jadual)
s = add("TITLE_ONLY", "Contoh jabatan");
s.addText("SEKILAS PANDANG – BULAN", { placeholder: "title" });
kpiCard(s, 0.6, 1.25, 3.9, 1.3, "Jualan bulan ini", "RM 000.0k", "00.0% daripada sasaran", "bad");
kpiCard(s, 4.72, 1.25, 3.9, 1.3, "Suku tahun setakat ini", "RM 0.00 mil", "00.0% daripada sasaran Q4", "warn");
kpiCard(s, 8.83, 1.25, 3.9, 1.3, "Tahun setakat ini (YTD)", "RM 00.00 mil", "00.0% daripada sasaran YTD", "good");
// bar kemajuan
s.addText("SASARAN 2026  RM 00.00 mil  ·  dicapai 00.0%", { x: 0.6, y: 2.75, w: 12.13, h: 0.3, fontSize: 12, bold: true, color: BRAND.brown, margin: 0, isTextBox: true });
s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.6, y: 3.1, w: 12.13, h: 0.32, fill: { color: BRAND.sand }, line: { color: BRAND.sand }, rectRadius: 0.16, objectName: "Bar kemajuan - latar" });
s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.6, y: 3.1, w: 12.13 * 0.77, h: 0.32, fill: { color: BRAND.brown }, line: { color: BRAND.brown }, rectRadius: 0.16, objectName: "Bar kemajuan - isi" });
s.addTable(
  styledTable(
    ["Saluran", "% Bulan", "Sebenar", "Sasaran", "% Capai"],
    [
      ["Saluran A", "35%", "000,000", "000,000", "19.4%"],
      ["Saluran B", "108%", "000,000", "000,000", "60.5%"],
      ["Saluran C", "585%", "000,000", "000,000", "243.3%"],
      ["JUMLAH", "83%", "000,000", "000,000", "45.3%"],
    ],
    { totalRow: true, status: { "0,1": "bad", "1,1": "good", "2,1": "good", "3,1": "warn" } }
  ),
  tableOpts({ x: 0.6, y: 3.65, w: 8.3, colW: [2.3, 1.4, 1.6, 1.6, 1.4], rowH: 0.36 })
);
s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 9.15, y: 3.65, w: 3.58, h: 2.95, fill: { color: STATUS.bad.bg }, line: { color: STATUS.bad.bg }, rectRadius: 0.08, objectName: "Kotak amaran" });
s.addText(
  [
    { text: "TAK CAPAI BULAN INI", options: { bold: true, color: STATUS.bad.fg, fontSize: 12, breakLine: true } },
    { text: "Saluran A, Saluran D", options: { bold: true, color: BRAND.text, fontSize: 16, breakLine: true } },
    { text: "Kurang RM 000,000 bersama", options: { color: BRAND.muted, fontSize: 12 } },
  ],
  { x: 9.35, y: 3.85, w: 3.2, h: 2.5, valign: "top", margin: 0, isTextBox: true }
);
s.addNotes("KAD KPI: maksimum 3-4 kad sebaris. Warna nota ikut status (hijau capai, kuning hampir, merah tak capai).");

// 4. Carta garis + rumusan
s = add("CHART_SUMMARY", "Contoh jabatan");
s.addText("TREND JUALAN – YTD 25 VS 26", { placeholder: "title" });
const months = ["JAN", "FEB", "MAR", "APR", "MAY", "JUN", "JUL", "AUG", "SEP", "OCT", "NOV", "DEC"];
s.addChart(
  pres.charts.LINE,
  [
    { name: "2025", labels: months, values: [984, 816, 1340, 899, 740, 618, 806, 812, 832, 967, 856, 1056] },
    { name: "2026", labels: months, values: [903, 1054, 1608, 968, 938, 790, 799, 797, 768, 726, 828, null] },
  ],
  chartBase({ placeholder: "chart", lineSize: 2.5, lineDataSymbol: "circle", lineDataSymbolSize: 6, showLegend: true, legendPos: "t", valAxisLabelFormatCode: "#,##0\"k\"" })
);
s.addText(
  [
    { text: "JAN–NOV", options: { bold: true, color: BRAND.muted, fontSize: 11, breakLine: true } },
    { text: "+0.0%", options: { bold: true, color: STATUS.good.fg, fontSize: 32, breakLine: true } },
    { text: "RM 00.00 mil vs RM 00.00 mil tahun lepas", options: { fontSize: 12, color: BRAND.text, breakLine: true } },
    { text: " ", options: { fontSize: 8, breakLine: true } },
    { text: "Insight utama dalam satu ayat pendek.", options: { bold: true, fontSize: 14, color: BRAND.brown } },
  ],
  { placeholder: "summary" }
);
s.addNotes("CARTA + RUMUSAN: carta di kiri, satu nombor besar + 1-2 ayat insight di kanan. Warna siri: coklat (tahun semasa/utama), emas (perbandingan).");

// 5. Carta lajur sasaran vs sebenar
s = add("CHART_SUMMARY", "Contoh jabatan");
s.addText("SASARAN VS SEBENAR", { placeholder: "title" });
const m11 = months.slice(0, 6);
s.addChart(
  pres.charts.BAR,
  [
    { name: "Sasaran", labels: m11, values: [308, 369, 367, 231, 199, 292] },
    { name: "Sebenar", labels: m11, values: [245, 214, 299, 189, 164, 142] },
  ],
  chartBase({ placeholder: "chart", barDir: "col", barGapWidthPct: 60, chartColors: [BRAND.taupe, BRAND.brown], showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: "#,##0", showLegend: true, legendPos: "t", valAxisHidden: true, valGridLine: { style: "none" } })
);
s.addText(
  [
    { text: "PURATA CAPAIAN", options: { bold: true, color: BRAND.muted, fontSize: 11, breakLine: true } },
    { text: "00%", options: { bold: true, color: STATUS.bad.fg, fontSize: 32, breakLine: true } },
    { text: "Terangkan kenapa, dan apa tindakan bulan depan.", options: { fontSize: 14, color: BRAND.text } },
  ],
  { placeholder: "summary" }
);
s.addNotes("Sasaran = taupe (kelabu-coklat), Sebenar = coklat. Jangan guna oren/biru/kuning.");

// 6. Donut sumbangan
s = add("CHART_SUMMARY", "Contoh jabatan");
s.addText("SUMBANGAN JUALAN MENGIKUT SALURAN", { placeholder: "title" });
s.addChart(
  pres.charts.DOUGHNUT,
  [{ name: "YTD", labels: ["Saluran A", "Saluran B", "Saluran C", "Saluran D", "Saluran E", "Lain-lain"], values: [38, 24, 17, 8, 7, 6] }],
  chartBase({ placeholder: "chart", holeSize: 60, showPercent: true, showValue: false, dataLabelColor: BRAND.white, showLegend: true, legendPos: "r" })
);
s.addText(
  [
    { text: "SALURAN TERBESAR", options: { bold: true, color: BRAND.muted, fontSize: 11, breakLine: true } },
    { text: "38%", options: { bold: true, color: BRAND.brown, fontSize: 32, breakLine: true } },
    { text: "Saluran A sahaja ialah 38% jualan YTD.", options: { fontSize: 14, color: BRAND.text } },
  ],
  { placeholder: "summary" }
);

// 7. Jadual data standard
s = add("TITLE_ONLY", "Contoh jabatan");
s.addText("STOK UNTUK DIPERHATIKAN : BULAN", { placeholder: "title" });
s.addTable(
  styledTable(
    ["No.", "Kategori produk", "Stok (unit)", "Anggaran hasil 100% (RM)", "Anggaran hasil 70% (RM)"],
    [
      ["1", "Produk A", "2,944", "452,834.70", "316,984.29"],
      ["2", "Produk B", "2,232", "357,091.80", "249,964.26"],
      ["3", "Produk C", "5,774", "432,890.30", "303,023.21"],
      ["4", "Produk D", "918", "281,727.67", "197,209.37"],
      ["5", "Produk E", "760", "206,609.50", "144,626.65"],
      ["", "JUMLAH", "12,628", "1,731,153.97", "1,211,807.78"],
    ],
    { totalRow: true, textCols: 2 }
  ),
  tableOpts({ x: 0.6, y: 1.25, w: 9.0, colW: [0.6, 2.8, 1.6, 2.0, 2.0], rowH: 0.42 })
);
s.addText(
  [
    { text: "71%", options: { bold: true, color: BRAND.brown, fontSize: 40, breakLine: true } },
    { text: "nilai stok datang dari 5 produk ini", options: { fontSize: 14, color: BRAND.text } },
  ],
  { x: 9.9, y: 1.25, w: 2.83, h: 1.6, valign: "top", margin: 0, isTextBox: true }
);
s.addNotes("JADUAL: header coklat teks putih, baris selang putih/krim, baris JUMLAH latar beige tebal. Nombor rata kanan, teks rata kiri. Merah/hijau hanya pada sel status.");

// 8. Tiga lajur keutamaan
s = add("TITLE_ONLY", "Contoh jabatan");
s.addText("KEUTAMAAN AKAN DATANG", { placeholder: "title" });
[
  ["Keutamaan 1", ["Perkara pertama yang perlu dibuat.", "Siapa yang bertanggungjawab.", "Tarikh sasaran."]],
  ["Keutamaan 2", ["Perkara pertama yang perlu dibuat.", "Risiko atau kebergantungan.", "Tarikh sasaran."]],
  ["Keutamaan 3", ["Perkara pertama yang perlu dibuat.", "Bahan yang perlu disediakan.", "Tarikh sasaran."]],
].forEach(([h, b], i) => sectionCard(s, 0.6 + i * 4.11, 1.25, 3.91, 5.35, h, b));

// 9. Pelan tindakan
s = add("TITLE_ONLY", "Contoh jabatan");
s.addText("PELAN TINDAKAN", { placeholder: "title" });
s.addTable(
  styledTable(
    ["Cabaran", "Tindakan", "Pemilik", "Tarikh akhir", "Status"],
    [
      ["Jualan turun selepas kempen", "Tawaran susulan kepada pelanggan lama", "Nama", "4 Dis 2026", "SIAP"],
      ["Kadar penukaran rendah", "Kemas kini halaman produk & testimoni", "Nama", "15 Dis 2026", "BERJALAN"],
      ["Stok lambat sampai", "Sahkan tarikh dengan pembekal", "Nama", "31 Dis 2026", "TERTANGGUH"],
    ],
    { status: { "0,4": "good", "1,4": "warn", "2,4": "bad" } }
  ).map((row, ri) => row.map((cell, c) => (ri > 0 && c < 2 ? { text: cell.text, options: Object.assign({}, cell.options, { align: "left" }) } : ri > 0 && c < 4 ? { text: cell.text, options: Object.assign({}, cell.options, { align: "center" }) } : cell))),
  tableOpts({ x: 0.6, y: 1.25, w: 12.13, colW: [3.2, 4.33, 1.5, 1.6, 1.5], rowH: 0.55 })
);
s.addNotes("PELAN TINDAKAN: setiap baris mesti ada pemilik dan tarikh. Status: SIAP (hijau), BERJALAN (kuning), TERTANGGUH (merah).");

// 10. Keputusan diperlukan
s = add("TITLE_ONLY", "Contoh jabatan");
s.addText("KEPUTUSAN DIPERLUKAN HARI INI", { placeholder: "title" });
[
  ["Tajuk keputusan", "Konteks ringkas dengan nombor. Apa yang perlu diputuskan."],
  ["Tajuk keputusan", "Konteks ringkas dengan nombor. Apa yang perlu diputuskan."],
  ["Tajuk keputusan", "Konteks ringkas dengan nombor. Apa yang perlu diputuskan."],
].forEach(([h, d], i) => {
  const y = 1.25 + i * 1.72;
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.6, y, w: 12.13, h: 1.55, fill: { color: BRAND.beige }, line: { color: BRAND.beige }, rectRadius: 0.08, objectName: `Keputusan ${i + 1}` });
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.6, y, w: 0.9, h: 1.55, fill: { color: BRAND.brown }, line: { color: BRAND.brown }, rectRadius: 0.08, objectName: `Nombor ${i + 1}` });
  s.addText(String(i + 1), { x: 0.6, y, w: 0.9, h: 1.55, fontSize: 28, bold: true, color: BRAND.white, align: "center", valign: "middle", isTextBox: true });
  s.addText(
    [
      { text: h, options: { bold: true, fontSize: 16, color: BRAND.brown, breakLine: true } },
      { text: d, options: { fontSize: 14, color: BRAND.text } },
    ],
    { x: 1.75, y: y + 0.15, w: 7.6, h: 1.25, valign: "middle", margin: 0, isTextBox: true }
  );
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 9.6, y: y + 0.2, w: 2.93, h: 1.15, fill: { color: BRAND.white }, line: { color: BRAND.sand }, rectRadius: 0.06, objectName: `Pemilik ${i + 1}` });
  s.addText("Pemilik: ________\nTarikh: ________", { x: 9.75, y: y + 0.2, w: 2.7, h: 1.15, fontSize: 12, color: BRAND.text, valign: "middle", margin: 0, isTextBox: true });
});

// 11. Highlight bergambar
s = add("TITLE_ONLY", "Contoh jabatan");
s.addText("HIGHLIGHT", { placeholder: "title" });
s.addText("Satu ayat yang terangkan apa yang ditunjukkan gambar di bawah.", { x: 0.6, y: 1.25, w: 12.13, h: 0.45, fontSize: SIZE.body, color: BRAND.text, margin: 0, isTextBox: true });
[0, 1, 2].forEach((i) => {
  const x = 0.6 + i * 4.11;
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y: 1.9, w: 3.91, h: 3.9, fill: { color: BRAND.beige }, line: { color: BRAND.sand }, rectRadius: 0.1, objectName: `Bingkai gambar ${i + 1}` });
  s.addText("Letak gambar di sini", { x, y: 1.9, w: 3.91, h: 3.9, fontSize: 12, color: BRAND.muted, align: "center", valign: "middle", isTextBox: true });
  s.addText("Kapsyen gambar", { x, y: 5.9, w: 3.91, h: 0.35, fontSize: SIZE.caption + 1, bold: true, color: BRAND.brown, align: "center", margin: 0, isTextBox: true });
});

// 12. Teks biasa
s = add("TITLE_BODY", "Contoh jabatan");
s.addText("TAJUK SLIDE TEKS", { placeholder: "title" });
s.addText(
  [
    { text: "Perkara pertama: satu ayat, bermula dengan kata kerja.", options: { bullet: true, breakLine: true } },
    { text: "Perkara kedua: letak nombor jika ada (RM, %, unit).", options: { bullet: true, breakLine: true } },
    { text: "Perkara ketiga: maksimum 5-6 poin satu slide.", options: { bullet: true } },
  ],
  { placeholder: "body" }
);

// 13. Lampiran
s = add("SECTION", "Lampiran");
s.addText("APPENDIX", { placeholder: "title" });
s.addText("DETAIL FOR REFERENCE – NOT PRESENTED", { placeholder: "subtitle" });

// ============================================================
(async () => {
  await pres.writeFile({ fileName: OUT_PPTX });
  const { applyTheme } = require("./lib_apply_theme.js");
  await applyTheme(OUT_PPTX, THEME);
  // Salinan .potx (fail template PowerPoint)
  const JSZipLib = require(require.resolve("jszip", { paths: [require.resolve("pptxgenjs")] }));
  const zip = await JSZipLib.loadAsync(fs.readFileSync(OUT_PPTX));
  const ct = await zip.file("[Content_Types].xml").async("string");
  zip.file("[Content_Types].xml", ct.replace("presentationml.presentation.main+xml", "presentationml.template.main+xml"));
  fs.writeFileSync(OUT_POTX, await zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" }));
  console.log("Siap:", OUT_PPTX, OUT_POTX);
})();
