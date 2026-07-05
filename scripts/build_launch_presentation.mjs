import fs from "node:fs/promises";
import path from "node:path";
import { Presentation, PresentationFile } from "file:///C:/Users/ahmed/.cache/codex-runtimes/codex-primary-runtime/dependencies/node/node_modules/@oai/artifact-tool/dist/artifact_tool.mjs";

const ROOT = path.resolve(import.meta.dirname, "..");
const OUTPUT_DIR = path.join(ROOT, "outputs");
const ASSET_DIR = path.join(ROOT, "assets");
const FINAL_PPTX = path.join(OUTPUT_DIR, "power-tv-launch-presentation.pptx");

const colors = {
  deep: "#061f1a",
  deepGlass: "#061f1a/88",
  green: "#0d6b4b",
  greenSoft: "#d7efe5",
  gold: "#d8a82f",
  red: "#e63946",
  paper: "#f7f8f2",
  white: "#ffffff",
  charcoal: "#101820",
  muted: "#52645e",
};

async function writeBlob(filePath, blob) {
  await fs.writeFile(filePath, new Uint8Array(await blob.arrayBuffer()));
}

async function readImageBlob(imagePath) {
  const bytes = await fs.readFile(imagePath);
  return bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength);
}

function addShape(slide, position, fill, lineFill = fill) {
  return slide.shapes.add({
    geometry: "rect",
    position,
    fill,
    line: { style: "solid", fill: lineFill, width: 0 },
  });
}

function addText(slide, text, position, style = {}) {
  const shape = slide.shapes.add({
    geometry: "textbox",
    position,
    fill: "none",
    line: { style: "solid", fill: "none", width: 0 },
  });
  shape.text = text;
  shape.text.style = {
    fontSize: style.fontSize ?? 28,
    bold: style.bold ?? false,
    color: style.color ?? colors.white,
    alignment: style.alignment ?? "left",
  };
  return shape;
}

function addRule(slide, left, top, width, fill = colors.gold) {
  addShape(slide, { left, top, width, height: 7 }, fill);
}

async function addImage(slide, fileName, position, fit = "cover", alt = "Power TV presentation visual") {
  const blob = await readImageBlob(path.join(ASSET_DIR, fileName));
  slide.images.add({ blob, contentType: "image/png", alt, fit, position });
}

async function addLogo(slide, left = 72, top = 54, size = 86) {
  const logo = await readImageBlob(path.join(ASSET_DIR, "logo-power-tv.png"));
  slide.images.add({
    blob: logo,
    contentType: "image/png",
    alt: "Power TV logo",
    fit: "contain",
    position: { left, top, width: size, height: size },
  });
}

function addFooter(slide, label = "POWER TV | News With Purpose") {
  addShape(slide, { left: 0, top: 664, width: 1280, height: 56 }, colors.deep);
  addText(slide, label, { left: 72, top: 681, width: 760, height: 24 }, {
    fontSize: 17,
    bold: true,
    color: colors.white,
  });
}

function blank(slide, fill = colors.paper) {
  slide.background.fill = fill;
  addShape(slide, { left: 0, top: 0, width: 1280, height: 720 }, fill);
}

function sourceLine(slide, text) {
  addText(slide, text, { left: 72, top: 610, width: 1120, height: 46 }, {
    fontSize: 15,
    color: colors.muted,
  });
}

function statBlock(slide, number, label, position, accent = colors.green) {
  slide.shapes.add({
    geometry: "roundRect",
    position,
    fill: colors.white,
    line: { style: "solid", fill: "#dde7e1", width: 1 },
    borderRadius: "rounded-lg",
  });
  addText(slide, number, { left: position.left + 26, top: position.top + 24, width: position.width - 52, height: 62 }, {
    fontSize: 42,
    bold: true,
    color: accent,
  });
  addText(slide, label, { left: position.left + 26, top: position.top + 94, width: position.width - 52, height: position.height - 110 }, {
    fontSize: 22,
    bold: true,
    color: colors.charcoal,
  });
}

function pillar(slide, title, body, position) {
  slide.shapes.add({
    geometry: "roundRect",
    position,
    fill: "#ffffff/92",
    line: { style: "solid", fill: "#dbe7df", width: 1 },
    borderRadius: "rounded-lg",
  });
  addText(slide, title, { left: position.left + 22, top: position.top + 20, width: position.width - 44, height: 34 }, {
    fontSize: 24,
    bold: true,
    color: colors.green,
  });
  addText(slide, body, { left: position.left + 22, top: position.top + 66, width: position.width - 44, height: 84 }, {
    fontSize: 19,
    color: colors.charcoal,
  });
}

async function main() {
  await fs.mkdir(OUTPUT_DIR, { recursive: true });
  const presentation = Presentation.create({ slideSize: { width: 1280, height: 720 } });

  const slide1 = presentation.slides.add();
  await addImage(slide1, "slide-newsroom.png", { left: 0, top: 0, width: 1280, height: 720 });
  addShape(slide1, { left: 0, top: 0, width: 760, height: 720 }, colors.deepGlass);
  await addLogo(slide1, 74, 70, 132);
  addText(slide1, "POWER TV", { left: 74, top: 232, width: 700, height: 92 }, { fontSize: 76, bold: true });
  addText(slide1, "News With Purpose", { left: 78, top: 336, width: 560, height: 50 }, { fontSize: 37, bold: true, color: colors.gold });
  addText(slide1, "A daily Muslim community news channel\nfor Canada, USA, Bangladesh,\nPalestine, and the Ummah.", { left: 78, top: 430, width: 620, height: 118 }, { fontSize: 30, bold: true, color: colors.paper });
  addFooter(slide1, "Launch presentation | July 5, 2026");

  const slide2 = presentation.slides.add();
  blank(slide2);
  await addImage(slide2, "slide-community-safety.png", { left: 705, top: 0, width: 575, height: 720 });
  addShape(slide2, { left: 640, top: 0, width: 180, height: 720 }, "linear(90deg, #f7f8f2 0%, #f7f8f2/75 40%, #f7f8f2/0 100%)");
  await addLogo(slide2, 72, 56, 90);
  addText(slide2, "Muslim communities need\na steady news voice", { left: 72, top: 178, width: 600, height: 148 }, { fontSize: 54, bold: true, color: colors.deep });
  addRule(slide2, 72, 350, 250);
  addText(slide2, "Fast news travels every day.\nOur families need updates that are\nverified, useful, and spoken with dignity.", { left: 72, top: 386, width: 575, height: 132 }, { fontSize: 28, bold: true, color: colors.green });
  addText(slide2, "Power TV brings local safety, Palestine,\nBangladesh, and Ummah stories into\none trusted short-form channel.", { left: 72, top: 528, width: 600, height: 94 }, { fontSize: 22, color: colors.charcoal });
  addFooter(slide2);

  const slide3 = presentation.slides.add();
  blank(slide3, colors.paper);
  addText(slide3, "The need is real, and awareness matters", { left: 72, top: 58, width: 1060, height: 72 }, { fontSize: 52, bold: true, color: colors.deep });
  addText(slide3, "Recent official and civil-rights reporting\nshows why Muslim communities need\ncareful, calm, source-based coverage.", { left: 72, top: 142, width: 1020, height: 92 }, { fontSize: 26, bold: true, color: colors.green });
  statBlock(slide3, "+94%", "Canada: police-reported hate crimes\ntargeting Muslim populations\nrose to 211 in 2023.", { left: 72, top: 235, width: 340, height: 220 }, colors.red);
  statBlock(slide3, "3,866", "England and Wales: religious hate crimes\ntargeted against Muslims in the year\nending March 2024.", { left: 470, top: 235, width: 340, height: 220 }, colors.green);
  statBlock(slide3, "8,658", "United States: CAIR said it received\na record number of complaints\nin 2024.", { left: 868, top: 235, width: 340, height: 220 }, colors.gold);
  addText(slide3, "Power TV’s response is not panic.\nIt is awareness, verification, and community service.", { left: 120, top: 486, width: 1040, height: 76 }, { fontSize: 28, bold: true, color: colors.deep, alignment: "center" });
  sourceLine(slide3, "Sources: Statistics Canada, UK Home Office,\nAssociated Press reporting citing CAIR complaint data.");
  addFooter(slide3);

  const slide4 = presentation.slides.add();
  await addImage(slide4, "slide-awareness.png", { left: 0, top: 0, width: 1280, height: 720 });
  addShape(slide4, { left: 0, top: 0, width: 1280, height: 720 }, "#061f1a/72");
  await addLogo(slide4, 72, 54, 86);
  addText(slide4, "We turn attention into useful coverage", { left: 72, top: 160, width: 870, height: 72 }, { fontSize: 54, bold: true });
  addText(slide4, "Every story should answer three questions for viewers:", { left: 72, top: 265, width: 720, height: 42 }, { fontSize: 30, bold: true, color: colors.gold });
  addText(slide4, "What happened?\nWhy does it matter?\nWhat should our community know or do?", { left: 102, top: 335, width: 760, height: 150 }, { fontSize: 36, bold: true, color: colors.paper });
  addText(slide4, "That is how news becomes service.", { left: 72, top: 535, width: 720, height: 42 }, { fontSize: 30, bold: true, color: colors.white });
  addFooter(slide4);

  const slide5 = presentation.slides.add();
  blank(slide5, colors.paper);
  addText(slide5, "What Power TV will cover", { left: 72, top: 58, width: 940, height: 72 }, { fontSize: 54, bold: true, color: colors.deep });
  addText(slide5, "A focused daily mix\nfor Muslim viewers", { left: 72, top: 130, width: 740, height: 62 }, { fontSize: 30, bold: true, color: colors.green });
  pillar(slide5, "Community Safety", "Mosque safety, hate-crime awareness,\naccidents, weather, scams,\nand public alerts.", { left: 72, top: 210, width: 350, height: 165 });
  pillar(slide5, "Palestine Watch", "Humanitarian updates, advocacy, relief,\npublic statements, and verified\ndevelopments.", { left: 465, top: 210, width: 350, height: 165 });
  pillar(slide5, "Bangladesh Desk", "Politics, economy, diaspora issues,\ndisasters, student news,\nand community concerns.", { left: 858, top: 210, width: 350, height: 165 });
  pillar(slide5, "Canada, USA, UK", "Diaspora news that affects Muslim\nfamilies, students, workers,\nand local communities.", { left: 72, top: 410, width: 350, height: 165 });
  pillar(slide5, "Major World Stories", "Wars, major accidents, elections,\npublic safety, and global events\nexplained clearly.", { left: 465, top: 410, width: 350, height: 165 });
  pillar(slide5, "Dawah Reflection", "Short reminders about justice, truth,\ncharity, unity, patience,\nand service.", { left: 858, top: 410, width: 350, height: 165 });
  addFooter(slide5);

  const slide6 = presentation.slides.add();
  await addImage(slide6, "slide-shortform.png", { left: 0, top: 0, width: 1280, height: 720 });
  addShape(slide6, { left: 650, top: 0, width: 630, height: 720 }, "#061f1a/88");
  await addLogo(slide6, 72, 54, 82);
  addText(slide6, "Short videos can carry serious news", { left: 705, top: 90, width: 500, height: 130 }, { fontSize: 52, bold: true });
  addRule(slide6, 705, 244, 210);
  addText(slide6, "20 to 40 seconds\nClear headline\nDate and location\nSource on screen\nWhy it matters\nSubscribe and share", { left: 705, top: 292, width: 505, height: 260 }, { fontSize: 31, bold: true, color: colors.paper });
  addFooter(slide6);

  const slide7 = presentation.slides.add();
  blank(slide7, colors.deep);
  await addLogo(slide7, 72, 58, 92);
  addText(slide7, "Our editorial promise", { left: 72, top: 160, width: 900, height: 68 }, { fontSize: 56, bold: true, color: colors.white });
  addText(slide7, "Truth is part of our deen.\nSo our news must be careful before it is powerful.", { left: 72, top: 248, width: 960, height: 56 }, { fontSize: 30, bold: true, color: colors.gold });
  addText(slide7, "Verify before posting\nName sources clearly\nRespect victims and families\nAvoid racist or inflammatory language\nCorrect mistakes quickly\nServe the community, not ego", { left: 96, top: 350, width: 920, height: 205 }, { fontSize: 30, bold: true, color: colors.paper });
  addShape(slide7, { left: 1015, top: 130, width: 8, height: 420 }, colors.gold);
  addFooter(slide7);

  const slide8 = presentation.slides.add();
  blank(slide8, colors.paper);
  addText(slide8, "Power TV can create real community impact", { left: 72, top: 58, width: 1040, height: 72 }, { fontSize: 52, bold: true, color: colors.deep });
  addText(slide8, "When people subscribe and share,\neach short video can help more families stay informed.", { left: 72, top: 144, width: 1030, height: 54 }, { fontSize: 28, bold: true, color: colors.green });
  const impacts = [
    ["Awareness", "More people learn about local safety,\nrights, events, and urgent updates."],
    ["Unity", "Canada, USA, Bangladesh, Palestine,\nand Ummah stories live under one\nMuslim media voice."],
    ["Representation", "Muslim concerns are covered with dignity\ninstead of being reduced to stereotypes."],
    ["Action", "Viewers can donate, attend, report, share,\nmake dua, and send verified tips."],
  ];
  impacts.forEach(([title, body], i) => {
    const left = i % 2 === 0 ? 92 : 665;
    const top = i < 2 ? 248 : 430;
    slide8.shapes.add({
      geometry: "roundRect",
      position: { left, top, width: 500, height: 135 },
      fill: colors.white,
      line: { style: "solid", fill: "#dde7e1", width: 1 },
      borderRadius: "rounded-lg",
    });
    addText(slide8, title, { left: left + 24, top: top + 20, width: 440, height: 32 }, { fontSize: 27, bold: true, color: colors.red });
    addText(slide8, body, { left: left + 24, top: top + 62, width: 440, height: 68 }, { fontSize: 18, color: colors.charcoal });
  });
  addFooter(slide8);

  const slide9 = presentation.slides.add();
  blank(slide9, colors.deep);
  await addLogo(slide9, 72, 58, 92);
  addText(slide9, "We need your support from day one", { left: 72, top: 158, width: 890, height: 72 }, { fontSize: 56, bold: true });
  addText(slide9, "A Muslim news channel grows when the community\ntreats it like a shared responsibility.", { left: 72, top: 250, width: 880, height: 68 }, { fontSize: 31, bold: true, color: colors.gold });
  addText(slide9, "Subscribe\nFollow on Facebook and YouTube\nShare the first videos\nSend verified local news tips\nSupport truthful Muslim media", { left: 102, top: 366, width: 780, height: 180 }, { fontSize: 34, bold: true, color: colors.paper });
  const qr = await readImageBlob(path.join(ASSET_DIR, "qr-subscribe.png"));
  slide9.images.add({ blob: qr, contentType: "image/png", alt: "Power TV subscribe QR code", fit: "contain", position: { left: 930, top: 245, width: 230, height: 230 } });
  addText(slide9, "Scan to subscribe", { left: 890, top: 500, width: 310, height: 44 }, { fontSize: 31, bold: true, color: colors.white, alignment: "center" });
  addFooter(slide9);

  const slide10 = presentation.slides.add();
  await addImage(slide10, "slide-newsroom.png", { left: 0, top: 0, width: 1280, height: 720 });
  addShape(slide10, { left: 0, top: 0, width: 1280, height: 720 }, "#061f1a/82");
  await addLogo(slide10, 76, 76, 126);
  addText(slide10, "Power TV", { left: 240, top: 90, width: 620, height: 72 }, { fontSize: 64, bold: true });
  addText(slide10, "News With Purpose", { left: 245, top: 168, width: 520, height: 44 }, { fontSize: 34, bold: true, color: colors.gold });
  addText(slide10, "Scan now. Subscribe today.\nHelp this become a daily voice for the Ummah.", { left: 76, top: 310, width: 750, height: 120 }, { fontSize: 39, bold: true, color: colors.paper });
  slide10.images.add({ blob: qr, contentType: "image/png", alt: "Power TV subscribe QR code", fit: "contain", position: { left: 890, top: 230, width: 270, height: 270 } });
  addText(slide10, "Subscribe | Follow | Share", { left: 76, top: 515, width: 720, height: 46 }, { fontSize: 36, bold: true, color: colors.gold });
  addFooter(slide10, "POWER TV | Truth. Community. Ummah.");

  for (const [index, slide] of presentation.slides.items.entries()) {
    const stem = `power-tv-slide-${String(index + 1).padStart(2, "0")}`;
    await writeBlob(path.join(OUTPUT_DIR, `${stem}.png`), await presentation.export({ slide, format: "png", scale: 1 }));
    const layout = await slide.export({ format: "layout" });
    await fs.writeFile(path.join(OUTPUT_DIR, `${stem}.layout.json`), await layout.text());
  }

  await writeBlob(path.join(OUTPUT_DIR, "power-tv-launch-montage.webp"), await presentation.export({ format: "webp", montage: true, scale: 1 }));
  const inspect = await presentation.inspect({ kind: "slide,textbox,shape,image", maxChars: 20000 });
  await fs.writeFile(path.join(OUTPUT_DIR, "power-tv-launch-presentation.pptx.inspect.ndjson"), inspect.ndjson);
  const pptx = await PresentationFile.exportPptx(presentation);
  await pptx.save(FINAL_PPTX);
  console.log(FINAL_PPTX);
}

main().catch((error) => {
  console.error(error);
  process.exitCode = 1;
});


