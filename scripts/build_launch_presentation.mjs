import fs from "node:fs/promises";
import path from "node:path";
import { Presentation, PresentationFile } from "file:///C:/Users/ahmed/.cache/codex-runtimes/codex-primary-runtime/dependencies/node/node_modules/@oai/artifact-tool/dist/artifact_tool.mjs";

const ROOT = path.resolve(import.meta.dirname, "..");
const OUTPUT_DIR = path.join(ROOT, "outputs");
const ASSET_DIR = path.join(ROOT, "assets");
const FINAL_PPTX = path.join(OUTPUT_DIR, "power-tv-launch-presentation.pptx");

const colors = {
  deep: "#061f1a",
  green: "#0d6b4b",
  gold: "#d8a82f",
  red: "#e63946",
  paper: "#f7f8f2",
  white: "#ffffff",
  charcoal: "#101820",
};

async function writeBlob(filePath, blob) {
  await fs.writeFile(filePath, new Uint8Array(await blob.arrayBuffer()));
}

async function readImageBlob(imagePath) {
  const bytes = await fs.readFile(imagePath);
  return bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength);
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

function addBand(slide, color = colors.red) {
  slide.shapes.add({
    geometry: "rect",
    position: { left: 0, top: 660, width: 1280, height: 60 },
    fill: color,
    line: { style: "solid", fill: color, width: 0 },
  });
}

async function addLogo(slide, left = 72, top = 54, size = 88) {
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
  addText(slide, label, { left: 72, top: 675, width: 760, height: 26 }, {
    fontSize: 18,
    bold: true,
    color: colors.white,
  });
}

function setBackground(slide) {
  slide.background.fill = colors.deep;
  slide.shapes.add({
    geometry: "rect",
    position: { left: 0, top: 0, width: 1280, height: 720 },
    fill: colors.deep,
    line: { style: "solid", fill: colors.deep, width: 0 },
  });
  slide.shapes.add({
    geometry: "rect",
    position: { left: 0, top: 0, width: 520, height: 720 },
    fill: colors.green,
    line: { style: "solid", fill: colors.green, width: 0 },
  });
}

async function main() {
  await fs.mkdir(OUTPUT_DIR, { recursive: true });
  const presentation = Presentation.create({ slideSize: { width: 1280, height: 720 } });

  const slide1 = presentation.slides.add();
  setBackground(slide1);
  await addLogo(slide1, 74, 86, 150);
  addText(slide1, "POWER TV", { left: 270, top: 120, width: 720, height: 96 }, {
    fontSize: 76,
    bold: true,
    color: colors.white,
  });
  addText(slide1, "News With Purpose", { left: 276, top: 225, width: 600, height: 52 }, {
    fontSize: 36,
    bold: true,
    color: colors.gold,
  });
  addText(slide1, "Launching a daily Muslim community news channel\nfor Canada, USA, Bangladesh, Palestine,\nand the Ummah.", { left: 74, top: 360, width: 960, height: 120 }, {
    fontSize: 31,
    bold: true,
    color: colors.paper,
  });
  addBand(slide1);
  addFooter(slide1, "Launch presentation | July 5, 2026");

  const slide2 = presentation.slides.add();
  slide2.background.fill = colors.paper;
  addText(slide2, "Why Power TV is needed", { left: 72, top: 64, width: 980, height: 74 }, {
    fontSize: 52,
    bold: true,
    color: colors.deep,
  });
  addText(slide2, "Muslim communities need fast, clear, verified updates\nthat speak with dignity and Islamic responsibility.", { left: 72, top: 170, width: 920, height: 92 }, {
    fontSize: 30,
    bold: true,
    color: colors.green,
  });
  addText(slide2, "Power TV will focus on useful short news:\ncommunity safety, Palestine, Bangladesh, local events,\nmajor world stories, and reminders that turn news into service.", { left: 72, top: 304, width: 980, height: 150 }, {
    fontSize: 26,
    color: colors.charcoal,
  });
  slide2.shapes.add({
    geometry: "rect",
    position: { left: 72, top: 520, width: 760, height: 8 },
    fill: colors.red,
    line: { style: "solid", fill: colors.red, width: 0 },
  });
  await addLogo(slide2, 1030, 64, 120);

  const slide3 = presentation.slides.add();
  setBackground(slide3);
  await addLogo(slide3);
  addText(slide3, "What we will cover every day", { left: 72, top: 180, width: 950, height: 70 }, {
    fontSize: 52,
    bold: true,
  });
  const topics = [
    "Canada Muslim community news",
    "Bangladesh Desk",
    "Palestine Watch",
    "USA and UK Muslim updates",
    "Accidents, safety alerts, and major world stories",
    "Short dawah reflections tied to real life",
  ];
  addText(slide3, topics.map((item) => `- ${item}`).join("\n"), { left: 96, top: 290, width: 970, height: 230 }, {
    fontSize: 27,
    color: colors.paper,
  });
  addBand(slide3, colors.gold);
  addFooter(slide3);

  const slide4 = presentation.slides.add();
  slide4.background.fill = colors.paper;
  addText(slide4, "Short videos make the channel grow", { left: 72, top: 64, width: 1000, height: 70 }, {
    fontSize: 50,
    bold: true,
    color: colors.deep,
  });
  const format = [
    "1. Hook in the first 3 seconds",
    "2. Confirmed facts with date and place",
    "3. Why it matters to Muslim viewers",
    "4. Source tag on screen",
    "5. Follow, subscribe, and share",
  ];
  addText(slide4, format.join("\n"), { left: 92, top: 180, width: 720, height: 280 }, {
    fontSize: 31,
    bold: true,
    color: colors.charcoal,
  });
  slide4.shapes.add({
    geometry: "roundRect",
    position: { left: 880, top: 154, width: 260, height: 390 },
    fill: colors.deep,
    line: { style: "solid", fill: colors.green, width: 4 },
    borderRadius: "rounded-xl",
  });
  addText(slide4, "20-40 sec", { left: 912, top: 245, width: 200, height: 58 }, {
    fontSize: 42,
    bold: true,
    color: colors.gold,
    alignment: "center",
  });
  addText(slide4, "YouTube Shorts\nFacebook Reels", { left: 912, top: 340, width: 200, height: 100 }, {
    fontSize: 25,
    bold: true,
    color: colors.white,
    alignment: "center",
  });

  const slide5 = presentation.slides.add();
  setBackground(slide5);
  await addLogo(slide5);
  addText(slide5, "Booth launch flow", { left: 72, top: 176, width: 700, height: 70 }, {
    fontSize: 54,
    bold: true,
  });
  addText(slide5, "Display the promo, show the QR code,\nask each visitor to subscribe, and invite\nverified community news tips.", { left: 74, top: 275, width: 720, height: 135 }, {
    fontSize: 31,
    bold: true,
    color: colors.paper,
  });
  const qrBytes = await readImageBlob(path.join(ASSET_DIR, "qr-subscribe.png"));
  slide5.images.add({
    blob: qrBytes,
    contentType: "image/png",
    alt: "Power TV subscribe QR code",
    fit: "contain",
    position: { left: 892, top: 170, width: 250, height: 250 },
  });
  addText(slide5, "Scan to subscribe", { left: 845, top: 445, width: 345, height: 44 }, {
    fontSize: 34,
    bold: true,
    color: colors.gold,
    alignment: "center",
  });
  addBand(slide5);
  addFooter(slide5);

  const slide6 = presentation.slides.add();
  slide6.background.fill = colors.paper;
  addText(slide6, "First week publishing plan", { left: 72, top: 64, width: 900, height: 70 }, {
    fontSize: 52,
    bold: true,
    color: colors.deep,
  });
  const plan = [
    "Launch intro and channel promise",
    "Palestine Watch intro",
    "Bangladesh Desk intro",
    "Canada community safety format",
    "Daily roundup format",
    "Short dawah reflection",
    "Weekly recap and subscriber thank-you",
  ];
  addText(slide6, plan.map((item) => `- ${item}`).join("\n"), { left: 92, top: 170, width: 900, height: 330 }, {
    fontSize: 30,
    bold: true,
    color: colors.charcoal,
  });
  slide6.shapes.add({
    geometry: "rect",
    position: { left: 72, top: 560, width: 880, height: 8 },
    fill: colors.gold,
    line: { style: "solid", fill: colors.gold, width: 0 },
  });
  await addLogo(slide6, 1030, 64, 120);

  const slide7 = presentation.slides.add();
  setBackground(slide7);
  await addLogo(slide7, 72, 78, 136);
  addText(slide7, "Subscribe. Follow. Share.", { left: 240, top: 105, width: 850, height: 80 }, {
    fontSize: 58,
    bold: true,
  });
  addText(slide7, "Help Power TV become a daily Muslim news voice\nserving Canada, Bangladesh, Palestine,\nand the wider Ummah.", { left: 75, top: 272, width: 760, height: 128 }, {
    fontSize: 34,
    bold: true,
    color: colors.paper,
  });
  slide7.images.add({
    blob: qrBytes,
    contentType: "image/png",
    alt: "Power TV subscribe QR code",
    fit: "contain",
    position: { left: 890, top: 245, width: 255, height: 255 },
  });
  addText(slide7, "Scan now", { left: 890, top: 520, width: 255, height: 46 }, {
    fontSize: 36,
    bold: true,
    color: colors.gold,
    alignment: "center",
  });
  addBand(slide7, colors.red);
  addFooter(slide7, "Power TV | News With Purpose | Launch today");

  for (const [index, slide] of presentation.slides.items.entries()) {
    const stem = `power-tv-slide-${String(index + 1).padStart(2, "0")}`;
    await writeBlob(path.join(OUTPUT_DIR, `${stem}.png`), await presentation.export({ slide, format: "png", scale: 1 }));
    const layout = await slide.export({ format: "layout" });
    await fs.writeFile(path.join(OUTPUT_DIR, `${stem}.layout.json`), await layout.text());
  }

  await writeBlob(path.join(OUTPUT_DIR, "power-tv-launch-montage.webp"), await presentation.export({ format: "webp", montage: true, scale: 1 }));
  const pptx = await PresentationFile.exportPptx(presentation);
  await pptx.save(FINAL_PPTX);
  console.log(FINAL_PPTX);
}

main().catch((error) => {
  console.error(error);
  process.exitCode = 1;
});




