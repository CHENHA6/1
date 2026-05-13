const pptxgen = require("pptxgenjs");

const pptx = new pptxgen();

// Presentation layout: 16:9
pptx.layout = "LAYOUT_WIDE";

// Theme (use SimSun / 宋体)
pptx.author = "Chen Hao";

const slide = pptx.addSlide();

// Colors
const COLORS = {
  lightBlue: "EAF4FF",
  blue: "1D4FA3",
  green: "2BAA7E",
  white: "FFFFFF",
};

// Background
slide.addShape(pptx.ShapeType.rect, {
  x: 0,
  y: 0,
  w: 13.333,
  h: 7.5,
  fill: { color: COLORS.lightBlue },
  line: { color: COLORS.lightBlue },
});

// Subtle gradient-like band (simulate with translucent shapes)
slide.addShape(pptx.ShapeType.rect, {
  x: 0,
  y: 0,
  w: 13.333,
  h: 3.2,
  fill: { color: "F3F8FF", transparency: 20 },
  line: { color: "F3F8FF" },
});

// Guangxi landscape minimal lines (abstract)
slide.addShape(pptx.ShapeType.line, {
  x: 0.6,
  y: 4.6,
  w: 5.8,
  h: 0,
  line: { color: COLORS.green, width: 1, transparency: 35 },
});
slide.addShape(pptx.ShapeType.line, {
  x: 1.0,
  y: 5.0,
  w: 6.5,
  h: 0,
  line: { color: COLORS.green, width: 1, transparency: 35 },
});
slide.addShape(pptx.ShapeType.line, {
  x: 0.8,
  y: 5.4,
  w: 7.2,
  h: 0,
  line: { color: COLORS.green, width: 1, transparency: 35 },
});

// ASEAN cooperation element (ring + nodes)
slide.addShape(pptx.ShapeType.ellipse, {
  x: 10.2,
  y: 0.6,
  w: 2.2,
  h: 2.2,
  line: { color: COLORS.blue, width: 1, transparency: 30 },
  fill: { color: COLORS.white, transparency: 100 },
});
const nodePositions = [
  { x: 10.25, y: 0.6 },
  { x: 11.2, y: 0.35 },
  { x: 12.1, y: 0.75 },
  { x: 12.25, y: 1.7 },
  { x: 11.5, y: 2.3 },
  { x: 10.5, y: 2.0 },
];
nodePositions.forEach((p) => {
  slide.addShape(pptx.ShapeType.ellipse, {
    x: p.x,
    y: p.y,
    w: 0.12,
    h: 0.12,
    fill: { color: COLORS.blue, transparency: 10 },
    line: { color: COLORS.blue, width: 0.5, transparency: 10 },
  });
});

// Digital economy glow (bottom-right)
slide.addShape(pptx.ShapeType.ellipse, {
  x: 9.4,
  y: 5.0,
  w: 3.0,
  h: 3.0,
  fill: { color: COLORS.blue, transparency: 85 },
  line: { color: COLORS.blue, width: 2, transparency: 50 },
});
slide.addShape(pptx.ShapeType.ellipse, {
  x: 10.0,
  y: 5.6,
  w: 1.8,
  h: 1.8,
  fill: { color: COLORS.blue, transparency: 90 },
  line: { color: COLORS.blue, width: 1, transparency: 60 },
});

// Subtle chart watermark (bottom area)
slide.addShape(pptx.ShapeType.rect, {
  x: 0.8,
  y: 6.0,
  w: 1.0,
  h: 0.8,
  fill: { color: COLORS.white, transparency: 88 },
  line: { color: COLORS.white, transparency: 88 },
});
slide.addShape(pptx.ShapeType.rect, {
  x: 2.0,
  y: 5.7,
  w: 1.0,
  h: 1.1,
  fill: { color: COLORS.white, transparency: 88 },
  line: { color: COLORS.white, transparency: 88 },
});
slide.addShape(pptx.ShapeType.rect, {
  x: 3.2,
  y: 5.3,
  w: 1.0,
  h: 1.5,
  fill: { color: COLORS.white, transparency: 88 },
  line: { color: COLORS.white, transparency: 88 },
});

// Title
slide.addText("广西数字经济发展对城镇就业质量的影响研究", {
  x: 0.8,
  y: 1.6,
  w: 11.8,
  h: 0.8,
  fontFace: "SimSun",
  fontSize: 44,
  color: COLORS.blue,
  bold: true,
  align: "center",
  valign: "mid",
});

// Divider line
slide.addShape(pptx.ShapeType.line, {
  x: 3.6,
  y: 2.6,
  w: 6.2,
  h: 0,
  line: { color: COLORS.blue, width: 1, transparency: 40 },
});

// Subtitle / info
slide.addText("中国 - 东盟统计学院  |  应统 2241", {
  x: 0.8,
  y: 3.1,
  w: 11.8,
  h: 0.5,
  fontFace: "SimSun",
  fontSize: 24,
  color: COLORS.green,
  align: "center",
  valign: "mid",
});

slide.addText("陈浩  |  指导教师 黄渝雁", {
  x: 0.8,
  y: 3.7,
  w: 11.8,
  h: 0.5,
  fontFace: "SimSun",
  fontSize: 24,
  color: COLORS.green,
  align: "center",
  valign: "mid",
});

// Date
slide.addText("2026 年 4 月", {
  x: 0.8,
  y: 6.6,
  w: 11.8,
  h: 0.4,
  fontFace: "SimSun",
  fontSize: 20,
  color: COLORS.blue,
  align: "center",
  valign: "mid",
});

pptx.writeFile({ fileName: "cover.pptx" });
