#!/usr/bin/env node
/**
 * json2pptx.js — Convert a slide plan JSON to a .pptx file
 *
 * Usage:  node json2pptx.js <input.json> [output.pptx]
 *
 * Input JSON schema: { theme: {...}, slides: [{template, ...fields}] }
 * Supports all 10 templates with full decorative elements.
 */

const fs = require("fs");
const pptxgen = require("pptxgenjs");

let React, ReactDOMServer, sharp;
try {
  React = require("react");
  ReactDOMServer = require("react-dom/server");
  sharp = require("sharp");
} catch (e) {}

async function iconToBase64Png(iconName, color, size = 256) {
  if (!React || !ReactDOMServer || !sharp) return null;
  try {
    const prefixMap = { Fa:"fa", Md:"md", Hi:"hi", Bi:"bi", Fi:"fi", Ai:"ai", Ri:"ri" };
    const prefix = Object.keys(prefixMap).find(p => iconName.startsWith(p));
    const lib = prefix ? prefixMap[prefix] : "fa";
    const icons = require(`react-icons/${lib}`);
    const Comp = icons[iconName];
    if (!Comp) return null;
    const svg = ReactDOMServer.renderToStaticMarkup(React.createElement(Comp, { color: "#" + color, size: String(size) }));
    const buf = await sharp(Buffer.from(svg)).png().toBuffer();
    return "image/png;base64," + buf.toString("base64");
  } catch { return null; }
}

function accentBarW(theme) {
  const s = (theme.style || "soft").toLowerCase();
  return s === "sharp" ? 0.04 : s === "rounded" ? 0.08 : 0.06;
}

function addPageBadge(slide, pres, pageNum, theme) {
  slide.addShape(pres.shapes.OVAL, { x: 9.3, y: 5.1, w: 0.4, h: 0.4, fill: { color: theme.secondary } });
  slide.addText(String(pageNum), { x: 9.3, y: 5.1, w: 0.4, h: 0.4, fontSize: 11, fontFace: theme.fontBody || "Calibri", color: theme.accent || "FFFFFF", bold: true, align: "center", valign: "middle" });
}

function addTitleWithAccent(slide, pres, title, theme, opts = {}) {
  const y = opts.y || 0.35;
  slide.addShape(pres.shapes.RECTANGLE, { x: 0.6, y, w: accentBarW(theme), h: 0.55, fill: { color: opts.barColor || theme.primary } });
  slide.addText(title || "", { x: 0.85, y, w: 8, h: 0.55, fontSize: 28, fontFace: theme.fontHeading || "Georgia", color: opts.textColor || theme.text_dark, bold: true, margin: 0 });
  slide.addShape(pres.shapes.RECTANGLE, { x: 0.6, y: y + 0.7, w: 1.5, h: 0.03, fill: { color: theme.secondary } });
}

function addPlaceholder(slide, pres, x, y, w, h, label) {
  slide.addShape(pres.shapes.RECTANGLE, { x, y, w, h, fill: { color: "E8E8E8" }, line: { color: "BBBBBB", width: 1, dashType: "dash" } });
  slide.addText("建议配图：" + (label || ""), { x, y, w, h, fontSize: 12, color: "888888", fontFace: "Calibri", align: "center", valign: "middle", margin: 0 });
}

function addBullets(slide, items, x, y, w, h, theme) {
  if (!items || !items.length) return;
  slide.addText(items.map((t, i) => ({ text: t, options: { bullet: true, breakLine: i < items.length - 1, fontSize: 16, fontFace: theme.fontBody || "Calibri", color: theme.text_body } })), { x, y, w, h, valign: "top", margin: 0, paraSpaceAfter: 6 });
}

// ========== TEMPLATES ==========

function renderCover(slide, pres, d, th) {
  slide.background = { color: th.bg_light };
  slide.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 3.8, h: 5.625, fill: { color: th.primary } });
  slide.addShape(pres.shapes.OVAL, { x: -0.8, y: -0.8, w: 3.2, h: 3.2, fill: { color: th.secondary }, transparency: 30 });
  slide.addShape(pres.shapes.RECTANGLE, { x: 4.4, y: 2.0, w: 1.2, h: 0.05, fill: { color: th.secondary } });
  slide.addText(d.title || "", { x: 4.4, y: 2.2, w: 5.0, h: 1.5, fontSize: 40, fontFace: th.fontHeading, color: th.text_dark, bold: true, margin: 0 });
  if (d.subtitle) slide.addText(d.subtitle, { x: 4.4, y: 3.7, w: 5.0, h: 0.6, fontSize: 20, fontFace: th.fontBody, color: th.text_body, margin: 0 });
  if (d.meta) slide.addText(d.meta, { x: 4.4, y: 5.0, w: 5.0, h: 0.4, fontSize: 12, fontFace: th.fontBody, color: th.text_body, margin: 0 });
}

function renderSectionBreak(slide, pres, d, th) {
  slide.background = { color: th.primary };
  if (d.section_number) slide.addText(d.section_number, { x: 0.2, y: 0.5, w: 4, h: 3.5, fontSize: 160, fontFace: th.fontHeading, color: th.secondary, bold: true, margin: 0, transparency: 60 });
  slide.addText(d.title || "", { x: 0.6, y: 2.4, w: 7, h: 0.9, fontSize: 36, fontFace: th.fontHeading, color: th.accent, bold: true, margin: 0 });
  if (d.subtitle) slide.addText(d.subtitle, { x: 0.6, y: 3.4, w: 7, h: 0.5, fontSize: 16, fontFace: th.fontBody, color: th.secondary, margin: 0 });
  slide.addShape(pres.shapes.RECTANGLE, { x: 9.5, y: 0.85, w: 0.04, h: 3.94, fill: { color: th.secondary } });
}

function renderTwoColumn(slide, pres, d, th, pg) {
  slide.background = { color: th.bg_light };
  addTitleWithAccent(slide, pres, d.title, th);
  addPageBadge(slide, pres, pg, th);
  // Right column card bg
  slide.addShape(pres.shapes.RECTANGLE, { x: 4.65, y: 1.2, w: 5.1, h: 4.0, fill: { color: "FFFFFF" } });
  if (d.left) {
    if (d.left.type === "bullet_list" && Array.isArray(d.left.content)) addBullets(slide, d.left.content, 0.6, 1.3, 3.8, 3.8, th);
    else slide.addText(String(d.left.content || ""), { x: 0.6, y: 1.3, w: 3.8, h: 3.8, fontSize: 16, fontFace: th.fontBody, color: th.text_body, valign: "top", margin: 0 });
  }
  if (d.right) {
    if (d.right.type === "placeholder_image") addPlaceholder(slide, pres, 4.8, 1.3, 4.8, 3.8, d.right.image_label);
    else if (d.right.type === "bullet_list" && Array.isArray(d.right.content)) addBullets(slide, d.right.content, 4.8, 1.3, 4.8, 3.8, th);
    else slide.addText(String(d.right.content || ""), { x: 4.8, y: 1.3, w: 4.8, h: 3.8, fontSize: 16, fontFace: th.fontBody, color: th.text_body, valign: "top", margin: 0 });
  }
}

async function renderIconList(slide, pres, d, th, pg) {
  slide.background = { color: th.bg_light };
  slide.addShape(pres.shapes.OVAL, { x: 7.0, y: -1.0, w: 4.5, h: 4.5, fill: { color: th.secondary }, transparency: 85 });
  addTitleWithAccent(slide, pres, d.title, th);
  addPageBadge(slide, pres, pg, th);
  const items = (d.items || []).slice(0, 4);
  const rowH = Math.min(1.0, 3.8 / items.length);
  for (let i = 0; i < items.length; i++) {
    const it = items[i], yB = 1.3 + i * rowH;
    slide.addShape(pres.shapes.OVAL, { x: 0.6, y: yB, w: 0.5, h: 0.5, fill: { color: th.primary } });
    if (it.icon) { const d64 = await iconToBase64Png(it.icon, th.accent || "FFFFFF"); if (d64) slide.addImage({ data: d64, x: 0.72, y: yB + 0.12, w: 0.26, h: 0.26 }); }
    slide.addText(it.label || "", { x: 1.3, y: yB, w: 7.5, h: 0.3, fontSize: 16, fontFace: th.fontBody, color: th.text_dark, bold: true, margin: 0 });
    if (it.description) slide.addText(it.description, { x: 1.3, y: yB + 0.32, w: 7.5, h: 0.45, fontSize: 14, fontFace: th.fontBody, color: th.text_body, margin: 0 });
  }
}

function renderStatsCallout(slide, pres, d, th, pg) {
  slide.background = { color: th.primary };
  slide.addShape(pres.shapes.RECTANGLE, { x: 0, y: 3.1, w: 10, h: 2.525, fill: { color: th.bg_light } });
  if (d.title) slide.addText(d.title, { x: 0.6, y: 0.5, w: 8.8, h: 0.6, fontSize: 28, fontFace: th.fontHeading, color: th.accent, bold: true, margin: 0 });
  addPageBadge(slide, pres, pg, th);
  const stats = d.stats || [], cnt = stats.length || 1;
  const cW = cnt <= 2 ? 4.0 : 2.6, gap = 0.4, totW = cnt * cW + (cnt - 1) * gap, sX = (10 - totW) / 2;
  stats.forEach((s, i) => {
    const x = sX + i * (cW + gap);
    slide.addShape(pres.shapes.RECTANGLE, { x, y: 1.5, w: cW, h: 3.2, fill: { color: "FFFFFF" } });
    slide.addShape(pres.shapes.RECTANGLE, { x, y: 1.5, w: cW, h: 0.06, fill: { color: th.secondary } });
    slide.addText(s.value || "", { x, y: 1.8, w: cW, h: 1.2, fontSize: 56, fontFace: th.fontHeading, color: th.primary, bold: true, align: "center", margin: 0 });
    slide.addText(s.label || "", { x, y: 3.1, w: cW, h: 0.4, fontSize: 14, fontFace: th.fontBody, color: th.text_dark, bold: true, align: "center", margin: 0 });
    if (s.description) slide.addText(s.description, { x, y: 3.6, w: cW, h: 0.5, fontSize: 12, fontFace: th.fontBody, color: th.text_body, align: "center", margin: 0 });
  });
}

function renderTimeline(slide, pres, d, th, pg) {
  slide.background = { color: th.bg_light };
  slide.addShape(pres.shapes.RECTANGLE, { x: 0, y: 2.1, w: 10, h: 0.7, fill: { color: th.primary }, transparency: 90 });
  addTitleWithAccent(slide, pres, d.title, th);
  addPageBadge(slide, pres, pg, th);
  const steps = d.steps || [], cnt = steps.length || 1, sW = 8.8 / cnt;
  steps.forEach((s, i) => {
    const cx = 0.6 + sW * i + sW / 2, cY = 2.15;
    if (i < cnt - 1) slide.addShape(pres.shapes.LINE, { x: cx + 0.3, y: cY + 0.25, w: sW - 0.6, h: 0, line: { color: th.secondary, width: 2 } });
    slide.addShape(pres.shapes.OVAL, { x: cx - 0.25, y: cY, w: 0.5, h: 0.5, fill: { color: th.primary } });
    slide.addText(s.number || String(i + 1), { x: cx - 0.25, y: cY, w: 0.5, h: 0.5, fontSize: 18, fontFace: th.fontHeading, color: th.accent, bold: true, align: "center", valign: "middle", margin: 0 });
    slide.addText(s.label || "", { x: cx - sW / 2 + 0.1, y: cY + 0.65, w: sW - 0.2, h: 0.4, fontSize: 16, fontFace: th.fontBody, color: th.text_dark, bold: true, align: "center", margin: 0 });
    if (s.description) slide.addText(s.description, { x: cx - sW / 2 + 0.1, y: cY + 1.1, w: sW - 0.2, h: 0.8, fontSize: 12, fontFace: th.fontBody, color: th.text_body, align: "center", margin: 0 });
  });
}

function renderComparison(slide, pres, d, th, pg) {
  slide.background = { color: th.bg_light };
  addTitleWithAccent(slide, pres, d.title, th);
  addPageBadge(slide, pres, pg, th);
  slide.addShape(pres.shapes.RECTANGLE, { x: 0.6, y: 1.3, w: 4.1, h: 3.8, fill: { color: "FFFFFF" } });
  slide.addShape(pres.shapes.RECTANGLE, { x: 0.6, y: 1.3, w: 4.1, h: 0.06, fill: { color: th.primary } });
  slide.addText(d.left_label || "A", { x: 0.85, y: 1.55, w: 3.6, h: 0.4, fontSize: 20, fontFace: th.fontHeading, color: th.primary, bold: true, margin: 0 });
  if (d.left_items) addBullets(slide, d.left_items, 0.85, 2.1, 3.6, 2.7, th);
  slide.addShape(pres.shapes.RECTANGLE, { x: 5.3, y: 1.3, w: 4.1, h: 3.8, fill: { color: "FFFFFF" } });
  slide.addShape(pres.shapes.RECTANGLE, { x: 5.3, y: 1.3, w: 4.1, h: 0.06, fill: { color: th.secondary } });
  slide.addText(d.right_label || "B", { x: 5.55, y: 1.55, w: 3.6, h: 0.4, fontSize: 20, fontFace: th.fontHeading, color: th.primary, bold: true, margin: 0 });
  if (d.right_items) addBullets(slide, d.right_items, 5.55, 2.1, 3.6, 2.7, th);
}

function renderBigStatement(slide, pres, d, th) {
  slide.background = { color: th.primary };
  slide.addShape(pres.shapes.OVAL, { x: 6, y: -1, w: 5, h: 5, fill: { color: th.secondary }, transparency: 80 });
  slide.addText("\u201C", { x: 0.8, y: 0.5, w: 2, h: 2, fontSize: 160, fontFace: th.fontHeading, color: th.secondary, bold: true, margin: 0, transparency: 50 });
  slide.addText(d.statement || "", { x: 1.2, y: 1.8, w: 7.6, h: 2.2, fontSize: 32, fontFace: th.fontHeading, color: th.accent, bold: true, align: "center", valign: "middle", margin: 0 });
  if (d.attribution) slide.addText("— " + d.attribution, { x: 1.2, y: 4.1, w: 7.6, h: 0.5, fontSize: 14, fontFace: th.fontBody, color: th.secondary, align: "center", margin: 0 });
}

function renderImageText(slide, pres, d, th, pg) {
  slide.background = { color: th.bg_light };
  const imgSide = d.image_side || "left", bX = imgSide === "left" ? 0 : 5.5, cX = imgSide === "left" ? 5.0 : 0.6;
  slide.addShape(pres.shapes.RECTANGLE, { x: bX, y: 0, w: 4.5, h: 5.625, fill: { color: th.primary } });
  addPlaceholder(slide, pres, bX + 0.3, 0.5, 3.9, 4.6, d.image_label);
  const barX = imgSide === "left" ? 4.5 : 5.5;
  slide.addShape(pres.shapes.RECTANGLE, { x: barX, y: 0.8, w: 0.05, h: 4.0, fill: { color: th.secondary } });
  slide.addText(d.title || "", { x: cX, y: 0.5, w: 4.2, h: 0.7, fontSize: 28, fontFace: th.fontHeading, color: th.text_dark, bold: true, margin: 0 });
  const txt = Array.isArray(d.text) ? d.text.join("\n\n") : (d.text || "");
  slide.addText(txt, { x: cX, y: 1.4, w: 4.2, h: 3.5, fontSize: 16, fontFace: th.fontBody, color: th.text_body, valign: "top", margin: 0 });
  addPageBadge(slide, pres, pg, th);
}

function renderEnd(slide, pres, d, th) {
  slide.background = { color: th.primary };
  slide.addShape(pres.shapes.RECTANGLE, { x: 6.5, y: 3.5, w: 3.5, h: 2.125, fill: { color: th.secondary }, transparency: 30 });
  slide.addShape(pres.shapes.OVAL, { x: -1, y: -1, w: 3, h: 3, fill: { color: th.secondary }, transparency: 80 });
  slide.addText(d.title || "Thank You", { x: 1, y: 1.8, w: 8, h: 1, fontSize: 40, fontFace: th.fontHeading, color: th.accent, bold: true, align: "center", margin: 0 });
  if (d.subtitle) slide.addText(d.subtitle, { x: 1, y: 3.0, w: 8, h: 0.6, fontSize: 20, fontFace: th.fontBody, color: th.secondary, align: "center", margin: 0 });
  if (d.contact) slide.addText(d.contact, { x: 1, y: 4.2, w: 8, h: 0.4, fontSize: 14, fontFace: th.fontBody, color: th.secondary, align: "center", margin: 0 });
}

// ========== ADVANCED TEMPLATES ==========

async function renderCoverPro(slide, pres, d, th) {
  slide.background = { color: th.primary };
  // Dept badge
  slide.addShape(pres.shapes.RECTANGLE, { x: 0.4, y: 0.3, w: 0.05, h: 0.35, fill: { color: th.secondary } });
  if (d.department) slide.addText(d.department, { x: 0.6, y: 0.3, w: 6, h: 0.35, fontSize: 12, fontFace: th.fontBody, color: th.secondary, margin: 0 });
  // Title
  slide.addText(d.title || "", { x: 0.5, y: 1.3, w: 8.5, h: 2.0, fontSize: 48, fontFace: th.fontHeading, color: th.accent, bold: true, margin: 0 });
  // Rule + subtitle
  slide.addShape(pres.shapes.RECTANGLE, { x: 0.5, y: 3.5, w: 1.5, h: 0.04, fill: { color: th.secondary } });
  if (d.subtitle) slide.addText(d.subtitle, { x: 2.2, y: 3.35, w: 6, h: 0.5, fontSize: 22, fontFace: th.fontBody, color: th.secondary, margin: 0 });
  // Bottom bar line
  slide.addShape(pres.shapes.LINE, { x: 0.4, y: 4.8, w: 9.2, h: 0, line: { color: th.secondary, width: 1 } });
  // Stat chips
  const stats = d.bottom_stats || [];
  stats.forEach((st, i) => {
    const x = 0.5 + i * 2.8;
    slide.addShape(pres.shapes.OVAL, { x, y: 4.95, w: 0.35, h: 0.35, fill: { color: th.secondary } });
    if (st.icon) { iconToBase64Png(st.icon, th.primary).then(d64 => { if (d64) slide.addImage({ data: d64, x: x + 0.05, y: 5.0, w: 0.25, h: 0.25 }); }).catch(()=>{}); }
    slide.addText(st.text || "", { x: x + 0.45, y: 4.95, w: 2.2, h: 0.35, fontSize: 12, fontFace: th.fontBody, color: th.secondary, margin: 0, valign: "middle" });
  });
  if (d.date) slide.addText(d.date, { x: 7.5, y: 4.95, w: 2, h: 0.35, fontSize: 14, fontFace: th.fontBody, color: th.secondary, align: "right", margin: 0, valign: "middle" });
}

function renderGridContent(slide, pres, d, th, pg) {
  slide.background = { color: th.primary };
  // Title
  slide.addShape(pres.shapes.RECTANGLE, { x: 0.4, y: 0.3, w: 0.06, h: 0.5, fill: { color: th.secondary } });
  slide.addText(d.title || "", { x: 0.65, y: 0.3, w: 8, h: 0.5, fontSize: 26, fontFace: th.fontHeading, color: th.accent, bold: true, margin: 0 });
  if (d.subtitle) slide.addText(d.subtitle, { x: 0.65, y: 0.85, w: 8, h: 0.3, fontSize: 12, fontFace: th.fontBody, color: th.text_body, margin: 0 });
  addPageBadge(slide, pres, pg, th);

  // Left card
  const lX = 0.4, lW = 3.8, cY = 1.2, cH = 3.2;
  slide.addShape(pres.shapes.RECTANGLE, { x: lX, y: cY, w: lW, h: cH, fill: { color: th.bg_light }, line: { color: th.secondary, width: 1 } });
  const lc = d.left_card || {};
  slide.addShape(pres.shapes.RECTANGLE, { x: lX + 0.15, y: cY + 0.15, w: 0.55, h: 0.4, fill: { color: th.secondary } });
  slide.addText(lc.number || "01", { x: lX + 0.15, y: cY + 0.15, w: 0.55, h: 0.4, fontSize: 16, fontFace: th.fontHeading, color: th.primary, bold: true, align: "center", valign: "middle", margin: 0 });
  slide.addText(lc.heading || "", { x: lX + 0.85, y: cY + 0.15, w: lW - 1.1, h: 0.4, fontSize: 16, fontFace: th.fontBody, color: th.text_dark, bold: true, margin: 0, valign: "middle" });
  slide.addText(String(lc.content || ""), { x: lX + 0.2, y: cY + 0.8, w: lW - 0.4, h: cH - 1.0, fontSize: 13, fontFace: th.fontBody, color: th.text_body, margin: 0, valign: "top" });

  // Right cards
  const rX = 4.5, rW = 5.1, rcs = d.right_cards || [];
  const rcH = rcs.length > 0 ? (cH - (rcs.length - 1) * 0.2) / rcs.length : cH;
  rcs.forEach((rc, i) => {
    const ry = cY + i * (rcH + 0.2);
    slide.addShape(pres.shapes.RECTANGLE, { x: rX, y: ry, w: rW, h: rcH, fill: { color: th.bg_light }, line: { color: th.secondary, width: 1 } });
    slide.addText(rc.heading || "", { x: rX + 0.3, y: ry + 0.1, w: rW - 0.5, h: 0.35, fontSize: 14, fontFace: th.fontBody, color: th.text_dark, bold: true, margin: 0 });
    const items = rc.items || [];
    items.forEach((item, j) => {
      const ix = rX + 0.3 + j * (rW / Math.max(items.length, 1));
      const iw = rW / Math.max(items.length, 1) - 0.3;
      slide.addText(item.label || "", { x: ix, y: ry + 0.5, w: iw, h: 0.25, fontSize: 12, fontFace: th.fontBody, color: th.secondary, bold: true, margin: 0 });
      slide.addText(item.text || "", { x: ix, y: ry + 0.75, w: iw, h: rcH - 1.0, fontSize: 11, fontFace: th.fontBody, color: th.text_body, margin: 0, valign: "top" });
    });
  });

  // Bottom bar
  if (d.bottom_bar) {
    const bb = d.bottom_bar;
    slide.addShape(pres.shapes.RECTANGLE, { x: 0.4, y: 4.65, w: 9.2, h: 0.65, fill: { color: th.secondary } });
    slide.addText((bb.heading || ""), { x: 0.65, y: 4.68, w: 3, h: 0.25, fontSize: 14, fontFace: th.fontBody, color: th.primary, bold: true, margin: 0 });
    slide.addText(bb.text || "", { x: 0.65, y: 4.93, w: 8.7, h: 0.3, fontSize: 11, fontFace: th.fontBody, color: th.primary, margin: 0 });
  }
}

function renderStructuredContent(slide, pres, d, th, pg) {
  slide.background = { color: th.primary };
  slide.addShape(pres.shapes.RECTANGLE, { x: 0.4, y: 0.3, w: 0.06, h: 0.5, fill: { color: th.secondary } });
  slide.addText(d.title || "", { x: 0.65, y: 0.3, w: 8, h: 0.5, fontSize: 26, fontFace: th.fontHeading, color: th.accent, bold: true, margin: 0 });
  if (d.subtitle) slide.addText(d.subtitle, { x: 0.65, y: 0.85, w: 8, h: 0.3, fontSize: 12, fontFace: th.fontBody, color: th.text_body, margin: 0 });
  addPageBadge(slide, pres, pg, th);

  // Main card
  const cx = 0.4, cy = 1.2, cw = 9.2, ch = 2.8;
  slide.addShape(pres.shapes.RECTANGLE, { x: cx, y: cy, w: cw, h: ch, line: { color: th.secondary, width: 1 } });
  // Badge
  slide.addShape(pres.shapes.RECTANGLE, { x: cx + 0.15, y: cy + 0.15, w: 0.55, h: 0.4, fill: { color: th.secondary } });
  slide.addText(d.number_badge || "01", { x: cx + 0.15, y: cy + 0.15, w: 0.55, h: 0.4, fontSize: 16, fontFace: th.fontHeading, color: th.primary, bold: true, align: "center", valign: "middle", margin: 0 });
  slide.addText(d.heading || "", { x: cx + 0.85, y: cy + 0.15, w: cw - 1.2, h: 0.4, fontSize: 18, fontFace: th.fontBody, color: th.accent, bold: true, margin: 0, valign: "middle" });

  // Sections
  const secs = d.sections || [], secY0 = cy + 0.7, secH = (ch - 1.1) / Math.max(secs.length, 1);
  secs.forEach((sec, i) => {
    const sy = secY0 + i * secH;
    if (i > 0) slide.addShape(pres.shapes.LINE, { x: cx + 0.3, y: sy, w: cw - 0.6, h: 0, line: { color: th.secondary, width: 0.5, dashType: "dash" } });
    slide.addText(sec.heading || "", { x: cx + 0.4, y: sy + 0.08, w: cw - 0.8, h: 0.3, fontSize: 14, fontFace: th.fontBody, color: th.accent, bold: true, margin: 0 });
    slide.addText(sec.text || "", { x: cx + 0.4, y: sy + 0.38, w: cw - 0.8, h: secH - 0.5, fontSize: 12, fontFace: th.fontBody, color: th.text_body, margin: 0, valign: "top" });
  });

  // Callout
  if (d.callout) {
    const coY = cy + ch - 0.5;
    slide.addShape(pres.shapes.RECTANGLE, { x: cx + 0.3, y: coY, w: cw - 0.6, h: 0.4, fill: { color: th.bg_light }, line: { color: th.secondary, width: 0.5 } });
    slide.addText(d.callout.text || "", { x: cx + 0.6, y: coY, w: cw - 1.2, h: 0.4, fontSize: 11, fontFace: th.fontBody, color: th.text_dark, align: "center", valign: "middle", margin: 0 });
  }

  // Bottom bar
  if (d.bottom_bar) {
    const bbY = cy + ch + 0.2;
    slide.addShape(pres.shapes.RECTANGLE, { x: cx, y: bbY, w: cw, h: 0.55, fill: { color: th.secondary } });
    slide.addText((d.bottom_bar.heading ? d.bottom_bar.heading + "：" : "") + (d.bottom_bar.text || ""), { x: cx + 0.3, y: bbY, w: cw - 0.6, h: 0.55, fontSize: 12, fontFace: th.fontBody, color: th.primary, margin: 0, valign: "middle" });
  }
}

function renderCardGrid(slide, pres, d, th, pg) {
  slide.background = { color: th.bg_light };
  addTitleWithAccent(slide, pres, d.title, th);
  addPageBadge(slide, pres, pg, th);
  const cards = d.cards || [], cols = d.columns || (cards.length <= 4 ? 2 : 3);
  const rows = Math.ceil(cards.length / cols);
  const gX = 0.5, gW = 9.0, gY = 1.3, gH = 3.9, gapX = 0.25, gapY = 0.25;
  const cW = (gW - (cols - 1) * gapX) / cols, cH = (gH - (rows - 1) * gapY) / rows;
  cards.forEach((c, i) => {
    const col = i % cols, row = Math.floor(i / cols);
    const x = gX + col * (cW + gapX), y = gY + row * (cH + gapY);
    slide.addShape(pres.shapes.RECTANGLE, { x, y, w: cW, h: cH, fill: { color: "FFFFFF" }, line: { color: th.secondary, width: 1 } });
    slide.addShape(pres.shapes.RECTANGLE, { x, y, w: cW, h: 0.05, fill: { color: th.primary } });
    slide.addShape(pres.shapes.OVAL, { x: x + 0.2, y: y + 0.25, w: 0.4, h: 0.4, fill: { color: th.primary } });
    slide.addText(c.heading || "", { x: x + 0.75, y: y + 0.25, w: cW - 1.0, h: 0.4, fontSize: 14, fontFace: th.fontBody, color: th.text_dark, bold: true, margin: 0, valign: "middle" });
    slide.addText(c.text || "", { x: x + 0.2, y: y + 0.8, w: cW - 0.4, h: cH - 1.1, fontSize: 12, fontFace: th.fontBody, color: th.text_body, margin: 0, valign: "top" });
  });
}

function renderKpiDashboard(slide, pres, d, th, pg) {
  slide.background = { color: th.bg_light };
  addTitleWithAccent(slide, pres, d.title, th);
  addPageBadge(slide, pres, pg, th);
  const kpis = d.kpis || [], kC = kpis.length, kW = (9.0 - (kC - 1) * 0.2) / kC;
  kpis.forEach((k, i) => {
    const x = 0.5 + i * (kW + 0.2);
    slide.addShape(pres.shapes.RECTANGLE, { x, y: 1.2, w: kW, h: 1.0, fill: { color: th.primary } });
    slide.addText(k.value || "", { x, y: 1.2, w: kW, h: 0.6, fontSize: 32, fontFace: th.fontHeading, color: th.accent, bold: true, align: "center", margin: 0 });
    slide.addText(k.label || "", { x, y: 1.8, w: kW, h: 0.35, fontSize: 12, fontFace: th.fontBody, color: th.secondary, align: "center", margin: 0 });
  });
  const dets = d.detail_cards || [], dC = dets.length, dW = (9.0 - (dC - 1) * 0.25) / dC;
  dets.forEach((det, i) => {
    const x = 0.5 + i * (dW + 0.25), y = 2.5;
    slide.addShape(pres.shapes.RECTANGLE, { x, y, w: dW, h: 2.7, fill: { color: "FFFFFF" }, line: { color: th.secondary, width: 1 } });
    slide.addShape(pres.shapes.RECTANGLE, { x, y, w: dW, h: 0.05, fill: { color: th.secondary } });
    slide.addText(det.heading || "", { x: x + 0.2, y: y + 0.15, w: dW - 0.4, h: 0.35, fontSize: 14, fontFace: th.fontBody, color: th.text_dark, bold: true, margin: 0 });
    slide.addText(det.text || "", { x: x + 0.2, y: y + 0.55, w: dW - 0.4, h: 2.0, fontSize: 12, fontFace: th.fontBody, color: th.text_body, margin: 0, valign: "top" });
  });
}

const RENDERERS = { cover: renderCover, cover_pro: renderCoverPro, section_break: renderSectionBreak, two_column: renderTwoColumn, icon_list: renderIconList, stats_callout: renderStatsCallout, timeline: renderTimeline, comparison: renderComparison, big_statement: renderBigStatement, image_text: renderImageText, end: renderEnd, grid_content: renderGridContent, structured_content: renderStructuredContent, card_grid: renderCardGrid, kpi_dashboard: renderKpiDashboard };

async function main() {
  const args = process.argv.slice(2);
  if (args.length < 1) { console.error("Usage: node json2pptx.js <input.json> [output.pptx]"); process.exit(1); }
  const plan = JSON.parse(fs.readFileSync(args[0], "utf-8")), outputPath = args[1] || "output.pptx";
  const theme = plan.theme, slides = plan.slides || [];
  if (!theme) { console.error("Error: missing 'theme'."); process.exit(1); }
  const pres = new pptxgen();
  pres.layout = "LAYOUT_16x9";
  pres.author = "HTML-PPT Skill";
  pres.title = slides[0]?.title || "Presentation";
  for (const sd of slides) {
    const r = RENDERERS[sd.template];
    if (!r) { console.warn(`Unknown template "${sd.template}" (page ${sd.page}), skipping.`); continue; }
    const s = pres.addSlide();
    await r(s, pres, sd, theme, sd.page);
  }
  await pres.writeFile({ fileName: outputPath });
  console.log(`Generated: ${outputPath} (${slides.length} slides)`);
}

main().catch(err => { console.error("Error:", err.message); process.exit(1); });
